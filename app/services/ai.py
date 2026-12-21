"""One place to ask a language model: Claude Haiku 4.5 on Amazon Bedrock, Gemini and DeepSeek.

Providers are tried in the order of LLM_PROVIDERS (default "bedrock,gemini,deepseek"); one without keys is
skipped. If a provider fails, or its answer is not usable, the next one is asked.
"""

from __future__ import annotations

import logging
import os
import re
import threading
from typing import Any, Callable, TypeVar

from app.config import (
    AWS_ACCESS_KEY_ID, AWS_REGION, AWS_SECRET_ACCESS_KEY, DEEPSEEK_API_KEY, DEEPSEEK_BASE_URL, DEEPSEEK_MODEL,
    LLM_API_KEY, LLM_MODEL,
)

logger = logging.getLogger(__name__)
T = TypeVar("T")

# Claude Haiku 4.5 is older than 4.7, so the Anthropic SDK stays below 2.0: newer releases send an API version
# that Bedrock does not accept for it (requirements.txt pins anthropic[bedrock]<2).
# This account has Haiku 4.5 on the bedrock-runtime endpoint through the US cross-region inference profile.
BEDROCK_MODEL = os.getenv("BEDROCK_MODEL", "us.anthropic.claude-haiku-4-5-20251001-v1:0")
PROVIDERS = [p.strip().lower() for p in os.getenv("LLM_PROVIDERS", "bedrock,gemini,deepseek").split(",") if p.strip()]
_BEDROCK_MAX_TOKENS = 32_000        # Haiku 4.5 writes up to 64K; the answer is streamed, so long ones don't time out
_OTHER_MAX_TOKENS = 8192            # DeepSeek's limit, and that of Gemini 1.5 / 2.0

_clients: dict[str, Any] = {}
_lock = threading.Lock()


class AIUnavailable(Exception):
    """No provider gave a usable answer."""


def _client(name: str, make: Callable[[], Any]) -> Any:
    with _lock:
        if name not in _clients:
            _clients[name] = make()
        return _clients[name]


def _bedrock(system: str, user: str, temperature: float, max_tokens: int, json_output: bool) -> str:
    from anthropic import AnthropicBedrock

    client = _client("bedrock", lambda: AnthropicBedrock(
        aws_access_key=AWS_ACCESS_KEY_ID, aws_secret_key=AWS_SECRET_ACCESS_KEY, aws_region=AWS_REGION))
    with client.messages.stream(
        model=BEDROCK_MODEL,
        max_tokens=min(max_tokens, _BEDROCK_MAX_TOKENS),
        system=system,
        messages=[{"role": "user", "content": user}],
        extra_body={"temperature": temperature},     # SDK 1.x has no named argument; Haiku 4.5 still accepts it
    ) as stream:
        message = stream.get_final_message()
    if message.stop_reason == "refusal":
        raise ValueError("the model declined the request")
    if message.stop_reason == "max_tokens":
        logger.warning("Bedrock answer reached the length limit and is cut off")
    return "".join(block.text for block in message.content if block.type == "text")


def _gemini(system: str, user: str, temperature: float, max_tokens: int, json_output: bool) -> str:
    from google import genai

    client = _client("gemini", lambda: genai.Client(api_key=LLM_API_KEY))
    limit = _OTHER_MAX_TOKENS if re.search(r"gemini-(1\.5|2\.0)", LLM_MODEL) else max_tokens
    config: dict[str, Any] = {"system_instruction": system, "temperature": temperature,
                              "max_output_tokens": min(max_tokens, limit)}
    if json_output:
        config["response_mime_type"] = "application/json"
    return client.models.generate_content(model=LLM_MODEL, contents=user, config=config).text or ""


def _deepseek(system: str, user: str, temperature: float, max_tokens: int, json_output: bool) -> str:
    from openai import OpenAI

    client = _client("deepseek", lambda: OpenAI(api_key=DEEPSEEK_API_KEY, base_url=DEEPSEEK_BASE_URL))
    response = client.chat.completions.create(
        model=DEEPSEEK_MODEL, temperature=temperature, max_tokens=min(max_tokens, _OTHER_MAX_TOKENS),
        messages=[{"role": "system", "content": system}, {"role": "user", "content": user}])
    return response.choices[0].message.content or ""


_CALLS = {"bedrock": _bedrock, "gemini": _gemini, "deepseek": _deepseek}


def configured() -> list[str]:
    """Providers that will be tried, in order."""
    keys = {"bedrock": AWS_ACCESS_KEY_ID and AWS_SECRET_ACCESS_KEY, "gemini": LLM_API_KEY, "deepseek": DEEPSEEK_API_KEY}
    return [p for p in PROVIDERS if p in _CALLS and keys[p]]


def complete(system: str, user: str, *, temperature: float = 0.3, max_tokens: int = _OTHER_MAX_TOKENS,
             json_output: bool = False, accept: Callable[[str], T] = lambda raw: raw) -> T:
    """Answer of the first provider whose reply `accept` turns into a result (it raises if the reply is unusable)."""
    failures = []
    for name in configured():
        try:
            return accept(_CALLS[name](system, user, temperature, max_tokens, json_output))
        except Exception as exc:          # any failure of one provider means: ask the next
            logger.warning("%s call failed: %s", name, exc)
            failures.append(f"{name}: {type(exc).__name__}")
    raise AIUnavailable("; ".join(failures) or "no AI provider is configured in .env")


def strip_fences(text: str) -> str:
    """Text without a surrounding markdown code fence."""
    text = text.strip()
    if text.startswith("```"):
        text = text.split("\n", 1)[1] if "\n" in text else ""
    if text.endswith("```"):
        text = text[:-3]
    return text.strip()
