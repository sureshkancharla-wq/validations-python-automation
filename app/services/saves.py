"""State of profiles being saved to the database in the background, kept in memory for the page to ask."""

from __future__ import annotations

import threading
import time
from typing import Any

_KEEP_SECONDS = 3600

_saves: dict[str, dict[str, Any]] = {}
_lock = threading.Lock()


def _set(profile_id: str, **state: Any) -> None:
    now = time.monotonic()
    with _lock:
        _saves[profile_id] = {**state, "at": now}
        for old in [k for k, v in _saves.items() if now - v["at"] > _KEEP_SECONDS and v["state"] != "saving"]:
            del _saves[old]


def start(profile_id: str) -> None:
    _set(profile_id, state="saving")


def finish(profile_id: str, history: dict[str, Any]) -> None:
    _set(profile_id, state="saved", history=history)


def fail(profile_id: str, error: str) -> None:
    _set(profile_id, state="failed", error=error)


def get(profile_id: str) -> dict[str, Any] | None:
    with _lock:
        state = _saves.get(profile_id)
        return None if state is None else {k: v for k, v in state.items() if k != "at"}
