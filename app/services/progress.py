"""Progress of long requests, kept in memory so the page can ask for it while the request is still running."""

from __future__ import annotations

import threading
import time
import uuid
from contextlib import contextmanager
from contextvars import ContextVar
from typing import Any, Iterator

_KEEP_SECONDS = 3600
# Changes whenever the server process starts: a page that sees it change knows its running job was lost
SERVER_ID = uuid.uuid4().hex[:12]

_jobs: dict[str, dict[str, Any]] = {}
_lock = threading.Lock()
# Job id and the part of the whole (0-1) the running code is responsible for. Follows run_in_threadpool.
_current: ContextVar[tuple[str, float, float] | None] = ContextVar("progress", default=None)


@contextmanager
def track(job: str) -> Iterator[None]:
    """Everything reported inside belongs to this job. Without an id nothing is recorded."""
    token = _current.set((job, 0.0, 1.0) if job else None)
    try:
        yield
    finally:
        _current.reset(token)
        with _lock:
            _jobs.pop(job, None)


@contextmanager
def part(start: float, end: float) -> Iterator[None]:
    """Reports inside cover only this share of the surrounding range."""
    current = _current.get()
    if current is None:
        yield
        return
    job, low, high = current
    token = _current.set((job, low + (high - low) * start, low + (high - low) * end))
    try:
        yield
    finally:
        _current.reset(token)


def report(done: float, message: str, until: float | None = None, seconds: float = 0) -> None:
    """Record that `done` (0-1) of the current range is finished.

    A step that cannot report from inside gives where it ends (`until`) and its expected duration, so the page
    can keep the bar moving. Does nothing outside `track`.
    """
    current = _current.get()
    if current is None:
        return
    job, low, high = current
    now = time.monotonic()
    state = {"done": low + (high - low) * done, "until": low + (high - low) * (done if until is None else until),
             "seconds": round(seconds, 1), "message": message, "at": now}
    with _lock:
        _jobs[job] = state
        for old in [k for k, v in _jobs.items() if now - v["at"] > _KEEP_SECONDS]:
            del _jobs[old]


def get(job: str) -> dict[str, Any] | None:
    with _lock:
        state = _jobs.get(job)
        return None if state is None else {k: v for k, v in state.items() if k != "at"}
