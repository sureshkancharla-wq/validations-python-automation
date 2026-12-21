"""Multiprocessing helper: ordered map over CPU cores, sized to the memory that is free."""

from __future__ import annotations

import ctypes
import logging
import os
import sys
from collections import deque
from concurrent.futures import ProcessPoolExecutor
from concurrent.futures.process import BrokenProcessPool
from typing import Any, Callable, Iterable, Iterator

logger = logging.getLogger(__name__)

MAX_WORKERS = 6
GB_PER_WORKER = 0.4            # interpreter + pandas + the columns being processed
MIN_CELLS = 2_000_000          # below this, starting processes costs more than it saves


def _free_gb() -> float | None:
    if sys.platform == "win32":
        class Status(ctypes.Structure):
            _fields_ = [("size", ctypes.c_ulong), ("load", ctypes.c_ulong)] + [
                (n, ctypes.c_ulonglong) for n in ("total", "free", "page", "page_free", "virt", "virt_free", "ext")]
        status = Status(size=ctypes.sizeof(Status))
        return status.free / 2**30 if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(status)) else None
    try:
        return os.sysconf("SC_AVPHYS_PAGES") * os.sysconf("SC_PAGE_SIZE") / 2**30
    except (ValueError, OSError, AttributeError):
        return None


def worker_count(cells: int) -> int:
    """Processes to use; 1 means run in this process. DATA_WORKERS overrides the automatic choice."""
    override = os.getenv("DATA_WORKERS", "")
    if override.isdigit():
        return max(1, int(override))
    if cells < MIN_CELLS:
        return 1
    free = _free_gb()
    by_memory = MAX_WORKERS if free is None else int(free / GB_PER_WORKER)
    return max(1, min(MAX_WORKERS, (os.cpu_count() or 2) - 1, by_memory))


def parallel_map(fn: Callable[[Any], Any], items: Iterable[Any], workers: int) -> Iterator[Any]:
    """Yield fn(item) in order. Few items are in flight at once, so large inputs are not all copied.

    fn must be a module-level function. If worker processes cannot run, the work continues in this process.
    """
    if workers <= 1:
        yield from map(fn, items)
        return
    source, pending = iter(items), deque()   # (item, future or None)
    pool: ProcessPoolExecutor | None = ProcessPoolExecutor(max_workers=workers)
    try:
        while True:
            while len(pending) < workers + 1:
                try:
                    item = next(source)
                except StopIteration:
                    break
                future = None
                if pool is not None:
                    try:
                        future = pool.submit(fn, item)
                    except (BrokenProcessPool, OSError):
                        pool = _give_up(pool)
                pending.append((item, future))
            if not pending:
                return
            item, future = pending.popleft()
            if future is not None and pool is not None:
                try:
                    result = future.result()
                except BrokenProcessPool:
                    pool = _give_up(pool)
                    result = fn(item)
            else:
                result = fn(item)
            yield result
    finally:
        if pool is not None:
            pool.shutdown(wait=True, cancel_futures=True)


def _give_up(pool: ProcessPoolExecutor) -> None:
    logger.warning("Worker processes stopped (often low memory); continuing in a single process")
    pool.shutdown(wait=False, cancel_futures=True)
