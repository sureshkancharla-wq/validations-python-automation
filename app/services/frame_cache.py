"""Disk cache of parsed uploads, so a large file is parsed once for profiling, duplicate check and pre-checks."""

from __future__ import annotations

import hashlib
import logging
import os
import pickle
from pathlib import Path
from typing import Any, Callable

from app.config import BASE_DIR

logger = logging.getLogger(__name__)

# Not below data/: that folder is served over HTTP
CACHE_DIR = BASE_DIR / ".frame_cache"
MIN_BYTES = 5 * 1024 * 1024   # smaller files parse quickly enough
KEEP = 2                      # most recent files kept on disk
_VERSION = "1"                # raise when the parsing rules change


def file_hash(content: bytes) -> str:
    return hashlib.sha256(content).hexdigest()


def _path(digest: str, suffix: str) -> Path:
    return CACHE_DIR / f"{_VERSION}_{digest}{suffix.replace('.', '_')}.pkl"


def load(digest: str, suffix: str) -> Any | None:
    """Parsed file from an earlier read, or None."""
    path = _path(digest, suffix)
    try:
        with path.open("rb") as handle:
            result = pickle.load(handle)  # only ever written by this module
        os.utime(path)
        return result
    except FileNotFoundError:
        return None
    except Exception:
        logger.warning("Ignoring unreadable cache file %s", path, exc_info=True)
        return None


def has(digest: str, suffix: str) -> bool:
    return _path(digest, suffix).exists()


def remove(digest: str) -> None:
    for path in CACHE_DIR.glob(f"*_{digest}_*.pkl"):
        path.unlink(missing_ok=True)


def cached(content: bytes, suffix: str, read: Callable[[], Any]) -> Any:
    if len(content) < MIN_BYTES:
        return read()
    digest = file_hash(content)
    if (hit := load(digest, suffix)) is not None:
        return hit
    path = _path(digest, suffix)

    result = read()
    try:
        CACHE_DIR.mkdir(exist_ok=True)
        partial = path.with_suffix(f".{os.getpid()}.tmp")
        with partial.open("wb") as handle:
            pickle.dump(result, handle, protocol=pickle.HIGHEST_PROTOCOL)
        os.replace(partial, path)
        _prune(CACHE_DIR)
    except OSError:
        logger.warning("Could not cache the parsed file", exc_info=True)
    return result


def _prune(folder: Path) -> None:
    files = sorted(folder.glob("*.pkl"), key=lambda p: p.stat().st_mtime, reverse=True)
    for old in files[KEEP:]:
        old.unlink(missing_ok=True)
