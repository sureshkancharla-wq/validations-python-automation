"""Cross-system match: are the records of one system (B, e.g. IFS customers) already in another (A, e.g. ECC)?

Generic for any master data compared on text: customers, vendors, materials, ... Each side holds any number of
files (txt / csv / Excel). A side is built from its main table(s), stacked when there are several with the same
layout (an export split into parts), plus tables joined to them (e.g. addresses). The user maps fields of A to
fields of B, each with a way of comparing (name, address, code, ...), a weight, and whether it describes the record
or a detail of it (the address), and its group. Every B row then gets the most similar A row and a status:

    exists        the record and its detail are in A: no need to load it
    new_detail    the record is in A, but this detail (address) is not: load only the detail
    other_record  the detail (address) is in A, but under a record whose name differs: a duplicate address?
    review        similar, not sure: a person decides
    new           not in A: load it

Fields are put in groups (Name; Address = street, city, region, country, postal code; ...). Every group gets its
own score, and combinations of a group's fields are tried, so one city written differently or a region only one
system holds does not hide an address that is otherwise the same.

Only rows that share a rare word or value are compared (blocking), so 100k x 100k rows take seconds, not hours.
"""

from __future__ import annotations

import csv
import io
import json
import heapq
import math
import re
import shutil
import threading
import time
import uuid
from collections import OrderedDict
from difflib import SequenceMatcher
from functools import lru_cache
from pathlib import Path
from typing import Any, Callable

import numpy as np
import pandas as pd

from app.config import DATA_DIR
from app.services import word_maps
from app.services import progress

MATCH_DIR = DATA_DIR / "match"
TEXT_SUFFIXES = (".csv", ".txt", ".tsv", ".dat", ".prn")
EXCEL_SUFFIXES = (".xlsx", ".xls", ".xlsm")
SUFFIXES = TEXT_SUFFIXES + EXCEL_SUFFIXES
METHODS = ("name", "address", "text", "exact", "code", "postcode", "number")
STATUSES = ("exists", "new_detail", "other_record", "review", "new")
# flow_score: "all" = a step picks the record by its own groups, the score is every group of the flow together on
# that record (a name found with another address is not found); "step" = the score is the step's groups only
DEFAULT_SETTINGS = {"match": 90, "review": 70, "flow_score": "all"}
FLOW_SCORES = ("all", "step")
READER = 2               # raised when text files are read differently: files read before are read again

_meta_lock = threading.Lock()


# ── Comparisons on disk: data/match/<id>/meta.json, files/, result.pkl ─────────────────────────────────────

def _dir(cid: str) -> Path:
    if not re.fullmatch(r"[0-9a-f]{12}", cid or ""):
        raise KeyError(cid)
    return MATCH_DIR / cid


def _side(label: str) -> dict[str, Any]:
    return {"label": label, "files": [], "main": [], "joins": [], "id_cols": []}


def create(name: str, label_a: str, label_b: str, project_id: str = "") -> dict[str, Any]:
    cid = uuid.uuid4().hex[:12]
    meta = {
        "id": cid, "name": name.strip() or "Comparison", "project_id": project_id, "created": time.time(),
        "sides": {"a": _side(label_a.strip() or "System A"), "b": _side(label_b.strip() or "System B")},
        "mapping": [], "settings": dict(DEFAULT_SETTINGS), "decisions": {}, "last_run": None,
    }
    (_dir(cid) / "files").mkdir(parents=True, exist_ok=True)
    save_meta(meta)
    return meta


def get(cid: str) -> dict[str, Any]:
    path = _dir(cid) / "meta.json"
    if not path.exists():
        raise KeyError(cid)
    return _postcodes(json.loads(path.read_text(encoding="utf-8")))


def _postcodes(meta: dict[str, Any]) -> dict[str, Any]:
    """A postal code field (PSTLZ, ZIP_CODE, ...) compared as a plain code is compared as a postal code, so ZIP+4
    counts partly (45869 ~ 45869-1288). Applied on every read and save: maps made before the postcode method, and
    pages still open from before, cannot bring the plain code back. "exact" stays possible for a strict compare."""
    meta.pop("postcode_method", None)
    for m in meta.get("mapping") or []:
        if m.get("method") == "code" and "postcode" in (_kind(m.get("a") or ""), _kind(m.get("b") or "")):
            m["method"] = "postcode"
    return meta


def save_meta(meta: dict[str, Any]) -> None:
    _postcodes(meta)
    with _meta_lock:
        path = _dir(meta["id"]) / "meta.json"
        tmp = path.with_suffix(".tmp")
        tmp.write_text(json.dumps(meta, indent=1, default=str), encoding="utf-8")
        tmp.replace(path)


def list_all(project_id: str = "") -> list[dict[str, Any]]:
    out = []
    if not MATCH_DIR.exists():
        return out
    for path in MATCH_DIR.glob("*/meta.json"):
        try:
            meta = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        if project_id and meta.get("project_id") not in ("", project_id):
            continue
        out.append({"id": meta["id"], "name": meta["name"], "created": meta["created"],
                    "labels": [meta["sides"]["a"]["label"], meta["sides"]["b"]["label"]],
                    "files": [len(meta["sides"][s]["files"]) for s in ("a", "b")],
                    "last_run": meta.get("last_run")})
    return sorted(out, key=lambda m: -m["created"])


def delete(cid: str) -> None:
    folder = _dir(cid)
    _forget(cid)
    if folder.exists():
        shutil.rmtree(folder)


# ── Reading files ─────────────────────────────────────────────────────────────────────────────────────────

def _decode(content: bytes) -> str:
    for encoding in ("utf-8-sig", "cp1252"):      # Windows / SAP exports that are not UTF-8 are nearly always cp1252
        try:
            return content.decode(encoding)
        except UnicodeDecodeError:
            pass
    try:
        from charset_normalizer import from_bytes
        best = from_bytes(content[: 2 * 2**20]).best()
        if best is not None and best.encoding:
            return content.decode(best.encoding, errors="replace")
    except Exception:
        pass
    return content.decode("cp1252", errors="replace")


_RULE_LINE = re.compile(r"^[\s\-=_|+*]*$")       # SAP list output: ------ and |----|----| lines
csv.field_size_limit(2**31 - 1)                  # a long text value is no error (the default stops at 128 KB)
_RUNAWAY_BREAKS = 20                             # a quoted value spanning more lines than this is a stray quote
_DELIMITERS = ("\t", "|", ";", ",")


def _widths(sample: str, delimiter: str) -> list[int]:
    """Fields per record as a CSV parser reads them: commas inside "quoted, values" and line breaks inside quotes
    do not split a field."""
    try:
        return [len(r) for r in csv.reader(io.StringIO(sample), delimiter=delimiter, quotechar='"')][:-1] or [1]
    except csv.Error:
        return [1]


def _delimiter(sample: str) -> str | None:
    best, best_score = None, 0.0
    for d in _DELIMITERS:
        if d not in sample:
            continue
        widths = _widths(sample, d)
        common = max(set(widths), key=widths.count)
        if common < 2:
            continue
        share = widths.count(common) / len(widths)
        score = share * (1 + min(common, 50) / 50)
        if share >= 0.6 and score > best_score:
            best, best_score = d, score
    return best


def _unique(names: list[str]) -> list[str]:
    seen: dict[str, int] = {}
    out = []
    for i, n in enumerate(names):
        n = n.strip() or f"Column{i + 1}"
        if n in seen:
            seen[n] += 1
            n = f"{n}_{seen[n]}"
        else:
            seen[n] = 1
        out.append(n)
    return out


def _records(lines: list[str], delimiter: str, common: int) -> list[list[str]]:
    """Records of the file. Quotes around values ("Smith, John") are understood. A quote that is never closed (a name
    like 24" PIPES at the start of a value, or a cut-off export) would make the rest of the file one value: then
    every line is read on its own, so a stray quote spoils nothing beyond its own line."""
    try:
        rows = list(csv.reader(io.StringIO("\n".join(lines)), delimiter=delimiter, quotechar='"'))
        runaway = any("\n" in f and (len(r) != common or f.count("\n") > _RUNAWAY_BREAKS
                                     or f.count(delimiter) >= max(1, common - 1))    # it swallowed a whole record
                      for r in rows for f in r)
    except csv.Error:
        rows, runaway = [], True
    if not runaway:
        return rows
    out = []
    for line in lines:
        r = next(csv.reader([line], delimiter=delimiter, quotechar='"'), [])
        if len(r) != common:                     # the quote is part of the value: split on the delimiter only
            plain = [f.strip() for f in line.split(delimiter)]
            plain = [f[1:-1] if len(f) > 1 and f[0] == f[-1] == '"' else f for f in plain]
            if abs(len(plain) - common) < abs(len(r) - common):
                r = plain
        out.append(r)
    return out


def read_text_table(content: bytes) -> pd.DataFrame:
    """A delimited text file: tab, |, ; or , found from the lines themselves. SAP list exports (| around every
    line, ------ rules, title lines above the header) are understood. Every value stays text; padding is removed."""
    text = _decode(content)
    lines = [line for line in text.splitlines() if line.strip() and not _RULE_LINE.match(line)]
    if not lines:
        return pd.DataFrame()
    sample = "\n".join(lines[:300]) + "\n"
    delimiter = _delimiter(sample)
    if delimiter is None:                        # one column, or fixed width
        try:
            df = pd.read_fwf(io.StringIO("\n".join(lines)), dtype=str)
            if df.shape[1] > 1:
                df.columns = _unique([str(c) for c in df.columns])
                return df
        except Exception:
            pass
        return pd.DataFrame({lines[0].strip(): [line.strip() for line in lines[1:]]})
    widths = _widths(sample, delimiter)
    common = max(set(widths), key=widths.count)
    rows = _records(lines, delimiter, common)
    start = next((i for i, r in enumerate(rows) if len(r) == common), 0)   # title lines above the header are skipped
    rows = rows[start:]
    framed = delimiter == "|" and all(r and not r[0].strip() and not r[-1].strip() for r in rows[:20] if len(r) > 1)
    if framed:
        rows = [r[1:-1] if len(r) > 1 else r for r in rows]
    header = _unique([c.strip() for c in rows[0]])
    width = len(header)
    data = [(r + [""] * width)[:width] for r in rows[1:]]
    if data and [c.strip() for c in data[0]] == [h.strip() for h in rows[0][:width]]:
        data = data[1:]                          # a header repeated on every page of a list export
    df = pd.DataFrame(data, columns=header, dtype=object)
    df = df.apply(lambda col: col.str.strip()).replace("", np.nan).dropna(how="all")
    return df[[c for c in df.columns if not (c.startswith("Column") and df[c].isna().all())]]


def read_file(path: Path) -> dict[str, pd.DataFrame]:
    """Tables of a file by sheet name ("" for a text file). Values are kept as text."""
    suffix = path.suffix.lower()
    if suffix in TEXT_SUFFIXES:
        frames = {"": read_text_table(path.read_bytes())}
    elif suffix in EXCEL_SUFFIXES:
        from app.services.eda_service import load_frames
        frames, _ = load_frames(path.read_bytes(), path.name if suffix != ".xlsm" else path.stem + ".xlsx")
    else:
        raise ValueError(f"Unsupported file type {suffix}. Use txt, csv, tsv or Excel.")
    out = {}
    for name, df in frames.items():
        df = df.dropna(how="all")
        df.columns = _unique([str(c) for c in df.columns])
        if len(df.columns):
            out[str(name)] = df.reset_index(drop=True)
    return out


_frames: "OrderedDict[str, dict[str, pd.DataFrame]]" = OrderedDict()
_frames_lock = threading.Lock()
_KEEP_FILES = 6


def _describe(filename: str, fid: str, frames: dict[str, pd.DataFrame]) -> list[dict[str, Any]]:
    stem = re.sub(r"[^A-Za-z0-9_]+", "_", Path(filename).stem).strip("_") or fid
    tables = []
    for sheet, df in frames.items():
        label = filename if (not sheet or len(frames) == 1) else f"{filename} › {sheet}"
        prefix = stem if (not sheet or len(frames) == 1) else re.sub(r"[^A-Za-z0-9_]+", "_", sheet).strip("_") or stem
        tables.append({"id": f"{fid}:{sheet}", "label": label, "prefix": prefix,
                       "rows": int(len(df)), "columns": list(df.columns)})
    return tables


def reread_old_files(cid: str) -> dict[str, Any]:
    """Read again the text files stored before the reader changed (e.g. quoted CSV read as one column), and drop
    settings that name columns which no longer exist."""
    meta = get(cid)
    changed = False
    for s in meta["sides"].values():
        for f in s["files"]:
            if f.get("reader") == READER or Path(f["stored"]).suffix.lower() not in TEXT_SUFFIXES:
                continue
            path = _dir(cid) / "files" / f["stored"]
            with _frames_lock:
                _frames.pop(str(path), None)
            try:
                f["tables"] = _describe(f["filename"], f["id"], _file_frames(path))
            except Exception:
                continue
            f["reader"] = READER
            changed = True
        if changed:
            tables = _tables(s)
            s["main"] = [t for t in s["main"] if t in tables] or list(tables)[:1]
            columns = {c for t in s["main"] for c in tables[t]["columns"]}
            columns |= {f"{tables[j['table']]['prefix']}.{c}" for j in s["joins"] if j.get("table") in tables
                        for c in tables[j["table"]]["columns"]}
            s["id_cols"] = [c for c in s["id_cols"] if c in columns] or [c for c in tables[s["main"][0]]["columns"][:1]] if s["main"] else []
    if changed:
        save_meta(meta)
        _forget(cid)
    return meta


def _file_frames(path: Path) -> dict[str, pd.DataFrame]:
    key = str(path)
    with _frames_lock:
        if key in _frames:
            _frames.move_to_end(key)
            return _frames[key]
    frames = read_file(path)
    with _frames_lock:
        _frames[key] = frames
        while len(_frames) > _KEEP_FILES:
            _frames.popitem(last=False)
    return frames


def add_files(cid: str, side: str, files: list[tuple[str, bytes]]) -> dict[str, Any]:
    """Store uploaded files on one side and list their tables. A file that cannot be read is refused alone."""
    meta = get(cid)
    if side not in ("a", "b"):
        raise ValueError("side must be a or b")
    errors = []
    for filename, content in files:
        suffix = Path(filename).suffix.lower()
        if suffix not in SUFFIXES:
            errors.append(f"{filename}: unsupported type (use txt, csv, tsv or Excel)")
            continue
        fid = uuid.uuid4().hex[:8]
        path = _dir(cid) / "files" / f"{fid}{suffix}"
        path.write_bytes(content)
        try:
            frames = _file_frames(path)
        except Exception as exc:
            path.unlink(missing_ok=True)
            errors.append(f"{filename}: {exc}")
            continue
        if not frames:
            path.unlink(missing_ok=True)
            errors.append(f"{filename}: no table found")
            continue
        tables = _describe(filename, fid, frames)
        entry = {"id": fid, "filename": filename, "stored": path.name, "size": len(content), "tables": tables,
                 "reader": READER}
        meta["sides"][side]["files"].append(entry)
        if not meta["sides"][side]["main"]:
            meta["sides"][side]["main"] = [tables[0]["id"]]
            meta["sides"][side]["id_cols"] = tables[0]["columns"][:1]
    save_meta(meta)
    _forget(cid)
    return {"meta": meta, "errors": errors}


def remove_file(cid: str, side: str, fid: str) -> dict[str, Any]:
    meta = get(cid)
    s = meta["sides"][side]
    gone = [f for f in s["files"] if f["id"] == fid]
    s["files"] = [f for f in s["files"] if f["id"] != fid]
    ids = {t["id"] for f in gone for t in f["tables"]}
    s["main"] = [t for t in s["main"] if t not in ids]
    s["joins"] = [j for j in s["joins"] if j.get("table") not in ids]
    if not s["main"] and s["files"]:
        s["main"] = [s["files"][0]["tables"][0]["id"]]
    for f in gone:
        (_dir(cid) / "files" / f["stored"]).unlink(missing_ok=True)
    save_meta(meta)
    _forget(cid)
    return meta


# ── One side as a single table: main tables stacked, other tables joined ─────────────────────────────────────

def _tables(side: dict[str, Any]) -> dict[str, dict[str, Any]]:
    return {t["id"]: {**t, "stored": f["stored"]} for f in side["files"] for t in f["tables"]}


def _table_frame(cid: str, table: dict[str, Any]) -> pd.DataFrame:
    sheet = table["id"].split(":", 1)[1]
    frames = _file_frames(_dir(cid) / "files" / table["stored"])
    if sheet not in frames:
        raise ValueError(f"Table {table['label']} is no longer in its file")
    return frames[sheet]


def _setup_key(side: dict[str, Any]) -> str:
    return json.dumps([side["main"], side["joins"], [f["id"] for f in side["files"]]], sort_keys=True)


_datasets: "OrderedDict[tuple[str, str, str], pd.DataFrame]" = OrderedDict()
_datasets_lock = threading.Lock()


def _forget(cid: str) -> None:
    with _datasets_lock:
        for key in [k for k in _datasets if k[0] == cid]:
            del _datasets[key]
    with _join_lock:
        for key in [k for k in _join_cache if k[0] == cid]:
            del _join_cache[key]


def dataset(cid: str, meta: dict[str, Any], side: str) -> pd.DataFrame:
    """Rows of one side with columns _source and _line (where each row came from)."""
    s = meta["sides"][side]
    key = (cid, side, _setup_key(s))
    with _datasets_lock:
        if key in _datasets:
            _datasets.move_to_end(key)
            return _datasets[key]
    data = _build(cid, s)
    with _datasets_lock:
        _datasets[key] = data
        while len(_datasets) > 4:
            _datasets.popitem(last=False)
    return data


def _build(cid: str, s: dict[str, Any]) -> pd.DataFrame:
    tables = _tables(s)
    main = [t for t in s["main"] if t in tables] or list(tables)[:1]
    if not main:
        return pd.DataFrame(columns=["_source", "_line"])
    parts = []
    for tid in main:
        df = _table_frame(cid, tables[tid]).copy()
        df["_source"] = tables[tid]["label"]
        df["_line"] = np.arange(len(df)) + 2
        parts.append(df)
    data = pd.concat(parts, ignore_index=True, sort=False) if len(parts) > 1 else parts[0]
    for j in s["joins"]:
        if j.get("table") not in tables or not j.get("left") or not j.get("right"):
            continue
        t = tables[j["table"]]
        right = _table_frame(cid, t)
        if j["left"] not in data.columns or j["right"] not in right.columns:
            continue
        right = right.add_prefix(f"{t['prefix']}.")
        rkey = f"{t['prefix']}.{j['right']}"
        data = data.assign(_jl=normalize(data[j["left"]], "code").to_numpy())
        right = right.assign(_jr=normalize(right[rkey], "code").to_numpy())
        right = right[right["_jr"] != ""]
        data = data.merge(right, how="left", left_on="_jl", right_on="_jr").drop(columns=["_jl", "_jr"])
    return data.reset_index(drop=True)


# ── Is a join right? How the rows of the main table find rows of the joined table ─────────────────────────

JOIN_SHOWS = ("all", "found", "several", "not_found", "no_key")
_JOIN_ROWS_EACH = 20                     # joined rows shown for one main row at most
_join_cache: "OrderedDict[tuple, dict[str, Any]]" = OrderedDict()
_join_lock = threading.Lock()


def _join_keys(cid: str, s: dict[str, Any], j: dict[str, Any]) -> dict[str, Any]:
    tables = _tables(s)
    t = tables[j["table"]]
    key = (cid, json.dumps([s["main"], [f["id"] for f in s["files"]]], sort_keys=True), j["table"], j["left"], j["right"])
    with _join_lock:
        if key in _join_cache:
            _join_cache.move_to_end(key)
            return _join_cache[key]
    base = _build(cid, {**s, "joins": []})          # join keys are columns of the main table(s)
    right = _table_frame(cid, t)
    if j["left"] not in base.columns:
        raise ValueError(f"{j['left']} is not a column of the main table")
    if j["right"] not in right.columns:
        raise ValueError(f"{j['right']} is not a column of {t['label']}")
    lkey = normalize(base[j["left"]], "code")
    rkey = normalize(right[j["right"]], "code")
    counts = rkey[rkey != ""].value_counts()
    has = (lkey != "").to_numpy()
    n = lkey.map(counts).fillna(0).astype(int).to_numpy().copy()
    n[~has] = 0
    out = {"table": t, "base": base, "right": right, "lkey": lkey, "rkey": rkey, "counts": counts, "has": has, "n": n}
    with _join_lock:
        _join_cache[key] = out
        while len(_join_cache) > 4:
            _join_cache.popitem(last=False)
    return out


def _examples(values: pd.Series, k: int = 4) -> list[str]:
    return [v for v in dict.fromkeys(_as_text(values.head(5000))) if v.strip()][:k]


def _better_column(lkey: pd.Series, base: pd.DataFrame, rkey: pd.Series, right: pd.DataFrame,
                   j: dict[str, Any], found: int) -> dict[str, Any] | None:
    """Another column pair that links more rows, looked for in a sample of both tables."""
    lset, rset = set(lkey[lkey != ""].unique()), set(rkey[rkey != ""].unique())
    tries = []
    rs = right.head(5000)
    for c in rs.columns:
        if c != j["right"]:
            v = normalize(rs[c], "code")
            v = v[v != ""]
            if len(v):
                tries.append((float(v.isin(lset).mean()), "right", c))
    bs = base.drop(columns=["_source", "_line"], errors="ignore").head(5000)
    for c in bs.columns:
        if c != j["left"]:
            v = normalize(bs[c], "code")
            v = v[v != ""]
            if len(v):
                tries.append((float(v.isin(rset).mean()), "left", c))
    best = None
    for share, which, c in sorted(tries, reverse=True)[:3]:
        if share < 0.3:
            break
        if which == "right":
            hit = int(lkey.isin(set(normalize(right[c], "code")) - {""}).sum())
            pair = {"left": j["left"], "right": c}
        else:
            hit = int(normalize(base[c], "code").isin(rset).sum())
            pair = {"left": c, "right": j["right"]}
        if hit > found and (best is None or hit > best["found"]):
            best = {**pair, "found": hit}
    return best


def join_check(cid: str, meta: dict[str, Any], side: str, k: int, fields: list[str] | None = None,
               show: str = "all", offset: int = 0, limit: int = 50) -> dict[str, Any]:
    """Join k of a side checked: main rows that find one row, several rows or none in the joined table, rows of
    the joined table no main row uses, a verdict, and the joined rows with the chosen fields."""
    s = meta["sides"][side]
    if not 0 <= k < len(s["joins"]):
        raise ValueError("That join is not there any more")
    j = s["joins"][k]
    if j.get("table") not in _tables(s) or not j.get("left") or not j.get("right"):
        raise ValueError("Pick the table and both columns of the join first")
    d = _join_keys(cid, s, j)
    t, base, right, lkey, rkey, counts, has, n = (d[x] for x in ("table", "base", "right", "lkey", "rkey", "counts", "has", "n"))
    prefix = f"{t['prefix']}."
    used = (rkey != "") & rkey.isin(set(lkey[has].unique()))
    keyed = int(has.sum())
    st = {
        "main_rows": len(base), "keyed": keyed, "no_key": len(base) - keyed,
        "found": int((n == 1).sum()), "several": int((n > 1).sum()), "not_found": int((has & (n == 0)).sum()),
        "rows_after": int(np.maximum(n, 1).sum()), "max_each": int(n.max()) if len(n) else 0,
        "table_rows": len(right), "table_no_key": int((rkey == "").sum()),
        "table_used": int(used.sum()), "table_unused": int(((rkey != "") & ~used).sum()),
        "table_keys_repeated": int((counts > 1).sum()),
    }
    linked = st["found"] + st["several"]
    share = linked / keyed if keyed else 0.0
    st["linked_pct"] = round(100 * share, 1)
    L, R, T = j["left"], j["right"], t["label"]
    notes: list[str] = []
    level = "ok"
    if not keyed:
        level = "bad"
        notes.append(f"{L} is empty in every row of the main table: nothing can be joined.")
    elif not linked:
        level = "bad"
        notes.append(f"No row links: no {L} value of the main table is in {R} of {T}. "
                     f"{L} looks like {', '.join(_examples(base[L])) or '–'}; {R} looks like {', '.join(_examples(right[R])) or '–'}.")
    elif share < 0.5:
        level = "bad"
        notes.append(f"Only {st['linked_pct']:g}% of the rows with a value in {L} find a row of {T}: probably not the columns that link the two.")
    elif share < 0.9:
        level = "warn"
        notes.append(f"{st['linked_pct']:g}% of the rows with a value in {L} find a row of {T}; {st['not_found']:,} do not.")
    else:
        notes.append(f"{st['linked_pct']:g}% of the rows with a value in {L} find a row of {T}.")
    if st["several"]:
        grow = st["rows_after"] / max(1, len(base))
        if st["max_each"] > 50 or grow > 3:
            level = "bad"
            notes.append(f"{st['several']:,} rows find several rows (up to {st['max_each']:,}): {len(base):,} rows become "
                         f"{st['rows_after']:,}. {R} repeats a lot in {T}, so it is probably not a key.")
        else:
            level = "warn" if level == "ok" and grow > 1.5 else level
            notes.append(f"{st['several']:,} rows find more than one row of {T} (up to {st['max_each']:,}): each becomes one row per "
                         f"{T} row, {len(base):,} rows become {st['rows_after']:,}. Right for addresses (one row per address), "
                         f"wrong if {T} should have one row per record.")
    if st["no_key"]:
        notes.append(f"{st['no_key']:,} rows have no value in {L}: they get no {T} fields.")
    if st["table_unused"]:
        notes.append(f"{st['table_unused']:,} of {st['table_rows']:,} {T} rows link to no main row: they are left out.")
    better = _better_column(lkey, base, rkey, right, j, linked) if level == "bad" and keyed else None

    # the joined rows, page by page (pages count main rows)
    masks = {"all": np.ones(len(base), bool), "found": n == 1, "several": n > 1,
             "not_found": has & (n == 0), "no_key": ~has}
    idx = np.flatnonzero(masks.get(show, masks["all"]))
    page = idx[offset:offset + limit]
    main_cols = [c for c in base.columns if c not in ("_source", "_line")]
    table_cols = [prefix + c for c in right.columns]
    if not fields:                       # record id, the two keys, then the compared fields of the joined table
        mine = list(dict.fromkeys(m[side] for m in meta.get("mapping") or [] if (m.get(side) or "").startswith(prefix)))
        filled = [prefix + c for c in right.columns if c != R and right[c].notna().head(2000).any()]
        fields = [c for c in s.get("id_cols") or [] if c in main_cols] + [L, prefix + R] + (mine[:5] or filled[:4])
    fields = [f for f in dict.fromkeys(fields) if f in main_cols or f in table_cols]
    part = base.iloc[page].assign(_jl=lkey.iloc[page].to_numpy(), _row=page)
    want = set(part["_jl"]) - {""}
    rp = right[rkey.isin(want).to_numpy()].add_prefix(prefix)
    rp = rp.assign(_jr=rkey[rkey.isin(want)].to_numpy())
    rp = rp.groupby("_jr", sort=False).head(_JOIN_ROWS_EACH)
    merged = part.merge(rp, how="left", left_on="_jl", right_on="_jr", sort=False)
    texts = {f: _as_text(merged[f]) for f in fields}
    rows = []
    for i, (r, src, line) in enumerate(zip(merged["_row"].tolist(), merged["_source"].tolist(), merged["_line"].tolist())):
        rows.append({"row": int(r), "source": src, "line": int(line), "links": int(n[r]), "no_key": not bool(has[r]),
                     "values": [texts[f][i] for f in fields]})
    return {"join": {**j, "table_label": T, "prefix": prefix}, "stats": st, "level": level, "notes": notes,
            "better": better, "fields": fields, "main_cols": main_cols, "table_cols": table_cols,
            "show": show if show in masks else "all", "total": len(idx), "offset": offset, "limit": limit,
            "rows": rows, "each_max": _JOIN_ROWS_EACH}


def data_columns(df: pd.DataFrame) -> list[str]:
    return [c for c in df.columns if c not in ("_source", "_line")]


# ── Making values comparable ────────────────────────────────────────────────────────────────────────────────

_GLUED_STREET = re.compile(r"(?<=[A-Z])(?:STRASSE|STRAAT|STR)\b")   # HAUPTSTRASSE -> HAUPT ST


def _as_text(values: pd.Series) -> list[str]:
    out = []
    for v in values.tolist():
        if v is None or (isinstance(v, float) and v != v):
            out.append("")
        elif isinstance(v, float) and v.is_integer():
            out.append(str(int(v)))                # 12345.0 read from Excel is the code 12345
        else:
            out.append(str(v))
    return out


def _base(texts: list[str]) -> pd.Series:
    s = pd.Series(texts, dtype=object).str.replace("ß", "SS", regex=False)
    s = s.str.normalize("NFKD").str.encode("ascii", "ignore").str.decode("ascii").str.upper()
    return s.str.replace(r"[^A-Z0-9]+", " ", regex=True).str.strip()


def _no_zeros(s: pd.Series) -> pd.Series:
    digits = s.str.fullmatch(r"\d+")
    return s.where(~digits, s.str.lstrip("0").replace("", "0"))


def normalize(values: pd.Series, method: str) -> pd.Series:
    """Text of each value as it is compared: case, accents, punctuation and spacing do not matter."""
    texts = _as_text(values)
    if method == "exact":
        s = pd.Series(texts, dtype=object).str.replace(r"[\u200b\u200c\u200d\ufeff]", "", regex=True)  # zero-width
        s = s.str.replace(r"\s+", " ", regex=True).str.strip().str.upper()        # any spacing: one space
        return _no_zeros(s).where(s != "", "")
    s = _base(texts)
    if method == "code":
        return _no_zeros(s.str.replace(" ", "", regex=False)).where(s != "", "")
    if method == "postcode":                     # parts kept apart: 45869-1288 is "45869 1288"; 04532 == 4532
        s = s.str.replace(r"\s+", " ", regex=True).str.strip()
        return s.str.replace(r"^0+(?=\d)", "", regex=True)
    if method == "number":
        d = pd.Series(texts, dtype=object).str.replace(r"\D+", "", regex=True).str.lstrip("0")
        return d.str[-9:]                          # phone numbers: +49 30 1234567 == 030 1234567
    s = s.str.replace(r"\s+", " ", regex=True).str.strip()
    # name: LIMITED == LTD (left out), INTERNATIONAL == INTL; address: MT == MOUNT, STREET == ST;
    # text (city): only St, Mt, Ft and directions
    if method == "address":
        s = s.str.replace(_GLUED_STREET, " ST", regex=True)                       # HAUPTSTRASSE: HAUPT ST
    mapped = word_maps.mapper(method)
    return s.map(mapped) if mapped else s


FUZZY = ("name", "address", "text")


@lru_cache(maxsize=500_000)
def _word_sim(x: str, y: str) -> float:
    """Two words: 1 when equal; a typo (MAMAKAAN ~ MAMKAAN) counts nearly whole; different words count nothing.
    Numbers are equal or not."""
    if x == y:
        return 1.0
    if x.isdigit() or y.isdigit() or abs(len(x) - len(y)) > 2 or min(len(x), len(y)) < 3:
        return 0.0
    # letters in common bound the ratio from above (difflib's quick_ratio): most pairs stop here, cheaply
    if 2 * sum(min(x.count(c), y.count(c)) for c in set(x)) < 0.8 * (len(x) + len(y)):
        return 0.0
    r = SequenceMatcher(None, x, y, autojunk=False).ratio()
    return r if r >= 0.8 else 0.0


@lru_cache(maxsize=500_000)
def _mapped_sim(x: str, y: str, method: str) -> float:
    """_word_sim, and for a mapped word the best over the ways it is written: HARMA ~ PHARMA (PHARMACEUTICALS)."""
    s = _word_sim(x, y)
    if s:
        return s
    forms = word_maps.forms(method)
    return word_maps.form_sim(x, y, method, _word_sim) if (x in forms or y in forms) else 0.0


word_maps.on_change(_mapped_sim.cache_clear)


Weight = Callable[[str], float]


_POSTCODE_PART = 0.5             # postal codes with the same main part only: a partial match


def _postcode_sim(a: str, b: str) -> float:
    """Postal codes: the same code without spaces is equal (SW1A1AA == SW1A 1AA). The same main part, but one side
    lacks the extension or has another one, is a partial match, 0.5: 45869 ~ 45869-1288 (ZIP+4), 45869 ~ 458691288,
    45869-1288 ~ 45869-1299, SW1A ~ SW1A 1AA. Anything else differs."""
    if a.replace(" ", "") == b.replace(" ", ""):
        return 1.0
    return _POSTCODE_PART if _postcode_head(a) == _postcode_head(b) else 0.0


def _postcode_head(v: str) -> str:
    """The main part of a postal code: 45869 of 45869 1288 and of 458691288, SW1A of SW1A 1AA."""
    head = v.split(" ", 1)[0] if v else v
    return head[:5] if len(head) == 9 and head.isdigit() else head


def similarity(a: str, b: str, method: str, weight: Weight | None = None) -> float:
    """0-1. Codes and numbers are equal or not. Names, addresses and texts are compared word by word, in any
    order: every word is paired with its most similar word on the other side. `weight` gives rare words more say
    than common ones (STEEL, TRADERS, STREET), so SHARMA STEEL and VERMA STEEL are not the same company.
    Different house numbers make two addresses different whatever the street name."""
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    if method == "postcode":
        return _postcode_sim(a, b)
    if method not in FUZZY:
        if method == "number" and min(len(a), len(b)) >= 7 and (a.endswith(b) or b.endswith(a)):
            return 1.0
        return 0.0
    if a.replace(" ", "") == b.replace(" ", ""):
        return 1.0                                 # MAMA KAAN == MAMAKAAN
    sa, sb = set(a.split()), set(b.split())
    forms = word_maps.forms(method)                # mapped words: also compared as they are written otherwise
    mapped = bool(forms) and not (forms.keys().isdisjoint(sa) and forms.keys().isdisjoint(sb))
    if mapped and not word_maps.spaceless(a, method).isdisjoint(word_maps.spaceless(b, method)):
        return 1.0                                 # GOPOPHARMA == GOPO PHARMA (PHARMACEUTICALS)
    w = weight or (lambda _word: 1.0)
    got = total = 0.0
    for words, others in ((sa, sb), (sb, sa)):
        for x in words:
            wx = w(x)
            total += wx
            if x in others:
                got += wx
            elif mapped:
                got += wx * max((_mapped_sim(x, y, method) for y in others), default=0.0)
            else:
                got += wx * max((_word_sim(x, y) for y in others), default=0.0)
    sim = got / total if total else 0.0
    na, nb = {t for t in sa if t.isdigit()}, {t for t in sb if t.isdigit()}
    if na and nb and not (na & nb):
        sim *= 0.6
    return sim


def word_weights(values: list[list[str]]) -> dict[str, float]:
    """Weight of each word of a field from how many values hold it (both systems): rare words weigh most."""
    counts: dict[str, int] = {}
    n = 0
    for column in values:
        for v in column:
            if v:
                n += 1
                for word in set(v.split()):
                    counts[word] = counts.get(word, 0) + 1
    return {word: math.log((n + 1) / (c + 1)) + 0.5 for word, c in counts.items()} | {"": math.log(n + 2) + 0.5}


def _weigher(table: dict[str, float] | None) -> Weight | None:
    if not table:
        return None
    rare = table.get("", 1.0)
    return lambda word: table.get(word, rare)


# ── Field kinds, groups and the field map ──────────────────────────────────────────────────────────────────

# kind: (names, method, weight, key)
_KINDS: dict[str, tuple[set[str], str, int, bool]] = {
    "name": ({"NAME", "NAME1", "NAMEORG1", "CUSTOMERNAME", "CUSTNAME", "VENDORNAME", "SUPPLIERNAME", "COMPANY",
              "COMPANYNAME", "COMPANYNAME1", "COMPANYNAME2", "BUNAME", "MCOD1", "PARTNERNAME", "ACCOUNTNAME",
              "FIRMNAME", "BUSINESSNAME", "NAME1TEXT", "SUPPLIER", "CUSTOMER"}, "name", 5, False),
    "name2": ({"NAME2", "NAMEORG2", "NAMECO", "NAME3", "NAMEORG3"}, "name", 1, False),
    "street": ({"STRAS", "STREET", "ADDRESS", "ADDRESS1", "ADDRESSLINE1", "ADDR1", "STREETADDRESS", "STRSUPPL1",
                "ADDRESSLINE", "STREET1", "LINE1"}, "address", 3, False),
    "street2": ({"ADDRESS2", "ADDRESSLINE2", "ADDR2", "STRSUPPL2", "STREET2", "LINE2"}, "address", 1, False),
    "house": ({"HOUSENUM1", "HOUSENO", "HAUSN", "HOUSENUMBER", "HNO"}, "code", 1, False),
    "postcode": ({"PSTLZ", "POSTCODE1", "ZIP", "ZIPCODE", "POSTCODE", "POSTALCODE", "PLZ", "PINCODE"},
                 "postcode", 2, False),
    "city": ({"ORT01", "CITY", "CITY1", "TOWN", "MCOD3", "LOCATION"}, "text", 1, False),
    "region": ({"REGIO", "REGION", "REGIONCODE", "STATE", "COUNTY", "PROVINCE", "STATECODE"}, "exact", 1, False),
    "country": ({"LAND1", "COUNTRY", "COUNTRYCODE", "COUNTRYKEY", "COUNTRYID"}, "exact", 1, False),
    "tax": ({"STCEG", "VAT", "VATNO", "VATNUMBER", "VATREGNO", "VATID", "TAXID", "TAXNUMBER", "TAXNO", "STCD1",
             "STCD2", "STCD3", "GSTIN", "GSTNO", "PAN", "EIN", "TAXREGNO"}, "code", 3, True),
    "phone": ({"TELF1", "TELNUMBER", "PHONE", "PHONENO", "TELEPHONE", "MOBILE", "TEL", "PHONENUMBER"},
              "number", 1, False),
    "email": ({"SMTPADDR", "EMAIL", "EMAILADDRESS", "MAIL", "EMAILID"}, "exact", 1, False),
    "legacy": ({"ALTKN", "OLDNUMBER", "LEGACYID", "LEGACYNO", "EXTERNALID", "OLDID", "PREVIOUSACCOUNT"},
               "code", 3, True),
}
GROUP_OF_KIND = {"name": "Name", "name2": "Name", "street": "Address", "street2": "Address", "house": "Address",
                 "postcode": "Address", "city": "Address", "region": "Address", "country": "Address",
                 "tax": "Tax & IDs", "legacy": "Tax & IDs", "phone": "Contact", "email": "Contact"}
DEFAULT_ROLES = {"Name": "record", "Address": "detail", "Tax & IDs": "record", "Contact": "record"}
_GROUP_ORDER = ["Name", "Tax & IDs", "Address", "Contact"]


def _name_key(column: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", column.rsplit(".", 1)[-1].upper())


def _kind(column: str) -> str | None:
    key = _name_key(column)
    for k, (names, *_rest) in _KINDS.items():
        if key in names:
            return k
    return None


def pair_group(m: dict[str, Any]) -> str:
    """The group of a field pair; pairs saved before groups existed get one from their kind."""
    if m.get("group"):
        return str(m["group"])
    k = _kind(m.get("a") or "") or _kind(m.get("b") or "")
    if k:
        return GROUP_OF_KIND[k]
    return "Address" if m.get("part") == "detail" else "Other"


def groups_of(meta: dict[str, Any]) -> list[dict[str, str]]:
    """Groups in their order, each with its role: `record` groups tell whether the record exists (name, tax
    number), `detail` groups whether this detail of it exists (address). Groups used by a pair are always there."""
    out, seen = [], set()
    for g in meta.get("groups") or []:
        name = str(g.get("name") or "").strip()
        if name and name not in seen:
            seen.add(name)
            out.append({"name": name, "role": "detail" if g.get("role") == "detail" else "record"})
    for m in meta.get("mapping") or []:
        name = pair_group(m)
        if name not in seen:
            seen.add(name)
            out.append({"name": name, "role": DEFAULT_ROLES.get(name, "detail" if m.get("part") == "detail" else "record")})
    return out


def _guess_method(values: pd.Series) -> str:
    text = pd.Series(_as_text(values.dropna().head(500)), dtype=object).str.strip()
    text = text[text != ""]
    if text.empty:
        return "text"
    if text.str.fullmatch(r"[\d\s+\-/().]+").mean() > 0.9:
        return "code" if text.str.len().median() < 8 else "number"
    if text.str.contains(" ").mean() > 0.5 and text.str.len().median() > 8:
        return "text"
    return "exact"


def column_info(df: pd.DataFrame, meanings: dict[str, str] | None = None) -> list[dict[str, Any]]:
    meanings = meanings or {}
    out = []
    n = len(df) or 1
    for c in data_columns(df):
        filled = df[c].dropna()
        filled = filled[filled.astype(str).str.strip() != ""]
        sample = list(dict.fromkeys(_as_text(filled.head(200))))[:4]
        out.append({"name": c, "fill": round(100 * len(filled) / n, 1), "sample": [s[:50] for s in sample],
                    "meaning": meanings.get(c.rsplit(".", 1)[-1], "")})
    return out


def _value_set(values: pd.Series, limit: int = 20_000) -> set[str]:
    norm = normalize(values.head(limit), "text")
    return set(norm[norm != ""].tolist()[:limit])


def describe_pair(a: pd.DataFrame, ca: str, cb: str, why: str = "", score: float = 1.0,
                  a_set: set[str] | None = None) -> dict[str, Any]:
    """Method, weight, key and group of a pair of columns, from their kind (or, when unknown, their values)."""
    k = _kind(ca) or _kind(cb)
    if k:
        _names, method, weight, key = _KINDS[k]
        group = GROUP_OF_KIND[k]
    else:
        method, weight, key, group = (_guess_method(a[ca]) if ca in a.columns else "text"), 1, False, "Other"
        if a_set is not None and "shared values" in why and method in ("code", "exact") \
                and len(a_set) >= 0.9 * min(len(a), 20_000):
            key, weight, group = True, 3, "Tax & IDs"        # unique values on both sides: e.g. an old account number
    return {"a": ca, "b": cb, "method": method, "weight": weight, "key": key, "group": group,
            "why": why, "confidence": round(100 * score)}


def suggest_mapping(a: pd.DataFrame, b: pd.DataFrame, only_a: list[str] | None = None,
                    only_b: list[str] | None = None) -> list[dict[str, Any]]:
    """Pairs of columns that look like the same field: same kind of name (NAME1 ~ CUSTOMER_NAME, STRAS ~ STREET),
    or many shared values. Each column is used once, best pairs first. only_a / only_b: pair just these columns."""
    a_cols = [c for c in data_columns(a) if only_a is None or c in only_a]
    b_cols = [c for c in data_columns(b) if only_b is None or c in only_b]
    a_sets = {c: _value_set(a[c]) for c in a_cols}
    b_sets = {c: _value_set(b[c]) for c in b_cols}
    candidates = []
    for ca in a_cols:
        ga, ka = _kind(ca), _name_key(ca)
        for cb in b_cols:
            gb, kb = _kind(cb), _name_key(cb)
            score, why = 0.0, ""
            if ga and ga == gb:
                score, why = 0.95, "same kind of field"
            elif ka and ka == kb:
                score, why = 1.0, "same name"
            elif ga and gb and ga in ("name", "name2") and gb in ("name", "name2"):
                score, why = 0.7, "both are names"
            elif ka and kb and min(len(ka), len(kb)) >= 4:
                r = SequenceMatcher(None, ka, kb).ratio()
                if r >= 0.85:
                    score, why = 0.8 * r, "similar name"
            sa, sb = a_sets[ca], b_sets[cb]
            if sa and sb and min(len(sa), len(sb)) >= 20:
                overlap = len(sa & sb) / min(len(sa), len(sb))
                if overlap >= 0.3 and 0.5 + 0.5 * overlap > score:
                    score, why = 0.5 + 0.5 * overlap, f"{round(100 * overlap)}% shared values"
            if score >= 0.6:
                candidates.append((score, ca, cb, why))
    used_a, used_b, out = set(), set(), []
    for score, ca, cb, why in sorted(candidates, key=lambda x: -x[0]):
        if ca in used_a or cb in used_b:
            continue
        used_a.add(ca)
        used_b.add(cb)
        out.append(describe_pair(a, ca, cb, why, score, a_sets[ca]))
    order = {g: i for i, g in enumerate(_GROUP_ORDER)}
    return sorted(out, key=lambda m: order.get(m["group"], 99))


# ── Matching ───────────────────────────────────────────────────────────────────────────────────────────────

_CANDIDATES = 6          # most promising A rows per group compared in full for every B row
_TOKENS_PER_ROW = 8      # rarest words of a B row used to find them
_PREFIX = 4              # a word also counts by its first letters, so a typo at the end still finds the row
_DROP_PENALTY = 3        # points a group loses for each field left out of its best combination
_KEEP_SHARE = 0.7        # a combination keeps at least this share of the group's weight (the street stays in)


def _tokens(norm: list[pd.Series], methods: list[str]) -> list[list[str]]:
    """Words and values each row can be found by. Common words (TRADING, INDIA) find too many rows to be used,
    so pairs of words and a word together with a code (postcode, country) are added: they are much rarer."""
    n = len(norm[0]) if norm else 0
    fuzzy = [i for i, m in enumerate(methods) if m in FUZZY]
    exact = [i for i, m in enumerate(methods) if m not in FUZZY]
    columns = [s.tolist() for s in norm]
    for j, m in enumerate(methods):              # a postcode is found by its main part: 45869-1288 by 45869
        if m == "postcode":
            columns[j] = [_postcode_head(v) for v in columns[j]]
    rows: list[list[str]] = []
    for r in range(n):
        toks: list[str] = []
        codes = [(j, columns[j][r]) for j in exact if columns[j][r]]
        toks.extend(f"{j}={v}" for j, v in codes)
        for i in fuzzy:
            v = columns[i][r]
            if not v:
                continue
            words = sorted({w for w in v.split() if len(w) > 1 or w.isdigit()}, key=lambda w: (-len(w), w))[:6]
            toks.extend(f"{i}:{w}" for w in words)
            toks.extend(f"{i}~{w[:_PREFIX]}" for w in words if len(w) > _PREFIX)
            letters = sorted(w for w in words if not w.isdigit())
            toks.extend(f"{i}&{x}+{y}" for k, x in enumerate(letters) for y in letters[k + 1:])
            toks.extend(f"{i}^{j}={c}^{w}" for j, c in codes for w in letters)
        if len(codes) > 1:                       # postcode + country together, when there are no words
            toks.append("|".join(f"{j}={v}" for j, v in codes))
        rows.append(toks)
    return rows


_SMALL_TALLY = 64


class _Finder:
    """Finds the A rows that share rare words or values with a B row, for the fields of one group."""

    def __init__(self, a_norm: list[pd.Series], b_norm: list[pd.Series], methods: list[str]):
        a_tokens = _tokens(a_norm, methods)
        index: dict[str, list[int]] = {}
        for r, toks in enumerate(a_tokens):
            for t in toks:
                index.setdefault(t, []).append(r)
        n = len(a_norm[0]) if a_norm else 0
        self.cap = max(200, int(n * 0.002))
        self.df = {t: len(rows) for t, rows in index.items()}
        self.postings = {t: np.asarray(rows, dtype=np.int64) for t, rows in index.items() if len(rows) <= 5 * self.cap}
        self.b_tokens = _tokens(b_norm, methods)

    def find(self, br: int, k: int) -> list[int]:
        known = sorted((t for t in set(self.b_tokens[br]) if t in self.postings), key=self.df.__getitem__)
        toks = [t for t in known if self.df[t] <= self.cap][:_TOKENS_PER_ROW]
        if len(toks) < 2:                        # only common words: the rarest of them, though they find many rows
            toks = known[:2]
        if not toks:
            return []
        arrays = [self.postings[t] for t in toks]
        ws = [1.0 / math.log2(1 + self.df[t]) + 0.1 for t in toks]
        if sum(len(x) for x in arrays) <= _SMALL_TALLY:      # a few rows: a dict is quickest
            tally: dict[int, float] = {}
            for x, w in zip(arrays, ws):
                for r in x.tolist():
                    tally[r] = tally.get(r, 0.0) + w
            return [r for r, _s in heapq.nsmallest(k, tally.items(), key=lambda rs: (-rs[1], rs[0]))]
        weights = np.repeat(ws, [len(x) for x in arrays])
        rows, inverse = np.unique(np.concatenate(arrays), return_inverse=True)
        sums = np.bincount(inverse, weights)
        return rows[np.argsort(-sums, kind="stable")[:k]].tolist()


def group_score(items: list[tuple[str, float, float | None, bool]]) -> tuple[float | None, str]:
    """Score (0-100) of one group for one pair of rows, and a note on how it was reached.

    items: (field, weight, similarity or None when only one system has a value, is key). Fields empty in both
    systems are left out before. Combinations of the fields are tried: when one field of three or more disagrees
    (a city written differently, a region one system lacks) the others can still match, if they keep most of the
    group's weight; each field left out costs a few points. A field only one system fills counts as unknown:
    the group needs at least half of its weight known to score fully."""
    present = [(f, w, s) for f, w, s, key in items if s is not None and w > 0]
    unknown_w = sum(w for f, w, s, key in items if s is None and not key and w > 0)
    if not present:
        return None, "no values to compare" if items else ""
    pw = sum(w for _f, w, _s in present)
    got = sum(w * s for _f, w, s in present)
    best, dropped = 100 * got / pw, ""
    if len(present) >= 3:
        for f, w, s in present:
            rest = pw - w
            if rest >= _KEEP_SHARE * pw and rest > 0:
                score = 100 * (got - w * s) / rest - _DROP_PENALTY
                if score > best + 0.01:
                    best, dropped = score, f
    coverage = pw / (pw + unknown_w)
    if coverage < 0.5:
        best *= coverage / 0.5
    notes = []
    if dropped:
        notes.append(f"matched without {dropped}")
    missing = [f for f, w, s, key in items if s is None and not key]
    if missing:
        notes.append(f"{', '.join(missing)} only in one system")
    return max(0.0, best), "; ".join(notes)


def mark(score: float | None, hi: float, lo: float) -> str:
    """✓ the same, ~ similar, ✗ different, – nothing to compare."""
    if score is None or score != score:
        return "–"
    return "✓" if score >= hi else "~" if score >= lo else "✗"


MAX_RULES = 24
EFFECTS = ("same", "check", "info")      # duplicate · likely duplicate, check · shown only
EFFECT_TEXT = {"same": "Duplicate — the same", "check": "Likely duplicate — check", "info": "Shown only — not enough"}


def _pair_kind(m: dict[str, Any]) -> str | None:
    return _kind(m.get("b") or "") or _kind(m.get("a") or "")


def _ladder(pairs: list[dict[str, Any]]) -> list[tuple[list[str], str]]:
    """Levels of one group, strongest first, the way SAP's duplicate check reads an address: within the same
    country (a different country is never a duplicate), street and house number with postal code and city are the
    same address; street with postal code (the city written differently) too; street with city and region when the
    postal code is missing; street with city alone is likely the same; the street alone is shown only.
    Groups without address fields: all fields together are the same, all but one likely, the main one alone shown."""
    by_kind: dict[str, list[str]] = {}
    for m in pairs:
        by_kind.setdefault(_pair_kind(m) or "", []).append(m["b"])
    street = by_kind.get("street", [])[:1] + by_kind.get("house", [])[:1]
    city, post, region = (by_kind.get(k, [None])[0] for k in ("city", "postcode", "region"))
    levels: list[tuple[list[str], str]] = []
    if by_kind.get("street") and (city or post):
        if city and post:
            levels.append((street + [city, post], "same"))
        if post:
            levels.append((street + [post], "same"))
        if city and region:
            levels.append((street + [city, region], "same"))
        if city:
            levels.append((street + [city], "check"))
        levels.append((street, "info"))
        return levels
    core = [m["b"] for m in sorted(pairs, key=lambda m: -float(m.get("weight") or 0))
            if _pair_kind(m) not in ("country", "region")]
    if len(core) < 2:
        return []
    levels.append((core, "same"))
    if len(core) >= 3:
        levels += [([f for f in core if f != left], "check") for left in core]
    levels.append((core[:1], "info"))
    return levels


def default_rules(meta: dict[str, Any]) -> list[dict[str, Any]]:
    """The levels of every group of two or more fields (see _ladder)."""
    pairs = [m for m in meta.get("mapping") or [] if m.get("a") and m.get("b") and float(m.get("weight") or 0) > 0]
    out = []
    for g in groups_of(meta):
        for fields, effect in _ladder([m for m in pairs if pair_group(m) == g["name"]]):
            out.append({"group": g["name"], "fields": fields, "effect": effect, "decides": effect == "same"})
    return out[:MAX_RULES]


def rules_of(meta: dict[str, Any]) -> list[dict[str, Any]]:
    """The levels of a comparison: as saved, else the default ones. A level belongs to one group: fields of other
    groups and fields no longer mapped are dropped."""
    group_of = {}
    for m in meta.get("mapping") or []:
        if m.get("a") and m.get("b"):
            group_of.setdefault(m["b"], pair_group(m))
    rules = meta.get("rules") if isinstance(meta.get("rules"), list) else default_rules(meta)
    out, seen = [], set()
    for r in rules:
        fields = [f for f in dict.fromkeys(r.get("fields") or []) if f in group_of]
        if not fields:
            continue
        group = r.get("group") if r.get("group") in group_of.values() else group_of[fields[0]]
        fields = [f for f in fields if group_of[f] == group]
        effect = r.get("effect") if r.get("effect") in EFFECTS else ("same" if r.get("decides") else "info")
        key = (group, tuple(sorted(fields)))
        if fields and key not in seen:
            seen.add(key)
            out.append({"group": group, "fields": fields, "effect": effect, "decides": effect == "same"})
    return out[:MAX_RULES]


def rule_label(rule: dict[str, Any]) -> str:
    return " + ".join(rule["fields"])


_FIELD_ORDER = ["name", "name2", "street", "house", "street2", "city", "postcode", "region", "country"]


def field_rank(b: str, a: str = "") -> int:
    """Order of fields as people read them: name, street, house number, city, postal code, region, country."""
    k = _kind(b) or _kind(a)
    return _FIELD_ORDER.index(k) if k in _FIELD_ORDER else len(_FIELD_ORDER)


def _rule_rank(rule: dict[str, Any], k: int) -> tuple[int, int, int]:
    """Smaller is stronger: duplicate before check before shown only, more fields first, then the order given."""
    return EFFECTS.index(rule["effect"]), -len(rule["fields"]), k


MAX_STEPS = 8
STEP_MODES = ("score", "each")   # one fuzzy score for the groups together · every group must match on its own
_STEP_FLOOR = 50                 # combined score: no group of the step below this for a check


def _complete_groups(meta: dict[str, Any]) -> list[str]:
    """Groups that have at least one field pair with both sides chosen, in their order."""
    used = {pair_group(m) for m in meta.get("mapping") or [] if m.get("a") and m.get("b")}
    return [g["name"] for g in groups_of(meta) if g["name"] in used]


def default_flow(meta: dict[str, Any]) -> list[dict[str, Any]]:
    """The matching flow suggested from the groups (a step of several groups is judged on their combined score), strongest proof first, as SAP's duplicate check weighs it:
    a tax number or old account number alone; then name and address together on the same record; then the name
    alone; then the address alone (the same address under another name). Contact groups are left to the user."""
    names = _complete_groups(meta)
    mapping = [m for m in meta.get("mapping") or [] if m.get("a") and m.get("b")]
    keyed = [g for g in names if any(m.get("key") and pair_group(m) == g for m in mapping)]
    role = {g["name"]: g["role"] for g in groups_of(meta)}
    record = [g for g in names if g not in keyed and role.get(g) == "record" and g != "Contact"]
    detail = [g for g in names if g not in keyed and role.get(g) == "detail"]
    steps = [[g] for g in keyed]
    if record and detail:
        steps.append([record[0], detail[0]])
    steps += [[g] for g in record] + [[g] for g in detail]
    if not steps:
        steps = [[g] for g in names]
    return [{"groups": g, "mode": "score"} for g in steps][:MAX_STEPS]


def flow_of(meta: dict[str, Any]) -> list[dict[str, Any]]:
    """The steps of the matching flow: as saved, else the suggested ones. Groups no longer compared are dropped."""
    names = _complete_groups(meta)
    steps = meta.get("flow") if isinstance(meta.get("flow"), list) else default_flow(meta)
    out, seen = [], set()
    for st in steps:
        groups = [g for g in dict.fromkeys(st.get("groups") or []) if g in names]
        key = tuple(sorted(groups))
        if groups and key not in seen:
            seen.add(key)
            out.append({"groups": groups, "mode": st.get("mode") if st.get("mode") in STEP_MODES else "score"})
    return out[:MAX_STEPS]


def step_label(step: dict[str, Any]) -> str:
    return " + ".join(step["groups"])


def classify_one(rec: float | None, det: float | None, has_detail: bool, hi: float, lo: float) -> str:
    rec = rec or 0.0
    if rec >= hi:
        if not has_detail or det is None or det >= hi:
            return "exists"
        return "review" if det >= lo else "new_detail"
    return "review" if rec >= lo else "new"


def run(cid: str, on_progress: Callable[[float, str], None] | None = None) -> dict[str, Any]:
    """Match every B row against A and store the result. Returns the summary."""
    report = on_progress or (lambda done, message: progress.report(done, message))
    meta = get(cid)
    mapping = [m for m in meta["mapping"] if m.get("a") and m.get("b")]
    if not mapping:
        raise ValueError("Map at least one field of the two systems first.")
    settings = {**DEFAULT_SETTINGS, **(meta.get("settings") or {})}
    hi, lo = float(settings["match"]), float(settings["review"])
    report(0.02, f"Reading {meta['sides']['a']['label']} files")
    a = dataset(cid, meta, "a")
    report(0.12, f"Reading {meta['sides']['b']['label']} files")
    b = dataset(cid, meta, "b")
    for side, df in (("a", a), ("b", b)):
        missing = [m[side] for m in mapping if m[side] not in df.columns]
        if missing:
            raise ValueError(f"{meta['sides'][side]['label']}: column(s) not found: {', '.join(missing)}")
    if a.empty or b.empty:
        raise ValueError("Both systems need rows to compare.")

    report(0.2, "Making values comparable")
    methods = [m.get("method") if m.get("method") in METHODS else "text" for m in mapping]
    a_norm = [normalize(a[m["a"]], meth) for m, meth in zip(mapping, methods)]
    b_norm = [normalize(b[m["b"]], meth) for m, meth in zip(mapping, methods)]
    a_vals = [s.tolist() for s in a_norm]
    b_vals = [s.tolist() for s in b_norm]
    tables = [word_weights([a_vals[i], b_vals[i]]) if methods[i] in FUZZY else None for i in range(len(mapping))]
    weighers = [_weigher(t) for t in tables]
    weights = [max(0.0, float(m.get("weight") or 0)) for m in mapping]

    groups = groups_of({**meta, "mapping": mapping})
    members = [[i for i, m in enumerate(mapping) if pair_group(m) == g["name"]] for g in groups]
    used = [(g, f) for g, f in zip(groups, members) if f]
    groups, members = [g for g, _f in used], [f for _g, f in used]
    roles = [g["role"] for g in groups]
    if "record" not in roles:                    # only addresses compared: they decide whether the record exists
        roles = ["record"] * len(groups)
    has_detail = "detail" in roles
    gweight = [sum(weights[i] for i in f) or 1.0 for f in members]

    report(0.3, f"Indexing {len(a):,} {meta['sides']['a']['label']} rows")
    finders = [_Finder([a_norm[i] for i in f], [b_norm[i] for i in f], [methods[i] for i in f]) for f in members]
    key_lookup = []
    for i, m in enumerate(mapping):
        if m.get("key"):
            lookup: dict[str, list[int]] = {}
            for r, v in enumerate(a_vals[i]):
                if v:
                    lookup.setdefault(v, []).append(r)
            key_lookup.append((i, lookup))
    cache: dict[tuple[int, str, str], float] = {}

    def evaluate(br: int, ar: int, key_field: str | None):
        sims: list[float | None] = []
        for i in range(len(mapping)):
            va, vb = a_vals[i][ar], b_vals[i][br]
            if not va or not vb:
                sims.append(None)
                continue
            k = (i, va, vb)
            s = cache.get(k)
            if s is None:
                s = similarity(va, vb, methods[i], weighers[i])
                if len(cache) < 2_000_000:
                    cache[k] = s
            sims.append(s)
        scores, notes = [], []
        for f in members:
            items = [(mapping[i]["b"], weights[i], sims[i], bool(mapping[i].get("key")))
                     for i in f if a_vals[i][ar] or b_vals[i][br]]
            sc, note = group_score(items)
            if key_field and any(mapping[i]["a"] == key_field for i in f):
                sc, note = 100.0, f"same {key_field}"
            scores.append(sc)
            notes.append(note)

        def avg(role: str) -> float | None:
            parts = [(gweight[g], s) for g, s in enumerate(scores) if roles[g] == role and s is not None]
            return sum(w * s for w, s in parts) / sum(w for w, _s in parts) if parts else None
        rec, det = avg("record"), avg("detail")
        if key_field:
            rec = 100.0
        combined = (rec or 0) if det is None or not has_detail else 0.6 * (rec or 0) + 0.4 * det
        return combined, rec, det, scores, notes, sims

    rules = rules_of({**meta, "mapping": mapping})
    first_index = {}
    for i, m in enumerate(mapping):
        first_index.setdefault(m["b"], i)
    rule_fields = [[first_index[f] for f in r["fields"]] for r in rules]
    group_of_field = {i: g for g, f in enumerate(members) for i in f}
    rule_groups = [{group_of_field[i] for i in f if i in group_of_field} for f in rule_fields]
    gindex = {g["name"]: k for k, g in enumerate(groups)}
    rule_group = [gindex.get(r["group"], -1) for r in rules]
    rank = [_rule_rank(r, k) for k, r in enumerate(rules)]
    effect = [r["effect"] for r in rules]
    has_ladder = [any(rg == g for rg in rule_group) for g in range(len(groups))]
    country = [[i for i in f if _pair_kind(mapping[i]) == "country"] for f in members]   # must be the same
    same_value = hi / 100.0
    flow = flow_of({**meta, "mapping": mapping})
    flow_groups = [[gindex[g] for g in st["groups"] if g in gindex] for st in flow]
    flow_mode = [st.get("mode", "score") for st in flow]
    flow_all = settings.get("flow_score") == "all"
    flow_union = list(dict.fromkeys(g for fg in flow_groups for g in fg))     # every group of the flow, in order

    def gstat(g: int, sc: float | None, lv: int, conflict: bool) -> str:
        """found / similar / not_found of one group for one pair of rows."""
        if sc is None or conflict:               # nothing to compare, or another country: not the same
            return "not_found"
        if lv >= 0 and effect[lv] == "same":
            return "found"
        if lv >= 0 and effect[lv] == "check":
            return "similar"
        if has_ladder[g]:
            return "similar" if sc >= hi else "not_found"
        return "found" if sc >= hi else "similar" if sc >= lo else "not_found"

    n, ng = len(b), len(groups)
    out_mask = np.zeros(n, dtype=np.int64)
    out_rule = np.full(n, -1, dtype=np.int64)
    out_a = np.full(n, -1, dtype=np.int64)
    out_status = np.full(n, "new", dtype=object)
    out_score, out_second = np.zeros(n), np.zeros(n)
    out_record, out_detail = np.full(n, np.nan), np.full(n, np.nan)
    out_groups = np.full((n, ng), np.nan)
    out_notes = [[""] * ng for _ in range(n)]
    out_reason = [""] * n
    out_ga = np.full((n, ng), -1, dtype=np.int64)       # per group: its own best A row, score, level, outcome
    out_gs = np.full((n, ng), np.nan)
    out_gl = np.full((n, ng), -1, dtype=np.int64)
    out_gst = np.full((n, ng), "not_found", dtype=object)
    out_fstep = np.full(n, -1, dtype=np.int64)          # matching flow: the step that settled the record
    out_fst = np.full(n, "none", dtype=object)
    out_fa = np.full(n, -1, dtype=np.int64)
    out_fscore = np.full(n, np.nan)
    out_fg = np.full((n, ng), np.nan)
    for g, f in enumerate(members):
        empty = np.ones(n, dtype=bool)
        # the country only decides whether two addresses may be the same: a record with nothing but the
        # country in a group (the address part of stacked tables lacks) has nothing to compare there
        content = [i for i in f if i not in country[g]] or f
        for i in content:
            empty &= (b_norm[i] == "").to_numpy()
        out_gst[empty, g] = "no_data"
    for br in range(n):                                  # no step can be used: a group of every step is empty
        if flow_groups and not any(fg and all(out_gst[br, g] != "no_data" for g in fg) for fg in flow_groups):
            out_fst[br] = "empty"
    step = max(1, n // 100)
    started = time.monotonic()
    per_group = _CANDIDATES if ng == 1 else max(4, _CANDIDATES - 1)
    for br in range(n):
        if br % step == 0:
            left = (time.monotonic() - started) / max(br, 1) * (n - br)
            report(0.35 + 0.55 * br / n, f"Comparing row {br:,} of {n:,}" + (f" — about {int(left)} s left" if br else ""))
        found: dict[int, str] = {}
        for i, lookup in key_lookup:
            v = b_vals[i][br]
            if v and v in lookup and len(lookup[v]) <= 20:
                for ar in lookup[v]:
                    found.setdefault(ar, mapping[i]["a"])
        cands = list(found)
        for finder in finders:
            cands += [r for r in finder.find(br, per_group) if r not in found and r not in cands]
        best = None
        best_det = None
        best_rule = None         # (strictness, candidate, evaluation, rule index) of the strictest combination met
        best_decider = None
        mask = 0
        second = 0.0
        gbest: list[Any] = [None] * ng
        f_same = f_check = None                  # (step, -score, candidate, group scores)
        for ar in cands:
            ev = evaluate(br, ar, found.get(ar))
            sims = ev[5]
            other_country = [any(sims[i] is not None and sims[i] < 1.0 for i in country[g]) for g in range(ng)]
            level = [-1] * ng
            for k, fields in enumerate(rule_fields):
                if rule_group[k] >= 0 and other_country[rule_group[k]]:
                    continue
                if all(sims[i] is not None and sims[i] >= same_value for i in fields):
                    mask |= 1 << k
                    g = rule_group[k]
                    if g >= 0 and (level[g] < 0 or rank[k] < rank[level[g]]):
                        level[g] = k
                    strict = tuple(-x for x in rank[k])
                    if best_rule is None or strict > best_rule[0]:
                        best_rule = (strict, ar, ev, k)
                    if effect[k] == "same" and (best_decider is None or strict > best_decider[0]):
                        best_decider = (strict, ar, ev, k)
            if flow_groups:
                cst = [gstat(g, ev[3][g], level[g], other_country[g]) for g in range(ng)]
                for k, fg in enumerate(flow_groups):
                    if not fg or any(out_gst[br, g] == "no_data" for g in fg):
                        continue                 # a group of the step has no value in this record
                    if f_same is not None and k > f_same[0]:
                        break
                    scs = [ev[3][g] for g in fg]
                    if any(x is None for x in scs):
                        continue                 # nothing to compare in A for a group of the step
                    vals = [0.0 if other_country[g] else x for g, x in zip(fg, scs)]   # another country: 0
                    mean = sum(vals) / len(vals)
                    if flow_all:
                        # the step's groups pick the record (each at least the review score); it is judged on all
                        # the flow's groups together: NAME 100 with ADDRESS 0 is 50, not found
                        if min(vals) < lo:
                            continue
                        uvals = [0.0 if other_country[g] else ev[3][g] for g in flow_union if ev[3][g] is not None]
                        mean = sum(uvals) / len(uvals)
                        verdict = "same" if mean >= hi and min(uvals) >= lo else \
                                  "check" if mean >= lo and min(uvals) >= _STEP_FLOOR else ""
                        if verdict == "same" and len(fg) > 1 and flow_mode[k] == "each" \
                                and any(cst[g] != "found" for g in fg):
                            verdict = "check"            # strict: every group of the step found on its own
                    elif len(fg) == 1 or flow_mode[k] == "each":
                        sts = [cst[g] for g in fg]          # every group as it is judged on its own
                        verdict = "same" if all(x == "found" for x in sts) else \
                                  "check" if "not_found" not in sts else ""
                    else:                                    # one fuzzy score for the groups together
                        verdict = "same" if mean >= hi and min(vals) >= lo else \
                                  "check" if mean >= lo and min(vals) >= _STEP_FLOOR else ""
                    if not verdict:
                        continue
                    cand = (k, -mean, ar, list(ev[3]))
                    if verdict == "same":
                        if f_same is None or cand[:2] < f_same[:2]:
                            f_same = cand
                    elif f_check is None or cand[:2] < f_check[:2]:
                        f_check = cand
            for g in range(ng):
                sc = ev[3][g]
                if sc is None:
                    continue
                key = ((1,) + tuple(-x for x in rank[level[g]])) if level[g] >= 0 else (0, 0, 0, 0)
                key = key + (not other_country[g], sc)
                if gbest[g] is None or key > gbest[g][0]:
                    gbest[g] = (key, ar, sc, level[g])
            if best is None or ev[0] > best[1][0]:
                if best is not None:
                    second = max(second, best[1][0])
                best = (ar, ev)
            else:
                second = max(second, ev[0])
            if has_detail and ev[2] is not None and (best_det is None or ev[2] > best_det[1][2]):
                best_det = (ar, ev)
        for g in range(ng):
            if gbest[g] is None or out_gst[br, g] == "no_data":
                continue
            key, gar, sc, lv = gbest[g]
            out_ga[br, g], out_gs[br, g], out_gl[br, g] = gar, sc, lv
            out_gst[br, g] = gstat(g, sc, lv, not key[-2])
        settled = f_same or f_check               # the first step where all its groups are the same, else similar
        if settled is not None:
            k, neg, far, fscores = settled
            out_fstep[br], out_fst[br], out_fa[br], out_fscore[br] = k, "same" if f_same else "check", far, -neg
            out_fg[br] = [np.nan if x is None else x for x in fscores]
        if best is None:
            continue
        ar, (combined, rec, det, scores, notes, _sims) = best
        status = classify_one(rec, det, has_detail, hi, lo)
        if status == "new" and best_det is not None and best_det[1][2] >= hi:
            ar, (combined, rec, det, scores, notes, _sims) = best_det   # the address is there, under another record
            status = "other_record"
        rule_used = best_rule[3] if best_rule else -1
        if best_decider is not None and status != "exists":
            # the same values on a combination that counts as the same record: decided, no review needed, unless
            # another group that identifies the record is known and differs (same address, other name)
            _strict, c_ar, c_ev, k = best_decider
            others = [c_ev[3][g] for g in range(ng)
                      if g not in rule_groups[k] and roles[g] == "record" and c_ev[3][g] is not None]
            conflict = bool(others) and min(others) < lo
            new_status = ("other_record" if has_detail else "review") if conflict else "exists"
            if not (new_status == "review" and status == "review"):
                ar, (combined, rec, det, scores, notes, _sims) = c_ar, c_ev
                status, rule_used = new_status, k
                if status == "exists":           # the score says how alike the deciding fields are
                    combined = max(combined, 100.0 * sum(_sims[i] for i in rule_fields[k]) / len(rule_fields[k]))
        out_mask[br], out_rule[br] = mask, rule_used
        out_a[br], out_status[br], out_score[br], out_second[br] = ar, status, combined, second
        out_record[br] = np.nan if rec is None else rec
        out_detail[br] = np.nan if det is None else det
        out_groups[br] = [np.nan if s is None else s for s in scores]
        out_notes[br] = notes
        out_reason[br] = (f"same {rule_label(rules[rule_used])} · " if rule_used >= 0 else "") + " · ".join(
            f"{g['name']} {round(s)}%" + (f" ({nt})" if nt else "") if s is not None else f"{g['name']} –"
            for g, s, nt in zip(groups, scores, notes))

    report(0.92, "Deciding what to load")
    result = pd.DataFrame({
        "b_row": np.arange(n), "status": out_status, "score": out_score.round(1),
        "record": out_record.round(1), "detail": out_detail.round(1), "a_row": out_a,
        "second": out_second.round(1), "reason": out_reason,
    })
    for g in range(ng):
        result[f"g{g}"] = out_groups[:, g].round(1)
        result[f"g{g}_note"] = [row[g] for row in out_notes]
    result["pattern"] = [" · ".join(f"{grp['name']} {mark(s, hi, lo)}" for grp, s in zip(groups, row))
                         for row in out_groups.tolist()]
    result["rules"] = out_mask
    result["rule"] = out_rule
    for g, f in enumerate(members):
        mine = [k for k in range(len(rules)) if rule_group[k] == g and effect[k] == "same"]
        key_fields = rule_fields[min(mine, key=lambda k: rank[k])] if mine else f
        key_fields = list(key_fields) + [i for i in country[g] if i not in key_fields]   # within one country
        keys = pd.Series(["\x1f".join(b_vals[i][r] for i in key_fields) for r in range(n)])
        keys[[not all(b_vals[i][r] for i in key_fields) for r in range(n)]] = None
        repeats = keys.map(keys.value_counts()).fillna(1).astype(int) - 1
        result[f"g{g}_a"], result[f"g{g}_best"] = out_ga[:, g], out_gs[:, g].round(1)
        result[f"g{g}_lvl"], result[f"g{g}_st"] = out_gl[:, g], out_gst[:, g]
        result[f"g{g}_dup"] = repeats.to_numpy()
    result["f_step"], result["f_st"], result["f_a"] = out_fstep, out_fst, out_fa
    result["f_score"] = out_fscore.round(1)
    for g in range(ng):
        result[f"f_g{g}"] = out_fg[:, g].round(1)
    hits = result.loc[result["status"].isin(["exists", "new_detail"]), "a_row"].value_counts()
    result["a_hits"] = result["a_row"].map(hits).fillna(0).astype(int)
    result.to_pickle(_dir(cid) / "result.pkl")
    pd.to_pickle(tables, _dir(cid) / "words.pkl")
    _words.pop(cid, None)
    meta = get(cid)                                      # decisions may have changed while running
    meta["last_run"] = {"at": time.time(), "rows_a": len(a), "rows_b": n, "has_detail": has_detail,
                        "groups": [{"name": g["name"], "role": r, "ladder": has_ladder[k],
                                    "fields": sorted(([mapping[i]["b"], mapping[i]["a"]] for i in members[k]),
                                                     key=lambda ba: field_rank(*ba)),
                                    "country": [mapping[i]["b"] for i in country[k]]}
                                   for k, (g, r) in enumerate(zip(groups, roles))],
                        "rules": rules, "flow": flow,
                        "setup": _run_key(meta), "settings": settings,
                        "seconds": round(time.monotonic() - started, 1)}
    save_meta(meta)
    report(1.0, "Done")
    return summary(cid)


def scored_groups(last_run: dict[str, Any], k: int) -> set[str]:
    """Names of the groups whose score made the flow outcome of step k: all the flow's groups, or (old results and
    the "step" setting) the step's own."""
    flow = last_run.get("flow") or []
    if not 0 <= k < len(flow):
        return set()
    if (last_run.get("settings") or {}).get("flow_score") == "all":
        return {g for st in flow for g in st["groups"]}
    return set(flow[k]["groups"])


def _run_key(meta: dict[str, Any]) -> str:
    groups = groups_of(meta)
    return json.dumps([_setup_key(meta["sides"]["a"]), _setup_key(meta["sides"]["b"]),
                       [{k: v for k, v in m.items() if k not in ("why", "confidence")} for m in meta["mapping"]],
                       groups, rules_of(meta), flow_of(meta), {**DEFAULT_SETTINGS, **(meta.get("settings") or {})},
                       word_maps.fingerprint()],
                      sort_keys=True)


# ── Results ────────────────────────────────────────────────────────────────────────────────────────────────

def labels(meta: dict[str, Any]) -> dict[str, dict[str, str]]:
    """Name, meaning and action of each outcome, in the words of this comparison's groups and systems."""
    run_groups = (meta.get("last_run") or {}).get("groups") or [
        {"name": g["name"], "role": g["role"]} for g in groups_of(meta)]
    rec_names = [g["name"] for g in run_groups if g["role"] == "record"]
    det_names = [g["name"] for g in run_groups if g["role"] == "detail"]
    by = " or ".join(rec_names) or "its fields"
    det = " + ".join(det_names)
    d = det.lower() if det else "detail"
    la = meta["sides"]["a"]["label"]
    out = {
        "exists": {"label": f"Exists — same record, same {d}" if det else "Exists — same record",
                   "short": "Exists",
                   "means": f"Found in {la} by {by}" + (f", and the {d} matches too." if det else "."),
                   "action": "Do not load."},
        "new_detail": {"label": f"Record exists, {d} is new", "short": f"New {d}",
                       "means": f"Found in {la} by {by}, but this {d} is not there.",
                       "action": f"Load only the {d}, under the existing {la} record."},
        "other_record": {"label": f"{det or 'Detail'} exists under another record", "short": f"{det or 'Detail'} elsewhere",
                         "means": f"This {d} is in {la}, held by a record whose {by} differs.",
                         "action": "Check: a duplicate, a renamed record, or a shared address?"},
        "review": {"label": "Review — similar, not sure", "short": "Review",
                   "means": "Similar enough to be the same, not enough to be sure.",
                   "action": "Decide by hand: same or different."},
        "new": {"label": f"New — not in {la}", "short": "New", "means": f"Nothing similar found in {la}.",
                "action": f"Load into {la}."},
    }
    if not det:
        out.pop("new_detail")
        out.pop("other_record")
    return out


def result(cid: str) -> pd.DataFrame | None:
    path = _dir(cid) / "result.pkl"
    if not path.exists():
        return None
    df = pd.read_pickle(path)
    if "pattern" not in df.columns:                      # a run from before groups
        df["pattern"] = ""
    if "rules" not in df.columns:                        # a run from before combinations
        df["rules"], df["rule"] = 0, -1
    meta = get(cid)
    decisions = meta.get("decisions") or {}
    df["decision"] = df["b_row"].astype(str).map(decisions).fillna("")
    df["final"] = df["status"]
    df.loc[df["decision"] == "same", "final"] = "exists"
    df.loc[df["decision"] == "new_detail", "final"] = "new_detail"
    df.loc[df["decision"] == "different", "final"] = "new"
    return df


def summary(cid: str) -> dict[str, Any] | None:
    meta = get(cid)
    df = result(cid)
    if df is None:
        return None
    counts = df["final"].value_counts()
    patterns = df.groupby(["pattern", "final"], sort=False).size().reset_index(name="count")
    patterns = patterns.sort_values("count", ascending=False, kind="stable").head(40)
    return {
        "counts": {s: int(counts.get(s, 0)) for s in STATUSES},
        "labels": labels(meta),
        "groups": (meta.get("last_run") or {}).get("groups") or [],
        "patterns": [{"pattern": p, "final": f, "count": int(c)} for p, f, c in patterns.itertuples(index=False)],
        "rules": rule_counts(meta, df),
        "by_group": group_summary(meta, df),
        "flow": flow_summary(meta, df),
        "decided": int((df["decision"] != "").sum()),
        "shared_a": int((df["a_hits"] > 1).sum()),
        "stale": (meta.get("last_run") or {}).get("setup") != _run_key(meta),
        "last_run": meta.get("last_run"),
    }


def rule_counts(meta: dict[str, Any], df: pd.DataFrame) -> list[dict[str, Any]]:
    """Per combination of the last run: records with a match on these fields, and records for which it was the
    strictest combination met."""
    rules = (meta.get("last_run") or {}).get("rules") or []
    masks, best = df["rules"].to_numpy().astype(np.int64), df["rule"].to_numpy()
    return [{"label": rule_label(r), "fields": r["fields"], "decides": r["decides"],
             "any": int(((masks >> k) & 1).sum()), "best": int((best == k).sum())} for k, r in enumerate(rules)]


GROUP_STATUSES = ("found", "similar", "not_found", "no_data")


def group_labels(meta: dict[str, Any], group: str) -> dict[str, dict[str, str]]:
    """Outcome of one group on its own, in the words of the comparison: found, similar, not found, no value."""
    la, lb = meta["sides"]["a"]["label"], meta["sides"]["b"]["label"]
    g = group if any(c.isupper() for c in group[1:]) else group.lower()     # "address", but "Tax & IDs"
    return {
        "found": {"label": f"Same {g} in {la}", "action": "Duplicate: do not create it again."},
        "similar": {"label": f"Similar {g} — check", "action": "Likely the same: check by hand."},
        "not_found": {"label": f"{group} not in {la}", "action": f"New {g}."},
        "no_data": {"label": f"No {g} in {lb}", "action": "Nothing to compare."},
    }


def group_summary(meta: dict[str, Any], df: pd.DataFrame) -> list[dict[str, Any]]:
    """Each group on its own: how many records of B have the same / a similar / no such value in A, by which level
    of fields (street + postal code + city ...), and how many repeat within B itself."""
    last = meta.get("last_run") or {}
    rules = last.get("rules") or []
    out = []
    for g, grp in enumerate(last.get("groups") or []):
        if f"g{g}_st" not in df.columns:                 # a run from before groups were shown on their own
            return []
        st = df[f"g{g}_st"].value_counts()
        lvl = df[f"g{g}_lvl"].value_counts()
        levels = [{"k": k, "label": rule_label(r), "fields": r["fields"], "effect": r["effect"],
                   "means": EFFECT_TEXT[r["effect"]], "count": int(lvl.get(k, 0))}
                  for k, r in enumerate(rules) if r.get("group") == grp["name"]]
        with_data = int(len(df) - st.get("no_data", 0))
        out.append({
            "index": g, "name": grp["name"], "role": grp["role"], "fields": grp.get("fields") or [],
            "country": grp.get("country") or [], "ladder": bool(grp.get("ladder")),
            "counts": {s: int(st.get(s, 0)) for s in GROUP_STATUSES},
            "labels": group_labels(meta, grp["name"]),
            "levels": levels,
            "no_level": int(with_data - sum(lv["count"] for lv in levels)) if levels else 0,
            "repeated_in_b": int((df[f"g{g}_dup"] > 0).sum()),
            "shared_a": int(df.loc[df[f"g{g}_st"] == "found", f"g{g}_a"].duplicated(keep=False).sum()),
        })
    return out


FLOW_STATUSES = ("same", "check", "none", "empty")


def flow_labels(meta: dict[str, Any]) -> dict[str, dict[str, str]]:
    la, lb = meta["sides"]["a"]["label"], meta["sides"]["b"]["label"]
    return {
        "same": {"label": f"Found in {la}", "action": "Already there (see the step that found it): do not load it again."},
        "check": {"label": "Similar — check", "action": "Every group of a step is similar: decide by hand."},
        "none": {"label": f"No match in {la}", "action": "No step found it: new."},
        "empty": {"label": "Nothing to compare", "action": f"A group of every step is empty in {lb}."},
    }


def flow_summary(meta: dict[str, Any], df: pd.DataFrame) -> dict[str, Any] | None:
    """The matching flow as a funnel: per step how many records it settled (same) or sent for a check, and how
    many were still open after it."""
    last = meta.get("last_run") or {}
    flow = last.get("flow")
    if not flow or "f_st" not in df.columns:
        return None
    st, step = df["f_st"].to_numpy(), df["f_step"].to_numpy()
    total = len(df)
    open_after = total - int((st == "empty").sum())
    gindex = {g["name"]: k for k, g in enumerate(last.get("groups") or [])}
    still_open = st != "empty"
    steps = []
    for k, s in enumerate(flow):
        same = int(((step == k) & (st == "same")).sum())
        check = int(((step == k) & (st == "check")).sum())
        empty = np.zeros(total, dtype=bool)          # open records the step cannot use: a group of it is empty
        missing: dict[str, int] = {}
        for g in s["groups"]:
            col = f"g{gindex[g]}_st" if g in gindex else None
            if col in df.columns:
                no = (df[col] == "no_data").to_numpy() & still_open
                missing[g] = int(no.sum())
                empty |= no
        open_before = open_after
        open_after -= same
        still_open &= ~((step == k) & (st == "same"))
        steps.append({"k": k, "label": step_label(s), "groups": s["groups"], "mode": s.get("mode", "score"),
                      "same": same, "check": check,
                      "open_before": open_before, "open_after": open_after, "skipped": int(empty.sum()),
                      "missing": missing})
    counts = {x: int((st == x).sum()) for x in FLOW_STATUSES}
    return {"steps": steps, "counts": counts, "labels": flow_labels(meta), "total": total}


def flow_rows(cid: str, step: int = -1, status: str = "", q: str = "", offset: int = 0, limit: int = 50,
              sort: str = "") -> dict[str, Any]:
    """Rows of the matching flow: the step that settled each record, the record found and the fields of the
    step's groups (all compared groups for records no step found)."""
    meta = get(cid)
    df = result(cid)
    last = meta.get("last_run") or {}
    if df is None or "f_st" not in df.columns or not last.get("flow"):
        return {"total": 0, "rows": [], "error": "Run the match again to see the matching flow."}
    a, b = dataset(cid, meta, "a"), dataset(cid, meta, "b")
    if len(b) != len(df):
        return {"total": 0, "rows": [], "error": "The files changed since the last run: run the match again."}
    flow, groups = last["flow"], last.get("groups") or []
    view = df
    if step >= 0:
        view = view[view["f_step"] == step]
    if status:
        view = view[view["f_st"] == status]
    if q.strip():
        view = view[_search_hit(meta, b, q)[view["b_row"].to_numpy()]]
    if sort in ("score", "-score"):
        view = view.sort_values("f_score", ascending=sort == "-score", kind="stable", na_position="last")
    total = len(view)
    records = view.iloc[offset: offset + limit].to_dict("records")
    fields = _pairs_fields(meta, a, b, [(int(r["b_row"]), int(r["f_a"])) for r in records], _word_tables(cid))
    out = []
    for r, fs in zip(records, fields):
        k, ar = int(r["f_step"]), int(r["f_a"])
        names = scored_groups(last, k) if 0 <= k < len(flow) else {g["name"] for g in groups}
        out.append({
            "b_row": int(r["b_row"]), "a_row": ar, "status": r["f_st"], "step": k,
            "step_label": step_label(flow[k]) if 0 <= k < len(flow) else "", "score": _clean(r["f_score"]),
            "final": r["final"],
            "b_id": _id_text(b, meta["sides"]["b"]["id_cols"], np.array([int(r["b_row"])]))[0],
            "a_id": _id_text(a, meta["sides"]["a"]["id_cols"], np.array([ar]))[0] if ar >= 0 else "",
            # the step's groups first, then the other groups for reference (not compared in this step)
            "groups": sorted(({"name": g["name"], "in_step": g["name"] in names,
                               "score": _clean(r.get(f"f_g{gi}")) if g["name"] in names else None,
                               "fields": sorted((dict(f) for f in fs if f["group"] == g["name"]),
                                                key=lambda f: field_rank(f["b"], f["a"]))}
                              for gi, g in enumerate(groups)), key=lambda g: not g["in_step"]),
        })
    return {"total": total, "rows": out}


def _search_hit(meta: dict[str, Any], b: pd.DataFrame, q: str) -> np.ndarray:
    needle = _base([q])[0]
    mapped_b = [m["b"] for m in meta["mapping"] if m.get("b") in b.columns]
    cols = [c for c in dict.fromkeys(meta["sides"]["b"]["id_cols"] + mapped_b) if c in b.columns]
    hit = np.zeros(len(b), dtype=bool)
    for c in cols:
        hit |= _base(_as_text(b[c])).str.contains(needle, regex=False).to_numpy()
    return hit


def group_rows(cid: str, g: int, status: str = "", level: int = -1, q: str = "", offset: int = 0,
               limit: int = 50, sort: str = "", repeated: bool = False) -> dict[str, Any]:
    """Rows of one group on its own: the B values of the group, its own best match in A and, field by field, how
    similar. level >= 0: rows that reached this level; -2: rows with a value but no level."""
    meta = get(cid)
    df = result(cid)
    if df is None or f"g{g}_st" not in df.columns:
        return {"total": 0, "rows": [], "error": "Run the match again to see the groups on their own."}
    a, b = dataset(cid, meta, "a"), dataset(cid, meta, "b")
    if len(b) != len(df):
        return {"total": 0, "rows": [], "error": "The files changed since the last run: run the match again."}
    last = meta.get("last_run") or {}
    groups, rules = last.get("groups") or [], last.get("rules") or []
    if not 0 <= g < len(groups):
        return {"total": 0, "rows": []}
    view = df
    if status:
        view = view[view[f"g{g}_st"] == status]
    if level >= 0:
        view = view[view[f"g{g}_lvl"] == level]
    elif level == -2:
        view = view[(view[f"g{g}_lvl"] == -1) & (view[f"g{g}_st"] != "no_data")]
    if repeated:
        view = view[view[f"g{g}_dup"] > 0]
    if q.strip():
        view = view[_search_hit(meta, b, q)[view["b_row"].to_numpy()]]
    if sort in ("score", "-score"):
        view = view.sort_values(f"g{g}_best", ascending=sort == "-score", kind="stable", na_position="last")
    total = len(view)
    page = view.iloc[offset: offset + limit]
    name = groups[g]["name"]
    tables = _word_tables(cid)
    out = []
    records = page.to_dict("records")
    all_fields = _pairs_fields(meta, a, b, [(int(r["b_row"]), int(r[f"g{g}_a"])) for r in records], tables, name)
    for r, fields in zip(records, all_fields):
        br, ar, lv = int(r["b_row"]), int(r[f"g{g}_a"]), int(r[f"g{g}_lvl"])
        fields = sorted(fields, key=lambda f: field_rank(f["b"], f["a"]))
        out.append({
            "b_row": br, "a_row": ar, "status": r[f"g{g}_st"], "score": _clean(r[f"g{g}_best"]),
            "level": lv, "level_label": rule_label(rules[lv]) if 0 <= lv < len(rules) else "",
            "effect": rules[lv]["effect"] if 0 <= lv < len(rules) else "",
            "repeated_in_b": int(r[f"g{g}_dup"]), "final": r["final"], "overall_a": int(r["a_row"]),
            "b_id": _id_text(b, meta["sides"]["b"]["id_cols"], np.array([br]))[0],
            "a_id": _id_text(a, meta["sides"]["a"]["id_cols"], np.array([ar]))[0] if ar >= 0 else "",
            "fields": fields,
        })
    return {"total": total, "rows": out}


def _id_text(df: pd.DataFrame, cols: list[str], rows: np.ndarray) -> list[str]:
    cols = [c for c in cols if c in df.columns]
    if not cols or not len(rows):
        return [""] * len(rows)
    part = df.iloc[rows][cols]
    return [" / ".join(v for v in r if v) for r in zip(*(_as_text(part[c]) for c in cols))]


def rows_page(cid: str, status: str = "", q: str = "", offset: int = 0, limit: int = 50,
              sort: str = "", pattern: str = "", rule: int = -1) -> dict[str, Any]:
    """Result rows, each with its groups: the group's score and, field by field, both values and how similar."""
    meta = get(cid)
    df = result(cid)
    if df is None:
        return {"total": 0, "rows": []}
    a, b = dataset(cid, meta, "a"), dataset(cid, meta, "b")
    if len(b) != len(df):
        return {"total": 0, "rows": [], "error": "The files changed since the last run: run the match again."}
    view = df
    if status == "shared_a":
        view = view[view["a_hits"] > 1]
    elif status:
        view = view[view["final"] == status]
    if pattern:
        view = view[view["pattern"] == pattern]
    if rule >= 0:
        view = view[((view["rules"].to_numpy().astype(np.int64) >> rule) & 1) == 1]
    elif rule == -2:                                    # no combination met
        view = view[view["rule"] == -1]
    if q.strip():
        view = view[_search_hit(meta, b, q)[view["b_row"].to_numpy()]]
    if sort == "score":
        view = view.sort_values("score", ascending=False, kind="stable")
    elif sort == "-score":
        view = view.sort_values("score", kind="stable")
    total = len(view)
    page = view.iloc[offset: offset + limit]
    records = page.to_dict("records")
    fields = _pairs_fields(meta, a, b, [(int(r["b_row"]), int(r["a_row"])) for r in records], _word_tables(cid))
    return {"total": total, "rows": [_row(meta, a, b, r, f) for r, f in zip(records, fields)]}


_words: dict[str, list[dict[str, float] | None]] = {}


def _word_tables(cid: str) -> list[dict[str, float] | None]:
    """Word weights of the last run, one table per mapped field (None for codes)."""
    if cid not in _words:
        path = _dir(cid) / "words.pkl"
        _words[cid] = pd.read_pickle(path) if path.exists() else []
    return _words[cid]


def _clean(v: Any) -> Any:
    return None if v is None or (isinstance(v, float) and v != v) else v


def _pairs_fields(meta: dict[str, Any], a: pd.DataFrame, b: pd.DataFrame, pairs: list[tuple[int, int]],
                  tables: list[dict[str, float] | None], group: str | None = None) -> list[list[dict[str, Any]]]:
    """For each pair of rows (B row, A row or -1): every mapped field (of one group, if given) with both values and
    how similar they are (0-100). Values are made comparable a whole page at a time."""
    out: list[list[dict[str, Any]]] = [[] for _ in pairs]
    if not pairs:
        return out
    b_rows = [br for br, _ar in pairs]
    a_rows = [max(ar, 0) for _br, ar in pairs]
    for k, m in enumerate(m for m in meta["mapping"] if m.get("a") and m.get("b")):
        if m["a"] not in a.columns or m["b"] not in b.columns or (group and pair_group(m) != group):
            continue
        method = m.get("method") or "text"
        weigh = _weigher(tables[k]) if k < len(tables) else None
        vbs = _as_text(b[m["b"]].iloc[b_rows])
        vas = [v if ar >= 0 else "" for v, (_br, ar) in zip(_as_text(a[m["a"]].iloc[a_rows]), pairs)]
        nb = normalize(pd.Series(vbs, dtype=object), method).tolist()
        na = normalize(pd.Series(vas, dtype=object), method).tolist()
        for j, (va, vb) in enumerate(zip(vas, vbs)):
            sim = similarity(na[j], nb[j], method, weigh) if va and vb and na[j] and nb[j] else None
            out[j].append({"group": pair_group(m), "a": m["a"], "b": m["b"], "va": va, "vb": vb,
                           "key": bool(m.get("key")), "sim": None if sim is None else round(100 * sim)})
    return out


def _pair_fields(meta: dict[str, Any], a: pd.DataFrame, b: pd.DataFrame, br: int, ar: int,
                 tables: list[dict[str, float] | None]) -> list[dict[str, Any]]:
    return _pairs_fields(meta, a, b, [(br, ar)], tables)[0]


def _row(meta: dict[str, Any], a: pd.DataFrame, b: pd.DataFrame, r: dict[str, Any],
         fields: list[dict[str, Any]] | None = None) -> dict[str, Any]:
    br, ar = int(r["b_row"]), int(r["a_row"])
    run_groups = (meta.get("last_run") or {}).get("groups") or [{"name": g["name"], "role": g["role"]} for g in groups_of(meta)]
    by_group: dict[str, list[dict[str, Any]]] = {g["name"]: [] for g in run_groups}
    if fields is None:
        fields = _pair_fields(meta, a, b, br, ar, _word_tables(meta["id"]))
    for f in [dict(x) for x in fields]:
        by_group.setdefault(f.pop("group"), []).append(f)
    groups = []
    for g_index, g in enumerate(run_groups):
        groups.append({"name": g["name"], "role": g["role"], "score": _clean(r.get(f"g{g_index}")),
                       "note": r.get(f"g{g_index}_note") or "", "fields": by_group.pop(g["name"], [])})
    for name, fields in by_group.items():                 # grouped differently since the run
        groups.append({"name": name, "role": "record", "score": None, "note": "not in the last run", "fields": fields})
    return {
        "b_row": br, "a_row": ar, "status": r["status"], "final": r["final"], "decision": r["decision"],
        "score": _clean(r["score"]), "record": _clean(r["record"]), "detail": _clean(r["detail"]),
        "second": _clean(r["second"]), "reason": r["reason"], "pattern": r.get("pattern", ""),
        "matched_on": _rule_name(meta, int(r.get("rule", -1))),
        "a_hits": int(r["a_hits"]),
        "b_id": _id_text(b, meta["sides"]["b"]["id_cols"], np.array([br]))[0],
        "a_id": _id_text(a, meta["sides"]["a"]["id_cols"], np.array([ar]))[0] if ar >= 0 else "",
        "b_source": f"{b['_source'].iloc[br]} line {b['_line'].iloc[br]}",
        "a_source": f"{a['_source'].iloc[ar]} line {a['_line'].iloc[ar]}" if ar >= 0 else "",
        "groups": groups,
    }


def _rule_name(meta: dict[str, Any], k: int) -> str:
    rules = (meta.get("last_run") or {}).get("rules") or []
    return rule_label(rules[k]) if 0 <= k < len(rules) else ""


def decide(cid: str, b_rows: list[int], decision: str) -> dict[str, Any] | None:
    if decision not in ("same", "new_detail", "different", ""):
        raise ValueError("decision must be same, new_detail, different or empty")
    meta = get(cid)
    decisions = meta.setdefault("decisions", {})
    for br in b_rows:
        if decision:
            decisions[str(int(br))] = decision
        else:
            decisions.pop(str(int(br)), None)
    save_meta(meta)
    return summary(cid)


def search(cid: str, q: str, scope: str = "mapped", limit: int = 50) -> dict[str, Any]:
    """Rows of both systems that contain the text, in the mapped and id columns (scope=all: every column)."""
    meta = get(cid)
    needle = _base([q])[0]
    out: dict[str, Any] = {}
    res = result(cid)
    for side in ("a", "b"):
        df = dataset(cid, meta, side)
        mapped = [m[side] for m in meta["mapping"] if m.get(side) in df.columns]
        cols = data_columns(df) if scope == "all" else list(dict.fromkeys(meta["sides"][side]["id_cols"] + mapped))
        cols = [c for c in cols if c in df.columns] or data_columns(df)
        hit = np.zeros(len(df), dtype=bool)
        if needle:
            for c in cols:
                hit |= _base(_as_text(df[c])).str.contains(needle, regex=False).to_numpy()
        rows = np.flatnonzero(hit)
        shown = rows[:limit]
        part = df.iloc[shown]
        records = []
        status = None
        if side == "b" and res is not None and len(res) == len(df):
            status = res["final"].to_numpy()
        for k, r in enumerate(shown.tolist()):
            values = {c: v for c, v in zip(cols, (_as_text(part[c].iloc[[k]])[0] for c in cols)) if v}
            records.append({"row": r, "source": f"{part['_source'].iloc[k]} line {part['_line'].iloc[k]}",
                            "values": values, "status": None if status is None else status[r]})
        out[side] = {"total": int(len(rows)), "columns": cols, "rows": records}
    return out


def field_similarities(meta: dict[str, Any], a: pd.DataFrame, b: pd.DataFrame, res: pd.DataFrame,
                       memo: dict | None = None) -> list[np.ndarray]:
    """For every result row and mapped field: how similar the two values are (0-100, NaN when one is empty).
    `memo` keeps the normalized columns and the scores between calls on the same data (one report)."""
    memo = {} if memo is None else memo
    tables = _word_tables(meta["id"])
    mapping = [m for m in meta["mapping"] if m.get("a") and m.get("b")]
    a_rows, b_rows = res["a_row"].to_numpy(), res["b_row"].to_numpy()
    out = []
    for k, m in enumerate(mapping):
        method = m.get("method") or "text"
        weigh = _weigher(tables[k]) if k < len(tables) else None
        an = memo.get(("a", m["a"], method))
        if an is None:
            an = memo[("a", m["a"], method)] = normalize(a[m["a"]], method).tolist() if m["a"] in a.columns else [""] * len(a)
        bn = memo.get(("b", m["b"], method))
        if bn is None:
            bn = memo[("b", m["b"], method)] = normalize(b[m["b"]], method).tolist() if m["b"] in b.columns else [""] * len(b)
        sims = np.full(len(res), np.nan)
        cache: dict[tuple[str, str], float] = memo.setdefault(("sims", k), {})
        for j, (ar, br) in enumerate(zip(a_rows.tolist(), b_rows.tolist())):
            if ar < 0:
                continue
            va, vb = an[ar], bn[br]
            if va and vb:
                key = (va, vb)
                s = cache.get(key)
                if s is None:
                    s = cache[key] = similarity(va, vb, method, weigh)
                sims[j] = round(100 * s)
        out.append(sims)
    return out


def load_frame(cid: str) -> pd.DataFrame:
    """The B rows to load (new, and new detail with the existing A id), with every B column."""
    meta = get(cid)
    res = result(cid)
    if res is None:
        raise ValueError("Run the match first.")
    a, b = dataset(cid, meta, "a"), dataset(cid, meta, "b")
    if len(b) != len(res):
        raise ValueError("The files changed since the last run: run the match again.")
    names = labels(meta)
    la = meta["sides"]["a"]["label"]
    load = res["final"].isin(["new", "new_detail"]).to_numpy()
    rows = res[load]
    a_rows = rows["a_row"].to_numpy()
    a_id = np.array([""] * len(rows), dtype=object)
    detail = (rows["final"] == "new_detail").to_numpy() & (a_rows >= 0)
    a_id[detail] = _id_text(a, meta["sides"]["a"]["id_cols"], a_rows[detail])
    out = b.iloc[rows["b_row"].to_numpy()][data_columns(b)].reset_index(drop=True)
    out.insert(0, f"Existing {la} record", a_id)
    out.insert(0, "Outcome", [names.get(s, {}).get("label", s) for s in rows["final"]])
    return out
