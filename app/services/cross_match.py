"""Cross-system match: are the records of one system (B, e.g. IFS customers) already in another (A, e.g. ECC)?

Generic for any master data compared on text: customers, vendors, materials, ... Each side holds any number of
files (txt / csv / Excel). A side is built from its main table(s), stacked when there are several with the same
layout (an export split into parts), plus tables joined to them (e.g. addresses). The user maps fields of A to
fields of B, each with a way of comparing (name, address, code, ...), a weight, and whether it describes the record
or a detail of it (the address). Every B row then gets the most similar A row and a status:

    exists       the record and its detail are in A: no need to load it
    new_detail   the record is in A, but this detail (address) is not: load only the detail
    review       similar, not sure: a person decides
    new          not in A: load it

Only rows that share a rare word or value are compared (blocking), so 100k x 100k rows take seconds, not hours.
"""

from __future__ import annotations

import csv
import io
import json
import math
import re
import shutil
import threading
import time
import unicodedata
import uuid
from collections import OrderedDict
from difflib import SequenceMatcher
from functools import lru_cache
from pathlib import Path
from typing import Any, Callable

import numpy as np
import pandas as pd

from app.config import DATA_DIR
from app.services import progress

MATCH_DIR = DATA_DIR / "match"
TEXT_SUFFIXES = (".csv", ".txt", ".tsv", ".dat", ".prn")
EXCEL_SUFFIXES = (".xlsx", ".xls", ".xlsm")
SUFFIXES = TEXT_SUFFIXES + EXCEL_SUFFIXES
METHODS = ("name", "address", "text", "exact", "code", "number")
STATUSES = ("exists", "new_detail", "review", "new")
STATUS_LABELS = {
    "exists": "Exists — skip", "new_detail": "Exists, new detail — load the detail only",
    "review": "Review", "new": "New — load",
}
DEFAULT_SETTINGS = {"match": 90, "review": 70}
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
    return json.loads(path.read_text(encoding="utf-8"))


def save_meta(meta: dict[str, Any]) -> None:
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
    rows = list(csv.reader(io.StringIO("\n".join(lines)), delimiter=delimiter, quotechar='"'))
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


def dataset(cid: str, meta: dict[str, Any], side: str) -> pd.DataFrame:
    """Rows of one side with columns _source and _line (where each row came from)."""
    s = meta["sides"][side]
    key = (cid, side, _setup_key(s))
    with _datasets_lock:
        if key in _datasets:
            _datasets.move_to_end(key)
            return _datasets[key]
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
    data = data.reset_index(drop=True)
    with _datasets_lock:
        _datasets[key] = data
        while len(_datasets) > 4:
            _datasets.popitem(last=False)
    return data


def data_columns(df: pd.DataFrame) -> list[str]:
    return [c for c in df.columns if c not in ("_source", "_line")]


# ── Making values comparable ────────────────────────────────────────────────────────────────────────────────

_LEGAL = ("LTD LIMITED PVT PRIVATE INC INCORPORATED CORP CORPORATION CO COMPANY LLC LLP GMBH MBH AG KG KGAA OHG "
          "SA SAS SARL SL SRL SPA BV NV PLC PTY AB OY AS APS SE GROUP THE AND OF UND ET DE")
_LEGAL_RE = re.compile(r"\b(?:" + "|".join(_LEGAL.split()) + r")\b")
_ADDRESS_WORDS = {
    "STREET": "ST", "STR": "ST", "STRASSE": "ST", "ROAD": "RD", "AVENUE": "AVE", "AV": "AVE",
    "BOULEVARD": "BLVD", "DRIVE": "DR", "LANE": "LN", "PLACE": "PL", "SQUARE": "SQ", "COURT": "CT",
    "SUITE": "STE", "FLOOR": "FL", "BUILDING": "BLDG", "NORTH": "N", "SOUTH": "S", "EAST": "E", "WEST": "W",
    "POSTBOX": "POBOX", "PO BOX": "POBOX", "P O BOX": "POBOX", "NO": "", "NUMBER": "",
}
_ADDRESS_RE = re.compile(r"\b(?:" + "|".join(sorted((re.escape(k) for k in _ADDRESS_WORDS), key=len, reverse=True)) + r")\b")
_GLUED_STREET = re.compile(r"(?<=[A-Z])(?:STRASSE|STR)\b")       # HAUPTSTRASSE -> HAUPT ST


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
        s = pd.Series(texts, dtype=object).str.strip().str.upper()
        return _no_zeros(s).where(s != "", "")
    s = _base(texts)
    if method == "code":
        return _no_zeros(s.str.replace(" ", "", regex=False)).where(s != "", "")
    if method == "number":
        d = pd.Series(texts, dtype=object).str.replace(r"\D+", "", regex=True).str.lstrip("0")
        return d.str[-9:]                          # phone numbers: +49 30 1234567 == 030 1234567
    if method == "name":
        s = s.str.replace(_LEGAL_RE, " ", regex=True)
    elif method == "address":
        s = s.str.replace(_GLUED_STREET, " ST", regex=True)
        s = s.str.replace(_ADDRESS_RE, lambda m: _ADDRESS_WORDS[m.group(0)], regex=True)
    return s.str.replace(r"\s+", " ", regex=True).str.strip()


FUZZY = ("name", "address", "text")


@lru_cache(maxsize=500_000)
def _word_sim(x: str, y: str) -> float:
    """Two words: 1 when equal; a typo (MAMAKAAN ~ MAMKAAN) counts nearly whole; different words count nothing.
    Numbers are equal or not."""
    if x == y:
        return 1.0
    if x.isdigit() or y.isdigit() or abs(len(x) - len(y)) > 2 or min(len(x), len(y)) < 3:
        return 0.0
    r = SequenceMatcher(None, x, y, autojunk=False).ratio()
    return r if r >= 0.8 else 0.0


Weight = Callable[[str], float]


def similarity(a: str, b: str, method: str, weight: Weight | None = None) -> float:
    """0-1. Codes and numbers are equal or not. Names, addresses and texts are compared word by word, in any
    order: every word is paired with its most similar word on the other side. `weight` gives rare words more say
    than common ones (STEEL, TRADERS, STREET), so SHARMA STEEL and VERMA STEEL are not the same company.
    Different house numbers make two addresses different whatever the street name."""
    if not a or not b:
        return 0.0
    if a == b:
        return 1.0
    if method not in FUZZY:
        if method == "number" and min(len(a), len(b)) >= 7 and (a.endswith(b) or b.endswith(a)):
            return 1.0
        return 0.0
    if a.replace(" ", "") == b.replace(" ", ""):
        return 1.0                                 # MAMA KAAN == MAMAKAAN
    sa, sb = set(a.split()), set(b.split())
    w = weight or (lambda _word: 1.0)
    got = total = 0.0
    for words, others in ((sa, sb), (sb, sa)):
        for x in words:
            wx = w(x)
            total += wx
            got += wx * (1.0 if x in others else max((_word_sim(x, y) for y in others), default=0.0))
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


# ── Suggesting the field map ───────────────────────────────────────────────────────────────────────────────

# group: (names, method, part, weight, key)
_GROUPS: dict[str, tuple[set[str], str, str, int, bool]] = {
    "name": ({"NAME", "NAME1", "NAMEORG1", "CUSTOMERNAME", "CUSTNAME", "VENDORNAME", "SUPPLIERNAME", "COMPANY",
              "COMPANYNAME", "BUNAME", "MCOD1", "PARTNERNAME", "ACCOUNTNAME", "FIRMNAME", "BUSINESSNAME",
              "NAME1TEXT", "SUPPLIER", "CUSTOMER"}, "name", "record", 5, False),
    "name2": ({"NAME2", "NAMEORG2", "NAMECO", "NAME3", "NAMEORG3"}, "name", "record", 1, False),
    "street": ({"STRAS", "STREET", "ADDRESS", "ADDRESS1", "ADDRESSLINE1", "ADDR1", "STREETADDRESS", "STRSUPPL1",
                "ADDRESSLINE", "STREET1", "LINE1"}, "address", "detail", 2, False),
    "street2": ({"ADDRESS2", "ADDRESSLINE2", "ADDR2", "STRSUPPL2", "STREET2", "LINE2"}, "address", "detail", 1, False),
    "house": ({"HOUSENUM1", "HOUSENO", "HAUSN", "HOUSENUMBER", "HNO"}, "code", "detail", 1, False),
    "postcode": ({"PSTLZ", "POSTCODE1", "ZIP", "ZIPCODE", "POSTCODE", "POSTALCODE", "PLZ", "PINCODE"},
                 "code", "detail", 1, False),
    "city": ({"ORT01", "CITY", "CITY1", "TOWN", "MCOD3", "LOCATION"}, "text", "record", 1, False),
    "region": ({"REGIO", "REGION", "STATE", "COUNTY", "PROVINCE", "STATECODE"}, "exact", "record", 1, False),
    "country": ({"LAND1", "COUNTRY", "COUNTRYCODE", "COUNTRYKEY", "COUNTRYID"}, "exact", "record", 1, False),
    "tax": ({"STCEG", "VAT", "VATNO", "VATNUMBER", "VATREGNO", "VATID", "TAXID", "TAXNUMBER", "TAXNO", "STCD1",
             "STCD2", "STCD3", "GSTIN", "GSTNO", "PAN", "EIN", "TAXREGNO"}, "code", "record", 3, True),
    "phone": ({"TELF1", "TELNUMBER", "PHONE", "PHONENO", "TELEPHONE", "MOBILE", "TEL", "PHONENUMBER"},
              "number", "record", 1, False),
    "email": ({"SMTPADDR", "EMAIL", "EMAILADDRESS", "MAIL", "EMAILID"}, "exact", "record", 1, False),
    "legacy": ({"ALTKN", "OLDNUMBER", "LEGACYID", "LEGACYNO", "EXTERNALID", "OLDID", "PREVIOUSACCOUNT"},
               "code", "record", 3, True),
}


def _name_key(column: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", column.rsplit(".", 1)[-1].upper())


def _group(column: str) -> str | None:
    key = _name_key(column)
    for g, (names, *_rest) in _GROUPS.items():
        if key in names:
            return g
    return None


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


def suggest_mapping(a: pd.DataFrame, b: pd.DataFrame) -> list[dict[str, Any]]:
    """Pairs of columns that look like the same field: same kind of name (NAME1 ~ CUSTOMER_NAME, STRAS ~ STREET),
    or many shared values. Each column is used once, best pairs first."""
    a_cols, b_cols = data_columns(a), data_columns(b)
    a_sets = {c: _value_set(a[c]) for c in a_cols}
    b_sets = {c: _value_set(b[c]) for c in b_cols}
    candidates = []
    for ca in a_cols:
        ga, ka = _group(ca), _name_key(ca)
        for cb in b_cols:
            gb, kb = _group(cb), _name_key(cb)
            score, why = 0.0, ""
            if ga and ga == gb:
                score, why = 0.95, "same kind of field"
            elif ka and ka == kb:
                score, why = 1.0, "same name"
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
        g = _group(ca) or _group(cb)
        if g:
            _names, method, part, weight, key = _GROUPS[g]
        else:
            method, part, weight, key = _guess_method(a[ca]), "record", 1, False
            if "shared values" in why and method in ("code", "exact") and len(a_sets[ca]) >= 0.9 * min(len(a), 20_000):
                key, weight = True, 3              # unique values found on both sides: e.g. an old account number
        out.append({"a": ca, "b": cb, "method": method, "part": part, "weight": weight, "key": key,
                    "why": why, "confidence": round(100 * score)})
    order = {g: i for i, g in enumerate(_GROUPS)}
    return sorted(out, key=lambda m: order.get(_group(m["a"]) or _group(m["b"]) or "", 99))


# ── Matching ───────────────────────────────────────────────────────────────────────────────────────────────

_CANDIDATES = 6          # most promising A rows compared in full for every B row
_TOKENS_PER_ROW = 8      # rarest words of a B row used to find them
_PREFIX = 4              # a word also counts by its first letters, so a typo at the end still finds the row


def _tokens(norm: list[pd.Series], methods: list[str]) -> list[list[str]]:
    """Words and values each row can be found by. Common words (TRADING, INDIA) find too many rows to be used,
    so pairs of words and a word together with a code (postcode, country) are added: they are much rarer."""
    n = len(norm[0]) if norm else 0
    fuzzy = [i for i, m in enumerate(methods) if m in FUZZY]
    exact = [i for i, m in enumerate(methods) if m not in FUZZY]
    columns = [s.tolist() for s in norm]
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
        rows.append(toks)
    return rows


def run(cid: str, on_progress: Callable[[float, str], None] | None = None) -> dict[str, Any]:
    """Match every B row against A and store the result. Returns the summary."""
    report = on_progress or (lambda done, message: progress.report(done, message))
    meta = get(cid)
    mapping = [m for m in meta["mapping"] if m.get("a") and m.get("b")]
    if not mapping:
        raise ValueError("Map at least one field of the two systems first.")
    settings = {**DEFAULT_SETTINGS, **(meta.get("settings") or {})}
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

    report(0.3, f"Indexing {len(a):,} {meta['sides']['a']['label']} rows")
    a_tokens = _tokens(a_norm, methods)
    index: dict[str, list[int]] = {}
    for r, toks in enumerate(a_tokens):
        for t in toks:
            index.setdefault(t, []).append(r)
    cap = max(200, int(len(a) * 0.002))
    df_count = {t: len(rows) for t, rows in index.items()}
    postings = {t: np.asarray(rows, dtype=np.int64) for t, rows in index.items() if len(rows) <= 5 * cap}
    del index, a_tokens

    keys = [i for i, m in enumerate(mapping) if m.get("key")]
    key_lookup = []
    for i in keys:
        lookup: dict[str, list[int]] = {}
        for r, v in enumerate(a_vals[i]):
            if v:
                lookup.setdefault(v, []).append(r)
        key_lookup.append((i, lookup))

    parts = [m.get("part") if m.get("part") in ("record", "detail") else "record" for m in mapping]
    weights = [max(0.0, float(m.get("weight") or 1)) for m in mapping]
    has_detail = any(p == "detail" and w > 0 for p, w in zip(parts, weights))
    cache: dict[tuple[int, str, str], float] = {}

    def score(br: int, ar: int) -> tuple[float | None, float | None, list[float]]:
        sims = []
        totals = {"record": [0.0, 0.0], "detail": [0.0, 0.0]}
        for i in range(len(mapping)):
            va, vb = a_vals[i][ar], b_vals[i][br]
            if not va and not vb:
                sims.append(-1.0)
                continue
            if not va or not vb:
                if mapping[i].get("key"):               # a tax number one system does not hold says nothing
                    sims.append(-1.0)
                    continue
                sim, w = 0.0, weights[i] * 0.3          # known on one side only: counts, but less
            else:
                k = (i, va, vb)
                sim = cache.get(k)
                if sim is None:
                    sim = similarity(va, vb, methods[i], weighers[i])
                    if len(cache) < 2_000_000:
                        cache[k] = sim
                w = weights[i]
            sims.append(sim)
            t = totals[parts[i]]
            t[0] += w * sim
            t[1] += w
        rec = 100 * totals["record"][0] / totals["record"][1] if totals["record"][1] else None
        det = 100 * totals["detail"][0] / totals["detail"][1] if totals["detail"][1] else None
        return rec, det, sims

    b_tokens = _tokens(b_norm, methods)
    n = len(b)
    out_a = np.full(n, -1, dtype=np.int64)
    out_score = np.zeros(n)
    out_record = np.full(n, np.nan)
    out_detail = np.full(n, np.nan)
    out_second = np.zeros(n)
    out_reason = [""] * n
    step = max(1, n // 100)
    started = time.monotonic()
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
        known = sorted((t for t in set(b_tokens[br]) if t in postings), key=df_count.__getitem__)
        toks = [t for t in known if df_count[t] <= cap][:_TOKENS_PER_ROW]
        if len(toks) < 2:                        # only common words: the rarest of them, though they find many rows
            toks = known[:2]
        cands = list(found)
        if toks:
            arrays = [postings[t] for t in toks]
            weights_t = np.repeat([1.0 / np.log2(1 + df_count[t]) + 0.1 for t in toks], [len(x) for x in arrays])
            rows, inverse = np.unique(np.concatenate(arrays), return_inverse=True)
            sums = np.bincount(inverse, weights_t)
            top = rows[np.argsort(-sums, kind="stable")[:_CANDIDATES]].tolist()
            cands += [r for r in top if r not in found]
        best = (-1.0, -1, None, None, "")
        second = 0.0
        for ar in cands:
            rec, det, sims = score(br, ar)
            if ar in found:
                rec = 100.0
            combined = (rec or 0) if det is None or not has_detail else 0.6 * (rec or 0) + 0.4 * det
            if combined > best[0]:
                second = max(second, best[0])
                reason = f"same {found[ar]}" if ar in found else ", ".join(
                    f"{mapping[i]['b']} {round(100 * s)}%" for i, s in enumerate(sims) if s >= 0)
                best = (combined, ar, rec, det, reason)
            else:
                second = max(second, combined)
        if best[1] >= 0:
            out_a[br], out_score[br], out_second[br], out_reason[br] = best[1], best[0], max(second, 0), best[4]
            out_record[br] = np.nan if best[2] is None else best[2]
            out_detail[br] = np.nan if best[3] is None else best[3]

    report(0.92, "Deciding what to load")
    status = classify(out_record, out_detail, out_a, settings, has_detail)
    result = pd.DataFrame({
        "b_row": np.arange(n), "status": status, "score": out_score.round(1),
        "record": out_record.round(1), "detail": out_detail.round(1), "a_row": out_a,
        "second": out_second.round(1), "reason": out_reason,
    })
    hits = result.loc[result["status"].isin(["exists", "new_detail"]), "a_row"].value_counts()
    result["a_hits"] = result["a_row"].map(hits).fillna(0).astype(int)
    result.to_pickle(_dir(cid) / "result.pkl")
    pd.to_pickle(tables, _dir(cid) / "words.pkl")
    _words.pop(cid, None)
    meta = get(cid)                                      # decisions may have changed while running
    meta["last_run"] = {"at": time.time(), "rows_a": len(a), "rows_b": n, "has_detail": has_detail,
                        "setup": _run_key(meta), "settings": settings,
                        "seconds": round(time.monotonic() - started, 1)}
    save_meta(meta)
    report(1.0, "Done")
    return summary(cid)


def _run_key(meta: dict[str, Any]) -> str:
    return json.dumps([_setup_key(meta["sides"]["a"]), _setup_key(meta["sides"]["b"]), meta["mapping"]], sort_keys=True)


def classify(record: np.ndarray, detail: np.ndarray, a_row: np.ndarray, settings: dict[str, Any],
             has_detail: bool) -> np.ndarray:
    hi, lo = float(settings["match"]), float(settings["review"])
    rec = np.nan_to_num(record, nan=0.0)
    det = np.nan_to_num(detail, nan=100.0)               # no detail known on either side: the record decides
    status = np.full(len(rec), "new", dtype=object)
    status[(rec >= lo) & (a_row >= 0)] = "review"
    same = (rec >= hi) & (a_row >= 0)
    if has_detail:
        status[same & (det >= hi)] = "exists"
        status[same & (det < hi) & (det >= lo)] = "review"
        status[same & (det < lo)] = "new_detail"
    else:
        status[same] = "exists"
    return status


# ── Results ────────────────────────────────────────────────────────────────────────────────────────────────

def result(cid: str) -> pd.DataFrame | None:
    path = _dir(cid) / "result.pkl"
    if not path.exists():
        return None
    df = pd.read_pickle(path)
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
    return {
        "counts": {s: int(counts.get(s, 0)) for s in STATUSES},
        "decided": int((df["decision"] != "").sum()),
        "ambiguous": int(((df["final"] == "exists") & (df["second"] >= df["score"] - 2) & (df["second"] > 0)).sum()),
        "shared_a": int((df["a_hits"] > 1).sum()),
        "stale": (meta.get("last_run") or {}).get("setup") != _run_key(meta),
        "last_run": meta.get("last_run"),
    }


def _id_text(df: pd.DataFrame, cols: list[str], rows: np.ndarray) -> list[str]:
    cols = [c for c in cols if c in df.columns]
    if not cols or not len(rows):
        return [""] * len(rows)
    part = df.iloc[rows][cols]
    return [" / ".join(v for v in r if v) for r in zip(*(_as_text(part[c]) for c in cols))]


def rows_page(cid: str, status: str = "", q: str = "", offset: int = 0, limit: int = 50,
              sort: str = "") -> dict[str, Any]:
    """Result rows with the mapped values of both sides and how similar each pair is."""
    meta = get(cid)
    df = result(cid)
    if df is None:
        return {"total": 0, "rows": []}
    a, b = dataset(cid, meta, "a"), dataset(cid, meta, "b")
    if len(b) != len(df):
        return {"total": 0, "rows": [], "error": "The files changed since the last run: run the match again."}
    view = df
    if status == "ambiguous":
        view = view[(view["final"] == "exists") & (view["second"] >= view["score"] - 2) & (view["second"] > 0)]
    elif status == "shared_a":
        view = view[view["a_hits"] > 1]
    elif status:
        view = view[view["final"] == status]
    if q.strip():
        needle = _base([q])[0]
        mapped_b = [m["b"] for m in meta["mapping"] if m.get("b") in b.columns]
        cols = list(dict.fromkeys(meta["sides"]["b"]["id_cols"] + mapped_b))
        cols = [c for c in cols if c in b.columns]
        hit = np.zeros(len(b), dtype=bool)
        for c in cols:
            hit |= _base(_as_text(b[c])).str.contains(needle, regex=False).to_numpy()
        view = view[hit[view["b_row"].to_numpy()]]
    if sort == "score":
        view = view.sort_values("score", ascending=False, kind="stable")
    elif sort == "-score":
        view = view.sort_values("score", kind="stable")
    total = len(view)
    page = view.iloc[offset: offset + limit]
    return {"total": total, "rows": [_row(meta, a, b, r) for r in page.to_dict("records")]}


_words: dict[str, list[dict[str, float] | None]] = {}


def _word_tables(cid: str) -> list[dict[str, float] | None]:
    """Word weights of the last run, one table per mapped field (None for codes)."""
    if cid not in _words:
        path = _dir(cid) / "words.pkl"
        _words[cid] = pd.read_pickle(path) if path.exists() else []
    return _words[cid]


def _row(meta: dict[str, Any], a: pd.DataFrame, b: pd.DataFrame, r: dict[str, Any]) -> dict[str, Any]:
    br, ar = int(r["b_row"]), int(r["a_row"])
    fields = []
    tables = _word_tables(meta["id"])
    for k, m in enumerate(meta["mapping"]):
        if m.get("a") not in a.columns or m.get("b") not in b.columns:
            continue
        method = m.get("method") or "text"
        weigh = _weigher(tables[k]) if k < len(tables) else None
        vb = _as_text(b[m["b"]].iloc[[br]])[0]
        va = _as_text(a[m["a"]].iloc[[ar]])[0] if ar >= 0 else ""
        sim = similarity(normalize(pd.Series([va]), method)[0], normalize(pd.Series([vb]), method)[0], method,
                         weigh) if va and vb else None
        fields.append({"a": m["a"], "b": m["b"], "va": va, "vb": vb, "part": m.get("part", "record"),
                       "sim": None if sim is None else round(100 * sim)})
    clean = lambda v: None if v is None or (isinstance(v, float) and v != v) else v   # noqa: E731
    return {
        "b_row": br, "a_row": ar, "status": r["status"], "final": r["final"], "decision": r["decision"],
        "score": clean(r["score"]), "record": clean(r["record"]), "detail": clean(r["detail"]),
        "second": clean(r["second"]), "reason": r["reason"], "a_hits": int(r["a_hits"]),
        "b_id": _id_text(b, meta["sides"]["b"]["id_cols"], np.array([br]))[0],
        "a_id": _id_text(a, meta["sides"]["a"]["id_cols"], np.array([ar]))[0] if ar >= 0 else "",
        "b_source": f"{b['_source'].iloc[br]} line {b['_line'].iloc[br]}",
        "a_source": f"{a['_source'].iloc[ar]} line {a['_line'].iloc[ar]}" if ar >= 0 else "",
        "fields": fields,
    }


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


def report_frames(cid: str, what: str = "report") -> dict[str, pd.DataFrame]:
    """Sheets of the Excel download. what=load: only the B rows to load."""
    meta = get(cid)
    res = result(cid)
    if res is None:
        raise ValueError("Run the match first.")
    a, b = dataset(cid, meta, "a"), dataset(cid, meta, "b")
    if len(b) != len(res):
        raise ValueError("The files changed since the last run: run the match again.")
    la, lb = meta["sides"]["a"]["label"], meta["sides"]["b"]["label"]
    a_rows = res["a_row"].to_numpy()
    has_a = a_rows >= 0
    a_id = np.array([""] * len(res), dtype=object)
    a_id[has_a] = _id_text(a, meta["sides"]["a"]["id_cols"], a_rows[has_a])
    b_id = _id_text(b, meta["sides"]["b"]["id_cols"], res["b_row"].to_numpy())
    label = res["final"].map(STATUS_LABELS)

    load = res["final"].isin(["new", "new_detail"]).to_numpy()
    load_rows = b.iloc[np.flatnonzero(load)][data_columns(b)].reset_index(drop=True)
    load_rows.insert(0, f"Existing {la} id", a_id[load])
    load_rows.insert(0, "Status", label[load].to_numpy())
    if what == "load":
        return {f"Load into {la}"[:31]: load_rows}

    results = pd.DataFrame({
        "Status": label, "Score": res["score"], "Record score": res["record"], "Detail score": res["detail"],
        f"{lb} id": b_id, f"{la} id": a_id, "Why": res["reason"], "Decision": res["decision"],
        f"{lb} source": (b["_source"].astype(str) + " line " + b["_line"].astype(str)).to_numpy(),
    })
    for m in meta["mapping"]:
        if m.get("a") in a.columns and m.get("b") in b.columns:
            results[f"{lb}: {m['b']}"] = _as_text(b[m["b"]])
            va = np.array([""] * len(res), dtype=object)
            va[has_a] = _as_text(a[m["a"]].iloc[a_rows[has_a]])
            results[f"{la}: {m['a']}"] = va
    counts = res["final"].value_counts()
    summary_rows = [("Comparison", meta["name"]), ("Existing system (A)", la), ("System to load (B)", lb),
                    (f"{la} rows", len(a)), (f"{lb} rows", len(b))]
    summary_rows += [(STATUS_LABELS[s], int(counts.get(s, 0))) for s in STATUSES]
    summary_rows += [("Match from score", meta["settings"].get("match")), ("Review from score", meta["settings"].get("review"))]
    summary_rows += [(f"Map: {m['b']} → {m['a']}", f"{m.get('method')}, {m.get('part')}, weight {m.get('weight')}"
                      + (", key" if m.get("key") else "")) for m in meta["mapping"]]
    xref = res["final"].isin(["exists", "new_detail"]).to_numpy()
    return {
        "Summary": pd.DataFrame(summary_rows, columns=["Item", "Value"]),
        "Results": results,
        "Review": results[res["final"].to_numpy() == "review"],
        "Load file": load_rows,
        "Cross reference": pd.DataFrame({f"{lb} id": np.array(b_id, dtype=object)[xref], f"{la} id": a_id[xref],
                                         "Status": label[xref].to_numpy(), "Score": res["score"][xref].to_numpy()}),
    }
