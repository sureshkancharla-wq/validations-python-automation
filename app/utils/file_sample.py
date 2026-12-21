"""Read only the top rows of an uploaded file, however large it is."""

from __future__ import annotations

import io
import re
import zipfile
from typing import Any, BinaryIO

import pandas as pd

from app.services.eda_service import _READ_OPTS, has_label_row

SAMPLE_ROWS = 20

_CHUNK = 1 << 20
_SHEET = re.compile(r"xl/worksheets/[^/]+\.xml")
_ROW = re.compile(rb"<(?:(\w+):)?row[\s>/]")
_STRING = re.compile(rb"<(?:(\w+):)?si[\s>/]")
_STRING_CELL = re.compile(   # a cell whose value is a position in the workbook's shared text list
    rb"(<(?:\w+:)?c\s(?=[^>]*\bt=[\"']s[\"'])[^>]*(?<!/)>(?:(?!</(?:\w+:)?c>).)*?<(?:\w+:)?v>\s*)(\d+)", re.DOTALL)


def _head(stream: BinaryIO, item: re.Pattern[bytes], count: int, closing: tuple[bytes, ...]) -> bytes:
    """XML up to the end of the first `count` items, closed with the given tags; the rest is not read."""
    xml, position, seen = bytearray(), 0, 0
    while chunk := stream.read(_CHUNK):
        xml += chunk
        while match := item.search(xml, position):
            seen += 1
            position = match.end()
            if seen > count:
                prefix = match.group(1) + b":" if match.group(1) else b""
                return bytes(xml[:match.start()]) + b"".join(b"</" + prefix + tag + b">" for tag in closing)
        position = max(position, len(xml) - 64)   # a tag may continue in the next chunk
    return bytes(xml)


def _pick_texts(stream: BinaryIO, wanted: set[int]) -> bytes:
    """Shared text list holding only the wanted entries, in ascending order of their old position."""
    xml, scan, start, index = bytearray(), 0, 0, -1    # `index` is the entry that begins at `start`
    kept: list[bytes] = []
    last = max(wanted, default=-1)
    prefix, more = b"", True
    while index <= last and more:
        chunk = stream.read(_CHUNK)
        more = bool(chunk)
        xml += chunk
        while index <= last and (match := _STRING.search(xml, scan)):
            if index < 0 or index in wanted:           # everything before the first entry is the list's opening tag
                kept.append(bytes(xml[start:match.start()]))
            prefix = match.group(1) + b":" if match.group(1) else b""
            start, scan, index = match.start(), match.end(), index + 1
        if index < 0 or index in wanted:
            scan = max(scan, len(xml) - 64)            # a tag may continue in the next chunk
        else:                                          # not needed: drop what has been searched
            cut = max(scan, len(xml) - 64)
            del xml[:cut]
            start = scan = 0
    closing = b"</" + prefix + b"sst>"
    if index < 0:
        return bytes(xml)
    if index in wanted and not more:                   # the list's very last entry, with the closing tag
        return b"".join(kept) + bytes(xml[start:])
    return b"".join(kept) + closing


def workbook_head(source: bytes | BinaryIO, rows: int) -> io.BytesIO:
    """Copy of an .xlsx whose sheets end after `rows` rows, holding only the texts those rows use."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(source) if isinstance(source, bytes) else source) as book, \
            zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as target:
        sheets: dict[str, bytes] = {}
        for info in book.infolist():
            if _SHEET.fullmatch(info.filename):
                with book.open(info) as stream:
                    sheets[info.filename] = _head(stream, _ROW, rows, (b"sheetData", b"worksheet"))
        wanted = {int(m.group(2)) for xml in sheets.values() for m in _STRING_CELL.finditer(xml)}
        position = {old: b"%d" % new for new, old in enumerate(sorted(wanted))}
        for name, xml in sheets.items():
            target.writestr(name, _STRING_CELL.sub(lambda m: m.group(1) + position[int(m.group(2))], xml))
        for info in book.infolist():
            if info.filename == "xl/sharedStrings.xml":
                with book.open(info) as stream:
                    target.writestr(info.filename, _pick_texts(stream, wanted))
            elif info.filename not in sheets:
                target.writestr(info, book.read(info))
    out.seek(0)
    return out


def read_sample(source: BinaryIO, filename: str, rows: int = SAMPLE_ROWS) -> list[dict[str, Any]]:
    """First `rows` data rows of every sheet: name, columns, rows, and SAP field descriptions if row 2 holds them."""
    limit = rows + 10   # room for a description row and blank rows
    source.seek(0)
    if filename.lower().endswith(".csv"):
        frames = {"Sheet1": pd.read_csv(source, nrows=limit, dtype=str, keep_default_na=False, na_values=[""])}
    elif zipfile.is_zipfile(source):
        source.seek(0)
        frames = pd.read_excel(workbook_head(source, limit + 1), sheet_name=None, engine="calamine", **_READ_OPTS)
    else:   # old .xls format, at most 65,536 rows
        source.seek(0)
        frames = pd.read_excel(source, sheet_name=None, engine="calamine", nrows=limit, **_READ_OPTS)

    samples = []
    for name, df in frames.items():
        df = df.dropna(how="all")
        df.columns = [str(c) for c in df.columns]
        descriptions: dict[str, str] = {}
        if has_label_row(df):
            descriptions = {c: str(v) for c, v in df.iloc[0].items() if pd.notna(v)}
            df = df.iloc[1:]
        samples.append({
            "name": str(name),
            "columns": list(df.columns),
            "descriptions": descriptions,
            "rows": df.head(rows).astype(object).where(df.head(rows).notna(), "").to_dict(orient="records"),
        })
    return samples
