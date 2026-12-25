"""Normalize a profiled file: values that are empty, only spaces or only zeros become real blanks.

Everything else is written back unchanged, so the result can be profiled and checked like the original. Values count as
"only zeros" in the same way as in the field count summary: 0, 000, 0.0, 0,00, -0, .0 (text or number).
Zeros are blanked only in columns that hold nothing else: where a column has other values too (quantities 0, 5, 12),
0 is a real value and stays.
"""

from __future__ import annotations

import csv
import io
import math
import re
import zipfile
from datetime import date, datetime, time
from typing import Any, Iterable, Iterator

import numpy as np
import pandas as pd

from app.services import progress
from app.services.precheck_core import _ZERO_TEXT, norm

_SECONDS_PER_CELL = 1.9e-6      # writing, measured on 2 million cells; only moves the progress bar


def _flags(values: pd.Series) -> tuple[np.ndarray, np.ndarray]:
    """(empty, zero) per row: empty = text that is blank or only spaces; zero = a value that is only zeros.

    Real nulls are already blank and are counted by neither. Distinct values are checked once each.
    """
    n = len(values)
    empty, zero = np.zeros(n, bool), np.zeros(n, bool)
    if values.dtype == bool or pd.api.types.is_bool_dtype(values):
        return empty, zero
    if pd.api.types.is_numeric_dtype(values):
        zero = (values == 0).to_numpy(na_value=False)
        return empty, zero
    codes, uniques = pd.factorize(values, use_na_sentinel=True)
    if not len(uniques):
        return empty, zero
    is_empty = np.zeros(len(uniques), bool)
    is_zero = np.zeros(len(uniques), bool)
    for i, value in enumerate(uniques):
        if isinstance(value, str):
            text = value.strip()
            if not text:
                is_empty[i] = True
            elif text[0] in "+-.,0" and _ZERO_TEXT.fullmatch(text):
                is_zero[i] = True
        elif isinstance(value, (bool, np.bool_)):
            continue
        elif isinstance(value, (int, float, np.integer, np.floating)) and not (isinstance(value, float) and math.isnan(value)):
            is_zero[i] = value == 0
    valid = codes >= 0
    empty[valid] = is_empty[codes[valid]]
    zero[valid] = is_zero[codes[valid]]
    return empty, zero


def normalize_frames(
    frames: dict[str, pd.DataFrame], *, zeros: bool = True, keep_zero_columns: Iterable[str] = (),
    drop_empty_rows: bool = True, drop_empty_columns: bool = False,
) -> tuple[dict[str, pd.DataFrame], list[dict[str, Any]]]:
    """Normalized copies of the sheets and, per sheet, what was changed.

    `keep_zero_columns` names columns (any case or punctuation) whose zeros are real values and stay. Zeros also stay
    in every column that has other values besides zeros and blanks.
    The input frames are not changed; unchanged columns are shared, not copied.
    """
    keep = {norm(c) for c in keep_zero_columns}
    out: dict[str, pd.DataFrame] = {}
    report: list[dict[str, Any]] = []
    for sheet, df in frames.items():
        new = df.copy(deep=False)
        columns: list[dict[str, Any]] = []
        for i, column in enumerate(df.columns):
            values = df.iloc[:, i]
            empty, zero = _flags(values)
            reason = ""
            if zero.any():
                if norm(column) in keep:
                    reason = "listed"
                elif (values.notna().to_numpy() & ~empty & ~zero).any():
                    reason = "other_values"          # 0 next to other values is a real value (a quantity, a count)
            kept = int(zero.sum()) if reason or not zeros else 0
            if reason or not zeros:
                zero = np.zeros(len(df), bool)
            if empty.any() or zero.any():
                cleaned = values.astype(object).copy()
                cleaned[empty | zero] = None
                new.isetitem(i, cleaned)
            columns.append({"column": str(column), "empty": int(empty.sum()), "zero": int(zero.sum()),
                            "zeros_kept": norm(column) in keep or reason == "other_values",
                            "zeros_reason": reason, "zero_kept": kept})
        rows_before = len(new)
        if drop_empty_rows:
            new = new.dropna(how="all")
        removed_columns: list[str] = []
        if drop_empty_columns:
            filled = new.notna().any()
            removed_columns = [str(c) for c, f in filled.items() if not f]
            new = new.loc[:, filled.to_numpy()]
        out[sheet] = new
        report.append({
            "sheet": sheet, "rows": rows_before, "rows_after": len(new), "columns": columns,
            "removed_columns": removed_columns,
            "blanked": sum(c["empty"] + c["zero"] for c in columns),
        })
    return out, report


_EPOCH = datetime(1899, 12, 30)
_BAD_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
_NEEDS_ESCAPE = re.compile(r"[&<>\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")
_ROWS_PER_CHUNK = 20_000

_STYLES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd hh:mm:ss"/></numFmts>'
    '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>'
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
    '</styleSheet>'
)


def _letter(n: int) -> str:
    out = ""
    n += 1
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def _escape(text: str) -> str:
    text = _BAD_XML.sub("", text)
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _number_text(value: Any) -> str | None:
    if isinstance(value, (bool, np.bool_)):
        return None
    if isinstance(value, (int, np.integer)):
        return str(int(value)) if abs(int(value)) < 2**53 else None
    value = float(value)
    return repr(value) if math.isfinite(value) else None


def _column_cells(values: np.ndarray, letter: str, rows: np.ndarray) -> np.ndarray:
    """XML of one column's cells for a block of rows; '' where the cell is blank."""
    n = len(values)
    out = np.full(n, "", dtype=object)
    kinds = np.fromiter((type(v) for v in values), dtype=object, count=n)
    ref = '<c r="' + letter + rows
    text = kinds == str
    if text.any():
        escaped = values[text]
        if _NEEDS_ESCAPE.search("".join(escaped)):          # one pass over the column; most columns need nothing
            escaped = np.fromiter((_escape(v) if _NEEDS_ESCAPE.search(v) else v for v in escaped),
                                  dtype=object, count=len(escaped))
        out[text] = ref[text] + '" t="inlineStr"><is><t xml:space="preserve">' + escaped + "</t></is></c>"
    rest = np.flatnonzero(~text & (kinds != type(None)))
    for i in rest:
        value = values[i]
        if isinstance(value, (bool, np.bool_)):
            out[i] = f'{ref[i]}" t="b"><v>{int(bool(value))}</v></c>'
        elif isinstance(value, (int, float, np.integer, np.floating)):
            if isinstance(value, (float, np.floating)) and math.isnan(value):
                continue
            number = _number_text(value)
            out[i] = (f"{ref[i]}\"><v>{number}</v></c>" if number is not None
                      else f'{ref[i]}" t="inlineStr"><is><t>{_escape(str(value))}</t></is></c>')
        elif isinstance(value, (datetime, date, pd.Timestamp)):
            if pd.isna(value):
                continue
            moment = pd.Timestamp(value).to_pydatetime().replace(tzinfo=None)
            serial = (moment - _EPOCH).total_seconds() / 86400
            out[i] = f'{ref[i]}" s="1"><v>{serial!r}</v></c>'
        elif value is pd.NaT or value is pd.NA:
            continue
        else:
            text_value = value.isoformat() if isinstance(value, time) else str(value)
            out[i] = f'{ref[i]}" t="inlineStr"><is><t xml:space="preserve">{_escape(text_value)}</t></is></c>'
    return out


def _sheet_xml(df: pd.DataFrame, label: list[Any] | None, sheet: str, done: int, cells: int) -> Iterator[bytes]:
    letters = [_letter(i) for i in range(df.shape[1])]
    yield (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
           b'<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" '
           b'state="frozen"/></sheetView></sheetViews><sheetData>')
    header = "".join(f'<c r="{L}1" s="2" t="inlineStr"><is><t xml:space="preserve">{_escape(str(c))}</t></is></c>'
                     for L, c in zip(letters, df.columns))
    yield f'<row r="1">{header}</row>'.encode()
    first = 2
    if label is not None:
        values = np.array(list(label[:df.shape[1]]) + [None] * max(0, df.shape[1] - len(label)), dtype=object)
        cells_xml = [_column_cells(values[i:i + 1], L, np.array(["2"], dtype=object))[0] for i, L in enumerate(letters)]
        yield f'<row r="2">{"".join(cells_xml)}</row>'.encode()
        first = 3
    data = df.to_numpy(dtype=object, na_value=None) if df.shape[1] else np.empty((len(df), 0), dtype=object)
    for start in range(0, len(df), _ROWS_PER_CHUNK):
        block = data[start:start + _ROWS_PER_CHUNK]
        numbers = np.arange(first + start, first + start + len(block))
        rows = numbers.astype(str).astype(object)
        columns = [_column_cells(block[:, i], L, rows) for i, L in enumerate(letters)]
        grid = np.column_stack(columns) if columns else np.empty((len(block), 0), dtype=object)
        yield "".join(f'<row r="{r}">{"".join(cells)}</row>' for r, cells in zip(numbers.tolist(), grid.tolist())).encode()
        progress.report((done + (start + len(block)) * df.shape[1]) / cells, f"Writing sheet {sheet}")
    yield b"</sheetData></worksheet>"


def to_xlsx(frames: dict[str, pd.DataFrame], labels: dict[str, list[Any]] | None = None) -> bytes:
    """Workbook with one sheet per frame: header row, the description row when the file had one, then the data.

    The sheet XML is written directly (cells built a column at a time), which is many times faster than writing
    cell by cell; Excel, calamine and openpyxl read it like any workbook.
    """
    labels = labels or {}
    names = [str(s)[:31] for s in frames]
    cells = sum(df.size for df in frames.values()) or 1
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED, compresslevel=1) as book:
        book.writestr("[Content_Types].xml",
                      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                      '<Default Extension="xml" ContentType="application/xml"/>'
                      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                      + "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                                for i in range(1, len(names) + 1)) + "</Types>")
        book.writestr("_rels/.rels",
                      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                      "</Relationships>")
        book.writestr("xl/workbook.xml",
                      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
                      + "".join(f'<sheet name="{_escape(n).replace(chr(34), "&quot;")}" sheetId="{i}" r:id="rId{i}"/>'
                                for i, n in enumerate(names, start=1)) + "</sheets></workbook>")
        book.writestr("xl/_rels/workbook.xml.rels",
                      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                      + "".join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
                                for i in range(1, len(names) + 1))
                      + f'<Relationship Id="rId{len(names) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
                      "</Relationships>")
        book.writestr("xl/styles.xml", _STYLES)
        done = 0
        for i, (sheet, df) in enumerate(frames.items(), start=1):
            with book.open(f"xl/worksheets/sheet{i}.xml", "w", force_zip64=True) as part:
                for piece in _sheet_xml(df, labels.get(sheet), str(sheet), done, cells):
                    part.write(piece)
            done += df.size
    return buffer.getvalue()


def to_csv(df: pd.DataFrame, label: list[Any] | None = None) -> bytes:
    text = io.StringIO()
    writer = csv.writer(text, lineterminator="\n")
    writer.writerow([str(c) for c in df.columns])
    if label:
        writer.writerow(["" if v is None else v for v in label])
    for values in df.itertuples(index=False, name=None):
        writer.writerow(["" if v is None or (isinstance(v, float) and math.isnan(v)) else v for v in values])
    return text.getvalue().encode("utf-8-sig")


def label_rows(content: bytes, filename: str, sheets: Iterable[str]) -> dict[str, list[Any]]:
    """The description row right under the headers (row 2) of the given sheets of the original file."""
    sheets = set(sheets)
    if not sheets:
        return {}
    lower = filename.lower()
    if lower.endswith(".csv"):
        rows = csv.reader(io.StringIO(content.decode("utf-8-sig", errors="replace")))
        next(rows, None)
        return {s: next(rows, []) for s in sheets}
    if lower.endswith(".xlsx"):
        from openpyxl import load_workbook
        book = load_workbook(io.BytesIO(content), read_only=True, data_only=True)
        try:
            return {s: list(next(book[s].iter_rows(min_row=2, max_row=2, values_only=True), ()))
                    for s in sheets if s in book.sheetnames}
        finally:
            book.close()
    return {}


def reindexed(frames: dict[str, pd.DataFrame], with_label: set[str]) -> dict[str, pd.DataFrame]:
    """Frames numbered as a fresh read of the written file numbers them (Excel row = index + 2)."""
    out = {}
    for sheet, df in frames.items():
        start = 1 if sheet in with_label else 0
        out[sheet] = df.set_axis(pd.RangeIndex(start, start + len(df)), axis=0)
    return out


def estimate_seconds(frames: dict[str, pd.DataFrame]) -> float:
    return sum(df.size for df in frames.values()) * _SECONDS_PER_CELL
