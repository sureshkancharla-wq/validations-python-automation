"""The Excel report of a cross-system match, written to be read by people, not only filtered.

    Overview          what was compared, what was found (with what it means and what to do), how the groups and
                      fields were compared, which combinations of groups matched, and how to read the sheets
    one sheet per outcome (Exists, New address, Address elsewhere, Review, New): the record ids first, then one
                      block per group, headed by the group's name: the group's score, then for every field the
                      value in each system and how similar they are
    Load file         the rows to load, with every column of the system they come from
    Cross reference   which record of one system is which record of the other
"""

from __future__ import annotations

import io
import time
from typing import Any

import numpy as np
import pandas as pd
import xlsxwriter

from app.services import cross_match as cm

_STATUS_COLORS = {"exists": "#E6F4EC", "new_detail": "#EFEAFB", "other_record": "#FDECEC", "review": "#FDF1E5",
                  "new": "#E8F1FB"}
_BANDS = ["#DCE8F5", "#FCE9D6", "#E3F1E7", "#EDE7F6", "#FFF6CC", "#E0F2F1"]
_SHEET_ORDER = ["exists", "new_detail", "other_record", "review", "new"]
_MAX_TEXT = 32_000


def _text(v: Any) -> Any:
    if v is None or (isinstance(v, float) and v != v):
        return None
    if isinstance(v, str) and len(v) > _MAX_TEXT:
        return v[:_MAX_TEXT]
    return v


def build(cid: str) -> bytes:
    meta = cm.get(cid)
    res = cm.result(cid)
    if res is None:
        raise ValueError("Run the match first.")
    a, b = cm.dataset(cid, meta, "a"), cm.dataset(cid, meta, "b")
    if len(b) != len(res):
        raise ValueError("The files changed since the last run: run the match again.")
    la, lb = meta["sides"]["a"]["label"], meta["sides"]["b"]["label"]
    names = cm.labels(meta)
    settings = {**cm.DEFAULT_SETTINGS, **(meta.get("settings") or {})}
    hi, lo = float(settings["match"]), float(settings["review"])
    last = meta.get("last_run") or {}
    groups = last.get("groups") or [{"name": g["name"], "role": g["role"]} for g in cm.groups_of(meta)]
    mapping = [m for m in meta["mapping"] if m.get("a") and m.get("b")]
    members = {g["name"]: [k for k, m in enumerate(mapping) if cm.pair_group(m) == g["name"]] for g in groups}
    sims = cm.field_similarities(meta, a, b, res)
    a_rows = res["a_row"].to_numpy()
    has_a = a_rows >= 0
    a_id = np.array([""] * len(res), dtype=object)
    a_id[has_a] = cm._id_text(a, meta["sides"]["a"]["id_cols"], a_rows[has_a])
    b_id = np.array(cm._id_text(b, meta["sides"]["b"]["id_cols"], res["b_row"].to_numpy()), dtype=object)

    buffer = io.BytesIO()
    book = xlsxwriter.Workbook(buffer, {"constant_memory": True, "strings_to_numbers": False,
                                        "strings_to_urls": False, "strings_to_formulas": False})
    f = _Formats(book)

    # ── Overview ──
    ws = book.add_worksheet("Overview")
    ws.hide_gridlines(2)
    ws.set_column(0, 0, 34)
    ws.set_column(1, 2, 12)
    ws.set_column(3, 3, 52)
    ws.set_column(4, 4, 52)
    ws.set_column(5, 9, 14)
    row = 0
    ws.write(row, 0, f"{meta['name']}: {lb} compared with {la}", f.title)
    row += 1
    when = time.strftime("%d %b %Y %H:%M", time.localtime(last.get("at") or time.time()))
    ws.write(row, 0, f"{len(b):,} {lb} records compared with {len(a):,} {la} records · run {when}", f.muted)
    row += 2

    ws.write(row, 0, "What we found", f.h2)
    row += 1
    for c, h in enumerate(["Outcome", "Records", "Share", "What it means", "What to do"]):
        ws.write(row, c, h, f.head)
    row += 1
    counts = res["final"].value_counts()
    total = max(1, len(res))
    for s in _SHEET_ORDER:
        if s not in names:
            continue
        n = int(counts.get(s, 0))
        fmt = f.status[s]
        ws.write(row, 0, names[s]["label"], fmt)
        ws.write_number(row, 1, n, f.status_num[s])
        ws.write_number(row, 2, n / total, f.status_pct[s])
        ws.write(row, 3, names[s]["means"], f.wrap)
        ws.write(row, 4, names[s]["action"] + (f"  → sheet \"{_sheet_name(s, names)}\"" if n else ""), f.wrap)
        row += 1
    ws.write(row, 0, "Total", f.bold)
    ws.write_number(row, 1, len(res), f.bold_num)
    row += 1
    decided = int((res["decision"] != "").sum())
    if decided:
        ws.write(row, 0, f"{decided:,} of these outcomes were decided by hand on the review page.", f.muted)
        row += 1
    shared = int((res["a_hits"] > 1).sum())
    if shared:
        ws.write(row, 0, f"{shared:,} {lb} records matched the same {la} record as another {lb} record: "
                         f"they may be duplicates within {lb}.", f.muted)
        row += 1
    row += 1

    ws.write(row, 0, "How the records were compared", f.h2)
    row += 1
    ws.write(row, 0, f"Each group gets a score from 0 to 100. A score of {hi:g} or more counts as the same, "
                     f"{lo:g} to {hi:g} as similar (review), below {lo:g} as different.", f.muted)
    row += 1
    for c, h in enumerate(["Group", "Decides", f"{lb} field", f"{la} field", "Compared as", "Weight", "Key"]):
        ws.write(row, c, h, f.head)
    row += 1
    for gi, g in enumerate(groups):
        band = f.band_cell[gi % len(_BANDS)]
        role = "whether the record exists" if g["role"] == "record" else "whether this detail (e.g. address) exists"
        for j, k in enumerate(members[g["name"]]):
            m = mapping[k]
            ws.write(row, 0, g["name"] if j == 0 else "", band)
            ws.write(row, 1, role if j == 0 else "", f.wrap_small)
            ws.write(row, 2, m["b"])
            ws.write(row, 3, m["a"])
            ws.write(row, 4, m.get("method", "text"))
            ws.write_number(row, 5, float(m.get("weight") or 0))
            ws.write(row, 6, "yes" if m.get("key") else "")
            row += 1
    row += 1

    pattern_counts = res.groupby(["pattern", "final"], sort=False).size().reset_index(name="n")
    pattern_counts = pattern_counts.sort_values("n", ascending=False, kind="stable")
    if len(groups) > 1 and len(pattern_counts):
        ws.write(row, 0, "Combinations of groups", f.h2)
        row += 1
        ws.write(row, 0, "How the best match of each record compares, group by group: ✓ same · ~ similar · "
                         "✗ different · – nothing to compare.", f.muted)
        row += 1
        heads = [g["name"] for g in groups] + ["Records", "Outcome"]
        for c, h in enumerate(heads):
            ws.write(row, c, h, f.head)
        row += 1
        for pattern, final, n in pattern_counts.head(40).itertuples(index=False):
            marks = dict(part.rsplit(" ", 1) for part in pattern.split(" · ") if " " in part) if pattern else {}
            for c, g in enumerate(groups):
                m = marks.get(g["name"], "–")
                ws.write(row, c, m, f.mark.get(m, f.center))
            ws.write_number(row, len(groups), int(n), f.num)
            ws.write(row, len(groups) + 1, names.get(final, {}).get("label", final), f.status[final])
            row += 1
        row += 1

    ws.write(row, 0, "How to read the other sheets", f.h2)
    row += 1
    for line in [
        "Every outcome has its own sheet. Each row is one record of " + lb + " with the most similar record of " + la + ".",
        "The columns are grouped: first the ids and the overall score, then one block per group with the group's score, "
        "then, field by field, the value in " + lb + ", the value in " + la + " and how similar they are (%).",
        "Green = the same, orange = similar, red = different. An empty % means one system has no value.",
        "\"Why\" explains the group scores, e.g. \"matched without CITY\" when the other address fields agree and the city "
        "is written differently.",
        "\"Load file\" holds the records to load with all their " + lb + " columns; \"Cross reference\" links the "
        "records found in both systems.",
    ]:
        ws.set_row(row, 30)
        ws.write(row, 0, "•  " + line, f.wrap_line)
        row += 1

    # ── One sheet per outcome ──
    for s in _SHEET_ORDER:
        if s not in names:
            continue
        rows = np.flatnonzero(res["final"].to_numpy() == s)
        if not len(rows):
            continue
        if s == "review":
            rows = rows[np.argsort(-res["score"].to_numpy()[rows], kind="stable")]
        _outcome_sheet(book, f, _sheet_name(s, names), names[s], res, rows, groups, members, mapping, sims,
                       a, b, a_id, b_id, la, lb, hi, lo)

    # ── Load file ──
    load = cm.load_frame(cid)
    ws = book.add_worksheet("Load file")
    ws.freeze_panes(1, 0)
    for c, col in enumerate(load.columns):
        ws.write(0, c, str(col), f.head)
        ws.set_column(c, c, min(40, max(12, len(str(col)) + 2)))
    for r, values in enumerate(load.itertuples(index=False, name=None), start=1):
        for c, v in enumerate(values):
            v = _text(v)
            if v is not None:
                ws.write_string(r, c, str(v))
    if len(load):
        ws.autofilter(0, 0, len(load), len(load.columns) - 1)

    # ── Cross reference ──
    ws = book.add_worksheet("Cross reference")
    ws.freeze_panes(1, 0)
    heads = [f"{lb} record", f"{la} record", "Outcome", "Score", "Groups"]
    for c, h in enumerate(heads):
        ws.write(0, c, h, f.head)
    ws.set_column(0, 1, 26)
    ws.set_column(2, 2, 34)
    ws.set_column(3, 3, 8)
    ws.set_column(4, 4, 40)
    xref = np.flatnonzero(res["final"].isin(["exists", "new_detail", "other_record"]).to_numpy())
    finals, scores, patterns = res["final"].to_numpy(), res["score"].to_numpy(), res["pattern"].to_numpy()
    for r, j in enumerate(xref.tolist(), start=1):
        ws.write_string(r, 0, str(b_id[j]))
        ws.write_string(r, 1, str(a_id[j]))
        ws.write_string(r, 2, names.get(finals[j], {}).get("label", finals[j]))
        ws.write_number(r, 3, float(scores[j]))
        ws.write_string(r, 4, str(patterns[j]))
    if len(xref):
        ws.autofilter(0, 0, len(xref), len(heads) - 1)

    book.close()
    return buffer.getvalue()


def _sheet_name(status: str, names: dict[str, dict[str, str]]) -> str:
    n = _SHEET_ORDER.index(status) + 1
    return f"{n} {names[status]['short']}"[:31].replace("/", "-").replace("\\", "-").replace("?", "").replace("*", "") \
        .replace("[", "(").replace("]", ")").replace(":", "-")


def _outcome_sheet(book, f, title, name, res, rows, groups, members, mapping, sims, a, b, a_id, b_id,
                   la, lb, hi, lo) -> None:
    ws = book.add_worksheet(title)
    ws.freeze_panes(3, 3)
    ws.write(0, 0, f"{name['label']} — {len(rows):,} records. {name['means']} {name['action']}", f.sheet_title)

    # header: row 1 = blocks (merged), row 2 = columns
    fixed = [f"{lb} record", f"{la} record", "Score", "Groups", "Why"]
    widths = [22, 22, 8, 30, 46]
    if (res["decision"] != "").any():
        fixed.append("Decision")
        widths.append(10)
    col = len(fixed)
    layout = []          # (group index, kind, field index)
    columns = []         # (header, width)
    blocks = []          # (first column, last column, label, band)
    for gi, g in enumerate(groups):
        start = col
        layout.append((gi, "score", None))
        columns.append((f"{g['name']} score", 9))
        col += 1
        for k in members[g["name"]]:
            m = mapping[k]
            for kind, head, w in (("b", f"{lb}: {m['b']}", 24), ("a", f"{la}: {m['a']}", 24), ("sim", "%", 6)):
                layout.append((gi, kind, k))
                columns.append((head, w))
                col += 1
        label = f"{g['name']} ({'decides if the record exists' if g['role'] == 'record' else 'detail'})"
        blocks.append((start, col - 1, label, f.band_head[gi % len(_BANDS)]))
    ws.merge_range(1, 0, 1, len(fixed) - 1, "Record", f.band_head[-1])
    for first, last, label, band in blocks:                     # rows are written top to bottom (constant memory)
        if last > first:
            ws.merge_range(1, first, 1, last, label, band)
        else:
            ws.write(1, first, label, band)
    for c, (h, w) in enumerate(list(zip(fixed, widths)) + columns):
        ws.write(2, c, h, f.head)
        ws.set_column(c, c, w)
    last_col = col - 1

    a_vals = {k: (cm._as_text(a[m["a"]]) if m["a"] in a.columns else None) for k, m in enumerate(mapping)}
    b_vals = {k: (cm._as_text(b[m["b"]]) if m["b"] in b.columns else None) for k, m in enumerate(mapping)}
    scores, patterns, reasons = res["score"].to_numpy(), res["pattern"].to_numpy(), res["reason"].to_numpy()
    decisions = res["decision"].to_numpy()
    a_rows, b_rows = res["a_row"].to_numpy(), res["b_row"].to_numpy()
    gcols = [res[f"g{gi}"].to_numpy() if f"g{gi}" in res.columns else np.full(len(res), np.nan) for gi in range(len(groups))]
    r = 3
    for j in rows.tolist():
        ws.write_string(r, 0, str(b_id[j]))
        ws.write_string(r, 1, str(a_id[j]))
        ws.write_number(r, 2, float(scores[j]), f.score)
        ws.write_string(r, 3, str(patterns[j]))
        ws.write_string(r, 4, str(reasons[j]), f.small)
        if len(fixed) == 6 and decisions[j]:
            ws.write_string(r, 5, {"same": "same", "different": "different", "new_detail": "new detail"}.get(decisions[j], decisions[j]))
        c = len(fixed)
        ar, br = int(a_rows[j]), int(b_rows[j])
        for gi, kind, k in layout:
            if kind == "score":
                v = gcols[gi][j]
                if v == v:
                    ws.write_number(r, c, float(v), f.score)
            elif kind == "b":
                vals = b_vals[k]
                if vals is not None and vals[br]:
                    ws.write_string(r, c, _text(vals[br]))
            elif kind == "a":
                vals = a_vals[k]
                if vals is not None and ar >= 0 and vals[ar]:
                    ws.write_string(r, c, _text(vals[ar]))
            else:
                v = sims[k][j]
                if v == v:
                    ws.write_number(r, c, float(v), f.pct_cell)
            c += 1
        r += 1
    if len(rows):
        ws.autofilter(2, 0, r - 1, last_col)
        for c, (gi, kind, k) in enumerate(layout, start=len(fixed)):
            if kind in ("score", "sim"):
                _traffic(ws, f, 3, c, r - 1, hi, lo)
        _traffic(ws, f, 3, 2, r - 1, hi, lo)


def _traffic(ws, f, first: int, col: int, last: int, hi: float, lo: float) -> None:
    ws.conditional_format(first, col, last, col, {"type": "cell", "criteria": ">=", "value": hi, "format": f.good})
    ws.conditional_format(first, col, last, col, {"type": "cell", "criteria": "between", "minimum": lo,
                                                  "maximum": hi - 0.0001, "format": f.mid})
    ws.conditional_format(first, col, last, col, {"type": "cell", "criteria": "<", "value": lo, "format": f.bad})


class _Formats:
    def __init__(self, book: xlsxwriter.Workbook):
        add = book.add_format
        base = {"font_name": "Calibri", "font_size": 10, "valign": "top"}
        self.title = add({**base, "bold": True, "font_size": 16, "font_color": "#063B75"})
        self.sheet_title = add({**base, "bold": True, "font_size": 11, "font_color": "#063B75"})
        self.h2 = add({**base, "bold": True, "font_size": 12, "font_color": "#063B75", "bottom": 1, "bottom_color": "#0854A0"})
        self.muted = add({**base, "font_color": "#556B82", "italic": True})
        self.head = add({**base, "bold": True, "font_color": "#FFFFFF", "bg_color": "#0854A0", "border": 1,
                         "border_color": "#FFFFFF", "text_wrap": True, "valign": "vcenter"})
        self.bold = add({**base, "bold": True})
        self.bold_num = add({**base, "bold": True, "num_format": "#,##0"})
        self.num = add({**base, "num_format": "#,##0"})
        self.wrap = add({**base, "text_wrap": True})
        self.wrap_small = add({**base, "text_wrap": True, "font_size": 9, "font_color": "#556B82"})
        self.wrap_line = add({**base, "text_wrap": True})
        self.small = add({**base, "font_size": 9, "font_color": "#556B82"})
        self.center = add({**base, "align": "center"})
        self.score = add({**base, "num_format": "0"})
        self.pct_cell = add({**base, "num_format": "0", "font_size": 9})
        self.good = add({"bg_color": "#E6F4EC", "font_color": "#107E3E"})
        self.mid = add({"bg_color": "#FDF1E5", "font_color": "#B35600"})
        self.bad = add({"bg_color": "#FBE8EB", "font_color": "#B00020"})
        self.mark = {
            "✓": add({**base, "align": "center", "bold": True, "font_color": "#107E3E", "bg_color": "#E6F4EC"}),
            "~": add({**base, "align": "center", "bold": True, "font_color": "#B35600", "bg_color": "#FDF1E5"}),
            "✗": add({**base, "align": "center", "bold": True, "font_color": "#B00020", "bg_color": "#FBE8EB"}),
            "–": add({**base, "align": "center", "font_color": "#8A99A8"}),
        }
        self.status = {s: add({**base, "bold": True, "bg_color": c, "text_wrap": True}) for s, c in _STATUS_COLORS.items()}
        self.status_num = {s: add({**base, "bg_color": c, "num_format": "#,##0"}) for s, c in _STATUS_COLORS.items()}
        self.status_pct = {s: add({**base, "bg_color": c, "num_format": "0.0%"}) for s, c in _STATUS_COLORS.items()}
        self.band_head = [add({**base, "bold": True, "bg_color": c, "align": "center", "valign": "vcenter", "border": 1,
                               "border_color": "#FFFFFF"}) for c in _BANDS] + \
                         [add({**base, "bold": True, "bg_color": "#EEF2F6", "align": "center", "border": 1,
                               "border_color": "#FFFFFF"})]
        self.band_cell = [add({**base, "bold": True, "bg_color": c}) for c in _BANDS]
