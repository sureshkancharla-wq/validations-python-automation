"""The Excel report of a cross-system match, written to be read by people, not only filtered.

    Overview          first the matching flow: the steps in their order and how many records each settled; then
                      every group on its own (Name, Address ...): how many records have the same, a similar or no
                      such value in the other system, by which level of fields (street + postal code + city ...),
                      and how many repeat within the file; then what to load, the groups together; how the fields
                      were compared; and how to read the sheets
    Matching flow     every record with the step that settled it, the record found and the fields of that step
    one sheet per group  every record with the group's own best match, the level reached and each field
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


def _texts(memo: dict, df, side: str, column: str) -> list[str] | None:
    """A column as text, made once per report."""
    key = ("text", side, column)
    if key not in memo:
        memo[key] = cm._as_text(df[column]) if column in df.columns else None
    return memo[key]


def build(cid: str) -> bytes:
    meta = cm.get(cid)
    res = cm.result(cid)
    if res is None:
        raise ValueError("Run the match first.")
    run_rules = (meta.get("last_run") or {}).get("rules") or []
    res["matched_on"] = [cm.rule_label(run_rules[k]) if 0 <= k < len(run_rules) else "" for k in res["rule"].tolist()]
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
    memo: dict = {}                              # columns as text and normalized, shared by every sheet
    sims = cm.field_similarities(meta, a, b, res, memo)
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

    by_group = cm.group_summary(meta, res)
    total = max(1, len(res))
    flow = cm.flow_summary(meta, res)
    if flow:
        ws.write(row, 0, "Matching flow", f.h2)
        row += 1
        ws.write(row, 0, f"The steps run in this order; a {lb} record found in a step is settled, the others go on to the "
                         f"next step. A step of several groups compares them on the same {la} record with one fuzzy score, "
                         f"the average of the groups' scores: {hi:g} or more is found (no group under {lo:g}), {lo:g} or "
                         "more a check (no group under 50).", f.muted)
        row += 1
        for c, h in enumerate(["Step", "Open before", "Found", "Similar — check", "Open after"]):
            ws.write(row, c, h, f.head)
        row += 1
        for st in flow["steps"]:
            how = "" if len(st["groups"]) < 2 else " (each group on its own)" if st.get("mode") == "each" else " (combined score)"
            ws.write(row, 0, f"{st['k'] + 1}. {st['label']}{how}", f.bold)
            ws.write_number(row, 1, st["open_before"], f.num)
            ws.write_number(row, 2, st["same"], f.fstatus["same"])
            ws.write_number(row, 3, st["check"], f.fstatus["check"])
            ws.write_number(row, 4, st["open_after"], f.num)
            row += 1
        for c, h in enumerate(["Outcome", "Records", "Share", "What to do"]):
            ws.write(row + 1, c, h, f.head)
        row += 2
        for x in cm.FLOW_STATUSES:
            n = flow["counts"][x]
            ws.write(row, 0, flow["labels"][x]["label"], f.fstatus_text[x])
            ws.write_number(row, 1, n, f.num)
            ws.write_number(row, 2, n / total, f.pct)
            ws.write(row, 3, flow["labels"][x]["action"], f.wrap)
            row += 1
        ws.write(row, 0, "→ sheet \"Matching flow\"", f.muted)
        row += 2
    if by_group:
        ws.write(row, 0, "Each group on its own", f.h2)
        row += 1
        ws.write(row, 0, f"Every group is compared by itself: its own best match in {la}, whatever the other groups say.",
                 f.muted)
        row += 2
        for gs in by_group:
            band = f.band_cell[gs["index"] % len(_BANDS)]
            on = ", ".join(f"{fb} = {fa}" for fb, fa in gs["fields"])
            ws.write(row, 0, gs["name"], band)
            ws.write(row, 1, "", band)
            ws.write(row, 2, "", band)
            ws.write(row, 3, f"compared on {on}", band)
            ws.write(row, 4, f"→ sheet \"{_group_sheet_name(gs['name'])}\"", band)
            row += 1
            for c, h in enumerate(["Outcome", "Records", "Share", "What to do"]):
                ws.write(row, c, h, f.head)
            row += 1
            for st in cm.GROUP_STATUSES:
                n = gs["counts"][st]
                lab = gs["labels"][st]
                ws.write(row, 0, lab["label"], f.gstatus[st])
                ws.write_number(row, 1, n, f.num)
                ws.write_number(row, 2, n / total, f.pct)
                ws.write(row, 3, lab["action"], f.wrap)
                row += 1
            if gs["levels"]:
                row += 1
                cond = f" The {', '.join(gs['country'])} must be the same: another country is never a duplicate." if gs["country"] else ""
                ws.write(row, 0, "Duplicate check, level by level (strongest first; each record counted once, at the "
                                 f"strongest level it reached; a field matches at {hi:g}% or more).{cond}", f.muted)
                row += 1
                for c, h in enumerate(["Fields that match", "Records", "Share", "Reading"]):
                    ws.write(row, c, h, f.head)
                row += 1
                for lv in gs["levels"]:
                    ws.write(row, 0, lv["label"], f.bold)
                    ws.write_number(row, 1, lv["count"], f.num)
                    ws.write_number(row, 2, lv["count"] / total, f.pct)
                    ws.write(row, 3, lv["means"], f.effect[lv["effect"]])
                    row += 1
                ws.write(row, 0, "No level reached", f.muted)
                ws.write_number(row, 1, gs["no_level"], f.num)
                ws.write_number(row, 2, gs["no_level"] / total, f.pct)
                row += 1
            if gs["repeated_in_b"]:
                ws.write(row, 0, f"{gs['repeated_in_b']:,} {lb} records share their {gs['name'].lower()} with another "
                                 f"{lb} record: duplicates within {lb} itself.", f.muted)
                row += 1
            if gs["shared_a"]:
                ws.write(row, 0, f"{gs['shared_a']:,} {lb} records found the same {la} record by {gs['name'].lower()} "
                                 "as another one.", f.muted)
                row += 1
            row += 1

    ws.write(row, 0, "What to load — the groups together", f.h2)
    row += 1
    for c, h in enumerate(["Outcome", "Records", "Share", "What it means", "What to do"]):
        ws.write(row, c, h, f.head)
    row += 1
    counts = res["final"].value_counts()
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
        for j, k in enumerate(sorted(members[g["name"]], key=lambda k: cm.field_rank(mapping[k]["b"], mapping[k]["a"]))):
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

    ws.write(row, 0, "How to read the other sheets", f.h2)
    row += 1
    for line in [
        "Every group has its own sheet: each record of " + lb + " with the record of " + la + " most like it in this group "
        "alone, the level reached (which fields match) and the values field by field.",
        "Then every outcome of the load decision has its own sheet. Each row is one record of " + lb + " with the most similar record of " + la + ".",
        "In the outcome sheets the columns are grouped: first the ids and the overall score, then one block per group with the group's score, "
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

    # ── Matching flow ──
    if flow:
        _flow_sheet(book, f, meta, flow, res, mapping, a, b, b_id, la, lb, hi, lo, memo)

    # ── One sheet per group ──
    for gs in by_group:
        _group_sheet(book, f, meta, gs, res, mapping, a, b, b_id, la, lb, hi, lo, memo)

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
                       a, b, a_id, b_id, la, lb, hi, lo, memo)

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


def _pct_head(m: dict) -> str:
    """Header of a field's similarity column: ZIP_CODE % (the field, without its table)."""
    return f"{str(m['b']).rsplit('.', 1)[-1]} %"


def _sheet_name(status: str, names: dict[str, dict[str, str]]) -> str:
    n = _SHEET_ORDER.index(status) + 1
    return f"{n} {names[status]['short']}"[:31].replace("/", "-").replace("\\", "-").replace("?", "").replace("*", "") \
        .replace("[", "(").replace("]", ")").replace(":", "-")


def _flow_sheet(book, f, meta, flow, res, mapping, a, b, b_id, la, lb, hi, lo, memo) -> None:
    ws = book.add_worksheet("Matching flow")
    ws.freeze_panes(3, 1)
    ws.write(0, 0, f"Matching flow — every {lb} record with the step that settled it and the {la} record found. "
                   "Sorted by step; records no step found come last.", f.sheet_title)
    groups = (meta.get("last_run") or {}).get("groups") or []
    fixed = [(f"{lb} record", 22), ("Outcome", 24), ("Step", 26), ("Score", 7), (f"{la} record", 22)]
    columns, layout, blocks = list(fixed), [], []
    for gi, g in enumerate(groups):
        start = len(columns)
        ks = sorted((k for k, m in enumerate(mapping) if cm.pair_group(m) == g["name"]),
                    key=lambda k: cm.field_rank(mapping[k]["b"], mapping[k]["a"]))
        if len(ks) != 1:                         # one field: its % is the group's score, no second column
            columns.append((f"{g['name']} – all fields %", 11))
            layout.append((gi, None))
        for k in ks:
            columns += [(f"{lb}: {mapping[k]['b']}", 24), (f"{la}: {mapping[k]['a']}", 24), (_pct_head(mapping[k]), 11)]
            layout.append((gi, k))
        blocks.append((start, len(columns) - 1, g["name"], f.band_head[gi % len(_BANDS)]))
    ws.merge_range(1, 0, 1, len(fixed) - 1, "Record", f.band_head[-1])
    for first, last, label, band in blocks:
        if last > first:
            ws.merge_range(1, first, 1, last, label, band)
        else:
            ws.write(1, first, label, band)
    for c, (h, w) in enumerate(columns):
        ws.write(2, c, h, f.head)
        ws.set_column(c, c, w)
    st, step, fa = res["f_st"].to_numpy(), res["f_step"].to_numpy(), res["f_a"].to_numpy()
    score = res["f_score"].to_numpy()
    order = {x: j for j, x in enumerate(cm.FLOW_STATUSES)}
    rows = sorted(range(len(res)), key=lambda j: (step[j] if step[j] >= 0 else 99, order.get(st[j], 9)))
    pair = res[["b_row"]].copy()
    pair["a_row"] = fa
    sims = cm.field_similarities(meta, a, b, pair, memo)
    has = fa >= 0
    a_id = np.array([""] * len(res), dtype=object)
    a_id[has] = cm._id_text(a, meta["sides"]["a"]["id_cols"], fa[has])
    used = {k for _g, k in layout if k is not None}
    a_vals = {k: _texts(memo, a, "a", mapping[k]["a"]) for k in used}
    b_vals = {k: _texts(memo, b, "b", mapping[k]["b"]) for k in used}
    gsc = [res[f"f_g{gi}"].to_numpy() if f"f_g{gi}" in res.columns else np.full(len(res), np.nan) for gi in range(len(groups))]
    b_rows = res["b_row"].to_numpy()
    labels, steps = flow["labels"], flow["steps"]
    r = 3
    for j in rows:
        k = int(step[j])
        in_step = cm.scored_groups(meta.get("last_run") or {}, k)
        ws.write_string(r, 0, str(b_id[j]))
        ws.write_string(r, 1, labels[st[j]]["label"], f.fstatus_text[st[j]])
        if in_step:
            ws.write_string(r, 2, f"{k + 1}. {steps[k]['label']}")
        if score[j] == score[j]:
            ws.write_number(r, 3, float(score[j]), f.score)
        if fa[j] >= 0:
            ws.write_string(r, 4, str(a_id[j]))
        ar, br = int(fa[j]), int(b_rows[j])
        c = len(fixed)
        for gi, k2 in layout:
            mine = groups[gi]["name"] in in_step
            if k2 is None:
                v = gsc[gi][j]
                if mine and v == v:
                    ws.write_number(r, c, float(v), f.score)
                c += 1
                continue
            if b_vals[k2] is not None and b_vals[k2][br]:
                ws.write_string(r, c, _text(b_vals[k2][br]))
            if mine and ar >= 0 and a_vals[k2] is not None and a_vals[k2][ar]:
                ws.write_string(r, c + 1, _text(a_vals[k2][ar]))
            v = sims[k2][j]
            if mine and v == v:
                ws.write_number(r, c + 2, float(v), f.pct_cell)
            c += 3
        r += 1
    if rows:
        ws.autofilter(2, 0, r - 1, len(columns) - 1)
        _traffic(ws, f, 3, 3, r - 1, hi, lo)
        c = len(fixed)
        for gi, k2 in layout:
            _traffic(ws, f, 3, c if k2 is None else c + 2, r - 1, hi, lo)
            c += 1 if k2 is None else 3


def _group_sheet_name(name: str) -> str:
    return _safe(f"{name} (group)")


def _safe(title: str) -> str:
    for ch, to in (("/", "-"), ("\\", "-"), ("?", ""), ("*", ""), ("[", "("), ("]", ")"), (":", "-")):
        title = title.replace(ch, to)
    return title[:31]


def _group_sheet(book, f, meta, gs, res, mapping, a, b, b_id, la, lb, hi, lo, memo) -> None:
    g = gs["index"]
    ws = book.add_worksheet(_group_sheet_name(gs["name"]))
    ws.freeze_panes(2, 1)
    ws.write(0, 0, f"{gs['name']} on its own — every {lb} record with the {la} record most like it in "
                   f"{gs['name'].lower()} alone. Sorted: same, similar, not found, no value.", f.sheet_title)
    ks = sorted((k for k, m in enumerate(mapping) if cm.pair_group(m) == gs["name"]),
                key=lambda k: cm.field_rank(mapping[k]["b"], mapping[k]["a"]))
    fixed = [(f"{lb} record", 22), ("Outcome", 24), ("Fields that match", 30), ("Score", 7),
             (f"Same in other {lb} records", 11), (f"{la} record", 22)]
    columns = list(fixed)
    for k in ks:
        m = mapping[k]
        columns += [(f"{lb}: {m['b']}", 24), (f"{la}: {m['a']}", 24), (_pct_head(m), 11)]
    for c, (h, w) in enumerate(columns):
        ws.write(1, c, h, f.head)
        ws.set_column(c, c, w)
    st, lvl = res[f"g{g}_st"].to_numpy(), res[f"g{g}_lvl"].to_numpy()
    best, dup, ga = res[f"g{g}_best"].to_numpy(), res[f"g{g}_dup"].to_numpy(), res[f"g{g}_a"].to_numpy()
    rules = (meta.get("last_run") or {}).get("rules") or []
    rank = {s: j for j, s in enumerate(cm.GROUP_STATUSES)}
    rows = sorted(range(len(res)), key=lambda j: (rank.get(st[j], 9), lvl[j] if lvl[j] >= 0 else 99,
                                                  -(best[j] if best[j] == best[j] else -1)))
    pair = res[["b_row"]].copy()
    pair["a_row"] = ga
    sims = cm.field_similarities(meta, a, b, pair, memo)
    has = ga >= 0
    a_id = np.array([""] * len(res), dtype=object)
    a_id[has] = cm._id_text(a, meta["sides"]["a"]["id_cols"], ga[has])
    a_vals = {k: _texts(memo, a, "a", mapping[k]["a"]) for k in ks}
    b_vals = {k: _texts(memo, b, "b", mapping[k]["b"]) for k in ks}
    b_rows = res["b_row"].to_numpy()
    labels = gs["labels"]
    r = 2
    for j in rows:
        ws.write_string(r, 0, str(b_id[j]))
        ws.write_string(r, 1, labels[st[j]]["label"], f.gstatus[st[j]])
        if 0 <= lvl[j] < len(rules):
            ws.write_string(r, 2, cm.rule_label(rules[lvl[j]]))
        if best[j] == best[j] and st[j] != "no_data":
            ws.write_number(r, 3, float(best[j]), f.score)
        if dup[j]:
            ws.write_number(r, 4, int(dup[j]), f.num)
        if st[j] != "no_data":
            ws.write_string(r, 5, str(a_id[j]))
        c = len(fixed)
        ar, br = int(ga[j]), int(b_rows[j])
        for k in ks:
            if b_vals[k] is not None and b_vals[k][br]:
                ws.write_string(r, c, _text(b_vals[k][br]))
            if a_vals[k] is not None and ar >= 0 and st[j] != "no_data" and a_vals[k][ar]:
                ws.write_string(r, c + 1, _text(a_vals[k][ar]))
            v = sims[k][j]
            if v == v:
                ws.write_number(r, c + 2, float(v), f.pct_cell)
            c += 3
        r += 1
    if rows:
        ws.autofilter(1, 0, r - 1, len(columns) - 1)
        _traffic(ws, f, 2, 3, r - 1, hi, lo)
        for c in range(len(fixed) + 2, len(columns), 3):
            _traffic(ws, f, 2, c, r - 1, hi, lo)


def _outcome_sheet(book, f, title, name, res, rows, groups, members, mapping, sims, a, b, a_id, b_id,
                   la, lb, hi, lo, memo) -> None:
    ws = book.add_worksheet(title)
    ws.freeze_panes(3, 3)
    ws.write(0, 0, f"{name['label']} — {len(rows):,} records. {name['means']} {name['action']}", f.sheet_title)

    # header: row 1 = blocks (merged), row 2 = columns
    fixed = [f"{lb} record", f"{la} record", "Score", "Matched on", "Groups", "Why"]
    widths = [22, 22, 8, 28, 30, 46]
    if (res["decision"] != "").any():
        fixed.append("Decision")
        widths.append(10)
    col = len(fixed)
    layout = []          # (group index, kind, field index)
    columns = []         # (header, width)
    blocks = []          # (first column, last column, label, band)
    for gi, g in enumerate(groups):
        start = col
        if len(members[g["name"]]) != 1:         # one field: its % is the group's score, no second column
            layout.append((gi, "score", None))
            columns.append((f"{g['name']} – all fields %", 11))
            col += 1
        for k in sorted(members[g["name"]], key=lambda k: cm.field_rank(mapping[k]["b"], mapping[k]["a"])):
            m = mapping[k]
            for kind, head, w in (("b", f"{lb}: {m['b']}", 24), ("a", f"{la}: {m['a']}", 24), ("sim", _pct_head(m), 11)):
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

    a_vals = {k: _texts(memo, a, "a", m["a"]) for k, m in enumerate(mapping)}
    b_vals = {k: _texts(memo, b, "b", m["b"]) for k, m in enumerate(mapping)}
    scores, patterns, reasons = res["score"].to_numpy(), res["pattern"].to_numpy(), res["reason"].to_numpy()
    decisions = res["decision"].to_numpy()
    rule_names = res["matched_on"].to_numpy()
    a_rows, b_rows = res["a_row"].to_numpy(), res["b_row"].to_numpy()
    gcols = [res[f"g{gi}"].to_numpy() if f"g{gi}" in res.columns else np.full(len(res), np.nan) for gi in range(len(groups))]
    r = 3
    for j in rows.tolist():
        ws.write_string(r, 0, str(b_id[j]))
        ws.write_string(r, 1, str(a_id[j]))
        ws.write_number(r, 2, float(scores[j]), f.score)
        if rule_names[j]:
            ws.write_string(r, 3, rule_names[j])
        ws.write_string(r, 4, str(patterns[j]))
        ws.write_string(r, 5, str(reasons[j]), f.small)
        if len(fixed) == 7 and decisions[j]:
            ws.write_string(r, 6, {"same": "same", "different": "different", "new_detail": "new detail"}.get(decisions[j], decisions[j]))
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
        self.pct = add({**base, "num_format": "0.0%"})
        self.status_pct = {s: add({**base, "bg_color": c, "num_format": "0.0%"}) for s, c in _STATUS_COLORS.items()}
        self.band_head = [add({**base, "bold": True, "bg_color": c, "align": "center", "valign": "vcenter", "border": 1,
                               "border_color": "#FFFFFF"}) for c in _BANDS] + \
                         [add({**base, "bold": True, "bg_color": "#EEF2F6", "align": "center", "border": 1,
                               "border_color": "#FFFFFF"})]
        self.band_cell = [add({**base, "bold": True, "bg_color": c}) for c in _BANDS]
        fcol = {"same": "#E6F4EC", "check": "#FDF1E5", "none": "#E8F1FB", "empty": "#F2F4F7"}
        self.fstatus = {x: add({**base, "bg_color": c, "num_format": "#,##0"}) for x, c in fcol.items()}
        self.fstatus_text = {x: add({**base, "bold": True, "bg_color": c}) for x, c in fcol.items()}
        gcol = {"found": "#E6F4EC", "similar": "#FDF1E5", "not_found": "#E8F1FB", "no_data": "#F2F4F7"}
        self.gstatus = {s: add({**base, "bold": True, "bg_color": c}) for s, c in gcol.items()}
        self.effect = {"same": add({**base, "font_color": "#107E3E", "bold": True}),
                       "check": add({**base, "font_color": "#B35600", "bold": True}),
                       "info": add({**base, "font_color": "#556B82"})}
