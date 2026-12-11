"""Core comparison engine — compares two Excel files sheet-by-sheet."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import pandas as pd

from app.config import PYSPARK_ROW_THRESHOLD
from app.models.schemas import SheetResult, SheetStats


def _detect_key_columns(df_pre: pd.DataFrame, df_post: pd.DataFrame) -> list[str]:
    """Detect the best key columns for merging preload and postload sheets.

    Strategy:
      1. Try the first column alone — if it's unique in both, use it.
      2. Progressively add columns until the combination is unique in both.
      3. If no small combo is unique, use ALL columns as the key (positional compare).
    """
    cols = [str(c).strip() for c in df_pre.columns]

    # Try single first column
    if df_pre[cols[0]].is_unique and df_post[cols[0]].is_unique:
        return [cols[0]]

    # Try incremental column combinations (first N columns)
    for n in range(2, min(len(cols), 5) + 1):
        candidate = cols[:n]
        pre_unique = not df_pre.duplicated(subset=candidate).any()
        post_unique = not df_post.duplicated(subset=candidate).any()
        if pre_unique and post_unique:
            return candidate

    # Fallback: use all columns (effectively a set-difference comparison)
    return cols


def _compare_sheet_dfs(
    sheet_name: str, df_pre: pd.DataFrame, df_post: pd.DataFrame,
    primary_keys: list[str] | None = None,
    compare_columns: list[str] | None = None,
) -> tuple[str, pd.DataFrame, SheetStats]:
    """Compare two DataFrames for one sheet. Thread-safe (no file I/O)."""
    # Normalise column names
    df_pre.columns = [str(c).strip() for c in df_pre.columns]
    df_post.columns = [str(c).strip() for c in df_post.columns]

    # Use explicit keys from LLM if provided, otherwise auto-detect
    if primary_keys and all(k in df_pre.columns and k in df_post.columns for k in primary_keys):
        keys = primary_keys
    else:
        keys = _detect_key_columns(df_pre, df_post)

    # Cast key columns to string for safe merge
    for k in keys:
        if k in df_pre.columns:
            df_pre[k] = df_pre[k].astype(str)
        if k in df_post.columns:
            df_post[k] = df_post[k].astype(str)

    # Cast ALL non-key columns to str in one shot (avoids repeated .astype per col)
    non_key_pre = [c for c in df_pre.columns if c not in keys]
    non_key_post = [c for c in df_post.columns if c not in keys]
    df_pre[non_key_pre] = df_pre[non_key_pre].astype(str).fillna("")
    df_post[non_key_post] = df_post[non_key_post].astype(str).fillna("")

    merged = pd.merge(
        df_pre, df_post,
        on=keys,
        how="outer",
        suffixes=("_pre", "_post"),
        indicator=True,
    )

    # Vectorized classification
    row_status = pd.Series("MATCH", index=merged.index)
    row_status[merged["_merge"] == "left_only"] = "DELETED"
    row_status[merged["_merge"] == "right_only"] = "ADDED"

    # Determine which columns to compare
    cols_to_compare = [
        c for c in df_pre.columns
        if c not in keys and (compare_columns is None or c in compare_columns)
    ]

    both_mask = merged["_merge"] == "both"
    if both_mask.any():
        mismatch_mask = pd.Series(False, index=merged.index)
        for col in cols_to_compare:
            pre_col = f"{col}_pre"
            post_col = f"{col}_post"
            if pre_col in merged.columns and post_col in merged.columns:
                col_diff = both_mask & (merged[pre_col] != merged[post_col])
                # Per-column STATUS: SAME/DIFFERENT for rows present in both
                col_status = pd.Series("", index=merged.index)
                col_status[both_mask] = "SAME"
                col_status[both_mask & col_diff] = "DIFFERENT"
                merged[f"{col}_STATUS"] = col_status
                mismatch_mask = mismatch_mask | col_diff
        row_status[mismatch_mask] = "MISMATCH"

    merged["ROW_STATUS"] = row_status
    merged.drop(columns=["_merge"], inplace=True)

    # ── Reshape output: keys → source values → per-column STATUS → ROW_STATUS ──
    # Use source (pre) values as the canonical column values
    ordered_cols = list(keys)
    for col in cols_to_compare:
        pre_col = f"{col}_pre"
        post_col = f"{col}_post"
        if pre_col in merged.columns:
            # Use pre value; for ADDED rows (only in post), fall back to post value
            merged[col] = merged[pre_col].where(
                row_status != "ADDED", merged.get(post_col)
            )
            ordered_cols.append(col)
        if f"{col}_STATUS" in merged.columns:
            ordered_cols.append(f"{col}_STATUS")

    ordered_cols.append("ROW_STATUS")

    # Drop the raw _pre / _post columns, keep only the clean output
    merged = merged[[c for c in ordered_cols if c in merged.columns]]

    stats = SheetStats(
        total=len(merged),
        matched=int((row_status == "MATCH").sum()),
        mismatched=int((row_status == "MISMATCH").sum()),
        added=int((row_status == "ADDED").sum()),
        deleted=int((row_status == "DELETED").sum()),
    )
    return sheet_name, merged, stats


def compare_files(
    pre_path: Path,
    post_path: Path,
    pre_meta: dict,
    post_meta: dict,
    summary_mode: bool = False,
    primary_keys: list[str] | None = None,
    compare_columns: list[str] | None = None,
) -> tuple[dict[str, SheetResult], dict[str, pd.DataFrame]]:
    """Compare two Excel files sheet-by-sheet.

    Returns (sheet_results for JSON, sheet_dataframes for Excel output).
    """
    common_sheets = sorted(set(pre_meta["sheet_names"]) & set(post_meta["sheet_names"]))
    if not common_sheets:
        return {}, {}

    total_rows = sum(
        pre_meta["row_counts"].get(s, 0) + post_meta["row_counts"].get(s, 0)
        for s in common_sheets
    )

    # If total rows exceed threshold, try PySpark first
    if total_rows > PYSPARK_ROW_THRESHOLD:
        try:
            return _compare_with_spark(pre_path, post_path, common_sheets, summary_mode)
        except Exception:
            pass  # fall back to pandas

    # Read each file ONCE — calamine (Rust) engine is much faster than openpyxl
    _read_kw = dict(engine="calamine")

    def _read_pre():
        return pd.read_excel(pre_path, sheet_name=common_sheets, **_read_kw)

    def _read_post():
        return pd.read_excel(post_path, sheet_name=common_sheets, **_read_kw)

    # Read both files in parallel
    with ThreadPoolExecutor(max_workers=2) as io_pool:
        fut_pre = io_pool.submit(_read_pre)
        fut_post = io_pool.submit(_read_post)
        pre_sheets: dict[str, pd.DataFrame] = fut_pre.result()
        post_sheets: dict[str, pd.DataFrame] = fut_post.result()

    # Compare sheets in parallel threads (CPU-bound merge/compare, no I/O)
    sheet_results: dict[str, SheetResult] = {}
    sheet_dfs: dict[str, pd.DataFrame] = {}

    with ThreadPoolExecutor() as executor:
        futures = {
            executor.submit(
                _compare_sheet_dfs, sn, pre_sheets[sn].copy(), post_sheets[sn].copy(),
                primary_keys, compare_columns,
            ): sn
            for sn in common_sheets
        }
        for fut in as_completed(futures):
            sn, merged_df, stats = fut.result()
            records = merged_df.head(100).to_dict(orient="records")
            sheet_results[sn] = SheetResult(records=records, stats=stats)
            sheet_dfs[sn] = merged_df

    if summary_mode:
        # Collapse all sheets into one summary
        all_dfs = pd.concat(sheet_dfs.values(), ignore_index=True)
        total_stats = SheetStats(
            total=len(all_dfs),
            matched=int((all_dfs["ROW_STATUS"] == "MATCH").sum()),
            mismatched=int((all_dfs["ROW_STATUS"] == "MISMATCH").sum()),
            added=int((all_dfs["ROW_STATUS"] == "ADDED").sum()),
            deleted=int((all_dfs["ROW_STATUS"] == "DELETED").sum()),
        )
        sheet_results = {
            "_Summary": SheetResult(
                records=all_dfs.head(100).to_dict(orient="records"),
                stats=total_stats,
            )
        }
        sheet_dfs = {"_Summary": all_dfs}

    return sheet_results, sheet_dfs


def _compare_with_spark(
    pre_path: Path, post_path: Path, common_sheets: list[str], summary_mode: bool
) -> tuple[dict[str, SheetResult], dict[str, pd.DataFrame]]:
    """PySpark-based comparison for very large files."""
    from pyspark.sql import SparkSession
    from pyspark.sql import functions as F

    spark = SparkSession.builder.appName("DataValidation").master("local[*]").getOrCreate()

    sheet_results: dict[str, SheetResult] = {}
    sheet_dfs: dict[str, pd.DataFrame] = {}

    for sn in common_sheets:
        # Read via pandas then convert (spark-excel jar not always available)
        pdf_pre = pd.read_excel(pre_path, sheet_name=sn, engine="openpyxl")
        pdf_post = pd.read_excel(post_path, sheet_name=sn, engine="openpyxl")

        sdf_pre = spark.createDataFrame(pdf_pre.astype(str))
        sdf_post = spark.createDataFrame(pdf_post.astype(str))

        keys = _detect_key_columns(pdf_pre)
        join_cond = [sdf_pre[k] == sdf_post[k] for k in keys]

        merged = sdf_pre.alias("pre").join(sdf_post.alias("post"), on=keys, how="full_outer")
        merged_pd = merged.toPandas()

        # Classify
        def _classify_row(row):
            pre_null = all(pd.isna(row.get(f"pre.{c}")) for c in pdf_pre.columns if c not in keys)
            post_null = all(pd.isna(row.get(f"post.{c}")) for c in pdf_post.columns if c not in keys)
            if pre_null:
                return "ADDED"
            if post_null:
                return "DELETED"
            for c in pdf_pre.columns:
                if c in keys:
                    continue
                if str(row.get(f"pre.{c}", "")) != str(row.get(f"post.{c}", "")):
                    return "MISMATCH"
            return "MATCH"

        merged_pd["ROW_STATUS"] = merged_pd.apply(_classify_row, axis=1)

        # Per-column STATUS for Spark path
        for c in pdf_pre.columns:
            if c in keys:
                continue
            pre_col = f"pre.{c}"
            post_col = f"post.{c}"
            if pre_col in merged_pd.columns and post_col in merged_pd.columns:
                both = merged_pd["ROW_STATUS"].isin(["MATCH", "MISMATCH"])
                col_status = pd.Series("", index=merged_pd.index)
                col_status[both] = "SAME"
                col_status[both & (merged_pd[pre_col].astype(str).fillna("") != merged_pd[post_col].astype(str).fillna(""))] = "DIFFERENT"
                merged_pd[f"{c}_STATUS"] = col_status

        stats = SheetStats(
            total=len(merged_pd),
            matched=int((merged_pd["ROW_STATUS"] == "MATCH").sum()),
            mismatched=int((merged_pd["ROW_STATUS"] == "MISMATCH").sum()),
            added=int((merged_pd["ROW_STATUS"] == "ADDED").sum()),
            deleted=int((merged_pd["ROW_STATUS"] == "DELETED").sum()),
        )
        sheet_results[sn] = SheetResult(records=merged_pd.head(100).to_dict(orient="records"), stats=stats)
        sheet_dfs[sn] = merged_pd

    spark.stop()
    return sheet_results, sheet_dfs
