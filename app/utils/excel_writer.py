"""Write comparison results to Excel files."""

from __future__ import annotations

from pathlib import Path

import pandas as pd

from app.config import OUTPUT_DIR


def write_results_to_excel(
    sheets_data: dict[str, pd.DataFrame],
    summary_stats: dict[str, dict] | None = None,
    filename_prefix: str = "comparison_result",
) -> Path:
    """Write per-sheet DataFrames (and optional summary) to an Excel file.

    Returns the path to the generated file.
    """
    import uuid

    out_name = f"{filename_prefix}_{uuid.uuid4().hex[:8]}.xlsx"
    out_path = OUTPUT_DIR / out_name

    with pd.ExcelWriter(out_path, engine="xlsxwriter") as writer:
        for sheet_name, df in sheets_data.items():
            # Excel sheet names max 31 chars
            safe_name = sheet_name[:31]
            df.to_excel(writer, sheet_name=safe_name, index=False)

        if summary_stats:
            summary_df = pd.DataFrame(summary_stats).T
            summary_df.index.name = "Sheet"
            summary_df.to_excel(writer, sheet_name="_Summary")

    return out_path
