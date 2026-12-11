"""Generate the comparison output file directly (no API)."""
import time
import pandas as pd
from pathlib import Path
from app.services.comparison import compare_files
from app.utils.excel_writer import write_results_to_excel

pre = Path("data/YMCA_W1A_CON_PTP_2301_Material_Master_Local_P_A_Preload_Mock-3.xlsx")
post = Path("data/YMCA_W1A_CON_PTP_2301_Material_Master_Local_P_A_Postload_Mock-3.xlsx")

pre_meta = {
    "sheet_names": ["MARA", "MARM", "MAKT", "MARC", "MARD", "MVKE", "MLAN", "MBEW"],
    "row_counts": {"MARA": 19997, "MARM": 19997, "MAKT": 39992, "MARC": 20380, "MARD": 98524, "MVKE": 29287, "MLAN": 19631, "MBEW": 20128},
}
post_meta = {
    "sheet_names": ["MARA", "MARM", "MAKT", "MARC", "MARD", "MVKE", "MLAN", "MBEW"],
    "row_counts": {"MARA": 19997, "MARM": 19997, "MAKT": 39992, "MARC": 20380, "MARD": 98524, "MVKE": 29287, "MLAN": 19631, "MBEW": 20128},
}

print("Running comparison (this takes ~60s for file I/O)...")
t0 = time.time()
sheet_results, sheet_dfs = compare_files(pre, post, pre_meta, post_meta)
t1 = time.time()
print(f"Comparison done in {t1-t0:.1f}s")

for sn, sr in sheet_results.items():
    print(f"  {sn}: {sr.stats}")

# Write output Excel
print("\nWriting output Excel...")
summary_stats = {sn: sr.stats.model_dump() for sn, sr in sheet_results.items()}
out_path = write_results_to_excel(sheet_dfs, summary_stats=None)
t2 = time.time()
print(f"Output written in {t2-t1:.1f}s")
print(f"OUTPUT FILE: {out_path}")
