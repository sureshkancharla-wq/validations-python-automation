"""Direct timing test - measure each step without API overhead."""
import time
import pandas as pd
from pathlib import Path

pre = Path("data/YMCA_W1A_CON_PTP_2301_Material_Master_Local_P_A_Preload_Mock-3.xlsx")
post = Path("data/YMCA_W1A_CON_PTP_2301_Material_Master_Local_P_A_Postload_Mock-3.xlsx")

sheets = ["MARA", "MARM", "MAKT", "MARC", "MARD", "MVKE", "MLAN", "MBEW"]

print("Step 1: Reading ALL sheets from preload file...")
t0 = time.time()
pre_data = pd.read_excel(pre, sheet_name=sheets, engine="openpyxl")
t1 = time.time()
print(f"  Done in {t1-t0:.1f}s")
for s, df in pre_data.items():
    print(f"    {s}: {len(df)} rows × {len(df.columns)} cols")

print("\nStep 2: Reading ALL sheets from postload file...")
post_data = pd.read_excel(post, sheet_name=sheets, engine="openpyxl")
t2 = time.time()
print(f"  Done in {t2-t1:.1f}s")

print("\nStep 3: Comparing MBEW sheet (simple test)...")
from app.services.comparison import _compare_sheet_dfs
sn, merged, stats = _compare_sheet_dfs("MBEW", pre_data["MBEW"].copy(), post_data["MBEW"].copy())
t3 = time.time()
print(f"  Done in {t3-t2:.1f}s")
print(f"  Stats: {stats}")
print(f"  Merged rows: {len(merged)}")

print("\nStep 4: Comparing ALL sheets sequentially...")
for s in sheets:
    ts = time.time()
    sn, merged, stats = _compare_sheet_dfs(s, pre_data[s].copy(), post_data[s].copy())
    te = time.time()
    print(f"  {s}: {te-ts:.1f}s — {stats.total} rows, match={stats.matched}, mismatch={stats.mismatched}, add={stats.added}, del={stats.deleted}")

t4 = time.time()
print(f"\nTotal time: {t4-t0:.1f}s")
