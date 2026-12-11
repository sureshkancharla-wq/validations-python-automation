"""Quick direct test — compare one sheet without the API to verify logic."""
import time
import pandas as pd
from pathlib import Path

pre = Path("data/YMCA_W1A_CON_PTP_2301_Material_Master_Local_P_A_Preload_Mock-3.xlsx")
post = Path("data/YMCA_W1A_CON_PTP_2301_Material_Master_Local_P_A_Postload_Mock-3.xlsx")

print("Reading MBEW sheet from both files...")
t0 = time.time()
df_pre = pd.read_excel(pre, sheet_name="MBEW", engine="openpyxl")
t1 = time.time()
print(f"  Pre read: {t1-t0:.1f}s — {len(df_pre)} rows × {len(df_pre.columns)} cols")

df_post = pd.read_excel(post, sheet_name="MBEW", engine="openpyxl")
t2 = time.time()
print(f"  Post read: {t2-t1:.1f}s — {len(df_post)} rows × {len(df_post.columns)} cols")

from app.services.comparison import _compare_sheet_dfs

print("Comparing...")
sn, merged, stats = _compare_sheet_dfs("MBEW", df_pre, df_post)
t3 = time.time()
print(f"  Compare: {t3-t2:.1f}s")
print(f"  Stats: {stats}")
print(f"  Total time: {t3-t0:.1f}s")
print(f"  Sample record: {merged.head(1).to_dict(orient='records')}")
