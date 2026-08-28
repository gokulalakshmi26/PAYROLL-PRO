import json
from pathlib import Path
import pandas as pd
import sys

from Modules.module_4_monthlques import (
    read_attendance_dataframe,
    normalize_id,
    find_matching_columns,
    select_best_id_column,
)


def read_any(path):
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(str(p))
    sfx = p.suffix.lower()
    if sfx == ".parquet":
        return pd.read_parquet(p)
    if sfx in {".xls", ".xlsx"}:
        # Try simple read first; if it fails, use the header-detection helper
        try:
            return pd.read_excel(p, header=0)
        except Exception:
            return read_attendance_dataframe(str(p))
    # try csv
    try:
        return pd.read_csv(p)
    except Exception:
        return read_attendance_dataframe(str(p))


master_path = r"D:\Portfolio\PayRoll\uploads\master_details.xlsx"
monthly_path = r"D:\Portfolio\PayRoll\uploads\Monthly.xlsx"

master = read_any(master_path)
monthly = read_any(monthly_path)

cand_master = find_matching_columns(master.columns, ["code", "employee id", "emp id", "id"])
cand_monthly = find_matching_columns(monthly.columns, ["code", "employee id", "emp id", "id"])

best_master = select_best_id_column(master, ["code", "employee id", "emp id", "id"])
best_monthly = select_best_id_column(monthly, ["code", "employee id", "emp id", "id"], reference_ids=None)


def sample(col, df, n=40):
    if not col or col not in df.columns:
        return []
    vals = df[col].astype(str).fillna("").tolist()
    return vals[:n]

master_raw = sample(best_master, master, 80)
monthly_raw = sample(best_monthly, monthly, 160)

master_norm = sorted({normalize_id(x) for x in master_raw if normalize_id(x) != ""})[:160]
monthly_norm = sorted({normalize_id(x) for x in monthly_raw if normalize_id(x) != ""})[:160]

master_set = set(master[best_master].astype(str).apply(normalize_id).replace("", pd.NA).dropna().unique()) if best_master in master.columns else set()
monthly_set = set(monthly[best_monthly].astype(str).apply(normalize_id).replace("", pd.NA).dropna().unique()) if best_monthly in monthly.columns else set()
intersection = sorted(list(master_set & monthly_set))[:160]
only_monthly = sorted(list(monthly_set - master_set))[:160]
only_master = sorted(list(master_set - monthly_set))[:160]

out = {
    "candidate_master_columns": cand_master,
    "candidate_monthly_columns": cand_monthly,
    "selected_master_column": best_master,
    "selected_monthly_column": best_monthly,
    "sample_master_raw": master_raw[:80],
    "sample_monthly_raw": monthly_raw[:160],
    "sample_master_norm": master_norm[:80],
    "sample_monthly_norm": monthly_norm[:160],
    "master_id_count": len(master_set),
    "monthly_id_count": len(monthly_set),
    "intersection_sample": intersection[:80],
    "only_monthly_sample": only_monthly[:80],
    "only_master_sample": only_master[:80],
}

print(json.dumps(out, indent=2))
