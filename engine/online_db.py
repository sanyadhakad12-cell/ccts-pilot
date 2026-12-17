"""Online database adapter (JSON/SQLite local store + Supabase/Postgres hook)
and 1-minute Dummy Plant math sanity checker.
"""

from __future__ import annotations

import json
import os
from typing import Dict, List, Optional

import numpy as np
import pandas as pd

from .ccc_sim import run_ccc_monte_carlo

APP_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ONLINE_DB_PATH = os.path.join(APP_DIR, "config", "online_cycle_db.json")


def is_cloud_db_configured() -> bool:
    return bool(os.environ.get("SUPABASE_URL") or os.environ.get("DATABASE_URL"))


def load_online_cycle_data(year: int, path: str = ONLINE_DB_PATH) -> Optional[pd.DataFrame]:
    if not os.path.exists(path):
        return None
    try:
        with open(path, "r", encoding="utf-8") as f:
            raw = json.load(f)
        rows = raw.get("cycles", {}).get(str(year))
        if not rows:
            return None
        return pd.DataFrame(rows)
    except Exception:
        return None


def save_online_cycle_data(year: int, df: pd.DataFrame, path: str = ONLINE_DB_PATH) -> None:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    raw: dict = {"_note": "Online Cycle Data Store (Supabase/Postgres hook ready)", "cycles": {}}
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                raw = json.load(f)
        except Exception:
            pass
    if "cycles" not in raw:
        raw["cycles"] = {}
    clean_df = df.where(pd.notnull(df), None)
    raw["cycles"][str(year)] = clean_df.to_dict("records")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(raw, f, indent=2, default=str)


def run_cycle_sanity_checks(df: pd.DataFrame) -> pd.DataFrame:
    """Flag rows failing basic CCTS sanity checks (e.g., Target > Baseline or <=0 output)."""
    out = df.copy()
    flags: List[str] = []
    for _, r in out.iterrows():
        errs = []
        b = float(r.get("Baseline_GEI") or 0.0)
        t = float(r.get("Target_GEI") or 0.0)
        ap = float(r.get("Actual_Production") or 0.0)
        if b > 0 and t > b:
            errs.append("Target > Baseline")
        if b < 0 or t < 0:
            errs.append("Negative GEI")
        if ap < 0:
            errs.append("Negative Output")
        flags.append(", ".join(errs) if errs else "OK")
    out["Sanity_Flag"] = flags
    return out


def run_dummy_plant_sanity_check() -> dict:
    """1-minute fixed reference sanity check:
    Output = 1,000,000 t, Target = 0.58, Actual = 0.59, Price = ₹1,000/CCC
    -> Expected: -10,000 CCCs and -₹1.00 Cr deficit.
    """
    dummy = pd.DataFrame([{
        "Company": "Dummy Check",
        "S_No": 1,
        "Plant": "Dummy Reference Plant",
        "Reg_Number": "DUMMY-001",
        "Baseline_GEI": 0.60,
        "Target_GEI": 0.58,
        "Base_Production": 1_000_000.0,
        "Actual_Production": 1_000_000.0,
        "Min_GEI": 0.59,
        "Mode_GEI": 0.59,
        "Max_GEI": 0.59,
        "Sector": "Cement",
    }])
    res_df, _, _ = run_ccc_monte_carlo(dummy, n_sim=100, seed=42)
    net_ccc = float(res_df.iloc[0]["Mean_Net_Position_CCC"])
    cashflow_cr = (net_ccc * 1000.0) / 1e7
    passed = abs(net_ccc - (-10_000.0)) < 1e-3 and abs(cashflow_cr - (-1.0)) < 1e-4
    return {
        "passed": passed,
        "net_ccc": net_ccc,
        "cashflow_cr": cashflow_cr,
        "expected": "-10,000 CCCs / ₹-1.00 Cr",
    }
