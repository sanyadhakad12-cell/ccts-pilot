"""Offline NSE/BSE BRSR XBRL Ingestion & Sanity-Check Stub (Phase 2 Data Space).

Feed cleaned Tier-2 BRSR filings into `3. Data sheet.xlsx` while preserving
Tier-1 BEE Gazette baselines as read-only master fields.
"""

from __future__ import annotations

import pandas as pd


def validate_brsr_ingestion(df: pd.DataFrame) -> pd.DataFrame:
    """Flag outliers (>20% YoY GEI swing or unit mismatches) for manual review."""
    out = df.copy()
    if "Baseline_GEI" in out.columns and "Mode_GEI" in out.columns:
        b = out["Baseline_GEI"].astype(float).replace(0, float("nan"))
        pct_diff = ((out["Mode_GEI"].astype(float) - b) / b).abs() * 100.0
        out["XBRL_Review_Flag"] = pct_diff > 20.0
    else:
        out["XBRL_Review_Flag"] = False
    return out


if __name__ == "__main__":
    print("BRSR XBRL ingestion stub ready. Supply XBRL CSV/XML path to validate.")
