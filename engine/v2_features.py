"""CLIC V2 Feature Helpers:
- 3-Way Market Price Switch (CLIC Discovery / Manual Live Price / Hybrid Anchor)
- PAT-Modeled Monthly Post-Trade Exchange Ticker & Tranche Signal
- Per-Reg-ID CCC Inventory Ledger
- Tab 6 Sector Peer Leaderboard & Bullet Chart Metrics
- 2-Page "Day-One Readiness Brief" PDF Generator
"""

from __future__ import annotations

import io
import json
import os
from typing import Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages

APP_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
MONTHLY_AUCTIONS_PATH = os.path.join(APP_DIR, "config", "monthly_auctions.json")

PRICE_MODE_DISCOVERY = "CLIC Auction Discovery"
PRICE_MODE_MANUAL = "Manual / Live Price Input"
PRICE_MODE_HYBRID = "Hybrid Volatility Anchor"


def load_monthly_auctions(path: str = MONTHLY_AUCTIONS_PATH) -> List[dict]:
    if not os.path.exists(path):
        return []
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        return list(data.get("sessions", []))
    except Exception:
        return []


def save_monthly_auction_session(session: dict, path: str = MONTHLY_AUCTIONS_PATH) -> List[dict]:
    os.makedirs(os.path.dirname(path), exist_ok=True)
    sessions = load_monthly_auctions(path)
    sessions.append(session)
    payload = {
        "_note": "PAT-modeled monthly CCTS auction log. Managed via Admin Portal.",
        "sessions": sessions,
    }
    with open(path, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2)
    return sessions


def compute_monthly_tranche_signal(sessions: List[dict]) -> dict:
    if not sessions:
        return {
            "latest_mcp": 0.0,
            "signal": "Pre-Auction Planning",
            "detail": "No monthly exchange sessions logged yet. Use CLIC P10-P90 corridor for Q1-Q3 tranches.",
            "ratio": 1.0,
        }
    last = sessions[-1]
    sell_q = float(last.get("sell_bid_qty", 0.0) or 0.0)
    buy_q = float(last.get("purchase_bid_qty", 0.0) or 0.0)
    mcp = float(last.get("mcp_inr", 0.0) or 0.0)
    ratio = (sell_q / buy_q) if buy_q > 0 else 1.0
    if ratio >= 1.30:
        sig = "Accumulate Near Floor (Buyer's Market)"
        det = f"Sell bids ({sell_q:,.0f}) exceed buy demand ({buy_q:,.0f}) by {ratio:.2f}x — accumulate tranches near Floor."
    elif ratio <= 0.85:
        sig = "Liquidity Squeeze Alert (Tight Market)"
        det = f"Buy bids ({buy_q:,.0f}) exceed sell supply ({sell_q:,.0f}) — front-load limit orders near P90 ceiling."
    else:
        sig = "Balanced Two-Way Clearing"
        det = f"Sell/Buy bid ratio {ratio:.2f}x — execute steady Q1/Q2/Q3 tranches near Expected MCP."
    return {"latest_mcp": mcp, "signal": sig, "detail": det, "ratio": ratio}


def apply_price_mode_override(
    price_summary: dict,
    price_tick_df: pd.DataFrame,
    price_mode: str,
    manual_price_inr: float,
    price_floor: float,
    price_cap: float,
) -> Tuple[dict, pd.DataFrame]:
    """Adjust clearing price outputs cleanly for Manual or Hybrid Volatility Anchor mode."""
    ps = dict(price_summary or {})
    if price_mode == PRICE_MODE_MANUAL:
        px = float(max(0.0, manual_price_inr))
        ps["expected_mcp"] = px
        ps["p10"] = px
        ps["p50"] = px
        ps["p90"] = px
        ps["price_mode"] = PRICE_MODE_MANUAL
        return ps, price_tick_df
    if price_mode == PRICE_MODE_HYBRID:
        anchor = float(max(price_floor, min(price_cap, manual_price_inr)))
        orig_mcp = float(ps.get("expected_mcp", anchor) or anchor)
        shift = anchor - orig_mcp
        ps["expected_mcp"] = anchor
        ps["p10"] = float(max(price_floor, min(price_cap, float(ps.get("p10", anchor)) + shift)))
        ps["p50"] = float(max(price_floor, min(price_cap, float(ps.get("p50", anchor)) + shift)))
        ps["p90"] = float(max(price_floor, min(price_cap, float(ps.get("p90", anchor)) + shift)))
        ps["price_mode"] = PRICE_MODE_HYBRID
        return ps, price_tick_df
    ps["price_mode"] = PRICE_MODE_DISCOVERY
    return ps, price_tick_df


def build_ccc_inventory_df(
    plants_res_df: pd.DataFrame,
    inv_overrides: Dict[str, dict],
) -> pd.DataFrame:
    """Build per-Reg-ID CCC Inventory Ledger reconciling bought/held credits vs open exposure."""
    rows = []
    for _, r in plants_res_df.iterrows():
        rid = str(r["Reg_Number"])
        pl = str(r["Plant"])
        net_ccc = float(r.get("Mean_Net_Position_CCC", 0.0) or 0.0)
        entry = inv_overrides.get(rid, {})
        bought_held = float(entry.get("bought_held", 0.0) or 0.0)
        avg_px = float(entry.get("avg_buy_price", 0.0) or 0.0)
        # If deficit (net_ccc < 0), buying credits reduces remaining open shortfall
        if net_ccc < 0:
            open_exp = min(0.0, net_ccc + bought_held)
        else:
            open_exp = net_ccc + bought_held
        rows.append({
            "Reg_Number": rid,
            "Plant": pl,
            "Projected_Net_CCC": net_ccc,
            "Credits_Bought_Held": bought_held,
            "Weighted_Avg_Buy_INR": avg_px,
            "Remaining_Open_CCC": open_exp,
            "Committed_Spend_INR": bought_held * avg_px,
        })
    return pd.DataFrame(rows)


def build_sector_peer_leaderboard(
    full_res_df: pd.DataFrame,
    sector: str,
    own_regs: set,
) -> dict:
    """Compute anonymized Sector Peer Leaderboard & Top-5 / Bottom-5 tables from public/modeled data."""
    if full_res_df is None or full_res_df.empty:
        return {"empty": True}
    sec_df = full_res_df[full_res_df["Sector"].astype(str).str.lower() == str(sector).lower()].copy()
    if sec_df.empty:
        return {"empty": True}

    sec_df["Baseline_GEI"] = sec_df["Baseline_GEI"].astype(float).fillna(0.0)
    sec_df["Target_GEI"] = sec_df["Target_GEI"].astype(float).fillna(0.0)
    sec_df["Target_Cut_Pct"] = np.where(
        sec_df["Baseline_GEI"] > 0,
        ((sec_df["Baseline_GEI"] - sec_df["Target_GEI"]) / sec_df["Baseline_GEI"]) * 100.0,
        0.0,
    )
    sec_df["Is_Your_Plant"] = sec_df["Reg_Number"].astype(str).isin({str(x) for x in own_regs})
    sec_df["Display_Label"] = [
        f"★ YOUR PLANT ({r['Reg_Number']})" if r["Is_Your_Plant"] else f"Peer Facility #{i+1:02d}"
        for i, (_, r) in enumerate(sec_df.iterrows())
    ]

    valid_b = sec_df[sec_df["Baseline_GEI"] > 0]["Baseline_GEI"]
    stats = {
        "empty": False,
        "sector": sector,
        "n_peers": len(sec_df),
        "b_min": float(valid_b.min()) if not valid_b.empty else 0.0,
        "b_med": float(valid_b.median()) if not valid_b.empty else 0.0,
        "b_max": float(valid_b.max()) if not valid_b.empty else 0.0,
        "cut_min": float(sec_df["Target_Cut_Pct"].min()),
        "cut_med": float(sec_df["Target_Cut_Pct"].median()),
        "cut_max": float(sec_df["Target_Cut_Pct"].max()),
        "own_df": sec_df[sec_df["Is_Your_Plant"]].copy(),
    }
    cols_show = ["Display_Label", "Baseline_GEI", "Target_GEI", "Target_Cut_Pct", "Mean_Net_Position_CCC"]
    cleanest = sec_df[sec_df["Baseline_GEI"] > 0].sort_values("Baseline_GEI", ascending=True).head(5)[cols_show].copy()
    highest = sec_df[sec_df["Baseline_GEI"] > 0].sort_values("Baseline_GEI", ascending=False).head(5)[cols_show].copy()
    for t in (cleanest, highest):
        t.rename(columns={
            "Display_Label": "Facility (Anonymized)",
            "Baseline_GEI": "Baseline GEI (BEE)",
            "Target_GEI": "Target GEI (BEE)",
            "Target_Cut_Pct": "Required Cut %",
            "Mean_Net_Position_CCC": "CLIC Outside-In Net CCC",
        }, inplace=True)
    stats["top5_cleanest"] = cleanest
    stats["bottom5_highest"] = highest
    return stats


def generate_day1_readiness_pdf(
    company_name: str,
    compliance_year: int,
    audit_df: pd.DataFrame,
    price_summary: dict,
    macc_savings_inr: float = 0.0,
) -> bytes:
    """Generate a crisp 2-Page 'Day-One Readiness Brief' PDF for 15-minute prospect calls."""
    buf = io.BytesIO()
    emcp = float(price_summary.get("expected_mcp", 0.0) or 0.0)
    p10_px = float(price_summary.get("p10", emcp) or emcp)
    p90_px = float(price_summary.get("p90", emcp) or emcp)

    tot_buy = float(audit_df["Expected_Purchases_Demand"].sum()) if not audit_df.empty else 0.0
    tot_sell = float(audit_df["Expected_Credits_Surplus"].sum()) if not audit_df.empty else 0.0
    tot_cf = float(audit_df["Total_Cashflow_Expected_INR"].sum()) if not audit_df.empty else 0.0
    tot_low = float(audit_df["Total_Cashflow_Low_INR"].sum()) if not audit_df.empty else tot_cf
    tot_high = float(audit_df["Total_Cashflow_High_INR"].sum()) if not audit_df.empty else tot_cf
    tot_pen = float(audit_df["Statutory_Penalty_INR"].sum()) if not audit_df.empty else 0.0

    with PdfPages(buf) as pdf:
        # PAGE 1: Executive Hook, Reg-ID Split & 3 Day-One Traps
        fig = plt.figure(figsize=(11.69, 8.27))
        ax = fig.add_axes([0, 0, 1, 1])
        ax.axis("off")
        ax.set_xlim(0, 100)
        ax.set_ylim(0, 100)

        ax.add_patch(plt.Rectangle((0, 88), 100, 12, facecolor="#064E3B"))
        ax.text(4, 95, f"DAY-ONE CCTS READINESS BRIEF  •  {company_name.upper()}", color="#FFFFFF", fontsize=15, fontweight="bold")
        ax.text(4, 90.5, f"Compliance Cycle {compliance_year}  |  Prepared by Climactio Services Pvt. Ltd. (CLIC)", color="#A7F3D0", fontsize=9.5)

        cards = [
            ("GROSS BUY / SELL (CCCs)", f"Buy {tot_buy:,.0f} | Sell {tot_sell:,.0f}", "Zero Inter-Plant Netting"),
            ("EXPECTED MCP & P90 CEILING", f"₹{emcp:,.0f}  (P90: ₹{p90_px:,.0f})", f"Corridor: ₹{p10_px:,.0f}–₹{p90_px:,.0f}"),
            ("BASE CASHFLOW EXPOSURE", f"₹{tot_cf/1e7:+,.2f} Cr", f"Range: ₹{tot_low/1e7:+,.2f} to ₹{tot_high/1e7:+,.2f} Cr"),
            ("2× STATUTORY PENALTY RISK", f"₹{tot_pen/1e7:,.2f} Cr", "Sec. 14A Non-Compliance"),
        ]
        for i, (t, v, s) in enumerate(cards):
            x = 4 + i * 23.5
            ax.add_patch(plt.Rectangle((x, 72), 22, 13, facecolor="#F8FAFC", edgecolor="#CBD5E1", lw=1))
            ax.text(x + 1.2, 82, t, color="#64748B", fontsize=7.5, fontweight="bold")
            ax.text(x + 1.2, 77.5, v, color="#0F172A", fontsize=11, fontweight="bold")
            ax.text(x + 1.2, 73.8, s, color="#059669", fontsize=7.5)

        ax.text(4, 67, "FACILITY REG-ID STANDING (NO INTER-PLANT NETTING)", color="#0F172A", fontsize=10.5, fontweight="bold")
        y = 63
        ax.add_patch(plt.Rectangle((4, y - 1), 92, 4, facecolor="#0F172A"))
        for cx, h in [(5, "Reg. Number"), (22, "Plant"), (52, "Mode vs Target"), (68, "Net CCCs"), (83, "Exp. Cashflow")]:
            ax.text(cx, y + 0.5, h, color="#FFFFFF", fontsize=8, fontweight="bold")
        y -= 4.2
        for _, r in audit_df.head(8).iterrows():
            ax.text(5, y, str(r.get("Reg_Number", "")), color="#0F172A", fontsize=8)
            ax.text(22, y, str(r.get("Plant", ""))[:32], color="#334155", fontsize=8)
            ax.text(52, y, f"{float(r.get('Mode_GEI', 0)):.4f} vs {float(r.get('Target_GEI', 0)):.4f}", color="#334155", fontsize=8)
            ax.text(68, y, f"{float(r.get('Mean_Net_Position_CCC', 0)):+,.0f}", color="#0F172A", fontsize=8, fontweight="bold")
            ax.text(83, y, f"₹{float(r.get('Total_Cashflow_Expected_INR', 0))/1e7:+,.2f} Cr", color="#B91C1C" if float(r.get("Total_Cashflow_Expected_INR", 0)) < 0 else "#059669", fontsize=8, fontweight="bold")
            y -= 3.6

        ax.add_patch(plt.Rectangle((4, 8), 92, 18, facecolor="#FEF2F2", edgecolor="#FECACA", lw=1))
        ax.text(6, 22.5, "THREE DAY-ONE AUCTION TRAPS TO MANAGE", color="#991B1B", fontsize=10, fontweight="bold")
        ax.text(6, 18.5, "1. Blind Monthly Auction (Last Thursday, 12–2 PM): Bidding below MCP leaves deficit Reg IDs unfilled toward 2× fine.", color="#1E293B", fontsize=8.5)
        ax.text(6, 14.5, "2. Draft No-Resale Rule: Overbuying blindly locks up treasury cash (BEE Oct-2026 draft bars resale of bought CCCs).", color="#1E293B", fontsize=8.5)
        ax.text(6, 10.5, "3. Zero Inter-Plant Netting: Even net-surplus corporates face 2× shortfall risk on any single deficit Reg ID.", color="#1E293B", fontsize=8.5)
        pdf.savefig(fig)
        plt.close(fig)

        # PAGE 2: Conservative / Base / Optimistic Tiers & Action Plan
        fig2 = plt.figure(figsize=(11.69, 8.27))
        ax2 = fig2.add_axes([0, 0, 1, 1])
        ax2.axis("off")
        ax2.set_xlim(0, 100)
        ax2.set_ylim(0, 100)

        ax2.add_patch(plt.Rectangle((0, 88), 100, 12, facecolor="#0F172A"))
        ax2.text(4, 95, f"TIERED EXPOSURE & ACTION PLAN  •  {company_name.upper()}", color="#FFFFFF", fontsize=15, fontweight="bold")
        ax2.text(4, 90.5, "Page 2 of 2  |  P10–P90 Risk Guardrails & Pre-Auction Calibration", color="#94A3B8", fontsize=9.5)

        tiers = [
            ("CONSERVATIVE (P10)", f"₹{tot_low/1e7:+,.2f} Cr", f"Adverse balance @ P90 price (₹{p90_px:,.0f}/CCC)", "#FEF2F2", "#B91C1C"),
            ("BASE CASE (EXPECTED)", f"₹{tot_cf/1e7:+,.2f} Cr", f"Expected balance @ Expected MCP (₹{emcp:,.0f}/CCC)", "#F0F9FF", "#0284C7"),
            ("OPTIMISTIC (P90)", f"₹{tot_high/1e7:+,.2f} Cr", f"Favorable balance @ P10 price (₹{p10_px:,.0f}/CCC)", "#ECFDF5", "#059669"),
        ]
        for i, (t, v, s, bg, fg) in enumerate(tiers):
            x = 4 + i * 31.5
            ax2.add_patch(plt.Rectangle((x, 66), 29.5, 17, facecolor=bg, edgecolor="#CBD5E1", lw=1))
            ax2.text(x + 1.5, 79, t, color=fg, fontsize=9, fontweight="bold")
            ax2.text(x + 1.5, 73, v, color="#0F172A", fontsize=14, fontweight="bold")
            ax2.text(x + 1.5, 68.5, s, color="#475569", fontsize=8)

        ax2.add_patch(plt.Rectangle((4, 34), 92, 26, facecolor="#F8FAFC", edgecolor="#CBD5E1", lw=1))
        ax2.text(6, 56, "RECOMMENDED NEXT STEPS FOR DAY-ONE READINESS", color="#0F172A", fontsize=11, fontweight="bold")
        steps = [
            f"• Lock Audited Plant Data: Confirm Operating Months (1-12), Verified Emissions & any Pending Baseline units in CLIC Tab 1.",
            f"• Prioritize Sub-MCP MACC Levers: Active MACC savings modeled at ₹{macc_savings_inr/1e7:,.2f} Cr vs. spot purchases.",
            f"• Set Limit-Order Ceiling: Cap exchange bids at ₹{p90_px:,.0f}/CCC (P90) and phase Q1/Q2/Q3 buying tranches.",
            "• Monthly Ticker Tracking: Track each monthly clearing MCP & Bid-Ask ratio in CLIC to adjust inventory dynamically.",
        ]
        yy = 50.5
        for st_line in steps:
            ax2.text(6, yy, st_line, color="#1E293B", fontsize=9.2)
            yy -= 4.5

        ax2.add_patch(plt.Rectangle((4, 12), 92, 16, facecolor="#ECFDF5", edgecolor="#A7F3D0", lw=1))
        ax2.text(6, 24, "PHASE 2 COMMERCIAL SOLUTIONS (AVAILABLE UPON EXCHANGE LAUNCH)", color="#065F46", fontsize=10, fontweight="bold")
        ax2.text(6, 19.5, "• Bilateral Forward ERPAs & Off-take Structuring  • Zero-Cost Collars  • Scope 2 RE+BESS PPA Arbitrage  • EU CBAM Pass-Through", color="#064E3B", fontsize=8.8)
        ax2.text(6, 14.5, "Contact: Kaustav Dutta | kaustav@climactio.in | +91 86603 10017 | Climactio Services Pvt. Ltd.", color="#0F172A", fontsize=8.5, fontweight="bold")
        pdf.savefig(fig2)
        plt.close(fig2)

    return buf.getvalue()
