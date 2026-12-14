"""Demo Sandbox archetypes and built-in MACC curves for all 9 CCTS sectors.

Allows pitching prospective entities (including FY27 draft sectors like Iron & Steel
or Refining/Petrochemicals/Textiles/Fertiliser) as price-takers evaluated against
the real 248-plant market clearing price without modifying or leaking peer data.
"""

from __future__ import annotations

from typing import Dict, List, Optional
import pandas as pd

SANDBOX_PREFIX = "[Sandbox]"

# 9-Sector CCTS Archetype Parameters (aligned with MoEFCC / BEE baselines & draft FY27 norms)
SANDBOX_ARCHETYPES: Dict[str, dict] = {
    "[Sandbox] Iron & Steel (Integrated — Draft FY27)": {
        "sector": "Steel",
        "default_year": 2027,
        "plant_name": "Representative Integrated Steel Plant (BF-BOF)",
        "reg_number": "SBX-STL-001",
        "base_output": 2_500_000.0,
        "actual_output": 2_500_000.0,
        "baseline_gei": 2.350,
        "target_gei": 2.220,
        "min_gei": 2.240,
        "mode_gei": 2.290,
        "max_gei": 2.350,
        "plant2_name": "Downstream Pellet / Rolling Unit (Surplus Demo)",
        "plant2_reg": "SBX-STL-002",
        "plant2_output": 1_200_000.0,
        "plant2_baseline_gei": 0.420,
        "plant2_target_gei": 0.395,
        "plant2_min_gei": 0.370,
        "plant2_mode_gei": 0.382,
        "plant2_max_gei": 0.394,
    },
    "[Sandbox] Petroleum Refining": {
        "sector": "Petroleum Refining",
        "default_year": 2026,
        "plant_name": "Representative Integrated Refinery Complex",
        "reg_number": "SBX-REF-001",
        "base_output": 10_000_000.0,
        "actual_output": 10_000_000.0,
        "baseline_gei": 0.240,
        "target_gei": 0.230,
        "min_gei": 0.228,
        "mode_gei": 0.234,
        "max_gei": 0.241,
        "plant2_name": "Secondary Hydrocracker Unit (Surplus Demo)",
        "plant2_reg": "SBX-REF-002",
        "plant2_output": 4_000_000.0,
        "plant2_baseline_gei": 0.210,
        "plant2_target_gei": 0.200,
        "plant2_min_gei": 0.192,
        "plant2_mode_gei": 0.196,
        "plant2_max_gei": 0.200,
    },
    "[Sandbox] Petrochemicals": {
        "sector": "Petrochemicals",
        "default_year": 2026,
        "plant_name": "Representative Naphtha / Gas Cracker Complex",
        "reg_number": "SBX-PET-001",
        "base_output": 1_200_000.0,
        "actual_output": 1_200_000.0,
        "baseline_gei": 1.450,
        "target_gei": 1.380,
        "min_gei": 1.375,
        "mode_gei": 1.410,
        "max_gei": 1.450,
        "plant2_name": "Downstream Polymer Unit (Surplus Demo)",
        "plant2_reg": "SBX-PET-002",
        "plant2_output": 600_000.0,
        "plant2_baseline_gei": 1.100,
        "plant2_target_gei": 1.050,
        "plant2_min_gei": 1.015,
        "plant2_mode_gei": 1.032,
        "plant2_max_gei": 1.048,
    },
    "[Sandbox] Textiles (Integrated)": {
        "sector": "Textiles",
        "default_year": 2026,
        "plant_name": "Representative Integrated Textile & Dyeing Mill",
        "reg_number": "SBX-TEX-001",
        "base_output": 40_000.0,
        "actual_output": 40_000.0,
        "baseline_gei": 3.200,
        "target_gei": 3.040,
        "min_gei": 3.030,
        "mode_gei": 3.110,
        "max_gei": 3.200,
        "plant2_name": "Spinning & Solar-Backed Facility (Surplus Demo)",
        "plant2_reg": "SBX-TEX-002",
        "plant2_output": 25_000.0,
        "plant2_baseline_gei": 2.400,
        "plant2_target_gei": 2.280,
        "plant2_min_gei": 2.190,
        "plant2_mode_gei": 2.230,
        "plant2_max_gei": 2.275,
    },
    "[Sandbox] Fertiliser (Identified / Pending)": {
        "sector": "Fertiliser",
        "default_year": 2027,
        "plant_name": "Representative Ammonia-Urea Complex",
        "reg_number": "SBX-FRT-001",
        "base_output": 1_200_000.0,
        "actual_output": 1_200_000.0,
        "baseline_gei": 1.850,
        "target_gei": 1.780,
        "min_gei": 1.770,
        "mode_gei": 1.810,
        "max_gei": 1.855,
        "plant2_name": "Modernised Gas-Reformer Train (Surplus Demo)",
        "plant2_reg": "SBX-FRT-002",
        "plant2_output": 800_000.0,
        "plant2_baseline_gei": 1.680,
        "plant2_target_gei": 1.610,
        "plant2_min_gei": 1.560,
        "plant2_mode_gei": 1.585,
        "plant2_max_gei": 1.608,
    },
    "[Sandbox] Cement (Integrated)": {
        "sector": "Cement",
        "default_year": 2026,
        "plant_name": "Representative Integrated Cement Plant",
        "reg_number": "SBX-CMT-001",
        "base_output": 3_000_000.0,
        "actual_output": 3_000_000.0,
        "baseline_gei": 0.620,
        "target_gei": 0.585,
        "min_gei": 0.582,
        "mode_gei": 0.598,
        "max_gei": 0.620,
        "plant2_name": "Grinding & Blended Cement Unit (Surplus Demo)",
        "plant2_reg": "SBX-CMT-002",
        "plant2_output": 1_500_000.0,
        "plant2_baseline_gei": 0.440,
        "plant2_target_gei": 0.420,
        "plant2_min_gei": 0.398,
        "plant2_mode_gei": 0.408,
        "plant2_max_gei": 0.418,
    },
    "[Sandbox] Aluminium (Primary Smelter)": {
        "sector": "Aluminium",
        "default_year": 2026,
        "plant_name": "Representative Primary Aluminium Smelter",
        "reg_number": "SBX-ALU-001",
        "base_output": 350_000.0,
        "actual_output": 350_000.0,
        "baseline_gei": 12.800,
        "target_gei": 12.200,
        "min_gei": 12.150,
        "mode_gei": 12.450,
        "max_gei": 12.800,
        "plant2_name": "RE-Backed Downstream Rolling Unit (Surplus Demo)",
        "plant2_reg": "SBX-ALU-002",
        "plant2_output": 150_000.0,
        "plant2_baseline_gei": 1.450,
        "plant2_target_gei": 1.380,
        "plant2_min_gei": 1.310,
        "plant2_mode_gei": 1.340,
        "plant2_max_gei": 1.375,
    },
    "[Sandbox] Pulp & Paper (Integrated)": {
        "sector": "Pulp & Paper",
        "default_year": 2026,
        "plant_name": "Representative Integrated Pulp & Paper Mill",
        "reg_number": "SBX-PAP-001",
        "base_output": 250_000.0,
        "actual_output": 250_000.0,
        "baseline_gei": 1.150,
        "target_gei": 1.060,
        "min_gei": 1.055,
        "mode_gei": 1.095,
        "max_gei": 1.150,
        "plant2_name": "Biomass Co-Gen Packaging Unit (Surplus Demo)",
        "plant2_reg": "SBX-PAP-002",
        "plant2_output": 120_000.0,
        "plant2_baseline_gei": 0.880,
        "plant2_target_gei": 0.820,
        "plant2_min_gei": 0.775,
        "plant2_mode_gei": 0.795,
        "plant2_max_gei": 0.818,
    },
    "[Sandbox] Chlor-Alkali": {
        "sector": "Chlor-Alkali",
        "default_year": 2026,
        "plant_name": "Representative Caustic Soda / Chlor-Alkali Unit",
        "reg_number": "SBX-CNA-001",
        "base_output": 200_000.0,
        "actual_output": 200_000.0,
        "baseline_gei": 1.650,
        "target_gei": 1.540,
        "min_gei": 1.535,
        "mode_gei": 1.585,
        "max_gei": 1.650,
        "plant2_name": "Zero-Gap Membrane Electrolyzer Unit (Surplus Demo)",
        "plant2_reg": "SBX-CNA-002",
        "plant2_output": 100_000.0,
        "plant2_baseline_gei": 1.320,
        "plant2_target_gei": 1.250,
        "plant2_min_gei": 1.190,
        "plant2_mode_gei": 1.215,
        "plant2_max_gei": 1.245,
    },
}

# National sector baseline emissions (MtCO2e) for MACC % share scaling
SANDBOX_SECTOR_EMISSIONS_MTCO2: Dict[str, float] = {
    "Steel": 358.6,              # MoEFCC June 2026 Draft Iron & Steel notification (255 units)
    "Petroleum Refining": 65.0,  # Indian refinery sector aggregate
    "Petrochemicals": 42.0,      # Indian crackers & petrochem complex aggregate
    "Textiles": 18.0,            # Organized integrated textiles aggregate
    "Fertiliser": 52.0,          # Ammonia / urea complex aggregate
}


def _make_macc_df(sector: str, levers: List[tuple]) -> pd.DataFrame:
    rows = []
    cum = 0.0
    for lever, cat, inr, mt in levers:
        cum += mt
        rows.append({
            "Sector": sector,
            "Lever": lever,
            "Category": cat,
            "Cost_USD_tCO2": round(inr / 85.0, 2),
            "Cost_INR_tCO2": float(inr),
            "Annual_Abatement_MtCO2": float(mt),
            "Cumulative_MtCO2": round(cum, 3),
        })
    return pd.DataFrame(rows)


SANDBOX_SECTOR_MACC: Dict[str, pd.DataFrame] = {
    "Steel": _make_macc_df("Steel", [
        ("Top-Gas Pressure Recovery Turbine (TRT)", "Waste Energy Recovery", 520.0, 7.2),
        ("Sinter & BF Waste Heat Recovery (WHR)", "Thermal Efficiency", 740.0, 9.5),
        ("Coke Dry Quenching (CDQ)", "Process Heat Recovery", 920.0, 8.6),
        ("Scrap Charge % Optimization (BOF/EAF)", "Circular Feedstock", 1180.0, 12.4),
        ("Round-the-Clock Renewable Power PPA", "Clean Electricity", 1450.0, 14.0),
        ("Green Hydrogen DRI Blending Pilot", "Deep Decarbonisation", 4200.0, 18.0),
    ]),
    "Petroleum Refining": _make_macc_df("Petroleum Refining", [
        ("Flare Gas Recovery & Steam Trap Optimization", "Process Recovery", 480.0, 1.8),
        ("Fired Heater & Furnace Air Pre-Heating", "Thermal Efficiency", 790.0, 2.4),
        ("Captive Solar / Wind Open-Access PPA", "Clean Electricity", 1120.0, 2.1),
        ("Green Hydrogen Hydrotreating Blending", "Deep Decarbonisation", 3800.0, 3.5),
    ]),
    "Petrochemicals": _make_macc_df("Petrochemicals", [
        ("Steam Trap & Back-Pressure Turbine Retrofit", "Steam & Power", 550.0, 1.1),
        ("Cracker Furnace Pinch Heat Integration", "Thermal Efficiency", 860.0, 1.6),
        ("Captive Renewable Electricity Substitution", "Clean Electricity", 1150.0, 1.4),
        ("Bio-Naphtha / Recycled Feedstock Pilot", "Feedstock Switch", 3600.0, 2.2),
    ]),
    "Textiles": _make_macc_df("Textiles", [
        ("Dyeing & Finishing Waste Heat Recovery", "Thermal Recovery", 490.0, 0.55),
        ("Agro-Biomass Boiler Fuel Switching", "Fuel Switching", 720.0, 0.90),
        ("Rooftop & Open-Access Solar PPA", "Clean Electricity", 980.0, 0.85),
        ("Low-Liquor-Ratio Process Electrification", "Process Upgrade", 1850.0, 0.60),
    ]),
    "Fertiliser": _make_macc_df("Fertiliser", [
        ("Primary Reformer Flue-Gas Heat Recovery", "Thermal Efficiency", 580.0, 1.4),
        ("CO2 Recovery for Urea Synthesis Integration", "Process Carbon Capture", 890.0, 1.9),
        ("Captive Renewable Power Substitution", "Clean Electricity", 1180.0, 1.3),
        ("Green Ammonia Synthesis Pilot", "Deep Decarbonisation", 4500.0, 2.8),
    ]),
}


def is_sandbox_company(comp_name: Optional[str]) -> bool:
    return bool(comp_name and str(comp_name).strip().startswith(SANDBOX_PREFIX))


def get_sandbox_dropdown_options() -> List[str]:
    return list(SANDBOX_ARCHETYPES.keys())


def build_sandbox_plants_df(comp_name: str, include_second_plant: bool = False) -> pd.DataFrame:
    """Return a clean 1-plant (or 2-plant no-netting demo) DataFrame for the chosen Sandbox archetype."""
    cfg = SANDBOX_ARCHETYPES.get(comp_name)
    if not cfg:
        return pd.DataFrame()
    rows = [{
        "Company": comp_name,
        "S_No": 1,
        "Plant": cfg["plant_name"],
        "Reg_Number": cfg["reg_number"],
        "Baseline_GEI": float(cfg["baseline_gei"]),
        "Target_GEI": float(cfg["target_gei"]),
        "Base_Production": float(cfg["base_output"]),
        "Actual_Production": float(cfg["actual_output"]),
        "Min_GEI": float(cfg["min_gei"]),
        "Mode_GEI": float(cfg["mode_gei"]),
        "Max_GEI": float(cfg["max_gei"]),
        "Sector": cfg["sector"],
    }]
    if include_second_plant and "plant2_name" in cfg:
        rows.append({
            "Company": comp_name,
            "S_No": 2,
            "Plant": cfg["plant2_name"],
            "Reg_Number": cfg["plant2_reg"],
            "Baseline_GEI": float(cfg["plant2_baseline_gei"]),
            "Target_GEI": float(cfg["plant2_target_gei"]),
            "Base_Production": float(cfg["plant2_output"]),
            "Actual_Production": float(cfg["plant2_output"]),
            "Min_GEI": float(cfg["plant2_min_gei"]),
            "Mode_GEI": float(cfg["plant2_mode_gei"]),
            "Max_GEI": float(cfg["plant2_max_gei"]),
            "Sector": cfg["sector"],
        })
    return pd.DataFrame(rows)
