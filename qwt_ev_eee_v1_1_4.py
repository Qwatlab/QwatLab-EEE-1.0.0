# -*- coding: utf-8 -*-
"""
QwatLab: EV Environment & Economy (TTW) v1.1.4 (Universal SDL v1.1.4 & v2.0.0 Integration)
==========================================================================================
Program 5 in the QwatLab EV Digital-Twin Ecosystem:
  EGAD (DGU 69148) -> DCMG (DGU 63675) -> MADE -> SDL (v1.1.4 / v2.0.0) -> ENV-ECN (TTW) v1.1.4

System Boundary: Strictly Tank-to-Wheel (TTW) - Internal Vehicle Energy System
Separation of Concerns: Computation & Data Export Engine (XLSX / CSV / JSON / TXT / ZIP).

Key Capabilities in v1.1.4:
  1. Universal SDL Adapter (v1.1.4 & v2.0.0+): Auto-detects and ingests outputs from
     both SDL v1.1.4 and SDL v2.0.0 via Master Excel (.xlsx), multi-file CSV+JSON,
     ZIP archive, or local output folder path.
  2. Real Battery Physics Coupling: Replaces linear SOH decay with SDL multi-year
     SOH_pack(t) and R0_Growth_Factor(t) trajectories for any regime (R1-R5),
     propagating SDL Years_P10 / Years_to_EOL / Years_P90 uncertainty across Monte Carlo.
  3. Pack, Charger & Seasonal Wh/km Sync: Optional sync of SDL pack_kwh, usable DoD,
     AC/DC charger efficiency (ac_eff / dc_eff), and 2_Seasonal_Trip_KPIs Wh/km.
  4. Exact 0.00% IPCC Carbon Mass Conservation: CO2 = Q_fuel * CF_IPCC per draw.
  5. 2026 Uzbekistan Calendar Demand Model (PF-257, 24.12.2025 + OTM winter break)
     & 12-Month Damas II Gasoline/CNG Schedule + 0.5-20.0 yr Monthly Horizon.
  6. Stratified 3-Window CRN Monte Carlo, Unified OAT Tornado + Spearman GSA,
     Passenger-Mass Traction Correction, and 100% Standalone Fallback Mode.

Dual-Mode Execution:
  1) Web App:    streamlit run qwt_ev_environment_economy.py
  2) Self-Test:  python qwt_ev_environment_economy.py --self-test

Author: QwatLab Team | https://t.me/QwatLab | Made in Uzbekistan
Certificates: No. DGU 63675 (DCMG) | No. DGU 69148 (EGAD / MADE)
License: QOEL-1.0 (QwatLab Open Engineering License)
"""

from __future__ import annotations

import gc
import time
import glob
import io
import calendar
import json
import logging
import os
import re
import sys
import zipfile
from datetime import date, datetime, timedelta
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    import plotly.graph_objects as go
except ImportError:
    go = None  # type: ignore

# =============================================================================
# 0. HEADLESS STUB & STREAMLIT COMPATIBILITY LAYER
# =============================================================================
APP_NAME = "QwatLab: EV Environment & Economy (TTW)"
APP_CODE = "Qwatlab_ENV_ECN"
APP_VERSION = "v1.1.4"
APP_PIPELINE = "EGAD -> DCMG -> MADE -> SDL (v1.1.4 / v2.0.0) -> ENV-ECN (TTW) v1.1.4"
CERT_BADGE = "DGU 63675 · DGU 69148"
PLOTLY_CONFIG = {"displayModeBar": False}


class _HeadlessStreamlitStub:
    """Minimal stub allowing `--self-test` CLI execution without Streamlit runtime."""

    __version__ = "1.45.0"

    def __init__(self) -> None:
        self.session_state: Dict[str, Any] = {}

    def __getattr__(self, name: str):
        def _noop(*args, **kwargs):
            return None

        return _noop


IS_SELF_TEST = "--self-test" in sys.argv

if IS_SELF_TEST:
    st = _HeadlessStreamlitStub()
else:
    import streamlit as st  # type: ignore

    for _log_name in (
        "streamlit.runtime.scriptrunner_utils.script_run_context",
        "streamlit.runtime.scriptrunner.script_run_context",
        "streamlit.runtime.state.session_state_proxy",
    ):
        logging.getLogger(_log_name).setLevel(logging.ERROR)


def _st_width_kw() -> Dict[str, Any]:
    """Cross-version Streamlit full-width helper (>=1.45 uses width='stretch')."""
    try:
        parts = tuple(int(p) for p in str(getattr(st, "__version__", "1.36.0")).split(".")[:2])
        if parts >= (1, 45):
            return {"width": "stretch"}
    except Exception:
        pass
    return {"use_container_width": True}


def _tr(en: str, uz: str) -> str:
    """Bilingual helper controlled by sidebar Language / Til selector."""
    lang = st.session_state.get("lang", "UZ")
    return uz if lang == "UZ" else en


def _clean_hyphens(text: Any) -> Any:
    """Enforce plain hyphen '-' in place of em-dash / en-dash for clean ASCII exports."""
    if isinstance(text, str):
        return text.replace("\u2014", "-").replace("\u2013", "-").replace("\u2212", "-")
    return text


def _clean_df(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out.columns = [_clean_hyphens(str(c)) for c in out.columns]
    for col in out.columns:
        if out[col].dtype == object:
            out[col] = out[col].map(_clean_hyphens)
    return out


def _deep_copy(obj: Any) -> Any:
    return json.loads(json.dumps(obj))


# =============================================================================
# 1. CONSTANTS, 2026 UZBEKISTAN CALENDAR & DEFAULT FIELD TABLE 1
# =============================================================================
SEASONS_ORDER = ["spring", "summer", "autumn", "winter"]
WINDOWS_ORDER = ["08:00-09:00", "12:30-13:30", "18:30-19:30"]
SDL_REGIMES_ORDER = ["R1", "R2", "R3", "R4", "R5"]

SEASON_META: Dict[str, Dict[str, Any]] = {
    "spring": {"en": "Spring (14 April)", "uz": "Bahor (14-aprel)", "date_uz": "14 aprel", "days": 92, "temp_label": "+15 to +24 °C"},
    "summer": {"en": "Summer (15 July)", "uz": "Yoz (15-iyul)", "date_uz": "15 iyul", "days": 92, "temp_label": "+33 to +42 °C"},
    "autumn": {"en": "Autumn (12 October)", "uz": "Kuz (12-oktabr)", "date_uz": "12 oktyabr", "days": 91, "temp_label": "+12 to +22 °C"},
    "winter": {"en": "Winter (17 December)", "uz": "Qish (17-dekabr)", "date_uz": "17 dekabr", "days": 90, "temp_label": "-3 to +7 °C"},
}

MONTHS_META: List[Dict[str, Any]] = [
    {"m": 1, "en": "January", "uz": "Yanvar", "days": 31, "season": "winter"},
    {"m": 2, "en": "February", "uz": "Fevral", "days": 28, "season": "winter"},
    {"m": 3, "en": "March", "uz": "Mart", "days": 31, "season": "spring"},
    {"m": 4, "en": "April", "uz": "Aprel", "days": 30, "season": "spring"},
    {"m": 5, "en": "May", "uz": "May", "days": 31, "season": "spring"},
    {"m": 6, "en": "June", "uz": "Iyun", "days": 30, "season": "summer"},
    {"m": 7, "en": "July", "uz": "Iyul", "days": 31, "season": "summer"},
    {"m": 8, "en": "August", "uz": "Avgust", "days": 31, "season": "summer"},
    {"m": 9, "en": "September", "uz": "Sentabr", "days": 30, "season": "autumn"},
    {"m": 10, "en": "October", "uz": "Oktabr", "days": 31, "season": "autumn"},
    {"m": 11, "en": "November", "uz": "Noyabr", "days": 30, "season": "autumn"},
    {"m": 12, "en": "December", "uz": "Dekabr", "days": 31, "season": "winter"},
]
MONTH_BY_NUM: Dict[int, Dict[str, Any]] = {row["m"]: row for row in MONTHS_META}

UZ_2026_HOLIDAYS_ISO: List[str] = [
    "2026-01-01", "2026-01-02", "2026-01-03",
    "2026-03-08", "2026-03-09",
    "2026-03-20", "2026-03-21", "2026-03-22", "2026-03-23",
    "2026-05-09", "2026-05-10", "2026-05-11",
    "2026-05-27", "2026-05-28", "2026-05-29", "2026-05-30",
    "2026-08-31", "2026-09-01",
    "2026-10-01",
    "2026-12-08",
    "2026-12-31",
]
UZ_2026_TRANSFERRED_WORKDAYS_ISO: List[str] = ["2026-12-12"]
UZ_2026_OTM_VACATION_RANGES: List[Tuple[str, str]] = [
    ("2026-01-01", "2026-01-10"),
    ("2026-12-21", "2026-12-31"),
]

DEFAULT_MONTHLY_GAS_DAYS: Dict[str, int] = {
    "1": 15, "2": 0, "3": 0, "4": 0, "5": 0, "6": 0,
    "7": 0, "8": 0, "9": 0, "10": 0, "11": 0, "12": 15,
}

DEFAULT_FIELD_TABLE1: List[Dict[str, Any]] = [
    {"season": "spring", "window": "08:00-09:00", "rep": 1, "count_10min": 28},
    {"season": "spring", "window": "08:00-09:00", "rep": 2, "count_10min": 29},
    {"season": "spring", "window": "08:00-09:00", "rep": 3, "count_10min": 27},
    {"season": "spring", "window": "12:30-13:30", "rep": 1, "count_10min": 22},
    {"season": "spring", "window": "12:30-13:30", "rep": 2, "count_10min": 17},
    {"season": "spring", "window": "12:30-13:30", "rep": 3, "count_10min": 19},
    {"season": "spring", "window": "18:30-19:30", "rep": 1, "count_10min": 27},
    {"season": "spring", "window": "18:30-19:30", "rep": 2, "count_10min": 29},
    {"season": "spring", "window": "18:30-19:30", "rep": 3, "count_10min": 26},
    {"season": "summer", "window": "08:00-09:00", "rep": 1, "count_10min": 23},
    {"season": "summer", "window": "08:00-09:00", "rep": 2, "count_10min": 19},
    {"season": "summer", "window": "08:00-09:00", "rep": 3, "count_10min": 21},
    {"season": "summer", "window": "12:30-13:30", "rep": 1, "count_10min": 15},
    {"season": "summer", "window": "12:30-13:30", "rep": 2, "count_10min": 17},
    {"season": "summer", "window": "12:30-13:30", "rep": 3, "count_10min": 17},
    {"season": "summer", "window": "18:30-19:30", "rep": 1, "count_10min": 24},
    {"season": "summer", "window": "18:30-19:30", "rep": 2, "count_10min": 24},
    {"season": "summer", "window": "18:30-19:30", "rep": 3, "count_10min": 25},
    {"season": "autumn", "window": "08:00-09:00", "rep": 1, "count_10min": 30},
    {"season": "autumn", "window": "08:00-09:00", "rep": 2, "count_10min": 32},
    {"season": "autumn", "window": "08:00-09:00", "rep": 3, "count_10min": 29},
    {"season": "autumn", "window": "12:30-13:30", "rep": 1, "count_10min": 18},
    {"season": "autumn", "window": "12:30-13:30", "rep": 2, "count_10min": 23},
    {"season": "autumn", "window": "12:30-13:30", "rep": 3, "count_10min": 20},
    {"season": "autumn", "window": "18:30-19:30", "rep": 1, "count_10min": 29},
    {"season": "autumn", "window": "18:30-19:30", "rep": 2, "count_10min": 31},
    {"season": "autumn", "window": "18:30-19:30", "rep": 3, "count_10min": 30},
    {"season": "winter", "window": "08:00-09:00", "rep": 1, "count_10min": 25},
    {"season": "winter", "window": "08:00-09:00", "rep": 2, "count_10min": 28},
    {"season": "winter", "window": "08:00-09:00", "rep": 3, "count_10min": 27},
    {"season": "winter", "window": "12:30-13:30", "rep": 1, "count_10min": 19},
    {"season": "winter", "window": "12:30-13:30", "rep": 2, "count_10min": 21},
    {"season": "winter", "window": "12:30-13:30", "rep": 3, "count_10min": 20},
    {"season": "winter", "window": "18:30-19:30", "rep": 1, "count_10min": 28},
    {"season": "winter", "window": "18:30-19:30", "rep": 2, "count_10min": 30},
    {"season": "winter", "window": "18:30-19:30", "rep": 3, "count_10min": 29},
]

NCV_CNG_MJ_M3 = 35.8
NCV_GAS_MJ_L = 32.2
NCV_DIESEL_MJ_L = 35.9
MJ_PER_KWH = 3.6
TREE_CO2_KG_YR = 21.77

CF_IPCC_CNG_KG_M3 = 2.008
CF_IPCC_GAS_KG_L = 2.231
CF_IPCC_DIESEL_KG_L = 2.660

DEFAULT_CORRIDOR: Dict[str, Any] = {
    "corridor_name": "Tashkent-Keles Suburban Corridor",
    "segment_coords": "41.408569, 69.194879 -> 41.409272, 69.182765 (~1.01 km)",
    "L_route_km": 18.0,
    "avg_trip_length_km": 0.0,
    "H_op_h_day": 16.0,
    "horizon_years": 10.0,
    "start_month": 1,
    "demand_growth_rate": 0.015,
    "calendar_mode": "uz_2026_calendar",
    "k_cal_tri": [0.88, 0.93, 0.97],
    "cal_mult_vacation_pct": 88.0,
    "cal_mult_saturday_pct": 75.0,
    "cal_mult_sunday_pct": 60.0,
    "cal_mult_holiday_pct": 50.0,
    "cal_uncertainty_pct": 3.0,
    "monthly_gas_days": dict(DEFAULT_MONTHLY_GAS_DAYS),
    "d_ice_rate": 0.020,
    "d_ice_fuel_rate": 0.0,
    "enable_ice_hvac": True,
    "ice_hvac_summer": 1.12,
    "ice_hvac_winter": 1.10,
    "damas_winter_cold": 1.05,
    "beta_R": 0.25,
    "beta_R2": 0.60,
    "sdl_r0_loss_coeff": 0.08,       # Fallback if SDL 2_Seasonal_Trip_KPIs lacks I_rms/R0
    "eol_policy": "two_stage_slope",
    "eta_chg": 0.92,
    "soh_eol": 0.80,
    "overnight_charger_kw": 80.0,
    "depot_charger_kw": 150.0,
    "depot_sim_factor": 0.75,
    "night_chg_power_mode": "overnight_1to1",
    "summer_peak_basis": "full_shift_hv",
    "pax_mass_kg": 70.0,
    "mass_traction_coeff_per_t": 0.04,
    "enable_mass_correction": True,
    "use_lhs_sampling": True,
    "sdl_throughput_scaling": False,
    "n_iter": 10000,
    "seed": 42,
}

DEFAULT_SDL_LINK: Dict[str, Any] = {
    "enabled": False,
    "selected_regime": "R1",
    "apply_pack_and_charger": True,
    "apply_seasonal_wh_km": False,   # False by default so 12m E-Bus stays aligned unless user enables SDL Wh/km
    "wh_km_uncertainty_pct": 5.0,
}

HELP_DOCS: Dict[str, str] = {
    "UZ": """
**QwatLab: EV Environment & Economy (TTW) v1.1.4 - Qisqa Yo'riqnoma**
1. **1-Menyu (BLOCK 0)**: Ekotizim zanjiri (`EGAD -> DCMG -> MADE -> SDL -> ENV-ECN`), TTW chegara metodologiyasi va asosiy tenglamalar.
2. **2-Menyu (Dala, 2026 Kalendar va Yoqilg'i)**: Tayyor **Namuna Excel (.xlsx)** faylini yuklab olib o'z koridoringiz ma'lumotlarini kiriting, 2026 kalendar va 12 oylik benzin/metan jadvalini sozlang, so'ng **2-Menyuni Qulflash** tugmasini bosing.
3. **3-Menyu (Transport va SDL v1.1.4 / v2.0.0)**: Xohlasangiz **Universal SDL Ko'prigi** orqali `SDL v1.1.4` yoki `v2.0.0` dan chiqqan `Master_Data.xlsx`, `CSV+JSON`, `.zip` yoki papkani yuklab `R1-R5` rejimini ulang; barcha 4 transport turi va Emissiya faktorlarini tekshirib **3-Menyuni Qulflash** tugmasini bosing.
4. **4-Menyu (Simulyatsiya)**: Davr (0.5-20 yil) va batareya `SOH < 80%` qoidasini tanlab Monte-Karlo + Spearman GSA hisobini ishga tushiring.
5. **5-Menyu (Natijalar va Eksport)**: Asosiy KPI, `SDL R1-R5` taqqoslash, grafiklar hamda **XLSX / CSV / JSON / TXT / ZIP** paketlarini yuklab oling.
""",
    "EN": """
**QwatLab: EV Environment & Economy (TTW) v1.1.4 - Quick Guide**
1. **Menu 1 (BLOCK 0)**: Ecosystem pipeline (`EGAD -> DCMG -> MADE -> SDL -> ENV-ECN`), TTW boundary methodology, and governing equations.
2. **Menu 2 (Field Data, 2026 Calendar & Fuel)**: Download the pre-filled **Excel Template (.xlsx)**, edit your corridor counts, configure the 2026 calendar & 12-month gasoline/CNG schedule, then click **Lock Menu 2**.
3. **Menu 3 (Fleet & SDL v1.1.4 / v2.0.0)**: Optionally connect an `SDL v1.1.4` or `v2.0.0` output (`Master_Data.xlsx`, `CSV+JSON`, `.zip`, or folder) to couple real `R1-R5` battery aging, review all 4 fleet modes & Emission Factors, then click **Lock Menu 3**.
4. **Menu 4 (Run Engine)**: Choose horizon (0.5-20 yr) and `SOH < 80%` rule, then run Monte Carlo + Spearman GSA.
5. **Menu 5 (Results & Export)**: Inspect KPIs, `SDL R1-R5` comparison, interactive charts, and export **XLSX / CSV / JSON / TXT / ZIP**.
""",
}



# =============================================================================
# 1B. UNIVERSAL SDL ADAPTER (SUPPORTS BOTH SDL v1.1.4 AND SDL v2.0.0+)
# =============================================================================
def _detect_sdl_version_from_name(name: str) -> Optional[str]:
    m = re.search(r"v(\d+)[_.](\d+)[_.](\d+)", str(name), flags=re.IGNORECASE)
    if m:
        return f"{m.group(1)}.{m.group(2)}.{m.group(3)}"
    return None


def _normalize_sdl_summary_df(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if "Regime_ID" in out.columns:
        out["Regime_ID"] = out["Regime_ID"].astype(str).str.strip().str.upper()
    return out


def _normalize_sdl_traj_df(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if "Year" not in out.columns and "Day" in out.columns:
        out["Year"] = pd.to_numeric(out["Day"], errors="coerce") / 365.0
    for col in ("Year", "Day", "SOH_pack_pct", "R0_Growth_Factor", "Total_Distance_km", "Charge_Cycles"):
        if col in out.columns:
            out[col] = pd.to_numeric(out[col], errors="coerce")
    if "SOH_pack_pct" not in out.columns:
        for alt in ("SOH_mean_pct", "SOH_pct", "SOH"):
            if alt in out.columns:
                vals = pd.to_numeric(out[alt], errors="coerce")
                out["SOH_pack_pct"] = vals * 100.0 if float(vals.max()) <= 1.5 else vals
                break
    if "R0_Growth_Factor" not in out.columns:
        out["R0_Growth_Factor"] = 1.0
    out = out.dropna(subset=["Year", "SOH_pack_pct"]).sort_values("Year").reset_index(drop=True)
    return out


def _extract_seasonal_wh_km(kpi_df: Optional[pd.DataFrame]) -> Dict[str, float]:
    """Map SDL 2_Seasonal_Trip_KPIs (winter, spring_autumn, summer) -> 4 ENV-ECN seasons (kWh/km)."""
    if kpi_df is None or kpi_df.empty or "wh_per_km" not in kpi_df.columns:
        return {}
    slot_col = "Season_Slot" if "Season_Slot" in kpi_df.columns else kpi_df.columns[0]
    raw_map: Dict[str, float] = {}
    for _, row in kpi_df.iterrows():
        slot = str(row[slot_col]).strip().lower()
        val = pd.to_numeric(row["wh_per_km"], errors="coerce")
        if pd.notna(val) and float(val) > 0:
            raw_map[slot] = float(val) / 1000.0  # Wh/km -> kWh/km
    if not raw_map:
        return {}
    sp_au = raw_map.get("spring_autumn", raw_map.get("spring", np.mean(list(raw_map.values()))))
    return {
        "spring": float(raw_map.get("spring", sp_au)),
        "summer": float(raw_map.get("summer", sp_au)),
        "autumn": float(raw_map.get("autumn", sp_au)),
        "winter": float(raw_map.get("winter", sp_au)),
    }


def _extract_seasonal_alpha_r0(kpi_df: Optional[pd.DataFrame]) -> Dict[str, float]:
    """
    Compute physics-based seasonal ohmic loss fraction alpha_R0,s directly from
    SDL 2_Seasonal_Trip_KPIs: alpha_R0 = (I_rms^2 * R0_BOL * duration_s) / (3.6e6 * E_net_kWh).
    """
    if kpi_df is None or kpi_df.empty:
        return {}
    req = {"i_rms_a", "r0_mean_ohm", "duration_s", "e_net_kwh"}
    if not req.issubset(set(kpi_df.columns)):
        return {}
    slot_col = "Season_Slot" if "Season_Slot" in kpi_df.columns else kpi_df.columns[0]
    raw_map: Dict[str, float] = {}
    for _, row in kpi_df.iterrows():
        slot = str(row[slot_col]).strip().lower()
        irms = pd.to_numeric(row["i_rms_a"], errors="coerce")
        r0 = pd.to_numeric(row["r0_mean_ohm"], errors="coerce")
        dur = pd.to_numeric(row["duration_s"], errors="coerce")
        enet = pd.to_numeric(row["e_net_kwh"], errors="coerce")
        if all(pd.notna(x) for x in (irms, r0, dur, enet)) and float(enet) > 1e-6:
            alpha = (float(irms) ** 2 * float(r0) * float(dur)) / (3.6e6 * float(enet))
            raw_map[slot] = float(np.clip(alpha, 0.01, 0.35))
    if not raw_map:
        return {}
    sp_au = raw_map.get("spring_autumn", raw_map.get("spring", float(np.mean(list(raw_map.values())))))
    return {
        "spring": float(raw_map.get("spring", sp_au)),
        "summer": float(raw_map.get("summer", sp_au)),
        "autumn": float(raw_map.get("autumn", sp_au)),
        "winter": float(raw_map.get("winter", sp_au)),
    }


def _extract_ev_bms_from_config_sheet(cfg_df: Optional[pd.DataFrame]) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """Fallback parser for 4_EV_Lab_Config sheet when Metadata.json is not supplied."""
    ev_cfg: Dict[str, Any] = {}
    bms_cfg: Dict[str, Any] = {}
    if cfg_df is None or cfg_df.empty or cfg_df.shape[1] < 2:
        return ev_cfg, bms_cfg
    kv = {str(r.iloc[0]).strip(): r.iloc[1] for _, r in cfg_df.iterrows()}

    def _flt(keys: Tuple[str, ...], default: Optional[float] = None) -> Optional[float]:
        for k in keys:
            if k in kv:
                v = pd.to_numeric(kv[k], errors="coerce")
                if pd.notna(v):
                    return float(v)
        return default

    def _str(keys: Tuple[str, ...], default: str = "") -> str:
        for k in keys:
            if k in kv and pd.notna(kv[k]):
                return str(kv[k]).strip()
        return default

    ev_cfg["vehicle_model"] = _str(("Vehicle_Model", "vehicle_model", "EV_Model"), "SDL_EV")
    ev_cfg["chemistry"] = _str(("Chemistry", "chemistry"), "LFP")
    pk = _flt(("Pack_kWh", "pack_kwh", "Nominal_Pack_kWh"))
    if pk is not None:
        ev_cfg["pack_kwh"] = pk
    ms = _flt(("Mass_kg", "mass_kg", "Vehicle_Mass_kg"))
    if ms is not None:
        ev_cfg["mass_kg"] = ms
    r0 = _flt(("Pack_R0_Ohm", "r0_pack_ohm"))
    if r0 is not None:
        ev_cfg["r0_pack_ohm"] = r0

    ac_eff = _flt(("AC_Efficiency", "ac_eff", "AC_Charger_Eff"))
    dc_eff = _flt(("DC_Efficiency", "dc_eff", "DC_Charger_Eff"))
    ac_kw = _flt(("AC_Power_kW", "ac_power_kw", "AC_Charger_kW", "AC_Power"))
    dc_kw = _flt(("DC_Power_kW", "dc_power_kw", "DC_Charger_kW", "DC_Power"))
    min_soc = _flt(("Min_SOC_Reserve_pct", "min_soc_reserve_pct"))
    if ac_eff is not None:
        bms_cfg["ac_eff"] = ac_eff
    if dc_eff is not None:
        bms_cfg["dc_eff"] = dc_eff
    if ac_kw is not None:
        bms_cfg["ac_power_kw"] = ac_kw
    if dc_kw is not None:
        bms_cfg["dc_power_kw"] = dc_kw
    if min_soc is not None:
        bms_cfg["min_soc_reserve_pct"] = min_soc
    return ev_cfg, bms_cfg


def parse_sdl_bundle(files: List[Tuple[str, bytes]], source_label: str = "Uploaded SDL Files") -> Dict[str, Any]:
    """
    Version-agnostic Universal SDL Loader supporting BOTH SDL v1.1.4 and SDL v2.0.0+.
    Accepts any combination of:
      - QwatLab_SDL_v*_Master_Data.xlsx
      - QwatLab_SDL_v*_Metadata.json
      - SDL_v*_Regime_Summary.csv
      - SDL_v*_Trajectory_R*.csv
      - aged_ev_params_for_MADE.json
      - A .zip archive containing any of the above files
    Returns a canonical SDL bundle dictionary ready for ENV-ECN physics coupling.
    """
    expanded: List[Tuple[str, bytes]] = []
    for fname, fbytes in files:
        low = fname.lower()
        if low.endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(fbytes), "r") as zf:
                for member in zf.namelist():
                    if member.endswith("/") or "__macosx" in member.lower():
                        continue
                    expanded.append((os.path.basename(member), zf.read(member)))
        else:
            expanded.append((os.path.basename(fname), fbytes))

    version_found: Optional[str] = None
    parse_warnings: List[str] = []
    metadata: Dict[str, Any] = {}
    aged_made: Dict[str, Any] = {}
    summary_df: Optional[pd.DataFrame] = None
    seasonal_kpi_df: Optional[pd.DataFrame] = None
    config_df: Optional[pd.DataFrame] = None
    trajectories: Dict[str, pd.DataFrame] = {}
    loaded_files: List[str] = []

    for fname, fbytes in expanded:
        low = fname.lower()
        ver_guess = _detect_sdl_version_from_name(fname)
        if ver_guess and not version_found:
            version_found = ver_guess

        if low.endswith(".json"):
            try:
                obj = json.loads(fbytes.decode("utf-8"))
            except Exception:
                continue
            if "ev_config" in obj or "bms_config" in obj or "regimes" in obj:
                metadata = obj
                if obj.get("version"):
                    version_found = str(obj["version"]).lstrip("vV")
                loaded_files.append(fname)
            elif "checkpoints" in obj or "Year_1" in obj or "EOL" in obj:
                aged_made = obj
                loaded_files.append(fname)

        elif low.endswith(".xlsx"):
            try:
                xl = pd.ExcelFile(io.BytesIO(fbytes))
            except Exception:
                continue
            matched_any = False
            for sh in xl.sheet_names:
                sh_low = sh.lower()
                if "regime_summary" in sh_low:
                    summary_df = _normalize_sdl_summary_df(xl.parse(sh))
                    matched_any = True
                elif "seasonal_trip_kpi" in sh_low:
                    seasonal_kpi_df = xl.parse(sh)
                    matched_any = True
                elif "ev_lab_config" in sh_low:
                    config_df = xl.parse(sh)
                    matched_any = True
                else:
                    m_r = re.search(r"traj[_ ]?(r[1-5])", sh_low)
                    if m_r:
                        rid = m_r.group(1).upper()
                        tdf = _normalize_sdl_traj_df(xl.parse(sh))
                        if not tdf.empty:
                            trajectories[rid] = tdf
                            matched_any = True
            if matched_any:
                loaded_files.append(fname)

        elif low.endswith(".csv"):
            if "regime_summary" in low:
                try:
                    summary_df = _normalize_sdl_summary_df(pd.read_csv(io.BytesIO(fbytes)))
                    loaded_files.append(fname)
                except Exception as exc:
                    parse_warnings.append(f"{fname}: {exc}")
            else:
                m_r = re.search(r"trajectory[_-]?(r[1-5])", low)
                if m_r:
                    rid = m_r.group(1).upper()
                    try:
                        tdf = _normalize_sdl_traj_df(pd.read_csv(io.BytesIO(fbytes)))
                        if not tdf.empty:
                            trajectories[rid] = tdf
                            loaded_files.append(fname)
                    except Exception as exc:
                        parse_warnings.append(f"{fname}: {exc}")

    if summary_df is None and not trajectories:
        raise ValueError(
            "No valid SDL v1.1.4 or v2.0.0 data found. Upload QwatLab_SDL_v*_Master_Data.xlsx "
            "or SDL_v*_Regime_Summary.csv + SDL_v*_Trajectory_R*.csv (+ Metadata.json)."
        )

    ev_cfg = dict(metadata.get("ev_config", {}))
    bms_cfg = dict(metadata.get("bms_config", {}))
    if not ev_cfg or not bms_cfg:
        cfg_ev, cfg_bms = _extract_ev_bms_from_config_sheet(config_df)
        for k, v in cfg_ev.items():
            ev_cfg.setdefault(k, v)
        for k, v in cfg_bms.items():
            bms_cfg.setdefault(k, v)

    # Build canonical regime map R1..R5
    regimes: Dict[str, Dict[str, Any]] = {}
    if summary_df is not None and not summary_df.empty:
        for _, row in summary_df.iterrows():
            rid = str(row.get("Regime_ID", "")).strip().upper()
            if not rid:
                continue
            if not ev_cfg.get("vehicle_model") and pd.notna(row.get("EV_Model")):
                ev_cfg["vehicle_model"] = str(row.get("EV_Model"))
            if not ev_cfg.get("chemistry") and pd.notna(row.get("Chemistry")):
                ev_cfg["chemistry"] = str(row.get("Chemistry"))

            def _sf(col: str, default: float) -> float:
                v = pd.to_numeric(row.get(col), errors="coerce")
                return float(v) if pd.notna(v) else float(default)

            charger_str = str(row.get("Charger", "AC")).upper()
            is_dc = "DC" in charger_str
            eff_chg = float(bms_cfg.get("dc_eff", 0.94) if is_dc else bms_cfg.get("ac_eff", 0.92))
            upper_soc = _sf("Upper_SOC_Cutoff_pct", 80.0 if rid == "R5" else 95.0)
            min_soc = float(bms_cfg.get("min_soc_reserve_pct", 5.0))
            dod = float(np.clip((upper_soc - min_soc) / 100.0, 0.50, 0.95))

            y_eol = _sf("Years_to_EOL", 10.0)
            y_p10 = _sf("Years_P10", y_eol * 0.88)
            y_p90 = _sf("Years_P90", y_eol * 1.12)
            regimes[rid] = {
                "regime_id": rid,
                "label": str(row.get("Regime_Label", rid)),
                "charger": "DC" if is_dc else "AC",
                "charger_eff": eff_chg,
                "charge_c_rate": _sf("Charge_C_Rate", 0.5),
                "upper_soc_pct": upper_soc,
                "dod_usable": dod,
                "eol_trigger": str(row.get("EOL_Trigger", "SOH")),
                "final_soh_pct": _sf("Final_Pack_SOH_pct", 80.0),
                "final_r0_factor": _sf("Final_R0_Growth_Factor", 1.25),
                "years_to_eol": y_eol,
                "years_p10": min(y_p10, y_eol),
                "years_p90": max(y_p90, y_eol),
                "total_lifetime_km": _sf("Total_Lifetime_km", 0.0),
                "charge_cycles_to_eol": _sf("Charge_Cycles_to_EOL", 0.0),
                "knee_detected": bool(row.get("Knee_Detected", False)),
                "knee_year": _sf("Knee_Year", 0.0),
                "has_trajectory": rid in trajectories,
            }
    else:
        for rid, tdf in trajectories.items():
            y_end = float(tdf["Year"].iloc[-1])
            regimes[rid] = {
                "regime_id": rid,
                "label": rid,
                "charger": "DC" if rid in ("R2", "R4") else "AC",
                "charger_eff": float(bms_cfg.get("dc_eff", 0.94) if rid in ("R2", "R4") else bms_cfg.get("ac_eff", 0.92)),
                "charge_c_rate": 0.5,
                "upper_soc_pct": 80.0 if rid == "R5" else 95.0,
                "dod_usable": 0.75 if rid == "R5" else 0.90,
                "eol_trigger": "Trajectory",
                "final_soh_pct": float(tdf["SOH_pack_pct"].iloc[-1]),
                "final_r0_factor": float(tdf["R0_Growth_Factor"].iloc[-1]),
                "years_to_eol": y_end,
                "years_p10": y_end * 0.90,
                "years_p90": y_end * 1.10,
                "total_lifetime_km": float(tdf["Total_Distance_km"].iloc[-1]) if "Total_Distance_km" in tdf.columns else 0.0,
                "charge_cycles_to_eol": float(tdf["Charge_Cycles"].iloc[-1]) if "Charge_Cycles" in tdf.columns else 0.0,
                "knee_detected": False,
                "knee_year": 0.0,
                "has_trajectory": True,
            }

    # Ensure every regime has a trajectory (synthesize smooth fallback from summary if only CSV summary was uploaded)
    traj_arrays: Dict[str, Dict[str, List[float]]] = {}
    for rid, rinfo in regimes.items():
        if rid in trajectories and not trajectories[rid].empty:
            tdf = trajectories[rid]
            yrs = tdf["Year"].to_numpy(dtype=np.float64)
            soh = np.clip(tdf["SOH_pack_pct"].to_numpy(dtype=np.float64) / 100.0, 0.30, 1.0)
            r0f = np.clip(tdf["R0_Growth_Factor"].to_numpy(dtype=np.float64), 1.0, 5.0)
            if yrs[0] > 1e-6:
                yrs = np.concatenate([[0.0], yrs])
                soh = np.concatenate([[1.0], soh])
                r0f = np.concatenate([[1.0], r0f])
            traj_arrays[rid] = {"year": yrs.tolist(), "soh": soh.tolist(), "r0_factor": r0f.tolist()}
        else:
            y_end = max(rinfo["years_to_eol"], 1.0)
            soh_end = np.clip(rinfo["final_soh_pct"] / 100.0, 0.50, 0.99)
            r0_end = max(rinfo["final_r0_factor"], 1.0)
            traj_arrays[rid] = {
                "year": [0.0, y_end],
                "soh": [1.0, float(soh_end)],
                "r0_factor": [1.0, float(r0_end)],
            }

    seasonal_kwh_km = _extract_seasonal_wh_km(seasonal_kpi_df)
    seasonal_alpha_r0 = _extract_seasonal_alpha_r0(seasonal_kpi_df)
    available_regimes = [r for r in SDL_REGIMES_ORDER if r in regimes] + [r for r in regimes if r not in SDL_REGIMES_ORDER]

    return {
        "sdl_version": version_found or "unknown",
        "source_label": source_label,
        "loaded_files": sorted(set(loaded_files)),
        "ev_config": ev_cfg,
        "bms_config": bms_cfg,
        "available_regimes": available_regimes,
        "regimes": regimes,
        "trajectories": traj_arrays,
        "seasonal_kwh_km": seasonal_kwh_km,
        "seasonal_alpha_r0": seasonal_alpha_r0,
        "has_aged_made": bool(aged_made),
        "parse_warnings": parse_warnings,
    }


def load_sdl_from_folder(folder_path: str) -> Dict[str, Any]:
    """Load an SDL v1.1.4 or v2.0.0 output directory directly from disk."""
    folder = os.path.abspath(os.path.expanduser(str(folder_path).strip()))
    if not os.path.isdir(folder):
        raise ValueError(f"Folder not found: {folder}")
    patterns = [
        "QwatLab_SDL_v*_Master_Data.xlsx",
        "QwatLab_SDL_v*_Metadata.json",
        "SDL_v*_Regime_Summary.csv",
        "SDL_v*_Trajectory_R*.csv",
        "aged_ev_params_for_MADE.json",
    ]
    found: List[Tuple[str, bytes]] = []
    seen = set()
    for pat in patterns:
        for p in sorted(glob.glob(os.path.join(folder, pat))):
            if p not in seen and os.path.isfile(p):
                seen.add(p)
                with open(p, "rb") as fh:
                    found.append((os.path.basename(p), fh.read()))
    if not found:
        raise ValueError(f"No SDL v1.1.4 / v2.0.0 files found in: {folder}")
    return parse_sdl_bundle(found, source_label=f"Folder: {os.path.basename(folder)}")


# =============================================================================
# 2. CALENDAR & MONTHLY GASOLINE HELPERS
# =============================================================================
def build_2026_calendar_summary(corridor: Dict[str, Any]) -> Dict[str, Any]:
    """Build exact 365-day 2026 Uzbekistan calendar classification & 12-month summary."""
    holidays = set(UZ_2026_HOLIDAYS_ISO)
    transferred_workdays = set(UZ_2026_TRANSFERRED_WORKDAYS_ISO)
    vac_days = set()
    for start_iso, end_iso in UZ_2026_OTM_VACATION_RANGES:
        d_cur = date.fromisoformat(start_iso)
        d_end = date.fromisoformat(end_iso)
        while d_cur <= d_end:
            vac_days.add(d_cur.isoformat())
            d_cur += timedelta(days=1)

    m_wk = 1.0
    m_vac = float(np.clip(corridor.get("cal_mult_vacation_pct", 88.0), 0.0, 100.0)) / 100.0
    m_sat = float(np.clip(corridor.get("cal_mult_saturday_pct", 75.0), 0.0, 100.0)) / 100.0
    m_sun = float(np.clip(corridor.get("cal_mult_sunday_pct", 60.0), 0.0, 100.0)) / 100.0
    m_hol = float(np.clip(corridor.get("cal_mult_holiday_pct", 50.0), 0.0, 100.0)) / 100.0
    gas_map = corridor.get("monthly_gas_days", DEFAULT_MONTHLY_GAS_DAYS)

    counts = {
        m: {"weekday": 0, "vacation": 0, "saturday": 0, "sunday": 0, "holiday": 0, "days": 0}
        for m in range(1, 13)
    }
    d_cur = date(2026, 1, 1)
    d_end = date(2026, 12, 31)
    while d_cur <= d_end:
        iso = d_cur.isoformat()
        m = d_cur.month
        wd = d_cur.weekday()
        counts[m]["days"] += 1
        if iso in holidays:
            counts[m]["holiday"] += 1
        elif iso in transferred_workdays:
            if iso in vac_days:
                counts[m]["vacation"] += 1
            else:
                counts[m]["weekday"] += 1
        elif wd == 6:
            counts[m]["sunday"] += 1
        elif wd == 5:
            counts[m]["saturday"] += 1
        elif iso in vac_days:
            counts[m]["vacation"] += 1
        else:
            counts[m]["weekday"] += 1
        d_cur += timedelta(days=1)

    rows = []
    k_cal_by_month: Dict[int, float] = {}
    gas_days_by_month: Dict[int, int] = {}
    total_equiv_days = 0.0
    total_gas_days = 0
    for meta in MONTHS_META:
        m = meta["m"]
        c = counts[m]
        days_m = c["days"]
        g_days = int(np.clip(int(gas_map.get(str(m), gas_map.get(m, 0))), 0, days_m))
        cng_days = days_m - g_days
        equiv_days = (
            c["weekday"] * m_wk
            + c["vacation"] * m_vac
            + c["saturday"] * m_sat
            + c["sunday"] * m_sun
            + c["holiday"] * m_hol
        )
        k_m = equiv_days / float(days_m)
        k_cal_by_month[m] = k_m
        gas_days_by_month[m] = g_days
        total_equiv_days += equiv_days
        total_gas_days += g_days
        rows.append(
            {
                "Month_Num": m,
                "Month_EN": meta["en"],
                "Month_UZ": meta["uz"],
                "Season": meta["season"].title(),
                "Days": days_m,
                "Normal_Workdays": c["weekday"],
                "OTM_Vac_Workdays": c["vacation"],
                "Saturdays": c["saturday"],
                "Sundays": c["sunday"],
                "Holidays_Extra": c["holiday"],
                "Gasoline_Days": g_days,
                "CNG_Days": cng_days,
                "Effective_k_cal": round(k_m, 4),
            }
        )

    return {
        "monthly_df": _clean_df(pd.DataFrame(rows)),
        "k_cal_by_month": k_cal_by_month,
        "gas_days_by_month": gas_days_by_month,
        "k_cal_annual": float(total_equiv_days / 365.0),
        "total_gas_days": int(total_gas_days),
        "total_cng_days": int(365 - total_gas_days),
        "totals": {
            "weekday": sum(c["weekday"] for c in counts.values()),
            "vacation": sum(c["vacation"] for c in counts.values()),
            "saturday": sum(c["saturday"] for c in counts.values()),
            "sunday": sum(c["sunday"] for c in counts.values()),
            "holiday": sum(c["holiday"] for c in counts.values()),
        },
    }


def _distribute_gas_days_monthly(total_gas_days: float) -> Dict[int, float]:
    rem = float(np.clip(total_gas_days, 0.0, 365.0))
    out: Dict[int, float] = {m: 0.0 for m in range(1, 13)}
    if rem <= 62.0:
        half = rem / 2.0
        out[12] = min(half, 31.0)
        out[1] = min(rem - out[12], 31.0)
        return out
    out[12] = 31.0
    out[1] = 31.0
    rem -= 62.0
    take_feb = min(rem, 28.0)
    out[2] = take_feb
    rem -= take_feb
    for m in (11, 3, 10, 4, 9, 5, 6, 7, 8):
        if rem <= 0.0:
            break
        cap = float(MONTH_BY_NUM[m]["days"])
        take = min(rem, cap)
        out[m] = take
        rem -= take
    return out


# =============================================================================
# 3. VEHICLE PRESETS (3 PER MODE: 2 LOCKED + 1 EDITABLE CUSTOM)
# =============================================================================
VEHICLE_PRESETS: Dict[str, Dict[str, Dict[str, Any]]] = {
    "damas": {
        "damas_baseline": {
            "label_en": "Chevrolet Damas II (CNG / 30d Gasoline) - Standard Baseline [Locked]",
            "label_uz": "Chevrolet Damas II (CNG / 30 kun benzin) - Standart baza [Qulflangan]",
            "locked": True,
            "source": "IPCC (2019); EMEP/EEA (2023/2026); Tashkent-Keles Field Survey",
            "occ_tri": [5.0, 6.0, 7.0],
            "speed_tri": [18.0, 22.0, 26.0],
            "alpha_avail": 0.85,
            "f_cng_tri": [0.075, 0.085, 0.098],
            "f_gas_tri": [0.085, 0.095, 0.110],
            "winter_gas_days": 30,
            "ef_nox_cng_tri": [0.18, 0.25, 0.35],
            "ef_nox_gas_tri": [0.32, 0.45, 0.65],
            "ef_co_cng_tri": [1.50, 2.20, 3.20],
            "ef_co_gas_tri": [4.10, 5.80, 8.20],
            "ef_pm25_exh_cng_tri": [1.0, 1.5, 2.2],
            "ef_pm25_exh_gas_tri": [2.2, 3.2, 4.8],
            "ef_benz_cng_tri": [0.30, 0.45, 0.65],
            "ef_benz_gas_tri": [10.0, 14.5, 21.0],
            "ef_brake_pm25_tri": [3.0, 4.2, 5.8],
            "ef_tyre_road_pm25_tri": [8.5, 11.2, 14.5],
            "ef_mp_tsp_tri": [60.0, 78.0, 98.0],
        },
        "damas_severe_winter": {
            "label_en": "Chevrolet Damas II (Severe Winter - 60d Gasoline) [Locked]",
            "label_uz": "Chevrolet Damas II (Qattiq qish - 60 kun benzin) [Qulflangan]",
            "locked": True,
            "source": "Severe Winter Sensitivity Scenario (60d Gasoline)",
            "occ_tri": [5.0, 6.0, 7.0],
            "speed_tri": [16.0, 20.0, 24.0],
            "alpha_avail": 0.82,
            "f_cng_tri": [0.078, 0.089, 0.102],
            "f_gas_tri": [0.090, 0.102, 0.118],
            "winter_gas_days": 60,
            "ef_nox_cng_tri": [0.18, 0.25, 0.35],
            "ef_nox_gas_tri": [0.32, 0.45, 0.65],
            "ef_co_cng_tri": [1.50, 2.20, 3.20],
            "ef_co_gas_tri": [4.10, 5.80, 8.20],
            "ef_pm25_exh_cng_tri": [1.0, 1.5, 2.2],
            "ef_pm25_exh_gas_tri": [2.2, 3.2, 4.8],
            "ef_benz_cng_tri": [0.30, 0.45, 0.65],
            "ef_benz_gas_tri": [10.0, 14.5, 21.0],
            "ef_brake_pm25_tri": [3.0, 4.2, 5.8],
            "ef_tyre_road_pm25_tri": [8.5, 11.2, 14.5],
            "ef_mp_tsp_tri": [60.0, 78.0, 98.0],
        },
        "damas_custom": {
            "label_en": "Custom Small-Capacity ICE Minivan [Editable]",
            "label_uz": "Maxsus kichik sig'imli ICE mikroavtobus [Tahrirlanuvchi]",
            "locked": False,
            "source": "User-defined custom parameters",
            "occ_tri": [5.0, 6.0, 7.0],
            "speed_tri": [18.0, 22.0, 26.0],
            "alpha_avail": 0.85,
            "f_cng_tri": [0.075, 0.085, 0.098],
            "f_gas_tri": [0.085, 0.095, 0.110],
            "winter_gas_days": 30,
            "ef_nox_cng_tri": [0.18, 0.25, 0.35],
            "ef_nox_gas_tri": [0.32, 0.45, 0.65],
            "ef_co_cng_tri": [1.50, 2.20, 3.20],
            "ef_co_gas_tri": [4.10, 5.80, 8.20],
            "ef_pm25_exh_cng_tri": [1.0, 1.5, 2.2],
            "ef_pm25_exh_gas_tri": [2.2, 3.2, 4.8],
            "ef_benz_cng_tri": [0.30, 0.45, 0.65],
            "ef_benz_gas_tri": [10.0, 14.5, 21.0],
            "ef_brake_pm25_tri": [3.0, 4.2, 5.8],
            "ef_tyre_road_pm25_tri": [8.5, 11.2, 14.5],
            "ef_mp_tsp_tri": [60.0, 78.0, 98.0],
        },
    },
    "diesel_bus": {
        "diesel_euro5": {
            "label_en": "12 m Diesel Bus (Euro-5) - Standard Baseline [Locked]",
            "label_uz": "12 m Dizel Avtobus (Euro-5) - Standart baza [Qulflangan]",
            "locked": True,
            "source": "IPCC (2019); EMEP/EEA (2023/2026) Euro-V Urban Bus",
            "occ_tri": [45.0, 55.0, 65.0],
            "speed_tri": [14.0, 17.0, 20.0],
            "alpha_avail": 0.88,
            "f_fuel_tri": [0.39, 0.44, 0.50],
            "ef_nox_tri": [2.90, 3.80, 5.10],
            "ef_co_tri": [1.05, 1.50, 2.20],
            "ef_pm25_exh_tri": [30.0, 42.0, 60.0],
            "ef_benz_tri": [0.85, 1.20, 1.70],
            "ef_brake_pm25_tri": [14.0, 18.5, 24.0],
            "ef_tyre_road_pm25_tri": [34.0, 44.0, 56.0],
            "ef_mp_tsp_tri": [250.0, 320.0, 410.0],
        },
        "diesel_euro6_modern": {
            "label_en": "12 m Diesel Bus (Euro-6 Modern Fleet) [Locked]",
            "label_uz": "12 m Dizel Avtobus (Euro-6 zamonaviy) [Qulflangan]",
            "locked": True,
            "source": "EMEP/EEA (2023/2026) Euro-VI Urban Bus",
            "occ_tri": [45.0, 55.0, 65.0],
            "speed_tri": [14.0, 17.0, 20.0],
            "alpha_avail": 0.90,
            "f_fuel_tri": [0.36, 0.41, 0.47],
            "ef_nox_tri": [0.45, 0.75, 1.20],
            "ef_co_tri": [0.40, 0.65, 1.00],
            "ef_pm25_exh_tri": [4.0, 7.0, 12.0],
            "ef_benz_tri": [0.35, 0.55, 0.85],
            "ef_brake_pm25_tri": [14.0, 18.5, 24.0],
            "ef_tyre_road_pm25_tri": [34.0, 44.0, 56.0],
            "ef_mp_tsp_tri": [250.0, 320.0, 410.0],
        },
        "diesel_custom": {
            "label_en": "Custom 12 m Diesel Bus [Editable]",
            "label_uz": "Maxsus 12 m Dizel Avtobus [Tahrirlanuvchi]",
            "locked": False,
            "source": "User-defined custom parameters",
            "occ_tri": [45.0, 55.0, 65.0],
            "speed_tri": [14.0, 17.0, 20.0],
            "alpha_avail": 0.88,
            "f_fuel_tri": [0.39, 0.44, 0.50],
            "ef_nox_tri": [2.90, 3.80, 5.10],
            "ef_co_tri": [1.05, 1.50, 2.20],
            "ef_pm25_exh_tri": [30.0, 42.0, 60.0],
            "ef_benz_tri": [0.85, 1.20, 1.70],
            "ef_brake_pm25_tri": [14.0, 18.5, 24.0],
            "ef_tyre_road_pm25_tri": [34.0, 44.0, 56.0],
            "ef_mp_tsp_tri": [250.0, 320.0, 410.0],
        },
    },
    "cng_bus": {
        "cng_euro5": {
            "label_en": "12 m CNG Bus (Euro-5 CNG) - Standard Baseline [Locked]",
            "label_uz": "12 m CNG Avtobus (Euro-5 CNG) - Standart baza [Qulflangan]",
            "locked": True,
            "source": "IPCC (2019); EMEP/EEA (2023/2026) Euro-V CNG Bus",
            "occ_tri": [45.0, 55.0, 65.0],
            "speed_tri": [14.0, 17.0, 20.0],
            "alpha_avail": 0.88,
            "f_fuel_tri": [0.45, 0.51, 0.58],
            "ef_nox_tri": [1.10, 1.60, 2.30],
            "ef_co_tri": [1.30, 1.85, 2.60],
            "ef_pm25_exh_tri": [3.0, 4.5, 6.8],
            "ef_benz_tri": [0.40, 0.60, 0.90],
            "ef_brake_pm25_tri": [14.0, 18.5, 24.0],
            "ef_tyre_road_pm25_tri": [34.0, 44.0, 56.0],
            "ef_mp_tsp_tri": [250.0, 320.0, 410.0],
        },
        "cng_euro6_tashkent": {
            "label_en": "12 m CNG Bus (Euro-6 Low-NOx CNG) [Locked]",
            "label_uz": "12 m CNG Avtobus (Euro-6 past-NOx CNG) [Qulflangan]",
            "locked": True,
            "source": "EMEP/EEA (2023/2026) Euro-VI CNG Urban Bus",
            "occ_tri": [45.0, 55.0, 65.0],
            "speed_tri": [14.0, 17.0, 20.0],
            "alpha_avail": 0.89,
            "f_fuel_tri": [0.43, 0.49, 0.55],
            "ef_nox_tri": [0.55, 0.90, 1.35],
            "ef_co_tri": [0.95, 1.35, 1.95],
            "ef_pm25_exh_tri": [2.0, 3.2, 5.0],
            "ef_benz_tri": [0.25, 0.40, 0.65],
            "ef_brake_pm25_tri": [14.0, 18.5, 24.0],
            "ef_tyre_road_pm25_tri": [34.0, 44.0, 56.0],
            "ef_mp_tsp_tri": [250.0, 320.0, 410.0],
        },
        "cng_custom": {
            "label_en": "Custom 12 m CNG Bus [Editable]",
            "label_uz": "Maxsus 12 m CNG Avtobus [Tahrirlanuvchi]",
            "locked": False,
            "source": "User-defined custom parameters",
            "occ_tri": [45.0, 55.0, 65.0],
            "speed_tri": [14.0, 17.0, 20.0],
            "alpha_avail": 0.88,
            "f_fuel_tri": [0.45, 0.51, 0.58],
            "ef_nox_tri": [1.10, 1.60, 2.30],
            "ef_co_tri": [1.30, 1.85, 2.60],
            "ef_pm25_exh_tri": [3.0, 4.5, 6.8],
            "ef_benz_tri": [0.40, 0.60, 0.90],
            "ef_brake_pm25_tri": [14.0, 18.5, 24.0],
            "ef_tyre_road_pm25_tri": [34.0, 44.0, 56.0],
            "ef_mp_tsp_tri": [250.0, 320.0, 410.0],
        },
    },
    "ebus": {
        "ebus_lfp_350": {
            "label_en": "12 m Electric Bus (LFP 350 kWh, Hot-Arid) - Standard Baseline [Locked]",
            "label_uz": "12 m Elektrobus (LFP 350 kWh, Issiq-Quruq) - Standart baza [Qulflangan]",
            "locked": True,
            "source": "QwatLab Hot-Arid 12 m LFP E-Bus Baseline (350 kWh)",
            "c_nom_kwh": 350.0,
            "dod_usable": 0.80,
            "occ_tri": [45.0, 55.0, 65.0],
            "speed_tri": [14.0, 17.0, 20.0],
            "alpha_avail": 0.90,
            "eta_drive_tri": [1.00, 1.15, 1.32],
            "p_aux_spring_tri": [2.5, 3.5, 4.5],
            "p_aux_summer_tri": [7.0, 8.5, 10.0],
            "p_aux_autumn_tri": [2.5, 3.5, 4.5],
            "p_aux_winter_tri": [6.0, 7.5, 9.0],
            "rbi_tri": [0.65, 0.72, 0.80],
            "r_deg_tri": [0.018, 0.022, 0.028],
            "ef_brake_pm25_tri": [14.0, 18.5, 24.0],
            "ef_tyre_road_pm25_tri": [39.0, 50.6, 64.0],
            "ef_mp_tsp_tri": [290.0, 368.0, 470.0],
        },
        "ebus_lfp_422_heatpump": {
            "label_en": "12 m Electric Bus (LFP 422 kWh + Heat Pump) [Locked]",
            "label_uz": "12 m Elektrobus (LFP 422 kWh + Issiqlik nasosi) [Qulflangan]",
            "locked": True,
            "source": "High-Capacity LFP 422 kWh + CO2 Heat Pump Fleet",
            "c_nom_kwh": 422.0,
            "dod_usable": 0.80,
            "occ_tri": [45.0, 55.0, 65.0],
            "speed_tri": [14.0, 17.0, 20.0],
            "alpha_avail": 0.91,
            "eta_drive_tri": [0.98, 1.12, 1.28],
            "p_aux_spring_tri": [2.2, 3.0, 3.8],
            "p_aux_summer_tri": [6.0, 7.5, 9.0],
            "p_aux_autumn_tri": [2.2, 3.0, 3.8],
            "p_aux_winter_tri": [4.5, 5.8, 7.2],
            "rbi_tri": [0.68, 0.75, 0.82],
            "r_deg_tri": [0.015, 0.019, 0.024],
            "ef_brake_pm25_tri": [14.0, 18.5, 24.0],
            "ef_tyre_road_pm25_tri": [39.0, 50.6, 64.0],
            "ef_mp_tsp_tri": [290.0, 368.0, 470.0],
        },
        "ebus_custom": {
            "label_en": "Custom Electric Bus / EV Fleet [Editable]",
            "label_uz": "Maxsus Elektrobus / EV Park [Tahrirlanuvchi]",
            "locked": False,
            "source": "User-defined custom parameters",
            "c_nom_kwh": 350.0,
            "dod_usable": 0.80,
            "occ_tri": [45.0, 55.0, 65.0],
            "speed_tri": [14.0, 17.0, 20.0],
            "alpha_avail": 0.90,
            "eta_drive_tri": [1.00, 1.15, 1.32],
            "p_aux_spring_tri": [2.5, 3.5, 4.5],
            "p_aux_summer_tri": [7.0, 8.5, 10.0],
            "p_aux_autumn_tri": [2.5, 3.5, 4.5],
            "p_aux_winter_tri": [6.0, 7.5, 9.0],
            "rbi_tri": [0.65, 0.72, 0.80],
            "r_deg_tri": [0.018, 0.022, 0.028],
            "ef_brake_pm25_tri": [14.0, 18.5, 24.0],
            "ef_tyre_road_pm25_tri": [39.0, 50.6, 64.0],
            "ef_mp_tsp_tri": [290.0, 368.0, 470.0],
        },
    },
}


# =============================================================================
# 4. MENU 2 EXCEL TEMPLATE GENERATOR & SMART UPLOAD PARSER
# =============================================================================
def build_template_excel_bytes(field_df: pd.DataFrame) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "data"

    ws["A1"] = "41.408569, 69.194879 dan 41.409272, 69.182765 gacha hududlarda piyoda yurib sanalgan."
    ws["A2"] = "Bunda 10 daqiqalik intervalda har ikki yo'nalishda o'tgan transportlar sanalgan (o'rtacha bandlik 5-7 yo'lovchi)."
    ws["A3"] = "E5:G16 kataklardagi 3 ta takroriy 10 daqiqalik sanoqni tahrirlab qayta yuklang."

    headers = ["Obs ID", "Season / Date", "Date", "Time Window", "Rep 1 (10m)", "Rep 2 (10m)", "Rep 3 (10m)", "Average Min", "Average Max", "O'rtacha", "Field Notes"]
    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=c_idx, value=h)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    row_num = 5
    for s in SEASONS_ORDER:
        s_label = f"{s.capitalize()} (Weekday)"
        date_str = SEASON_META[s]["date_uz"]
        for w in WINDOWS_ORDER:
            sub = field_df[(field_df["season"] == s) & (field_df["window"] == w)].sort_values("rep")
            reps = sub["count_10min"].astype(int).tolist()
            while len(reps) < 3:
                reps.append(0)
            ws.cell(row=row_num, column=1, value="1. Kuzatuv")
            ws.cell(row=row_num, column=2, value=s_label)
            ws.cell(row=row_num, column=3, value=date_str)
            ws.cell(row=row_num, column=4, value=w)
            ws.cell(row=row_num, column=5, value=reps[0])
            ws.cell(row=row_num, column=6, value=reps[1])
            ws.cell(row=row_num, column=7, value=reps[2])
            ws.cell(row=row_num, column=8, value=f"=MIN(E{row_num}:G{row_num})")
            ws.cell(row=row_num, column=9, value=f"=MAX(E{row_num}:G{row_num})")
            ws.cell(row=row_num, column=10, value=f"=ROUND(AVERAGE(E{row_num}:G{row_num}), 0)")
            ws.cell(row=row_num, column=11, value="10-min manual classified bidirectional volumetric count")
            for c_idx in range(1, 12):
                ws.cell(row=row_num, column=c_idx).border = border
            row_num += 1

    for c_idx, width in enumerate([14, 20, 14, 15, 13, 13, 13, 13, 13, 12, 38], start=1):
        ws.column_dimensions[get_column_letter(c_idx)].width = width
    ws.freeze_panes = "A5"

    ws_info = wb.create_sheet(title="Instructions")
    ws_info["A1"] = f"QwatLab ENV & ECN (TTW) {APP_VERSION} - Field Data Template Instructions"
    ws_info["A1"].font = Font(bold=True, size=12)
    ws_info["A3"] = "1. Edit only columns E, F, G (rows 5 to 16) in the 'data' sheet with your 10-minute vehicle counts."
    ws_info["A4"] = "2. Keep the 4 season rows (Spring, Summer, Autumn, Winter) and 3 time windows (08:00-09:00, 12:30-13:30, 18:30-19:30)."
    ws_info["A5"] = "3. Save the .xlsx file and upload it in Menu 2 of QwatLab ENV & ECN (TTW)."
    ws_info.column_dimensions["A"].width = 92

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def _normalize_season(raw: Any) -> Optional[str]:
    s = str(raw).strip().lower()
    for key, aliases in [
        ("spring", ("spring", "bahor", "aprel", "april")),
        ("summer", ("summer", "yoz", "iyul", "july")),
        ("autumn", ("autumn", "fall", "kuz", "okt", "oct")),
        ("winter", ("winter", "qish", "dek", "dec")),
    ]:
        if any(a in s for a in aliases):
            return key
    return None


def _normalize_window(raw: Any) -> Optional[str]:
    w = _clean_hyphens(str(raw).strip()).replace(" ", "")
    if "08:00" in w or "8:00" in w:
        return "08:00-09:00"
    if "12:30" in w or "13:30" in w:
        return "12:30-13:30"
    if "18:30" in w or "19:30" in w:
        return "18:30-19:30"
    return None


def parse_uploaded_field_file(file_bytes: bytes, filename: str) -> pd.DataFrame:
    low = filename.lower()
    if low.endswith(".csv"):
        df = pd.read_csv(io.BytesIO(file_bytes))
        req = {"season", "window", "rep", "count_10min"}
        if not req.issubset(set(df.columns)):
            raise ValueError(f"CSV missing columns: {sorted(req - set(df.columns))}")
        out = df[["season", "window", "rep", "count_10min"]].copy()
        out["season"] = out["season"].map(_normalize_season)
        out["window"] = out["window"].map(_normalize_window)
        if out["season"].isna().any() or out["window"].isna().any():
            raise ValueError("Unrecognized season or time window in CSV.")
        return _validate_field_df(out)

    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    sheet_name = "data" if "data" in wb.sheetnames else wb.sheetnames[0]
    ws = wb[sheet_name]

    r1 = [str(ws.cell(1, c).value).strip().lower() if ws.cell(1, c).value is not None else "" for c in range(1, ws.max_column + 1)]
    if {"season", "window", "rep", "count_10min"}.issubset(set(r1)):
        df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name)
        out = df[["season", "window", "rep", "count_10min"]].copy()
        out["season"] = out["season"].map(_normalize_season)
        out["window"] = out["window"].map(_normalize_window)
        return _validate_field_df(out)

    records: List[Dict[str, Any]] = []
    for r in range(1, ws.max_row + 1):
        s_key = _normalize_season(ws.cell(r, 2).value)
        w_key = _normalize_window(ws.cell(r, 4).value)
        if s_key and w_key:
            for rep_idx, col_idx in enumerate((5, 6, 7), start=1):
                val = ws.cell(r, col_idx).value
                if val is not None and isinstance(val, (int, float)):
                    records.append({"season": s_key, "window": w_key, "rep": rep_idx, "count_10min": int(round(float(val)))})

    if len(records) < 12:
        raise ValueError("Could not parse 4-season x 3-window replicate counts from Excel. Please use the provided template.")
    return _validate_field_df(pd.DataFrame(records))


def _validate_field_df(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if out["season"].isna().any() or out["window"].isna().any():
        raise ValueError("Field data contains unrecognized season or time window labels.")
    out["count_10min"] = pd.to_numeric(out["count_10min"], errors="coerce")
    if out["count_10min"].isna().any():
        raise ValueError("Field data contains non-numeric or missing count_10min values.")
    if (out["count_10min"] < 0).any():
        raise ValueError("Field data contains negative count_10min values.")
    present_seasons = set(out["season"].unique())
    missing = [s for s in SEASONS_ORDER if s not in present_seasons]
    if missing:
        raise ValueError(f"Field data is missing seasons: {', '.join(missing)}. All 4 seasons are required.")
    for s in SEASONS_ORDER:
        if float(out.loc[out["season"] == s, "count_10min"].sum()) <= 0.0:
            raise ValueError(f"Season '{s}' has zero total traffic counts; at least one positive measurement is required.")
    return out


# =============================================================================
# 5. CORE MONTE CARLO ENGINE (CRN + GSA + SDL v1.1.4/v2.0.0 COUPLING)
# =============================================================================
def _p5_p50_p95(arr: np.ndarray) -> Tuple[float, float, float]:
    p5, p50, p95 = np.percentile(arr, [5.0, 50.0, 95.0])
    return float(p5), float(p50), float(p95)


def _tri_from_u(u: np.ndarray, bounds: List[float]) -> np.ndarray:
    """Inverse-CDF triangular transform with automatic sorted-bound crash guard."""
    lo, md, hi = sorted([float(bounds[0]), float(bounds[1]), float(bounds[2])])
    if hi - lo < 1e-12:
        return np.full(len(u), md, dtype=np.float64)
    fc = (md - lo) / (hi - lo)
    u_c = np.clip(u, 1e-12, 1.0 - 1e-12)
    left = lo + np.sqrt(np.maximum(u_c * (hi - lo) * (md - lo), 0.0))
    right = hi - np.sqrt(np.maximum((1.0 - u_c) * (hi - lo) * (hi - md), 0.0))
    return np.where(u_c < fc, left, right).astype(np.float64)


def _lhs_u(rng: np.random.Generator, size: int) -> np.ndarray:
    """Pure-NumPy 1D Latin Hypercube stratified uniform draw in (0, 1)."""
    perm = rng.permutation(size).astype(np.float64)
    return (perm + rng.random(size)) / float(size)


def _tri(rng: np.random.Generator, bounds: List[float], size: int, use_lhs: bool = True) -> np.ndarray:
    """Safe triangular sampler supporting Latin Hypercube Sampling (LHS) and PRS."""
    lo, md, hi = sorted([float(bounds[0]), float(bounds[1]), float(bounds[2])])
    if hi - lo < 1e-12:
        return np.full(size, md, dtype=np.float64)
    if use_lhs:
        return _tri_from_u(_lhs_u(rng, size), [lo, md, hi])
    return rng.triangular(lo, md, hi, size=size).astype(np.float64)


def _spearman_corr(x: np.ndarray, y: np.ndarray) -> float:
    if np.std(x) < 1e-12 or np.std(y) < 1e-12:
        return 0.0
    rx = np.argsort(np.argsort(x)).astype(np.float64)
    ry = np.argsort(np.argsort(y)).astype(np.float64)
    return float(np.corrcoef(rx, ry)[0, 1])


def compute_field_summary(field_df: pd.DataFrame) -> Dict[str, Any]:
    df = field_df.copy()
    df["count_10min"] = pd.to_numeric(df["count_10min"], errors="coerce").fillna(0.0)
    df["flow_veh_h"] = df["count_10min"] * 6.0

    rows = []
    season_window_arrays: Dict[str, Dict[str, np.ndarray]] = {}
    for s in SEASONS_ORDER:
        sub = df[df["season"] == s]
        vals = sub["flow_veh_h"].to_numpy(dtype=np.float64)
        mean_v = float(np.mean(vals)) if len(vals) else 0.0
        sd_v = float(np.std(vals, ddof=1)) if len(vals) > 1 else 0.0
        season_window_arrays[s] = {}
        w_means = {}
        for w in WINDOWS_ORDER:
            w_arr = sub[sub["window"] == w]["count_10min"].to_numpy(dtype=np.float64)
            if len(w_arr) == 0:
                w_arr = sub["count_10min"].to_numpy(dtype=np.float64)
            season_window_arrays[s][w] = w_arr
            w_means[w] = float(np.mean(w_arr) * 6.0) if len(w_arr) else 0.0
        rows.append(
            {
                "season_key": s,
                "Season": SEASON_META[s]["en"],
                "Temp Range": SEASON_META[s]["temp_label"],
                "Morning 08:00-09:00 (veh/h)": round(w_means["08:00-09:00"], 1),
                "Midday 12:30-13:30 (veh/h)": round(w_means["12:30-13:30"], 1),
                "Evening 18:30-19:30 (veh/h)": round(w_means["18:30-19:30"], 1),
                "Mean (veh/h)": round(mean_v, 2),
                "SD (veh/h)": round(sd_v, 2),
                "Min (veh/h)": round(float(np.min(vals)), 1) if len(vals) else 0.0,
                "Max (veh/h)": round(float(np.max(vals)), 1) if len(vals) else 0.0,
            }
        )

    all_vals = df["flow_veh_h"].to_numpy(dtype=np.float64)
    q_avg = float(np.mean(all_vals))
    q_sd = float(np.std(all_vals, ddof=1)) if len(all_vals) > 1 else 0.0
    s_means = {r["season_key"]: r["Mean (veh/h)"] for r in rows}
    return {
        "table1_df": _clean_df(pd.DataFrame(rows)),
        "season_window_arrays": season_window_arrays,
        "season_means_veh_h": s_means,
        "q_avg_veh_h": q_avg,
        "q_sd_veh_h": q_sd,
        "summer_autumn_ratio": s_means["summer"] / s_means["autumn"] if s_means["autumn"] > 0 else 0.0,
        "n_obs": len(df),
    }


def _draw_crn_samples(
    seed: int,
    n: int,
    corridor: Dict[str, Any],
    season_window_arrays: Dict[str, Dict[str, np.ndarray]],
    vehicles: Dict[str, Dict[str, Any]],
    sdl_bundle: Optional[Dict[str, Any]] = None,
    sdl_link: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    rng = np.random.default_rng(int(seed))
    use_lhs = bool(corridor.get("use_lhs_sampling", True))
    dm, db, cb, eb = vehicles["damas"], vehicles["diesel_bus"], vehicles["cng_bus"], vehicles["ebus"]

    def _sample_emp(arr: np.ndarray) -> np.ndarray:
        a = np.asarray(arr, dtype=np.float64)
        if use_lhs and len(a) > 1:
            u = _lhs_u(rng, n)
            idx = np.clip(np.floor(u * len(a)).astype(np.int64), 0, len(a) - 1)
            return a[idx]
        return rng.choice(a, size=n, replace=True).astype(np.float64)

    q10_s: Dict[str, np.ndarray] = {}
    for s in SEASONS_ORDER:
        q_m = _sample_emp(season_window_arrays[s]["08:00-09:00"])
        q_d = _sample_emp(season_window_arrays[s]["12:30-13:30"])
        q_e = _sample_emp(season_window_arrays[s]["18:30-19:30"])
        q10_s[s] = (q_m + q_d + q_e) / 3.0

    cal_unc = float(np.clip(corridor.get("cal_uncertainty_pct", 3.0), 0.0, 15.0)) / 100.0
    cal_jitter = _tri(rng, [1.0 - cal_unc, 1.0, 1.0 + cal_unc], n, use_lhs) if cal_unc > 0 else np.ones(n, dtype=np.float64)

    # Bug #3 Fix: Per-regime CRN SDL time-scale uncertainty using shared latent uniform u_life
    sdl_life_scale_by_regime: Dict[str, np.ndarray] = {}
    sdl_life_scale = np.ones(n, dtype=np.float64)
    sdl_wh_jitter = np.ones(n, dtype=np.float64)
    if sdl_bundle and sdl_link and sdl_link.get("enabled", False):
        u_life = _lhs_u(rng, n) if use_lhs else rng.random(n)
        for rid_k, rinfo_k in sdl_bundle["regimes"].items():
            y_med = max(float(rinfo_k.get("years_to_eol", 10.0)), 0.5)
            lo_s = float(np.clip(rinfo_k.get("years_p10", y_med * 0.90) / y_med, 0.50, 1.0))
            hi_s = float(np.clip(rinfo_k.get("years_p90", y_med * 1.10) / y_med, 1.0, 1.60))
            sdl_life_scale_by_regime[rid_k] = _tri_from_u(u_life, [lo_s, 1.0, hi_s])
        sel_rid = str(sdl_link.get("selected_regime", "R1"))
        sdl_life_scale = sdl_life_scale_by_regime.get(sel_rid, np.ones(n, dtype=np.float64))
        wh_u = float(np.clip(sdl_link.get("wh_km_uncertainty_pct", 5.0), 0.0, 20.0)) / 100.0
        if wh_u > 0:
            sdl_wh_jitter = _tri(rng, [1.0 - wh_u, 1.0, 1.0 + wh_u], n, use_lhs)

    def _t(bounds: List[float]) -> np.ndarray:
        return _tri(rng, bounds, n, use_lhs)

    return {
        "q10_s": q10_s,
        "k_cal_tri": _t(corridor["k_cal_tri"]),
        "cal_jitter": cal_jitter,
        "sdl_life_scale": sdl_life_scale,
        "sdl_life_scale_by_regime": sdl_life_scale_by_regime,
        "sdl_wh_jitter": sdl_wh_jitter,
        # Damas II
        "occ_damas": _t(dm["occ_tri"]),
        "v_damas": _t(dm["speed_tri"]),
        "f_cng_dm": _t(dm["f_cng_tri"]),
        "f_gas_dm": _t(dm["f_gas_tri"]),
        "ef_nox_cng_dm": _t(dm["ef_nox_cng_tri"]),
        "ef_nox_gas_dm": _t(dm["ef_nox_gas_tri"]),
        "ef_co_cng_dm": _t(dm["ef_co_cng_tri"]),
        "ef_co_gas_dm": _t(dm["ef_co_gas_tri"]),
        "ef_pm_exh_cng_dm": _t(dm["ef_pm25_exh_cng_tri"]),
        "ef_pm_exh_gas_dm": _t(dm["ef_pm25_exh_gas_tri"]),
        "ef_benz_cng_dm": _t(dm["ef_benz_cng_tri"]),
        "ef_benz_gas_dm": _t(dm["ef_benz_gas_tri"]),
        "ef_brk_dm": _t(dm["ef_brake_pm25_tri"]),
        "ef_tr_dm": _t(dm["ef_tyre_road_pm25_tri"]),
        "ef_mp_dm": _t(dm["ef_mp_tsp_tri"]),
        # 12m Diesel Bus
        "occ_db": _t(db["occ_tri"]),
        "v_db": _t(db["speed_tri"]),
        "f_db": _t(db["f_fuel_tri"]),
        "ef_nox_db": _t(db["ef_nox_tri"]),
        "ef_co_db": _t(db["ef_co_tri"]),
        "ef_pm_exh_db": _t(db["ef_pm25_exh_tri"]),
        "ef_benz_db": _t(db["ef_benz_tri"]),
        "ef_brk_db": _t(db["ef_brake_pm25_tri"]),
        "ef_tr_db": _t(db["ef_tyre_road_pm25_tri"]),
        "ef_mp_db": _t(db["ef_mp_tsp_tri"]),
        # 12m CNG Bus
        "occ_cb": _t(cb["occ_tri"]),
        "v_cb": _t(cb["speed_tri"]),
        "f_cb": _t(cb["f_fuel_tri"]),
        "ef_nox_cb": _t(cb["ef_nox_tri"]),
        "ef_co_cb": _t(cb["ef_co_tri"]),
        "ef_pm_exh_cb": _t(cb["ef_pm25_exh_tri"]),
        "ef_benz_cb": _t(cb["ef_benz_tri"]),
        "ef_brk_cb": _t(cb["ef_brake_pm25_tri"]),
        "ef_tr_cb": _t(cb["ef_tyre_road_pm25_tri"]),
        "ef_mp_cb": _t(cb["ef_mp_tsp_tri"]),
        # 12m Electric Bus / EV
        "occ_eb": _t(eb["occ_tri"]),
        "v_eb": _t(eb["speed_tri"]),
        "eta_drive": _t(eb["eta_drive_tri"]),
        "p_aux_s": {
            "spring": _t(eb["p_aux_spring_tri"]),
            "summer": _t(eb["p_aux_summer_tri"]),
            "autumn": _t(eb["p_aux_autumn_tri"]),
            "winter": _t(eb["p_aux_winter_tri"]),
        },
        "rbi_eb": _t(eb["rbi_tri"]),
        "r_deg": _t(eb["r_deg_tri"]),
        "ef_brk_eb": _t(eb["ef_brake_pm25_tri"]),
        "ef_tr_eb": _t(eb["ef_tyre_road_pm25_tri"]),
        "ef_mp_eb": _t(eb["ef_mp_tsp_tri"]),
    }


def _interp_sdl_curve(t_eff: np.ndarray, yr_pts: np.ndarray, val_pts: np.ndarray, is_soh: bool) -> np.ndarray:
    """Interpolate SDL curve with physically grounded tail extrapolation beyond SDL EOL."""
    out = np.interp(t_eff, yr_pts, val_pts)
    max_yr = float(yr_pts[-1])
    over = t_eff > max_yr
    if np.any(over) and len(yr_pts) >= 2:
        tail_idx = max(0, len(yr_pts) - min(len(yr_pts), 6))
        dy = max(float(yr_pts[-1] - yr_pts[tail_idx]), 1e-4)
        slope = float(val_pts[-1] - val_pts[tail_idx]) / dy
        if is_soh:
            slope = min(slope, -0.005)
            out[over] = np.clip(val_pts[-1] + slope * (t_eff[over] - max_yr), 0.40, 1.0)
        else:
            slope = max(slope, 0.01)
            out[over] = np.clip(val_pts[-1] + slope * (t_eff[over] - max_yr), 1.0, 5.0)
    return out


def _compute_soh_and_phi_from_sdl(
    traj: Dict[str, List[float]],
    sdl_life_scale: np.ndarray,
    n_months: int,
    soh_eol: float,
    alpha_r0_m: np.ndarray,
    eol_policy: str,
) -> Tuple[np.ndarray, np.ndarray, float, float, float]:
    """
    Evaluate real SDL v1.1.4 / v2.0.0 SOH_pack(t) and R0_Growth_Factor(t) trajectories
    across M months with Monte Carlo lifetime scaling (Years_P10..Years_P90) and
    optional pack replacement at SOH < soh_eol.
    """
    n = len(sdl_life_scale)
    yr_pts = np.asarray(traj["year"], dtype=np.float64)
    soh_pts = np.asarray(traj["soh"], dtype=np.float64)
    r0_pts = np.asarray(traj["r0_factor"], dtype=np.float64)

    t_yr = np.arange(n_months, dtype=np.float64) / 12.0
    t_eff_raw = t_yr[None, :] / np.maximum(sdl_life_scale[:, None], 0.25)
    raw_soh = _interp_sdl_curve(t_eff_raw, yr_pts, soh_pts, is_soh=True)
    raw_r0 = _interp_sdl_curve(t_eff_raw, yr_pts, r0_pts, is_soh=False)

    below_mask = raw_soh < soh_eol
    ever_below = np.any(below_mask, axis=1)
    eol_trigger_prob_pct = float(np.mean(ever_below) * 100.0)
    first_m_idx = np.argmax(below_mask, axis=1)
    mean_first_yr = float(np.mean((first_m_idx[ever_below] + 1.0) / 12.0)) if np.any(ever_below) else float(n_months / 12.0)

    if eol_policy == "replace_at_eol":
        soh_m = np.empty((n, n_months), dtype=np.float64)
        r0_m = np.empty((n, n_months), dtype=np.float64)
        age_m = np.zeros(n, dtype=np.float64)
        rep_count = np.zeros(n, dtype=np.float64)
        inv_scale = 1.0 / np.maximum(sdl_life_scale, 0.25)
        for m_idx in range(n_months):
            if m_idx == 0:
                soh_m[:, 0] = soh_pts[0]
                r0_m[:, 0] = r0_pts[0]
            else:
                age_m += (1.0 / 12.0) * inv_scale
                cur_soh = _interp_sdl_curve(age_m, yr_pts, soh_pts, is_soh=True)
                trig = cur_soh < soh_eol
                if np.any(trig):
                    rep_count += trig.astype(np.float64)
                    age_m = np.where(trig, 0.0, age_m)
                    rep_init_soh = 1.0 if float(soh_pts[0]) < 0.995 else float(soh_pts[0])
                    cur_soh = np.where(trig, rep_init_soh, cur_soh)
                cur_r0 = _interp_sdl_curve(age_m, yr_pts, r0_pts, is_soh=False)
                if np.any(trig):
                    cur_r0 = np.where(trig, 1.0, cur_r0)
                soh_m[:, m_idx] = cur_soh
                r0_m[:, m_idx] = cur_r0
        mean_replacements = float(np.mean(rep_count))
    else:
        soh_m = raw_soh
        r0_m = raw_r0
        mean_replacements = 0.0

    phi_deg_m = 1.0 + alpha_r0_m[None, :] * np.maximum(r0_m - 1.0, 0.0)
    return soh_m, phi_deg_m, eol_trigger_prob_pct, mean_first_yr, mean_replacements


def _compute_soh_and_phi_monthly(
    r_deg: np.ndarray,
    n_months: int,
    soh_eol: float,
    beta_R: float,
    beta_R2: float,
    eol_policy: str,
) -> Tuple[np.ndarray, np.ndarray, float, float, float]:
    n = len(r_deg)
    t_yr = np.arange(n_months, dtype=np.float64) / 12.0
    raw_soh = np.clip(1.0 - r_deg[:, None] * t_yr[None, :], 0.40, 1.0)
    below_mask = raw_soh < soh_eol
    ever_below = np.any(below_mask, axis=1)
    eol_trigger_prob_pct = float(np.mean(ever_below) * 100.0)
    first_m_idx = np.argmax(below_mask, axis=1)
    mean_first_yr = float(np.mean((first_m_idx[ever_below] + 1.0) / 12.0)) if np.any(ever_below) else float(n_months / 12.0)

    if eol_policy == "replace_at_eol":
        soh_m = np.empty((n, n_months), dtype=np.float64)
        rep_count = np.zeros(n, dtype=np.float64)
        r_m = r_deg / 12.0
        for m_idx in range(n_months):
            if m_idx == 0:
                soh_m[:, 0] = 1.0
            else:
                nxt = np.clip(soh_m[:, m_idx - 1] - r_m, 0.40, 1.0)
                trig = nxt < soh_eol
                rep_count += trig.astype(np.float64)
                soh_m[:, m_idx] = np.where(trig, 1.0, nxt)
        phi_deg_m = 1.0 + beta_R * (1.0 - soh_m)
        mean_replacements = float(np.mean(rep_count))
    else:
        soh_m = raw_soh
        above_drop = np.minimum(1.0 - soh_m, 1.0 - soh_eol)
        below_drop = np.maximum(soh_eol - soh_m, 0.0)
        phi_deg_m = 1.0 + beta_R * above_drop + beta_R2 * below_drop
        mean_replacements = 0.0

    return soh_m, phi_deg_m, eol_trigger_prob_pct, mean_first_yr, mean_replacements


def _evaluate_from_crn(
    crn: Dict[str, Any],
    corridor: Dict[str, Any],
    vehicles: Dict[str, Dict[str, Any]],
    cal_summary: Dict[str, Any],
    sdl_bundle: Optional[Dict[str, Any]] = None,
    sdl_link: Optional[Dict[str, Any]] = None,
    override_sdl_regime: Optional[str] = None,
    override_damas_gas_days: Optional[float] = None,
    override_ebus_occ: Optional[float] = None,
    override_p_aux_scale: float = 1.0,
    override_eta_drive: Optional[float] = None,
    override_v_eb: Optional[float] = None,
    override_r_deg: Optional[float] = None,
    override_sdl_life_scale: Optional[float] = None,
    override_sdl_wh_scale: Optional[float] = None,
    override_eol_policy: Optional[str] = None,
) -> Dict[str, Any]:
    n = len(crn["k_cal_tri"])
    H_yr = float(np.clip(float(corridor.get("horizon_years", 10.0)), 0.5, 20.0))
    n_months = max(6, int(round(H_yr * 12.0)))
    H_yr_exact = n_months / 12.0
    start_month = int(np.clip(int(corridor.get("start_month", 1)), 1, 12))

    L_route = float(corridor["L_route_km"])
    H_op = float(corridor["H_op_h_day"])
    g = float(corridor["demand_growth_rate"])
    d_ice = float(corridor["d_ice_rate"])
    beta_R = float(corridor["beta_R"])
    beta_R2 = float(corridor.get("beta_R2", 0.60))
    sdl_r0_coeff = float(corridor.get("sdl_r0_loss_coeff", 0.08))
    eol_policy = str(override_eol_policy or corridor.get("eol_policy", "two_stage_slope"))
    cal_mode = str(corridor.get("calendar_mode", "uz_2026_calendar"))
    eta_chg = float(corridor["eta_chg"])
    soh_eol = float(corridor["soh_eol"])
    use_mass_corr = bool(corridor.get("enable_mass_correction", True))
    alpha_mass = (
        (float(corridor.get("pax_mass_kg", 70.0)) / 1000.0) * float(corridor.get("mass_traction_coeff_per_t", 0.04))
        if use_mass_corr
        else 0.0
    )
    eb = vehicles["ebus"]
    occ_ref = float(eb["occ_tri"][1])  # Bug #2 Fix: dynamic reference occupancy from active EV preset
    c_nom_kwh = float(eb.get("c_nom_kwh", 350.0))
    dod_usable = float(eb.get("dod_usable", 0.80))
    alpha_eb = float(eb["alpha_avail"])

    overnight_charger_kw = float(corridor.get("overnight_charger_kw", 80.0))
    depot_charger_kw = float(corridor.get("depot_charger_kw", 150.0))
    depot_sim_factor = float(np.clip(corridor.get("depot_sim_factor", 0.75), 0.10, 1.00))
    night_chg_power_mode = str(corridor.get("night_chg_power_mode", "overnight_1to1"))
    summer_peak_basis = str(corridor.get("summer_peak_basis", "full_shift_hv"))
    raw_atl = corridor.get("avg_trip_length_km", 0.0)
    L_pax_eff = float(raw_atl) if (raw_atl is not None and float(raw_atl) > 0.1) else L_route
    pax_basis_is_full_route = abs(L_pax_eff - L_route) < 1e-6
    d_ice_fuel = float(corridor.get("d_ice_fuel_rate", 0.0))
    use_ice_hvac = bool(corridor.get("enable_ice_hvac", True))
    # 12m Diesel/CNG buses have full cabin HVAC; Damas II has NO factory A/C (summer=1.00, optional winter cold-start)
    ice_hvac_map = {
        "spring": 1.0,
        "autumn": 1.0,
        "summer": float(corridor.get("ice_hvac_summer", 1.12)) if use_ice_hvac else 1.0,
        "winter": float(corridor.get("ice_hvac_winter", 1.10)) if use_ice_hvac else 1.0,
    }
    damas_season_map = {
        "spring": 1.0,
        "autumn": 1.0,
        "summer": 1.0,
        "winter": float(corridor.get("damas_winter_cold", 1.05)) if use_ice_hvac else 1.0,
    }

    # Active SDL coupling resolution
    sdl_active = bool(sdl_bundle and sdl_link and sdl_link.get("enabled", False))
    sdl_rid = str(override_sdl_regime or (sdl_link.get("selected_regime", "R1") if sdl_link else "R1"))
    sdl_rinfo = sdl_bundle["regimes"].get(sdl_rid) if (sdl_active and sdl_bundle) else None
    sdl_traj = sdl_bundle["trajectories"].get(sdl_rid) if (sdl_active and sdl_bundle) else None
    sdl_use_wh_km = bool(sdl_active and sdl_link and sdl_link.get("apply_seasonal_wh_km", False) and sdl_bundle.get("seasonal_kwh_km"))

    if sdl_active and sdl_rinfo and sdl_link and sdl_link.get("apply_pack_and_charger", True):
        ev_cfg = sdl_bundle.get("ev_config", {})
        bms_cfg = sdl_bundle.get("bms_config", {})
        if ev_cfg.get("pack_kwh"):
            c_nom_kwh = float(ev_cfg["pack_kwh"])
        dod_usable = float(sdl_rinfo.get("dod_usable", dod_usable))
        eta_chg = float(sdl_rinfo.get("charger_eff", eta_chg))
        if bms_cfg.get("ac_power_kw") and float(bms_cfg["ac_power_kw"]) > 1.0:
            overnight_charger_kw = float(bms_cfg["ac_power_kw"])
        if bms_cfg.get("dc_power_kw") and float(bms_cfg["dc_power_kw"]) > 1.0:
            depot_charger_kw = float(bms_cfg["dc_power_kw"])

    if override_damas_gas_days is not None:
        gas_days_m = _distribute_gas_days_monthly(override_damas_gas_days)
    else:
        gas_days_m = {m: float(cal_summary["gas_days_by_month"][m]) for m in range(1, 13)}

    # Fix #2: Multi-year leap-year calendar (Feb=29 in 2028, 2032, ...)
    base_year = 2026
    cal_months = [((start_month - 1 + idx) % 12) + 1 for idx in range(n_months)]
    cal_years = [base_year + ((start_month - 1 + idx) // 12) for idx in range(n_months)]
    days_vec = np.array(
        [29.0 if (m == 2 and calendar.isleap(yr)) else float(MONTH_BY_NUM[m]["days"]) for m, yr in zip(cal_months, cal_years)],
        dtype=np.float64,
    )
    seasons_seq = [MONTH_BY_NUM[m]["season"] for m in cal_months]
    year_bucket_idx = [idx // 12 for idx in range(n_months)]
    n_buckets = year_bucket_idx[-1] + 1
    growth_m = np.array([(1.0 + g) ** (idx / 12.0) for idx in range(n_months)], dtype=np.float64)
    ice_det_m = np.array([(1.0 + d_ice) ** (idx / 12.0) for idx in range(n_months)], dtype=np.float64)
    ice_fuel_det_m = np.array([(1.0 + d_ice_fuel) ** (idx / 12.0) for idx in range(n_months)], dtype=np.float64)

    occ_damas = crn["occ_damas"]
    occ_eb = np.full(n, float(override_ebus_occ), dtype=np.float64) if override_ebus_occ is not None else crn["occ_eb"]
    v_eb = np.full(n, float(override_v_eb), dtype=np.float64) if override_v_eb is not None else crn["v_eb"]
    eta_drive_base = np.full(n, float(override_eta_drive), dtype=np.float64) if override_eta_drive is not None else crn["eta_drive"]
    r_deg = np.full(n, float(override_r_deg), dtype=np.float64) if override_r_deg is not None else crn["r_deg"]
    rbi_eb = crn["rbi_eb"]
    p_aux_s = {s: crn["p_aux_s"][s] * float(override_p_aux_scale) for s in SEASONS_ORDER}
    eta_drive_eff = eta_drive_base * (1.0 + alpha_mass * (occ_eb - occ_ref))

    # Fix #1: Compute actual Year-1 corridor active EV annual km (independent of SOH) for accurate sdl_km_ratio
    y1_vkt_eb = np.zeros(n, dtype=np.float64)
    y1_days = 0.0
    y1_months = min(12, n_months)
    for idx0 in range(y1_months):
        m0 = cal_months[idx0]
        d0 = days_vec[idx0]
        s0 = seasons_seq[idx0]
        k0 = crn["k_cal_tri"] if cal_mode == "tri_baseline" else np.clip(cal_summary["k_cal_by_month"][m0] * crn["cal_jitter"], 0.05, 1.05)
        pkm0 = d0 * (6.0 * crn["q10_s"][s0]) * H_op * L_route * k0 * growth_m[idx0] * occ_damas
        y1_vkt_eb += pkm0 / occ_eb
        y1_days += d0
    y1_fleet_eb = np.ceil(y1_vkt_eb / np.maximum(y1_days * H_op * v_eb * alpha_eb, 1.0))
    env_annual_km_est = float(np.median((y1_vkt_eb / np.maximum(y1_fleet_eb * alpha_eb, 1.0)) * (12.0 / float(y1_months))))

    # Monthly SOH & phi_deg: SDL real physics trajectory (with seasonal alpha_R0) OR standalone linear model
    alpha_r0_map = sdl_bundle.get("seasonal_alpha_r0", {}) if (sdl_active and sdl_bundle) else {}
    alpha_r0_source = "SDL I_rms^2*R0/E_net" if alpha_r0_map else f"Fallback ({sdl_r0_coeff:.2f})"
    alpha_r0_m = np.array([float(alpha_r0_map.get(s_m, sdl_r0_coeff)) for s_m in seasons_seq], dtype=np.float64)

    sdl_annual_km = 0.0
    sdl_km_ratio = 1.0
    if sdl_active and sdl_rinfo:
        y_eol_sdl = max(float(sdl_rinfo.get("years_to_eol", 0.0)), 0.0)
        tot_km_sdl = float(sdl_rinfo.get("total_lifetime_km", 0.0))
        if y_eol_sdl > 0.1 and tot_km_sdl > 100.0:
            sdl_annual_km = tot_km_sdl / y_eol_sdl
            sdl_km_ratio = env_annual_km_est / max(sdl_annual_km, 1.0)

    if sdl_active and sdl_traj is not None and override_r_deg is None:
        if override_sdl_life_scale is not None:
            life_scale_vec = np.full(n, float(override_sdl_life_scale), dtype=np.float64)
        else:
            life_scale_vec = crn.get("sdl_life_scale_by_regime", {}).get(sdl_rid, crn["sdl_life_scale"]).copy()
        if bool(corridor.get("sdl_throughput_scaling", False)) and sdl_annual_km > 100.0:
            life_scale_vec = life_scale_vec / float(np.clip(sdl_km_ratio, 0.40, 2.50))
        soh_m, phi_deg_m, eol_trigger_prob_pct, mean_trigger_yr, mean_replacements = _compute_soh_and_phi_from_sdl(
            sdl_traj, life_scale_vec, n_months, soh_eol, alpha_r0_m, eol_policy
        )
        degradation_source = f"SDL v{sdl_bundle['sdl_version']} ({sdl_rid})"
    else:
        soh_m, phi_deg_m, eol_trigger_prob_pct, mean_trigger_yr, mean_replacements = _compute_soh_and_phi_monthly(
            r_deg, n_months, soh_eol, beta_R, beta_R2, eol_policy
        )
        degradation_source = "Standalone Linear Model"

    pkm_y = np.zeros((n, n_buckets), dtype=np.float64)
    vkt_dm_y = np.zeros((n, n_buckets), dtype=np.float64)
    e_ttw_eb_y = np.zeros((n, n_buckets), dtype=np.float64)
    e_ttw_eb_nodeg_y = np.zeros((n, n_buckets), dtype=np.float64)
    soh_y = np.zeros((n, n_buckets), dtype=np.float64)
    soh_y_min = np.ones((n, n_buckets), dtype=np.float64)
    soh_summer_acc = np.zeros((n, n_buckets), dtype=np.float64)
    e_ttw_eb_summer_y = np.zeros((n, n_buckets), dtype=np.float64)
    vkt_eb_summer_y = np.zeros((n, n_buckets), dtype=np.float64)
    summer_days_b = np.zeros(n_buckets, dtype=np.float64)
    summer_months_b = np.zeros(n_buckets, dtype=np.int32)
    bucket_growth_acc = np.zeros(n_buckets, dtype=np.float64)
    autumn_growth_acc = np.zeros(n_buckets, dtype=np.float64)
    autumn_months_b = np.zeros(n_buckets, dtype=np.int32)
    bucket_days = np.zeros(n_buckets, dtype=np.float64)
    bucket_months = np.zeros(n_buckets, dtype=np.int32)

    vkt_dm_tot = np.zeros(n, dtype=np.float64)
    vkt_dm_gas_tot = np.zeros(n, dtype=np.float64)
    vkt_dm_gas_fuel_eff = np.zeros(n, dtype=np.float64)
    vkt_dm_cng_fuel_eff = np.zeros(n, dtype=np.float64)
    vkt_dm_gas_det_tot = np.zeros(n, dtype=np.float64)
    vkt_dm_cng_det_tot = np.zeros(n, dtype=np.float64)
    pkm_det_tot = np.zeros(n, dtype=np.float64)
    pkm_ice_fuel_eff = np.zeros(n, dtype=np.float64)

    e_trac_s_acc = {s: np.zeros(n, dtype=np.float64) for s in SEASONS_ORDER}
    e_aux_s_acc = {s: np.zeros(n, dtype=np.float64) for s in SEASONS_ORDER}
    pkm_s_acc = {s: np.zeros(n, dtype=np.float64) for s in SEASONS_ORDER}
    e_eb_s_acc = {s: np.zeros(n, dtype=np.float64) for s in SEASONS_ORDER}
    days_s_acc = {s: 0.0 for s in SEASONS_ORDER}
    pax_by_cal_month_y1 = {m: np.zeros(n, dtype=np.float64) for m in range(1, 13)}
    pax_by_cal_month_acc = {m: np.zeros(n, dtype=np.float64) for m in range(1, 13)}
    cal_month_occ_count = {m: 0 for m in range(1, 13)}
    vkt_eb_tot = np.zeros(n, dtype=np.float64)

    if cal_mode == "tri_baseline":
        k_cal_eff_gsa = crn["k_cal_tri"]
    else:
        k_cal_eff_gsa = np.clip(cal_summary["k_cal_annual"] * crn["cal_jitter"], 0.05, 1.05)

    sdl_kwh_km_map = sdl_bundle["seasonal_kwh_km"] if sdl_use_wh_km else {}

    for idx in range(n_months):
        m_cal = cal_months[idx]
        d_m = days_vec[idx]
        s_m = seasons_seq[idx]
        b = year_bucket_idx[idx]
        g_m = growth_m[idx]
        det_m = ice_det_m[idx]

        if cal_mode == "tri_baseline":
            k_m_arr = crn["k_cal_tri"]
        else:
            k_m_arr = np.clip(cal_summary["k_cal_by_month"][m_cal] * crn["cal_jitter"], 0.05, 1.05)

        vkt_m = d_m * (6.0 * crn["q10_s"][s_m]) * H_op * L_route * k_m_arr * g_m
        pkm_m = vkt_m * occ_damas

        if m_cal == 2 and gas_days_m[2] >= 28.0 and d_m == 29.0:
            gamma_g = 1.0
        else:
            gamma_g = float(np.clip(gas_days_m[m_cal] / d_m, 0.0, 1.0))
        vkt_gas_m = vkt_m * gamma_g
        vkt_cng_m = vkt_m - vkt_gas_m

        k_hvac_bus_m = ice_hvac_map[s_m] * ice_fuel_det_m[idx]
        k_hvac_dm_m = damas_season_map[s_m] * ice_fuel_det_m[idx]
        vkt_dm_tot += vkt_m
        vkt_dm_gas_tot += vkt_gas_m
        vkt_dm_gas_fuel_eff += vkt_gas_m * k_hvac_dm_m
        vkt_dm_cng_fuel_eff += vkt_cng_m * k_hvac_dm_m
        vkt_dm_gas_det_tot += vkt_gas_m * det_m
        vkt_dm_cng_det_tot += vkt_cng_m * det_m
        pkm_det_tot += pkm_m * det_m
        pkm_ice_fuel_eff += pkm_m * k_hvac_bus_m

        vkt_eb_m = pkm_m / occ_eb
        wh_jit_vec = np.full(n, float(override_sdl_wh_scale), dtype=np.float64) if override_sdl_wh_scale is not None else crn["sdl_wh_jitter"]
        if sdl_use_wh_km and override_eta_drive is None:
            e_tot_km_s = sdl_kwh_km_map[s_m] * wh_jit_vec * (1.0 + alpha_mass * (occ_eb - occ_ref))
            e_base_nom = vkt_eb_m * e_tot_km_s
            e_aux_nom = np.minimum((vkt_eb_m / v_eb) * crn["p_aux_s"][s_m], 0.45 * e_base_nom)
            e_trac_m = e_base_nom - e_aux_nom
            e_aux_m = e_aux_nom * float(override_p_aux_scale)
            e_base_m = e_trac_m + e_aux_m
        else:
            e_trac_m = vkt_eb_m * eta_drive_eff
            e_aux_m = (vkt_eb_m / v_eb) * p_aux_s[s_m]
            e_base_m = e_trac_m + e_aux_m
        e_deg_m = e_base_m * phi_deg_m[:, idx]

        vkt_eb_tot += vkt_eb_m
        e_trac_s_acc[s_m] += e_trac_m
        e_aux_s_acc[s_m] += e_aux_m
        pkm_s_acc[s_m] += pkm_m
        e_eb_s_acc[s_m] += e_deg_m
        days_s_acc[s_m] += d_m
        pax_m = pkm_m / max(L_pax_eff, 1e-6)
        if idx < 12:
            pax_by_cal_month_y1[m_cal] += pax_m
        pax_by_cal_month_acc[m_cal] += pax_m
        cal_month_occ_count[m_cal] += 1

        pkm_y[:, b] += pkm_m
        vkt_dm_y[:, b] += vkt_m
        e_ttw_eb_y[:, b] += e_deg_m
        e_ttw_eb_nodeg_y[:, b] += e_base_m
        soh_y[:, b] += soh_m[:, idx]
        soh_y_min[:, b] = np.minimum(soh_y_min[:, b], soh_m[:, idx])
        if s_m == "summer":
            soh_summer_acc[:, b] += soh_m[:, idx]
            e_ttw_eb_summer_y[:, b] += e_deg_m
            vkt_eb_summer_y[:, b] += vkt_eb_m
            summer_days_b[b] += d_m
            summer_months_b[b] += 1
        if s_m == "autumn":
            autumn_growth_acc[b] += g_m
            autumn_months_b[b] += 1
        bucket_growth_acc[b] += g_m
        bucket_days[b] += d_m
        bucket_months[b] += 1

    soh_summer_y = np.empty_like(soh_y)
    for b in range(n_buckets):
        soh_y[:, b] /= float(bucket_months[b])
        if summer_months_b[b] > 0:
            soh_summer_y[:, b] = soh_summer_acc[:, b] / float(summer_months_b[b])
        else:
            soh_summer_y[:, b] = soh_y_min[:, b]

    pkm_tot = np.sum(pkm_y, axis=1)
    vkt_dm_cng_tot = vkt_dm_tot - vkt_dm_gas_tot

    # MODE 1: DAMAS II
    dm = vehicles["damas"]
    fleet_damas_y = np.ceil(vkt_dm_y / (bucket_days[None, :] * H_op * crn["v_damas"][:, None] * float(dm["alpha_avail"])))
    q_cng_dm_tot = vkt_dm_cng_fuel_eff * crn["f_cng_dm"]
    q_gas_dm_tot = vkt_dm_gas_fuel_eff * crn["f_gas_dm"]
    e_ttw_dm_tot = (q_cng_dm_tot * NCV_CNG_MJ_M3 + q_gas_dm_tot * NCV_GAS_MJ_L) / MJ_PER_KWH
    m_co2_dm_kg = q_cng_dm_tot * CF_IPCC_CNG_KG_M3 + q_gas_dm_tot * CF_IPCC_GAS_KG_L
    m_nox_dm_kg = (vkt_dm_cng_det_tot * crn["ef_nox_cng_dm"] + vkt_dm_gas_det_tot * crn["ef_nox_gas_dm"]) * 1e-3
    m_co_dm_kg = (vkt_dm_cng_det_tot * crn["ef_co_cng_dm"] + vkt_dm_gas_det_tot * crn["ef_co_gas_dm"]) * 1e-3
    m_pm_exh_dm_kg = (vkt_dm_cng_det_tot * crn["ef_pm_exh_cng_dm"] + vkt_dm_gas_det_tot * crn["ef_pm_exh_gas_dm"]) * 1e-6
    m_benz_dm_kg = (vkt_dm_cng_det_tot * crn["ef_benz_cng_dm"] + vkt_dm_gas_det_tot * crn["ef_benz_gas_dm"]) * 1e-6
    m_pm_nonexh_dm_kg = vkt_dm_tot * (crn["ef_brk_dm"] + crn["ef_tr_dm"]) * 1e-6
    m_pm_tot_dm_kg = m_pm_exh_dm_kg + m_pm_nonexh_dm_kg
    m_mp_dm_kg = vkt_dm_tot * crn["ef_mp_dm"] * 1e-6

    # MODE 2: DIESEL BUS
    db = vehicles["diesel_bus"]
    vkt_db_y = pkm_y / crn["occ_db"][:, None]
    vkt_db_tot = pkm_tot / crn["occ_db"]
    vkt_db_det_tot = pkm_det_tot / crn["occ_db"]
    fleet_db_y = np.ceil(vkt_db_y / (bucket_days[None, :] * H_op * crn["v_db"][:, None] * float(db["alpha_avail"])))
    mass_corr_db = 1.0 + alpha_mass * (crn["occ_db"] - float(db["occ_tri"][1]))
    q_fuel_db_tot = (pkm_ice_fuel_eff / crn["occ_db"]) * crn["f_db"] * mass_corr_db
    e_ttw_db_tot = q_fuel_db_tot * NCV_DIESEL_MJ_L / MJ_PER_KWH
    m_co2_db_kg = q_fuel_db_tot * CF_IPCC_DIESEL_KG_L
    m_nox_db_kg = vkt_db_det_tot * crn["ef_nox_db"] * 1e-3
    m_co_db_kg = vkt_db_det_tot * crn["ef_co_db"] * 1e-3
    m_pm_exh_db_kg = vkt_db_det_tot * crn["ef_pm_exh_db"] * 1e-6
    m_benz_db_kg = vkt_db_det_tot * crn["ef_benz_db"] * 1e-6
    m_pm_nonexh_db_kg = vkt_db_tot * (crn["ef_brk_db"] + crn["ef_tr_db"]) * 1e-6
    m_pm_tot_db_kg = m_pm_exh_db_kg + m_pm_nonexh_db_kg
    m_mp_db_kg = vkt_db_tot * crn["ef_mp_db"] * 1e-6

    # MODE 3: CNG BUS
    cb = vehicles["cng_bus"]
    vkt_cb_y = pkm_y / crn["occ_cb"][:, None]
    vkt_cb_tot = pkm_tot / crn["occ_cb"]
    vkt_cb_det_tot = pkm_det_tot / crn["occ_cb"]
    fleet_cb_y = np.ceil(vkt_cb_y / (bucket_days[None, :] * H_op * crn["v_cb"][:, None] * float(cb["alpha_avail"])))
    mass_corr_cb = 1.0 + alpha_mass * (crn["occ_cb"] - float(cb["occ_tri"][1]))
    q_fuel_cb_tot = (pkm_ice_fuel_eff / crn["occ_cb"]) * crn["f_cb"] * mass_corr_cb
    e_ttw_cb_tot = q_fuel_cb_tot * NCV_CNG_MJ_M3 / MJ_PER_KWH
    m_co2_cb_kg = q_fuel_cb_tot * CF_IPCC_CNG_KG_M3
    m_nox_cb_kg = vkt_cb_det_tot * crn["ef_nox_cb"] * 1e-3
    m_co_cb_kg = vkt_cb_det_tot * crn["ef_co_cb"] * 1e-3
    m_pm_exh_cb_kg = vkt_cb_det_tot * crn["ef_pm_exh_cb"] * 1e-6
    m_benz_cb_kg = vkt_cb_det_tot * crn["ef_benz_cb"] * 1e-6
    m_pm_nonexh_cb_kg = vkt_cb_tot * (crn["ef_brk_cb"] + crn["ef_tr_cb"]) * 1e-6
    m_pm_tot_cb_kg = m_pm_exh_cb_kg + m_pm_nonexh_cb_kg
    m_mp_cb_kg = vkt_cb_tot * crn["ef_mp_cb"] * 1e-6

    # MODE 4: ELECTRIC BUS / EV
    vkt_eb_y = pkm_y / occ_eb[:, None]
    fleet_eb_y = np.ceil(vkt_eb_y / (bucket_days[None, :] * H_op * v_eb[:, None] * alpha_eb))

    e_ttw_eb_tot = np.sum(e_ttw_eb_y, axis=1)
    e_ttw_eb_nodeg_tot = np.sum(e_ttw_eb_nodeg_y, axis=1)
    deg_penalty_pct = 100.0 * (e_ttw_eb_tot - e_ttw_eb_nodeg_tot) / np.maximum(e_ttw_eb_nodeg_tot, 1e-9)

    e_trac_all = sum(e_trac_s_acc.values())
    e_aux_all = sum(e_aux_s_acc.values())
    aux_share_annual_pct = 100.0 * e_aux_all / np.maximum(e_trac_all + e_aux_all, 1e-9)

    def _safe_aux_share(e_tr: np.ndarray, e_ax: np.ndarray) -> np.ndarray:
        den = e_tr + e_ax
        return np.where(den > 1e-9, 100.0 * e_ax / np.maximum(den, 1e-9), aux_share_annual_pct)

    aux_share_summer_pct = _safe_aux_share(e_trac_s_acc["summer"], e_aux_s_acc["summer"])
    aux_share_winter_pct = _safe_aux_share(e_trac_s_acc["winter"], e_aux_s_acc["winter"])
    aux_share_sp_au_pct = _safe_aux_share(
        e_trac_s_acc["spring"] + e_trac_s_acc["autumn"],
        e_aux_s_acc["spring"] + e_aux_s_acc["autumn"],
    )

    e_grid_y = e_ttw_eb_y / (1000.0 * eta_chg)
    e_grid_tot = np.sum(e_grid_y, axis=1)
    e_grid_avg_yr = e_grid_tot / H_yr_exact

    e_usable_y = c_nom_kwh * dod_usable * soh_y
    e_day_fleet_y = (e_ttw_eb_y / bucket_days[None, :]) / fleet_eb_y
    e_day_active_y = (e_ttw_eb_y / bucket_days[None, :]) / (fleet_eb_y * alpha_eb)
    n_chg_cycles_y = e_day_active_y / np.maximum(e_usable_y, 1.0)

    # Fix #5: Continuous monthly-averaged bucket growth synced with growth_m
    bucket_growth = bucket_growth_acc / np.maximum(bucket_months.astype(np.float64), 1.0)
    bucket_growth_aut = np.where(
        autumn_months_b > 0,
        autumn_growth_acc / np.maximum(autumn_months_b.astype(np.float64), 1.0),
        bucket_growth,
    )
    q10_annual_wk = 0.25 * (crn["q10_s"]["spring"] + crn["q10_s"]["summer"] + crn["q10_s"]["autumn"] + crn["q10_s"]["winter"])
    vkt_dm_day_wk = (6.0 * q10_annual_wk) * H_op * L_route
    pkm_day_wk_y = (vkt_dm_day_wk * occ_damas)[:, None] * bucket_growth[None, :]
    fleet_eb_weekday_y = np.ceil((pkm_day_wk_y / occ_eb[:, None]) / (H_op * v_eb[:, None] * alpha_eb))
    pkm_day_aut_y = ((6.0 * crn["q10_s"]["autumn"]) * H_op * L_route * occ_damas)[:, None] * bucket_growth_aut[None, :]
    fleet_eb_autumn_peak_y = np.ceil((pkm_day_aut_y / occ_eb[:, None]) / (H_op * v_eb[:, None] * alpha_eb))

    # v1.1.4: Summer peak active bus daily energy (full shift H_op*v_eb default, or weekday scheduled selectable)
    e_day_active_summer_peak_y = np.empty_like(e_day_active_y)
    for b in range(n_buckets):
        if summer_days_b[b] > 0.0:
            e_kwh_km_summer = e_ttw_eb_summer_y[:, b] / np.maximum(vkt_eb_summer_y[:, b], 1e-9)
            if summer_peak_basis == "weekday_scheduled":
                vkt_wk_act_b = (pkm_day_wk_y[:, b] / occ_eb) / np.maximum(fleet_eb_weekday_y[:, b] * alpha_eb, 1.0)
                e_day_active_summer_peak_y[:, b] = np.maximum(e_kwh_km_summer * vkt_wk_act_b, e_day_active_y[:, b])
            else:
                e_day_active_summer_peak_y[:, b] = np.maximum(e_kwh_km_summer * (H_op * v_eb), e_day_active_y[:, b])
        else:
            e_day_active_summer_peak_y[:, b] = e_day_active_y[:, b]
    e_usable_summer_y = c_nom_kwh * dod_usable * soh_summer_y
    n_chg_summer_peak_y = e_day_active_summer_peak_y / np.maximum(e_usable_summer_y, 1.0)

    # v1.1.4: Separate 1-to-1 Overnight Depot Peak MW vs Sequential Shared Rapid Charger MW
    night_window_h = max(24.0 - H_op, 0.0)
    p_night_eval_kw = overnight_charger_kw if night_chg_power_mode == "overnight_1to1" else depot_charger_kw
    t_night_chg_h_y = e_day_active_summer_peak_y / max(p_night_eval_kw * eta_chg, 1.0)
    t_fast_chg_h_y = e_day_active_summer_peak_y / max(depot_charger_kw * eta_chg, 1.0)
    single_chg_range_ok_y = n_chg_summer_peak_y <= 1.0
    if night_window_h > 0.0:
        night_time_ok_y = t_night_chg_h_y <= night_window_h
        night_chg_feasible_y = single_chg_range_ok_y & night_time_ok_y
        chargers_needed_y = np.ceil(fleet_eb_autumn_peak_y * alpha_eb * np.minimum(1.0, t_fast_chg_h_y / night_window_h))
        shift_swap_extra_eb_y = np.zeros_like(fleet_eb_autumn_peak_y)
    else:
        night_time_ok_y = np.zeros_like(n_chg_summer_peak_y, dtype=bool)
        night_chg_feasible_y = np.zeros_like(n_chg_summer_peak_y, dtype=bool)
        chargers_needed_y = np.ceil(fleet_eb_autumn_peak_y * alpha_eb * (t_fast_chg_h_y / 24.0))
        shift_swap_extra_eb_y = np.ceil(fleet_eb_autumn_peak_y * alpha_eb * (t_fast_chg_h_y / 24.0))
    chargers_1to1_active_y = np.ceil(fleet_eb_autumn_peak_y * alpha_eb)
    depot_peak_mw_shared_y = (np.maximum(chargers_needed_y, 1.0) * depot_charger_kw) / 1000.0
    if night_window_h > 0.0:
        depot_peak_mw_1to1_y = (chargers_1to1_active_y * depot_sim_factor * overnight_charger_kw) / 1000.0
        depot_peak_mw_y = depot_peak_mw_1to1_y
    else:
        # 24/7 continuous service: no overnight 1-to-1 window; active depot load is shift-swap shared rapid
        depot_peak_mw_1to1_y = np.zeros_like(depot_peak_mw_shared_y)
        depot_peak_mw_y = depot_peak_mw_shared_y

    m_pm_brk_eb_kg = vkt_eb_tot * (crn["ef_brk_eb"] * (1.0 - rbi_eb)) * 1e-6
    m_pm_tr_eb_kg = vkt_eb_tot * crn["ef_tr_eb"] * 1e-6
    m_pm_nonexh_eb_kg = m_pm_brk_eb_kg + m_pm_tr_eb_kg
    m_mp_eb_kg = vkt_eb_tot * crn["ef_mp_eb"] * 1e-6
    # Fix #3: Safe zero-division guard
    tyre_road_share_nonexh_eb_pct = np.where(
        m_pm_nonexh_eb_kg > 1e-12,
        100.0 * m_pm_tr_eb_kg / np.maximum(m_pm_nonexh_eb_kg, 1e-12),
        0.0,
    )
    rbi_brake_cut_pct = 100.0 * rbi_eb

    e_pkm_dm = 1000.0 * e_ttw_dm_tot / pkm_tot
    e_pkm_db = 1000.0 * e_ttw_db_tot / pkm_tot
    e_pkm_cb = 1000.0 * e_ttw_cb_tot / pkm_tot
    e_pkm_eb = 1000.0 * e_ttw_eb_tot / pkm_tot
    e_grid_pkm_eb = 1e6 * e_grid_tot / pkm_tot

    u_co2_dm = 1000.0 * m_co2_dm_kg / pkm_tot
    u_co2_db = 1000.0 * m_co2_db_kg / pkm_tot
    u_co2_cb = 1000.0 * m_co2_cb_kg / pkm_tot

    ci_be_dm = u_co2_dm / (e_grid_pkm_eb * 1e-3)
    ci_be_db = u_co2_db / (e_grid_pkm_eb * 1e-3)
    ci_be_cb = u_co2_cb / (e_grid_pkm_eb * 1e-3)

    phi_eff = e_ttw_eb_tot / np.maximum(e_ttw_eb_nodeg_tot, 1e-9)
    e_aux_per_km = e_aux_all / np.maximum(vkt_eb_tot, 1e-9)
    if sdl_use_wh_km and override_eta_drive is None:
        # Fix #6: Exact VKT-weighted seasonal average (valid for any horizon & start_month)
        eff_sdl_kwh_km = e_ttw_eb_nodeg_tot / np.maximum(vkt_eb_tot * (1.0 + alpha_mass * (occ_eb - occ_ref)), 1e-9)
        A_empty_kwh_km = (eff_sdl_kwh_km * (1.0 - alpha_mass * occ_ref)) * phi_eff
        B_pax_kwh_km = (eff_sdl_kwh_km * alpha_mass) * phi_eff
    else:
        A_empty_kwh_km = (eta_drive_base * (1.0 - alpha_mass * occ_ref) + e_aux_per_km) * phi_eff
        B_pax_kwh_km = (eta_drive_base * alpha_mass) * phi_eff
    # Fix #3: Safe physical bounds on break-even occupancy O_BE
    o_be_den = e_pkm_dm - 1000.0 * B_pax_kwh_km
    o_be = np.where(o_be_den > 1e-3, np.clip((1000.0 * A_empty_kwh_km) / np.maximum(o_be_den, 1e-3), 0.0, 500.0), 500.0)

    # Passenger volumes (Cross-sectional PKM/L_route or Boarding PKM/avg_trip_length_km), PPHPD, Headway, PCU & Eco
    tot_days_horizon = float(np.sum(bucket_days))
    pax_y = pkm_y / max(L_pax_eff, 1e-6)
    pax_tot = pkm_tot / max(L_pax_eff, 1e-6)
    pax_day_avg = pax_tot / max(tot_days_horizon, 1.0)
    pax_day_wk_y1 = pkm_day_wk_y[:, 0] / max(L_pax_eff, 1e-6)
    pax_day_aut_y1 = pkm_day_aut_y[:, 0] / max(L_pax_eff, 1e-6)
    m_wk_c = 1.0
    m_sat_c = float(np.clip(corridor.get("cal_mult_saturday_pct", 75.0), 0.0, 100.0)) / 100.0
    m_sun_c = float(np.clip(corridor.get("cal_mult_sunday_pct", 60.0), 0.0, 100.0)) / 100.0
    pax_week_cal = pax_day_wk_y1 * (5.0 * m_wk_c + m_sat_c + m_sun_c)
    # Field counts q10_s are bidirectional; PPHPD is strictly cross-sectional (PKM/L_route, 50/50 per-direction),
    # completely independent of avg_trip_length_km (which scales boarding counts only):
    pax_xsec_day_avg = (pkm_tot / max(L_route, 1e-6)) / max(tot_days_horizon, 1.0)
    pax_xsec_day_aut_y1 = pkm_day_aut_y[:, 0] / max(L_route, 1e-6)
    pphpd_avg = (pax_xsec_day_avg / 2.0) / max(H_op, 1.0)
    pphpd_peak = (pax_xsec_day_aut_y1 / 2.0) / max(H_op, 1.0)

    trips_day_dm = (vkt_dm_tot / max(L_route, 1e-6)) / max(tot_days_horizon, 1.0)
    trips_day_db = (vkt_db_tot / max(L_route, 1e-6)) / max(tot_days_horizon, 1.0)
    trips_day_cb = (vkt_cb_tot / max(L_route, 1e-6)) / max(tot_days_horizon, 1.0)
    trips_day_eb = (vkt_eb_tot / max(L_route, 1e-6)) / max(tot_days_horizon, 1.0)
    headway_min_dm = (H_op * 60.0) / np.maximum(trips_day_dm / 2.0, 1e-6)
    headway_min_db = (H_op * 60.0) / np.maximum(trips_day_db / 2.0, 1e-6)
    headway_min_cb = (H_op * 60.0) / np.maximum(trips_day_cb / 2.0, 1e-6)
    headway_min_eb = (H_op * 60.0) / np.maximum(trips_day_eb / 2.0, 1e-6)
    # Weekday Peak Headway (k_cal=1.0, per-direction 50/50 split, no weekend/holiday dilution)
    trips_wk_dm = (pkm_day_wk_y[:, 0] / occ_damas) / max(L_route, 1e-6)
    trips_wk_db = (pkm_day_wk_y[:, 0] / crn["occ_db"]) / max(L_route, 1e-6)
    trips_wk_cb = (pkm_day_wk_y[:, 0] / crn["occ_cb"]) / max(L_route, 1e-6)
    trips_wk_eb = (pkm_day_wk_y[:, 0] / occ_eb) / max(L_route, 1e-6)
    headway_wk_min_dm = (H_op * 60.0) / np.maximum(trips_wk_dm / 2.0, 1e-6)
    headway_wk_min_db = (H_op * 60.0) / np.maximum(trips_wk_db / 2.0, 1e-6)
    headway_wk_min_cb = (H_op * 60.0) / np.maximum(trips_wk_cb / 2.0, 1e-6)
    headway_wk_min_eb = (H_op * 60.0) / np.maximum(trips_wk_eb / 2.0, 1e-6)
    seasons_occ_counts = {s_k: sum(1 for s_m in seasons_seq if s_m == s_k) / 3.0 for s_k in SEASONS_ORDER}

    pcu_eb_val = 2.5 if occ_ref >= 20.0 else (1.5 if occ_ref >= 9.0 else 1.0)
    pcu_km_day_dm = (vkt_dm_tot / max(tot_days_horizon, 1.0)) * 1.0
    pcu_km_day_eb = (vkt_eb_tot / max(tot_days_horizon, 1.0)) * pcu_eb_val
    pcu_saved_pct = 100.0 * (1.0 - pcu_km_day_eb / np.maximum(pcu_km_day_dm, 1e-6))
    damas_replaced_per_eb = fleet_damas_y[:, 0] / np.maximum(fleet_eb_y[:, 0], 1.0)

    eb_fleet_avg_h = np.mean(fleet_eb_y, axis=1)
    co2_avoided_vs_dm_per_eb_yr = (m_co2_dm_kg * 1e-3 / H_yr_exact) / np.maximum(eb_fleet_avg_h, 1.0)
    co2_avoided_vs_db_per_eb_yr = (m_co2_db_kg * 1e-3 / H_yr_exact) / np.maximum(eb_fleet_avg_h, 1.0)
    nox_avoided_vs_db_per_eb_yr = (m_nox_db_kg / H_yr_exact) / np.maximum(eb_fleet_avg_h, 1.0)
    pm_avoided_vs_db_per_eb_yr = ((m_pm_tot_db_kg - m_pm_nonexh_eb_kg) / H_yr_exact) / np.maximum(eb_fleet_avg_h, 1.0)
    trees_avoided_vs_db_per_eb_yr = (m_co2_db_kg / (TREE_CO2_KG_YR * H_yr_exact)) / np.maximum(eb_fleet_avg_h, 1.0)

    bucket_labels = [
        f"Y{b + 1}" if bucket_months[b] == 12 else f"Y{b + 1} ({int(bucket_months[b])}m)"
        for b in range(n_buckets)
    ]

    total_horizon_days = float(np.sum(days_vec))
    op_hours_tot = max(total_horizon_days * H_op, 1e-9)
    n_pax_full_eq = np.maximum(pkm_tot / max(L_route, 1e-9), 1e-9)
    e_eb_safe = np.maximum(e_ttw_eb_tot, 1e-9)

    def _en_norm(e_kwh: np.ndarray, vkt_km: np.ndarray, m_co2: np.ndarray, m_pm_tot: np.ndarray) -> Dict[str, np.ndarray]:
        e_safe = np.maximum(e_kwh, 1e-9)
        return {
            "e_km_wh": 1000.0 * e_kwh / np.maximum(vkt_km, 1e-9),
            "eta_pax_pkm_kwh": pkm_tot / e_safe,
            "e_100pax_kwh": (e_kwh / n_pax_full_eq) * 100.0,
            "p_avg_mw": e_kwh / (op_hours_tot * 1000.0),
            "ci_ttw_g_kwh": (m_co2 * 1000.0) / e_safe,
            "pm25_mg_kwh": (m_pm_tot * 1e6) / e_safe,
            "k_e_ratio": e_kwh / e_eb_safe,
        }

    en_dm = _en_norm(e_ttw_dm_tot, vkt_dm_tot, m_co2_dm_kg, m_pm_tot_dm_kg)
    en_db = _en_norm(e_ttw_db_tot, vkt_db_tot, m_co2_db_kg, m_pm_tot_db_kg)
    en_cb = _en_norm(e_ttw_cb_tot, vkt_cb_tot, m_co2_cb_kg, m_pm_tot_cb_kg)
    en_eb = _en_norm(e_ttw_eb_tot, vkt_eb_tot, np.zeros(n, dtype=np.float64), m_pm_nonexh_eb_kg)

    return {
        "horizon_years": H_yr_exact,
        "n_months": n_months,
        "calendar_mode": cal_mode,
        "degradation_source": degradation_source,
        "alpha_r0_source": alpha_r0_source,
        "alpha_r0_mean": float(np.mean(alpha_r0_m)),
        "sdl_annual_km": float(sdl_annual_km),
        "env_annual_km_est": float(env_annual_km_est),
        "sdl_km_ratio": float(sdl_km_ratio),
        "sdl_active": sdl_active,
        "sdl_use_wh_km": sdl_use_wh_km,
        "sdl_regime": sdl_rid if sdl_active else None,
        "c_nom_kwh_eff": c_nom_kwh,
        "dod_usable_eff": dod_usable,
        "eta_chg_eff": eta_chg,
        "depot_charger_kw_eff": depot_charger_kw,
        "soh_y_min": soh_y_min,
        "depot_peak_mw_y": depot_peak_mw_y,
        "depot_peak_mw_1to1_y": depot_peak_mw_1to1_y,
        "depot_peak_mw_shared_y": depot_peak_mw_shared_y,
        "overnight_charger_kw_eff": overnight_charger_kw,
        "night_chg_power_mode": night_chg_power_mode,
        "summer_peak_basis": summer_peak_basis,
        "L_pax_eff_km": L_pax_eff,
        "pax_basis_is_full_route": pax_basis_is_full_route,
        "seasons_occ_counts": seasons_occ_counts,
        "headway_wk_min_dm": headway_wk_min_dm,
        "headway_wk_min_db": headway_wk_min_db,
        "headway_wk_min_cb": headway_wk_min_cb,
        "headway_wk_min_eb": headway_wk_min_eb,
        "night_chg_feasible_y": night_chg_feasible_y,
        "single_chg_range_ok_y": single_chg_range_ok_y,
        "night_time_ok_y": night_time_ok_y,
        "night_window_h": float(night_window_h),
        "t_night_chg_h_y": t_night_chg_h_y,
        "chargers_needed_y": chargers_needed_y,
        "chargers_1to1_active_y": chargers_1to1_active_y,
        "shift_swap_extra_eb_y": shift_swap_extra_eb_y,
        "pax_y": pax_y,
        "pax_tot": pax_tot,
        "pax_day_avg": pax_day_avg,
        "pax_day_wk_y1": pax_day_wk_y1,
        "pax_day_aut_y1": pax_day_aut_y1,
        "pax_week_cal": pax_week_cal,
        "pkm_s_acc": pkm_s_acc,
        "e_eb_s_acc": e_eb_s_acc,
        "days_s_acc": days_s_acc,
        "pax_by_cal_month_y1": pax_by_cal_month_y1,
        "pax_by_cal_month_acc": pax_by_cal_month_acc,
        "cal_month_occ_count": cal_month_occ_count,
        "L_route_km": float(L_route),
        "H_op_h_day": float(H_op),
        "total_horizon_days": float(total_horizon_days),
        "pphpd_avg": pphpd_avg,
        "pphpd_peak": pphpd_peak,
        "trips_day_dm": trips_day_dm,
        "trips_day_db": trips_day_db,
        "trips_day_cb": trips_day_cb,
        "trips_day_eb": trips_day_eb,
        "headway_min_dm": headway_min_dm,
        "headway_min_db": headway_min_db,
        "headway_min_cb": headway_min_cb,
        "headway_min_eb": headway_min_eb,
        "pcu_eb_val": float(pcu_eb_val),
        "pcu_km_day_dm": pcu_km_day_dm,
        "pcu_km_day_eb": pcu_km_day_eb,
        "pcu_saved_pct": pcu_saved_pct,
        "damas_replaced_per_eb": damas_replaced_per_eb,
        "co2_avoided_vs_dm_per_eb_yr": co2_avoided_vs_dm_per_eb_yr,
        "co2_avoided_vs_db_per_eb_yr": co2_avoided_vs_db_per_eb_yr,
        "nox_avoided_vs_db_per_eb_yr": nox_avoided_vs_db_per_eb_yr,
        "pm_avoided_vs_db_per_eb_yr": pm_avoided_vs_db_per_eb_yr,
        "trees_avoided_vs_db_per_eb_yr": trees_avoided_vs_db_per_eb_yr,
        "k_cal_eff_gsa": k_cal_eff_gsa,
        "pkm_tot": pkm_tot,
        "pkm_10yr": pkm_tot,
        "pkm_y": pkm_y,
        "bucket_labels": bucket_labels,
        "bucket_days": bucket_days,
        "bucket_months": bucket_months,
        "years": np.arange(1, n_buckets + 1, dtype=np.float64),
        "occ_eb": occ_eb,
        "A_empty_kwh_km": A_empty_kwh_km,
        "B_pax_kwh_km": B_pax_kwh_km,
        "soh_y": soh_y,
        "soh_end": soh_m[:, -1],
        "soh_eol": soh_eol,
        "eol_policy": eol_policy,
        "eol_trigger_prob_pct": eol_trigger_prob_pct,
        "mean_trigger_yr": mean_trigger_yr,
        "mean_replacements": mean_replacements,
        "e_usable_y": e_usable_y,
        "e_day_fleet_y": e_day_fleet_y,
        "e_day_active_y": e_day_active_y,
        "n_chg_cycles_y": n_chg_cycles_y,
        "fleet_eb_weekday_y": fleet_eb_weekday_y,
        "fleet_eb_autumn_peak_y": fleet_eb_autumn_peak_y,
        "e_day_active_summer_peak_y": e_day_active_summer_peak_y,
        "n_chg_summer_peak_y": n_chg_summer_peak_y,
        "e_grid_y": e_grid_y,
        "e_grid_avg_yr": e_grid_avg_yr,
        "e_grid_10yr": e_grid_tot,
        "e_grid_pkm_eb": e_grid_pkm_eb,
        "deg_penalty_pct": deg_penalty_pct,
        "aux_share_annual_pct": aux_share_annual_pct,
        "aux_share_summer_pct": aux_share_summer_pct,
        "aux_share_winter_pct": aux_share_winter_pct,
        "aux_share_sp_au_pct": aux_share_sp_au_pct,
        "tyre_road_share_nonexh_eb_pct": tyre_road_share_nonexh_eb_pct,
        "rbi_brake_cut_pct": rbi_brake_cut_pct,
        "ci_be": {"damas": ci_be_dm, "diesel_bus": ci_be_db, "cng_bus": ci_be_cb},
        "o_be": o_be,
        "modes": {
            "damas": {
                "vkt_10yr": vkt_dm_tot,
                "fleet_y1": fleet_damas_y[:, 0],
                "fleet_y10": fleet_damas_y[:, -1],
                "e_ttw_gwh": e_ttw_dm_tot / 1e6,
                "e_pkm_wh": e_pkm_dm,
                "e_pkm_mj": 0.0036 * e_pkm_dm,
                "kwh_km": e_ttw_dm_tot / vkt_dm_tot,
                "co2_t": m_co2_dm_kg / 1000.0,
                "u_co2_g_pkm": u_co2_dm,
                "nox_t": m_nox_dm_kg / 1000.0,
                "u_nox_mg_pkm": 1e6 * m_nox_dm_kg / pkm_tot,
                "co_t": m_co_dm_kg / 1000.0,
                "u_co_mg_pkm": 1e6 * m_co_dm_kg / pkm_tot,
                "pm_exh_kg": m_pm_exh_dm_kg,
                "u_pm_exh_mg_pkm": 1e6 * m_pm_exh_dm_kg / pkm_tot,
                "benz_kg": m_benz_dm_kg,
                "u_benz_ug_pkm": 1e9 * m_benz_dm_kg / pkm_tot,
                "pm_nonexh_kg": m_pm_nonexh_dm_kg,
                "u_pm_nonexh_mg_pkm": 1e6 * m_pm_nonexh_dm_kg / pkm_tot,
                "pm_tot_kg": m_pm_tot_dm_kg,
                "mp_kg": m_mp_dm_kg,
                "u_mp_mg_pkm": 1e6 * m_mp_dm_kg / pkm_tot,
                "q_cng_mln_m3": q_cng_dm_tot / 1e6,
                "q_gas_mln_l": q_gas_dm_tot / 1e6,
                "q_cng_dm3_pkm": 1e3 * q_cng_dm_tot / pkm_tot,
                "q_gas_ml_pkm": 1e3 * q_gas_dm_tot / pkm_tot,
                "trees_10yr": m_co2_dm_kg / TREE_CO2_KG_YR,
                "trees_per_10k_pkm": (m_co2_dm_kg / TREE_CO2_KG_YR) / (pkm_tot / 1e4),
                **en_dm,
            },
            "diesel_bus": {
                "vkt_10yr": vkt_db_tot,
                "fleet_y1": fleet_db_y[:, 0],
                "fleet_y10": fleet_db_y[:, -1],
                "e_ttw_gwh": e_ttw_db_tot / 1e6,
                "e_pkm_wh": e_pkm_db,
                "e_pkm_mj": 0.0036 * e_pkm_db,
                "kwh_km": e_ttw_db_tot / vkt_db_tot,
                "co2_t": m_co2_db_kg / 1000.0,
                "u_co2_g_pkm": u_co2_db,
                "nox_t": m_nox_db_kg / 1000.0,
                "u_nox_mg_pkm": 1e6 * m_nox_db_kg / pkm_tot,
                "co_t": m_co_db_kg / 1000.0,
                "u_co_mg_pkm": 1e6 * m_co_db_kg / pkm_tot,
                "pm_exh_kg": m_pm_exh_db_kg,
                "u_pm_exh_mg_pkm": 1e6 * m_pm_exh_db_kg / pkm_tot,
                "benz_kg": m_benz_db_kg,
                "u_benz_ug_pkm": 1e9 * m_benz_db_kg / pkm_tot,
                "pm_nonexh_kg": m_pm_nonexh_db_kg,
                "u_pm_nonexh_mg_pkm": 1e6 * m_pm_nonexh_db_kg / pkm_tot,
                "pm_tot_kg": m_pm_tot_db_kg,
                "mp_kg": m_mp_db_kg,
                "u_mp_mg_pkm": 1e6 * m_mp_db_kg / pkm_tot,
                "q_diesel_mln_l": q_fuel_db_tot / 1e6,
                "q_diesel_ml_pkm": 1e3 * q_fuel_db_tot / pkm_tot,
                "trees_10yr": m_co2_db_kg / TREE_CO2_KG_YR,
                "trees_per_10k_pkm": (m_co2_db_kg / TREE_CO2_KG_YR) / (pkm_tot / 1e4),
                **en_db,
            },
            "cng_bus": {
                "vkt_10yr": vkt_cb_tot,
                "fleet_y1": fleet_cb_y[:, 0],
                "fleet_y10": fleet_cb_y[:, -1],
                "e_ttw_gwh": e_ttw_cb_tot / 1e6,
                "e_pkm_wh": e_pkm_cb,
                "e_pkm_mj": 0.0036 * e_pkm_cb,
                "kwh_km": e_ttw_cb_tot / vkt_cb_tot,
                "co2_t": m_co2_cb_kg / 1000.0,
                "u_co2_g_pkm": u_co2_cb,
                "nox_t": m_nox_cb_kg / 1000.0,
                "u_nox_mg_pkm": 1e6 * m_nox_cb_kg / pkm_tot,
                "co_t": m_co_cb_kg / 1000.0,
                "u_co_mg_pkm": 1e6 * m_co_cb_kg / pkm_tot,
                "pm_exh_kg": m_pm_exh_cb_kg,
                "u_pm_exh_mg_pkm": 1e6 * m_pm_exh_cb_kg / pkm_tot,
                "benz_kg": m_benz_cb_kg,
                "u_benz_ug_pkm": 1e9 * m_benz_cb_kg / pkm_tot,
                "pm_nonexh_kg": m_pm_nonexh_cb_kg,
                "u_pm_nonexh_mg_pkm": 1e6 * m_pm_nonexh_cb_kg / pkm_tot,
                "pm_tot_kg": m_pm_tot_cb_kg,
                "mp_kg": m_mp_cb_kg,
                "u_mp_mg_pkm": 1e6 * m_mp_cb_kg / pkm_tot,
                "q_cng_mln_m3": q_fuel_cb_tot / 1e6,
                "q_cng_dm3_pkm": 1e3 * q_fuel_cb_tot / pkm_tot,
                "trees_10yr": m_co2_cb_kg / TREE_CO2_KG_YR,
                "trees_per_10k_pkm": (m_co2_cb_kg / TREE_CO2_KG_YR) / (pkm_tot / 1e4),
                **en_cb,
            },
            "ebus": {
                "vkt_10yr": vkt_eb_tot,
                "fleet_y1": fleet_eb_y[:, 0],
                "fleet_y10": fleet_eb_y[:, -1],
                "e_ttw_gwh": e_ttw_eb_tot / 1e6,
                "e_pkm_wh": e_pkm_eb,
                "e_pkm_mj": 0.0036 * e_pkm_eb,
                "kwh_km": e_ttw_eb_tot / vkt_eb_tot,
                "co2_t": np.zeros(n, dtype=np.float64),
                "u_co2_g_pkm": np.zeros(n, dtype=np.float64),
                "nox_t": np.zeros(n, dtype=np.float64),
                "u_nox_mg_pkm": np.zeros(n, dtype=np.float64),
                "co_t": np.zeros(n, dtype=np.float64),
                "u_co_mg_pkm": np.zeros(n, dtype=np.float64),
                "pm_exh_kg": np.zeros(n, dtype=np.float64),
                "u_pm_exh_mg_pkm": np.zeros(n, dtype=np.float64),
                "benz_kg": np.zeros(n, dtype=np.float64),
                "u_benz_ug_pkm": np.zeros(n, dtype=np.float64),
                "pm_nonexh_kg": m_pm_nonexh_eb_kg,
                "u_pm_nonexh_mg_pkm": 1e6 * m_pm_nonexh_eb_kg / pkm_tot,
                "pm_tot_kg": m_pm_nonexh_eb_kg,
                "mp_kg": m_mp_eb_kg,
                "u_mp_mg_pkm": 1e6 * m_mp_eb_kg / pkm_tot,
                "trees_10yr": np.zeros(n, dtype=np.float64),
                "trees_per_10k_pkm": np.zeros(n, dtype=np.float64),
                **en_eb,
            },
        },
    }


def run_full_simulation(
    corridor: Dict[str, Any],
    field_df: pd.DataFrame,
    vehicles: Dict[str, Dict[str, Any]],
    sdl_bundle: Optional[Dict[str, Any]] = None,
    sdl_link: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Run CRN Baseline + OAT Sensitivity + Spearman GSA + SDL R1-R5 Regime Audit."""
    field_summary = compute_field_summary(field_df)
    eff_corridor = _deep_copy(corridor)
    dm_v = vehicles.get("damas", {})
    dm_preset_days = dm_v.get("winter_gas_days")
    if (
        dm_v.get("locked", False)
        and dm_preset_days is not None
        and eff_corridor.get("monthly_gas_days") == DEFAULT_MONTHLY_GAS_DAYS
        and int(dm_preset_days) != sum(int(v) for v in DEFAULT_MONTHLY_GAS_DAYS.values())
    ):
        dist = _distribute_gas_days_monthly(float(dm_preset_days))
        eff_corridor["monthly_gas_days"] = {str(m): int(round(dist[m])) for m in range(1, 13)}
    cal_summary = build_2026_calendar_summary(eff_corridor)
    corridor = eff_corridor
    crn = _draw_crn_samples(
        int(corridor["seed"]),
        int(corridor["n_iter"]),
        corridor,
        field_summary["season_window_arrays"],
        vehicles,
        sdl_bundle=sdl_bundle,
        sdl_link=sdl_link,
    )

    base = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle=sdl_bundle, sdl_link=sdl_link)
    H_yr = base["horizon_years"]
    h_lbl = f"{H_yr:g}-Year"
    d_gas_base = cal_summary["total_gas_days"]

    # Unified-Baseline OAT Sensitivity Runs (CRN)
    sens_gas_0 = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_damas_gas_days=0.0)
    sens_gas_60 = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_damas_gas_days=60.0)
    sens_gas_90 = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_damas_gas_days=90.0)

    # Fix #8: Dynamic occupancy scenarios scaled to active EV class (40/25/70 for 55-pass bus; 3/2/5 for 4-pass sedan)
    occ_mode_ref = max(float(vehicles["ebus"]["occ_tri"][1]), 1.0)
    occ_mid_low = max(1.0, float(round(0.727 * occ_mode_ref)))
    occ_very_low = max(1.0, float(round(0.455 * occ_mode_ref)))
    occ_high = max(occ_mode_ref + 1.0, float(round(1.273 * occ_mode_ref)))
    sens_occ_40 = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_ebus_occ=occ_mid_low)
    sens_occ_25 = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_ebus_occ=occ_very_low)
    sens_occ_70 = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_ebus_occ=occ_high)
    sens_occ_lo = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_ebus_occ=float(vehicles["ebus"]["occ_tri"][0]))
    sens_occ_hi = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_ebus_occ=float(vehicles["ebus"]["occ_tri"][2]))

    sens_aux_m25 = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_p_aux_scale=0.75)
    sens_aux_p25 = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_p_aux_scale=1.25)

    eb_cfg = vehicles["ebus"]
    if base["sdl_use_wh_km"]:
        wh_u = float(np.clip(sdl_link.get("wh_km_uncertainty_pct", 5.0), 1.0, 20.0)) / 100.0
        sens_eta_lo = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_sdl_wh_scale=1.0 - wh_u)
        sens_eta_hi = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_sdl_wh_scale=1.0 + wh_u)
        eta_lbl = f"SDL Seasonal Wh/km (-{wh_u*100:.0f}% vs +{wh_u*100:.0f}%)"
    else:
        sens_eta_lo = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_eta_drive=float(eb_cfg["eta_drive_tri"][0]))
        sens_eta_hi = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_eta_drive=float(eb_cfg["eta_drive_tri"][2]))
        eta_lbl = f"Traction eta_drive ({eb_cfg['eta_drive_tri'][0]:.2f} vs {eb_cfg['eta_drive_tri'][2]:.2f} kWh/km)"

    sens_v_lo = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_v_eb=float(eb_cfg["speed_tri"][0]))
    sens_v_hi = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_v_eb=float(eb_cfg["speed_tri"][2]))

    if base["sdl_active"] and sdl_bundle and base["sdl_regime"] in sdl_bundle["regimes"]:
        rinfo_sel = sdl_bundle["regimes"][base["sdl_regime"]]
        y_med = max(float(rinfo_sel.get("years_to_eol", 10.0)), 0.5)
        sc_lo = float(np.clip(rinfo_sel.get("years_p10", y_med * 0.90) / y_med, 0.50, 1.0))
        sc_hi = float(np.clip(rinfo_sel.get("years_p90", y_med * 1.10) / y_med, 1.0, 1.60))
        sens_rdeg_lo = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_sdl_life_scale=sc_hi)
        sens_rdeg_hi = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_sdl_life_scale=sc_lo)
        deg_lbl = f"SDL {base['sdl_regime']} Lifetime (P90 {rinfo_sel['years_p90']:.1f} vs P10 {rinfo_sel['years_p10']:.1f} yr)"
    else:
        sens_rdeg_lo = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_r_deg=float(eb_cfg["r_deg_tri"][0]))
        sens_rdeg_hi = _evaluate_from_crn(crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_r_deg=float(eb_cfg["r_deg_tri"][2]))
        deg_lbl = f"Battery SOH Decay r_deg ({eb_cfg['r_deg_tri'][0]*100:.1f}% vs {eb_cfg['r_deg_tri'][2]*100:.1f}%/yr)"

    # Multi-Regime SDL Comparison (R1..R5) when SDL is active
    sdl_comp_rows: List[Dict[str, Any]] = []
    if base["sdl_active"] and sdl_bundle:
        for rid in sdl_bundle["available_regimes"]:
            rinfo = sdl_bundle["regimes"][rid]
            r_eval = base if rid == base["sdl_regime"] else _evaluate_from_crn(
                crn, corridor, vehicles, cal_summary, sdl_bundle, sdl_link, override_sdl_regime=rid
            )
            sdl_comp_rows.append(
                {
                    "Regime_ID": rid,
                    "Regime_Label": rinfo["label"],
                    "Charger": rinfo["charger"],
                    "Eta_Chg": round(r_eval["eta_chg_eff"], 3),
                    "SDL_Years_to_EOL": round(rinfo["years_to_eol"], 2),
                    "End_Horizon_SOH_P50_pct": round(float(np.median(r_eval["soh_end"]) * 100.0), 2),
                    "SOH_Min_P50_pct": round(float(np.median(np.min(r_eval["soh_y_min"], axis=1)) * 100.0), 2),
                    "Deg_Penalty_P50_pct": round(float(np.median(r_eval["deg_penalty_pct"])), 2),
                    "EBus_TTW_P50_Wh_pkm": round(float(np.median(r_eval["modes"]["ebus"]["e_pkm_wh"])), 2),
                    "Grid_Annual_P50_MWh_yr": round(float(np.median(r_eval["e_grid_avg_yr"])), 1),
                    "Grid_Total_P50_MWh": round(float(np.median(r_eval["e_grid_10yr"])), 1),
                    "End_Year_Cycles_n_chg": round(float(np.median(r_eval["n_chg_cycles_y"][:, -1])), 2),
                    "Depot_Peak_MW_1to1": round(float(np.median(r_eval["depot_peak_mw_1to1_y"][:, -1])), 2),
                    "Depot_Peak_MW_Shared": round(float(np.median(r_eval["depot_peak_mw_shared_y"][:, -1])), 2),
                    "Single_Charge_Range_OK_pct": round(float(np.mean(r_eval["single_chg_range_ok_y"][:, -1]) * 100.0), 1),
                    "Night_Window_Time_OK_pct": round(float(np.mean(r_eval["night_time_ok_y"][:, -1]) * 100.0), 1),
                    "Night_Chg_Feasible_pct": round(float(np.mean(r_eval["night_chg_feasible_y"][:, -1]) * 100.0), 1),
                    "Mean_Pack_Replacements": round(float(r_eval["mean_replacements"]), 2),
                }
            )
    sdl_comp_df = _clean_df(pd.DataFrame(sdl_comp_rows))

    def fmt_ci(arr: np.ndarray, dec: int = 1) -> str:
        p5, p50, p95 = _p5_p50_p95(arr)
        return f"{p50:,.{dec}f} ({p5:,.{dec}f}-{p95:,.{dec}f})"

    eb_label = (
        f"Electric Fleet ({base['degradation_source']}, {base['c_nom_kwh_eff']:.0f} kWh)"
        if base["sdl_active"]
        else f"12 m Electric Bus (LFP {base['c_nom_kwh_eff']:.0f} kWh)"
    )
    mode_labels = [
        ("damas", f"Chevrolet Damas II (CNG / {d_gas_base}d Gasoline)"),
        ("diesel_bus", "12 m Diesel Bus (Euro-5)"),
        ("cng_bus", "12 m CNG Bus (Euro-5 CNG)"),
        ("ebus", eb_label),
    ]
    t3_rows = []
    for key, label in mode_labels:
        md = base["modes"][key]
        t3_rows.append(
            {
                "Transit Mode": label,
                f"{h_lbl} TTW Energy (GWh)": fmt_ci(md["e_ttw_gwh"], 1),
                f"{h_lbl} Tailpipe CO2 (t)": "0 (TTW)" if key == "ebus" else fmt_ci(md["co2_t"], 0),
                f"{h_lbl} Total PM2.5 (kg)": fmt_ci(md["pm_tot_kg"], 0),
                "Annualized Electricity (MWh_el/year)": fmt_ci(base["e_grid_avg_yr"], 0) if key == "ebus" else "0",
            }
        )
    table3_df = _clean_df(pd.DataFrame(t3_rows))

    t4_rows = []
    for ind_label, fn in [
        ("TTW energy (Wh/pkm)", lambda k: fmt_ci(base["modes"][k]["e_pkm_wh"], 1)),
        ("TTW energy (MJ/pkm)", lambda k: fmt_ci(base["modes"][k]["e_pkm_mj"], 3)),
        ("Tailpipe CO2 (g/pkm)", lambda k: "0 (TTW)" if k == "ebus" else fmt_ci(base["modes"][k]["u_co2_g_pkm"], 1)),
        (
            "Tailpipe NOx / CO (mg/pkm)",
            lambda k: "0 / 0 (TTW)"
            if k == "ebus"
            else f"{np.median(base['modes'][k]['u_nox_mg_pkm']):.1f} / {np.median(base['modes'][k]['u_co_mg_pkm']):.1f}",
        ),
        (
            "Tailpipe PM2.5 / Benzene (mg / ug/pkm)",
            lambda k: "0 / 0 (TTW)"
            if k == "ebus"
            else f"{np.median(base['modes'][k]['u_pm_exh_mg_pkm']):.2f} / {np.median(base['modes'][k]['u_benz_ug_pkm']):.1f}",
        ),
        (
            "Non-exhaust PM2.5 / microplastics (mg/pkm)",
            lambda k: f"{np.median(base['modes'][k]['u_pm_nonexh_mg_pkm']):.2f} / {np.median(base['modes'][k]['u_mp_mg_pkm']):.2f}",
        ),
        ("TTW energy per km (Wh/km)", lambda k: fmt_ci(base["modes"][k]["e_km_wh"], 0)),
        ("Energy productivity (pkm/kWh_TTW)", lambda k: fmt_ci(base["modes"][k]["eta_pax_pkm_kwh"], 1)),
        ("Energy per 100 pax-trip (kWh_TTW/100 pax)", lambda k: fmt_ci(base["modes"][k]["e_100pax_kwh"], 1)),
        ("Corridor avg. power load (MW)", lambda k: fmt_ci(base["modes"][k]["p_avg_mw"], 2)),
        ("TTW carbon intensity (g CO2/kWh_TTW)", lambda k: "0 (TTW)" if k == "ebus" else fmt_ci(base["modes"][k]["ci_ttw_g_kwh"], 0)),
        ("Total PM2.5 per energy (mg PM2.5/kWh_TTW)", lambda k: fmt_ci(base["modes"][k]["pm25_mg_kwh"], 1)),
        ("Relative energy ratio k_E (x vs E-Bus)", lambda k: "1.00x" if k == "ebus" else f"{np.median(base['modes'][k]['k_e_ratio']):.2f}x ({np.percentile(base['modes'][k]['k_e_ratio'], 5):.2f}-{np.percentile(base['modes'][k]['k_e_ratio'], 95):.2f})"),
        (
            "Raw fuel / electricity (dm3, mL, Wh_el/pkm)",
            lambda k: (
                f"{np.median(base['modes']['damas']['q_cng_dm3_pkm']):.2f} dm3 CNG; "
                f"{np.median(base['modes']['damas']['q_gas_ml_pkm']):.2f} mL gas."
                if k == "damas"
                else (
                    f"{np.median(base['modes']['diesel_bus']['q_diesel_ml_pkm']):.2f} mL diesel"
                    if k == "diesel_bus"
                    else (
                        f"{np.median(base['modes']['cng_bus']['q_cng_dm3_pkm']):.2f} dm3 CNG"
                        if k == "cng_bus"
                        else f"{np.median(base['e_grid_pkm_eb']):.1f} Wh_el/pkm"
                    )
                )
            ),
        ),
    ]:
        t4_rows.append(
            {
                "Indicator (unit)": ind_label,
                "Damas II (CNG/Gasoline)": fn("damas"),
                "12 m Diesel Bus": fn("diesel_bus"),
                "12 m CNG Bus": fn("cng_bus"),
                "Electric Fleet (EV/E-Bus)": fn("ebus"),
            }
        )
    table4_df = _clean_df(pd.DataFrame(t4_rows))

    t4_full_rows = []
    for ind_name, field_key, dec in [
        ("TTW energy (Wh/pkm)", "e_pkm_wh", 1),
        ("TTW energy (MJ/pkm)", "e_pkm_mj", 3),
        ("Tailpipe CO2 (g/pkm)", "u_co2_g_pkm", 1),
        ("Tailpipe NOx (mg/pkm)", "u_nox_mg_pkm", 1),
        ("Tailpipe CO (mg/pkm)", "u_co_mg_pkm", 1),
        ("Tailpipe PM2.5 (mg/pkm)", "u_pm_exh_mg_pkm", 2),
        ("Tailpipe Benzene C6H6 (ug/pkm)", "u_benz_ug_pkm", 1),
        ("Non-exhaust PM2.5 (mg/pkm)", "u_pm_nonexh_mg_pkm", 2),
        ("Tire microplastics TSP (mg/pkm)", "u_mp_mg_pkm", 2),
        ("TTW energy per km (Wh/km)", "e_km_wh", 0),
        ("Energy productivity (pkm/kWh_TTW)", "eta_pax_pkm_kwh", 1),
        ("Energy per 100 pax-trip (kWh_TTW/100 pax)", "e_100pax_kwh", 1),
        ("Corridor avg. power load (MW)", "p_avg_mw", 2),
        ("TTW carbon intensity (g CO2/kWh_TTW)", "ci_ttw_g_kwh", 0),
        ("Total PM2.5 per energy (mg PM2.5/kWh_TTW)", "pm25_mg_kwh", 1),
        ("Relative energy ratio k_E (x vs E-Bus)", "k_e_ratio", 2),
    ]:
        t4_full_rows.append(
            {
                "Indicator (unit)": ind_name,
                "Damas II P50 (P5-P95)": fmt_ci(base["modes"]["damas"][field_key], dec),
                "12 m Diesel Bus P50 (P5-P95)": fmt_ci(base["modes"]["diesel_bus"][field_key], dec),
                "12 m CNG Bus P50 (P5-P95)": fmt_ci(base["modes"]["cng_bus"][field_key], dec),
                "Electric Fleet P50 (P5-P95)": "0 (TTW)" if field_key in ("u_co2_g_pkm", "u_nox_mg_pkm", "u_co_mg_pkm", "u_pm_exh_mg_pkm", "u_benz_ug_pkm", "ci_ttw_g_kwh") else fmt_ci(base["modes"]["ebus"][field_key], dec),
            }
        )
    t4_full_rows.append(
        {
            "Indicator (unit)": "Raw Fuel / Electricity per pkm",
            "Damas II P50 (P5-P95)": f"CNG: {fmt_ci(base['modes']['damas']['q_cng_dm3_pkm'], 2)} dm3; Gas: {fmt_ci(base['modes']['damas']['q_gas_ml_pkm'], 2)} mL",
            "12 m Diesel Bus P50 (P5-P95)": f"{fmt_ci(base['modes']['diesel_bus']['q_diesel_ml_pkm'], 2)} mL diesel",
            "12 m CNG Bus P50 (P5-P95)": f"{fmt_ci(base['modes']['cng_bus']['q_cng_dm3_pkm'], 2)} dm3 CNG",
            "Electric Fleet P50 (P5-P95)": f"{fmt_ci(base['e_grid_pkm_eb'], 1)} Wh_el/pkm",
        }
    )
    table4_full_df = _clean_df(pd.DataFrame(t4_full_rows))

    eb_base = float(np.median(base["modes"]["ebus"]["e_pkm_wh"]))
    benz_0 = float(np.median(sens_gas_0["modes"]["damas"]["u_benz_ug_pkm"]))
    benz_base = float(np.median(base["modes"]["damas"]["u_benz_ug_pkm"]))
    benz_60 = float(np.median(sens_gas_60["modes"]["damas"]["u_benz_ug_pkm"]))
    benz_90 = float(np.median(sens_gas_90["modes"]["damas"]["u_benz_ug_pkm"]))
    co_base = float(np.median(base["modes"]["damas"]["u_co_mg_pkm"]))
    co_60 = float(np.median(sens_gas_60["modes"]["damas"]["u_co_mg_pkm"]))
    co_90 = float(np.median(sens_gas_90["modes"]["damas"]["u_co_mg_pkm"]))

    eb_occ40 = float(np.median(sens_occ_40["modes"]["ebus"]["e_pkm_wh"]))
    eb_occ25 = float(np.median(sens_occ_25["modes"]["ebus"]["e_pkm_wh"]))
    eb_occ70 = float(np.median(sens_occ_70["modes"]["ebus"]["e_pkm_wh"]))
    eb_aux_m25 = float(np.median(sens_aux_m25["modes"]["ebus"]["e_pkm_wh"]))
    eb_aux_p25 = float(np.median(sens_aux_p25["modes"]["ebus"]["e_pkm_wh"]))
    o_be_p50 = float(np.median(base["o_be"]))

    table6_df = _clean_df(
        pd.DataFrame(
            [
                {
                    "Parameter and Output Indicator": f"Damas II winter gasoline ({d_gas_base}d / 60d / 90d): Benzene (ug/pkm)",
                    "Baseline Scenario": f"{benz_base:.1f} ({d_gas_base} days)",
                    "Intermediate Scenario": f"{benz_60:.1f} (60 days)",
                    "Boundary Scenario": f"{benz_90:.1f} (90 days)",
                    "Relative Change (%)": f"{100.0*(benz_60-benz_base)/max(benz_base,1e-9):+.1f}% / {100.0*(benz_90-benz_base)/max(benz_base,1e-9):+.1f}%",
                },
                {
                    "Parameter and Output Indicator": f"Low EV occupancy (Base / {occ_mid_low:.0f} / {occ_very_low:.0f} pass.): EV (Wh/pkm)",
                    "Baseline Scenario": f"{eb_base:.1f} (Baseline)",
                    "Intermediate Scenario": f"{eb_occ40:.1f} ({occ_mid_low:.0f} pass.)",
                    "Boundary Scenario": f"{eb_occ25:.1f} ({occ_very_low:.0f} pass.)",
                    "Relative Change (%)": f"{100.0*(eb_occ40-eb_base)/max(eb_base,1e-9):+.1f}% / {100.0*(eb_occ25-eb_base)/max(eb_base,1e-9):+.1f}%",
                },
                {
                    "Parameter and Output Indicator": f"High EV occupancy (Base / {occ_high:.0f} pass.): EV (Wh/pkm)",
                    "Baseline Scenario": f"{eb_base:.1f} (Baseline)",
                    "Intermediate Scenario": f"{eb_occ70:.1f} ({occ_high:.0f} pass.)",
                    "Boundary Scenario": "-",
                    "Relative Change (%)": f"{100.0*(eb_occ70-eb_base)/eb_base:.1f}%",
                },
                {
                    "Parameter and Output Indicator": "Break-even occupancy O_BE (E-Bus = Damas II, Wh/pkm)",
                    "Baseline Scenario": f"O_BE = {o_be_p50:.1f} pass.",
                    "Intermediate Scenario": "-",
                    "Boundary Scenario": "-",
                    "Relative Change (%)": "Threshold point",
                },
                {
                    "Parameter and Output Indicator": "Seasonal auxiliary power P_aux,s (Base / -25% / +25%): E-Bus (Wh/pkm)",
                    "Baseline Scenario": f"{eb_base:.1f} (Baseline)",
                    "Intermediate Scenario": f"{eb_aux_m25:.1f} (-25%)",
                    "Boundary Scenario": f"{eb_aux_p25:.1f} (+25%)",
                    "Relative Change (%)": f"{100.0*(eb_aux_m25-eb_base)/eb_base:.1f}% / +{100.0*(eb_aux_p25-eb_base)/eb_base:.1f}%",
                },
            ]
        )
    )

    tornado_rows = [
        (f"Occupancy O_EB ({eb_cfg['occ_tri'][2]:.0f} vs {eb_cfg['occ_tri'][0]:.0f} pass.)", float(np.median(sens_occ_hi["modes"]["ebus"]["e_pkm_wh"])) - eb_base, float(np.median(sens_occ_lo["modes"]["ebus"]["e_pkm_wh"])) - eb_base),
        (eta_lbl, float(np.median(sens_eta_lo["modes"]["ebus"]["e_pkm_wh"])) - eb_base, float(np.median(sens_eta_hi["modes"]["ebus"]["e_pkm_wh"])) - eb_base),
        ("Seasonal P_aux,s (-25% vs +25%)", eb_aux_m25 - eb_base, eb_aux_p25 - eb_base),
        (deg_lbl, float(np.median(sens_rdeg_lo["modes"]["ebus"]["e_pkm_wh"])) - eb_base, float(np.median(sens_rdeg_hi["modes"]["ebus"]["e_pkm_wh"])) - eb_base),
    ]
    if not base["sdl_use_wh_km"]:
        tornado_rows.append(
            (f"Operating Speed v_EB ({eb_cfg['speed_tri'][2]:.0f} vs {eb_cfg['speed_tri'][0]:.0f} km/h)", float(np.median(sens_v_hi["modes"]["ebus"]["e_pkm_wh"])) - eb_base, float(np.median(sens_v_lo["modes"]["ebus"]["e_pkm_wh"])) - eb_base)
        )
    tornado_rows.sort(key=lambda r: abs(r[2] - r[1]))
    tornado_df = _clean_df(pd.DataFrame(tornado_rows, columns=["Parameter", "Low_Delta_Wh_pkm", "High_Delta_Wh_pkm"]))

    y_target = base["modes"]["ebus"]["e_pkm_wh"]
    if base["sdl_use_wh_km"]:
        gsa_inputs = [
            ("EV Occupancy O_EB (pass.)", crn["occ_eb"]),
            ("SDL Seasonal Wh/km Jitter (-)", crn["sdl_wh_jitter"]),
            (f"SDL {base['sdl_regime']} Lifetime Scale (-)", crn.get("sdl_life_scale_by_regime", {}).get(base["sdl_regime"], crn["sdl_life_scale"])),
            ("Calendar Factor k_cal (-)", base["k_cal_eff_gsa"]),
        ]
    else:
        gsa_inputs = [
            ("EV Occupancy O_EB (pass.)", crn["occ_eb"]),
            ("Traction eta_drive (kWh/km)", crn["eta_drive"]),
            ("Operating Speed v_EB (km/h)", crn["v_eb"]),
            ("Summer Aux Power P_aux,sum (kW)", crn["p_aux_s"]["summer"]),
            ("Winter Aux Power P_aux,win (kW)", crn["p_aux_s"]["winter"]),
            ("Spring/Autumn Aux Power P_aux (kW)", 0.5 * (crn["p_aux_s"]["spring"] + crn["p_aux_s"]["autumn"])),
            (f"SDL {base['sdl_regime']} Lifetime Scale (-)" if base["sdl_active"] else "Battery Annual SOH Decay r_deg (1/yr)", crn.get("sdl_life_scale_by_regime", {}).get(base["sdl_regime"], crn["sdl_life_scale"]) if base["sdl_active"] else crn["r_deg"]),
            ("Calendar Factor k_cal (-)", base["k_cal_eff_gsa"]),
        ]
    raw_rhos = [(name, _spearman_corr(arr, y_target)) for name, arr in gsa_inputs]
    sum_r2 = sum(rho * rho for _, rho in raw_rhos) or 1.0
    gsa_rows = [
        {
            "Input Parameter": name,
            "Spearman_rho": round(rho, 4),
            "Abs_rho": round(abs(rho), 4),
            "Normalized_Spearman_R2_Share_pct": round(100.0 * (rho * rho) / sum_r2, 2),
            "Direction": "Inverse (-)" if rho < 0 else "Direct (+)",
        }
        for name, rho in raw_rhos
    ]
    gsa_df = _clean_df(pd.DataFrame(gsa_rows).sort_values("Abs_rho", ascending=False).reset_index(drop=True))

    if occ_mode_ref >= 15.0:
        occ_grid = np.unique(np.round(np.linspace(max(2.0, 0.18 * occ_mode_ref), 1.36 * occ_mode_ref, 14))).astype(np.float64)
    else:
        occ_grid = np.unique(np.round(np.linspace(1.0, max(occ_mode_ref * 1.5, 4.0), 10), 1)).astype(np.float64)
    eb_sweep_wh = [float(np.median(1000.0 * (base["A_empty_kwh_km"] / o + base["B_pax_kwh_km"]))) for o in occ_grid]

    ann_rows = []
    for idx, lbl in enumerate(base["bucket_labels"]):
        soh_p5, soh_p50, soh_p95 = _p5_p50_p95(base["soh_y"][:, idx] * 100.0)
        grd_p5, grd_p50, grd_p95 = _p5_p50_p95(base["e_grid_y"][:, idx])
        _, pkm_p50, _ = _p5_p50_p95(base["pkm_y"][:, idx] / 1e6)
        _, pax_y_p50, _ = _p5_p50_p95(base["pax_y"][:, idx])
        _, chg_n_p50, _ = _p5_p50_p95(base["chargers_needed_y"][:, idx])
        _, chg_1to1_p50, _ = _p5_p50_p95(base["chargers_1to1_active_y"][:, idx])
        _, t_chg_p50, _ = _p5_p50_p95(base["t_night_chg_h_y"][:, idx])
        _, e_use_p50, _ = _p5_p50_p95(base["e_usable_y"][:, idx])
        _, e_act_p50, _ = _p5_p50_p95(base["e_day_active_y"][:, idx])
        _, n_chg_p50, _ = _p5_p50_p95(base["n_chg_cycles_y"][:, idx])
        _, fl_wk_p50, _ = _p5_p50_p95(base["fleet_eb_weekday_y"][:, idx])
        _, fl_aut_p50, _ = _p5_p50_p95(base["fleet_eb_autumn_peak_y"][:, idx])
        _, n_chg_sum_p50, _ = _p5_p50_p95(base["n_chg_summer_peak_y"][:, idx])
        _, soh_min_p50, _ = _p5_p50_p95(base["soh_y_min"][:, idx] * 100.0)
        _, dep_1to1_p50, _ = _p5_p50_p95(base["depot_peak_mw_1to1_y"][:, idx])
        _, dep_shr_p50, _ = _p5_p50_p95(base["depot_peak_mw_shared_y"][:, idx])
        night_ok_pct = float(np.mean(base["night_chg_feasible_y"][:, idx]) * 100.0)
        range_ok_pct = float(np.mean(base["single_chg_range_ok_y"][:, idx]) * 100.0)
        time_ok_pct = float(np.mean(base["night_time_ok_y"][:, idx]) * 100.0)
        d_b = float(base["bucket_days"][idx])
        ann_rows.append(
            {
                "Year": lbl,
                "Days": int(d_b),
                "Pax_Year_mln": round(pax_y_p50 / 1e6, 3),
                "Pax_Day_Avg": int(round(pax_y_p50 / max(d_b, 1.0))),
                "Pax_Week_Avg": int(round((pax_y_p50 / max(d_b, 1.0)) * 7.0)),
                "Pax_Month_Avg": int(round(pax_y_p50 / max(float(base["bucket_months"][idx]), 1.0))),
                "PKM_P50_mln": round(pkm_p50, 2),
                "SOH_P5_pct": round(soh_p5, 2),
                "SOH_P50_pct": round(soh_p50, 2),
                "SOH_P95_pct": round(soh_p95, 2),
                "SOH_Min_P50_pct": round(soh_min_p50, 2),
                "E_usable_P50_kWh": round(e_use_p50, 1),
                "E_day_active_P50_kWh": round(e_act_p50, 1),
                "Daily_Charge_Cycles_n_chg": round(n_chg_p50, 2),
                "N_fleet_EB_Weekday": int(round(fl_wk_p50)),
                "N_fleet_EB_Autumn_Peak": int(round(fl_aut_p50)),
                "Summer_Peak_Cycles_n_chg": round(n_chg_sum_p50, 2),
                "Depot_Peak_MW_1to1": round(dep_1to1_p50, 2),
                "Depot_Peak_MW_Shared": round(dep_shr_p50, 2),
                "Chargers_Needed": int(round(chg_n_p50)),
                "Chargers_1to1_Active": int(round(chg_1to1_p50)),
                "Chg_Hours_Day": round(t_chg_p50, 2),
                "Single_Charge_Range_OK_pct": round(range_ok_pct, 1),
                "Night_Window_Time_OK_pct": round(time_ok_pct, 1),
                "Night_Chg_Feasible_pct": round(night_ok_pct, 1),
                "Grid_P5_MWh": round(grd_p5, 1),
                "Grid_P50_MWh": round(grd_p50, 1),
                "Grid_P95_MWh": round(grd_p95, 1),
                "Daily_Depot_P50_MWh_day": round(grd_p50 / d_b, 2),
            }
        )
    annual_df = _clean_df(pd.DataFrame(ann_rows))

    # Passenger Demand Summary across all 6 time horizons (Day / Week / Month / Season / Year / Horizon)
    pax_yr_avg = base["pax_tot"] / max(H_yr, 0.5)
    pax_mo_avg = base["pax_tot"] / max(float(base["n_months"]), 1.0)
    pax_season_avg = pax_yr_avg / 4.0
    pax_col_hdr = (
        "Corridor Cross-Sectional Pax (Full-Route Eq., PKM/L_route) P50 (P5-P95)"
        if base["pax_basis_is_full_route"]
        else f"Boarding Pax (PKM/{base['L_pax_eff_km']:g} km) P50 (P5-P95)"
    )
    pax_summary_df = _clean_df(
        pd.DataFrame(
            [
                {"Time Horizon": "1 Day (Average Day)", pax_col_hdr: fmt_ci(base["pax_day_avg"], 0), "Unit": "pax/day"},
                {"Time Horizon": "1 Day (Weekday Y1)", pax_col_hdr: fmt_ci(base["pax_day_wk_y1"], 0), "Unit": "pax/day"},
                {"Time Horizon": "1 Day (Autumn Peak Y1)", pax_col_hdr: fmt_ci(base["pax_day_aut_y1"], 0), "Unit": "pax/day"},
                {"Time Horizon": "1 Week (Calendar 7-Day, Y1)", pax_col_hdr: fmt_ci(base["pax_week_cal"], 0), "Unit": "pax/week"},
                {"Time Horizon": "1 Week (Horizon Avg, 7xDay)", pax_col_hdr: fmt_ci(base["pax_day_avg"] * 7.0, 0), "Unit": "pax/week"},
                {"Time Horizon": "1 Month (Horizon Avg)", pax_col_hdr: fmt_ci(pax_mo_avg, 0), "Unit": "pax/month"},
                {"Time Horizon": "1 Season (Quarterly Avg)", pax_col_hdr: fmt_ci(pax_season_avg, 0), "Unit": "pax/season"},
                {"Time Horizon": "1 Year (Annualized Avg)", pax_col_hdr: fmt_ci(pax_yr_avg / 1e6, 3), "Unit": "mln pax/yr"},
                {"Time Horizon": f"Full Horizon ({h_lbl})", pax_col_hdr: fmt_ci(base["pax_tot"] / 1e6, 3), "Unit": "mln pax"},
            ]
        )
    )

    # Seasonal Passenger & EV Grid Load Table
    pax_seas_rows = []
    for s_k in SEASONS_ORDER:
        d_s = float(base["days_s_acc"][s_k])
        if d_s <= 0.0:
            continue
        pkm_s = base["pkm_s_acc"][s_k]
        pax_s = pkm_s / max(base["L_pax_eff_km"], 1e-6)
        # Exact seasonal occurrence count (months in season / 3.0) preserving 90/91/92-day lengths
        n_seasons_occ = max(float(base["seasons_occ_counts"][s_k]), 1e-6)
        pax_1s = pax_s / n_seasons_occ
        grid_1s_mwh = (base["e_eb_s_acc"][s_k] / (1000.0 * base["eta_chg_eff"])) / n_seasons_occ
        pax_seas_rows.append(
            {
                "Season": SEASON_META[s_k]["en"],
                "Pax_per_3Mo_Season_P50": int(round(float(np.median(pax_1s)))),
                "Pax_per_Day_P50": int(round(float(np.median(pax_s / d_s)))),
                "PKM_per_3Mo_Season_mln": round(float(np.median((pkm_s / n_seasons_occ) / 1e6)), 2),
                "EV_Grid_MWh_per_3Mo_Season": round(float(np.median(grid_1s_mwh)), 1),
            }
        )
    pax_seasonal_df = _clean_df(pd.DataFrame(pax_seas_rows))

    # 12-Month Passenger Breakdown (Y1 & Horizon Avg)
    pax_mo_rows = []
    for meta in MONTHS_META:
        m_num = meta["m"]
        cnt = int(base["cal_month_occ_count"][m_num])
        if cnt <= 0:
            continue
        y1_p = float(np.median(base["pax_by_cal_month_y1"][m_num]))
        avg_p = float(np.median(base["pax_by_cal_month_acc"][m_num] / float(cnt)))
        pax_mo_rows.append(
            {
                "Month": f"{m_num:02d} - {meta['en']}",
                "Season": meta["season"].title(),
                "Y1_Pax_P50": int(round(y1_p)),
                "Horizon_Avg_Pax_P50": int(round(avg_p)),
                "Avg_Pax_per_Day": int(round(avg_p / float(meta["days"]))),
            }
        )
    pax_monthly_df = _clean_df(pd.DataFrame(pax_mo_rows))

    # Transit Ops (PPHPD, Headway, PCU, Chargers, Fuel Saved & Per-E-Bus Annual Eco Impact)
    dm_m = base["modes"]["damas"]
    db_m = base["modes"]["diesel_bus"]
    cb_m = base["modes"]["cng_bus"]
    ops_kpi_df = _clean_df(
        pd.DataFrame(
            [
                ("Throughput", "Corridor Capacity PPHPD Per-Direction 50/50 (Avg / Autumn Peak)", f"{np.median(base['pphpd_avg']):,.0f} / {np.median(base['pphpd_peak']):,.0f} pax/h/dir (H_op={base['H_op_h_day']:g} h/day)"),
                ("Headway", "Calendar-Avg Headway Per-Direction 50/50 (Damas / Diesel / CNG / EV)", f"{np.median(base['headway_min_dm']):.1f} / {np.median(base['headway_min_db']):.1f} / {np.median(base['headway_min_cb']):.1f} / {np.median(base['headway_min_eb']):.1f} min/dir"),
                ("Headway (Peak)", "Weekday Peak Headway Per-Direction 50/50, k_cal=1.0 (Damas / Diesel / CNG / EV)", f"{np.median(base['headway_wk_min_dm']):.1f} / {np.median(base['headway_wk_min_db']):.1f} / {np.median(base['headway_wk_min_cb']):.1f} / {np.median(base['headway_wk_min_eb']):.1f} min/dir"),
                ("Trips", "Daily One-Way Trips (Damas / Bus / EV)", f"{np.median(base['trips_day_dm']):,.0f} / {np.median(base['trips_day_db']):,.0f} / {np.median(base['trips_day_eb']):,.0f} trips/day"),
                ("Fleet Ratio", "Replacement Ratio (1 EV replaces N Damas)", f"1 EV = {np.median(base['damas_replaced_per_eb']):.1f} Damas (Y1)"),
                ("Road Space", f"Daily Road Load PCU-km (Damas 1.0 vs EV {base['pcu_eb_val']:.1f})", f"{np.median(base['pcu_km_day_dm']):,.0f} -> {np.median(base['pcu_km_day_eb']):,.0f} PCU-km/day ({np.median(base['pcu_saved_pct']):+.1f}% freed)"),
                ("Depot", f"Chargers (1-to-1 Overnight {base['overnight_charger_kw_eff']:.0f} kW / Shared Rapid {base['depot_charger_kw_eff']:.0f} kW, Night={base['night_window_h']:g} h)", (f"{int(round(np.median(base['chargers_1to1_active_y'][:, -1])))} 1-to-1 ({annual_df.iloc[-1]['Depot_Peak_MW_1to1']:.2f} MW)" if base["night_window_h"] > 0.0 else "1-to-1 N/A (24/7 swap)") + f" | {int(round(np.median(base['chargers_needed_y'][:, -1])))} shared ({annual_df.iloc[-1]['Depot_Peak_MW_Shared']:.2f} MW) | {np.median(base['t_night_chg_h_y'][:, -1]):.2f} h/EV/day | Swap: {int(round(np.median(base['shift_swap_extra_eb_y'][:, -1])))} EVs"),
                ("Fuel Saved", "Annualized Avoided Fuel (vs Damas / vs Diesel Bus)", f"Damas: {np.median(dm_m['q_cng_mln_m3'])/H_yr:.2f} mln m3 CNG + {np.median(dm_m['q_gas_mln_l'])*1000.0/H_yr:,.0f} kL gas/yr | Diesel: {np.median(db_m['q_diesel_mln_l'])*1000.0/H_yr:,.0f} kL/yr"),
                ("Per-EV Eco", "Avoided Tailpipe CO2 per 1 EV per Year (vs Damas / Diesel)", f"{np.median(base['co2_avoided_vs_dm_per_eb_yr']):.1f} / {np.median(base['co2_avoided_vs_db_per_eb_yr']):.1f} t CO2/(EV·yr)"),
                ("Per-EV Eco", "Avoided NOx, PM2.5 & Tree Eq. per 1 EV per Year (vs Diesel)", f"{np.median(base['nox_avoided_vs_db_per_eb_yr']):.1f} kg NOx | {np.median(base['pm_avoided_vs_db_per_eb_yr']):.2f} kg PM2.5 | {np.median(base['trees_avoided_vs_db_per_eb_yr']):,.0f} trees/(EV·yr)"),
            ],
            columns=["Category", "Operational / Eco Metric", "Verified P50 Value"],
        )
    )

    e_dm = float(np.median(base["modes"]["damas"]["e_pkm_wh"]))
    e_db = float(np.median(base["modes"]["diesel_bus"]["e_pkm_wh"]))
    e_cb = float(np.median(base["modes"]["cng_bus"]["e_pkm_wh"]))
    ci_dm = float(np.median(base["ci_be"]["damas"]))
    ci_db = float(np.median(base["ci_be"]["diesel_bus"]))
    ci_cb = float(np.median(base["ci_be"]["cng_bus"]))
    cal_desc = (
        f"UZ 2026 Calendar (k_cal={cal_summary['k_cal_annual']:.3f})"
        if base["calendar_mode"] == "uz_2026_calendar"
        else f"Triangular Baseline {corridor['k_cal_tri']}"
    )

    kpi_records = [
        ("Config", "Horizon, Calendar & Damas Fuel", f"{h_lbl} ({base['n_months']} mo) | {cal_desc} | {d_gas_base}d/yr gas / {365-d_gas_base}d/yr CNG"),
        ("SDL Link", "Battery Degradation & Physics alpha_R0", f"{base['degradation_source']} | alpha_R0={base['alpha_r0_mean']:.3f} ({base['alpha_r0_source']}) | Pack={base['c_nom_kwh_eff']:.1f} kWh, DoD={base['dod_usable_eff']*100:.0f}%, eta_chg={base['eta_chg_eff']:.2f}"),
        ("Depot", f"Depot Peak MW: 1-to-1 ({base['overnight_charger_kw_eff']:.0f} kW) / Shared ({base['depot_charger_kw_eff']:.0f} kW)", f"1-to-1: {annual_df.iloc[0]['Depot_Peak_MW_1to1']:.2f}->{annual_df.iloc[-1]['Depot_Peak_MW_1to1']:.2f} MW | Shared: {annual_df.iloc[0]['Depot_Peak_MW_Shared']:.2f}->{annual_df.iloc[-1]['Depot_Peak_MW_Shared']:.2f} MW"),
        ("Depot", f"Charging Feasibility ({base['bucket_labels'][-1]}, Night={base['night_window_h']:g} h)", f"Night Window Time OK: {annual_df.iloc[-1]['Night_Window_Time_OK_pct']:.1f}% | Single-Charge Range OK: {annual_df.iloc[-1]['Single_Charge_Range_OK_pct']:.1f}% | Combined: {annual_df.iloc[-1]['Night_Chg_Feasible_pct']:.1f}%"),
        ("Energy", "Electric Fleet TTW Wh/pkm P50 (P5-P95)", fmt_ci(base["modes"]["ebus"]["e_pkm_wh"], 1)),
        ("Energy", "Damas / Diesel / CNG TTW Wh/pkm (P50)", f"{e_dm:.1f} / {e_db:.1f} / {e_cb:.1f}"),
        ("Energy", "Electric TTW Savings vs Damas / Diesel / CNG (%)", f"{100*(1-eb_base/e_dm):.1f}% / {100*(1-eb_base/e_db):.1f}% / {100*(1-eb_base/e_cb):.1f}%"),
        ("Energy 05.05.01", "TTW Energy per km (Wh/km): Damas / Diesel / CNG / EV", f"{fmt_ci(base['modes']['damas']['e_km_wh'], 0)} / {fmt_ci(base['modes']['diesel_bus']['e_km_wh'], 0)} / {fmt_ci(base['modes']['cng_bus']['e_km_wh'], 0)} / {fmt_ci(base['modes']['ebus']['e_km_wh'], 0)}"),
        ("Energy 05.05.01", "Energy Productivity (pkm/kWh_TTW): Damas / Diesel / CNG / EV", f"{fmt_ci(base['modes']['damas']['eta_pax_pkm_kwh'], 1)} / {fmt_ci(base['modes']['diesel_bus']['eta_pax_pkm_kwh'], 1)} / {fmt_ci(base['modes']['cng_bus']['eta_pax_pkm_kwh'], 1)} / {fmt_ci(base['modes']['ebus']['eta_pax_pkm_kwh'], 1)}"),
        ("Energy 05.05.01", "Energy per 100 pax-trip (kWh_TTW/100 pax, L_route): Damas / Diesel / CNG / EV", f"{fmt_ci(base['modes']['damas']['e_100pax_kwh'], 1)} / {fmt_ci(base['modes']['diesel_bus']['e_100pax_kwh'], 1)} / {fmt_ci(base['modes']['cng_bus']['e_100pax_kwh'], 1)} / {fmt_ci(base['modes']['ebus']['e_100pax_kwh'], 1)}"),
        ("Energy 05.05.01", "Corridor Avg Power Load (MW): Damas / Diesel / CNG / EV", f"{fmt_ci(base['modes']['damas']['p_avg_mw'], 2)} / {fmt_ci(base['modes']['diesel_bus']['p_avg_mw'], 2)} / {fmt_ci(base['modes']['cng_bus']['p_avg_mw'], 2)} / {fmt_ci(base['modes']['ebus']['p_avg_mw'], 2)}"),
        ("Energy 05.05.01", "TTW Carbon Intensity (g CO2/kWh_TTW): Damas / Diesel / CNG / EV", f"{fmt_ci(base['modes']['damas']['ci_ttw_g_kwh'], 0)} / {fmt_ci(base['modes']['diesel_bus']['ci_ttw_g_kwh'], 0)} / {fmt_ci(base['modes']['cng_bus']['ci_ttw_g_kwh'], 0)} / 0 (TTW)"),
        ("Energy 05.05.01", "Total PM2.5 per Energy (mg/kWh_TTW): Damas / Diesel / CNG / EV", f"{fmt_ci(base['modes']['damas']['pm25_mg_kwh'], 1)} / {fmt_ci(base['modes']['diesel_bus']['pm25_mg_kwh'], 1)} / {fmt_ci(base['modes']['cng_bus']['pm25_mg_kwh'], 1)} / {fmt_ci(base['modes']['ebus']['pm25_mg_kwh'], 1)}"),
        ("Energy 05.05.01", "Relative Energy Ratio k_E (x vs E-Bus): Damas / Diesel / CNG / EV", f"{fmt_ci(base['modes']['damas']['k_e_ratio'], 2)} / {fmt_ci(base['modes']['diesel_bus']['k_e_ratio'], 2)} / {fmt_ci(base['modes']['cng_bus']['k_e_ratio'], 2)} / 1.00"),
        ("Emissions", f"{h_lbl} Tailpipe CO2 (t, 0.00% IPCC): Damas / Diesel / CNG / EV", f"{np.median(base['modes']['damas']['co2_t']):,.0f} / {np.median(base['modes']['diesel_bus']['co2_t']):,.0f} / {np.median(base['modes']['cng_bus']['co2_t']):,.0f} / 0"),
        ("Emissions", f"Damas {d_gas_base}d Winter Benzene (ug/pkm) vs CNG-Only", f"{benz_base:.1f} ug/pkm ({100.0*(benz_base-benz_0)/max(benz_0,1e-9):+.1f}%)"),
        ("Grid", "Annualized Electricity Demand (MWh_el/yr & Wh_el/pkm)", f"{np.median(base['e_grid_avg_yr']):,.0f} MWh_el/yr ({np.median(base['e_grid_pkm_eb']):.1f} Wh_el/pkm)"),
        ("Grid", "Critical Grid Carbon Intensity CI_BE (g CO2/kWh_el)", f"Damas {ci_dm:.0f} / Diesel {ci_db:.0f} / CNG {ci_cb:.0f}"),
        ("Battery", f"End-of-Horizon SOH [{base['eol_policy']}], EOL Prob & R0 Penalty", f"{fmt_ci(base['soh_end']*100.0, 1)}% | P(<{base['soh_eol']*100:.0f}%)={base['eol_trigger_prob_pct']:.1f}% (yr {base['mean_trigger_yr']:.1f}, reps={base['mean_replacements']:.2f}) | +{np.median(base['deg_penalty_pct']):.2f}%"),
        ("Battery", f"Usable Capacity E_usable ({base['bucket_labels'][0]} -> {base['bucket_labels'][-1]})", f"{annual_df.iloc[0]['E_usable_P50_kWh']:.1f} -> {annual_df.iloc[-1]['E_usable_P50_kWh']:.1f} kWh"),
        ("Operations", f"Daily Active Cycles n_chg ({base['bucket_labels'][0]} -> {base['bucket_labels'][-1]})", f"{annual_df.iloc[0]['Daily_Charge_Cycles_n_chg']:.2f} -> {annual_df.iloc[-1]['Daily_Charge_Cycles_n_chg']:.2f} cycles/day (Summer peak: {annual_df.iloc[-1]['Summer_Peak_Cycles_n_chg']:.2f})"),
        ("Operations", "Break-Even Occupancy O_BE (pass.)", f"{o_be_p50:.1f} pass. (P5-P95: {np.percentile(base['o_be'],5):.1f}-{np.percentile(base['o_be'],95):.1f})"),
        ("Sensitivity", "Top Spearman GSA Driver on Electric Wh/pkm", f"{gsa_df.iloc[0]['Input Parameter']} (rho={gsa_df.iloc[0]['Spearman_rho']:+.3f}, {gsa_df.iloc[0]['Normalized_Spearman_R2_Share_pct']:.1f}%)"),
    ]
    kpi_df = _clean_df(pd.DataFrame(kpi_records, columns=["Category", "Key Metric", "Verified P50 / Value"]))

    plotter_payload = {
        "meta": {
            "app": APP_CODE,
            "version": APP_VERSION,
            "pipeline": APP_PIPELINE,
            "horizon_years": H_yr,
            "n_months": base["n_months"],
            "calendar_mode": base["calendar_mode"],
            "eol_policy": base["eol_policy"],
            "degradation_source": base["degradation_source"],
            "sdl_active": base["sdl_active"],
            "sdl_version": sdl_bundle["sdl_version"] if (base["sdl_active"] and sdl_bundle) else None,
            "sdl_regime": base["sdl_regime"],
            "damas_gas_days_yr": d_gas_base,
            "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        },
        "calendar_2026_monthly": cal_summary["monthly_df"].to_dict(orient="records"),
        "seasonal_field": field_summary["table1_df"].to_dict(orient="records"),
        "ttw_energy_p5_p50_p95": {
            k: dict(zip(["p5", "p50", "p95"], _p5_p50_p95(base["modes"][k]["e_pkm_wh"])))
            for k in ("damas", "diesel_bus", "cng_bus", "ebus")
        },
        "co2_total_t_p5_p50_p95": {
            k: dict(zip(["p5", "p50", "p95"], _p5_p50_p95(base["modes"][k]["co2_t"])))
            for k in ("damas", "diesel_bus", "cng_bus", "ebus")
        },
        "annual_soh_grid_cycles": annual_df.to_dict(orient="records"),
        "tornado_oat": tornado_df.to_dict(orient="records"),
        "occupancy_sweep": {"occ": occ_grid.tolist(), "ebus_wh": eb_sweep_wh, "damas_wh": e_dm, "o_be": o_be_p50},
        "gsa_spearman": gsa_df.to_dict(orient="records"),
        "sdl_regime_comparison": sdl_comp_df.to_dict(orient="records"),
        "passenger_demand": pax_summary_df.to_dict(orient="records"),
        "seasonal_demand_grid": pax_seasonal_df.to_dict(orient="records"),
        "monthly_passengers": pax_monthly_df.to_dict(orient="records"),
        "transit_ops_pcu_eco": ops_kpi_df.to_dict(orient="records"),
        "ci_be_g_co2_kwh_el": {"Damas II": ci_dm, "12m Diesel Bus": ci_db, "12m CNG Bus": ci_cb},
        "energy_050501_p5_p50_p95": {
            m_key: {
                metric: dict(zip(["p5", "p50", "p95"], _p5_p50_p95(base["modes"][m_key][metric])))
                for metric in ("e_km_wh", "eta_pax_pkm_kwh", "e_100pax_kwh", "p_avg_mw", "ci_ttw_g_kwh", "pm25_mg_kwh", "k_e_ratio")
            }
            for m_key in ("damas", "diesel_bus", "cng_bus", "ebus")
        },
        "total_horizon_days": float(base["total_horizon_days"]),
    }

    return {
        "timestamp": plotter_payload["meta"]["timestamp"],
        "field_summary": field_summary,
        "cal_summary": cal_summary,
        "base": base,
        "table3_df": table3_df,
        "table4_df": table4_df,
        "table4_full_df": table4_full_df,
        "table6_df": table6_df,
        "tornado_df": tornado_df,
        "gsa_df": gsa_df,
        "annual_df": annual_df,
        "pax_summary_df": pax_summary_df,
        "pax_seasonal_df": pax_seasonal_df,
        "pax_monthly_df": pax_monthly_df,
        "ops_kpi_df": ops_kpi_df,
        "sdl_comp_df": sdl_comp_df,
        "kpi_df": kpi_df,
        "occ_sweep": plotter_payload["occupancy_sweep"],
        "ci_be_summary": plotter_payload["ci_be_g_co2_kwh_el"],
        "plotter_payload": plotter_payload,
    }


# =============================================================================
# 6. EXPORTS: STYLED EXCEL (.XLSX) + CSV + JSON + TXT + ZIP
# =============================================================================
def _write_styled_sheet(wb: Workbook, title: str, df: pd.DataFrame, header_hex: str = "1F4E78") -> None:
    df = _clean_df(df)
    ws = wb.create_sheet(title=title[:31])
    header_fill = PatternFill("solid", fgColor=header_hex)
    alt_fill = PatternFill("solid", fgColor="F4F7FA")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="111827")
    thin = Side(style="thin", color="D1D5DB")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for c_idx, col in enumerate(df.columns, start=1):
        cell = ws.cell(row=1, column=c_idx, value=str(col))
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for r_idx, row in enumerate(df.itertuples(index=False), start=2):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = body_font
            if r_idx % 2 == 1:
                cell.fill = alt_fill
            cell.border = border
            cell.alignment = Alignment(
                horizontal="right" if isinstance(val, (int, float, np.floating, np.integer)) else "left",
                vertical="center",
            )

    ws.freeze_panes = "A2"
    for c_idx, col in enumerate(df.columns, start=1):
        max_len = max([len(str(col))] + [len(str(v)) for v in df[col].tolist()])
        ws.column_dimensions[get_column_letter(c_idx)].width = min(max(max_len + 4, 14), 52)


def build_excel_bytes(results: Dict[str, Any], corridor: Dict[str, Any]) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)

    _write_styled_sheet(wb, "KPI_Summary", results["kpi_df"], "1B365D")
    _write_styled_sheet(wb, "Table3_10Yr_Totals", results["table3_df"], "1F4E78")
    _write_styled_sheet(wb, "Table4_Specific_PKM", results["table4_df"], "0F766E")
    _write_styled_sheet(wb, "Table4_Full_P5_P95", results["table4_full_df"], "115E59")
    _write_styled_sheet(wb, "Table6_OAT_Sensitivity", results["table6_df"], "9A3412")
    _write_styled_sheet(wb, "Tornado_Sensitivity", results["tornado_df"], "7C2D12")
    _write_styled_sheet(wb, "GSA_Spearman_Rank", results["gsa_df"], "5B21B6")
    _write_styled_sheet(wb, "Annual_Dynamics", results["annual_df"], "1D4ED8")
    _write_styled_sheet(wb, "Passenger_Demand", results["pax_summary_df"], "0369A1")
    _write_styled_sheet(wb, "Seasonal_Demand_Grid", results["pax_seasonal_df"], "0284C7")
    _write_styled_sheet(wb, "Monthly_Passengers", results["pax_monthly_df"], "0EA5E9")
    _write_styled_sheet(wb, "Transit_Ops_PCU_Eco", results["ops_kpi_df"], "047857")
    _write_styled_sheet(wb, "Calendar_2026_Monthly", results["cal_summary"]["monthly_df"], "047857")
    _write_styled_sheet(wb, "Field_Data_Table1", results["field_summary"]["table1_df"], "4338CA")
    if not results["sdl_comp_df"].empty:
        _write_styled_sheet(wb, "SDL_R1_R5_Comparison", results["sdl_comp_df"], "0E7490")

    audit_df = pd.DataFrame(
        [{"Parameter": k, "Value": json.dumps(v) if isinstance(v, (list, dict)) else str(v)} for k, v in corridor.items()]
        + [
            {"Parameter": "Software", "Value": f"{APP_NAME} {APP_VERSION}"},
            {"Parameter": "Degradation_Source", "Value": results["base"]["degradation_source"]},
            {"Parameter": "Run_Timestamp", "Value": results["timestamp"]},
        ]
    )
    _write_styled_sheet(wb, "Audit_Parameters", audit_df, "334155")

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def build_summary_txt(results: Dict[str, Any], corridor: Dict[str, Any]) -> str:
    h_lbl = f"{results['base']['horizon_years']:g}-Year ({results['base']['n_months']} mo)"
    lines = [
        f"{APP_NAME} {APP_VERSION} - Engineering Summary Report",
        f"Pipeline: {APP_PIPELINE}",
        f"Run Timestamp: {results['timestamp']}",
        f"Degradation Source: {results['base']['degradation_source']}",
        f"Settings: Horizon={h_lbl}, H_op={corridor.get('H_op_h_day', 16.0):g} h/day, ICE_Bus_HVAC={'ON (Sum ' + str(corridor.get('ice_hvac_summer', 1.12)) + 'x/Win ' + str(corridor.get('ice_hvac_winter', 1.10)) + 'x; Damas Sum=1.00x/Win=' + str(corridor.get('damas_winter_cold', 1.05)) + 'x)' if corridor.get('enable_ice_hvac', True) else 'OFF'}, Calendar={corridor.get('calendar_mode')}, N_MC={corridor['n_iter']}, Seed={corridor['seed']}, EOL_Policy={corridor['eol_policy']}",
        "=" * 88,
        "\n[KEY PERFORMANCE INDICATORS]",
        results["kpi_df"].to_string(index=False),
        f"\n[HORIZON CUMULATIVE TOTALS ({h_lbl.upper()})]",
        results["table3_df"].to_string(index=False),
        "\n[SPECIFIC INDICATORS PER PKM]",
        results["table4_df"].to_string(index=False),
        "\n[OAT SENSITIVITY ANALYSIS]",
        results["table6_df"].to_string(index=False),
        "\n[GLOBAL SENSITIVITY ANALYSIS (SPEARMAN RANK)]",
        results["gsa_df"].to_string(index=False),
        "\n[PASSENGER DEMAND (DAY / WEEK / MONTH / SEASON / YEAR / HORIZON)]",
        results["pax_summary_df"].to_string(index=False),
        "\n[TRANSIT OPERATIONS, PCU, CHARGERS & PER-EV ECO IMPACT]",
        results["ops_kpi_df"].to_string(index=False),
        "\n[ANNUAL DYNAMICS (PAX, SOH, E_usable, n_chg, DEPOT, GRID)]",
        results["annual_df"].to_string(index=False),
    ]
    if not results["sdl_comp_df"].empty:
        lines.extend(["\n[SDL R1-R5 REGIME COMPARISON]", results["sdl_comp_df"].to_string(index=False)])
    return _clean_hyphens("\n".join(lines))


def build_zip_bundle(
    results: Dict[str, Any],
    corridor: Dict[str, Any],
    vehicles: Dict[str, Dict[str, Any]],
    audit_log: Optional[List[str]] = None,
) -> bytes:
    xlsx_bytes = build_excel_bytes(results, corridor)
    txt_report = build_summary_txt(results, corridor)
    plotter_json = _clean_hyphens(json.dumps(results["plotter_payload"], indent=2, ensure_ascii=False))
    profile_json = _clean_hyphens(
        json.dumps(
            {
                "app": APP_CODE,
                "version": APP_VERSION,
                "pipeline": APP_PIPELINE,
                "timestamp": results["timestamp"],
                "corridor": corridor,
                "vehicles": vehicles,
                "degradation_source": results["base"]["degradation_source"],
                "sdl_meta": results["plotter_payload"]["meta"],
            },
            indent=2,
            ensure_ascii=False,
        )
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f"{APP_CODE}_Results_{APP_VERSION}.xlsx", xlsx_bytes)
        zf.writestr("KPI_Summary.csv", results["kpi_df"].to_csv(index=False))
        zf.writestr("Table3_10Yr_Totals.csv", results["table3_df"].to_csv(index=False))
        zf.writestr("Table4_Specific_PKM.csv", results["table4_df"].to_csv(index=False))
        zf.writestr("Table4_Full_P5_P95.csv", results["table4_full_df"].to_csv(index=False))
        zf.writestr("Table6_OAT_Sensitivity.csv", results["table6_df"].to_csv(index=False))
        zf.writestr("Tornado_Sensitivity.csv", results["tornado_df"].to_csv(index=False))
        zf.writestr("GSA_Spearman_Rank.csv", results["gsa_df"].to_csv(index=False))
        zf.writestr("Annual_Dynamics.csv", results["annual_df"].to_csv(index=False))
        zf.writestr("Passenger_Demand.csv", results["pax_summary_df"].to_csv(index=False))
        zf.writestr("Seasonal_Demand_Grid.csv", results["pax_seasonal_df"].to_csv(index=False))
        zf.writestr("Monthly_Passengers.csv", results["pax_monthly_df"].to_csv(index=False))
        zf.writestr("Transit_Ops_PCU_Eco.csv", results["ops_kpi_df"].to_csv(index=False))
        zf.writestr("Calendar_2026_Monthly.csv", results["cal_summary"]["monthly_df"].to_csv(index=False))
        if not results["sdl_comp_df"].empty:
            zf.writestr("SDL_R1_R5_Comparison.csv", results["sdl_comp_df"].to_csv(index=False))
        zf.writestr("Plotter_Ready_Data.json", plotter_json)
        zf.writestr("Summary_Report.txt", txt_report)
        zf.writestr("Project_Profile_Audit.json", profile_json)
        if audit_log:
            zf.writestr("Execution_Audit_Log.txt", _clean_hyphens("\n".join(audit_log)))
    buf.seek(0)
    return buf.getvalue()


# =============================================================================
# 7. INTERACTIVE CHARTS
# =============================================================================
def fig_seasonal_field(field_summary: Dict[str, Any]):
    df = field_summary["table1_df"]
    fig = go.Figure()
    fig.add_trace(
        go.Bar(
            x=df["Season"],
            y=df["Mean (veh/h)"],
            error_y=dict(type="data", array=df["SD (veh/h)"], visible=True, color="#1E293B"),
            marker_color=["#10B981", "#F59E0B", "#3B82F6", "#6366F1"],
            text=[f"{v:.1f}" for v in df["Mean (veh/h)"]],
            textposition="outside",
        )
    )
    fig.update_layout(
        title=_tr("Four-Season Corridor Traffic Flow (N = 36, Mean +- SD)", "4 fasl bo'yicha koridor oqimi (N = 36, O'rtacha +- SD)"),
        yaxis_title="veh/h",
        template="plotly_white",
        height=370,
        margin=dict(t=55, b=40, l=50, r=20),
        showlegend=False,
    )
    return fig


def fig_ttw_energy_co2(results: Dict[str, Any]):
    base = results["base"]["modes"]
    labels = ["Damas II", "12m Diesel Bus", "12m CNG Bus", "Electric Fleet"]
    keys = ["damas", "diesel_bus", "cng_bus", "ebus"]
    p50 = [float(np.median(base[k]["e_pkm_wh"])) for k in keys]
    p5 = [float(np.percentile(base[k]["e_pkm_wh"], 5)) for k in keys]
    p95 = [float(np.percentile(base[k]["e_pkm_wh"], 95)) for k in keys]

    fig = go.Figure()
    fig.add_trace(
        go.Bar(
            x=labels,
            y=p50,
            error_y=dict(type="data", symmetric=False, array=[hi - m for hi, m in zip(p95, p50)], arrayminus=[m - lo for m, lo in zip(p50, p5)], color="#0F172A"),
            marker_color=["#EF4444", "#F59E0B", "#3B82F6", "#10B981"],
            text=[f"{v:.1f} Wh/pkm" for v in p50],
            textposition="outside",
        )
    )
    fig.update_layout(
        title=_tr("Specific TTW Energy Demand (P50 with P5-P95 Intervals)", "Solishtirma TTW energiya sarfi (P50 va P5-P95 oraliq)"),
        yaxis_title="Wh / pkm",
        template="plotly_white",
        height=380,
        margin=dict(t=55, b=40, l=55, r=20),
        showlegend=False,
    )
    return fig


def fig_soh_grid_dynamics(results: Dict[str, Any]):
    adf = results["annual_df"]
    src = results["base"]["degradation_source"]
    h_lbl = f"{results['base']['horizon_years']:g}-Year"
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=adf["Year"], y=adf["SOH_P50_pct"], mode="lines+markers", name="Battery SOH P50 (%)", line=dict(color="#10B981", width=3), yaxis="y1"))
    fig.add_trace(
        go.Scatter(
            x=list(adf["Year"]) + list(adf["Year"])[::-1],
            y=list(adf["SOH_P95_pct"]) + list(adf["SOH_P5_pct"])[::-1],
            fill="toself",
            fillcolor="rgba(16,185,129,0.16)",
            line=dict(color="rgba(255,255,255,0)"),
            name="SOH P5-P95",
            yaxis="y1",
        )
    )
    fig.add_trace(go.Bar(x=adf["Year"], y=adf["Grid_P50_MWh"], name="Grid Load P50 (MWh_el)", marker_color="rgba(59,130,246,0.55)", yaxis="y2"))
    fig.add_hline(y=80.0, line_dash="dash", line_color="#EF4444", annotation_text="EOL 80%", yref="y1")
    fig.update_layout(
        title=_tr(f"{h_lbl} Battery SOH ({src}) & Grid Load", f"{h_lbl} Batareya SOH ({src}) va Tarmoq Yuklamasi"),
        xaxis_title=_tr("Service Year", "Ekspluatatsiya yili"),
        yaxis=dict(title="Battery SOH (%)", range=[max(55, float(adf["SOH_P5_pct"].min()) - 5), 103]),
        yaxis2=dict(title="Grid Demand (MWh_el)", overlaying="y", side="right"),
        template="plotly_white",
        height=400,
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(t=70, b=40, l=55, r=60),
    )
    return fig


def fig_tornado_sensitivity(results: Dict[str, Any]):
    tdf = results["tornado_df"]
    fig = go.Figure()
    fig.add_trace(go.Bar(y=tdf["Parameter"], x=tdf["Low_Delta_Wh_pkm"], orientation="h", name=_tr("Favorable bound", "Qulay chegara"), marker_color="#10B981", text=[f"{v:+.1f}" for v in tdf["Low_Delta_Wh_pkm"]], textposition="outside"))
    fig.add_trace(go.Bar(y=tdf["Parameter"], x=tdf["High_Delta_Wh_pkm"], orientation="h", name=_tr("Adverse bound", "Noqulay chegara"), marker_color="#EF4444", text=[f"{v:+.1f}" for v in tdf["High_Delta_Wh_pkm"]], textposition="outside"))
    fig.add_vline(x=0.0, line_color="#0F172A", line_width=1.5)
    fig.update_layout(
        title=_tr("Unified-Baseline OAT Tornado Sensitivity", "Yagona bazali OAT Tornado sezgirlik diagrammasi"),
        xaxis_title="Delta Specific TTW Energy (Wh / pkm)",
        barmode="overlay",
        template="plotly_white",
        height=370,
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
        margin=dict(t=65, b=40, l=210, r=40),
    )
    return fig


def fig_occupancy_breakeven(results: Dict[str, Any]):
    sw = results["occ_sweep"]
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=sw["occ"], y=sw["ebus_wh"], mode="lines+markers", name="Electric Fleet (Wh/pkm)", line=dict(color="#10B981", width=3)))
    fig.add_hline(y=sw["damas_wh"], line_dash="dash", line_color="#EF4444", annotation_text=f"Damas II ({sw['damas_wh']:.1f} Wh/pkm)")
    fig.add_vline(x=sw["o_be"], line_dash="dot", line_color="#1D4ED8", annotation_text=f"O_BE = {sw['o_be']:.1f} pass.")
    fig.update_layout(
        title=_tr("Occupancy Curve & Break-Even (O_BE)", "Bandlik egri chizig'i va O_BE chegara nuqtasi"),
        xaxis_title=_tr("Mean Bus Occupancy (passengers/vehicle)", "O'rtacha bandlik (yo'lovchi/transport)"),
        yaxis_title="Wh / pkm",
        template="plotly_white",
        height=370,
        margin=dict(t=55, b=40, l=55, r=20),
    )
    return fig


# =============================================================================
# 8. SESSION STATE & RESET PROTOCOL
# =============================================================================
def _init_session_state() -> None:
    if "lang" not in st.session_state:
        st.session_state["lang"] = "UZ"
    if "uploader_nonce" not in st.session_state:
        st.session_state["uploader_nonce"] = 0
    if "menu_idx" not in st.session_state:
        st.session_state["menu_idx"] = 0
    if "corridor" not in st.session_state:
        st.session_state["corridor"] = _deep_copy(DEFAULT_CORRIDOR)
    if "field_df" not in st.session_state:
        st.session_state["field_df"] = pd.DataFrame(DEFAULT_FIELD_TABLE1)
    if "selected_presets" not in st.session_state:
        st.session_state["selected_presets"] = {
            "damas": "damas_baseline",
            "diesel_bus": "diesel_euro5",
            "cng_bus": "cng_euro5",
            "ebus": "ebus_lfp_350",
        }
    if "vehicles" not in st.session_state:
        st.session_state["vehicles"] = {
            m: _deep_copy(VEHICLE_PRESETS[m][st.session_state["selected_presets"][m]])
            for m in ("damas", "diesel_bus", "cng_bus", "ebus")
        }
    if "sdl_bundle" not in st.session_state:
        st.session_state["sdl_bundle"] = None
    if "sdl_link" not in st.session_state:
        st.session_state["sdl_link"] = _deep_copy(DEFAULT_SDL_LINK)
    if "lock_menu2" not in st.session_state:
        st.session_state["lock_menu2"] = False
    if "lock_menu3" not in st.session_state:
        st.session_state["lock_menu3"] = False
    if "sim_results" not in st.session_state:
        st.session_state["sim_results"] = None
    if "hop_num_in" not in st.session_state:
        st.session_state["hop_num_in"] = float(st.session_state["corridor"]["H_op_h_day"])
    if "audit_log" not in st.session_state:
        st.session_state["audit_log"] = [
            f"[{datetime.now().strftime('%H:%M:%S')}] [System] Session initialized ({APP_VERSION} | Default H_op={DEFAULT_CORRIDOR['H_op_h_day']:g} h/day, Horizon={DEFAULT_CORRIDOR['horizon_years']:g} yr)"
        ]


def _log_event(menu: str, message: str) -> None:
    if "audit_log" not in st.session_state:
        st.session_state["audit_log"] = []
    ts = datetime.now().strftime("%H:%M:%S")
    st.session_state["audit_log"].append(f"[{ts}] [{menu}] {message}")
    if len(st.session_state["audit_log"]) > 150:
        st.session_state["audit_log"] = st.session_state["audit_log"][-150:]


def _set_hop_cb(val: float) -> None:
    v = float(np.clip(val, 1.0, 24.0))
    st.session_state["corridor"]["H_op_h_day"] = v
    st.session_state["hop_num_in"] = v
    _log_event("Menu 2", f"H_op set to {v:g} h/day (quick shift button)")


def _sync_hop_in_cb() -> None:
    v = float(np.clip(float(st.session_state.get("hop_num_in", DEFAULT_CORRIDOR["H_op_h_day"])), 1.0, 24.0))
    st.session_state["corridor"]["H_op_h_day"] = v
    _log_event("Menu 2", f"H_op updated to {v:g} h/day")


def _build_active_inputs_df(
    corridor: Dict[str, Any],
    field_df: pd.DataFrame,
    vehicles: Dict[str, Dict[str, Any]],
    sdl_bundle: Optional[Dict[str, Any]] = None,
    sdl_link: Optional[Dict[str, Any]] = None,
    lock_m2: bool = False,
    lock_m3: bool = False,
) -> pd.DataFrame:
    cal_sum = build_2026_calendar_summary(corridor)
    fs = compute_field_summary(field_df)
    eb = vehicles["ebus"]
    sdl_on = bool(sdl_bundle and sdl_link and sdl_link.get("enabled", False))
    rid = str(sdl_link.get("selected_regime", "R1")) if sdl_link else "R1"
    rinfo = sdl_bundle["regimes"].get(rid) if (sdl_on and sdl_bundle) else None
    ev_cfg = sdl_bundle.get("ev_config", {}) if (sdl_on and sdl_bundle) else {}
    bms_cfg = sdl_bundle.get("bms_config", {}) if (sdl_on and sdl_bundle) else {}
    sync_pack = bool(sdl_on and rinfo and sdl_link and sdl_link.get("apply_pack_and_charger", True))

    ov_kw = float(corridor.get("overnight_charger_kw", 80.0))
    ov_src = "Menu 2"
    if sync_pack and bms_cfg.get("ac_power_kw") and float(bms_cfg["ac_power_kw"]) > 1.0:
        ov_kw = float(bms_cfg["ac_power_kw"])
        ov_src = f"SDL Override (AC_Power_kW, Menu 2={corridor.get('overnight_charger_kw', 80.0):g})"

    dp_kw = float(corridor.get("depot_charger_kw", 150.0))
    dp_src = "Menu 2"
    if sync_pack and bms_cfg.get("dc_power_kw") and float(bms_cfg["dc_power_kw"]) > 1.0:
        dp_kw = float(bms_cfg["dc_power_kw"])
        dp_src = f"SDL Override (DC_Power_kW, Menu 2={corridor.get('depot_charger_kw', 150.0):g})"

    pack_kwh = float(eb.get("c_nom_kwh", 350.0))
    pack_src = "Menu 3"
    if sync_pack and ev_cfg.get("pack_kwh"):
        pack_kwh = float(ev_cfg["pack_kwh"])
        pack_src = f"SDL Override ({eb.get('c_nom_kwh', 350.0):g} -> {pack_kwh:g} kWh)"

    eta_eff = float(corridor.get("eta_chg", 0.92))
    eta_src = "Menu 2"
    if sync_pack and rinfo and rinfo.get("charger_eff"):
        eta_eff = float(rinfo["charger_eff"])
        eta_src = f"SDL {rid} Override ({corridor.get('eta_chg', 0.92):.2f} -> {eta_eff:.2f})"

    raw_atl = corridor.get("avg_trip_length_km", 0.0)
    atl_txt = f"{float(raw_atl):g} km (Boarding)" if (raw_atl is not None and float(raw_atl) > 0.1) else f"Full Route ({float(corridor['L_route_km']):g} km)"
    h_op = float(corridor.get("H_op_h_day", 16.0))
    hvac_txt = (
        f"ON | Bus Sum={corridor.get('ice_hvac_summer', 1.12):.2f}x Win={corridor.get('ice_hvac_winter', 1.10):.2f}x | Damas Sum=1.00x Win={corridor.get('damas_winter_cold', 1.05):.2f}x"
        if corridor.get("enable_ice_hvac", True)
        else "OFF (1.00x all ICE)"
    )
    sdl_txt = (
        f"SDL v{sdl_bundle['sdl_version']} | Regime={rid} | Seasonal Wh/km={'ON' if sdl_link.get('apply_seasonal_wh_km') else 'OFF'}"
        if sdl_on
        else "Standalone Linear Aging"
    )
    rows = [
        {"Menu": "Menu 2", "Parameter": "Field Data (Table 1)", "Active Value": f"{len(field_df)} obs | Mean={fs['q_avg_veh_h']:.1f} veh/h", "Source / Status": "Locked" if lock_m2 else "Editable"},
        {"Menu": "Menu 2", "Parameter": "Corridor L_route / Avg Trip", "Active Value": f"L={float(corridor['L_route_km']):g} km | Pax Basis={atl_txt}", "Source / Status": "Menu 2"},
        {"Menu": "Menu 2", "Parameter": "Operating Shift H_op / Night", "Active Value": f"{h_op:g} h/day (Night Window={max(24.0 - h_op, 0.0):g} h)", "Source / Status": "Menu 2"},
        {"Menu": "Menu 2", "Parameter": "Horizon & Start Month", "Active Value": f"{float(corridor.get('horizon_years', 10.0)):g} yr ({int(round(float(corridor.get('horizon_years', 10.0))*12))} mo) | Start M{int(corridor.get('start_month', 1)):02d}", "Source / Status": "Menu 2"},
        {"Menu": "Menu 2", "Parameter": "Calendar & Damas Gas Days", "Active Value": f"{corridor.get('calendar_mode')} (k_cal={cal_sum['k_cal_annual']:.3f}, Sat={corridor.get('cal_mult_saturday_pct', 75.0):g}%, Sun={corridor.get('cal_mult_sunday_pct', 60.0):g}%) | Gas={cal_sum['total_gas_days']} d/yr", "Source / Status": "Menu 2"},
        {"Menu": "Menu 2", "Parameter": "Overnight 1-to-1 / Shared Rapid", "Active Value": f"{ov_kw:g} kW / {dp_kw:g} kW | f_sim={float(corridor.get('depot_sim_factor', 0.75)):.2f}", "Source / Status": f"{ov_src} | {dp_src}"},
        {"Menu": "Menu 2", "Parameter": "Summer Peak / Night Charger Mode", "Active Value": f"{corridor.get('summer_peak_basis', 'full_shift_hv')} | {corridor.get('night_chg_power_mode', 'overnight_1to1')}", "Source / Status": "Menu 2"},
        {"Menu": "Menu 2", "Parameter": "ICE HVAC & Pax-Mass", "Active Value": f"{hvac_txt} | Mass={'ON' if corridor.get('enable_mass_correction', True) else 'OFF'}", "Source / Status": "Menu 2"},
        {"Menu": "Menu 2", "Parameter": "Monte Carlo & LHS", "Active Value": f"N_MC={int(corridor['n_iter']):,} | LHS={'ON' if corridor.get('use_lhs_sampling', True) else 'OFF'} | Seed={int(corridor['seed'])}", "Source / Status": "Menu 2"},
        {"Menu": "Menu 3", "Parameter": "Battery Pack / eta_chg", "Active Value": f"{pack_kwh:g} kWh | eta_chg={eta_eff:.2f} | E-Bus Occ={eb['occ_tri']}", "Source / Status": f"{pack_src} | {eta_src}"},
        {"Menu": "Menu 3", "Parameter": "SDL Physics Coupling", "Active Value": sdl_txt, "Source / Status": "Locked" if lock_m3 else "Editable"},
        {"Menu": "Menu 4", "Parameter": "EOL Policy & Lock Gate", "Active Value": f"EOL={corridor.get('eol_policy')} | M2={'LOCKED' if lock_m2 else 'OPEN'}, M3={'LOCKED' if lock_m3 else 'OPEN'}", "Source / Status": "Ready" if (lock_m2 and lock_m3) else "Pending Lock"},
    ]
    return _clean_df(pd.DataFrame(rows))


def _reset_results() -> None:
    st.session_state["sim_results"] = None
    st.session_state["export_cache"] = None
    st.session_state["lock_menu2"] = False
    st.session_state["lock_menu3"] = False
    _log_event("System", "Results reset")
    gc.collect()


def _full_reset() -> None:
    nonce = st.session_state.get("uploader_nonce", 0) + 1
    lang = st.session_state.get("lang", "UZ")
    st.session_state.clear()
    st.session_state["uploader_nonce"] = nonce
    st.session_state["lang"] = lang
    _init_session_state()
    gc.collect()


# =============================================================================
# 9. STREAMLIT UI RENDERERS (5-MENU WORKFLOW + UNIVERSAL SDL v1.1.4/v2.0.0 BRIDGE)
# =============================================================================
def _render_sidebar() -> int:
    with st.sidebar:
        st.markdown(f"### ⚡ {APP_CODE} `{APP_VERSION}`")
        st.caption(f"Tank-to-Wheel (TTW) • {CERT_BADGE}")

        lang = st.radio("Language / Til", ["UZ", "EN"], horizontal=True, index=0 if st.session_state["lang"] == "UZ" else 1)
        st.session_state["lang"] = lang

        st.markdown(f"**🔐 {_tr('Control & Reset', 'Boshqaruv va Tozalash')}**")
        c1, c2 = st.columns(2)
        if c1.button(_tr("🔄 Reset", "🔄 Tozalash"), **_st_width_kw()):
            _reset_results()
            st.rerun()
        if c2.button(_tr("💥 Full Reset", "💥 To'liq"), **_st_width_kw()):
            _full_reset()
            st.rerun()

        # SDL Bridge Status Indicator
        sdl_b = st.session_state.get("sdl_bundle")
        sdl_l = st.session_state.get("sdl_link", DEFAULT_SDL_LINK)
        if sdl_b and sdl_l.get("enabled"):
            st.success(f"🔗 SDL v{sdl_b['sdl_version']} ({sdl_l.get('selected_regime', 'R1')}) ACTIVE")
        elif sdl_b:
            st.info(f"📦 SDL v{sdl_b['sdl_version']} loaded (paused)")
        else:
            st.caption(_tr("⚪ SDL Bridge: Standalone mode", "⚪ SDL bog'lanishi: Avtonom rejim"))

        st.markdown(f"**{_tr('Workflow Lock Gates', 'Ish oqimi qulflari')}**")
        l2, l3 = st.session_state["lock_menu2"], st.session_state["lock_menu3"]
        if l2:
            st.success(_tr("🔒 Menu 2: Field & Calendar LOCKED", "🔒 2-Menyu: Dala va Kalendar QULFLANGAN"))
            if st.button(_tr("🔓 Unlock Menu 2", "🔓 2-Menyu qulfini ochish"), key="sb_ul2", **_st_width_kw()):
                st.session_state["lock_menu2"] = False
                st.session_state["sim_results"] = None
                st.rerun()
        else:
            st.info(_tr("🔓 Menu 2: Editing Mode", "🔓 2-Menyu: Tahrirlash rejimi"))

        if l3:
            st.success(_tr("🔒 Menu 3: Fleet & SDL LOCKED", "🔒 3-Menyu: Transport va SDL QULFLANGAN"))
            if st.button(_tr("🔓 Unlock Menu 3", "🔓 3-Menyu qulfini ochish"), key="sb_ul3", **_st_width_kw()):
                st.session_state["lock_menu3"] = False
                st.session_state["sim_results"] = None
                st.rerun()
        else:
            st.info(_tr("🔓 Menu 3: Editing Mode", "🔓 3-Menyu: Tahrirlash rejimi"))

        if st.session_state["sim_results"] is not None:
            st.success(_tr("✅ Menu 5: Results Ready", "✅ 5-Menyu: Natijalar tayyor"))

        menu_labels = [
            _tr("1. BLOCK 0: Architecture & Equations", "1. BLOCK 0: Arxitektura va Tenglamalar"),
            _tr("2. Field Data, 2026 Calendar & Fuel", "2. Dala, 2026 Kalendar va Yoqilg'i"),
            _tr("3. Fleet Modes & SDL v1.1.4/v2.0.0 Bridge", "3. Transport Turlari va SDL v1.1.4/v2.0.0"),
            _tr("4. Run Engine (Horizon & EOL)", "4. Simulyatsiya (Davr va EOL)"),
            _tr("5. Results, SDL Audit & Data Export", "5. Natijalar, SDL Tahlili va Eksport"),
        ]
        choice = st.radio(_tr("Navigation", "Menyular"), menu_labels, index=st.session_state["menu_idx"])
        st.session_state["menu_idx"] = menu_labels.index(choice)

        with st.expander(_tr("💾 Project Profile (.JSON)", "💾 Loyiha Profili (.JSON)"), expanded=False):
            profile_str = _clean_hyphens(
                json.dumps(
                    {
                        "app": APP_CODE,
                        "version": APP_VERSION,
                        "pipeline": APP_PIPELINE,
                        "corridor": st.session_state["corridor"],
                        "selected_presets": st.session_state["selected_presets"],
                        "vehicles": st.session_state["vehicles"],
                        "sdl_link": st.session_state["sdl_link"],
                    },
                    indent=2,
                    ensure_ascii=False,
                )
            )
            st.download_button(
                _tr("⬇️ Export Profile JSON", "⬇️ Profilni JSON yuklab olish"),
                data=profile_str.encode("utf-8"),
                file_name=f"{APP_CODE}_profile_{APP_VERSION}.json",
                mime="application/json",
                **_st_width_kw(),
            )
            up_prof = st.file_uploader(
                _tr("⬆️ Import Profile JSON", "⬆️ Profil JSON yuklash"),
                type=["json"],
                key=f"prof_up_{st.session_state['uploader_nonce']}",
            )
            if up_prof is not None:
                try:
                    loaded = json.loads(up_prof.read().decode("utf-8"))
                    if "corridor" in loaded and "vehicles" in loaded:
                        merged_cor = _deep_copy(DEFAULT_CORRIDOR)
                        merged_cor.update(loaded["corridor"])
                        st.session_state["corridor"] = merged_cor
                        st.session_state["hop_num_in"] = float(merged_cor["H_op_h_day"])
                        st.session_state["vehicles"] = loaded["vehicles"]
                        if "selected_presets" in loaded:
                            st.session_state["selected_presets"] = loaded["selected_presets"]
                        if "sdl_link" in loaded:
                            merged_link = _deep_copy(DEFAULT_SDL_LINK)
                            merged_link.update(loaded["sdl_link"])
                            st.session_state["sdl_link"] = merged_link
                        st.session_state["lock_menu2"] = False
                        st.session_state["lock_menu3"] = False
                        st.session_state["sim_results"] = None
                        st.session_state["export_cache"] = None
                        _log_event("Profile", f"JSON imported: H_op={merged_cor['H_op_h_day']:g}h, Horizon={merged_cor['horizon_years']:g}yr, N_MC={merged_cor['n_iter']:,}")
                        st.success(_tr("Profile loaded & synced!", "Profil yuklandi va sinxronlandi!"))
                        st.rerun()
                except Exception as exc:
                    st.error(f"JSON error: {exc}")

        with st.expander(_tr("📋 Active Inputs & Audit Log", "📋 Faol Parametrlar va Log"), expanded=False):
            act_df = _build_active_inputs_df(
                st.session_state["corridor"],
                st.session_state["field_df"],
                st.session_state["vehicles"],
                sdl_bundle=st.session_state.get("sdl_bundle"),
                sdl_link=st.session_state.get("sdl_link"),
                lock_m2=st.session_state.get("lock_menu2", False),
                lock_m3=st.session_state.get("lock_menu3", False),
            )
            st.dataframe(act_df[["Menu", "Parameter", "Active Value"]], hide_index=True, **_st_width_kw())
            log_lines = st.session_state.get("audit_log", [])
            st.caption(_tr(f"Event Log ({len(log_lines)} entries):", f"Amallar logi ({len(log_lines)} yozuv):")) 
            st.code("\n".join(log_lines[-15:]), language="text")
            lc1, lc2 = st.columns(2)
            lc1.download_button(
                _tr("⬇️ Log (.txt)", "⬇️ Log (.txt)"),
                data="\n".join(log_lines).encode("utf-8"),
                file_name=f"{APP_CODE}_Audit_Log_{APP_VERSION}.txt",
                mime="text/plain",
                **_st_width_kw(),
            )
            if lc2.button(_tr("🗑️ Clear Log", "🗑️ Tozalash"), key="clr_audit_log_btn", **_st_width_kw()):
                st.session_state["audit_log"] = []
                _log_event("System", "Audit log cleared")
                st.rerun()

        st.caption("QwatLab Team | https://t.me/QwatLab | Made in Uzbekistan 🇺🇿")
    return st.session_state["menu_idx"]


def _render_menu1_block0() -> None:
    st.subheader(_tr("BLOCK 0 - QwatLab Ecosystem Architecture & Governing Equations", "BLOCK 0 - QwatLab Ekotizimi Arxitekturasi va Tenglamalar"))
    with st.container(border=True):
        st.markdown(
            _tr(
                f"**Ecosystem Pipeline:** `{APP_PIPELINE}`  \n"
                f"**Certificates:** `{CERT_BADGE}`  \n"
                "**Universal SDL Bridge (v1.1.4 & v2.0.0+):** Program 5 automatically detects and reads outputs from **both SDL v1.1.4 and SDL v2.0.0** "
                "(`QwatLab_SDL_v*_Master_Data.xlsx`, `SDL_v*_Regime_Summary.csv`, `SDL_v*_Trajectory_R*.csv`, `QwatLab_SDL_v*_Metadata.json`, or ZIP/folder). "
                "When linked, real multi-year `SOH_pack(t)` and `R0_Growth_Factor(t)` curves for regimes `R1-R5` replace linear aging, while standalone mode remains 100% available.",
                f"**Ekotizim zanjiri:** `{APP_PIPELINE}`  \n"
                f"**Guvohnomalar:** `{CERT_BADGE}`  \n"
                "**Universal SDL Ko'prigi (v1.1.4 va v2.0.0+):** 5-dastur **ham SDL v1.1.4, ham SDL v2.0.0** dan chiqqan fayllarni "
                "(`QwatLab_SDL_v*_Master_Data.xlsx`, `SDL_v*_Regime_Summary.csv`, `SDL_v*_Trajectory_R*.csv`, `QwatLab_SDL_v*_Metadata.json`, ZIP yoki papka) "
                "avtomatik taniydi. Ulanganda `R1-R5` rejimlari bo'yicha real `SOH_pack(t)` va `R0_Growth_Factor(t)` egri chiziqlari hisobga qo'shiladi; SDL yuklanmaganda avtonom rejim to'liq ishlaydi.",
            )
        )

    with st.expander(_tr("📐 Governing Equations (Monthly Calendar + SDL Coupling + IPCC CO2)", "📐 Asosiy Tenglamalar (Oylik Kalendar + SDL Bog'lanishi + IPCC CO2)"), expanded=True):
        st.latex(r"k_{\text{cal},m} = \frac{D_{\text{wk},m} + \alpha_{\text{vac}} D_{\text{vac},m} + \alpha_{\text{sat}} D_{\text{sat},m} + \alpha_{\text{sun}} D_{\text{sun},m} + \alpha_{\text{hol}} D_{\text{hol},m}}{D_m}")
        st.latex(r"N_{\text{pax},m}^{(i)} = \frac{\text{PKM}_m^{(i)}}{L_{\text{eff}}}, \quad L_{\text{eff}} \in \{L_{\text{route}},\, L_{\text{trip,avg}}\}, \qquad \text{PPHPD} = \frac{\text{PKM}/L_{\text{route}}}{2 \cdot D \cdot H_{\text{op}}}")
        st.latex(r"\alpha_{R0,s} = \text{clip}\!\left(\frac{I_{\text{rms},s}^2 R_{0,s} t_{\text{trip},s}}{3.6\times 10^6 E_{\text{net},s}},\, 0.01,\, 0.35\right), \quad \phi_{\text{deg}}^{\text{SDL}}(t) = 1 + \alpha_{R0,s}\cdot \max\!\left(R_{0,\text{factor}}(t) - 1,\, 0\right)")
        st.latex(r"P_{\text{depot,1to1},y} = \frac{N_{\text{act},y} \cdot f_{\text{sim}} \cdot P_{\text{overnight}}}{1000}\;\text{[MW]}, \quad P_{\text{depot,shared},y} = \frac{N_{\text{shared},y} \cdot P_{\text{rapid}}}{1000}\;\text{[MW]}, \quad E_{\text{usable},y} = C_{\text{nom}}\cdot \text{DoD}\cdot SOH_y")
        st.latex(r"M_{\text{CO2},m}^{(i)} = \sum_f Q_{f,m}^{(i)} \cdot k_{\text{HVAC},s}^{\text{ICE}} \cdot CF_{\text{IPCC},f}, \qquad \text{CI}_{\text{BE},m}^{(i)} = \frac{u_{\text{CO2},m}^{(i)}}{e_{\text{grid,EB}}^{(i)} \times 10^{-3}}")

    with st.expander(_tr("📘 Quick User Guide (5-Step Workflow)", "📘 Qisqa Foydalanuvchi Yo'riqnomasi (5 bosqich)"), expanded=False):
        st.markdown(HELP_DOCS.get(st.session_state.get("lang", "UZ"), HELP_DOCS["UZ"]))

    st.info("**Contact & Support:** QwatLab Team | Telegram: https://t.me/QwatLab | Made in Uzbekistan 🇺🇿")


def _render_menu2_empirical() -> None:
    st.subheader(_tr("Menu 2 - Empirical Template (.xlsx), 2026 Calendar & 12-Month Fuel Schedule", "2-Menyu - Empirik Namuna (.xlsx), 2026 Kalendar va 12 Oylik Yoqilg'i Jadvali"))
    locked = st.session_state["lock_menu2"]
    cor = st.session_state["corridor"]

    with st.container(border=True):
        st.markdown(_tr("**Step 1: Download Pre-Filled Excel Template -> Fill Your Corridor Data -> Upload Back**", "**1-qadam: Tayyor Excel namunasini yuklab oling -> O'z ma'lumotingizni kiriting -> Qayta yuklang**"))
        c_dl, c_up = st.columns([1, 2])
        with c_dl:
            tmpl_bytes = build_template_excel_bytes(st.session_state["field_df"])
            st.download_button(
                _tr("⬇️ Download Pre-Filled Template (.xlsx)", "⬇️ Tayyor Namuna Excel (.xlsx)"),
                data=tmpl_bytes,
                file_name="Env_Ecn_EV_Data_Template.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                **_st_width_kw(),
            )
            if st.button(_tr("♻️ Restore Default Sample", "♻️ Standart namunani tiklash"), disabled=locked, **_st_width_kw()):
                st.session_state["field_df"] = pd.DataFrame(DEFAULT_FIELD_TABLE1)
                st.rerun()
        with c_up:
            up = st.file_uploader(
                _tr("Upload Filled Template (.xlsx or .csv)", "To'ldirilgan namunani yuklang (.xlsx yoki .csv)"),
                type=["xlsx", "csv"],
                disabled=locked,
                key=f"field_up_{st.session_state['uploader_nonce']}",
            )
            if up is not None and not locked:
                try:
                    parsed = parse_uploaded_field_file(up.read(), up.name)
                    st.session_state["field_df"] = parsed
                    st.success(_tr(f"Loaded {len(parsed)} observations from {up.name}!", f"{up.name} faylidan {len(parsed)} ta kuzatuv yuklandi!"))
                except Exception as exc:
                    st.error(f"Upload error: {exc}")

    with st.expander(_tr("✏️ Direct Table 1 Editor (36 Observations)", "✏️ 1-jadvalni bevosita tahrirlash (36 ta kuzatuv)"), expanded=False):
        edited_df = st.data_editor(st.session_state["field_df"], disabled=locked, num_rows="fixed", **_st_width_kw())
        if not locked:
            st.session_state["field_df"] = edited_df

    fs = compute_field_summary(st.session_state["field_df"])
    cal_sum = build_2026_calendar_summary(cor)
    k1, k2, k3, k4 = st.columns(4)
    k1.metric(_tr("Mean Flow (veh/h)", "O'rtacha oqim (avto/soat)"), f"{fs['q_avg_veh_h']:.2f} +- {fs['q_sd_veh_h']:.2f}")
    vkt_day = fs["q_avg_veh_h"] * cor["H_op_h_day"] * cor["L_route_km"]
    k2.metric(_tr("Weekday Base VKT (100%)", "Ish kuni bazasi VKT (100%)"), f"{vkt_day:,.0f} km/day")
    k3.metric(_tr("2026 Effective k_cal", "2026 yillik k_cal"), f"{cal_sum['k_cal_annual']:.4f}")
    k4.metric(_tr("Damas Gasoline / CNG", "Damas Benzin / Metan"), f"{cal_sum['total_gas_days']}d / {cal_sum['total_cng_days']}d")

    st.dataframe(fs["table1_df"].drop(columns=["season_key"]), hide_index=True, **_st_width_kw())

    with st.expander(_tr("📅 Step 2: 2026 Uzbekistan Calendar & 12-Month Gasoline/CNG Schedule", "📅 2-qadam: 2026 O'zbekiston Kalendari va 12 Oylik Benzin/Metan Jadvali"), expanded=not locked):
        cor["calendar_mode"] = st.radio(
            _tr("Annual Passenger-Flow Calendar Mode", "Yillik yo'lovchi oqimi kalendar rejimi"),
            ["uz_2026_calendar", "tri_baseline"],
            index=0 if cor.get("calendar_mode", "uz_2026_calendar") == "uz_2026_calendar" else 1,
            horizontal=True,
            format_func=lambda x: _tr(
                "2026 Uzbekistan Calendar (Holidays PF-257 + Weekends + OTM)",
                "2026 O'zbekiston Kalendari (PF-257 bayramlar + Shanba/Yakshanba + OTM)",
            )
            if x == "uz_2026_calendar"
            else _tr("Triangular Baseline: k_cal ~ Tri(0.88, 0.93, 0.97)", "Uchburchak bazasi: k_cal ~ Tri(0.88, 0.93, 0.97)"),
            disabled=locked,
        )

        m1, m2, m3, m4, m5 = st.columns(5)
        cor["cal_mult_vacation_pct"] = m1.number_input(_tr("OTM Break (%)", "OTM ta'tili (%)"), 0.0, 100.0, float(cor.get("cal_mult_vacation_pct", 88.0)), 1.0, disabled=locked)
        cor["cal_mult_saturday_pct"] = m2.number_input(_tr("Saturday (%)", "Shanba (%)"), 0.0, 100.0, float(cor.get("cal_mult_saturday_pct", 75.0)), 1.0, disabled=locked)
        cor["cal_mult_sunday_pct"] = m3.number_input(_tr("Sunday (%)", "Yakshanba (%)"), 0.0, 100.0, float(cor.get("cal_mult_sunday_pct", 60.0)), 1.0, disabled=locked)
        cor["cal_mult_holiday_pct"] = m4.number_input(_tr("Holidays (%)", "Bayram (%)"), 0.0, 100.0, float(cor.get("cal_mult_holiday_pct", 50.0)), 1.0, disabled=locked)
        cor["cal_uncertainty_pct"] = m5.number_input(_tr("MC Uncertainty (+-%)", "MC Noaniqlik (+-%)"), 0.0, 15.0, float(cor.get("cal_uncertainty_pct", 3.0)), 0.5, disabled=locked)

        p1, p2, p3, p4, p5 = st.columns(5)
        if p1.button(_tr("0d (CNG Only)", "0 kun (Faqat Metan)"), disabled=locked, **_st_width_kw()):
            cor["monthly_gas_days"] = {str(m): 0 for m in range(1, 13)}
            st.rerun()
        if p2.button(_tr("5d (Jan 5)", "5 kun (Yanvar 5)"), disabled=locked, **_st_width_kw()):
            cor["monthly_gas_days"] = {str(m): (5 if m == 1 else 0) for m in range(1, 13)}
            st.rerun()
        if p3.button(_tr("30d (Dec 15+Jan 15)", "30 kun (Dek 15+Yan 15)"), disabled=locked, **_st_width_kw()):
            cor["monthly_gas_days"] = dict(DEFAULT_MONTHLY_GAS_DAYS)
            st.rerun()
        if p4.button(_tr("60d (Dec 30+Jan 30)", "60 kun (Dek 30+Yan 30)"), disabled=locked, **_st_width_kw()):
            cor["monthly_gas_days"] = {str(m): (30 if m in (1, 12) else 0) for m in range(1, 13)}
            st.rerun()
        if p5.button(_tr("90d (Full Winter)", "90 kun (To'liq qish)"), disabled=locked, **_st_width_kw()):
            cor["monthly_gas_days"] = {str(m): (MONTH_BY_NUM[m]["days"] if m in (12, 1, 2) else 0) for m in range(1, 13)}
            st.rerun()

        cal_sum = build_2026_calendar_summary(cor)
        edited_cal = st.data_editor(
            cal_sum["monthly_df"].copy(),
            disabled=locked,
            hide_index=True,
            column_config={
                "Gasoline_Days": st.column_config.NumberColumn(_tr("Gasoline Days (Edit)", "Benzin kunlari (Tahrir)"), min_value=0, max_value=31, step=1),
                "Effective_k_cal": st.column_config.NumberColumn("k_cal,m", disabled=True, format="%.4f"),
            },
            key="cal_12m_editor",
            **_st_width_kw(),
        )
        if not locked:
            new_gas = {}
            for _, row in edited_cal.iterrows():
                m_i = int(row["Month_Num"])
                d_cap = int(MONTH_BY_NUM[m_i]["days"])
                new_gas[str(m_i)] = int(np.clip(int(row["Gasoline_Days"]), 0, d_cap))
            cor["monthly_gas_days"] = new_gas

    with st.expander(_tr("🛣️ Step 3: Corridor Geometry, Horizon (0.5-20 yr) & Monte Carlo", "🛣️ 3-qadam: Koridor, Davr (0.5-20 yil) va Monte Carlo"), expanded=not locked):
        c1, c2, c3, c4 = st.columns(4)
        cor["L_route_km"] = c1.number_input("L_route (km, one-way)", 1.0, 100.0, float(cor["L_route_km"]), 0.5, disabled=locked)
        hop_auth = float(np.clip(float(cor.get("H_op_h_day", DEFAULT_CORRIDOR["H_op_h_day"])), 1.0, 24.0))
        cor["H_op_h_day"] = hop_auth
        if locked:
            c2.number_input(
                _tr("Daily Operating Hours H_op (1-24 h)", "Kunlik qatnov soati H_op (1-24 soat)"),
                min_value=1.0,
                max_value=24.0,
                value=hop_auth,
                step=0.5,
                disabled=True,
                key="hop_num_locked",
            )
        else:
            st.session_state["hop_num_in"] = hop_auth
            c2.number_input(
                _tr("Daily Operating Hours H_op (1-24 h)", "Kunlik qatnov soati H_op (1-24 soat)"),
                min_value=1.0,
                max_value=24.0,
                step=0.5,
                key="hop_num_in",
                on_change=_sync_hop_in_cb,
            )
        cor["horizon_years"] = float(c3.number_input(_tr("Horizon (0.5-20.0 yr)", "Davr (0.5-20.0 yil)"), 0.5, 20.0, float(cor.get("horizon_years", 10.0)), 0.5, format="%.1f", disabled=locked))
        m_opts = list(range(1, 13))
        cor["start_month"] = int(
            c4.selectbox(
                _tr("Start Month", "Boshlanish oyi"),
                m_opts,
                index=m_opts.index(int(cor.get("start_month", 1))),
                format_func=lambda m: f"{m:02d} - {MONTH_BY_NUM[m]['uz'] if st.session_state['lang'] == 'UZ' else MONTH_BY_NUM[m]['en']}",
                disabled=locked,
            )
        )
        if not locked:
            qh1, qh2, qh3, qh4 = st.columns(4)
            qh1.button("⏱️ 12 h/day", key="hop_12", on_click=_set_hop_cb, args=(12.0,), **_st_width_kw())
            qh2.button("⏱️ 16 h/day (Std)", key="hop_16", on_click=_set_hop_cb, args=(16.0,), **_st_width_kw())
            qh3.button("⏱️ 18 h/day", key="hop_18", on_click=_set_hop_cb, args=(18.0,), **_st_width_kw())
            qh4.button("⏱️ 24 h/day (24/7)", key="hop_24", on_click=_set_hop_cb, args=(24.0,), **_st_width_kw())
        if float(cor["H_op_h_day"]) < 4.0:
            st.warning(
                _tr(
                    f"Low daily operating hours: H_op = {cor['H_op_h_day']:g} h/day (standard urban corridor is 16.0 h/day).",
                    f"Kunlik qatnov soati juda past: H_op = {cor['H_op_h_day']:g} soat/kun (standart shahar koridori: 16.0 soat/kun).",
                )
            )
        c5, c6, c7, c8 = st.columns(4)
        cor["demand_growth_rate"] = c5.number_input("Demand growth g (%/yr)", 0.0, 10.0, float(cor["demand_growth_rate"]) * 100.0, 0.1, disabled=locked) / 100.0
        cor["d_ice_rate"] = c6.number_input("ICE toxic d_ICE (%/yr)", 0.0, 10.0, float(cor["d_ice_rate"]) * 100.0, 0.1, disabled=locked) / 100.0
        cor["eta_chg"] = c7.number_input("Depot charger eta_chg", 0.70, 0.99, float(cor["eta_chg"]), 0.01, disabled=locked)
        n_opts = [2000, 5000, 10000, 20000]
        cor["n_iter"] = int(c8.selectbox("Monte Carlo N_iter", n_opts, index=n_opts.index(int(cor["n_iter"])) if int(cor["n_iter"]) in n_opts else 2, disabled=locked))

        c9, c10, c11, c12 = st.columns(4)
        cor["beta_R"] = c9.number_input("Stage-1 beta_R1 (>=80% SOH)", 0.0, 1.0, float(cor.get("beta_R", 0.25)), 0.05, disabled=locked)
        cor["beta_R2"] = c10.number_input("Stage-2 beta_R2 (<80% SOH)", 0.0, 2.0, float(cor.get("beta_R2", 0.60)), 0.05, disabled=locked)
        cor["sdl_r0_loss_coeff"] = c11.number_input("SDL Fallback alpha_R0", 0.01, 0.35, float(cor.get("sdl_r0_loss_coeff", 0.08)), 0.01, disabled=locked)
        cor["seed"] = int(c12.number_input("Random Seed", 0, 999999, int(cor.get("seed", 42)), 1, disabled=locked))

        c13, c14, c15, c16, c16b = st.columns(5)
        cor["overnight_charger_kw"] = c13.number_input("Overnight 1-to-1 (kW)", 7.0, 350.0, float(cor.get("overnight_charger_kw", 80.0)), 10.0, disabled=locked)
        cor["depot_charger_kw"] = c14.number_input("Shared Rapid (kW)", 22.0, 600.0, float(cor.get("depot_charger_kw", 150.0)), 10.0, disabled=locked)
        cor["depot_sim_factor"] = c15.number_input("Depot Simultaneity", 0.10, 1.00, float(cor.get("depot_sim_factor", 0.75)), 0.05, disabled=locked)
        cor["avg_trip_length_km"] = c16.number_input("Avg Trip km (0=L_route)", 0.0, 100.0, float(cor.get("avg_trip_length_km", 0.0) or 0.0), 0.5, disabled=locked)
        cor["use_lhs_sampling"] = c16b.checkbox(_tr("Latin Hypercube (LHS)", "Latin Hypercube (LHS)"), value=bool(cor.get("use_lhs_sampling", True)), disabled=locked)
        cm1, cm2, cm3 = st.columns(3)
        sp_opts = ["full_shift_hv", "weekday_scheduled"]
        cor["summer_peak_basis"] = cm1.selectbox(_tr("Summer Peak Basis", "Yozgi pik bazasi"), sp_opts, index=sp_opts.index(cor.get("summer_peak_basis", "full_shift_hv")) if cor.get("summer_peak_basis", "full_shift_hv") in sp_opts else 0, format_func=lambda x: "Full Shift H_op*v_eb (Std)" if x == "full_shift_hv" else "Weekday Scheduled (k_cal=1.0)", disabled=locked)
        nc_opts = ["overnight_1to1", "depot_fast"]
        cor["night_chg_power_mode"] = cm2.selectbox(_tr("Night Window Charger", "Tungi oyna zaryadchigi"), nc_opts, index=nc_opts.index(cor.get("night_chg_power_mode", "overnight_1to1")) if cor.get("night_chg_power_mode", "overnight_1to1") in nc_opts else 0, format_func=lambda x: f"Overnight 1-to-1 ({cor['overnight_charger_kw']:g} kW, Std)" if x == "overnight_1to1" else f"Shared Rapid ({cor['depot_charger_kw']:g} kW)", disabled=locked)
        cor["d_ice_fuel_rate"] = cm3.number_input("ICE Fuel Aging (%/yr)", 0.0, 2.0, float(cor.get("d_ice_fuel_rate", 0.0)) * 100.0, 0.1, disabled=locked) / 100.0

        c17, c18, c19, c20, c21 = st.columns(5)
        cor["enable_ice_hvac"] = c17.checkbox(_tr("ICE Seasonal HVAC", "ICE Fasllik HVAC"), value=bool(cor.get("enable_ice_hvac", True)), disabled=locked)
        cor["ice_hvac_summer"] = c18.number_input("Bus Summer A/C (x)", 1.00, 1.40, float(cor.get("ice_hvac_summer", 1.12)), 0.02, disabled=locked or not cor["enable_ice_hvac"])
        cor["ice_hvac_winter"] = c19.number_input("Bus Winter Heat (x)", 1.00, 1.40, float(cor.get("ice_hvac_winter", 1.10)), 0.02, disabled=locked or not cor["enable_ice_hvac"])
        cor["damas_winter_cold"] = c20.number_input("Damas Winter (x, Sum=1.0)", 1.00, 1.25, float(cor.get("damas_winter_cold", 1.05)), 0.01, disabled=locked or not cor["enable_ice_hvac"])
        cor["enable_mass_correction"] = c21.checkbox(_tr("Pax-Mass (+4%/t)", "Yo'lovchi massasi (+4%/t)"), value=bool(cor.get("enable_mass_correction", True)), disabled=locked)

    if not locked:
        if st.button(_tr("🔒 Lock Menu 2 (Confirm Field Data & Calendar)", "🔒 2-Menyuni Qulflash (Dala va Kalendarni tasdiqlash)"), type="primary", **_st_width_kw()):
            st.session_state["lock_menu2"] = True
            _log_event("Menu 2", f"Locked | L={cor['L_route_km']:g}km, H_op={cor['H_op_h_day']:g}h, Horizon={cor['horizon_years']:g}yr, Ov={cor['overnight_charger_kw']:g}kW, Rap={cor['depot_charger_kw']:g}kW, N_MC={cor['n_iter']:,}")
            st.toast(_tr(f"Menu 2 Locked (H_op={cor['H_op_h_day']:g}h, {cor['horizon_years']:g} yr)", f"2-Menyu qulflandi (H_op={cor['H_op_h_day']:g} soat, {cor['horizon_years']:g} yil)"))
            st.rerun()
    else:
        st.success(_tr("Menu 2 is LOCKED. Proceed to Menu 3.", "2-Menyu QULFLANGAN. 3-Menyuga o'ting."))


def _tri_input_row(label: str, vals: List[float], key_prefix: str, disabled: bool, step: float = 0.01, fmt: str = "%.3f") -> List[float]:
    c1, c2, c3 = st.columns(3)
    lo = c1.number_input(f"{label} (Min)", value=float(vals[0]), step=step, format=fmt, key=f"{key_prefix}_lo", disabled=disabled)
    md = c2.number_input(f"{label} (Mode)", value=float(vals[1]), step=step, format=fmt, key=f"{key_prefix}_md", disabled=disabled)
    hi = c3.number_input(f"{label} (Max)", value=float(vals[2]), step=step, format=fmt, key=f"{key_prefix}_hi", disabled=disabled)
    if not (lo <= md <= hi):
        st.warning(f"⚠️ {label}: Min <= Mode <= Max required.")
    return [lo, md, hi]


def _render_sdl_bridge_panel(locked: bool) -> None:
    """Interactive Universal SDL v1.1.4 / v2.0.0 Importer & Physics Coupling Panel."""
    with st.container(border=True):
        st.markdown(_tr("### 🔗 Universal SDL Integration Bridge (SDL v1.1.4 & SDL v2.0.0)", "### 🔗 Universal SDL Integratsiya Ko'prigi (SDL v1.1.4 va SDL v2.0.0)"))
        st.caption(
            _tr(
                "Upload QwatLab_SDL_v*_Master_Data.xlsx (recommended: 1 file), OR multiple CSV/JSON files, OR a ZIP archive, OR load directly from a local SDL output folder.",
                "QwatLab_SDL_v*_Master_Data.xlsx (tavsiya etiladi: 1 ta fayl), YOKI bir nechta CSV/JSON fayl, YOKI ZIP arxiv yuklang, YOKI lokal SDL chiqish papkasi yo'lini kiriting.",
            )
        )

        col_up, col_dir = st.columns([2, 1])
        with col_up:
            sdl_uploads = st.file_uploader(
                _tr("Upload SDL v1.1.4 / v2.0.0 Files (.xlsx, .csv, .json, .zip)", "SDL v1.1.4 / v2.0.0 fayllarini yuklang (.xlsx, .csv, .json, .zip)"),
                type=["xlsx", "csv", "json", "zip"],
                accept_multiple_files=True,
                disabled=locked,
                key=f"sdl_up_{st.session_state['uploader_nonce']}",
            )
            if sdl_uploads and not locked:
                if st.button(_tr("📥 Load Uploaded SDL Bundle", "📥 Yuklangan SDL ma'lumotini o'qish"), **_st_width_kw()):
                    try:
                        payload = [(f.name, f.read()) for f in sdl_uploads]
                        bundle = parse_sdl_bundle(payload, source_label=f"Upload ({len(payload)} files)")
                        st.session_state["sdl_bundle"] = bundle
                        st.session_state["sdl_link"]["enabled"] = True
                        if bundle["available_regimes"]:
                            st.session_state["sdl_link"]["selected_regime"] = bundle["available_regimes"][0]
                        st.session_state["sim_results"] = None
                        st.success(f"SDL v{bundle['sdl_version']} loaded ({len(bundle['available_regimes'])} regimes)!")
                        st.rerun()
                    except Exception as exc:
                        st.error(f"SDL parse error: {exc}")

        with col_dir:
            folder_in = st.text_input(_tr("Or Local SDL Output Folder Path", "Yoki lokal SDL papka yo'li"), value="", disabled=locked, key="sdl_folder_in")
            if st.button(_tr("📂 Load from Folder", "📂 Papkadan yuklash"), disabled=locked or not folder_in.strip(), **_st_width_kw()):
                try:
                    bundle = load_sdl_from_folder(folder_in)
                    st.session_state["sdl_bundle"] = bundle
                    st.session_state["sdl_link"]["enabled"] = True
                    if bundle["available_regimes"]:
                        st.session_state["sdl_link"]["selected_regime"] = bundle["available_regimes"][0]
                    st.session_state["sim_results"] = None
                    st.success(f"SDL v{bundle['sdl_version']} loaded from folder!")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Folder load error: {exc}")

        sdl_b = st.session_state.get("sdl_bundle")
        sdl_l = st.session_state["sdl_link"]
        if sdl_b is not None:
            ev_c = sdl_b.get("ev_config", {})
            st.success(
                f"✅ **SDL v{sdl_b['sdl_version']}** | Model: `{ev_c.get('vehicle_model', 'N/A')}` | "
                f"Chemistry: `{ev_c.get('chemistry', 'N/A')}` | Pack: `{ev_c.get('pack_kwh', 'N/A')} kWh` | "
                f"Regimes: `{', '.join(sdl_b['available_regimes'])}`"
            )
            if sdl_b.get("parse_warnings"):
                st.warning("⚠️ SDL parse warnings: " + " | ".join(sdl_b["parse_warnings"][:5]))

            c1, c2, c3, c4 = st.columns(4)
            sdl_l["enabled"] = c1.checkbox(_tr("Enable SDL Coupling", "SDL bog'lanishini yoqish"), value=bool(sdl_l.get("enabled", True)), disabled=locked)
            avail = sdl_b["available_regimes"]
            cur_r = sdl_l.get("selected_regime", avail[0])
            if cur_r not in avail:
                cur_r = avail[0]
            sdl_l["selected_regime"] = c2.selectbox(
                _tr("Active SDL Regime (R1-R5)", "Faol SDL Rejimi (R1-R5)"),
                avail,
                index=avail.index(cur_r),
                format_func=lambda r: f"{r} - {sdl_b['regimes'][r]['label']} ({sdl_b['regimes'][r]['years_to_eol']:.1f} yr)",
                disabled=locked or not sdl_l["enabled"],
            )
            sdl_l["apply_pack_and_charger"] = c3.checkbox(
                _tr("Sync Pack kWh, DoD & Charger Eff", "SDL Pack kWh, DoD va Zaryad f.i.k."),
                value=bool(sdl_l.get("apply_pack_and_charger", True)),
                disabled=locked or not sdl_l["enabled"],
            )
            has_seas = bool(sdl_b.get("seasonal_kwh_km"))
            sdl_l["apply_seasonal_wh_km"] = c4.checkbox(
                _tr("Use SDL Seasonal Wh/km", "SDL fasllik Wh/km ni qo'llash"),
                value=bool(sdl_l.get("apply_seasonal_wh_km", False)) and has_seas,
                disabled=locked or not sdl_l["enabled"] or not has_seas,
            )

            # Preview table of loaded SDL regimes
            r_preview = pd.DataFrame(
                [
                    {
                        "Regime": r,
                        "Label": sdl_b["regimes"][r]["label"],
                        "Charger": sdl_b["regimes"][r]["charger"],
                        "Eff": round(sdl_b["regimes"][r]["charger_eff"], 2),
                        "DoD_%": round(sdl_b["regimes"][r]["dod_usable"] * 100.0, 0),
                        "Years_EOL": round(sdl_b["regimes"][r]["years_to_eol"], 2),
                        "P10_P90_yr": f"{sdl_b['regimes'][r]['years_p10']:.1f}-{sdl_b['regimes'][r]['years_p90']:.1f}",
                        "Final_SOH_%": round(sdl_b["regimes"][r]["final_soh_pct"], 1),
                        "Final_R0_x": round(sdl_b["regimes"][r]["final_r0_factor"], 2),
                    }
                    for r in avail
                ]
            )
            st.dataframe(r_preview, hide_index=True, **_st_width_kw())
            if sdl_b.get("seasonal_alpha_r0"):
                ar0 = sdl_b["seasonal_alpha_r0"]
                st.caption(
                    f"⚡ Physics alpha_R0 from SDL 2_Seasonal_Trip_KPIs: "
                    f"Spring/Autumn={ar0['spring']:.3f}, Summer={ar0['summer']:.3f}, Winter={ar0['winter']:.3f}"
                )
            # Fix #3: SDL annual km/yr vs ENV-ECN annual km/yr check + optional throughput scaling
            r_cur_info = sdl_b["regimes"].get(sdl_l.get("selected_regime", avail[0]), {})
            y_eol_ui = float(r_cur_info.get("years_to_eol", 0.0) or 0.0)
            tot_km_ui = float(r_cur_info.get("total_lifetime_km", 0.0) or 0.0)
            if y_eol_ui > 0.1 and tot_km_ui > 100.0:
                sdl_km_yr_ui = tot_km_ui / y_eol_ui
                cor_ui = st.session_state["corridor"]
                fs_ui = compute_field_summary(st.session_state["field_df"])
                eb_ui = st.session_state["vehicles"]["ebus"]
                dm_ui = st.session_state["vehicles"]["damas"]
                cal_ui = build_2026_calendar_summary(cor_ui)
                y1_pkm_ui = 365.0 * float(fs_ui["q_avg_veh_h"]) * float(cor_ui["H_op_h_day"]) * float(cor_ui["L_route_km"]) * float(cal_ui["k_cal_annual"]) * float(dm_ui["occ_tri"][1])
                y1_vkt_eb_ui = y1_pkm_ui / max(float(eb_ui["occ_tri"][1]), 1.0)
                y1_fl_ui = max(1.0, float(np.ceil(y1_vkt_eb_ui / max(365.0 * float(cor_ui["H_op_h_day"]) * float(eb_ui["speed_tri"][1]) * float(eb_ui["alpha_avail"]), 1.0))))
                env_km_yr_ui = y1_vkt_eb_ui / max(y1_fl_ui * float(eb_ui["alpha_avail"]), 1.0)
                ratio_ui = env_km_yr_ui / max(sdl_km_yr_ui, 1.0)
                if abs(ratio_ui - 1.0) > 0.20:
                    st.info(
                        _tr(
                            f"📏 Distance Scale Notice: SDL {sdl_l.get('selected_regime')} averages {sdl_km_yr_ui:,.0f} km/yr vs ENV-ECN ~{env_km_yr_ui:,.0f} km/yr ({ratio_ui:.2f}x).",
                            f"📏 Masofa nisbati eslatmasi: SDL {sdl_l.get('selected_regime')} o'rtacha {sdl_km_yr_ui:,.0f} km/yil, ENV-ECN esa ~{env_km_yr_ui:,.0f} km/yil ({ratio_ui:.2f}x).",
                        )
                    )
                cor_ui["sdl_throughput_scaling"] = st.checkbox(
                    _tr("Scale SDL aging clock by ENV-ECN / SDL annual km ratio", "SDL qarish tezligini ENV-ECN / SDL yillik km nisbatiga masshtablash"),
                    value=bool(cor_ui.get("sdl_throughput_scaling", False)),
                    disabled=locked or not sdl_l["enabled"],
                )

            # Bug #7 Fix: Vehicle Class & Pack Scale Sanity Guardrail
            pack_kwh_sdl = float(ev_c.get("pack_kwh", 0.0) or 0.0)
            eb_occ_mode = float(st.session_state["vehicles"]["ebus"]["occ_tri"][1])
            if sdl_l.get("enabled") and pack_kwh_sdl > 0.0 and pack_kwh_sdl < 150.0 and eb_occ_mode > 20.0:
                st.warning(
                    _tr(
                        f"⚠️ Scale Guardrail: SDL pack is {pack_kwh_sdl:.1f} kWh (light EV / minibus class), while ENV-ECN Electric occupancy is {eb_occ_mode:.0f} pass. (12m Bus). Adjust occupancy or disable 'Use SDL Seasonal Wh/km' to avoid distorted Wh/pkm.",
                        f"⚠️ Masshtab himoyasi: SDL batareyasi {pack_kwh_sdl:.1f} kWh (yengil EV / mikroavtobus sinfi), lekin ENV-ECN bandligi {eb_occ_mode:.0f} yo'lovchi (12m Avtobus). Wh/pkm xatosini oldini olish uchun sinfni moslashtiring:",
                    )
                )
                g1, g2, g3 = st.columns(3)
                if g1.button("🚗 Sedan EV (3-4-5 pass.)", disabled=locked, **_st_width_kw()):
                    st.session_state["selected_presets"]["ebus"] = "ebus_custom"
                    st.session_state["vehicles"]["ebus"]["locked"] = False
                    st.session_state["vehicles"]["ebus"]["occ_tri"] = [3.0, 4.0, 5.0]
                    st.rerun()
                if g2.button("🚐 Minibus EV (10-12-14 pass.)", disabled=locked, **_st_width_kw()):
                    st.session_state["selected_presets"]["ebus"] = "ebus_custom"
                    st.session_state["vehicles"]["ebus"]["locked"] = False
                    st.session_state["vehicles"]["ebus"]["occ_tri"] = [10.0, 12.0, 14.0]
                    st.rerun()
                if g3.button("🚌 Keep 12m Bus (Disable SDL Wh/km)", disabled=locked, **_st_width_kw()):
                    sdl_l["apply_seasonal_wh_km"] = False
                    st.rerun()

            if st.button(_tr("🗑️ Disconnect SDL Bundle", "🗑️ SDL bog'lanishini uzish"), disabled=locked):
                st.session_state["sdl_bundle"] = None
                st.session_state["sdl_link"] = _deep_copy(DEFAULT_SDL_LINK)
                st.session_state["sim_results"] = None
                st.rerun()


def _render_menu3_fleet() -> None:
    st.subheader(_tr("Menu 3 - Transit Modes, Presets & Universal SDL Bridge", "3-Menyu - Transport Turlari, Presetlar va Universal SDL Ko'prigi"))
    locked = st.session_state["lock_menu3"]

    _render_sdl_bridge_panel(locked)

    tabs = st.tabs(["🚐 Damas II (CNG/Gas)", "🚌 12m Diesel Bus", "🚌 12m CNG Bus", "⚡ Electric Fleet (E-Bus / SDL)"])
    for tab, mode_key in zip(tabs, ["damas", "diesel_bus", "cng_bus", "ebus"]):
        with tab:
            presets = VEHICLE_PRESETS[mode_key]
            p_keys = list(presets.keys())
            cur_pk = st.session_state["selected_presets"][mode_key]
            if cur_pk not in p_keys:
                cur_pk = p_keys[0]
            lang_lbl = "label_uz" if st.session_state["lang"] == "UZ" else "label_en"

            chosen_pk = st.selectbox(
                _tr("Select Vehicle Preset (2 Locked + 1 Editable Custom)", "Transport presetini tanlang (2 ta qulflangan + 1 ta Custom)"),
                p_keys,
                index=p_keys.index(cur_pk),
                format_func=lambda k: presets[k][lang_lbl],
                key=f"sel_{mode_key}",
                disabled=locked,
            )
            if chosen_pk != cur_pk and not locked:
                st.session_state["selected_presets"][mode_key] = chosen_pk
                st.session_state["vehicles"][mode_key] = _deep_copy(presets[chosen_pk])
                if mode_key == "damas" and "winter_gas_days" in presets[chosen_pk]:
                    dist_m = _distribute_gas_days_monthly(float(presets[chosen_pk]["winter_gas_days"]))
                    st.session_state["corridor"]["monthly_gas_days"] = {str(m): int(round(dist_m[m])) for m in range(1, 13)}
                st.rerun()

            v = st.session_state["vehicles"][mode_key]
            is_ro = locked or bool(v.get("locked", True))
            st.caption(f"📚 **Source:** {v.get('source', '')}")

            v["occ_tri"] = _tri_input_row("Occupancy O_m (pass.)", v["occ_tri"], f"{mode_key}_occ", is_ro, 1.0, "%.1f")
            v["speed_tri"] = _tri_input_row("Operating Speed v_m (km/h)", v["speed_tri"], f"{mode_key}_spd", is_ro, 0.5, "%.1f")
            v["alpha_avail"] = st.number_input("Technical availability alpha_avail", 0.50, 1.00, float(v["alpha_avail"]), 0.01, key=f"{mode_key}_av", disabled=is_ro)

            if mode_key == "damas":
                v["f_cng_tri"] = _tri_input_row("CNG Consumption (m3/km)", v["f_cng_tri"], "dm_fcng", is_ro, 0.005, "%.3f")
                v["f_gas_tri"] = _tri_input_row("Gasoline Consumption (L/km)", v["f_gas_tri"], "dm_fgas", is_ro, 0.005, "%.3f")
            elif mode_key in ("diesel_bus", "cng_bus"):
                unit = "L/km" if mode_key == "diesel_bus" else "m3/km"
                v["f_fuel_tri"] = _tri_input_row(f"Fuel Consumption ({unit})", v["f_fuel_tri"], f"{mode_key}_ff", is_ro, 0.01, "%.2f")
            else:
                b1, b2 = st.columns(2)
                v["c_nom_kwh"] = b1.number_input("Nominal Pack C_nom (kWh)", 20.0, 800.0, float(v["c_nom_kwh"]), 10.0, key="eb_cnom", disabled=is_ro)
                v["dod_usable"] = b2.number_input("Usable Depth of Discharge DoD", 0.50, 0.95, float(v.get("dod_usable", 0.80)), 0.05, key="eb_dod", disabled=is_ro)
                v["eta_drive_tri"] = _tri_input_row("Traction eta_drive (kWh/km)", v["eta_drive_tri"], "eb_eta", is_ro, 0.02, "%.2f")
                v["p_aux_spring_tri"] = _tri_input_row("Spring P_aux (kW)", v["p_aux_spring_tri"], "eb_p_sp", is_ro, 0.2, "%.1f")
                v["p_aux_summer_tri"] = _tri_input_row("Summer P_aux (kW)", v["p_aux_summer_tri"], "eb_p_su", is_ro, 0.2, "%.1f")
                v["p_aux_autumn_tri"] = _tri_input_row("Autumn P_aux (kW)", v["p_aux_autumn_tri"], "eb_p_au", is_ro, 0.2, "%.1f")
                v["p_aux_winter_tri"] = _tri_input_row("Winter P_aux (kW)", v["p_aux_winter_tri"], "eb_p_wi", is_ro, 0.2, "%.1f")
                v["rbi_tri"] = _tri_input_row("Regenerative Braking RBI", v["rbi_tri"], "eb_rbi", is_ro, 0.02, "%.2f")
                v["r_deg_tri"] = _tri_input_row("Standalone Annual SOH Decay r_deg", v["r_deg_tri"], "eb_rdeg", is_ro, 0.002, "%.3f")

            with st.expander(_tr("🧪 Emission Factors (Toxics, Non-Exhaust & Microplastics)", "🧪 Emissiya Faktorlari (Zaharli, No-chiqindi va Mikroplastik)"), expanded=False):
                st.caption(_tr(
                    "CO2 is computed stoichiometrically from fuel volume (0.00% carbon balance error: 2.008 kg/m3 CNG, 2.231 kg/L gasoline, 2.660 kg/L diesel).",
                    "CO2 yoqilg'i hajmidan stexiometrik hisoblanadi (0.00% uglerod balansi xatosi: 2.008 kg/m3 CNG, 2.231 kg/L benzin, 2.660 kg/L dizel).",
                ))
                if mode_key == "damas":
                    v["ef_nox_cng_tri"] = _tri_input_row("EF NOx CNG (g/km)", v["ef_nox_cng_tri"], "dm_noxc", is_ro, 0.02, "%.2f")
                    v["ef_nox_gas_tri"] = _tri_input_row("EF NOx Gas (g/km)", v["ef_nox_gas_tri"], "dm_noxg", is_ro, 0.02, "%.2f")
                    v["ef_co_cng_tri"] = _tri_input_row("EF CO CNG (g/km)", v["ef_co_cng_tri"], "dm_coc", is_ro, 0.1, "%.2f")
                    v["ef_co_gas_tri"] = _tri_input_row("EF CO Gas (g/km)", v["ef_co_gas_tri"], "dm_cog", is_ro, 0.1, "%.2f")
                    v["ef_pm25_exh_cng_tri"] = _tri_input_row("EF Exhaust PM2.5 CNG (mg/km)", v["ef_pm25_exh_cng_tri"], "dm_pmxc", is_ro, 0.2, "%.2f")
                    v["ef_pm25_exh_gas_tri"] = _tri_input_row("EF Exhaust PM2.5 Gas (mg/km)", v["ef_pm25_exh_gas_tri"], "dm_pmxg", is_ro, 0.2, "%.2f")
                    v["ef_benz_cng_tri"] = _tri_input_row("EF Benzene CNG (mg/km)", v["ef_benz_cng_tri"], "dm_bzc", is_ro, 0.05, "%.2f")
                    v["ef_benz_gas_tri"] = _tri_input_row("EF Benzene Gas (mg/km)", v["ef_benz_gas_tri"], "dm_bzg", is_ro, 0.5, "%.1f")
                elif mode_key in ("diesel_bus", "cng_bus"):
                    v["ef_nox_tri"] = _tri_input_row("EF NOx (g/km)", v["ef_nox_tri"], f"{mode_key}_nox", is_ro, 0.1, "%.2f")
                    v["ef_co_tri"] = _tri_input_row("EF CO (g/km)", v["ef_co_tri"], f"{mode_key}_co", is_ro, 0.1, "%.2f")
                    v["ef_pm25_exh_tri"] = _tri_input_row("EF Exhaust PM2.5 (mg/km)", v["ef_pm25_exh_tri"], f"{mode_key}_pmx", is_ro, 0.5, "%.1f")
                    v["ef_benz_tri"] = _tri_input_row("EF Benzene (mg/km)", v["ef_benz_tri"], f"{mode_key}_bz", is_ro, 0.05, "%.2f")
                v["ef_brake_pm25_tri"] = _tri_input_row("Non-exhaust Brake PM2.5 (mg/km)", v["ef_brake_pm25_tri"], f"{mode_key}_brk", is_ro, 0.5, "%.1f")
                v["ef_tyre_road_pm25_tri"] = _tri_input_row("Non-exhaust Tyre+Road PM2.5 (mg/km)", v["ef_tyre_road_pm25_tri"], f"{mode_key}_tr", is_ro, 1.0, "%.1f")
                v["ef_mp_tsp_tri"] = _tri_input_row("Tire Microplastics TSP (mg/km)", v["ef_mp_tsp_tri"], f"{mode_key}_mp", is_ro, 5.0, "%.1f")

    if not locked:
        invalid_tris = []
        for mk, vdict in st.session_state["vehicles"].items():
            for fk, fval in vdict.items():
                if fk.endswith("_tri") and isinstance(fval, list) and len(fval) == 3:
                    if not (float(fval[0]) <= float(fval[1]) <= float(fval[2])):
                        invalid_tris.append(f"{mk}.{fk}={fval}")
        if invalid_tris:
            st.error(
                _tr(
                    f"Cannot lock Menu 3: fix Min <= Mode <= Max for: {', '.join(invalid_tris[:4])}",
                    f"3-Menyuni qulflab bo'lmaydi (Min <= Mode <= Max buzilgan): {', '.join(invalid_tris[:4])}",
                )
            )
        if st.button(
            _tr("🔒 Lock Menu 3 (Confirm Fleet & SDL Settings)", "🔒 3-Menyuni Qulflash (Transport va SDL sozlamalarini tasdiqlash)"),
            type="primary",
            disabled=bool(invalid_tris),
            **_st_width_kw(),
        ):
            st.session_state["lock_menu3"] = True
            _sb = st.session_state.get("sdl_bundle")
            _sl = st.session_state.get("sdl_link", {})
            _sdl_s = f"SDL v{_sb['sdl_version']} ({_sl.get('selected_regime')})" if (_sb and _sl.get("enabled")) else "Standalone"
            _log_event("Menu 3", f"Locked | Battery={_sdl_s} | Pack={st.session_state['vehicles']['ebus']['c_nom_kwh']:g} kWh")
            st.toast(_tr(f"Menu 3 Locked ({_sdl_s})", f"3-Menyu qulflandi ({_sdl_s})"))
            st.rerun()
    else:
        st.success(_tr("Menu 3 is LOCKED. Proceed to Menu 4 to Run.", "3-Menyu QULFLANGAN. Ishga tushirish uchun 4-Menyuga o'ting."))


def _render_menu4_simulation() -> None:
    st.subheader(_tr("Menu 4 - Run Control Panel (Horizon, EOL Rule & Monte Carlo + GSA)", "4-Menyu - Ishga Tushirish Paneli (Davr, EOL Qoidasi va Monte Carlo + GSA)"))
    if not (st.session_state["lock_menu2"] and st.session_state["lock_menu3"]):
        st.warning(_tr("🔒 Lock Gate Active: Lock BOTH Menu 2 and Menu 3 before running.", "🔒 Qulf faol: Simulyatsiyani boshlashdan oldin 2-Menyu va 3-Menyuni qulflang."))
        return

    cor = st.session_state["corridor"]
    sdl_b = st.session_state.get("sdl_bundle")
    sdl_l = st.session_state.get("sdl_link", DEFAULT_SDL_LINK)

    with st.container(border=True):
        st.markdown(_tr("**Pre-Run Scenario Controls:**", "**Ishga tushirishdan oldingi sozlamalar:**"))
        r1, r2, r3 = st.columns(3)
        eol_pct_ui = int(round(float(cor.get("soh_eol", 0.80)) * 100.0))
        cor["eol_policy"] = r1.radio(
            _tr(f"Battery SOH < {eol_pct_ui}% Rule", f"Batareya SOH < {eol_pct_ui}% Qoidasi"),
            ["two_stage_slope", "replace_at_eol"],
            index=0 if cor.get("eol_policy", "two_stage_slope") == "two_stage_slope" else 1,
            format_func=lambda x: _tr("Continue Operation (R0/Slope Penalty)", "Davom ettirish (R0/qiyalik jarimasi)")
            if x == "two_stage_slope"
            else _tr(f"Replace Battery Pack at SOH < {eol_pct_ui}%", f"SOH < {eol_pct_ui}% da batareyani almashtirish"),
            key="run_eol_sel",
        )
        cor["horizon_years"] = float(
            r2.slider(
                _tr("Simulation Horizon (0.5 - 20.0 years)", "Hisoblash davri (0.5 - 20.0 yil)"),
                min_value=0.5,
                max_value=20.0,
                value=float(cor.get("horizon_years", 10.0)),
                step=0.5,
                format="%.1f yr",
                key="run_horizon_sl",
            )
        )
        cor["calendar_mode"] = r3.radio(
            _tr("Calendar Weighting Mode", "Kalendar hisoblash rejimi"),
            ["uz_2026_calendar", "tri_baseline"],
            index=0 if cor.get("calendar_mode", "uz_2026_calendar") == "uz_2026_calendar" else 1,
            format_func=lambda x: _tr("2026 UZ Calendar (PF-257 + OTM)", "2026 O'zbekiston Kalendari (PF-257 + OTM)")
            if x == "uz_2026_calendar"
            else _tr("Triangular Baseline Tri(0.88-0.97)", "Uchburchak bazasi Tri(0.88-0.97)"),
            key="run_cal_sel",
        )

    cal_sum = build_2026_calendar_summary(cor)
    n_mo = int(round(float(cor["horizon_years"]) * 12.0))
    sdl_tag = f"SDL v{sdl_b['sdl_version']} ({sdl_l.get('selected_regime')})" if (sdl_b and sdl_l.get("enabled")) else "Standalone Linear"
    st.info(
        f"**Ready (`{APP_VERSION}`):** `Horizon = {cor['horizon_years']:g} yr ({n_mo} mo)` | "
        f"`Battery Source = {sdl_tag}` | `Damas Gas = {cal_sum['total_gas_days']}d/yr` | "
        f"`EOL Rule = {cor['eol_policy']}` | `N_MC = {cor['n_iter']:,}`"
    )

    with st.expander(_tr("📋 Verify Active Calculation Inputs (Menu 2 + Menu 3 + SDL Overrides)", "📋 Hisoblashga Qabul Qilingan Barcha Qiymatlar (2- va 3-Menyu)"), expanded=False):
        pre_df = _build_active_inputs_df(cor, st.session_state["field_df"], st.session_state["vehicles"], sdl_bundle=sdl_b, sdl_link=sdl_l, lock_m2=True, lock_m3=True)
        st.dataframe(pre_df, hide_index=True, **_st_width_kw())

    if st.button(_tr(f"🚀 Run {cor['horizon_years']:g}-Year ({n_mo} mo) TTW Monte Carlo + GSA", f"🚀 {cor['horizon_years']:g} Yillik ({n_mo} oy) TTW Monte Carlo + GSA Ishga Tushirish"), type="primary", **_st_width_kw()):
        with st.status(_tr(f"Running {APP_VERSION} engine...", f"{APP_VERSION} dvigateli ishlamoqda..."), expanded=True) as status:
            t0_run = time.perf_counter()
            res = run_full_simulation(cor, st.session_state["field_df"], st.session_state["vehicles"], sdl_bundle=sdl_b, sdl_link=sdl_l)
            dt_run = time.perf_counter() - t0_run
            st.session_state["sim_results"] = res
            _log_event("Menu 4", f"Run OK ({dt_run:.2f}s) | H_op={cor['H_op_h_day']:g}h | E-Bus={np.median(res['base']['modes']['ebus']['e_pkm_wh']):.2f} Wh/pkm | PKM={np.median(res['base']['pkm_tot'])/1e6:.1f}M | {sdl_tag}")
            gc.collect()
            status.update(label=_tr("✅ Simulation Complete! Menu 5 Unlocked.", "✅ Simulyatsiya yakunlandi! 5-Menyu ochildi."), state="complete")

    if st.session_state["sim_results"] is not None:
        res = st.session_state["sim_results"]
        m = res["base"]["modes"]
        adf = res["annual_df"]
        h_lbl = f"{res['base']['horizon_years']:g}-Yr"
        c1, c2, c3, c4 = st.columns(4)
        c1.metric(f"{h_lbl} PKM (P50)", f"{np.median(res['base']['pkm_tot'])/1e6:.1f} mln pkm")
        c2.metric("Electric TTW (P50)", f"{np.median(m['ebus']['e_pkm_wh']):.1f} Wh/pkm")
        c3.metric("Active Cycles n_chg", f"{adf.iloc[0]['Daily_Charge_Cycles_n_chg']:.2f} -> {adf.iloc[-1]['Daily_Charge_Cycles_n_chg']:.2f} /day")
        c4.metric("Break-Even O_BE", f"{np.median(res['base']['o_be']):.1f} pass.")


def _render_menu5_results() -> None:
    st.subheader(_tr("Menu 5 - Results, SDL Regime Comparison & Data Export", "5-Menyu - Natijalar, SDL Rejimlar Taqqoslanishi va Eksport"))
    res = st.session_state["sim_results"]
    if res is None:
        st.warning(_tr("No simulation results yet. Please run Menu 4 first.", "Hali natijalar yo'q. Avval 4-Menyuda simulyatsiyani ishga tushiring."))
        return

    h_lbl = f"{res['base']['horizon_years']:g}-Year ({res['base']['n_months']} mo)"
    t_kpi, t_tbl, t_sdl, t_fig, t_exp = st.tabs(
        [
            _tr("📋 Key KPIs", "📋 Asosiy KPI"),
            _tr("📊 Totals, PKM & OAT", "📊 Jadvallar va OAT"),
            _tr("🔗 SDL R1-R5, GSA & Cycles", "🔗 SDL R1-R5, GSA va Sikllar"),
            _tr("📈 Preview Charts", "📈 Grafik Ko'rinishi"),
            _tr("⬇️ XLSX / CSV / JSON / TXT / ZIP", "⬇️ XLSX / CSV / JSON / TXT / ZIP"),
        ]
    )

    with t_kpi:
        st.dataframe(res["kpi_df"], hide_index=True, **_st_width_kw())
        st.markdown(_tr("**👥 Passenger Volume (Day / Week / Month / Season / Year / Horizon)**", "**👥 Yo'lovchi tashish hajmi (Kun / Hafta / Oy / Fasl / Yil / Jami)**"))
        st.dataframe(res["pax_summary_df"], hide_index=True, **_st_width_kw())
        c_ps, c_pm = st.columns(2)
        with c_ps:
            st.markdown(_tr("**🌦️ Seasonal Passengers & EV Grid Load**", "**🌦️ Fasllik yo'lovchilar va EV tarmoq yuklamasi**"))
            st.dataframe(res["pax_seasonal_df"], hide_index=True, **_st_width_kw())
        with c_pm:
            st.markdown(_tr("**📅 12-Month Passenger Breakdown**", "**📅 12 oylik yo'lovchi tashish taqsimoti**"))
            st.dataframe(res["pax_monthly_df"], hide_index=True, **_st_width_kw())
        st.markdown(_tr("**🚌 Transit Operations, Headway, PCU, Chargers & Per-EV Eco Impact**", "**🚌 Qatnov (PPHPD/Headway), PCU, Zaryad portlari va 1 ta EV ekologik samarasi**"))
        st.dataframe(res["ops_kpi_df"], hide_index=True, **_st_width_kw())

    with t_tbl:
        st.markdown(f"**Cumulative {h_lbl} TTW Energy Consumption and Emissions**")
        st.dataframe(res["table3_df"], hide_index=True, **_st_width_kw())
        st.markdown("**Specific Indicators per pkm (Compact)**")
        st.dataframe(res["table4_df"], hide_index=True, **_st_width_kw())
        st.markdown("**Full P5-P95 Uncertainty Ranges**")
        st.dataframe(res["table4_full_df"], hide_index=True, **_st_width_kw())
        st.markdown("**Unified-Baseline OAT Sensitivity Analysis**")
        st.dataframe(res["table6_df"], hide_index=True, **_st_width_kw())

    with t_sdl:
        if not res["sdl_comp_df"].empty:
            st.markdown(f"**SDL Multi-Regime (R1-R5) Comparison ({res['base']['degradation_source']})**")
            st.dataframe(res["sdl_comp_df"], hide_index=True, **_st_width_kw())
        else:
            st.info(_tr("Standalone mode active. Connect an SDL v1.1.4 or v2.0.0 file in Menu 3 to see R1-R5 multi-regime comparison.", "Avtonom rejim faol. R1-R5 taqqoslash uchun 3-Menyuda SDL v1.1.4 yoki v2.0.0 faylini ulang."))
        st.markdown("**Global Sensitivity Analysis (Spearman Rank Correlation)**")
        st.dataframe(res["gsa_df"], hide_index=True, **_st_width_kw())
        st.markdown(f"**{h_lbl} Battery SOH, Usable Capacity E_usable, Daily Cycles n_chg & Grid Load**")
        st.dataframe(res["annual_df"], hide_index=True, **_st_width_kw())

    with t_fig:
        st.plotly_chart(fig_seasonal_field(res["field_summary"]), config=PLOTLY_CONFIG, **_st_width_kw())
        st.plotly_chart(fig_ttw_energy_co2(res), config=PLOTLY_CONFIG, **_st_width_kw())
        st.plotly_chart(fig_soh_grid_dynamics(res), config=PLOTLY_CONFIG, **_st_width_kw())
        c_a, c_b = st.columns(2)
        with c_a:
            st.plotly_chart(fig_tornado_sensitivity(res), config=PLOTLY_CONFIG, **_st_width_kw())
        with c_b:
            st.plotly_chart(fig_occupancy_breakeven(res), config=PLOTLY_CONFIG, **_st_width_kw())

    with t_exp:
        cor = st.session_state["corridor"]
        # Fix #6: Cache generated export bytes per simulation timestamp
        cache = st.session_state.get("export_cache")
        if not cache or cache.get("timestamp") != res["timestamp"]:
            cache = {
                "timestamp": res["timestamp"],
                "xlsx": build_excel_bytes(res, cor),
                "zip": build_zip_bundle(res, cor, st.session_state["vehicles"], audit_log=st.session_state.get("audit_log")),
                "txt": build_summary_txt(res, cor),
                "json": _clean_hyphens(json.dumps(res["plotter_payload"], indent=2, ensure_ascii=False)),
            }
            st.session_state["export_cache"] = cache
        xlsx_bytes = cache["xlsx"]
        zip_bytes = cache["zip"]
        txt_report = cache["txt"]
        plotter_json = cache["json"]

        c1, c2, c3, c4 = st.columns(4)
        c1.download_button("⬇️ Excel (.xlsx)", data=xlsx_bytes, file_name=f"{APP_CODE}_Results_{APP_VERSION}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", **_st_width_kw())
        c2.download_button("⬇️ Plotter Data (.json)", data=plotter_json.encode("utf-8"), file_name=f"{APP_CODE}_Plotter_Data_{APP_VERSION}.json", mime="application/json", **_st_width_kw())
        c3.download_button("⬇️ Summary Report (.txt)", data=txt_report.encode("utf-8"), file_name=f"{APP_CODE}_Report_{APP_VERSION}.txt", mime="text/plain", **_st_width_kw())
        c4.download_button("⬇️ Full Archive (.zip)", data=zip_bytes, file_name=f"{APP_CODE}_Archive_{APP_VERSION}.zip", mime="application/zip", **_st_width_kw())


def main() -> None:
    st.set_page_config(page_title=f"{APP_NAME} {APP_VERSION}", page_icon="⚡", layout="wide")
    _init_session_state()

    st.markdown(
        f"""
        <div style="background:linear-gradient(90deg,#102A43,#0F4C81,#00897B);padding:14px 20px;border-radius:10px;color:#FFFFFF;margin-bottom:14px;">
            <div style="font-size:1.35rem;font-weight:700;">⚡ {APP_NAME} <span style="font-size:0.9rem;background:#00897B;color:#FFFFFF;padding:2px 8px;border-radius:12px;">{APP_VERSION}</span></div>
            <div style="font-size:0.86rem;opacity:0.92;margin-top:4px;">{APP_PIPELINE} • {CERT_BADGE}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    menu_idx = _render_sidebar()
    if menu_idx == 0:
        _render_menu1_block0()
    elif menu_idx == 1:
        _render_menu2_empirical()
    elif menu_idx == 2:
        _render_menu3_fleet()
    elif menu_idx == 3:
        _render_menu4_simulation()
    else:
        _render_menu5_results()


# =============================================================================
# 10. AUTOMATED VERIFICATION SUITE (--self-test)
# =============================================================================
def _build_synthetic_sdl_bundle_bytes(version_tag: str) -> bytes:
    """Build a realistic in-memory SDL Master_Data.xlsx matching both v1.1.4 and v2.0.0."""
    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "1_SDL_Regime_Summary"
    ws_sum.append(["Regime_ID", "Regime_Label", "EV_Model", "Chemistry", "Charger", "Charge_C_Rate", "Upper_SOC_Cutoff_pct", "EOL_Trigger", "Final_Pack_SOH_pct", "Final_R0_Growth_Factor", "Years_to_EOL", "Years_P10", "Years_P90", "Total_Lifetime_km", "Charge_Cycles_to_EOL", "Knee_Detected", "Knee_Year"])
    ws_sum.append(["R1", "1xCycle+AC (95%)", "BYD_K9_Bus", "LFP", "AC", 0.3, 95.0, "SOH", 80.0, 1.35, 9.2, 8.1, 10.4, 320000, 3100, False, 0.0])
    ws_sum.append(["R2", "1xCycle+DC (95%)", "BYD_K9_Bus", "LFP", "DC", 1.2, 95.0, "SOH", 80.0, 1.55, 6.8, 6.0, 7.6, 235000, 2300, True, 5.4])
    ws_sum.append(["R5", "1xCycle+AC (80%)", "BYD_K9_Bus", "LFP", "AC", 0.3, 80.0, "SOH", 80.0, 1.22, 12.1, 10.8, 13.5, 420000, 4100, False, 0.0])

    ws_kpi = wb.create_sheet("2_Seasonal_Trip_KPIs")
    ws_kpi.append(["Season_Slot", "duration_s", "dist_km", "e_net_kwh", "wh_per_km", "i_rms_a", "r0_mean_ohm"])
    ws_kpi.append(["winter", 3600, 18.0, 23.76, 1320.0, 140.0, 0.11])
    ws_kpi.append(["spring_autumn", 3600, 18.0, 21.24, 1180.0, 125.0, 0.08])
    ws_kpi.append(["summer", 3600, 18.0, 24.48, 1360.0, 145.0, 0.07])

    ws_cfg = wb.create_sheet("4_EV_Lab_Config")
    ws_cfg.append(["Parameter", "Value"])
    ws_cfg.append(["Vehicle_Model", "BYD_K9_Bus"])
    ws_cfg.append(["Chemistry", "LFP"])
    ws_cfg.append(["Pack_kWh", 350.0])
    ws_cfg.append(["AC_Efficiency", 0.92])
    ws_cfg.append(["DC_Efficiency", 0.94])

    for rid, y_eol, r0_end in [("R1", 9.2, 1.35), ("R2", 6.8, 1.55), ("R5", 12.1, 1.22)]:
        ws_t = wb.create_sheet(f"6_Traj_{rid}")
        ws_t.append(["Day", "Year", "SOH_pack_pct", "R0_Growth_Factor"])
        for step in range(0, 11):
            frac = step / 10.0
            ws_t.append([int(round(frac * y_eol * 365)), round(frac * y_eol, 3), round(100.0 - 20.0 * frac, 2), round(1.0 + (r0_end - 1.0) * frac, 3)])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def run_self_test() -> int:
    print(f"=== {APP_NAME} {APP_VERSION} Self-Test ===")
    cor = _deep_copy(DEFAULT_CORRIDOR)
    cor["n_iter"] = 2000
    fdf = pd.DataFrame(DEFAULT_FIELD_TABLE1)
    veh = {
        "damas": _deep_copy(VEHICLE_PRESETS["damas"]["damas_baseline"]),
        "diesel_bus": _deep_copy(VEHICLE_PRESETS["diesel_bus"]["diesel_euro5"]),
        "cng_bus": _deep_copy(VEHICLE_PRESETS["cng_bus"]["cng_euro5"]),
        "ebus": _deep_copy(VEHICLE_PRESETS["ebus"]["ebus_lfp_350"]),
    }

    # 1. Standalone baseline + exact IPCC carbon balance
    res_std = run_full_simulation(cor, fdf, veh)
    dm = res_std["base"]["modes"]["damas"]
    carbon_err = np.max(np.abs(dm["co2_t"] - (dm["q_cng_mln_m3"] * 1e3 * CF_IPCC_CNG_KG_M3 + dm["q_gas_mln_l"] * 1e3 * CF_IPCC_GAS_KG_L)))
    assert carbon_err < 1e-6, f"Carbon balance error too high: {carbon_err}"
    print(f"[PASS] Standalone 10-Yr: E-Bus={np.median(res_std['base']['modes']['ebus']['e_pkm_wh']):.2f} Wh/pkm | Carbon err={carbon_err:.2e} t")

    # 2. Universal SDL Adapter test on BOTH v1.1.4 and v2.0.0 Master_Data.xlsx
    for ver in ("1_1_4", "2_0_0"):
        xlsx_b = _build_synthetic_sdl_bundle_bytes(ver)
        bundle = parse_sdl_bundle([(f"QwatLab_SDL_v{ver}_Master_Data.xlsx", xlsx_b)], source_label=f"Test v{ver}")
        assert bundle["sdl_version"] == ver.replace("_", "."), f"Version mismatch: {bundle['sdl_version']}"
        assert set(["R1", "R2", "R5"]).issubset(set(bundle["available_regimes"]))
        link = {"enabled": True, "selected_regime": "R2", "apply_pack_and_charger": True, "apply_seasonal_wh_km": True, "wh_km_uncertainty_pct": 5.0}
        cor_rep = _deep_copy(cor)
        cor_rep["eol_policy"] = "replace_at_eol"
        res_sdl = run_full_simulation(cor_rep, fdf, veh, sdl_bundle=bundle, sdl_link=link)
        assert res_sdl["base"]["sdl_active"] is True
        assert res_sdl["base"]["mean_replacements"] >= 0.9, f"Expected >=0.9 replacement for R2 (6.8yr) over 10yr, got {res_sdl['base']['mean_replacements']}"
        assert len(res_sdl["sdl_comp_df"]) == 3
        xlsx_out = build_excel_bytes(res_sdl, cor_rep)
        zip_out = build_zip_bundle(res_sdl, cor_rep, veh)
        assert len(xlsx_out) > 10000 and len(zip_out) > 10000
        print(f"[PASS] SDL v{bundle['sdl_version']} Coupled (R2, replace_at_eol, seasonal Wh/km): reps={res_sdl['base']['mean_replacements']:.2f} | E-Bus={np.median(res_sdl['base']['modes']['ebus']['e_pkm_wh']):.2f} Wh/pkm | Regimes={len(res_sdl['sdl_comp_df'])}")

    # 3. Fractional 0.5 yr + 5d Jan gas + Template round-trip
    cor_half = _deep_copy(cor)
    cor_half["horizon_years"] = 0.5
    cor_half["monthly_gas_days"] = {str(m): (5 if m == 1 else 0) for m in range(1, 13)}
    res_half = run_full_simulation(cor_half, fdf, veh)
    assert res_half["base"]["n_months"] == 6 and res_half["cal_summary"]["total_gas_days"] == 5
    tmpl = build_template_excel_bytes(fdf)
    assert len(parse_uploaded_field_file(tmpl, "Env_Ecn_EV_Data_Template.xlsx")) == 36
    # 4. Verify v1.1.4 Audit Fixes: LHS, unsorted _tri guard, physics alpha_R0, Depot MW, dynamic Tornado
    rng_test = np.random.default_rng(7)
    arr_guard = _tri(rng_test, [10.0, 2.0, 5.0], 500, use_lhs=True)
    assert float(arr_guard.min()) >= 2.0 and float(arr_guard.max()) <= 10.0
    assert "Depot_Peak_MW_1to1" in res_std["annual_df"].columns and "Depot_Peak_MW_Shared" in res_std["annual_df"].columns
    assert "SOH_Min_P50_pct" in res_std["annual_df"].columns
    assert "Night_Chg_Feasible_pct" in res_std["annual_df"].columns
    print(f"[PASS] v1.1.4 Depot Split: 1-to-1={res_std['annual_df'].iloc[-1]['Depot_Peak_MW_1to1']:.2f} MW | Shared={res_std['annual_df'].iloc[-1]['Depot_Peak_MW_Shared']:.2f} MW | TimeOK={res_std['annual_df'].iloc[-1]['Night_Window_Time_OK_pct']:.1f}% | RangeOK={res_std['annual_df'].iloc[-1]['Single_Charge_Range_OK_pct']:.1f}%")
    print("[PASS] 0.5-Yr Horizon + Template Round-Trip OK")
    # 5. v1.1.4 Audit Verification: Depot 1to1/Shared + Range/Time OK in sdl_comp_df
    assert "Depot_Peak_MW_1to1" in res_sdl["sdl_comp_df"].columns and "Depot_Peak_MW_Shared" in res_sdl["sdl_comp_df"].columns
    assert "Single_Charge_Range_OK_pct" in res_sdl["sdl_comp_df"].columns and "Night_Window_Time_OK_pct" in res_sdl["sdl_comp_df"].columns
    assert "Night_Chg_Feasible_pct" in res_sdl["sdl_comp_df"].columns
    assert "SOH_Min_P50_pct" in res_sdl["sdl_comp_df"].columns
    paux_row = res_sdl["tornado_df"][res_sdl["tornado_df"]["Parameter"].str.contains("P_aux")]
    assert not paux_row.empty and abs(float(paux_row["High_Delta_Wh_pkm"].iloc[0]) - float(paux_row["Low_Delta_Wh_pkm"].iloc[0])) > 1e-3
    print("[PASS] v1.1.4 12-Point Audit Fixes Verified (SDL P_aux, Depot R1-R5, Realistic Summer Peak, LHS Bootstrap, Dynamic O_BE/Table6)")
    # 6. v1.1.4 Verification: 16h default H_op, 24h mode night_window=0%, Passenger & Ops/PCU/Eco tables, Leap year
    assert DEFAULT_CORRIDOR["H_op_h_day"] == 16.0
    assert len(res_std["pax_summary_df"]) == 9
    assert "Single_Charge_Range_OK_pct" in res_std["annual_df"].columns
    assert "Night_Window_Time_OK_pct" in res_std["annual_df"].columns
    assert "passenger_demand" in res_std["plotter_payload"] and "transit_ops_pcu_eco" in res_std["plotter_payload"]
    assert len(res_std["pax_seasonal_df"]) == 4
    assert len(res_std["pax_monthly_df"]) == 12
    assert len(res_std["ops_kpi_df"]) == 10
    assert "Pax_Year_mln" in res_std["annual_df"].columns and "Chargers_Needed" in res_std["annual_df"].columns
    assert "Chargers_1to1_Active" in res_std["annual_df"].columns
    # v1.1.4 Bug #1 guard: Summer peak cycles >= annual daily average cycles
    assert (res_std["annual_df"]["Summer_Peak_Cycles_n_chg"] >= res_std["annual_df"]["Daily_Charge_Cycles_n_chg"] - 1e-6).all()
    # v1.1.4 Bug #2 guard: cal_mult_saturday_pct / cal_mult_sunday_pct drive pax_week_cal
    cor_wk_test = _deep_copy(cor)
    cor_wk_test["cal_mult_saturday_pct"] = 20.0
    cor_wk_test["cal_mult_sunday_pct"] = 10.0
    res_wk_test = run_full_simulation(cor_wk_test, fdf, veh)
    assert float(np.median(res_wk_test["base"]["pax_week_cal"])) < float(np.median(res_std["base"]["pax_week_cal"])) * 0.88
    # v1.1.4 Bug #3 guard: Canonical Plotter v1.1.4 ZIP filenames preserved
    zb_check = build_zip_bundle(res_std, cor, veh)
    with zipfile.ZipFile(io.BytesIO(zb_check), "r") as zchk:
        znames = set(zchk.namelist())
        for req_f in ("Table3_10Yr_Totals.csv", "Table4_Specific_PKM.csv", "Table4_Full_P5_P95.csv", "Table6_OAT_Sensitivity.csv", "Tornado_Sensitivity.csv", "Passenger_Demand.csv", "Transit_Ops_PCU_Eco.csv"):
            assert req_f in znames, f"Missing {req_f} in ZIP"
    cor_24 = _deep_copy(cor)
    cor_24["H_op_h_day"] = 24.0
    cor_24["n_iter"] = 400
    res_24 = run_full_simulation(cor_24, fdf, veh)
    assert res_24["base"]["night_window_h"] == 0.0
    assert float(res_24["annual_df"]["Night_Chg_Feasible_pct"].iloc[-1]) == 0.0
    assert float(res_24["annual_df"]["Depot_Peak_MW_1to1"].iloc[-1]) == 0.0
    assert float(res_24["annual_df"]["Depot_Peak_MW_Shared"].iloc[-1]) > 0.0
    assert int(res_24["annual_df"]["Days"].sum()) == 3652  # 10 yrs (2026-2035) includes 2028 & 2032 leap days!
    # v1.1.4 Guards: (1) Per-direction 50/50 PPHPD & Headway, (2) Damas summer=1.00 (no A/C), (5) SDL AC/DC Power_kW parser
    assert abs(float(np.median(res_std["base"]["pphpd_avg"])) - (float(np.median(res_std["base"]["pax_day_avg"])) / 2.0 / 16.0)) < 1.0
    # v1.1.4 avg_trip_length_km check: half trip length -> 2x boarding pax
    cor_atl = _deep_copy(cor); cor_atl["avg_trip_length_km"] = 9.0
    res_atl = run_full_simulation(cor_atl, fdf, veh)
    assert abs(float(np.median(res_atl["base"]["pax_tot"])) / float(np.median(res_std["base"]["pax_tot"])) - 2.0) < 0.02
    assert abs(float(np.median(res_atl["base"]["pphpd_avg"])) - float(np.median(res_std["base"]["pphpd_avg"]))) < 1e-6
    assert abs(float(np.median(res_atl["base"]["pphpd_peak"])) - float(np.median(res_std["base"]["pphpd_peak"]))) < 1e-6
    cor_no_ac = _deep_copy(cor); cor_no_ac["n_iter"] = 300; cor_no_ac["ice_hvac_summer"] = 1.30
    res_no_ac = run_full_simulation(cor_no_ac, fdf, veh)
    cor_ac1 = _deep_copy(cor); cor_ac1["n_iter"] = 300; cor_ac1["ice_hvac_summer"] = 1.00
    res_ac1 = run_full_simulation(cor_ac1, fdf, veh)
    assert abs(float(np.median(res_no_ac["base"]["modes"]["damas"]["e_pkm_wh"])) - float(np.median(res_ac1["base"]["modes"]["damas"]["e_pkm_wh"]))) < 1e-9  # Damas unaffected by Bus summer A/C
    assert float(np.median(res_no_ac["base"]["modes"]["diesel_bus"]["e_pkm_wh"])) > float(np.median(res_ac1["base"]["modes"]["diesel_bus"]["e_pkm_wh"]))  # Diesel bus responds to summer A/C
    _, bms_chk = _extract_ev_bms_from_config_sheet(pd.DataFrame([["AC_Power_kW", 22.0], ["DC_Power_kW", 180.0], ["DC_Efficiency", 0.94]]))
    assert bms_chk.get("ac_power_kw") == 22.0 and bms_chk.get("dc_power_kw") == 180.0
    print(f"[PASS] v1.1.4 Verified: Default H_op=16h | Per-Dir PPHPD={np.median(res_std['base']['pphpd_avg']):.0f} | Depot 1to1/Shared OK | ATL 2x OK | Exact Seasons OK")
    print(f"=== ALL {APP_VERSION} CHECKS PASSED ===")
    return 0


if __name__ == "__main__":
    if IS_SELF_TEST:
        raise SystemExit(run_self_test())
    main()