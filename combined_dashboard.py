"""
JK Plant & Energy Portal — Single-File Self-Contained Streamlit Application
Combines:
  1. Plant Data Explorer (3-level machine -> sub-machine -> tag explorer + CTQ + IEEE-754 decoder)
  2. Energy Dashboard (Consumption, Integrated SLD, Control Panel, Monthly Excel Report)
"""

from __future__ import annotations

import base64
import calendar
import io
import json
import re
import struct
import time as py_time
import uuid
import warnings
from datetime import date, datetime, time, timedelta
from typing import Dict, List, Optional, Tuple
import zoneinfo

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st
import streamlit.components.v1 as components
from influxdb_client import InfluxDBClient
from influxdb_client.client.warnings import MissingPivotFunction
from openpyxl import Workbook
from openpyxl.chart import LineChart, PieChart, Reference
from openpyxl.chart.data_source import AxDataSource, StrRef
from openpyxl.chart.label import DataLabel, DataLabelList
from openpyxl.chart.legend import Legend
from openpyxl.chart.marker import Marker
from openpyxl.chart.series import DataPoint, SeriesLabel
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

try:
    import pymssql
except ImportError:
    pymssql = None

warnings.simplefilter("ignore", MissingPivotFunction)

# Must be called once as the very first Streamlit command
st.set_page_config(
    page_title="JK Plant & Energy Portal",
    page_icon="🏭",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------------------------------------------------------------------------
# Shared InfluxDB Configuration (used by both Plant Data Explorer & Energy Dashboard)
# ---------------------------------------------------------------------------
INFLUX_URL = "http://10.200.203.168:8086/"
#INFLUX_URL = "http://172.31.10.97:8086/"
INFLUX_TOKEN = "90xm9jzM_O-jziCrdrMgFTCe62oHRWfT3YS5zQ3EnienQwLW8_it4_GnxiuuqVJQLd6nn4t5SbpJLt3J7WOeXg=="
INFLUX_ORG = "Algo8"
BUCKET = "jk-btp-ot"

if "active_portal_tab" not in st.session_state:
    st.session_state["active_portal_tab"] = "explorer"

PORTAL_SHARED_CSS = """
<style>
    /* Hide Streamlit top header bar, Deploy button, and sidebar collapse controls across both tabs */
    header[data-testid="stHeader"],
    [data-testid="stToolbar"],
    [data-testid="stAppDeployButton"],
    [data-testid="stSidebarHeader"],
    [data-testid="stSidebarCollapseButton"],
    [data-testid="collapsedControl"] {
        display: none !important;
    }

    /* Lock full-width & top padding across both tabs so Plant Data Explorer never shrinks */
    .block-container,
    [data-testid="stMainBlockContainer"] {
        max-width: 100% !important;
        width: 100% !important;
        padding-left: 2rem !important;
        padding-right: 2rem !important;
        padding-top: 1.5rem !important;
        padding-bottom: 1.25rem !important;
    }

    /* Lock sidebar dimensions identically across both tabs */
    section[data-testid="stSidebar"] {
        width: 320px !important;
        min-width: 320px !important;
        max-width: 320px !important;
        background-color: #141820 !important;
        border-right: 1px solid #232936 !important;
    }
    section[data-testid="stSidebar"] > div:first-child {
        width: 320px !important;
        padding-top: 1.5rem !important;
    }

    /* Prominent top portal switcher styling */
    .portal-brand {
        display: flex;
        align-items: center;
        white-space: nowrap;
        height: 48px;
        font-family: system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
        font-size: 0.86rem;
        font-weight: 700;
        letter-spacing: 0.09em;
        text-transform: uppercase;
        color: #CBD5E1;
        padding-left: 4px;
    }
    .portal-brand-dot {
        width: 9px;
        height: 9px;
        border-radius: 50%;
        background-color: #3B82F6;
        display: inline-block;
        margin-right: 9px;
    }

    /* Bigger, more prominent tab switch buttons */
    div[data-testid="stHorizontalBlock"]:first-of-type button[kind="primary"] {
        background-color: #1D4ED8 !important;
        border: 1.5px solid #60A5FA !important;
        color: #FFFFFF !important;
        font-size: 1.02rem !important;
        font-weight: 700 !important;
        letter-spacing: 0.01em !important;
        border-radius: 8px !important;
        height: 48px !important;
        box-shadow: inset 0 -3px 0 #93C5FD !important;
        transition: all 0.15s ease !important;
    }
    div[data-testid="stHorizontalBlock"]:first-of-type button[kind="secondary"] {
        background-color: #141923 !important;
        border: 1.5px solid #2C3547 !important;
        color: #CBD5E1 !important;
        font-size: 1.02rem !important;
        font-weight: 600 !important;
        letter-spacing: 0.01em !important;
        border-radius: 8px !important;
        height: 48px !important;
        transition: all 0.15s ease !important;
    }
    div[data-testid="stHorizontalBlock"]:first-of-type button[kind="secondary"]:hover {
        border-color: #60A5FA !important;
        color: #FFFFFF !important;
        background-color: #1B2333 !important;
    }
</style>
"""

st.markdown(PORTAL_SHARED_CSS, unsafe_allow_html=True)

_active_tab = st.session_state["active_portal_tab"]
_nav_brand, _nav_tab1, _nav_tab2, _nav_spacer = st.columns([1.15, 1.95, 1.95, 0.95], gap="small")
with _nav_brand:
    st.markdown(
        '<div class="portal-brand"><span class="portal-brand-dot"></span>JK Plant Portal</div>',
        unsafe_allow_html=True,
    )
with _nav_tab1:
    if st.button(
        "📈  Plant Data Explorer",
        key="portal_btn_explorer",
        type="primary" if _active_tab == "explorer" else "secondary",
        use_container_width=True,
    ):
        if _active_tab != "explorer":
            st.session_state["active_portal_tab"] = "explorer"
            st.rerun()
with _nav_tab2:
    if st.button(
        "⚡  Energy Dashboard",
        key="portal_btn_energy",
        type="primary" if _active_tab == "energy" else "secondary",
        use_container_width=True,
    ):
        if _active_tab != "energy":
            st.session_state["active_portal_tab"] = "energy"
            st.rerun()

st.markdown('<div style="border-bottom: 1px solid #262F40; margin: 6px 0 10px 0;"></div>', unsafe_allow_html=True)

# ==============================================================================
# SECTION 1: PLANT DATA EXPLORER
# ==============================================================================
IST = zoneinfo.ZoneInfo("Asia/Kolkata")
UTC = zoneinfo.ZoneInfo("UTC")

# ---------------------------------------------------------------------------
# InfluxDB Configuration & HTTP Session
# ---------------------------------------------------------------------------


_SESSION = requests.Session()
_SESSION.headers.update(
    {
        "Authorization": f"Token {INFLUX_TOKEN}",
        "Accept": "application/csv",
        "Accept-Encoding": "gzip",
        "Content-Type": "application/json",
    }
)

# ---------------------------------------------------------------------------
# Machine -> Sub-Machine Grouping (Level 1 -> Level 2)
# ---------------------------------------------------------------------------
MACHINE_GROUP_ORDER: List[str] = [
    "Banbury Mixers",
    "Smart Mixers",
    "Curing Presses",
    "Building Machines (BJ)",
    "Tyre Uniformity (ZF)",
    "Extruders",
    "Bead & Apex",
    "Cutters, Ply & Inner Liner",
    "Calender & Mill",
    "Painting & Gislotica",
    "Chemical & Boilers",
    "Energy Meters — Mixing Plant",
    "Energy Meters — Extruders & Stock Prep",
    "Energy Meters — Substation & Switchgear",
    "Energy Meters — Utilities & Auxiliaries",
    "Energy Meters — Spare Feeders",
    "OPC / System Diagnostics",
    "Other / Uncategorized",
]

EXACT_MACHINE_GROUP: Dict[str, str] = {
    # Production / OT Machines
    "BEAD_APEX-02": "Bead & Apex",
    "BEAD_APEXING_MACHINE_5102": "Bead & Apex",
    "BEAD_APEX_HEWAI_5101": "Bead & Apex",
    "PCR_BEAD_WINDING": "Bead & Apex",
    "DUAL_EXTRUDER_0901": "Extruders",
    "DUPLEX_EXTUDER": "Extruders",
    "DUPLEX_EXT_DIE_5501": "Extruders",
    "OLA_EXTRUDER_WINDER_COOLINGDRUM_5200": "Extruders",
    "PCR_IL_EXTUDER_MAIN_PLC": "Extruders",
    "QUATRAPLEX_EXTUDER": "Extruders",
    "QUINTOPLEX_EXT_MAIN_PLC": "Extruders",
    "TBR_IL_EEXTUDER": "Extruders",
    "TRIPLEX_EXTRUDER_MAIN": "Extruders",
    "INNER_LINER_5702": "Cutters, Ply & Inner Liner",
    "IL_Letoff_AC_Motor_Current": "Cutters, Ply & Inner Liner",
    "LTBC_PLY_5103": "Cutters, Ply & Inner Liner",
    "PCR_BELT_CUTTER-1": "Cutters, Ply & Inner Liner",
    "PCR_FISCHER_CUTTER": "Cutters, Ply & Inner Liner",
    "TBR_BELT_CUTTER-2": "Cutters, Ply & Inner Liner",
    "TBR_BODY_PLY_CUTTER": "Cutters, Ply & Inner Liner",
    "ROLL_CALENDER_4_0501": "Calender & Mill",
    "MILL_BETCHOFF_HYDRAULIC": "Calender & Mill",
    "GISLOTICA_3606": "Painting & Gislotica",
    "NEW_PAINTING_3605": "Painting & Gislotica",
    "OLD_PAINTING_3604": "Painting & Gislotica",
    "PCR_TBR_CURING": "Curing Presses",
    # Energy Meters — Extruders & Stock Prep
    "PCR_EXTRUDER_FDR_10A": "Energy Meters — Extruders & Stock Prep",
    "PCR_EXTRUDER_TR19_FDR_9": "Energy Meters — Extruders & Stock Prep",
    "QUINTOPLEX_EXTRUDER_FDR_11A": "Energy Meters — Extruders & Stock Prep",
    "EXTRUDER_MCC_LIGHTING_FDR_15B": "Energy Meters — Extruders & Stock Prep",
    "EXTRUDER_MCC_WELDING_FDR_15C": "Energy Meters — Extruders & Stock Prep",
    "EXTRUD_CTL_ROOM_AC01_FDR_3C": "Energy Meters — Extruders & Stock Prep",
    "EXTRUD_CTL_ROOM_AC02_FDR_3D": "Energy Meters — Extruders & Stock Prep",
    "EXTRUD_CTL_ROOM_AC04_FDR_4B": "Energy Meters — Extruders & Stock Prep",
    "HUWAI_BEAD_APEX_FDR_3A": "Energy Meters — Extruders & Stock Prep",
    "HUWAI_BEAD_APEX_FDR_8A": "Energy Meters — Extruders & Stock Prep",
    "VIPO_BEAD_WIND_FDR_4A": "Energy Meters — Extruders & Stock Prep",
    "VIPO_BEAD_WIND_FDR_7A": "Energy Meters — Extruders & Stock Prep",
    "VMI_BEAD_APEX_FDR_6D": "Energy Meters — Extruders & Stock Prep",
    # Energy Meters — Mixing Plant
    "CAPACITOR_BANBURY_5_FDR_6A": "Energy Meters — Mixing Plant",
    # Energy Meters — Substation & Switchgear
    "10MVA_132_6_6KV_INCOM3_FDR_1A": "Energy Meters — Substation & Switchgear",
    "4MW_SOLAR_INCOM4_FDR_5": "Energy Meters — Substation & Switchgear",
    "TRANSF_20_25MVA_INCOM1_FDR_4": "Energy Meters — Substation & Switchgear",
    "CAPACITOR_FEEDER_FDR_05A": "Energy Meters — Substation & Switchgear",
    "CAPACITOR_QUITOPLEX_FDR_9A": "Energy Meters — Substation & Switchgear",
    "UTILITY_TRFO_TR27_FDR_12": "Energy Meters — Substation & Switchgear",
    "UTY_TRANFOR_TR28_FDR_8A": "Energy Meters — Substation & Switchgear",
    "EMG_LGT_TF_500KVA_TR29_FDR_12": "Energy Meters — Substation & Switchgear",
    "COMMON_OG_FDR_8C": "Energy Meters — Substation & Switchgear",
    "COMMON_OG_FDR_9C": "Energy Meters — Substation & Switchgear",
    # OPC / System Diagnostics
    "ServerStatus": "OPC / System Diagnostics",
    "UPosition_Actual": "OPC / System Diagnostics",
}


def assign_machine_group(machine_name: str) -> str:
    """Dynamically assign the Level-1 Machine Group for any InfluxDB `machine` tag value."""
    if not machine_name:
        return "Other / Uncategorized"
    if machine_name in EXACT_MACHINE_GROUP:
        return EXACT_MACHINE_GROUP[machine_name]

    upper = machine_name.upper()

    # 1. OPC / Kepware system tags
    if machine_name.startswith("_"):
        return "OPC / System Diagnostics"

    # 2. Energy Meters (check feeder patterns before production names so e.g. MIXER_8_FDR_1 goes to Energy Meters)
    if upper.startswith("SPARE_"):
        return "Energy Meters — Spare Feeders"
    if (
        upper.startswith("HT_6_6KV_")
        or upper.startswith("INCOMER")
        or upper.startswith("BUSCOUPLER")
        or upper.startswith("BUS_COUPLER")
        or upper.startswith("BUS_SECT_")
        or "_CAPACITOR_" in upper
        or upper.startswith("CAPACITOR_")
    ):
        return "Energy Meters — Substation & Switchgear"
    if "_FDR_" in upper:
        if re.match(r"^MIXER_(\d+|SCADA)_", upper) or "BANBURY" in upper:
            return "Energy Meters — Mixing Plant"
        if any(k in upper for k in ("EXTRUD", "BEAD", "QUINTOPLEX", "QUATRAPLEX")):
            return "Energy Meters — Extruders & Stock Prep"
        return "Energy Meters — Utilities & Auxiliaries"

    # 3. Production / OT Machines (dynamic pattern rules for existing + future machines)
    if re.match(r"^BANBURY_\d+", upper) or ("BANBURY" in upper and "MIXER" in upper):
        return "Banbury Mixers"
    if upper.endswith("-SMART") or "_MIXER-SMART" in upper:
        return "Smart Mixers"
    if "CURING" in upper:
        return "Curing Presses"
    if re.match(r"^BJ_\d+_STAGE_", upper) or re.match(r"^TBM_", upper):
        return "Building Machines (BJ)"
    if "TYRE_UNIFORMITY" in upper or re.match(r"^ZF_\d+", upper):
        return "Tyre Uniformity (ZF)"
    if any(k in upper for k in ("EXTRUDER", "EXTUDER", "EEXTUDER", "EXT_MAIN_PLC", "EXT_DIE")):
        return "Extruders"
    if "BEAD_APEX" in upper or "BEAD_WIND" in upper:
        return "Bead & Apex"
    if any(k in upper for k in ("CUTTER", "INNER_LINER", "IL_LETOFF", "PLY_")):
        return "Cutters, Ply & Inner Liner"
    if any(k in upper for k in ("CALENDER", "MILL_")):
        return "Calender & Mill"
    if any(k in upper for k in ("PAINTING", "GISLOTICA")):
        return "Painting & Gislotica"
    if any(k in upper for k in ("CHEMICAL", "BOILER")):
        return "Chemical & Boilers"

    return "Other / Uncategorized"


def _natural_sort_key(text: str):
    """Sort strings naturally so CURING_4401 appears before CURING_14801."""
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", text)]


def group_machines(
    machine_names: List[str],
    include_diagnostics: bool = True,
    include_spares: bool = True,
) -> Dict[str, List[str]]:
    """Group a flat list of InfluxDB `machine` values into `{Machine Group: [Sub-Machines]}`."""
    buckets: Dict[str, List[str]] = {}
    for name in machine_names:
        grp = assign_machine_group(name)
        if not include_diagnostics and grp == "OPC / System Diagnostics":
            continue
        if not include_spares and grp == "Energy Meters — Spare Feeders":
            continue
        buckets.setdefault(grp, []).append(name)

    ordered: Dict[str, List[str]] = {}
    for grp in MACHINE_GROUP_ORDER:
        if grp in buckets:
            ordered[grp] = sorted(buckets[grp], key=_natural_sort_key)
    for grp in sorted(buckets.keys()):
        if grp not in ordered:
            ordered[grp] = sorted(buckets[grp], key=_natural_sort_key)
    return ordered


# ---------------------------------------------------------------------------
# CTQ (Critical to Quality) Tag Filtering Rules
# ---------------------------------------------------------------------------
# Layer 2: Optional exact per-machine overrides {machine_name: [tag_names]}
CTQ_EXACT_TAGS: Dict[str, List[str]] = {}

# PLC I/O, alarms, counters, and HMI noise excluded from CTQ matching
_CTQ_EXCLUDE_RE = re.compile(
    r"(?:_di\d+_|_do\d+_|_cmd$|_f_b$|fdbk|fault|alarm|interlock|reset|"
    r"barcode|counter|tyre_count|product_count|stack_light|yellow_light|"
    r"msg_hmi|hmi_error|hmi_warning|cpu_clock|quit_|_stw\d+|digital_input|reserved)",
    re.IGNORECASE,
)

# Layer 1: Process-critical tag patterns per Machine Group
_ENERGY_CTQ_PATTERNS = [
    r"watts_total",
    r"wh_received",
    r"wh_delivered",
    r"pf_ave",
    r"current_total",
    r"voltage_ll_avg",
    r"voltage_ln_avg",
    r"frequency",
    r"maximum_demand",
    r"va_total",
    r"var_total",
]

CTQ_GROUP_PATTERNS: Dict[str, List[str]] = {
    "Banbury Mixers": [
        r"batch_?temp", r"batch_?energy", r"batch_?mixing_?time", r"ram_?press", r"rampressure",
        r"ramdowntime", r"motor_?power", r"motor_?current", r"motor_?speed", r"mixer_main_motor",
        r"mixer_amps", r"mixer_kw", r"mixer_motor_rpm", r"mixer_speed", r"mxng_temp",
        r"dust_stop_temp", r"mixer_bearing_temp", r"winding_temp", r"carbon_wt", r"oil_wt",
        r"poly_wt", r"setpoint",
    ],
    "Smart Mixers": [
        r"act_temp", r"act_energy", r"act_rampressure", r"act_cycletime", r"act_time",
        r"batch_temp", r"mix_sp_", r"motor_power", r"motor_current", r"motor_speed",
        r"polymer_actual_weight", r"polymer_set_weight", r"polymer_delta_weight", r"wts_",
    ],
    "Curing Presses": [
        r"platen_temp", r"mold_tem", r"internal_temp", r"int_temp", r"internal_press",
        r"int_press", r"shape_pressure", r"shaping_press", r"clamping_force", r"clpf",
        r"jacket_temp", r"hydraulic_oil_temp", r"hyd_press", r"steam_press",
        r"bladder_n2_leak", r"curing_running_total_time", r"total_elapse_time",
        r"d_tem_dev", r"d_inpre", r"d_intemp",
    ],
    "Building Machines (BJ)": [
        r"cycle_time", r"motor_current", r"motor_temp", r"letoff_.*current",
        r"tension", r"pressure", r"speed", r"width", r"length",
    ],
    "Tyre Uniformity (ZF)": [
        r"rim_width", r"act_speed", r"refspeed", r"geometry", r"positionprecentbelt",
        r"rfv", r"lfv", r"conicity", r"plysteer", r"force", r"balance",
    ],
    "Extruders": [
        r"temp", r"press", r"speed", r"torque", r"current", r"width",
        r"thickness", r"zone_", r"weight", r"dancer",
    ],
    "Bead & Apex": [
        r"apex_height", r"apex_thickness", r"bead_width", r"dogear_size", r"fold_size",
        r"open_bead_joint", r"maximum_open_in_mm", r"maximum_overlap_ratio",
    ],
    "Cutters, Ply & Inner Liner": [
        r"temp", r"press", r"speed", r"tension", r"width", r"length", r"lvdt", r"current",
    ],
    "Calender & Mill": [
        r"roll_surface_temp", r"temp", r"pressure", r"bending_pr", r"spdfb",
        r"rpm", r"current", r"draw_set", r"draw_n", r"thickness", r"gap",
    ],
    "Painting & Gislotica": [
        r"flowmeter.*(actual|value|bot|top)", r"f_time_paint", r"f_time_tire",
        r"tire_external_diameter", r"tolerance_weight", r"weight_error", r"temp",
    ],
    "Energy Meters — Mixing Plant": _ENERGY_CTQ_PATTERNS,
    "Energy Meters — Extruders & Stock Prep": _ENERGY_CTQ_PATTERNS,
    "Energy Meters — Substation & Switchgear": _ENERGY_CTQ_PATTERNS,
    "Energy Meters — Utilities & Auxiliaries": _ENERGY_CTQ_PATTERNS,
    "Energy Meters — Spare Feeders": _ENERGY_CTQ_PATTERNS,
}

_FALLBACK_CTQ_PATTERNS = [
    r"temp", r"press", r"speed", r"power", r"current", r"energy", r"weight", r"torque", r"flow", r"force",
]


def filter_ctq_tags(group_name: str, machine_name: str, tags: List[str]) -> List[str]:
    """Return only Critical-to-Quality (CTQ) tags for the given machine."""
    if not tags:
        return []
    if machine_name in CTQ_EXACT_TAGS:
        allowed = set(CTQ_EXACT_TAGS[machine_name])
        return [t for t in tags if t in allowed]

    patterns = CTQ_GROUP_PATTERNS.get(group_name, _FALLBACK_CTQ_PATTERNS)
    include_re = re.compile("|".join(patterns), re.IGNORECASE)
    return [t for t in tags if not _CTQ_EXCLUDE_RE.search(t) and include_re.search(t)]


# ---------------------------------------------------------------------------
# InfluxDB Flux Query Helpers
# ---------------------------------------------------------------------------
def _post_flux(query: str, timeout: int = 60) -> str:
    """Execute a Flux query against InfluxDB v2 and return raw CSV text."""
    body = {
        "query": query,
        "type": "flux",
        "dialect": {"annotations": [], "header": True, "delimiter": ","},
    }
    resp = _SESSION.post(
        f"{INFLUX_URL.rstrip('/')}/api/v2/query",
        params={"org": INFLUX_ORG},
        json=body,
        timeout=timeout,
    )
    if not resp.ok:
        raise RuntimeError(f"InfluxDB {resp.status_code}: {resp.text[:500]}")
    return resp.text


@st.cache_data(ttl=300, show_spinner=False)
def fetch_all_machines(lookback: str = "-365d") -> List[str]:
    """Fetch all distinct `machine` tag values from the bucket."""
    query = f'''
import "influxdata/influxdb/schema"
schema.tagValues(bucket: "{BUCKET}", tag: "machine", start: {lookback})
'''
    csv_text = _post_flux(query, timeout=30)
    if not csv_text.strip():
        return []
    df = pd.read_csv(io.StringIO(csv_text))
    if "_value" not in df.columns:
        return []
    return sorted(df["_value"].dropna().astype(str).unique().tolist())


@st.cache_data(ttl=300, show_spinner=False)
def fetch_tags_for_machine(machine: str, lookback: str = "-90d") -> List[str]:
    """Fetch all distinct `tag_name` values for a given `machine` (falls back to -365d if empty)."""
    safe_machine = machine.replace('"', '\\"')
    for window in (lookback, "-365d") if lookback != "-365d" else (lookback,):
        query = f'''
import "influxdata/influxdb/schema"
schema.tagValues(
  bucket: "{BUCKET}",
  tag: "tag_name",
  predicate: (r) => r.machine == "{safe_machine}",
  start: {window}
)
'''
        csv_text = _post_flux(query, timeout=30)
        if not csv_text.strip():
            continue
        df = pd.read_csv(io.StringIO(csv_text))
        if "_value" in df.columns:
            tags = sorted(df["_value"].dropna().astype(str).unique().tolist(), key=lambda s: s.lower())
            if tags:
                return tags
    return []


def resolve_auto_window(duration_seconds: float) -> str:
    """Choose a sensible aggregateWindow period based on query span."""
    if duration_seconds <= 1800:
        return "5s"
    if duration_seconds <= 3600:
        return "10s"
    if duration_seconds <= 6 * 3600:
        return "1m"
    if duration_seconds <= 24 * 3600:
        return "5m"
    if duration_seconds <= 7 * 86400:
        return "15m"
    if duration_seconds <= 30 * 86400:
        return "1h"
    return "6h"


def build_flux_query(
    machine: str,
    tags: List[str],
    start_flux: str,
    stop_flux: Optional[str],
    window_every: Optional[str],
    agg_fn: str = "mean",
) -> str:
    """Build a Flux query for one machine and one or more tag_name values."""
    safe_machine = machine.replace('"', '\\"')
    tag_clauses = " or ".join(
        f'r.tag_name == "{t.replace(chr(34), chr(92) + chr(34))}"' for t in tags
    )
    range_clause = (
        f"range(start: {start_flux}, stop: {stop_flux})"
        if stop_flux
        else f"range(start: {start_flux})"
    )

    lines = [
        f'from(bucket: "{BUCKET}")',
        f"  |> {range_clause}",
        f'  |> filter(fn: (r) => r.machine == "{safe_machine}")',
        f"  |> filter(fn: (r) => {tag_clauses})",
    ]
    if window_every and window_every != "raw":
        if agg_fn in ("mean", "min", "max", "sum", "median"):
            lines.append("  |> toFloat()")
        lines.append(
            f"  |> aggregateWindow(every: {window_every}, fn: {agg_fn}, createEmpty: false)"
        )
    lines.append('  |> keep(columns: ["_time", "machine", "tag_name", "_value"])')
    lines.append('  |> sort(columns: ["_time"])')
    return "\n".join(lines)


def _decode_ieee754_val(val: float) -> float:
    """Decode a 32-bit integer PLC register storing an IEEE-754 float."""
    if pd.isna(val) or val == 0:
        return 0.0 if val == 0 else val
    iv = int(round(val))
    try:
        if 100_000_000 <= iv <= 0xFFFFFFFF:
            decoded = struct.unpack(">f", struct.pack(">I", iv))[0]
        elif -0x80000000 <= iv <= -100_000_000:
            decoded = struct.unpack(">f", struct.pack(">i", iv))[0]
        else:
            return float(val)
        return float(decoded) if pd.notna(decoded) and abs(decoded) < 1e12 else float(val)
    except Exception:
        return float(val)


def _apply_ieee754_decoding(
    df: pd.DataFrame,
    window_every: Optional[str],
    agg_fn: str,
) -> pd.DataFrame:
    """Decode raw 32-bit int registers to IEEE-754 floats, then aggregate if requested."""
    if df.empty or "_value_num" not in df.columns or not df["_value_num"].notna().any():
        return df

    out = df.copy()
    out["_value_num"] = out["_value_num"].apply(_decode_ieee754_val)
    out["_value"] = out["_value_num"]

    if window_every and window_every != "raw" and "_time_ist" in out.columns:
        pandas_rule = (
            window_every.replace("s", "s").replace("m", "min").replace("h", "h").replace("d", "D")
        )
        agg_map = {"mean": "mean", "last": "last", "min": "min", "max": "max", "sum": "sum", "count": "count", "median": "median"}
        fn = agg_map.get(agg_fn, "mean")
        parts = []
        for (mach, tag), grp in out.groupby(["machine", "tag_name"], sort=False):
            s = grp.set_index("_time_ist")["_value_num"].resample(pandas_rule).agg(fn).dropna()
            if s.empty:
                continue
            part = pd.DataFrame(
                {
                    "_time_ist": s.index,
                    "_time": s.index.tz_convert(UTC),
                    "machine": mach,
                    "tag_name": tag,
                    "_value": s.values,
                    "_value_num": s.values,
                }
            )
            parts.append(part)
        if parts:
            out = pd.concat(parts, ignore_index=True).sort_values("_time").reset_index(drop=True)
    return out


@st.cache_data(ttl=30, show_spinner=False)
def query_timeseries(
    machine: str,
    tags: Tuple[str, ...],
    start_flux: str,
    stop_flux: Optional[str],
    window_every: Optional[str],
    agg_fn: str = "mean",
    decode_ieee754: bool = False,
) -> Tuple[pd.DataFrame, str, float, bool]:
    """Execute the Flux query and return `(df, flux_query, elapsed_ms, fell_back_to_raw)`."""
    if not machine or not tags:
        return pd.DataFrame(), "", 0.0, False

    # When decoding IEEE-754 32-bit ints, fetch raw points first (or `last` per window)
    # so we never average raw bit-patterns before decoding.
    flux_window = "raw" if decode_ieee754 else window_every
    flux_q = build_flux_query(machine, list(tags), start_flux, stop_flux, flux_window, agg_fn)
    t0 = py_time.perf_counter()
    fell_back_to_raw = False

    try:
        csv_text = _post_flux(flux_q, timeout=60)
    except RuntimeError as exc:
        if flux_window and flux_window != "raw":
            flux_q = build_flux_query(machine, list(tags), start_flux, stop_flux, "raw", agg_fn)
            csv_text = _post_flux(flux_q, timeout=60)
            fell_back_to_raw = True
        else:
            raise exc

    elapsed_ms = (py_time.perf_counter() - t0) * 1000.0

    if not csv_text.strip():
        return pd.DataFrame(columns=["_time", "machine", "tag_name", "_value"]), flux_q, elapsed_ms, fell_back_to_raw

    df = pd.read_csv(io.StringIO(csv_text))
    if "_time" in df.columns:
        df = df[df["_time"] != "_time"].copy()
        df["_time"] = pd.to_datetime(df["_time"], utc=True, format="ISO8601", errors="coerce")
        df = df.dropna(subset=["_time"])
        df["_time_ist"] = df["_time"].dt.tz_convert(IST)

    if "_value" in df.columns:
        numeric_vals = pd.to_numeric(df["_value"], errors="coerce")
        if numeric_vals.notna().any():
            df["_value_num"] = numeric_vals
        else:
            df["_value_num"] = pd.Series(dtype="float64", index=df.index)

    keep_cols = [c for c in ["_time_ist", "_time", "machine", "tag_name", "_value", "_value_num"] if c in df.columns]
    df = df[keep_cols].sort_values("_time").reset_index(drop=True)

    if decode_ieee754:
        df = _apply_ieee754_decoding(df, window_every, agg_fn)

    return df, flux_q, elapsed_ms, fell_back_to_raw


# ---------------------------------------------------------------------------
# UI Constants & Light Styling (works in both light and dark Streamlit themes)
# ---------------------------------------------------------------------------
LINE_COLORS = [
    "#3B82F6",  # Industrial Steel Blue
    "#F59E0B",  # Industrial Amber
    "#10B981",  # Emerald
    "#8B5CF6",  # Muted Violet
    "#EC4899",  # Rose
    "#06B6D4",  # Cyan
    "#EAB308",  # Yellow
    "#F97316",  # Orange
]
TIME_PRESETS = {
    "Last 15 minutes": ("-15m", 15 * 60),
    "Last 1 hour": ("-1h", 3600),
    "Last 6 hours": ("-6h", 6 * 3600),
    "Last 24 hours": ("-24h", 24 * 3600),
    "Last 7 days": ("-7d", 7 * 86400),
    "Last 30 days": ("-30d", 30 * 86400),
    "Custom": (None, None),
}

WINDOW_OPTIONS = ["Auto", "Raw", "10s", "1m", "5m", "15m", "1h", "6h", "1d"]

AGG_LABELS = {
    "mean": "Average",
    "last": "Last value",
    "min": "Minimum",
    "max": "Maximum",
    "sum": "Sum",
    "count": "Count",
    "median": "Median",
}


def _resolve_time_range(preset: str) -> Tuple[str, Optional[str], float]:
    """Return `(start_flux, stop_flux, duration_seconds)`. Draws custom inputs in the sidebar."""
    if preset != "Custom":
        start_flux, secs = TIME_PRESETS[preset]
        return start_flux, None, float(secs)

    now_ist = datetime.now(IST)
    default_start = (now_ist - timedelta(hours=6)).date()
    c1, c2 = st.columns(2)
    with c1:
        s_date = st.date_input("From date", value=default_start, key="custom_s_date")
        e_date = st.date_input("To date", value=now_ist.date(), key="custom_e_date")
    with c2:
        s_time = st.time_input("From time", value=time(0, 0), key="custom_s_time")
        e_time = st.time_input("To time", value=now_ist.time().replace(microsecond=0), key="custom_e_time")

    start_dt = datetime.combine(s_date, s_time, tzinfo=IST).astimezone(UTC)
    end_dt = datetime.combine(e_date, e_time, tzinfo=IST).astimezone(UTC)
    if end_dt <= start_dt:
        st.warning("End is before start. Showing 15 minutes from the start time.")
        end_dt = start_dt + timedelta(minutes=15)

    span_secs = max((end_dt - start_dt).total_seconds(), 60.0)
    return start_dt.strftime("%Y-%m-%dT%H:%M:%SZ"), end_dt.strftime("%Y-%m-%dT%H:%M:%SZ"), span_secs


def _fmt(value: float) -> str:
    """Format numbers cleanly without overflowing KPI cards."""
    if pd.isna(value):
        return "—"
    abs_v = abs(value)
    if abs_v >= 100_000:
        text = f"{value:,.0f}"
    elif abs_v >= 1_000:
        text = f"{value:,.2f}".rstrip("0").rstrip(".")
    else:
        text = f"{value:,.3f}".rstrip("0").rstrip(".")
    return "0" if text == "-0" else text


def _tag_summary(df: pd.DataFrame) -> pd.DataFrame:
    """One row per tag, so values from different tags are never mixed together."""
    rows = []
    for tag, sub in df.groupby("tag_name", sort=False):
        nums = sub["_value_num"].dropna()
        has_nums = not nums.empty
        rows.append(
            {
                "Tag": tag,
                "Latest": _fmt(nums.iloc[-1]) if has_nums else str(sub["_value"].iloc[-1]),
                "Average": _fmt(nums.mean()) if has_nums else "—",
                "Min": _fmt(nums.min()) if has_nums else "—",
                "Max": _fmt(nums.max()) if has_nums else "—",
                "Points": f"{len(sub):,}",
            }
        )
    return pd.DataFrame(rows)


def _render_summary(df: pd.DataFrame) -> None:
    """Big number cards for a single tag, a compact table for several tags."""
    summary = _tag_summary(df)
    if len(summary) == 1:
        row = summary.iloc[0]
        for col, label in zip(st.columns(4), ["Latest", "Average", "Min", "Max"]):
            with col.container(border=True):
                st.metric(label, row[label])
    else:
        st.dataframe(summary, use_container_width=True, hide_index=True)


def _render_chart(df: pd.DataFrame, show_slider: bool, dual_axis: bool = False) -> go.Figure:
    """Build a clean Plotly time-series figure with optional dual Y-axis for 2-tag comparison."""
    fig = go.Figure()
    tags = df["tag_name"].unique().tolist()
    use_dual = dual_axis and len(tags) == 2

    for idx, tag in enumerate(tags):
        sub = df[df["tag_name"] == tag]
        y_col = "_value_num" if sub["_value_num"].notna().any() else "_value"
        color = LINE_COLORS[idx % len(LINE_COLORS)]
        yaxis_id = "y2" if (use_dual and idx == 1) else "y"
        fig.add_trace(
            go.Scatter(
                x=sub["_time_ist"],
                y=sub[y_col],
                mode="lines",
                name=tag,
                yaxis=yaxis_id,
                line=dict(color=color, width=2),
                hovertemplate="%{y:,.3f}<extra>%{fullData.name}</extra>" if y_col == "_value_num" else "%{y}<extra>%{fullData.name}</extra>",
            )
        )

    layout_kwargs = dict(
        template="plotly_dark",
        paper_bgcolor="#171C26",
        plot_bgcolor="#12161E",
        height=300,
        margin=dict(l=12, r=15 if use_dual else 12, t=28, b=8),
        font=dict(family='system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif', color="#CBD5E1", size=12),
        hovermode="x unified",
        showlegend=True,
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0, bgcolor="rgba(0,0,0,0)"),
        xaxis=dict(
            title="Time (IST)",
            title_font=dict(size=12, color="#94A3B8"),
            tickfont=dict(size=11, color="#94A3B8"),
            gridcolor="#232A38",
            zerolinecolor="#2A3242",
            hoverformat="%d %b %Y, %H:%M:%S",
            rangeslider=dict(visible=show_slider),
        ),
        yaxis=dict(
            title=tags[0] if len(tags) == 1 or use_dual else "Value",
            title_font=dict(size=12, color=LINE_COLORS[0] if use_dual else "#94A3B8"),
            tickfont=dict(size=11, color=LINE_COLORS[0] if use_dual else "#94A3B8"),
            gridcolor="#232A38",
            zerolinecolor="#2A3242",
        ),
    )

    if use_dual:
        layout_kwargs["yaxis2"] = dict(
            title=tags[1],
            title_font=dict(size=12, color=LINE_COLORS[1]),
            tickfont=dict(size=11, color=LINE_COLORS[1]),
            overlaying="y",
            side="right",
            showgrid=False,
        )

    fig.update_layout(**layout_kwargs)
    return fig


# ---------------------------------------------------------------------------
def render_plant_data_explorer() -> None:
    st.markdown(
        """
    <style>
        /* Hide Streamlit Deploy button for a clean industrial control-room look */
        [data-testid="stAppDeployButton"] { display: none; }

        /* Unified matte industrial dark palette & clean system sans-serif */
        html, body, [class*="css"], .stApp {
            font-family: system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
            background-color: #101318 !important;
            color: #E2E8F0 !important;
        }
        header[data-testid="stHeader"] {
            background-color: #101318 !important;
        }

        /* Compact page spacing so header + KPIs + full chart fit above the fold */
        .block-container {
            padding-top: 2.5rem;
            padding-bottom: 0.75rem;
        }

        /* Cohesive matte sidebar (replaces mismatched default #262730) */
        section[data-testid="stSidebar"] {
            background-color: #141820 !important;
            border-right: 1px solid #232936 !important;
            min-width: 315px !important;
            max-width: 340px !important;
        }
        section[data-testid="stSidebar"] .block-container {
            padding-top: 1.5rem;
        }

        /* Sidebar section headers: crisp uppercase tracked labels */
        .sidebar-section-title {
            font-size: 0.75rem;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.07em;
            color: #60A5FA;
            border-bottom: 1px solid #232936;
            padding-bottom: 4px;
            margin: 10px 0 8px 0;
        }

        /* Inputs, dropdowns, buttons & expanders */
        div[data-baseweb="select"] > div,
        div[data-baseweb="input"] > div {
            background-color: #101318 !important;
            border-color: #2A3242 !important;
            color: #E2E8F0 !important;
            border-radius: 6px !important;
        }
        /* Replace default coral-red multiselect tags with matte slate-blue */
        span[data-baseweb="tag"] {
            background-color: #1E293B !important;
            border: 1px solid #334155 !important;
            color: #E2E8F0 !important;
        }
        .stButton > button, .stDownloadButton > button {
            background-color: #171C26 !important;
            border: 1px solid #2A3242 !important;
            color: #E2E8F0 !important;
            border-radius: 6px !important;
            font-size: 0.85rem !important;
            font-weight: 600 !important;
        }
        .stButton > button:hover, .stDownloadButton > button:hover {
            border-color: #3B82F6 !important;
            background-color: #1D2432 !important;
        }

        /* Elevated matte KPI cards */
        [data-testid="stVerticalBlockBorderWrapper"] {
            background-color: #171C26 !important;
            border-color: #262D3B !important;
            border-radius: 6px !important;
        }
        [data-testid="stMetricValue"] {
            font-size: 1.35rem !important;
            font-weight: 700 !important;
            font-variant-numeric: tabular-nums;
            color: #F8FAFC !important;
            line-height: 1.25 !important;
        }
        [data-testid="stMetricLabel"] {
            font-size: 0.7rem !important;
            font-weight: 600 !important;
            text-transform: uppercase;
            letter-spacing: 0.06em;
            color: #94A3B8 !important;
        }

        /* Tabs: replace default coral-red underline with steel-blue */
        button[data-baseweb="tab"] {
            color: #94A3B8 !important;
            font-size: 0.875rem !important;
            font-weight: 600 !important;
        }
        button[data-baseweb="tab"][aria-selected="true"] {
            color: #60A5FA !important;
        }
        div[data-baseweb="tab-highlight"] {
            background-color: #3B82F6 !important;
        }

        /* Structured top header bar with clear typographic hierarchy */
        .explorer-header {
            display: flex;
            align-items: center;
            justify-content: space-between;
            flex-wrap: wrap;
            gap: 10px;
            padding-bottom: 8px;
            margin-bottom: 6px;
            border-bottom: 1px solid #232936;
        }
        .explorer-title {
            font-size: 1.625rem;
            font-weight: 700;
            color: #F8FAFC;
            margin: 0;
            line-height: 1.2;
            letter-spacing: -0.01em;
        }
        .explorer-subtitle {
            font-size: 0.8125rem;
            color: #94A3B8;
            margin-top: 2px;
        }
        .status-pills {
            display: flex;
            align-items: center;
            gap: 8px;
            flex-wrap: wrap;
        }
        .status-pill {
            display: inline-flex;
            align-items: center;
            gap: 6px;
            padding: 4px 10px;
            border-radius: 5px;
            font-size: 0.75rem;
            font-weight: 600;
            border: 1px solid #2A3242;
            background: #171C26;
            color: #CBD5E1;
        }
        .status-pill-ok {
            border-color: rgba(16, 185, 129, 0.4);
            color: #34D399;
            background: rgba(16, 185, 129, 0.09);
        }
        .status-pill-err {
            border-color: rgba(239, 68, 68, 0.4);
            color: #F87171;
            background: rgba(239, 68, 68, 0.09);
        }
        .dot {
            width: 7px;
            height: 7px;
            border-radius: 50%;
            display: inline-block;
        }
        .dot-ok { background-color: #10B981; }
        .dot-err { background-color: #EF4444; }

        /* Machine subheader block (proportional step below main title) */
        .machine-heading {
            font-size: 1.125rem;
            font-weight: 600;
            color: #E2E8F0;
            margin: 2px 0 0 0;
            line-height: 1.3;
        }
        .machine-meta {
            font-size: 0.8125rem;
            color: #94A3B8;
            margin: 2px 0 8px 0;
        }
    </style>
    """,
        unsafe_allow_html=True,
    )

    # Main App Layout
    # ---------------------------------------------------------------------------
    try:
        all_machines = fetch_all_machines()
        connection_ok = True
        connection_err = ""
    except Exception as exc:
        all_machines = []
        connection_ok = False
        connection_err = str(exc)

    st.markdown(
        """
        <div class="explorer-header">
            <div class="explorer-title">Plant Data Explorer</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    if not connection_ok:
        st.error("Could not connect to the database. Check the network and try again.")
        st.stop()

    # ---------------------------------------------------------------------------
    # Sidebar: all selections, top to bottom
    # ---------------------------------------------------------------------------
    with st.sidebar:
        st.markdown('<div class="sidebar-section-title">1. Select Data</div>', unsafe_allow_html=True)
        # Filled after the settings below are read, but shown above them
        machine_area = st.container()

        st.markdown('<div class="sidebar-section-title">2. Time Range</div>', unsafe_allow_html=True)
        selected_preset = st.selectbox(
            "Time range",
            options=list(TIME_PRESETS.keys()),
            index=2,  # Default: Last 6 hours
            key="time_preset",
            label_visibility="collapsed",
        )
        start_flux, stop_flux, span_secs = _resolve_time_range(selected_preset)

        with st.expander("Advanced settings"):
            selected_window = st.selectbox(
                "Group data every",
                options=WINDOW_OPTIONS,
                index=0,
                key="agg_window",
                help="Auto picks a suitable interval. Raw shows every recorded point.",
            )
            selected_agg = st.selectbox(
                "Value shown for each interval",
                options=list(AGG_LABELS.keys()),
                format_func=AGG_LABELS.get,
                index=0,
                disabled=selected_window == "Raw",
                key="agg_fn",
            )
            dual_axis = st.checkbox(
                "Use separate Y-axes (2 tags)",
                value=True,
                help="When 2 tags are selected, plot each on its own Y-axis so different scales stay readable.",
            )
            show_rangeslider = st.checkbox("Show zoom slider under chart", value=False)
            include_spares = st.checkbox("Include spare feeders", value=False)
            include_diag = st.checkbox("Include system diagnostics", value=False)
            ieee_slot = st.empty()

    grouped_machines = group_machines(
        all_machines,
        include_diagnostics=include_diag,
        include_spares=include_spares,
    )

    if not grouped_machines:
        st.warning("No machines found for the current filter settings.")
        st.stop()

    with machine_area:
        selected_group = st.selectbox(
            "Machine group",
            options=list(grouped_machines.keys()),
            format_func=lambda g: f"{g} ({len(grouped_machines[g])})",
            key="lvl1_machine_group",
        )
        selected_sub_machine = st.selectbox(
            "Machine",
            options=grouped_machines[selected_group],
            key="lvl2_sub_machine",
        )

        try:
            available_tags = fetch_tags_for_machine(selected_sub_machine)
        except Exception as exc:
            st.error(f"Failed to load tags for `{selected_sub_machine}`: {exc}")
            available_tags = []

        ctq_only = st.checkbox(
            "CTQ only (Critical to Quality)",
            value=False,
            key="ctq_only_filter",
            help="Filter the tag list to process-critical quality tags for this machine.",
        )

        if ctq_only:
            selectable_tags = filter_ctq_tags(selected_group, selected_sub_machine, available_tags)
            tag_label = f"CTQ Tags ({len(selectable_tags)} of {len(available_tags)})"
            tag_key = f"lvl3_ctq_tags_{selected_sub_machine}"
        else:
            selectable_tags = available_tags
            tag_label = f"Tags ({len(available_tags)} available)"
            tag_key = f"lvl3_tags_{selected_sub_machine}"

        if ctq_only and not selectable_tags:
            st.info("No CTQ tags matched for this machine. Uncheck **CTQ only** to view all tags.")
            selected_tags = []
        else:
            selected_tags = st.multiselect(
                tag_label,
                options=selectable_tags,
                default=selectable_tags[:1],
                key=tag_key,
                placeholder="Select one or more tags",
            )

    is_banbury = selected_group == "Banbury Mixers"
    with ieee_slot:
        decode_ieee754 = st.checkbox(
            "Decode 32-bit int as float (Banbury)",
            value=is_banbury,
            key=f"decode_ieee754_{is_banbury}",
            help="Converts raw 32-bit integer PLC registers (e.g. Banbury 1–5) into real °C / kW / RPM values.",
        )

    if selected_window == "Raw":
        effective_window = "raw"
        agg_label = "Every recorded point"
    else:
        effective_window = resolve_auto_window(span_secs) if selected_window == "Auto" else selected_window
        agg_label = f"{AGG_LABELS[selected_agg]} every {effective_window}"

    # ---------------------------------------------------------------------------
    # Query Execution & Visualization (Auto-refreshes every 60s)
    # ---------------------------------------------------------------------------
    if not selected_tags:
        st.info("Select at least one tag from the left panel to see data.")
        st.stop()


    @st.fragment(run_every="60s")
    def _render_live_data() -> None:
        with st.spinner("Loading data..."):
            try:
                df, executed_flux, elapsed_ms, fell_back = query_timeseries(
                    machine=selected_sub_machine,
                    tags=tuple(selected_tags),
                    start_flux=start_flux,
                    stop_flux=stop_flux,
                    window_every=effective_window,
                    agg_fn=selected_agg,
                    decode_ieee754=decode_ieee754,
                )
            except Exception as exc:
                st.error(f"Query failed: {exc}")
                return

        local_agg_label = "Every recorded point" if fell_back else agg_label
        if fell_back:
            st.info(
                f"**{AGG_LABELS[selected_agg]}** could not be calculated for this selection "
                "(usually because a tag holds text), so every recorded point is shown."
            )

        st.markdown(
            f'<div class="machine-heading">{selected_sub_machine}</div>'
            f'<div class="machine-meta">{selected_group} &nbsp;•&nbsp; {selected_preset} &nbsp;•&nbsp; {local_agg_label}</div>',
            unsafe_allow_html=True,
        )

        if df.empty:
            st.warning("No data in this time range. Try a longer range, such as Last 7 days.")
            with st.expander("Query details"):
                st.code(executed_flux, language="sql")
            return

        _render_summary(df)

        display_df = df.drop(columns=["_value_num"], errors="ignore").rename(
            columns={"_time_ist": "Time (IST)", "_time": "Time (UTC)", "machine": "Machine", "tag_name": "Tag", "_value": "Value"}
        )
        table_df = display_df.copy()
        if "_value_num" in df.columns and df["_value_num"].notna().any():
            table_df["Value"] = df["_value_num"].apply(lambda v: _fmt(v) if pd.notna(v) else "")

        tab_graph, tab_table = st.tabs(["Chart", "Data"])

        with tab_graph:
            st.plotly_chart(_render_chart(df, show_rangeslider, dual_axis=dual_axis), use_container_width=True)

        with tab_table:
            st.dataframe(
                table_df,
                use_container_width=True,
                height=410,
                hide_index=True,
                column_config={
                    "Time (IST)": st.column_config.DatetimeColumn(format="DD MMM YYYY, HH:mm:ss"),
                    "Time (UTC)": None,  # hidden on screen, still included in the CSV
                },
            )
            st.download_button(
                label="Download CSV",
                data=display_df.to_csv(index=False).encode("utf-8"),
                file_name=f"{selected_sub_machine}_{selected_preset.replace(' ', '_')}.csv",
                mime="text/csv",
            )

        with st.expander("Query details"):
            st.caption(f"{len(df):,} rows  •  query took {elapsed_ms:.0f} ms")
            st.code(executed_flux, language="sql")


    _render_live_data()

# ==============================================================================
# SECTION 2: ENERGY DASHBOARD
# ==============================================================================
TAG_NAME = "Wh_Received"

# --- 2. SQL Server (MES Production) Configuration ---
# Replace these placeholders with your actual SQL Server details:
SQLSERVER_SERVER = "10.200.203.162"      # e.g., "10.200.xxx.xxx" or "localhost"
SQLSERVER_PORT = "1433"                                # e.g., "1433"
SQLSERVER_DATABASE = "MESInterface"                    # Database name
SQLSERVER_SCHEMA = "MM"                                # Database schema
SQLSERVER_TABLE = "O_productionM"                      # Production table name
SQLSERVER_USERNAME = "JKBTP_USER"      # e.g., "sa"
SQLSERVER_PASSWORD = "JK@$userbtp"      # e.g., "YourStrongPasswordHere"

PRODUCTION_MACHINE_NAMES = {
    "BANBURY - 05": "0205",
    "BANBURY - 06": "0206",
}

# --- Tag Metadata Catalog ---
TAG_CATALOG = {
    # Active Energy
    "Wh_Received": {"unit": "kWh", "category": "Energy", "type": "cumulative", "desc": "Active Energy Consumption"},
    # Active Power
    "Watts_Total": {"unit": "kW", "category": "Active Power", "type": "instantaneous", "desc": "Total Active Power"},
    "Watts_R_phase": {"unit": "kW", "category": "Active Power", "type": "instantaneous", "desc": "R-Phase Power"},
    "Watts_Y_phase": {"unit": "kW", "category": "Active Power", "type": "instantaneous", "desc": "Y-Phase Power"},
    "Watts_B_phase": {"unit": "kW", "category": "Active Power", "type": "instantaneous", "desc": "B-Phase Power"},
    # Current
    "Current_Total": {"unit": "A", "category": "Current", "type": "instantaneous", "desc": "Total Current"},
    "Current_R_phase": {"unit": "A", "category": "Current", "type": "instantaneous", "desc": "R-Phase Current"},
    "Current_Y_phase": {"unit": "A", "category": "Current", "type": "instantaneous", "desc": "Y-Phase Current"},
    "Current_B_phase": {"unit": "A", "category": "Current", "type": "instantaneous", "desc": "B-Phase Current"},
    # Voltage
    "V_R_phase": {"unit": "V", "category": "Voltage", "type": "instantaneous", "desc": "R-Phase Voltage"},
    "V_Y_phase": {"unit": "V", "category": "Voltage", "type": "instantaneous", "desc": "Y-Phase Voltage"},
    "V_B_phase": {"unit": "V", "category": "Voltage", "type": "instantaneous", "desc": "B-Phase Voltage"},
    # Power Factor
    "PF_Ave": {"unit": "PF", "category": "Power Factor", "type": "instantaneous", "desc": "Average Power Factor"},
    "PF_R_phase": {"unit": "PF", "category": "Power Factor", "type": "instantaneous", "desc": "R-Phase Power Factor"},
    "PF_Y_phase": {"unit": "PF", "category": "Power Factor", "type": "instantaneous", "desc": "Y-Phase Power Factor"},
    "PF_B_phase": {"unit": "PF", "category": "Power Factor", "type": "instantaneous", "desc": "B-Phase Power Factor"},
    # Frequency
    "Frequency": {"unit": "Hz", "category": "Frequency", "type": "instantaneous", "desc": "Grid Frequency"}
}

# --- Integrated SLD Mapping (from Equipment & Meter Group Specification) ---
SLD_SPECIFICATION = {
    "roots": {
        "Mixing Plant": {
            "equipment": {
                "BANBURY - 05": {
                    "cal": "PLUS",
                    "kw": "415.4 kW",
                    "meters": {
                        "EM - 351": {
                            "meter_group": "EM - 351 - TR-18 MIXER -5 FOLLOWER TRANSFORMER",
                            "machine_id": "EM_351_MIXER_5_FOLLOWER_TR18_FDR_1",
                            "cal": "PLUS",
                            "kw": "185.4 kW"
                        },
                        "EM - 352": {
                            "meter_group": "EM - 352 - TR-17 MIXER -5 MASTER TRANSFORMER",
                            "machine_id": "EM_352_MIXER_5_MASTER_TR17_FDR_3",
                            "cal": "PLUS",
                            "kw": "198.2 kW"
                        },
                        "EM - 353": {
                            "meter_group": "EM - 353 - TR-20 MIXER -5 AUX. TRANSFORMER",
                            "machine_id": "EM_353_MIXER_5_AUX_TR20_FDR_4",
                            "cal": "PLUS",
                            "kw": "31.8 kW"
                        }
                    }
                },
                "BANBURY - 06": {
                    "cal": "PLUS",
                    "kw": "432.0 kW",
                    "meters": {
                        "EM - 361": {
                            "meter_group": "EM - 361 - TR-22 MIXER-6 MASTER TRANSFORMER",
                            "machine_id": "EM_361_MIXER_6_MASTER_TR22_FDR_13",
                            "cal": "PLUS",
                            "kw": "204.6 kW"
                        },
                        "EM - 362": {
                            "meter_group": "EM - 362 - TR-21 MIXER-6 FOLLOWER TRANSFORMER",
                            "machine_id": "EM_362_MIXER_6_FOLLOWER_TR21_FDR_14",
                            "cal": "PLUS",
                            "kw": "192.1 kW"
                        },
                        "EM - 363": {
                            "meter_group": "EM - 350 - TR-25 MIXER -6 AUX. TRANSFORMER",
                            "machine_id": "EM_350_MIXER_6_AUX_TR25_FDR_01A",
                            "cal": "PLUS",
                            "kw": "35.3 kW"
                        }
                    }
                },
                "BANBURY - 07": {
                    "cal": "PLUS",
                    "kw": "520.0 kW",
                    "meters": {
                        "EM - 348": {
                            "meter_group": "EM - 348 - TR-23 MIXER -7(BOTTOM) 550 LTR TANDEM-1 TRANSFORMER",
                            "machine_id": "EM_348_MIXER_7_TANDEM_1_TR23_FDR_04A",
                            "cal": "PLUS",
                            "kw": "268.5 kW"
                        },
                        "EM - 349": {
                            "meter_group": "EM - 349 - TR-24 MIXER -7(TOP) 320 LTR TANDEM-2 TRANSFORMER",
                            "machine_id": "EM_349_MIXER_7_TANDEM_2_TR24_FDR_03A",
                            "cal": "PLUS",
                            "kw": "212.0 kW"
                        },
                        "EM - 359": {
                            "meter_group": "EM - 359 - TR-26 MIXER-7 AUX. TRANSFORMER",
                            "machine_id": "EM_359_MIXER_7_AUX_TR26_FDR_11",
                            "cal": "PLUS",
                            "kw": "39.5 kW"
                        }
                    }
                }
            }
        },
        "Stock": {
            "equipment": {
                "QUINTOPLEX EXTRUDER": {
                    "cal": "NONE",
                    "kw": "115.4 kW",
                    "meters": {
                        "EM - 357": {
                            "meter_group": "EM - 357 - TR-19 QUINTOPLEX TRANSFORMER",
                            "machine_id": "EM_357_PCR_EXTRUDER_TR19_FDR_9",
                            "cal": "NONE",
                            "kw": "115.4 kW"
                        }
                    }
                }
            }
        }
    },
    # Backward compatibility flat equipment view
    "equipment": {
        "BANBURY - 05": {
            "cal": "PLUS",
            "kw": "415.4 kW",
            "meters": {
                "EM - 351": {
                    "meter_group": "EM - 351 - TR-18 MIXER -5 FOLLOWER TRANSFORMER",
                    "machine_id": "EM_351_MIXER_5_FOLLOWER_TR18_FDR_1",
                    "cal": "PLUS",
                    "kw": "185.4 kW"
                },
                "EM - 352": {
                    "meter_group": "EM - 352 - TR-17 MIXER -5 MASTER TRANSFORMER",
                    "machine_id": "EM_352_MIXER_5_MASTER_TR17_FDR_3",
                    "cal": "PLUS",
                    "kw": "198.2 kW"
                },
                "EM - 353": {
                    "meter_group": "EM - 353 - TR-20 MIXER -5 AUX. TRANSFORMER",
                    "machine_id": "EM_353_MIXER_5_AUX_TR20_FDR_4",
                    "cal": "PLUS",
                    "kw": "31.8 kW"
                }
            }
        },
        "BANBURY - 06": {
            "cal": "PLUS",
            "kw": "432.0 kW",
            "meters": {
                "EM - 361": {
                    "meter_group": "EM - 361 - TR-22 MIXER-6 MASTER TRANSFORMER",
                    "machine_id": "EM_361_MIXER_6_MASTER_TR22_FDR_13",
                    "cal": "PLUS",
                    "kw": "204.6 kW"
                },
                "EM - 362": {
                    "meter_group": "EM - 362 - TR-21 MIXER-6 FOLLOWER TRANSFORMER",
                    "machine_id": "EM_362_MIXER_6_FOLLOWER_TR21_FDR_14",
                    "cal": "PLUS",
                    "kw": "192.1 kW"
                },
                "EM - 363": {
                    "meter_group": "EM - 350 - TR-25 MIXER -6 AUX. TRANSFORMER",
                    "machine_id": "EM_350_MIXER_6_AUX_TR25_FDR_01A",
                    "cal": "PLUS",
                    "kw": "35.3 kW"
                }
            }
        },
        "BANBURY - 07": {
            "cal": "PLUS",
            "kw": "520.0 kW",
            "meters": {
                "EM - 348": {
                    "meter_group": "EM - 348 - TR-23 MIXER -7(BOTTOM) 550 LTR TANDEM-1 TRANSFORMER",
                    "machine_id": "EM_348_MIXER_7_TANDEM_1_TR23_FDR_04A",
                    "cal": "PLUS",
                    "kw": "268.5 kW"
                },
                "EM - 349": {
                    "meter_group": "EM - 349 - TR-24 MIXER -7(TOP) 320 LTR TANDEM-2 TRANSFORMER",
                    "machine_id": "EM_349_MIXER_7_TANDEM_2_TR24_FDR_03A",
                    "cal": "PLUS",
                    "kw": "212.0 kW"
                },
                "EM - 359": {
                    "meter_group": "EM - 359 - TR-26 MIXER-7 AUX. TRANSFORMER",
                    "machine_id": "EM_359_MIXER_7_AUX_TR26_FDR_11",
                    "cal": "PLUS",
                    "kw": "39.5 kW"
                }
            }
        },
        "QUINTOPLEX EXTRUDER": {
            "cal": "NONE",
            "kw": "115.4 kW",
            "meters": {
                "EM - 357": {
                    "meter_group": "EM - 357 - TR-19 QUINTOPLEX TRANSFORMER",
                    "machine_id": "EM_357_PCR_EXTRUDER_TR19_FDR_9",
                    "cal": "NONE",
                    "kw": "115.4 kW"
                }
            }
        },
        "COMPRESSOR": {
            "cal": "PLUS",
            "kw": "0.0 kW",
            "meters": {
                "EM - 834": {"meter_group": "EM - 834 - HP COMPRESSOR -1", "machine_id": "EM_834_HP_COMPRESSOR_1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 843": {"meter_group": "EM - 843 - HP COMPRESSOR -2", "machine_id": "EM_843_HP_COMPRESSOR_2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 831": {"meter_group": "EM - 831 - MP COMPRESSOR-1", "machine_id": "EM_831_MP_COMPRESSOR_1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 832": {"meter_group": "EM - 832 - MP COMPRESSOR-2", "machine_id": "EM_832_MP_COMPRESSOR_2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 844": {"meter_group": "EM - 844 - MP COMPRESSOR-3", "machine_id": "EM_844_MP_COMPRESSOR_3", "cal": "PLUS", "kw": "0.0 kW"}
            }
        },
        "CHILLER": {
            "cal": "PLUS",
            "kw": "0.0 kW",
            "meters": {
                "EM - 847": {"meter_group": "EM - 847 - PROCESS TRANE CHILLER", "machine_id": "EM_847_PROCESS_TRANE_CHILLER", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 827": {"meter_group": "EM - 827 - AHU TRANE CHILLER -01", "machine_id": "EM_827_AHU_TRANE_CHILLER_01", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 828": {"meter_group": "EM - 828 - AHU TRANE CHILLER -02", "machine_id": "EM_828_AHU_TRANE_CHILLER_02", "cal": "PLUS", "kw": "0.0 kW"}
            }
        },
        "CHILLER PUMP": {
            "cal": "PLUS",
            "kw": "0.0 kW",
            "meters": {
                "EM - 826": {"meter_group": "EM - 826 - PROCESS CHILD WATER SUPPLY PUMP-1", "machine_id": "EM_826_PROCESS_CHILLED_WATER_SUPPLY_PUMP_1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 845": {"meter_group": "EM - 845 - PROCESS CHILD WATER SUPPLY PUMP-2", "machine_id": "EM_845_PROCESS_CHILLED_WATER_SUPPLY_PUMP_2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 830": {"meter_group": "EM - 830 - AHU CHILD WATER SUPPLY PUMP- 1", "machine_id": "EM_830_AHU_CHILLED_WATER_SUPPLY_PUMP_1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 833": {"meter_group": "EM - 833 - AHU CHILD WATER SUPPLY PUMP- 2", "machine_id": "EM_833_AHU_CHILLED_WATER_SUPPLY_PUMP_2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 842": {"meter_group": "EM - 842 - AHU CHILD WATER SUPPLY PUMP- 3", "machine_id": "EM_842_AHU_CHILLED_WATER_SUPPLY_PUMP_3", "cal": "PLUS", "kw": "0.0 kW"}
            }
        },
        "PROCESS AND COOLING WATER": {
            "cal": "PLUS",
            "kw": "0.0 kW",
            "meters": {
                "EM - 803": {"meter_group": "EM - 803 - HVAC COOLING WATER SUPPLY PUMP -1", "machine_id": "EM_803_HVAC_COOLING_WATER_SUPPLY_PUMP_1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 806": {"meter_group": "EM - 806 - HVAC COOLING WATER SUPPLY PUMP -2", "machine_id": "EM_806_HVAC_COOLING_WATER_SUPPLY_PUMP_2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 815": {"meter_group": "EM - 815 - HVAC COOLING WATER SUPPLY PUMP -3", "machine_id": "EM_815_HVAC_COOLING_WATER_SUPPLY_PUMP_3", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 801": {"meter_group": "EM - 801 - POWER PACK WATER SUPPLY PUMP - 1", "machine_id": "EM_801_POWER_PACK_WATER_SUPPLY_PUMP_1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 818": {"meter_group": "EM - 818 - POWER PACK WATER SUPPLY PUMP - 2", "machine_id": "EM_818_POWER_PACK_WATER_SUPPLY_PUMP_2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 804": {"meter_group": "EM - 804 - HVAC COOLING TOWER FAN MOTOR-1", "machine_id": "EM_804_HVAC_COOLING_TOWER_FAN_MOTOR_1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 805": {"meter_group": "EM - 805 - HVAC COOLING TOWER FAN MOTOR-2", "machine_id": "EM_805_HVAC_COOLING_TOWER_FAN_MOTOR_2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 813": {"meter_group": "EM - 813 - HVAC COOLING TOWER FAN MOTOR-3", "machine_id": "EM_813_HVAC_COOLING_TOWER_FAN_MOTOR_3", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 824": {"meter_group": "EM - 824 - HVAC CT SIDE STREAM FILTER SUPPLY PUMP-1", "machine_id": "EM_824_HVAC_CT_SIDE_STREAM_FILTER_SUPPLY_PUMP_1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 825": {"meter_group": "EM - 825 - HVAC CT SIDE STREAM FILTER SUPPLY PUMP-2", "machine_id": "EM_825_HVAC_CT_SIDE_STREAM_FILTER_SUPPLY_PUMP_2", "cal": "PLUS", "kw": "0.0 kW"}
            }
        },
        "HYDRAULIC PUMP": {
            "cal": "PLUS",
            "kw": "0.0 kW",
            "meters": {
                "EM - 880": {"meter_group": "EM - 880 - EJECTOR CT SIDE STREAM FILTER SUPPLY PUMP-1", "machine_id": "EM_880_EJTR_CT_PMP1_VFD_FDR_3F5", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 881": {"meter_group": "EM - 881 - EJECTOR CT SIDE STREAM FILTER SUPPLY PUMP-2", "machine_id": "EM_881_EJTR_CT_PMP2_VFD_FDR_9F5", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 856": {"meter_group": "EM - 856 - EJECTOR WATER SUPPLY PUMP-1", "machine_id": "EM_856_EJTR_PMP1_FDR_1F4", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 869": {"meter_group": "EM - 869 - EJECTOR WATER SUPPLY PUMP-2", "machine_id": "EM_869_EJTR_DRN_PMP2_FDR_8F4", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 871": {"meter_group": "EM - 871 - EJECTOR WATER SUPPLY PUMP-3", "machine_id": "EM_871_EJTR_DRN_PMP3_FDR_9F2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 857": {"meter_group": "EM - 857 - EJECTOR FANLESS CT TRANSFER PUMP-1", "machine_id": "EM_857_EJTR_CT_PMP1_FDR_2F1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 873": {"meter_group": "EM - 873 - EJECTOR FANLESS CT TRANSFER PUMP-2", "machine_id": "EM_873_EJTR_CT_PMP2_FDR_10F1", "cal": "PLUS", "kw": "0.0 kW"}
            }
        },
        "CBD/HBD": {
            "cal": "PLUS",
            "kw": "0.0 kW",
            "meters": {
                "EM - 876": {"meter_group": "EM - 876 - MAIN DRAIN WATER TRANSFER PUMP-1", "machine_id": "EM_876_MN_WATER_PMP1_FDR_4F3", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 877": {"meter_group": "EM - 877 - MAIN DRAIN WATER TRANSFER PUMP-2", "machine_id": "EM_877_MN_WATER_PMP2_FDR_8F5", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 878": {"meter_group": "EM - 878 - CIIRCULATION DRAIN CONDENSATE WATER PUMP-1", "machine_id": "EM_878_CIRCL_DRN_COND_PMP1_FDR_4F2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 879": {"meter_group": "EM - 879 - CIIRCULATION DRAIN CONDENSATE WATER PUMP-2", "machine_id": "EM_879_CIRCL_DRN_COND_PMP2_FDR_9F4", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 854": {"meter_group": "EM - 854 - EJECTOR DRAIN WATER TRANSFER PUMP-1", "machine_id": "EM_854_EJTR_DRN_PMP1_FDR_1F1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 870": {"meter_group": "EM - 870 - EJECTOR DRAIN WATER TRANSFER PUMP-2", "machine_id": "EM_870_EJTR_DRAIN_PUMP2_FDR_9F1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 867": {"meter_group": "EM - 867 - EJECTOR COOLING TOWER FAN", "machine_id": "EM_867_EJTR_CLNG_FAN_FDR_8F2", "cal": "PLUS", "kw": "0.0 kW"}
            }
        },
        "DM PLANT": {
            "cal": "PLUS",
            "kw": "0.0 kW",
            "meters": {
                "EM - 822": {"meter_group": "EM - 822 - SERVICE WATER PUMP - 1", "machine_id": "EM_822_SERVICE_WATER_PUMP_1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 823": {"meter_group": "EM - 823 - SERVICE WATER PUMP - 2", "machine_id": "EM_823_SERVICE_WATER_PUMP_2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 807": {"meter_group": "EM - 807 - SOFT WATER PUMP - 1", "machine_id": "EM_807_SOFT_WATER_PUMP_1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 814": {"meter_group": "EM - 814 - SOFT WATER PUMP - 2", "machine_id": "EM_814_SOFT_WATER_PUMP_2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 820": {"meter_group": "EM - 820 - DM WATER PUMP - 1", "machine_id": "EM_820_DM_WATER_PUMP_1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 821": {"meter_group": "EM - 821 - DM WATER PUMP - 2", "machine_id": "EM_821_DM_WATER_PUMP_2", "cal": "PLUS", "kw": "0.0 kW"}
            }
        },
        "FIRE FIGHTING": {
            "cal": "PLUS",
            "kw": "0.0 kW",
            "meters": {
                "EM - 796": {"meter_group": "EM - 796 - FIRE PUMP MOTOR -1", "machine_id": "EM_796_FIRE_PUMP_MOTOR_1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 797": {"meter_group": "EM - 797 - FIRE PUMP MOTOR -2", "machine_id": "EM_797_FIRE_PUMP_MOTOR_2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 799": {"meter_group": "EM - 799 - JOCKEY PUMP -1", "machine_id": "EM_799_JOCKEY_PUMP_1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 800": {"meter_group": "EM - 800 - JOCKEY PUMP -2", "machine_id": "EM_800_JOCKEY_PUMP_2", "cal": "PLUS", "kw": "0.0 kW"}
            }
        },
        "AHU": {
            "cal": "PLUS",
            "kw": "0.0 kW",
            "meters": {
                "EM - 438": {"meter_group": "EM - 438 - AIR WASHER SYSTEM 1ST FLOOR BB5", "machine_id": "EM_438_AIR_WASH_SYST_FDR_2A", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 439": {"meter_group": "EM - 439 - AIR WASHER SYSTEM 1ST FLOOR BB5", "machine_id": "EM_439_AIR_WASH_SYST_FDR_2B", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 448": {"meter_group": "EM - 448 - AIR WASHER SYSTEM 2ND FLOOR BB5", "machine_id": "EM_448_AIR_WASH_SYST_FDR_4A", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 479": {"meter_group": "EM - 479 - AIR WASHER SYSTEM QUINTOPLEX AHU", "machine_id": "EM_479_AIR_WASH_SYST_AHU_FDR_2A", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 969": {"meter_group": "EM - 969 - AIR WASHER SYSTEM BB7", "machine_id": "EM_969_AIR_WASHER_SYSTEM_BB7", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 1015": {"meter_group": "EM - 1015 - AIR WASHER SYSTEM BB7", "machine_id": "EM_1015_AIR_WASHER_SYSTEM_BB7", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 579": {"meter_group": "EM - 579 - AIR WASHER SYSTEM BEAD FOR APEX AREA", "machine_id": "EM_579_AIR_WASHER_SYSTEM_BEAD_APEX", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 582": {"meter_group": "EM - 582 - AIR WASHER SYSTEM BEAD FOR EXTRUDER AREA", "machine_id": "EM_582_AIR_WASHER_SYSTEM_BEAD_EXTRUDER", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 725": {"meter_group": "EM - 725 - LUWA AHU-1 VMI-1&2", "machine_id": "EM_725_LUWA_AHU1_VM1_VM2_FDR_5F4", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 730": {"meter_group": "EM - 730 - LUWA AHU-2 VMI-3&4", "machine_id": "EM_730_LUWA_AHU2_VM3_VM4_FDR_6F5", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 717": {"meter_group": "EM - 717 - LUWA AHU-3 MESNAC-1&2", "machine_id": "EM_717_LUWA_AHU3_MESNAC_1_2_FDR_2F4", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 720": {"meter_group": "EM - 720 - LUWA AHU-4 MESNAC-3&4", "machine_id": "EM_720_LUWA_AHU4_MESNAC_3_4_FDR_3F4", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 734": {"meter_group": "EM - 734 - AHU -1 TRUNCH-7", "machine_id": "EM_734_AIR_WASH_SYSTM1_FDR_2F4", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 752": {"meter_group": "EM - 752 - AHU -2 TRUNCH-7", "machine_id": "EM_752_AIR_WASH_SYSTM_2_FDR_6F3", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 746": {"meter_group": "EM - 746 - AHU -1 TRUNCH-8", "machine_id": "EM_746_AHU1_TRUNCH_8_FDR_5F2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 747": {"meter_group": "EM - 747 - AHU -2 TRUNCH-8", "machine_id": "EM_747_AHU2_TRUNCH_8_FDR_5F3", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 732": {"meter_group": "EM - 732 - ZF AHU", "machine_id": "EM_732_SPARE_FDR_2F1", "cal": "PLUS", "kw": "0.0 kW"}
            }
        },
        "FUME": {
            "cal": "PLUS",
            "kw": "0.0 kW",
            "meters": {
                "EM - 736": {"meter_group": "EM - 736 - FUME EXTRACTION SYSTEM-1 TRUNCH - 7", "machine_id": "EM_736_FUME_EXTRAT_SYS1_FDR_3F2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 737": {"meter_group": "EM - 737 - FUME EXTRAXTION SYSTEM-2 TRUNCH - 7", "machine_id": "EM_737_FUME_EXTRAT_SYS2_FDR_3F3", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 751": {"meter_group": "EM - 751 - FUME EXTRACTION SYSTEM-1 TRUNCH - 8", "machine_id": "EM_751_FUME_EXTRAC_SYS1_TR8_FDR_6F2", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 741": {"meter_group": "EM - 741 - FUME EXTRAXTION SYSTEM-2 TRUNCH - 8", "machine_id": "EM_741_SPARE_FDR_4F2", "cal": "PLUS", "kw": "0.0 kW"}
            }
        },
        "EXHAUST FAN": {
            "cal": "PLUS",
            "kw": "0.0 kW",
            "meters": {
                "EM - 469": {"meter_group": "EM - 469 - EXTHUST FAN PANEL BB5", "machine_id": "EM_469_EXHAUST_FAN_PNL_FDR_7F", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 499": {"meter_group": "EM - 499 - QUINTOPLEX EXHUST FAN PANEL", "machine_id": "EM_499_EXHUST_FAN_PANEL_FDR_5E", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 973": {"meter_group": "EM - 973 - EXHUAST FAN BB7", "machine_id": "EM_973_EXHAUST_FAN_BB7", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 1026": {"meter_group": "EM - 1026 - EXHUST FAN BB7", "machine_id": "EM_1026_EXHAUST_FAN_BB7", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 944": {"meter_group": "EM - 944 - EXHUAST FAN BB6", "machine_id": "EM_944_EXHAUST_FAN_BB6", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 600": {"meter_group": "EM - 600 - EXHUST FAN PANEL QUADRUPLEX", "machine_id": "EM_600_EXHAUST_FAN_PANEL_QUADRUPLEX", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 735": {"meter_group": "EM - 735 - EXHUST FAN TRENCH -7", "machine_id": "EM_735_EXHUST_FAN_TRENCH7_FDR_3F1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 740": {"meter_group": "EM - 740 - EXHUST FAN TRENCH -8", "machine_id": "EM_740_EXHUST_FAN_TRNCH8_FDR_4F1", "cal": "PLUS", "kw": "0.0 kW"},
                "EM - 750": {"meter_group": "EM - 750 - EXHUST FAN FF AREA", "machine_id": "EM_750_EXHST_FAN_FF_AREA_FDR_6F1", "cal": "PLUS", "kw": "0.0 kW"}
            }
        }
    }
}

# Machine equipment specification and meters mapping (derived directly from SLD_SPECIFICATION)
EQUIPMENT_SPEC = {
    eq_name: {m_id: m_data["machine_id"] for m_id, m_data in eq_data["meters"].items()}
    for eq_name, eq_data in SLD_SPECIFICATION["equipment"].items()
}

DEFAULT_GROUP_TARGETS = {
    "BANBURY - 05": 19500.0,
    "BANBURY - 06": 24000.0,
    "BANBURY - 07": 15000.0,
}
for _eq, _tgt in DEFAULT_GROUP_TARGETS.items():
    st.session_state.setdefault(f"target_grp_{_eq}", _tgt)

# ==============================================================================
# --- Visual Theme (dark, minimal) ---
# ==============================================================================
ACCENT = "#2DD4BF"
PEAK_COLOR = "#F5B84B"
SERIES_COLORS = ["#2DD4BF", "#8B9BB8", "#6EA8FE", "#C792EA", "#7DD3FC", "#A3E635", "#F472B6", "#94A3B8"]



def kpi_card(label, value, unit="", tag=None, pct=None, sub=None):
    """Minimal KPI card (HTML). `pct` draws a thin proportion bar, `tag` an amber pill, `sub` an amber note."""
    tag_html = f'<span class="kpi-tag">{tag}</span>' if tag else ""
    unit_html = f' <span class="kpi-unit">{unit}</span>' if unit else ""
    bar_html = (
        f'<div class="kpi-bar"><div class="kpi-bar-fill" style="width:{max(0.0, min(100.0, pct)):.1f}%"></div></div>'
        if pct is not None else ""
    )
    sub_html = f'<div class="kpi-sub">{sub}</div>' if sub else ""
    return (
        f'<div class="kpi-card"><div class="kpi-head"><div class="kpi-label">{label}</div>{tag_html}</div>'
        f'<div class="kpi-value">{value}{unit_html}</div>{sub_html}{bar_html}</div>'
    )


# ==============================================================================
# --- 1. Equipment Groups & SLD Hierarchy Helper ---
# ==============================================================================
@st.cache_resource
def get_influx_client():
    return InfluxDBClient(url=INFLUX_URL, token=INFLUX_TOKEN, org=INFLUX_ORG, timeout=30000)

def get_integrated_groups():
    """Generates the primary equipment groups mapped from SLD specification."""
    groups = {}
    for eq_name, eq_data in SLD_SPECIFICATION["equipment"].items():
        groups[eq_name] = {}
        for meter_id, m_data in eq_data["meters"].items():
            short_lbl = m_data["meter_group"].split(" - ", 2)[-1] if " - " in m_data["meter_group"] else meter_id
            groups[eq_name][f"{meter_id} ({short_lbl})"] = m_data["machine_id"]
    return groups

GROUPS = get_integrated_groups()

# Fallback list of core EM_* energy meters if InfluxDB is unreachable at startup
_FALLBACK_ENERGY_METERS = [
    "EM_336_10MVA_132_6_6KV_INCOM3_FDR_1A",
    "EM_339_TRANSF_20_25MVA_INCOM1_FDR_4",
    "EM_340_MW_SOLAR_INCOM4_FDR_5",
    "EM_348_MIXER_7_TANDEM_1_TR23_FDR_04A",
    "EM_349_MIXER_7_TANDEM_2_TR24_FDR_03A",
    "EM_350_MIXER_6_AUX_TR25_FDR_01A",
    "EM_351_MIXER_5_FOLLOWER_TR18_FDR_1",
    "EM_352_MIXER_5_MASTER_TR17_FDR_3",
    "EM_353_MIXER_5_AUX_TR20_FDR_4",
    "EM_357_PCR_EXTRUDER_TR19_FDR_9",
    "EM_359_MIXER_7_AUX_TR26_FDR_11",
    "EM_361_MIXER_6_MASTER_TR22_FDR_13",
    "EM_362_MIXER_6_FOLLOWER_TR21_FDR_14",
]


def _meter_sort_key(name: str):
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", name)]


@st.cache_data(ttl=300, show_spinner=False)
def fetch_live_energy_meters(lookback: str = "-30d") -> list:
    """Dynamically fetch all active EM_* energy meters from InfluxDB, falling back to _FALLBACK_ENERGY_METERS."""
    try:
        client = get_influx_client()
        q = f'''
import "influxdata/influxdb/schema"
schema.tagValues(
  bucket: "{BUCKET}",
  tag: "machine",
  predicate: (r) => r.machine =~ /^EM_\\d+_/,
  start: {lookback}
)
'''
        tables = client.query_api().query(q, org=INFLUX_ORG)
        meters = sorted(
            {str(rec.get_value()) for tbl in tables for rec in tbl.records if rec.get_value()},
            key=_meter_sort_key,
        )
        return meters if meters else list(_FALLBACK_ENERGY_METERS)
    except Exception:
        return list(_FALLBACK_ENERGY_METERS)


def _format_meter_label(m: str) -> str:
    """Display EM_331_... as 'EM 331 - ...' so searching 'em 331' (with space) matches."""
    return re.sub(r"^EM_(\d+)_", r"EM \1 - ", m)


ALL_ENERGY_METERS = fetch_live_energy_meters()

# Auto-build 1:1 legacy alias map (EM_351_MIXER_5_... <-> MIXER_5_...) for seamless historical queries
_suffix_counts = {}
for _em in ALL_ENERGY_METERS:
    _suf = re.sub(r"^EM_\d+_", "", _em)
    _suffix_counts[_suf] = _suffix_counts.get(_suf, 0) + 1

LEGACY_TO_CANONICAL = {"4MW_SOLAR_INCOM4_FDR_5": "EM_340_MW_SOLAR_INCOM4_FDR_5"}
CANONICAL_TO_LEGACY = {"EM_340_MW_SOLAR_INCOM4_FDR_5": "4MW_SOLAR_INCOM4_FDR_5"}
for _em in ALL_ENERGY_METERS:
    _suf = re.sub(r"^EM_\d+_", "", _em)
    if _suffix_counts.get(_suf) == 1 and _suf != _em:
        LEGACY_TO_CANONICAL[_suf] = _em
        CANONICAL_TO_LEGACY[_em] = _suf


def _expand_machine_ids(machine_ids) -> list:
    """Include unique legacy machine IDs alongside canonical EM_* IDs so historical + live data merge."""
    expanded = []
    seen = set()
    for m in machine_ids:
        for cand in (m, CANONICAL_TO_LEGACY.get(m)):
            if cand and cand not in seen:
                seen.add(cand)
                expanded.append(cand)
    return expanded


def _normalize_machine_id(m: str) -> str:
    return LEGACY_TO_CANONICAL.get(m, m)



# ==============================================================================
# --- 2. Data Fetching & Calculation Engines ---
# ==============================================================================
def get_shift_name(dt: datetime) -> str:
    """Classifies a timestamp (in IST) into Shift 1, Shift 2, or Shift 3."""
    t = dt.time()
    if time(7, 0) <= t < time(15, 0):
        return "Shift 1 (07:00 - 15:00)"
    elif time(15, 0) <= t < time(23, 0):
        return "Shift 2 (15:00 - 23:00)"
    else:
        return "Shift 3 (23:00 - 07:00)"

def _postprocess_influx_df(df):
    """Standardizes InfluxDB DataFrame output, converting timestamps to IST and assigning shift."""
    if isinstance(df, list):
        valid_tables = [t for t in df if t is not None and not t.empty]
        df = pd.concat(valid_tables, ignore_index=True) if valid_tables else pd.DataFrame()
        
    if not df.empty:
        df.drop(columns=[c for c in ["result", "table"] if c in df.columns], inplace=True, errors="ignore")
        if "machine" in df.columns:
            df["machine"] = df["machine"].map(_normalize_machine_id)
        df['_time'] = pd.to_datetime(df['_time']).dt.tz_convert(IST)
        # Vectorised shift labels (same rules as get_shift_name: 07-15, 15-23, 23-07)
        hrs = df['_time'].dt.hour
        df['shift'] = np.select(
            [(hrs >= 7) & (hrs < 15), (hrs >= 15) & (hrs < 23)],
            ["Shift 1 (07:00 - 15:00)", "Shift 2 (15:00 - 23:00)"],
            default="Shift 3 (23:00 - 07:00)",
        )
    return df

def fetch_group_data(machines_dict, start_str, stop_str=None):
    """Fetches raw readings for a single production day or rolling window (Wh_Received and Watts_Total) with NO aggregation."""
    client = get_influx_client()
    query_api = client.query_api()
    machine_names = _expand_machine_ids(list(machines_dict.values()))
    
    filters = []
    for m in machine_names:
        filters.append(f'(r.machine == "{m}" and (r.tag_name == "Wh_Received" or r.tag_name == "Watts_Total"))')
            
    tag_machine_conditions = " or ".join(filters)
    range_clause = f'range(start: {start_str}, stop: {stop_str})' if stop_str else f'range(start: {start_str})'
    
    query = f'''
    from(bucket: "{BUCKET}")
      |> {range_clause}
      |> filter(fn: (r) => r._measurement == "machine_metrics" and r._field == "value" and ({tag_machine_conditions}))
      |> keep(columns:["_time", "machine", "tag_name", "_value"])
    '''
    try:
        df = query_api.query_data_frame(query=query, org=INFLUX_ORG)
        return _postprocess_influx_df(df)
    except Exception as e:
        st.error(f"Error fetching data from InfluxDB: {e}")
        return pd.DataFrame()


@st.cache_data(ttl=600, max_entries=10, show_spinner=False)
def _fetch_raw_cached(machine_items: tuple, start_utc: str, stop_utc: str, refresh_slot: int = 0):
    """Raw (unaggregated) readings for the Raw data tab, cached; refresh_slot rolls the cache for live windows."""
    return fetch_group_data(dict(machine_items), start_utc, stop_utc)


@st.cache_data(ttl=600, max_entries=60, show_spinner=False)
def fetch_consumption_data(machine_ids: tuple, start_utc: str, stop_utc: str, power_grain: str, refresh_slot: int = 0):
    """
    Fast data for the Consumption page. Returns (df, error_message).

    Wh_Received: last reading in every 30-min window, stamped at the window END (IST :00 / :30).
        That row is exactly "the meter reading at that boundary", so consumption stays
        final reading - initial reading at every 07:00 / 15:00 / 23:00 / hour / 30-min boundary,
        at ~48 rows per meter per day instead of ~2,300 raw readings.
    Watts_Total: mean per `power_grain` window (1m / 5m / 15m), stamped at the window START.

    `start_utc` must be 30 min before the selected window so the reading AT the window start is
    included. `refresh_slot` only changes the cache key (live windows refresh every ~20 s).
    """
    query_api = get_influx_client().query_api()
    mach_cond = " or ".join(f'r.machine == "{m}"' for m in _expand_machine_ids(machine_ids))
    base = (f'from(bucket: "{BUCKET}") |> range(start: {start_utc}, stop: {stop_utc}) '
            f'|> filter(fn: (r) => r._measurement == "machine_metrics" and r._field == "value" and ({mach_cond}) ')
    flux_wh = (base + 'and r.tag_name == "Wh_Received") '
               '|> aggregateWindow(every: 30m, fn: last, createEmpty: false) '
               '|> keep(columns: ["_time", "machine", "tag_name", "_value"])')
    flux_pw = (base + 'and r.tag_name == "Watts_Total") '
               f'|> aggregateWindow(every: {power_grain}, fn: mean, createEmpty: false, timeSrc: "_start") '
               '|> keep(columns: ["_time", "machine", "tag_name", "_value"])')
    try:
        parts = []
        for flux in (flux_wh, flux_pw):
            res = query_api.query_data_frame(query=flux, org=INFLUX_ORG)
            if isinstance(res, list):
                res = [t for t in res if t is not None and not t.empty]
                res = pd.concat(res, ignore_index=True) if res else pd.DataFrame()
            if not res.empty:
                parts.append(res)
        df = pd.concat(parts, ignore_index=True) if parts else pd.DataFrame()
        return _postprocess_influx_df(df), None
    except Exception as e:
        return pd.DataFrame(), f"Error fetching data from InfluxDB: {e}"


def calculate_day_and_shifts(df, machines_dict, start_date, end_date=None, s1_end=None, s2_end=None, day_end=None,
                             win_start=None, win_end=None):
    """
    Day / shift consumption per meter for a production date range (each day 07:00 -> 07:00 IST),
    optionally clipped to a custom window [win_start, win_end].

    Uses the meter READING AT each boundary (last reading at or before 07:00 / 15:00 / 23:00 / 07:00,
    clipped to the window), the same method as the monthly Excel report, so dashboard and report agree.
    Pass df fetched slightly before the window start so the reading at the start boundary is known.
    """
    if isinstance(start_date, datetime):
        s_date = start_date.date()
        e_date = day_end.date() - timedelta(days=1) if isinstance(day_end, datetime) else s_date
    else:
        s_date = start_date
        e_date = end_date if end_date is not None else start_date

    win_s = win_start or datetime.combine(s_date, time(7, 0), tzinfo=IST)
    win_e = win_end or datetime.combine(e_date + timedelta(days=1), time(7, 0), tzinfo=IST)

    def _clip(t):
        return min(max(t, win_s), win_e)

    inv_map = {v: k for k, v in machines_dict.items()}
    full_day_rows, s1_rows, s2_rows, s3_rows, matrix_rows = [], [], [], [], []

    # Filter df strictly to Wh_Received for cumulative day & shift consumption calculation
    df_wh = df[df['tag_name'] == 'Wh_Received'] if (not df.empty and 'tag_name' in df.columns) else df
    n_days = max(1, (e_date - s_date).days + 1)

    for machine_name in machines_dict.values():
        display_name = inv_map.get(machine_name, machine_name)
        m_df = df_wh[df_wh['machine'] == machine_name].sort_values(by='_time').reset_index(drop=True) if not df_wh.empty else pd.DataFrame()
        tag_val = m_df['tag_name'].iloc[0] if (not m_df.empty and 'tag_name' in m_df.columns) else TAG_NAME

        if len(m_df) >= 2:
            ts = np.array([t.value for t in m_df['_time']], dtype="int64")
            vals = m_df['_value'].astype(float).to_numpy()

            def reading_at(t):
                idx = int(np.searchsorted(ts, pd.Timestamp(t).value, side="right")) - 1
                return float(vals[max(idx, 0)])

            def points_between(a, b):
                return int(np.searchsorted(ts, pd.Timestamp(b).value, side="right")
                           - np.searchsorted(ts, pd.Timestamp(a).value, side="right"))

            r0_range = reading_at(win_s)
            r3_range = reading_at(win_e)

            m_kwh_s1, m_kwh_s2, m_kwh_s3 = 0.0, 0.0, 0.0
            m_pts_s1, m_pts_s2, m_pts_s3 = 0, 0, 0

            for i in range(n_days):
                d = s_date + timedelta(days=i)
                b0 = _clip(datetime.combine(d, time(7, 0), tzinfo=IST))
                b1 = _clip(datetime.combine(d, time(15, 0), tzinfo=IST))
                b2 = _clip(datetime.combine(d, time(23, 0), tzinfo=IST))
                b3 = _clip(datetime.combine(d + timedelta(days=1), time(7, 0), tzinfo=IST))
                if b0 >= b3:
                    continue
                r0, r1, r2, r3 = reading_at(b0), reading_at(b1), reading_at(b2), reading_at(b3)
                m_kwh_s1 += max(0.0, (r1 - r0) / 1000.0)
                m_kwh_s2 += max(0.0, (r2 - r1) / 1000.0)
                m_kwh_s3 += max(0.0, (r3 - r2) / 1000.0)
                m_pts_s1 += points_between(b0, b1)
                m_pts_s2 += points_between(b1, b2)
                m_pts_s3 += points_between(b2, b3)

            m_kwh_s1 = round(m_kwh_s1, 2)
            m_kwh_s2 = round(m_kwh_s2, 2)
            m_kwh_s3 = round(m_kwh_s3, 2)
            m_kwh_tot = round(m_kwh_s1 + m_kwh_s2 + m_kwh_s3, 2)
            n_pts_win = points_between(win_s, win_e)

            full_day_rows.append({
                "Transformer / Meter": display_name, "Machine ID": machine_name,
                "Tag Name": tag_val, "Data Points": n_pts_win,
                "Start Value": f"{r0_range:,.2f}", "End Value": f"{r3_range:,.2f}", "Consumption (kWh)": m_kwh_tot
            })
            s1_rows.append({
                "Transformer / Meter": display_name, "Machine ID": machine_name,
                "Tag Name": tag_val, "Data Points": m_pts_s1,
                "Start Value": f"{r0_range:,.2f}", "End Value": "-", "Consumption (kWh)": m_kwh_s1
            })
            s2_rows.append({
                "Transformer / Meter": display_name, "Machine ID": machine_name,
                "Tag Name": tag_val, "Data Points": m_pts_s2,
                "Start Value": "-", "End Value": "-", "Consumption (kWh)": m_kwh_s2
            })
            s3_rows.append({
                "Transformer / Meter": display_name, "Machine ID": machine_name,
                "Tag Name": tag_val, "Data Points": m_pts_s3,
                "Start Value": "-", "End Value": f"{r3_range:,.2f}", "Consumption (kWh)": m_kwh_s3
            })
            matrix_rows.append({
                "Transformer / Meter": display_name, "Machine ID": machine_name,
                "Shift 1 (07-15) kWh": m_kwh_s1, "Shift 2 (15-23) kWh": m_kwh_s2,
                "Shift 3 (23-07) kWh": m_kwh_s3, "Full Period (kWh)": m_kwh_tot
            })
        else:
            val = float(m_df['_value'].iloc[0]) if len(m_df) == 1 else 0.0
            val_str = f"{val:,.2f}" if len(m_df) == 1 else "N/A"
            for r_list in [full_day_rows, s1_rows, s2_rows, s3_rows]:
                r_list.append({
                    "Transformer / Meter": display_name, "Machine ID": machine_name,
                    "Tag Name": tag_val, "Data Points": len(m_df),
                    "Start Value": val_str, "End Value": val_str, "Consumption (kWh)": 0.0
                })
            matrix_rows.append({
                "Transformer / Meter": display_name, "Machine ID": machine_name,
                "Shift 1 (07-15) kWh": 0.0, "Shift 2 (15-23) kWh": 0.0,
                "Shift 3 (23-07) kWh": 0.0, "Full Period (kWh)": 0.0
            })
            
    df_day = pd.DataFrame(full_day_rows)
    df_s1 = pd.DataFrame(s1_rows)
    df_s2 = pd.DataFrame(s2_rows)
    df_s3 = pd.DataFrame(s3_rows)
    df_matrix = pd.DataFrame(matrix_rows)
    
    tot_s1 = round(df_matrix["Shift 1 (07-15) kWh"].sum(), 2) if not df_matrix.empty else 0.0
    tot_s2 = round(df_matrix["Shift 2 (15-23) kWh"].sum(), 2) if not df_matrix.empty else 0.0
    tot_day = round(df_matrix["Full Period (kWh)"].sum(), 2) if not df_matrix.empty else 0.0
    tot_s3 = round(tot_day - (tot_s1 + tot_s2), 2)
    
    return df_day, tot_day, df_s1, tot_s1, df_s2, tot_s2, df_s3, tot_s3, df_matrix



# ==============================================================================
# --- 3. SQL Server MES (SPC Production Count) Engine ---
# ==============================================================================
@st.cache_data(ttl=3600)
@st.cache_data(ttl=300, show_spinner=False)
def fetch_daily_production_counts(machine_name: str, start_date: date, end_date: date, start_dt: datetime = None, end_dt: datetime = None):
    """
    Fetches distinct production counts from SQL Server MES interface to calculate SPC.
    Cached for 1 hour (3600s) to minimize SmartDB database load.
    Returns a dictionary mapping {date: production_count} or None if unavailable.
    """
    if pymssql is None:
        return None, "pymssql package is not installed."
        
    if not (SQLSERVER_SERVER and SQLSERVER_USERNAME and SQLSERVER_PASSWORD) or "<YOUR_" in str(SQLSERVER_SERVER) or "<YOUR_" in str(SQLSERVER_PASSWORD):
        return None, "SQL Server credentials not configured."
        
    conn = None
    try:
        conn = pymssql.connect(
            server=SQLSERVER_SERVER, user=SQLSERVER_USERNAME, password=SQLSERVER_PASSWORD,
            database=SQLSERVER_DATABASE, port=SQLSERVER_PORT,
            login_timeout=4, timeout=4
        )
        cursor = conn.cursor()
        
        # Optional exact window (custom time filter); defaults to full production days 07:00 -> 07:00
        start_local = (start_dt or datetime.combine(start_date, time(7, 0), tzinfo=IST)).replace(tzinfo=None)
        end_local = (end_dt or datetime.combine(end_date + timedelta(days=1), time(7, 0), tzinfo=IST)).replace(tzinfo=None)
        
        query = f"""
            SELECT CONVERT(date, DATEADD(hour, -7, [dtandTime])) AS [Business Date],
                   COUNT(DISTINCT [id]) AS [Production Count]
            FROM [{SQLSERVER_SCHEMA}].[{SQLSERVER_TABLE}]
            WHERE [dtandTime] >= %s AND [dtandTime] < %s AND [machineName] = %s
            GROUP BY CONVERT(date, DATEADD(hour, -7, [dtandTime]))
            ORDER BY [Business Date]
        """
        cursor.execute(query, (start_local, end_local, machine_name))
        counts = {}
        for row in cursor.fetchall():
            b_date = row[0].date() if isinstance(row[0], datetime) else row[0]
            counts[b_date] = int(row[1] or 0)
        cursor.close()
        return counts, None
    except Exception as e:
        return None, f"Could not load MES production count: {e}"
    finally:
        if conn:
            conn.close()


@st.cache_data(ttl=3600)
def fetch_curing_tyre_count(start_dt_str: str, stop_dt_str: str):
    """
    Fetches distinct cured tyre count from SMARTMESBTP.dbo.curingpcr to calculate SPC on CT.
    Cached for 1 hour (3600s) to minimize SmartDB database load.
    Query:
        SELECT COUNT(DISTINCT gtbarCode) AS TotalBarcode
        FROM [SMARTMESBTP].[dbo].[curingpcr]
        WHERE [dtandTime] >= %s AND [dtandTime] < %s;
    """
    if pymssql is None:
        return None, "pymssql package is not installed."
        
    if not (SQLSERVER_SERVER and SQLSERVER_USERNAME and SQLSERVER_PASSWORD) or "<YOUR_" in str(SQLSERVER_SERVER) or "<YOUR_" in str(SQLSERVER_PASSWORD):
        return None, "SQL Server credentials not configured."
        
    conn = None
    try:
        conn = pymssql.connect(
            server=SQLSERVER_SERVER, user=SQLSERVER_USERNAME, password=SQLSERVER_PASSWORD,
            database="SMARTMESBTP", port=SQLSERVER_PORT,
            login_timeout=4, timeout=4
        )
        cursor = conn.cursor()
        query = """
            SELECT COUNT(DISTINCT gtbarCode) AS TotalBarcode
            FROM [SMARTMESBTP].[dbo].[curingpcr]
            WHERE [dtandTime] >= %s AND [dtandTime] < %s;
        """
        cursor.execute(query, (start_dt_str, stop_dt_str))
        row = cursor.fetchone()
        count = int(row[0] or 0) if row else 0
        cursor.close()
        return count, None
    except Exception as e:
        return None, f"Could not load Curing PCR tyre count: {e}"
    finally:
        if conn:
            conn.close()


# ==============================================================================
# --- 4. Integrated SLD Tree Renderer & Live Point Query (Wh_Received) ---
# ==============================================================================
@st.cache_data(ttl=3600)
def _fetch_wh_day_baseline_cached(day_date: date):
    """
    Fetches the 07:00 AM IST baseline reading for Wh_Received for all meters on `day_date`.
    Cached for 1 hour only when non-empty so transient timeouts are never cached.
    """
    client = get_influx_client()
    query_api = client.query_api()
    day_start = datetime.combine(day_date, time(7, 0), tzinfo=IST)
    fmt = lambda x: x.astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")

    allowed_machines = {
        m["machine_id"]
        for eq in SLD_SPECIFICATION["equipment"].values()
        for m in eq["meters"].values()
    }

    def _q(start, stop, op):
        query = f'''
        from(bucket: "{BUCKET}")
          |> range(start: {fmt(start)}, stop: {fmt(stop)})
          |> filter(fn: (r) => r._measurement == "machine_metrics" and r._field == "value" and r.tag_name == "Wh_Received")
          |> {op}
          |> keep(columns: ["machine", "_value"])
        '''
        df = query_api.query_data_frame(query=query, org=INFLUX_ORG)
        if isinstance(df, list):
            valid = [t for t in df if t is not None and not t.empty]
            df = pd.concat(valid, ignore_index=True) if valid else pd.DataFrame()
        if df.empty:
            return {}
        out = {}
        for m, v in zip(df["machine"], df["_value"]):
            norm = _normalize_machine_id(m)
            if norm in allowed_machines:
                out[norm] = float(v)
        return out

    baseline = {}
    try:
        # Prefer the reading at/before 07:00 (last() is fast ~0.7s)
        baseline = _q(day_start - timedelta(hours=1), day_start + timedelta(seconds=1), "last()")
    except Exception:
        baseline = {}

    if len(baseline) < len(allowed_machines):
        try:
            # Fallback only for meters missing before 07:00; limit(n: 1) avoids slow first() scans
            after = _q(day_start, day_start + timedelta(minutes=30), "limit(n: 1)")
            for k, v in after.items():
                baseline.setdefault(k, v)
        except Exception:
            pass

    if not baseline:
        raise RuntimeError("Empty baseline from InfluxDB")
    return baseline


def fetch_wh_day_baseline(day_date: date):
    try:
        return _fetch_wh_day_baseline_cached(day_date)
    except Exception:
        return {}


def fetch_live_meter_telemetry():
    """
    Point-in-Time Live Query for all plant energy meters based on Wh_Received.
    Fetches the latest reading (range: -15m |> last()) of Wh_Received and calculates
    continuous operational energy consumption:
        Delta kWh = (Current Wh_Received - 07:00 AM Wh_Received) / 1000.0
    Takes ~0.4s and runs with near-zero InfluxDB overhead (<1% CPU).
    Returns:
        dict: {
            "meters": { machine_id: {"kwh": float, "wh_curr": float, "time": datetime} },
            "equipment_kwh": { eq_name: float },
            "total_plant_kwh": float,
            "last_updated": datetime
        }
    """
    client = get_influx_client()
    query_api = client.query_api()
    
    all_machines = []
    for eq in SLD_SPECIFICATION["equipment"].values():
        for m in eq["meters"].values():
            all_machines.append(m["machine_id"])
            
    now_ist = datetime.now(IST)
    current_p_date = (now_ist - timedelta(days=1)).date() if now_ist.hour < 7 else now_ist.date()
    baseline_map = fetch_wh_day_baseline(current_p_date)
    # Latest reading since the start of the current production day (07:00). Previously only the last
    # 15 min were searched, so a meter that paused reporting showed 0 kWh for the whole day.
    p_day_start_utc = datetime.combine(current_p_date, time(7, 0), tzinfo=IST).astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")

    query = f'''
    from(bucket: "{BUCKET}")
      |> range(start: {p_day_start_utc})
      |> filter(fn: (r) => r._measurement == "machine_metrics" and r._field == "value" and r.tag_name == "Wh_Received")
      |> last()
      |> keep(columns: ["_time", "machine", "_value"])
    '''
    meters_data = {m: {"kwh": 0.0, "wh_curr": None, "wh_base": baseline_map.get(m), "time": None} for m in all_machines}
    equipment_kwh = {eq: 0.0 for eq in SLD_SPECIFICATION["equipment"].keys()}
    total_plant_kwh = 0.0
    
    try:
        df = query_api.query_data_frame(query=query, org=INFLUX_ORG)
        if isinstance(df, list):
            valid = [t for t in df if t is not None and not t.empty]
            df = pd.concat(valid, ignore_index=True) if valid else pd.DataFrame()
            
        if not df.empty:
            for _, r in df.iterrows():
                m = _normalize_machine_id(r["machine"])
                curr_wh = float(r["_value"])
                if m in meters_data:
                    meters_data[m]["wh_curr"] = curr_wh
                    meters_data[m]["time"] = r["_time"]
                    base_wh = baseline_map.get(m)
                    if base_wh is not None:
                        delta_kwh = max(0.0, round((curr_wh - base_wh) / 1000.0, 1))
                    else:
                        delta_kwh = 0.0
                    meters_data[m]["kwh"] = delta_kwh
                            
        for eq_name, eq_data in SLD_SPECIFICATION["equipment"].items():
            eq_sum = 0.0
            for m_id, m_spec in eq_data["meters"].items():
                m_tag = m_spec["machine_id"]
                eq_sum += meters_data.get(m_tag, {}).get("kwh", 0.0)
            equipment_kwh[eq_name] = round(eq_sum, 1)
            total_plant_kwh += eq_sum
            
        total_plant_kwh = round(total_plant_kwh, 1)
    except Exception:
        pass
        
    return {
        "meters": meters_data,
        "equipment_kwh": equipment_kwh,
        "total_plant_kwh": total_plant_kwh,
        "last_updated": now_ist
    }


def render_integrated_sld():
    """Renders the interactive Single Line Diagram (SLD) directly in Streamlit with real live consumption from Wh_Received."""
    st.title("SLD")
    
    live_data = fetch_live_meter_telemetry()
    mixing_eqs = {"BANBURY - 05", "BANBURY - 06", "BANBURY - 07"}
    stock_eqs = {"QUINTOPLEX EXTRUDER"}
    mixing_kwh_val = sum(live_data['equipment_kwh'].get(eq, 0.0) for eq in mixing_eqs)
    stock_eq_kwh = sum(live_data['equipment_kwh'].get(eq, 0.0) for eq in stock_eqs)
    utilities_kwh_val = sum(
        val for eq, val in live_data['equipment_kwh'].items()
        if eq not in mixing_eqs and eq not in stock_eqs
    )
    plant_kwh = f"{mixing_kwh_val:,.1f} kWh"
    stock_kwh = f"{stock_eq_kwh:,.1f} kWh"
    utilities_kwh = f"{utilities_kwh_val:,.1f} kWh"
    last_updated_str = live_data['last_updated'].strftime('%H:%M:%S IST')
    
    total_meters = sum(len(eq["meters"]) for eq in SLD_SPECIFICATION["equipment"].values())
    eq_keys_map = {
        "BANBURY - 05": "bb05",
        "BANBURY - 06": "bb06",
        "BANBURY - 07": "bb07",
        "QUINTOPLEX EXTRUDER": "extruder"
    }

    tree_branches = []
    fanout_cards = []
    branch_states_js = []
    eq_cards_js = []

    for eq_name, eq_data in SLD_SPECIFICATION["equipment"].items():
        eq_key = eq_keys_map.get(eq_name, re.sub(r"[^a-z0-9]", "", eq_name.lower()))
        root_section = "mixing" if eq_name in mixing_eqs else ("stock" if eq_name in stock_eqs else "utilities")
        real_eq_kwh = live_data["equipment_kwh"].get(eq_name, 0.0)
        eq_kwh = f"{real_eq_kwh:,.1f} kWh"
        branch_states_js.append(f"{eq_key}: true")
        
        meter_cards_html = []
        meter_ids_for_js = []

        for m_id, m_data in eq_data["meters"].items():
            short_id = m_id.replace(" ", "").replace("-", "").replace("(", "").replace(")", "").lower()
            m_mach_id = m_data["machine_id"]
            real_m_kwh = live_data["meters"].get(m_mach_id, {}).get("kwh", 0.0)
            m_kwh = f"{real_m_kwh:,.1f} kWh"
            group_desc = m_data.get("meter_group", m_id)
            clean_title = group_desc.split(" - ", 2)[-1] if " - " in group_desc else m_id
            
            tree_title = f"{m_id} {clean_title}"
            fanout_title = f"{m_id} {clean_title}"[:18]
            meter_ids_for_js.append(f"'card-{short_id}'")

            meter_cards_html.append(f'''
                    <div id="card-{short_id}" class="sld-node-card meter-card" data-id="{short_id}" data-meter="{m_id}" data-group="{group_desc}" data-eq="{eq_name}" data-tag="{m_data['machine_id']}" data-cal="{m_data['cal']}" data-kw="{m_kwh}">
                      <div class="node-header">
                        <svg class="gauge-icon"><use href="#icon-gauge"/></svg>
                        <div class="node-title">{tree_title}</div>
                      </div>
                      <div class="node-metric-row">
                        <div class="power-pill">
                          <svg class="lightning-icon"><use href="#icon-lightning"/></svg>
                          <span>{m_kwh}</span>
                        </div>
                      </div>
                    </div>''')

            fanout_cards.append(f'''
                <div id="fan-{short_id}" class="sld-node-card fanout-meter-card" data-root="{root_section}" data-meter="{m_id}" data-group="{group_desc}" data-eq="{eq_name}" data-tag="{m_data['machine_id']}" data-cal="{m_data['cal']}" data-kw="{m_kwh}">
                  <div class="node-header">
                    <svg class="gauge-icon"><use href="#icon-gauge"/></svg>
                    <div class="node-title">{fanout_title}</div>
                  </div>
                  <div class="node-metric-row">
                    <div class="power-pill">
                      <svg class="lightning-icon"><use href="#icon-lightning"/></svg>
                      <span>{m_kwh}</span>
                    </div>
                  </div>
                </div>''')

        meters_joined = "\n".join(meter_cards_html)
        eq_parent_root = {"mixing": "card-root", "stock": "root-stock", "utilities": "root-utilities"}[root_section]
        eq_cards_js.append(f"{{ id: 'card-{eq_key}', key: '{eq_key}', parentRoot: '{eq_parent_root}', meters: [{', '.join(meter_ids_for_js)}] }}")

        tree_branches.append(f'''
                <div class="eq-branch-col" id="branch-{eq_key}" data-root="{root_section}">
                  <div id="card-{eq_key}" class="sld-node-card eq-card" data-id="{eq_key}" data-name="{eq_name}">
                    <div class="node-header">
                      <svg class="gauge-icon"><use href="#icon-gauge"/></svg>
                      <div class="node-title">{eq_name}</div>
                    </div>
                    <div class="node-metric-row">
                      <div class="power-pill">
                        <svg class="lightning-icon"><use href="#icon-lightning"/></svg>
                        <span>{eq_kwh}</span>
                      </div>
                      <div class="expand-circle" onclick="toggleSubBranch('{eq_key}', event)">⌄</div>
                    </div>
                  </div>
                  <div class="meters-sub-row" id="meters-{eq_key}">
{meters_joined}
                  </div>
                </div>''')

    tree_branches_rendered = "\n".join(tree_branches)
    fanout_row_rendered = "\n".join(fanout_cards)
    branch_states_rendered = ", ".join(branch_states_js)
    eq_cards_rendered = ",\n                  ".join(eq_cards_js)
    
    drawer_tags_rendered = "\n                  ".join([
        f'<span class="tag-pill-badge" style="background:#1e1b4b; border-color:#4338ca; color:#a5b4fc;">{t} (kWh)</span>'
        if t == "Wh_Received" else f'<span class="tag-pill-badge">{t}</span>'
        for t in TAG_CATALOG.keys()
    ])

    tree_html = f'''
    <!DOCTYPE html>
    <html>
    <head>
      <meta charset="utf-8">
      <style>
        * {{ box-sizing: border-box; margin: 0; padding: 0; }}
        body {{
          font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Helvetica, Arial, sans-serif;
          background: #070d18;
          color: #f8fafc;
          user-select: none;
          overflow-x: hidden;
        }}
        #sld-wrapper {{
          position: relative;
          width: 100%;
          height: 720px;
          background: #070d18;
          border: 1px solid #1e293b;
          border-radius: 12px;
          display: flex;
          flex-direction: column;
          overflow: hidden;
        }}
        /* --- TOP HEADER & TOOLBAR --- */
        .sld-topbar {{
          display: flex;
          justify-content: space-between;
          align-items: center;
          padding: 12px 20px;
          background: rgba(7, 13, 24, 0.98);
          border-bottom: 1px solid #14243b;
          z-index: 20;
        }}
        .sld-title-area {{
          display: flex;
          align-items: center;
          gap: 12px;
        }}
        .sld-main-title {{
          font-size: 14px;
          font-weight: 700;
          letter-spacing: 0.5px;
          color: #f1f5f9;
          display: flex;
          align-items: center;
          gap: 8px;
        }}
        .live-badge {{
          font-size: 11px;
          padding: 2px 8px;
          border-radius: 12px;
          background: rgba(16, 185, 129, 0.15);
          color: #34d399;
          border: 1px solid rgba(16, 185, 129, 0.3);
          display: flex;
          align-items: center;
          gap: 5px;
        }}
        .live-dot {{
          width: 6px;
          height: 6px;
          border-radius: 50%;
          background: #10b981;
          box-shadow: 0 0 8px #10b981;
        }}
        .sld-tools {{
          display: flex;
          align-items: center;
          gap: 14px;
        }}
        .tool-btn {{
          background: transparent;
          border: none;
          color: #38bdf8;
          font-size: 13px;
          font-weight: 500;
          cursor: pointer;
          display: flex;
          align-items: center;
          gap: 6px;
          padding: 6px 10px;
          border-radius: 6px;
          transition: all 0.2s ease;
        }}
        .tool-btn:hover {{
          background: rgba(56, 189, 248, 0.1);
          color: #7dd3fc;
        }}
        .view-toggle-btn {{
          background: #0f2238;
          border: 1px solid #1e3a5f;
          color: #cbd5e1;
          font-size: 12px;
          padding: 5px 12px;
          border-radius: 6px;
          cursor: pointer;
          transition: all 0.2s ease;
        }}
        .view-toggle-btn:hover {{
          background: #173252;
          border-color: #38bdf8;
          color: #f8fafc;
        }}
        .search-box-wrap {{
          position: relative;
          display: flex;
          align-items: center;
        }}
        .search-icon {{
          position: absolute;
          left: 10px;
          color: #64748b;
          pointer-events: none;
        }}
        .search-input {{
          background: #0c1726;
          border: 1px solid #1e3a5f;
          border-radius: 8px;
          padding: 6px 12px 6px 32px;
          color: #f8fafc;
          font-size: 13px;
          width: 170px;
          outline: none;
          transition: all 0.2s ease;
        }}
        .search-input:focus {{
          border-color: #38bdf8;
          width: 220px;
          box-shadow: 0 0 8px rgba(56, 189, 248, 0.25);
        }}
        .search-input::placeholder {{
          color: #64748b;
        }}

        /* --- SCROLLABLE SVG CANVAS --- */
        #canvas-container {{
          position: relative;
          flex: 1;
          overflow: auto;
          padding: 30px 40px;
          background: #070d18;
        }}
        .canvas-content {{
          position: relative;
          z-index: 1;
          display: flex;
          flex-direction: column;
          align-items: center;
          min-width: 1420px;
          margin: 0 auto;
          overflow: visible;
        }}
        #sld-svg {{
          position: absolute;
          top: 0;
          left: 0;
          overflow: visible !important;
          pointer-events: none;
          z-index: 1;
        }}

        /* --- NODE CARDS STYLING --- */
        .sld-node-card {{
          position: relative;
          z-index: 2;
          background: rgba(9, 19, 34, 0.95);
          border: 1.5px solid #10b981;
          border-radius: 8px;
          box-shadow: 0 4px 16px rgba(0, 0, 0, 0.5), 0 0 10px rgba(16, 185, 129, 0.15);
          padding: 10px 14px;
          display: flex;
          flex-direction: column;
          justify-content: space-between;
          cursor: pointer;
          transition: transform 0.2s ease, box-shadow 0.2s ease, opacity 0.2s ease, border-color 0.2s ease;
        }}
        .sld-node-card:hover {{
          transform: translateY(-2px);
          box-shadow: 0 6px 20px rgba(0, 0, 0, 0.7), 0 0 14px rgba(16, 185, 129, 0.35);
        }}
        .sld-node-card.highlighted {{
          border-color: #00e676 !important;
          box-shadow: 0 0 20px rgba(0, 230, 118, 0.9), 0 0 6px #00e676 !important;
          transform: translateY(-3px) scale(1.02);
        }}
        .sld-node-card.dimmed {{
          opacity: 0.22;
          filter: grayscale(80%);
        }}
        
        /* Root Node */
        .root-card {{
          width: 200px;
          min-height: 58px;
        }}
        
        /* Node Header Row */
        .node-header {{
          display: flex;
          align-items: center;
          gap: 8px;
        }}
        .gauge-icon {{
          width: 14px;
          height: 14px;
          color: #94a3b8;
          fill: none;
          stroke: currentColor;
          stroke-width: 2;
          flex-shrink: 0;
        }}
        .node-title {{
          font-size: 13px;
          font-weight: 700;
          color: #ffffff;
          letter-spacing: 0.3px;
          white-space: nowrap;
          overflow: hidden;
          text-overflow: ellipsis;
        }}

        /* Node Metric Row */
        .node-metric-row {{
          display: flex;
          align-items: center;
          justify-content: space-between;
          margin-top: 6px;
        }}
        .power-pill {{
          display: flex;
          align-items: center;
          gap: 5px;
          font-size: 12px;
          font-weight: 600;
          color: #f1f5f9;
        }}
        .lightning-icon {{
          width: 13px;
          height: 13px;
          fill: #38bdf8;
          color: #38bdf8;
        }}
        .expand-circle {{
          width: 18px;
          height: 18px;
          border-radius: 50%;
          border: 1px solid #1e3a5f;
          background: #0b172a;
          color: #38bdf8;
          font-size: 11px;
          display: flex;
          align-items: center;
          justify-content: center;
          cursor: pointer;
          transition: all 0.2s ease;
        }}
        .expand-circle:hover {{
          background: #1e3a5f;
          color: #ffffff;
          border-color: #38bdf8;
        }}

        /* Equipment Cards Row (Level 2) */
        .eq-level-row {{
          display: flex;
          justify-content: space-around;
          width: 100%;
          margin-top: 70px;
          gap: 20px;
        }}
        .eq-branch-col {{
          display: flex;
          flex-direction: column;
          align-items: center;
          flex: 1;
          min-width: 280px;
        }}
        .eq-card {{
          width: 250px;
          min-height: 56px;
        }}

        /* Meters Level Row (Level 3) */
        .meters-sub-row {{
          display: flex;
          flex-direction: column;
          gap: 12px;
          width: 100%;
          margin-top: 55px;
          align-items: center;
        }}
        .meter-card {{
          width: 250px;
          min-height: 54px;
        }}
        .meter-card .node-title {{
          font-size: 11.5px;
          font-weight: 600;
          color: #e2e8f0;
          white-space: normal;
          overflow: visible;
          text-overflow: clip;
          line-height: 1.3;
        }}

        /* Direct SCADA Fan-out Row */
        .fanout-row {{
          display: flex;
          justify-content: space-between;
          gap: 14px;
          width: 100%;
          margin-top: 75px;
          padding: 0 10px;
        }}
        .fanout-meter-card {{
          flex: 1;
          min-width: 125px;
          max-width: 145px;
          min-height: 56px;
          padding: 8px 10px;
        }}
        .fanout-meter-card .node-title {{
          font-size: 11px;
          font-weight: 600;
          color: #e2e8f0;
        }}
        .fanout-meter-card .power-pill {{
          font-size: 11px;
        }}

        /* --- BOTTOM RIGHT LEGEND --- */
        .legend-anchor {{
          position: absolute;
          bottom: 18px;
          right: 22px;
          z-index: 25;
        }}
        .legend-btn {{
          background: #0d2b52;
          border: 1px solid #1e5a9c;
          color: #ffffff;
          padding: 6px 16px;
          border-radius: 6px;
          font-size: 13px;
          font-weight: 500;
          cursor: pointer;
          display: flex;
          align-items: center;
          gap: 6px;
          box-shadow: 0 4px 12px rgba(0, 0, 0, 0.4);
          transition: all 0.2s ease;
        }}
        .legend-btn:hover {{
          background: #143e74;
          border-color: #38bdf8;
        }}
        .legend-popover {{
          position: absolute;
          bottom: 42px;
          right: 0;
          background: #0b172a;
          border: 1px solid #1e3a5f;
          border-radius: 8px;
          padding: 14px 18px;
          width: 250px;
          box-shadow: 0 10px 30px rgba(0, 0, 0, 0.7);
          display: none;
          color: #cbd5e1;
          font-size: 12px;
        }}
        .legend-popover.open {{
          display: block;
        }}
        .legend-item {{
          display: flex;
          align-items: center;
          gap: 8px;
          margin-bottom: 7px;
        }}
        .legend-item:last-child {{
          margin-bottom: 0;
        }}

        /* --- SLIDE-OUT TELEMETRY DETAILS MODAL --- */
        .details-drawer {{
          position: absolute;
          top: 0;
          right: -420px;
          width: 400px;
          height: 100%;
          background: #0a1322;
          border-left: 2px solid #10b981;
          box-shadow: -10px 0 30px rgba(0, 0, 0, 0.8);
          z-index: 40;
          display: flex;
          flex-direction: column;
          transition: right 0.25s cubic-bezier(0.16, 1, 0.3, 1);
        }}
        .details-drawer.open {{
          right: 0;
        }}
        .drawer-header {{
          padding: 16px 20px;
          background: #070d18;
          border-bottom: 1px solid #1e293b;
          display: flex;
          justify-content: space-between;
          align-items: center;
        }}
        .drawer-title {{
          font-size: 14px;
          font-weight: 700;
          color: #38bdf8;
        }}
        .drawer-close {{
          background: transparent;
          border: none;
          color: #94a3b8;
          font-size: 18px;
          cursor: pointer;
        }}
        .drawer-close:hover {{
          color: #ffffff;
        }}
        .drawer-body {{
          flex: 1;
          overflow-y: auto;
          padding: 20px;
        }}
        .drawer-section-title {{
          font-size: 11px;
          text-transform: uppercase;
          letter-spacing: 1px;
          color: #64748b;
          margin-top: 14px;
          margin-bottom: 8px;
          font-weight: 700;
        }}
        .meta-kv {{
          display: flex;
          justify-content: space-between;
          padding: 6px 0;
          border-bottom: 1px solid #111e33;
          font-size: 12px;
        }}
        .meta-k {{
          color: #94a3b8;
        }}
        .meta-v {{
          color: #f1f5f9;
          font-weight: 600;
          text-align: right;
        }}
        .tag-pill-badge {{
          display: inline-block;
          background: #0f2238;
          border: 1px solid #1e3a5f;
          color: #7dd3fc;
          font-size: 11px;
          padding: 3px 8px;
          border-radius: 4px;
          margin: 3px;
        }}
      </style>
    </head>
    <body>
      <div id="sld-wrapper">
        <!-- 1. TOP HEADER & TOOLBAR -->
        <div class="sld-topbar">
          <div class="sld-title-area">
            <div class="sld-main-title">
              <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="#10b981" stroke-width="2">
                <rect x="2" y="3" width="20" height="14" rx="2" ry="2"></rect>
                <line x1="8" y1="21" x2="16" y2="21"></line>
                <line x1="12" y1="17" x2="12" y2="21"></line>
              </svg>
              <span>SLD Electrical Distribution</span>
            </div>
            <div style="font-size: 11px; color: #10b981; font-weight: 600; padding: 2px 8px; background: rgba(16, 185, 129, 0.12); border: 1px solid rgba(16, 185, 129, 0.3); border-radius: 999px; display: inline-flex; align-items: center; gap: 5px; margin-left: 8px;">
              <span style="width: 6px; height: 6px; border-radius: 50%; background: #10b981; box-shadow: 0 0 6px #10b981;"></span>
              <span>LIVE OT · {last_updated_str}</span>
            </div>
          </div>

          <div class="sld-tools">
            <button class="view-toggle-btn" id="toggleViewBtn" title="Toggle between 3-Level hierarchy and direct SCADA fan-out layout">
              📐 Switch to SCADA Fan-Out
            </button>
            
            <button class="tool-btn" id="hideToolsBtn">
              <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                <path d="M17.94 17.94A10.07 10.07 0 0 1 12 20c-7 0-11-8-11-8a18.45 18.45 0 0 1 5.06-5.94M9.9 4.24A9.12 9.12 0 0 1 12 4c7 0 11 8 11 8a18.5 18.5 0 0 1-2.16 3.19m-6.72-1.07a3 3 0 1 1-4.24-4.24"></path>
                <line x1="1" y1="1" x2="23" y2="23"></line>
              </svg>
              <span>Hide Tools</span>
            </button>

            <div class="search-box-wrap">
              <svg class="search-icon" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2">
                <circle cx="11" cy="11" r="8"></circle>
                <line x1="21" y1="21" x2="16.65" y2="16.65"></line>
              </svg>
              <input type="text" id="sldSearch" class="search-input" placeholder="Search" />
            </div>
          </div>
        </div>

        <!-- 2. SCROLLABLE SVG CANVAS -->
        <div id="canvas-container">
          <!-- Node Cards Hierarchy Container -->
          <div class="canvas-content" id="canvas-content">
            <!-- SVG Reusable Symbols & Markers -->
            <svg id="sld-svg">
              <defs>
                <marker id="green-arrow" viewBox="0 0 10 10" refX="5" refY="8" markerWidth="6" markerHeight="6" orient="auto">
                  <path d="M 1 2 L 5 8 L 9 2 z" fill="#10b981" />
                </marker>
                <symbol id="icon-gauge" viewBox="0 0 24 24">
                  <circle cx="12" cy="12" r="10"></circle>
                  <path d="m16.2 7.8-4.2 4.2"></path>
                  <path d="M12 2a10 10 0 0 1 10 10"></path>
                </symbol>
                <symbol id="icon-lightning" viewBox="0 0 24 24">
                  <polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"></polygon>
                </symbol>
              </defs>
            </svg>

            <!-- ROOTS ROW: MIXING PLANT, STOCK & UTILITIES (LEVEL 1) -->
            <div style="display: flex; justify-content: center; gap: 40px; width: 100%; margin-bottom: 10px;">
              <!-- ROOT 1: MIXING PLANT -->
              <div id="card-root" class="sld-node-card root-card" data-id="root" data-root="mixing" data-name="Mixing Plant" style="cursor: pointer;">
                <div class="node-header">
                  <svg class="gauge-icon"><use href="#icon-gauge"/></svg>
                  <div class="node-title">Mixing Plant</div>
                </div>
                <div class="node-metric-row">
                  <div class="power-pill">
                    <svg class="lightning-icon"><use href="#icon-lightning"/></svg>
                    <span>{plant_kwh}</span>
                  </div>
                  <div class="expand-circle" id="root-toggle-btn" title="Toggle Mixing Plant">⌄</div>
                </div>
              </div>

              <!-- ROOT 2: STOCK -->
              <div id="root-stock" class="sld-node-card root-card" data-id="root-stock" data-root="stock" data-name="Stock" style="border-color: #38bdf8; cursor: pointer;">
                <div class="node-header">
                  <svg class="gauge-icon" style="color: #38bdf8;"><use href="#icon-gauge"/></svg>
                  <div class="node-title">Stock</div>
                </div>
                <div class="node-metric-row">
                  <div class="power-pill">
                    <svg class="lightning-icon"><use href="#icon-lightning"/></svg>
                    <span>{stock_kwh}</span>
                  </div>
                  <div class="expand-circle" id="root-stock-toggle-btn" title="Toggle Stock">›</div>
                </div>
              </div>

              <!-- ROOT 3: UTILITIES -->
              <div id="root-utilities" class="sld-node-card root-card" data-id="root-utilities" data-root="utilities" data-name="Utilities" style="border-color: #f59e0b; cursor: pointer;">
                <div class="node-header">
                  <svg class="gauge-icon" style="color: #f59e0b;"><use href="#icon-gauge"/></svg>
                  <div class="node-title">Utilities</div>
                </div>
                <div class="node-metric-row">
                  <div class="power-pill">
                    <svg class="lightning-icon"><use href="#icon-lightning"/></svg>
                    <span>{utilities_kwh}</span>
                  </div>
                  <div class="expand-circle" id="root-utilities-toggle-btn" title="Toggle Utilities">›</div>
                </div>
              </div>
            </div>

            <!-- VIEW A: 3-LEVEL EQUIPMENT TREE VIEW -->
            <div id="tree-view-container" style="width: 100%;">
              <div class="eq-level-row">
{tree_branches_rendered}
              </div>
            </div>

            <!-- VIEW B: DIRECT SCADA FAN-OUT ROW (MATCHING REFERENCE IMAGE) -->
            <div id="fanout-view-container" style="display: none; width: 100%;">
              <div class="fanout-row">
{fanout_row_rendered}
              </div>
            </div>

          </div>
        </div>

        <!-- 3. BOTTOM RIGHT LEGEND PILL & POPOVER -->
        <div class="legend-anchor">
          <div class="legend-popover" id="legendBox">
            <div style="font-weight: 700; color: #38bdf8; margin-bottom: 8px; font-size: 13px;">SLD Architecture Legend</div>
            <div class="legend-item">
              <span style="color: #38bdf8; font-size: 14px;">⚡</span>
              <span><strong>Energy Consumption:</strong> Cumulative (kWh from Wh_Received)</span>
            </div>
            <div class="legend-item">
              <span style="color: #10b981; font-size: 14px;">🏭</span>
              <span><strong>Level 1:</strong> Plant Grid Substation</span>
            </div>
            <div class="legend-item">
              <span style="color: #10b981; font-size: 14px;">⚙️</span>
              <span><strong>Level 2:</strong> Major Equipment</span>
            </div>
            <div class="legend-item">
              <span style="color: #10b981; font-size: 14px;">⚡</span>
              <span><strong>Level 3:</strong> Sub-Meter / Transformer</span>
            </div>
            <div class="legend-item">
              <span style="color: #10b981; font-weight: bold;">⤋</span>
              <span><strong>Dashed Green:</strong> 3-Phase Bus Cable</span>
            </div>
          </div>
          <button class="legend-btn" id="legendToggleBtn">
            Legend
          </button>
        </div>

        <!-- 4. SLIDE-OUT TELEMETRY DETAILS MODAL -->
        <div class="details-drawer" id="meterDrawer">
          <div class="drawer-header">
            <div class="drawer-title" id="drawerMeterId">EM - 351</div>
            <button class="drawer-close" id="drawerCloseBtn">✕</button>
          </div>
          <div class="drawer-body">
            <div class="drawer-section-title">Sub-Meter Transformer Specifications</div>
            <div class="meta-kv"><span class="meta-k">Meter Group</span><span class="meta-v" id="drawerGroup">--</span></div>
            <div class="meta-kv"><span class="meta-k">Parent Equipment</span><span class="meta-v" id="drawerEq">--</span></div>
            <div class="meta-kv"><span class="meta-k">Energy Calculation</span><span class="meta-v" id="drawerCal">PLUS</span></div>
            <div class="meta-kv"><span class="meta-k">InfluxDB Machine ID</span><span class="meta-v" id="drawerTag" style="font-size:10px; font-family:monospace;">--</span></div>
            <div class="meta-kv"><span class="meta-k">Today's Consumption (Wh_Received)</span><span class="meta-v" id="drawerKw" style="color: #38bdf8;">-- kWh</span></div>
            
            <div class="drawer-section-title">Telemetry Channels Wired ({len(TAG_CATALOG)} Parameters)</div>
            <div style="margin-top: 6px;">
              {drawer_tags_rendered}
            </div>

            <div style="margin-top: 25px; padding: 12px; background: rgba(56, 189, 248, 0.08); border: 1px solid rgba(56, 189, 248, 0.2); border-radius: 6px; font-size: 11px; color: #94a3b8;">
              💡 <strong>Plant OT Synchronization:</strong> This meter is tracked continuously in InfluxDB <code>machine_metrics</code>. Telemetry is grouped into 8-hour shift cycles (07:00, 15:00, 23:00 IST).
            </div>
          </div>
        </div>
      </div>

      <script>
        // --- STATE MANAGEMENT ---
        let currentViewMode = 'tree'; // 'tree' or 'fanout'
        let isToolsHidden = false;
        let activeRoot = 'mixing'; // 'mixing' | 'stock' | 'utilities' | null (only one open at a time)
        const branchStates = {{ {branch_states_rendered} }};

        const container = document.getElementById('canvas-container');
        const svg = document.getElementById('sld-svg');
        const treeViewContainer = document.getElementById('tree-view-container');
        const fanoutViewContainer = document.getElementById('fanout-view-container');
        const toggleViewBtn = document.getElementById('toggleViewBtn');
        const hideToolsBtn = document.getElementById('hideToolsBtn');
        const searchInput = document.getElementById('sldSearch');
        const legendBtn = document.getElementById('legendToggleBtn');
        const legendBox = document.getElementById('legendBox');
        const rootMap = {{
          mixing: {{ card: document.getElementById('card-root'), btn: document.getElementById('root-toggle-btn') }},
          stock: {{ card: document.getElementById('root-stock'), btn: document.getElementById('root-stock-toggle-btn') }},
          utilities: {{ card: document.getElementById('root-utilities'), btn: document.getElementById('root-utilities-toggle-btn') }}
        }};

        // --- CURVE DRAWING ENGINE ---
        function createCurvedBranch(x1, y1, x2, y2) {{
          if (Math.abs(x1 - x2) < 4) {{
            return `M ${{x1}} ${{y1}} L ${{x2}} ${{y2}}`;
          }}
          const dy = Math.max(30, (y2 - y1) * 0.52);
          return `M ${{x1}} ${{y1}} C ${{x1}} ${{y1 + dy}}, ${{x2}} ${{y2 - dy}}, ${{x2}} ${{y2}}`;
        }}

        function drawCurves() {{
          // Clear previous paths except <defs>
          const oldPaths = svg.querySelectorAll('path.sld-branch-path');
          oldPaths.forEach(p => p.remove());

          const contentEl = document.getElementById('canvas-content');
          if (!contentEl) return;
          const cRect = contentEl.getBoundingClientRect();

          // Sync SVG dimensions to full canvas-content size
          let maxCardRight = 1420;
          document.querySelectorAll('.sld-node-card').forEach(c => {{
            if (c.offsetParent !== null) {{
              const cr = c.getBoundingClientRect();
              const rightOffset = cr.right - cRect.left + 80;
              if (rightOffset > maxCardRight) maxCardRight = rightOffset;
            }}
          }});
          const fullW = Math.max(contentEl.scrollWidth, contentEl.offsetWidth, maxCardRight);
          const fullH = Math.max(contentEl.scrollHeight, contentEl.offsetHeight, 720);
          svg.setAttribute('width', fullW);
          svg.setAttribute('height', fullH);
          svg.style.width = fullW + 'px';
          svg.style.height = fullH + 'px';

          const rootCard = document.getElementById('card-root');
          if (!rootCard) return;
          const rRect = rootCard.getBoundingClientRect();
          const rx = rRect.left + rRect.width / 2 - cRect.left;
          const ry = rRect.bottom - cRect.top;

          if (currentViewMode === 'fanout') {{
            // Direct fan-out: Connect active Root -> its visible meter cards
            if (!activeRoot) return;
            const fanCards = document.querySelectorAll('.fanout-meter-card');
            fanCards.forEach(card => {{
              if (card.offsetParent === null) return;
              const parentEl = (rootMap[card.dataset.root] && rootMap[card.dataset.root].card) || rootCard;
              const pRect = parentEl.getBoundingClientRect();
              const px = pRect.left + pRect.width / 2 - cRect.left;
              const py = pRect.bottom - cRect.top;
              const cardRect = card.getBoundingClientRect();
              const cx = cardRect.left + cardRect.width / 2 - cRect.left;
              const cy = cardRect.top - cRect.top;

              const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
              path.setAttribute('class', 'sld-branch-path');
              path.setAttribute('d', createCurvedBranch(px, py, cx, cy));
              path.setAttribute('fill', 'none');
              path.setAttribute('stroke', '#10b981');
              path.setAttribute('stroke-width', '1.6');
              path.setAttribute('stroke-dasharray', '4, 3');
              path.setAttribute('marker-end', 'url(#green-arrow)');
              svg.appendChild(path);
            }});
          }} else {{
            // 3-Level Hierarchy View
            if (!activeRoot) return;

            const eqCards = [
              {eq_cards_rendered}
            ];

            eqCards.forEach(eq => {{
              const eqEl = document.getElementById(eq.id);
              if (!eqEl || eqEl.offsetParent === null) return;
              const eqRect = eqEl.getBoundingClientRect();
              const ex = eqRect.left + eqRect.width / 2 - cRect.left;
              const ey = eqRect.top - cRect.top;
              const eBottom = eqRect.bottom - cRect.top;

              // Branch from Root -> Equipment
              const parentRootEl = document.getElementById(eq.parentRoot || 'card-root');
              let pRootX = rx, pRootY = ry;
              if (parentRootEl) {{
                const prRect = parentRootEl.getBoundingClientRect();
                pRootX = prRect.left + prRect.width / 2 - cRect.left;
                pRootY = prRect.bottom - cRect.top;
              }}

              const p1 = document.createElementNS('http://www.w3.org/2000/svg', 'path');
              p1.setAttribute('class', 'sld-branch-path');
              p1.setAttribute('d', createCurvedBranch(pRootX, pRootY, ex, ey));
              p1.setAttribute('fill', 'none');
              p1.setAttribute('stroke', '#10b981');
              p1.setAttribute('stroke-width', '1.6');
              p1.setAttribute('stroke-dasharray', '4, 3');
              p1.setAttribute('marker-end', 'url(#green-arrow)');
              svg.appendChild(p1);

              // Branch from Equipment -> Meters (if branch is expanded)
              if (branchStates[eq.key]) {{
                eq.meters.forEach(mId => {{
                  const mEl = document.getElementById(mId);
                  if (!mEl || mEl.offsetParent === null) return;
                  const mRect = mEl.getBoundingClientRect();
                  const mx = mRect.left + mRect.width / 2 - cRect.left;
                  const my = mRect.top - cRect.top;

                  const p2 = document.createElementNS('http://www.w3.org/2000/svg', 'path');
                  p2.setAttribute('class', 'sld-branch-path');
                  p2.setAttribute('d', createCurvedBranch(ex, eBottom, mx, my));
                  p2.setAttribute('fill', 'none');
                  p2.setAttribute('stroke', '#10b981');
                  p2.setAttribute('stroke-width', '1.6');
                  p2.setAttribute('stroke-dasharray', '4, 3');
                  p2.setAttribute('marker-end', 'url(#green-arrow)');
                  svg.appendChild(p2);
                }});
              }}
            }});
          }}
        }}

        // --- VIEW MODE TOGGLE ---
        toggleViewBtn.addEventListener('click', () => {{
          if (currentViewMode === 'tree') {{
            currentViewMode = 'fanout';
            toggleViewBtn.textContent = '🌳 Switch to 3-Level Hierarchy';
          }} else {{
            currentViewMode = 'tree';
            toggleViewBtn.textContent = '📐 Switch to SCADA Fan-Out';
          }}
          applyRootFilter();
        }});

        // --- HIDE TOOLS TOGGLE ---
        hideToolsBtn.addEventListener('click', () => {{
          isToolsHidden = !isToolsHidden;
          toggleViewBtn.style.display = isToolsHidden ? 'none' : 'block';
          hideToolsBtn.innerHTML = isToolsHidden
            ? `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"></path><circle cx="12" cy="12" r="3"></circle></svg> Show Tools`
            : `<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M17.94 17.94A10.07 10.07 0 0 1 12 20c-7 0-11-8-11-8a18.45 18.45 0 0 1 5.06-5.94M9.9 4.24A9.12 9.12 0 0 1 12 4c7 0 11 8 11 8a18.5 18.5 0 0 1-2.16 3.19m-6.72-1.07a3 3 0 1 1-4.24-4.24"></path><line x1="1" y1="1" x2="23" y2="23"></line></svg> Hide Tools`;
          setTimeout(drawCurves, 40);
        }});

        // --- SEARCH FILTERING ---
        searchInput.addEventListener('input', (e) => {{
          const query = e.target.value.toLowerCase().trim();
          const allCards = document.querySelectorAll('.sld-node-card');
          allCards.forEach(card => {{
            const text = card.textContent.toLowerCase();
            const meterAttr = (card.getAttribute('data-meter') || '').toLowerCase();
            const groupAttr = (card.getAttribute('data-group') || '').toLowerCase();
            const match = !query || text.includes(query) || meterAttr.includes(query) || groupAttr.includes(query);
            if (!query) {{
              card.classList.remove('dimmed', 'highlighted');
            }} else if (match) {{
              card.classList.add('highlighted');
              card.classList.remove('dimmed');
            }} else {{
              card.classList.add('dimmed');
              card.classList.remove('highlighted');
            }}
          }});
          drawCurves();
        }});

        // --- EXPAND / COLLAPSE ROOT SECTIONS (ACCORDION: ONLY ONE OPEN AT A TIME) ---
        function applyRootFilter() {{
          Object.entries(rootMap).forEach(([section, refs]) => {{
            const isOpen = (activeRoot === section);
            if (refs.btn) refs.btn.textContent = isOpen ? '⌄' : '›';
            if (refs.card) {{
              refs.card.style.opacity = (!activeRoot || isOpen) ? '1' : '0.68';
              refs.card.style.boxShadow = isOpen ? '0 0 0 1px rgba(16, 185, 129, 0.45), 0 8px 24px rgba(0,0,0,0.45)' : '';
            }}
          }});

          treeViewContainer.style.display = (currentViewMode === 'tree' && activeRoot) ? 'block' : 'none';
          fanoutViewContainer.style.display = (currentViewMode === 'fanout' && activeRoot) ? 'block' : 'none';

          document.querySelectorAll('.eq-branch-col').forEach(col => {{
            col.style.display = (activeRoot && col.dataset.root === activeRoot) ? 'flex' : 'none';
          }});
          document.querySelectorAll('.fanout-meter-card').forEach(card => {{
            card.style.display = (activeRoot && card.dataset.root === activeRoot) ? 'flex' : 'none';
          }});

          setTimeout(drawCurves, 40);
        }}

        function toggleRootSection(section) {{
          activeRoot = (activeRoot === section) ? null : section;
          applyRootFilter();
        }}

        Object.entries(rootMap).forEach(([section, refs]) => {{
          if (refs.btn) {{
            refs.btn.addEventListener('click', (e) => {{
              e.stopPropagation();
              toggleRootSection(section);
            }});
          }}
          if (refs.card) {{
            refs.card.addEventListener('click', () => toggleRootSection(section));
          }}
        }});

        applyRootFilter();

        window.toggleSubBranch = function(branchKey, event) {{
          if (event) event.stopPropagation();
          branchStates[branchKey] = !branchStates[branchKey];
          const metersRow = document.getElementById('meters-' + branchKey);
          if (metersRow) {{
            metersRow.style.display = branchStates[branchKey] ? 'flex' : 'none';
          }}
          const btn = event.currentTarget;
          if (btn) btn.textContent = branchStates[branchKey] ? '⌄' : '›';
          setTimeout(drawCurves, 40);
        }};

        // --- LEGEND TOGGLE ---
        legendBtn.addEventListener('click', () => {{
          legendBox.classList.toggle('open');
        }});

        // --- DETAILS DRAWER MODAL ---
        const drawer = document.getElementById('meterDrawer');
        const drawerCloseBtn = document.getElementById('drawerCloseBtn');
        drawerCloseBtn.addEventListener('click', () => drawer.classList.remove('open'));

        document.querySelectorAll('.sld-node-card').forEach(card => {{
          card.addEventListener('click', (e) => {{
            if (e.target.classList.contains('expand-circle')) return;
            const meterId = card.getAttribute('data-meter');
            if (!meterId) return; // ignore root if no meter

            document.getElementById('drawerMeterId').textContent = meterId;
            document.getElementById('drawerGroup').textContent = card.getAttribute('data-group') || '--';
            document.getElementById('drawerEq').textContent = card.getAttribute('data-eq') || '--';
            document.getElementById('drawerCal').textContent = card.getAttribute('data-cal') || 'PLUS';
            document.getElementById('drawerTag').textContent = card.getAttribute('data-tag') || '--';
            document.getElementById('drawerKw').textContent = card.getAttribute('data-kw') || '-- kW';
            drawer.classList.add('open');
          }});
        }});

        // --- WINDOW RESIZE & SCROLL LISTENERS ---
        window.addEventListener('resize', drawCurves);
        container.addEventListener('scroll', drawCurves);
        const contentEl = document.getElementById('canvas-content');
        if (window.ResizeObserver && contentEl) {{
          new ResizeObserver(() => drawCurves()).observe(contentEl);
        }}

        // Initial render
        setTimeout(drawCurves, 80);
        setTimeout(drawCurves, 250);
        setTimeout(drawCurves, 500);
      </script>
    </body>
    </html>
    '''
    components.html(tree_html, height=740, scrolling=True)


# ==============================================================================
# --- Monthly Report Excel Generation Engine (6 Sheets) ---
# ==============================================================================
# Light Theme Styles matching plant specifications (#B6D7A8 green header, white rows, crisp borders)
REPORT_HEADER_FILL = PatternFill("solid", fgColor="B6D7A8")
REPORT_HEADER_FONT = Font(name="Calibri", bold=True, color="000000", size=11)
REPORT_GROUP_FILL = PatternFill("solid", fgColor="D9EAD3")
REPORT_GROUP_FONT = Font(name="Calibri", bold=True, color="000000", size=10)
REPORT_TOTAL_FILL = PatternFill("solid", fgColor="A2C4C9")
REPORT_TOTAL_FONT = Font(name="Calibri", bold=True, color="000000", size=11)
REPORT_ROW_FILL = PatternFill("solid", fgColor="FFFFFF")
REPORT_ALT_FILL = PatternFill("solid", fgColor="F7FBF6")
REPORT_ROW_FONT = Font(name="Calibri", color="000000", size=10)
REPORT_BORDER = Border(
    left=Side(style="thin", color="000000"),
    right=Side(style="thin", color="000000"),
    top=Side(style="thin", color="000000"),
    bottom=Side(style="thin", color="000000")
)

REPORT_ALIGN_LEFT = Alignment(horizontal="left", vertical="center")
REPORT_ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
REPORT_ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")


def _apply_report_cell_style(cell, font=None, fill=None, border=REPORT_BORDER, alignment=None, num_format=None):
    """Helper to apply font, fill, border, alignment, and format to an openpyxl cell."""
    if font:
        cell.font = font
    if fill:
        cell.fill = fill
    if border:
        cell.border = border
    if alignment:
        cell.alignment = alignment
    if num_format:
        cell.number_format = num_format


def _write_report_row(ws, values, font=REPORT_ROW_FONT, fill=REPORT_ROW_FILL, border=REPORT_BORDER, alignments=None, num_formats=None):
    """Appends a row to worksheet and applies styling cell by cell."""
    ws.append(values)
    row_idx = ws.max_row
    for col_idx, val in enumerate(values, start=1):
        cell = ws.cell(row=row_idx, column=col_idx)
        align = alignments[col_idx - 1] if alignments and col_idx - 1 < len(alignments) else None
        nfmt = num_formats[col_idx - 1] if num_formats and col_idx - 1 < len(num_formats) else None
        _apply_report_cell_style(cell, font=font, fill=fill, border=border, alignment=align, num_format=nfmt)


def _auto_fit_report_columns(ws, max_cols=None, min_width=12, max_width=45):
    """Autofits column widths based on maximum string representation length and enables gridlines."""
    from openpyxl.cell.cell import MergedCell
    try:
        ws.views.sheetView[0].showGridLines = True
    except Exception:
        pass
    for col in ws.columns:
        # Skip columns whose first cell is a MergedCell (no column_letter attribute)
        if isinstance(col[0], MergedCell):
            continue
        if max_cols and col[0].column > max_cols:
            continue
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            if isinstance(cell, MergedCell):
                continue
            val = cell.value
            if val is not None:
                s = f"{val:,.2f}" if isinstance(val, (int, float)) else str(val)
                max_len = max(max_len, len(s))
        ws.column_dimensions[col_letter].width = max(min(max_len + 3, max_width), min_width)


def fetch_monthly_wh_data(month_start_utc: str, month_end_utc: str, machines=None) -> pd.DataFrame:
    """Fetches hourly Wh_Received (plus each machine's first raw reading) for a full month."""
    client = get_influx_client()
    query_api = client.query_api()
    allowed_machines = set(machines or ALL_ENERGY_METERS)
    base = f'''
    from(bucket: "{BUCKET}")
      |> range(start: {month_start_utc}, stop: {month_end_utc})
      |> filter(fn: (r) => r._measurement == "machine_metrics" and r._field == "value" and r.tag_name == "Wh_Received")
    '''
    query_hourly = base + '''
      // offset 30m: Influx windows are UTC-aligned; IST is UTC+5:30, so without the offset the
      // hourly points land at HH:30 IST and every 07:00 / 15:00 / 23:00 boundary would really be HH:30.
      |> aggregateWindow(every: 1h, offset: 30m, fn: last, createEmpty: false)
      |> keep(columns: ["_time", "machine", "_value"])
    '''
    # Include each machine's exact first raw reading so cold-start meters (no prior history
    # before day_start) do not lose their first partial hour to 1h fn:last aggregation.
    query_first = base + '''
      |> limit(n: 1)
      |> keep(columns: ["_time", "machine", "_value"])
    '''
    try:
        frames = []
        for q in (query_hourly, query_first):
            try:
                res = query_api.query_data_frame(query=q, org=INFLUX_ORG)
                if isinstance(res, list):
                    valid = [t for t in res if t is not None and not t.empty]
                    res = pd.concat(valid, ignore_index=True) if valid else pd.DataFrame()
                if not res.empty:
                    frames.append(res)
            except Exception:
                pass
        df = pd.concat(frames, ignore_index=True) if frames else pd.DataFrame()
        if not df.empty:
            df.drop(columns=[c for c in ["result", "table"] if c in df.columns], inplace=True, errors="ignore")
            if "machine" in df.columns:
                df["machine"] = df["machine"].map(_normalize_machine_id)
                df = df[df["machine"].isin(allowed_machines)]
            df['_time'] = pd.to_datetime(df['_time']).dt.tz_convert(IST)
            df = df.drop_duplicates(subset=["machine", "_time"]).sort_values("_time").reset_index(drop=True)
        return df
    except Exception:
        return pd.DataFrame()


def compute_shift_consumption(raw_df, machine_id, day_start_ist, s1_end_ist, s2_end_ist, day_end_ist,
                              max_gap_hours: float = 2.0):
    """
    Returns (kwh_s1, kwh_s2, kwh_s3, kwh_day) for one machine on one operational day.
    - Filters raw_df to this machine_id and sorts by _time
    - For each shift [t_start, t_end], uses the last reading at/before t_start if it is within
      `max_gap_hours` of t_start; if there was a telemetry gap (> max_gap_hours) or no prior reading,
      starts from the first reading inside (t_start, t_end] so multi-day outage energy does not
      roll into a single shift.
    - Computes delta/1000.0 kWh for each shift and clamps negatives to 0.
    """
    if raw_df is None or raw_df.empty:
        return 0.0, 0.0, 0.0, 0.0
    if 'machine' in raw_df.columns:
        m_df = raw_df[raw_df['machine'] == machine_id]
    else:
        m_df = raw_df
    if m_df.empty:
        return 0.0, 0.0, 0.0, 0.0
    m_df = m_df.sort_values(by='_time')

    max_gap = timedelta(hours=max_gap_hours)

    def _shift_kwh(t_start, t_end):
        in_shift = m_df[(m_df['_time'] > t_start) & (m_df['_time'] <= t_end)]
        if in_shift.empty:
            return 0.0
        r_end = float(in_shift.iloc[-1]['_value'])
        before = m_df[m_df['_time'] <= t_start]
        if not before.empty and (t_start - before.iloc[-1]['_time']) <= max_gap:
            r_start = float(before.iloc[-1]['_value'])
        else:
            r_start = float(in_shift.iloc[0]['_value'])
        return round(max(0.0, (r_end - r_start) / 1000.0), 2)

    kwh_s1 = _shift_kwh(day_start_ist, s1_end_ist)
    kwh_s2 = _shift_kwh(s1_end_ist, s2_end_ist)
    kwh_s3 = _shift_kwh(s2_end_ist, day_end_ist)
    kwh_day = round(kwh_s1 + kwh_s2 + kwh_s3, 2)
    return kwh_s1, kwh_s2, kwh_s3, kwh_day


def generate_monthly_excel(selected_month_date: date) -> bytes:
    """
    Generates an 8-sheet monthly Excel energy report for JK Tyre Banmore plant.

    Sheet order:
      1. Daily Summary      — interactive date dropdown; shows all meters for selected day
      _  _lookup_data       — hidden helper sheet used by SUMPRODUCT formulas
      2. All Meters - Shift Wise
      3. Equipment Group - Shift Wise
      4. All Meters - Day Wise
      5. Equipment - Day Wise
      6. SPC Report         — DO NOT MODIFY
      7. Pie Charts
      8. Trend Charts       — day-wise line charts per equipment group

    Returns bytes of the .xlsx file.
    """
    year = selected_month_date.year
    month = selected_month_date.month
    _, num_days = calendar.monthrange(year, month)
    prod_days = [date(year, month, d) for d in range(1, num_days + 1)]

    # Operational Month: day 1 07:00 IST to 1st of next month 07:00 IST
    month_start = datetime.combine(prod_days[0], time(7, 0), tzinfo=IST)
    if month == 12:
        next_month_first = date(year + 1, 1, 1)
    else:
        next_month_first = date(year, month + 1, 1)
    month_end = datetime.combine(next_month_first, time(7, 0), tzinfo=IST)

    # Influx query window with boundary pre-padding
    start_utc = (month_start - timedelta(hours=2)).astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
    stop_utc = (month_end + timedelta(hours=1)).astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")

    raw_df = fetch_monthly_wh_data(start_utc, stop_utc)
    machine_groups = {m: g.sort_values('_time').reset_index(drop=True) for m, g in raw_df.groupby('machine')} if not raw_df.empty else {}

    # Compute consumption for all 76 meters across all days in month
    data = {}
    for m in ALL_ENERGY_METERS:
        data[m] = {}
        m_df = machine_groups.get(m, pd.DataFrame())
        for d in prod_days:
            day_start = datetime.combine(d, time(7, 0), tzinfo=IST)
            s1_end = datetime.combine(d, time(15, 0), tzinfo=IST)
            s2_end = datetime.combine(d, time(23, 0), tzinfo=IST)
            day_end = datetime.combine(d + timedelta(days=1), time(7, 0), tzinfo=IST)
            s1, s2, s3, day_tot = compute_shift_consumption(m_df, m, day_start, s1_end, s2_end, day_end)
            data[m][d] = {"S1": s1, "S2": s2, "S3": s3, "Day": day_tot}

    # Fetch MES production counts
    mes_totals = {}
    for eq_name, mes_code in PRODUCTION_MACHINE_NAMES.items():
        try:
            counts_dict, err = fetch_daily_production_counts(mes_code, prod_days[0], prod_days[-1])
            mes_totals[eq_name] = sum(counts_dict.values()) if (counts_dict and isinstance(counts_dict, dict)) else 0
        except Exception:
            mes_totals[eq_name] = 0

    # Fetch Cured Tyre Count (CT)
    try:
        ct_start_str = month_start.strftime("%Y-%m-%d %H:%M:%S")
        ct_stop_str = month_end.strftime("%Y-%m-%d %H:%M:%S")
        ct_total, ct_err = fetch_curing_tyre_count(ct_start_str, ct_stop_str)
        ct_total = ct_total if (ct_total is not None and not ct_err) else 0
    except Exception:
        ct_total = 0

    # Retrieve user-defined targets from Control Panel (session_state)
    targets = {"groups": {}, "meters": {}}
    for eq_name, meters_dict in EQUIPMENT_SPEC.items():
        g_key = f"target_grp_{eq_name}"
        targets["groups"][eq_name] = float(st.session_state.get(g_key, 0.0))
        for m_lbl, m_id in meters_dict.items():
            m_key = f"target_mtr_{m_id}"
            targets["meters"][m_id] = float(st.session_state.get(m_key, 0.0))
    total_group_targets = sum(targets["groups"].values())

    equipment_spec = EQUIPMENT_SPEC

    wb = Workbook()

    # Precompute shift column header names: 01-Oct-26 07:00:00, 01-Oct-26 15:00:00, 01-Oct-26 23:00:00, ...
    shift_col_headers = []
    for d in prod_days:
        shift_col_headers.append(d.strftime("%d-%b-%y 07:00:00"))
        shift_col_headers.append(d.strftime("%d-%b-%y 15:00:00"))
        shift_col_headers.append(d.strftime("%d-%b-%y 23:00:00"))

    # Date labels for the daily dropdown (dd/mm/yy format)
    date_labels = [d.strftime("%d/%m/%y") for d in prod_days]
    n_dates = len(date_labels)
    lu_name = "_lookup_data"           # name used in formulas
    lu_total_rows = len(ALL_ENERGY_METERS) * n_dates  # total data rows in lookup sheet

    # =========================================================================
    # HIDDEN SHEET: _lookup_data
    # Columns: A=machine_id  B=date_label  C=Day_kWh  D=ShiftA  E=ShiftB  F=ShiftC
    # One row per (meter × day). Used by SUMPRODUCT formulas in Daily Summary sheet.
    # =========================================================================
    ws_lookup = wb.active  # becomes first sheet; will be hidden
    ws_lookup.title = "_lookup_data"
    ws_lookup.append(["machine_id", "date_label", "Day_kWh", "ShiftA_kWh", "ShiftB_kWh", "ShiftC_kWh"])
    for m in ALL_ENERGY_METERS:
        for di, d in enumerate(prod_days):
            ws_lookup.append([
                m,
                date_labels[di],
                data[m][d]["Day"],
                data[m][d]["S1"],
                data[m][d]["S2"],
                data[m][d]["S3"],
            ])
    ws_lookup.sheet_state = "hidden"

    # =========================================================================
    # SHEET 1 (position 0): Daily Summary — interactive date-driven view
    # Columns: S.NO | METER | UOM | DAILY | SHIFT A | SHIFT B | SHIFT C
    # F1 = dropdown cell; selecting a date populates columns D-G via SUMPRODUCT.
    # NOTE: date validation list written to hidden col I AFTER all meter rows
    #       so that ws_daily.max_row is not inflated before append() calls.
    # =========================================================================
    ws_daily = wb.create_sheet("Daily Summary", 0)  # inserted before all others

    DS_TITLE_FONT    = Font(name="Calibri", bold=True, color="000000", size=14)
    DS_DATE_LBL_FONT = Font(name="Calibri", bold=True, color="FFFFFF",  size=11)
    DS_DATE_LBL_FILL = PatternFill("solid", fgColor="4472C4")
    DS_DATE_VAL_FILL = PatternFill("solid", fgColor="FFF2CC")
    DS_HDR_FONT      = Font(name="Calibri", bold=True, color="000000", size=11)
    DS_HDR_FILL      = PatternFill("solid", fgColor="B6D7A8")
    DS_ROW_FONT      = Font(name="Calibri", color="000000", size=10)
    DS_ALT_FILL      = PatternFill("solid", fgColor="F7FBF6")

    # --- Row 1: title span A1:D1, DATE label E1, dropdown cell F1 ---
    month_label = selected_month_date.strftime("%B %Y")
    ws_daily["A1"] = f"DAILY POWER CONSUMPTION DATA  —  {month_label}"
    ws_daily["A1"].font = DS_TITLE_FONT
    ws_daily["A1"].alignment = REPORT_ALIGN_CENTER
    ws_daily.merge_cells("A1:D1")

    ws_daily["E1"] = "DATE"
    ws_daily["E1"].font = DS_DATE_LBL_FONT
    ws_daily["E1"].fill = DS_DATE_LBL_FILL
    ws_daily["E1"].alignment = REPORT_ALIGN_CENTER
    ws_daily["E1"].border = REPORT_BORDER

    ws_daily["F1"] = date_labels[0]   # default: first day of month
    ws_daily["F1"].font = Font(name="Calibri", bold=True, color="000000", size=11)
    ws_daily["F1"].fill = DS_DATE_VAL_FILL
    ws_daily["F1"].alignment = REPORT_ALIGN_CENTER
    ws_daily["F1"].border = REPORT_BORDER

    # --- Row 2: column headers (written via cell(), not append(), to keep max_row=1) ---
    # Columns: A=S.NO  B=METER  C=UOM  D=DAILY  E=SHIFT A  F=SHIFT B  G=SHIFT C
    ds_headers = ["S.NO", "METER", "UOM", "DAILY", "SHIFT A", "SHIFT B", "SHIFT C"]
    ds_aligns  = [
        REPORT_ALIGN_CENTER, REPORT_ALIGN_LEFT, REPORT_ALIGN_CENTER,
        REPORT_ALIGN_RIGHT, REPORT_ALIGN_RIGHT, REPORT_ALIGN_RIGHT, REPORT_ALIGN_RIGHT,
    ]
    # Write header row to row 2 explicitly (avoids append() max_row side-effect)
    for col_i, (hdr, aln) in enumerate(zip(ds_headers, ds_aligns), start=1):
        cell = ws_daily.cell(row=2, column=col_i, value=hdr)
        cell.font = DS_HDR_FONT
        cell.fill = DS_HDR_FILL
        cell.border = REPORT_BORDER
        cell.alignment = aln

    # --- Rows 3+: one row per meter with SUMPRODUCT formulas ---
    # Formula references hidden _lookup_data sheet.
    # $F$1 = selected date in the dropdown.
    lu_last = 1 + lu_total_rows   # last row in _lookup_data including header
    for sno, m in enumerate(ALL_ENERGY_METERS, start=1):
        row_fill = REPORT_ROW_FILL if sno % 2 == 1 else DS_ALT_FILL
        dr = sno + 2   # row 3 = meter 1, row 4 = meter 2, ...
        m_esc = m.replace("'", "''")

        def _lu_col(col_letter, _m=m_esc, _ll=lu_last):
            return (
                f"=IFERROR(SUMPRODUCT(("
                f"'{lu_name}'!$A$2:$A${_ll}=\"{_m}\")"
                f"*('{lu_name}'!$B$2:$B${_ll}=$F$1)"
                f"*'{lu_name}'!${col_letter}$2:${col_letter}${_ll}),\"\")"
            )

        cells_data = [
            (1, sno,          REPORT_ALIGN_CENTER, None),
            (2, m,            REPORT_ALIGN_LEFT,   None),
            (3, "KWH",        REPORT_ALIGN_CENTER, None),
            (4, _lu_col("C"), REPORT_ALIGN_RIGHT,  "#,##0.00"),  # Daily
            (5, _lu_col("D"), REPORT_ALIGN_RIGHT,  "#,##0.00"),  # Shift A
            (6, _lu_col("E"), REPORT_ALIGN_RIGHT,  "#,##0.00"),  # Shift B
            (7, _lu_col("F"), REPORT_ALIGN_RIGHT,  "#,##0.00"),  # Shift C
        ]
        for col_i, val, aln, nfmt in cells_data:
            c = ws_daily.cell(row=dr, column=col_i, value=val)
            c.font = DS_ROW_FONT
            c.fill = row_fill
            c.border = REPORT_BORDER
            c.alignment = aln
            if nfmt:
                c.number_format = nfmt

    # --- Grand total row ---
    first_data_row = 3
    last_data_row  = 2 + len(ALL_ENERGY_METERS)   # fixed, not max_row dependent
    total_row_ds   = last_data_row + 1
    ws_daily.cell(row=total_row_ds, column=1, value="TOTAL").font = REPORT_TOTAL_FONT
    ws_daily.cell(row=total_row_ds, column=1).fill = REPORT_TOTAL_FILL
    ws_daily.cell(row=total_row_ds, column=1).border = REPORT_BORDER
    ws_daily.cell(row=total_row_ds, column=1).alignment = REPORT_ALIGN_CENTER
    ws_daily.merge_cells(f"A{total_row_ds}:C{total_row_ds}")
    for col_i, col_letter in enumerate(["D", "E", "F", "G"], start=4):
        c = ws_daily.cell(row=total_row_ds, column=col_i,
                          value=f"=IFERROR(SUM({col_letter}{first_data_row}:{col_letter}{last_data_row}),\"\")")
        c.font = REPORT_TOTAL_FONT
        c.fill = REPORT_TOTAL_FILL
        c.border = REPORT_BORDER
        c.alignment = REPORT_ALIGN_RIGHT
        c.number_format = "#,##0.00"

    # --- Date validation list written NOW (after all rows) to hidden col I ---
    # This prevents max_row from being inflated before the meter rows are written.
    # Only offer production days that have started (up to the current production day; before 07:00 IST
    # that is still yesterday). Future dates in the month are left out of the dropdown.
    _today_prod_ds = (datetime.now(IST) - timedelta(hours=7)).date()
    dd_labels = [lbl for d, lbl in zip(prod_days, date_labels) if d <= _today_prod_ds] or date_labels[:1]
    for di, dl in enumerate(dd_labels):
        ws_daily.cell(row=1 + di, column=9).value = dl   # I1:I{n}
    ws_daily.column_dimensions["I"].hidden = True
    ws_daily["F1"] = dd_labels[-1]   # default: latest available production day

    dv = DataValidation(type="list", formula1=f"$I$1:$I${len(dd_labels)}", allow_blank=False, showDropDown=False)
    dv.sqref = "F1"
    ws_daily.add_data_validation(dv)

    # Column widths
    for col_letter, width in [("A", 7), ("B", 42), ("C", 8), ("D", 14), ("E", 14), ("F", 14), ("G", 14)]:
        ws_daily.column_dimensions[col_letter].width = width
    ws_daily.freeze_panes = "D3"  # freeze S.NO and METER columns

    # =========================================================================
    # SHEET 1: All Meters - Shift Wise
    # Format requested:
    # LOCATION | Month Total | 01-Oct-26 07:00:00 | 01-Oct-26 15:00:00 | 01-Oct-26 23:00:00 | 02-Oct-26 07:00:00 ...
    # =========================================================================
    ws1 = wb.create_sheet("All Meters - Shift Wise")
    ws1.freeze_panes = "C2"

    headers1 = ["LOCATION", "Month Total"] + shift_col_headers
    aligns1 = [REPORT_ALIGN_LEFT, REPORT_ALIGN_RIGHT] + [REPORT_ALIGN_RIGHT] * len(shift_col_headers)
    num_fmts1 = [None, "#,##0.00"] + ["#,##0.00"] * len(shift_col_headers)
    _write_report_row(ws1, headers1, font=REPORT_HEADER_FONT, fill=REPORT_HEADER_FILL, alignments=aligns1)

    plant_shift_sums1 = [0.0] * len(shift_col_headers)
    plant_month_total1 = 0.0

    for row_idx, m in enumerate(ALL_ENERGY_METERS):
        m_row_vals = []
        for d in prod_days:
            m_row_vals.append(data[m][d]["S1"])
            m_row_vals.append(data[m][d]["S2"])
            m_row_vals.append(data[m][d]["S3"])

        m_month_total = round(sum(m_row_vals), 2)
        plant_month_total1 += m_month_total
        for s_idx, val in enumerate(m_row_vals):
            plant_shift_sums1[s_idx] += val

        row_fill = REPORT_ROW_FILL if row_idx % 2 == 0 else REPORT_ALT_FILL
        _write_report_row(
            ws1,
            [m, m_month_total] + m_row_vals,
            font=REPORT_ROW_FONT,
            fill=row_fill,
            alignments=aligns1,
            num_formats=num_fmts1
        )

    grand_vals1 = ["Total Plant Shift (kWh)", round(plant_month_total1, 2)] + [round(s, 2) for s in plant_shift_sums1]
    _write_report_row(
        ws1,
        grand_vals1,
        font=REPORT_TOTAL_FONT,
        fill=REPORT_TOTAL_FILL,
        alignments=aligns1,
        num_formats=num_fmts1
    )
    _auto_fit_report_columns(ws1)

    # =========================================================================
    # SHEET 2: Equipment Group - Shift Wise
    # =========================================================================
    ws2 = wb.create_sheet("Equipment Group - Shift Wise")
    ws2.freeze_panes = "E2"
    headers2 = ["EQUIPMENT", "LOCATION", "Month Total", "Target"] + shift_col_headers
    aligns2 = [REPORT_ALIGN_LEFT, REPORT_ALIGN_LEFT, REPORT_ALIGN_RIGHT, REPORT_ALIGN_RIGHT] + [REPORT_ALIGN_RIGHT] * len(shift_col_headers)
    num_fmts2 = [None, None, "#,##0.00", "#,##0.00"] + ["#,##0.00"] * len(shift_col_headers)
    _write_report_row(ws2, headers2, font=REPORT_HEADER_FONT, fill=REPORT_HEADER_FILL, alignments=aligns2)

    total_all_eq_shift_sums = [0.0] * len(shift_col_headers)
    total_all_eq_month_total = 0.0
    row_toggle2 = 0

    for eq_name, meters_dict in equipment_spec.items():
        eq_shift_sums = [0.0] * len(shift_col_headers)
        eq_month_total = 0.0

        for meter_lbl, m_id in meters_dict.items():
            m_shift_vals = []
            for d in prod_days:
                m_shift_vals.append(data.get(m_id, {}).get(d, {}).get("S1", 0.0))
                m_shift_vals.append(data.get(m_id, {}).get(d, {}).get("S2", 0.0))
                m_shift_vals.append(data.get(m_id, {}).get(d, {}).get("S3", 0.0))

            m_tot = round(sum(m_shift_vals), 2)
            eq_month_total += m_tot
            for s_idx, val in enumerate(m_shift_vals):
                eq_shift_sums[s_idx] += val

            m_tgt = targets["meters"].get(m_id, 0.0)
            r_fill = REPORT_ROW_FILL if row_toggle2 % 2 == 0 else REPORT_ALT_FILL
            row_toggle2 += 1
            _write_report_row(
                ws2,
                [eq_name, f"{meter_lbl} ({m_id})", m_tot, m_tgt] + m_shift_vals,
                font=REPORT_ROW_FONT,
                fill=r_fill,
                alignments=aligns2,
                num_formats=num_fmts2
            )

        total_all_eq_month_total += eq_month_total
        for s_idx, val in enumerate(eq_shift_sums):
            total_all_eq_shift_sums[s_idx] += val

        eq_tgt = targets["groups"].get(eq_name, 0.0)
        sub_eq = [f"TOTAL - {eq_name}", "All Group Meters", round(eq_month_total, 2), eq_tgt] + [round(s, 2) for s in eq_shift_sums]
        _write_report_row(
            ws2,
            sub_eq,
            font=REPORT_GROUP_FONT,
            fill=REPORT_GROUP_FILL,
            alignments=aligns2,
            num_formats=num_fmts2
        )

    grand_vals2 = ["GRAND TOTAL", "All Equipment Groups", round(total_all_eq_month_total, 2), total_group_targets] + [round(s, 2) for s in total_all_eq_shift_sums]
    _write_report_row(
        ws2,
        grand_vals2,
        font=REPORT_TOTAL_FONT,
        fill=REPORT_TOTAL_FILL,
        alignments=aligns2,
        num_formats=num_fmts2
    )
    _auto_fit_report_columns(ws2)

    # =========================================================================
    # SHEET 3: All Meters - Day Wise
    # =========================================================================
    ws3 = wb.create_sheet("All Meters - Day Wise")
    ws3.freeze_panes = "C2"
    headers3 = ["LOCATION", "Month Total"] + [d.strftime("%d-%b-%y") for d in prod_days]
    aligns3 = [REPORT_ALIGN_LEFT, REPORT_ALIGN_RIGHT] + [REPORT_ALIGN_RIGHT] * len(prod_days)
    num_fmts3 = [None, "#,##0.00"] + ["#,##0.00"] * len(prod_days)
    _write_report_row(ws3, headers3, font=REPORT_HEADER_FONT, fill=REPORT_HEADER_FILL, alignments=aligns3)

    plant_day_sums3 = [0.0] * len(prod_days)
    plant_tot3 = 0.0
    for meter_idx, m in enumerate(ALL_ENERGY_METERS):
        day_vals = [data[m][d]["Day"] for d in prod_days]
        m_tot = round(sum(day_vals), 2)
        plant_tot3 += m_tot
        for d_idx, val in enumerate(day_vals):
            plant_day_sums3[d_idx] += val
        r_fill = REPORT_ROW_FILL if meter_idx % 2 == 0 else REPORT_ALT_FILL
        _write_report_row(ws3, [m, m_tot] + day_vals, font=REPORT_ROW_FONT, fill=r_fill, alignments=aligns3, num_formats=num_fmts3)

    _write_report_row(
        ws3,
        ["Total Plant Daily (kWh)", round(plant_tot3, 2)] + [round(s, 2) for s in plant_day_sums3],
        font=REPORT_TOTAL_FONT,
        fill=REPORT_TOTAL_FILL,
        alignments=aligns3,
        num_formats=num_fmts3
    )
    _auto_fit_report_columns(ws3)

    # =========================================================================
    # SHEET 4: Equipment - Day Wise
    # =========================================================================
    ws4 = wb.create_sheet("Equipment - Day Wise")
    ws4.freeze_panes = "E2"
    headers4 = ["EQUIPMENT", "Month Total", "Target", "MTD Avg"] + [d.strftime("%d-%b-%y") for d in prod_days]
    aligns4 = [REPORT_ALIGN_LEFT, REPORT_ALIGN_RIGHT, REPORT_ALIGN_RIGHT, REPORT_ALIGN_RIGHT] + [REPORT_ALIGN_RIGHT] * len(prod_days)
    num_fmts4 = [None, "#,##0.00", "#,##0.00", "#,##0.00"] + ["#,##0.00"] * len(prod_days)
    _write_report_row(ws4, headers4, font=REPORT_HEADER_FONT, fill=REPORT_HEADER_FILL, alignments=aligns4)

    row_toggle4 = 0
    all_eq_days = [0.0] * len(prod_days)
    all_eq_tot = 0.0
    for eq_name, meters_dict in equipment_spec.items():
        eq_day_vals = [round(sum(data.get(m_id, {}).get(d, {}).get("Day", 0.0) for m_id in meters_dict.values()), 2) for d in prod_days]
        eq_mtd_tot = round(sum(eq_day_vals), 2)
        eq_target = targets["groups"].get(eq_name, 0.0)
        eq_mtd_avg = round(eq_mtd_tot / len(prod_days), 2) if prod_days else 0.0
        all_eq_tot += eq_mtd_tot
        for d_idx, val in enumerate(eq_day_vals):
            all_eq_days[d_idx] += val
        r_fill = REPORT_ROW_FILL if row_toggle4 % 2 == 0 else REPORT_ALT_FILL
        row_toggle4 += 1
        _write_report_row(ws4, [eq_name, eq_mtd_tot, eq_target, eq_mtd_avg] + eq_day_vals, font=REPORT_ROW_FONT, fill=r_fill, alignments=aligns4, num_formats=num_fmts4)

    all_eq_avg = round(all_eq_tot / len(prod_days), 2) if prod_days else 0.0
    _write_report_row(
        ws4,
        ["Grand Total", round(all_eq_tot, 2), total_group_targets, all_eq_avg] + [round(s, 2) for s in all_eq_days],
        font=REPORT_TOTAL_FONT,
        fill=REPORT_TOTAL_FILL,
        alignments=aligns4,
        num_formats=num_fmts4
    )
    _auto_fit_report_columns(ws4)

    # =========================================================================
    # SHEET 5: SPC Report
    # =========================================================================
    ws5 = wb.create_sheet("SPC Report")
    ws5.freeze_panes = "B2"
    headers5 = ["EQUIPMENT", "Month Total kWh", "Target kWh", "Production Units (MES)", "SPC (kWh/unit)", "Cured Tyres (CT)", "SPC on CT (kWh/CT)"]
    aligns5 = [REPORT_ALIGN_LEFT, REPORT_ALIGN_RIGHT, REPORT_ALIGN_RIGHT, REPORT_ALIGN_RIGHT, REPORT_ALIGN_RIGHT, REPORT_ALIGN_RIGHT, REPORT_ALIGN_RIGHT]
    num_fmts5 = [None, "#,##0.00", "#,##0.00", "#,##0", "#,##0.000", "#,##0", "#,##0.0000"]
    _write_report_row(ws5, headers5, font=REPORT_HEADER_FONT, fill=REPORT_HEADER_FILL, alignments=aligns5)

    tot_kwh_all_eq = 0.0
    tot_mes_banbury = 0
    banbury_kwh_sum = 0.0
    row_toggle5 = 0

    for eq_name in ["BANBURY - 05", "BANBURY - 06", "BANBURY - 07", "QUINTOPLEX EXTRUDER"]:
        meters_dict = equipment_spec[eq_name]
        eq_kwh = round(sum(data.get(m_id, {}).get(d, {}).get("Day", 0.0) for m_id in meters_dict.values() for d in prod_days), 2)
        tot_kwh_all_eq += eq_kwh
        eq_target = targets["groups"].get(eq_name, 0.0)
        if eq_name in PRODUCTION_MACHINE_NAMES:
            mes_val = mes_totals.get(eq_name, 0)
            tot_mes_banbury += mes_val
            banbury_kwh_sum += eq_kwh
            spc_mes = round(eq_kwh / mes_val, 3) if mes_val > 0 else 0.0
        else:
            mes_val = "N/A"
            spc_mes = "N/A"
        ct_val = ct_total
        spc_ct = round(eq_kwh / ct_val, 4) if (ct_val and ct_val > 0) else "N/A"
        r_fill = REPORT_ROW_FILL if row_toggle5 % 2 == 0 else REPORT_ALT_FILL
        row_toggle5 += 1
        _write_report_row(ws5, [eq_name, eq_kwh, eq_target, mes_val, spc_mes, ct_val if ct_val > 0 else "N/A", spc_ct], font=REPORT_ROW_FONT, fill=r_fill, alignments=aligns5, num_formats=num_fmts5)

    comb_spc_mes = round(banbury_kwh_sum / tot_mes_banbury, 3) if tot_mes_banbury > 0 else "N/A"
    comb_spc_ct = round(tot_kwh_all_eq / ct_total, 4) if (ct_total and ct_total > 0) else "N/A"
    comb_row5 = ["Total Mixing Plant", round(tot_kwh_all_eq, 2), total_group_targets, tot_mes_banbury if tot_mes_banbury > 0 else "N/A", comb_spc_mes, ct_total if ct_total > 0 else "N/A", comb_spc_ct]
    _write_report_row(ws5, comb_row5, font=REPORT_TOTAL_FONT, fill=REPORT_TOTAL_FILL, alignments=aligns5, num_formats=num_fmts5)
    _auto_fit_report_columns(ws5)

    # =========================================================================
    # SHEET 6: Pie Charts
    # =========================================================================
    ws6 = wb.create_sheet("Pie Charts")
    try:
        ws6.views.sheetView[0].showGridLines = True
    except Exception:
        pass
    # 2-column grid (E and O, 24 rows apart) for all populated equipment groups
    chart_colors = ["34D399", "60A5FA", "FBBF24", "F472B6", "A78BFA", "38BDF8", "FB923C", "2DD4BF"]
    pie_chart_idx = 0

    for g_idx, (eq_name, meters_dict) in enumerate(equipment_spec.items()):
        hdr_row = [eq_name, "Meter Label", "Monthly kWh"]
        _write_report_row(ws6, hdr_row, font=REPORT_GROUP_FONT, fill=REPORT_GROUP_FILL, alignments=[REPORT_ALIGN_LEFT, REPORT_ALIGN_LEFT, REPORT_ALIGN_RIGHT])
        start_row = ws6.max_row + 1
        group_tot = 0.0
        for meter_lbl, m_id in meters_dict.items():
            m_tot = round(sum(data.get(m_id, {}).get(d, {}).get("Day", 0.0) for d in prod_days), 2)
            group_tot += m_tot
            _write_report_row(ws6, [m_id, meter_lbl, m_tot], font=REPORT_ROW_FONT, fill=REPORT_ROW_FILL, alignments=[REPORT_ALIGN_LEFT, REPORT_ALIGN_LEFT, REPORT_ALIGN_RIGHT], num_formats=[None, None, "#,##0.00"])
        end_row = ws6.max_row
        ws6.append([])

        if group_tot <= 0:
            continue

        pie = PieChart()
        pie.title = f"{eq_name} — Monthly Consumption"
        labels_ref = Reference(ws6, min_col=2, min_row=start_row, max_row=end_row)
        data_ref = Reference(ws6, min_col=3, min_row=start_row - 1, max_row=end_row)
        pie.add_data(data_ref, titles_from_data=True)
        pie.set_categories(labels_ref)
        pie.dataLabels = DataLabelList()
        pie.dataLabels.showPercent = True
        pie.dataLabels.showVal = False
        pie.dataLabels.showCatName = False
        pie.dataLabels.showSerName = False
        pie.dataLabels.showLegendKey = False
        pie.width = 16
        pie.height = 10
        if pie.series:
            for p_idx in range(len(meters_dict)):
                dp = DataPoint(idx=p_idx)
                dp.graphicalProperties.solidFill = chart_colors[p_idx % len(chart_colors)]
                pie.series[0].data_points.append(dp)
        col_anchor = "E" if pie_chart_idx % 2 == 0 else "O"
        row_anchor = 2 + (pie_chart_idx // 2) * 24
        ws6.add_chart(pie, f"{col_anchor}{row_anchor}")
        pie_chart_idx += 1

    _auto_fit_report_columns(ws6, max_cols=3)

    # =========================================================================
    # SHEET 8 (last): Trend Charts
    # One block per group (each Banbury, TOTAL BANBURY, Quintoplex):
    #   - header band + KPI strip in cells (month total, avg/day, peak, lowest, target, days above target)
    #   - combined chart on one axis:
    #       bar  "<Prev month> avg" (first category)  -> previous month's average kWh per day
    #       line daily kWh for every production day of the month (07:00 -> 07:00)
    #       bar  "MTD avg" (last category)            -> this month's average kWh per completed day
    #       red dashed target line across the whole chart
    #   - days without any meter readings are gaps (not 0); the running day and future days are blank
    #   - a group with no data for the month still gets its block, marked "No data recorded"
    # =========================================================================
    from openpyxl.chart.title import Title
    from openpyxl.chart.text import Text
    from openpyxl.drawing.text import RegularTextRun
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties
    from openpyxl.chart.axis import ChartLines
    from openpyxl.chart import BarChart
    from openpyxl.utils import get_column_letter

    TC_NAVY, TC_BLUE, TC_RED, TC_GREY, TC_GRID = "1F3864", "1F4E79", "C00000", "6B7280", "E5E7EB"
    TC_PREV_BAR, TC_MTD_BAR = "A6B8CC", "2E75B6"

    def _txt(sz, color, bold=False):
        cp = CharacterProperties(sz=sz, b=bold, solidFill=color)
        return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])

    def _title(text, sz=1200, color="1F2937"):
        cp = CharacterProperties(sz=sz, b=True, solidFill=color)
        para = Paragraph(pPr=ParagraphProperties(defRPr=cp), r=[RegularTextRun(rPr=cp, t=text)])
        return Title(tx=Text(rich=RichText(p=[para])), overlay=False)

    def _reported_days(groups_by_machine):
        """Production days on which each meter reported. Hourly points are stamped at the window END,
        so a 07:00 stamp belongs to the previous production day."""
        return {
            m: set((g["_time"] - timedelta(hours=7, microseconds=1)).dt.date.unique())
            for m, g in groups_by_machine.items()
        }

    # Current production day (before 07:00 IST it is still yesterday)
    today_prod = (datetime.now(IST) - timedelta(hours=7)).date()
    month_lbl = selected_month_date.strftime("%b %Y")
    meter_days = _reported_days(machine_groups)

    # Trend groups: each equipment group, plus "TOTAL BANBURY" (05 + 06 + 07) after the last Banbury
    banbury_names = [n for n in equipment_spec if n.upper().startswith("BANBURY")]
    total_banbury_name = "TOTAL BANBURY (05 + 06 + 07)"
    total_banbury_meters = {}
    for n in banbury_names:
        total_banbury_meters.update(equipment_spec[n])

    group_list = []
    trend_targets = {}
    for eq_name, meters_dict in equipment_spec.items():
        group_list.append((eq_name, meters_dict))
        trend_targets[eq_name] = targets["groups"].get(eq_name, 0.0)
        if banbury_names and eq_name == banbury_names[-1]:
            group_list.append((total_banbury_name, total_banbury_meters))
            trend_targets[total_banbury_name] = sum(targets["groups"].get(n, 0.0) for n in banbury_names)

    # ---- Previous month: average kWh per production day, per group (same method as this month) ----
    prev_last_day = prod_days[0] - timedelta(days=1)
    prev_days = [date(prev_last_day.year, prev_last_day.month, dd) for dd in range(1, prev_last_day.day + 1)]
    prev_lbl = prev_last_day.strftime("%b")
    p_start = datetime.combine(prev_days[0], time(7, 0), tzinfo=IST)
    p_end = datetime.combine(prod_days[0], time(7, 0), tzinfo=IST)
    trend_meter_ids = sorted({m for _, md in group_list for m in md.values()})
    prev_raw = fetch_monthly_wh_data(
        (p_start - timedelta(hours=2)).astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ"),
        (p_end + timedelta(hours=1)).astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ"),
        machines=trend_meter_ids,
    )
    prev_groups = {m: g.sort_values("_time").reset_index(drop=True) for m, g in prev_raw.groupby("machine")} if not prev_raw.empty else {}
    prev_meter_days = _reported_days(prev_groups)
    prev_day_kwh = {}
    for m in trend_meter_ids:
        for d in prev_days:
            ds = datetime.combine(d, time(7, 0), tzinfo=IST)
            prev_day_kwh[(m, d)] = compute_shift_consumption(
                prev_groups.get(m, pd.DataFrame()), m, ds,
                ds + timedelta(hours=8), ds + timedelta(hours=16), ds + timedelta(days=1),
            )[3]

    def _prev_avg(m_ids):
        vals = [
            sum(prev_day_kwh.get((m, d), 0.0) for m in m_ids)
            for d in prev_days
            if d < today_prod and any(d in prev_meter_days.get(m, set()) for m in m_ids)
        ]
        vals = [v for v in vals]
        return round(sum(vals) / len(vals), 2) if vals and sum(vals) > 0 else None

    # --- Hidden helper: _chart_data (4 columns per group: Category | Daily | Target | Average bars) ---
    ws_cd = wb.create_sheet("_chart_data")
    ws_cd.sheet_state = "hidden"

    # --- Visible Trend Charts sheet ---
    ws8 = wb.create_sheet("Trend Charts")
    try:
        ws8.views.sheetView[0].showGridLines = False
    except Exception:
        pass
    N_COLS = 18
    for c in range(1, N_COLS + 1):
        ws8.column_dimensions[get_column_letter(c)].width = 10.5

    BLOCK_ROWS = 33
    n_days_month = len(prod_days)
    n_cats = n_days_month + 2          # prev-month bar + days + MTD bar
    kpi_lbl_font = Font(name="Calibri", size=9, color=TC_GREY)
    kpi_val_font = Font(name="Calibri", size=13, bold=True, color="111827")
    kpi_fill = PatternFill("solid", fgColor="F3F4F6")
    band_fill = PatternFill("solid", fgColor=TC_NAVY)
    center = Alignment(horizontal="center", vertical="center")
    K_FMT = '#,##0.0,"k"'
    next_trend_row = 1

    for g_idx, (eq_name, meters_dict) in enumerate(group_list):
        cb = 1 + g_idx * 4
        tgt_val = float(trend_targets.get(eq_name, 0.0) or 0.0)
        m_ids = list(meters_dict.values())

        # Daily values: None = no readings that day (gap), or the day is still running / not reached.
        # The current production day is left out so a partial day does not look like a drop.
        series_vals = []
        for d in prod_days:
            reported = any(d in meter_days.get(m, set()) for m in m_ids)
            if d >= today_prod or not reported:
                series_vals.append(None)
            else:
                series_vals.append(round(sum(data.get(m, {}).get(d, {}).get("Day", 0.0) for m in m_ids), 2))

        active = [(d, v) for d, v in zip(prod_days, series_vals) if v is not None]
        has_data = any(v > 0 for _, v in active)
        elapsed_days = [d for d in prod_days if d < today_prod]
        missing_days = sum(1 for d, v in zip(prod_days, series_vals) if d < today_prod and v is None)
        running_in_month = prod_days[0] <= today_prod <= prod_days[-1]
        mtd_avg = round(sum(v for _, v in active) / len(active), 2) if has_data else None
        prev_avg = _prev_avg(m_ids)

        # ---- _chart_data: row 2 = prev-month bar, rows 3.. = days, last row = MTD bar ----
        max_group_val = max([v for _, v in active] + [prev_avg or 0.0, mtd_avg or 0.0, tgt_val], default=0.0)
        val_fmt = K_FMT if max_group_val >= 1000.0 else "#,##0.0"
        ws_cd.cell(row=1, column=cb, value="Category")
        ws_cd.cell(row=1, column=cb + 1, value="Daily consumption (kWh)")
        ws_cd.cell(row=1, column=cb + 2, value=f"Target ({tgt_val:,.0f} kWh/day)")
        ws_cd.cell(row=1, column=cb + 3, value=f"Average / day ({prev_lbl} · MTD)")
        rows = [(f"{prev_lbl} avg", None, prev_avg)]
        rows += [(d.strftime("%d"), v, None) for d, v in zip(prod_days, series_vals)]
        rows += [("MTD avg", None, mtd_avg)]
        for ri, (cat, line_v, bar_v) in enumerate(rows):
            r = 2 + ri
            ws_cd.cell(row=r, column=cb, value=cat)
            ws_cd.cell(row=r, column=cb + 1, value=line_v).number_format = val_fmt
            ws_cd.cell(row=r, column=cb + 2, value=tgt_val if tgt_val > 0 else None)
            ws_cd.cell(row=r, column=cb + 3, value=bar_v).number_format = val_fmt

        # ---- Header band + KPI strip ----
        r0 = next_trend_row
        ws8.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=N_COLS)
        band = ws8.cell(row=r0, column=1, value=f"  {eq_name}   ·   Daily energy consumption   ·   {month_lbl}")
        band.font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
        band.fill = band_fill
        band.alignment = Alignment(horizontal="left", vertical="center")
        ws8.row_dimensions[r0].height = 26

        if has_data:
            vals_only = [v for _, v in active]
            total = sum(vals_only)
            peak_d, peak_v = max(active, key=lambda x: x[1])
            low_d, low_v = min(active, key=lambda x: x[1])
            above = sum(1 for v in vals_only if tgt_val > 0 and v > tgt_val)
            kpis = [
                ("Month total (MTD)", f"{total:,.0f} kWh"),
                (f"MTD avg / day  ({prev_lbl}: {prev_avg:,.0f})" if prev_avg else "MTD avg / day", f"{mtd_avg:,.0f} kWh"),
                ("Peak day", f"{peak_v:,.0f}  ({peak_d.strftime('%d %b')})"),
                ("Lowest day", f"{low_v:,.0f}  ({low_d.strftime('%d %b')})"),
                ("Target / day", f"{tgt_val:,.0f} kWh" if tgt_val > 0 else "Not set"),
                ("Days above target", f"{above} of {len(vals_only)}" if tgt_val > 0 else "—"),
            ]
        else:
            kpis = [
                ("Status", "No data recorded"),
                ("Month total", "—"),
                (f"{prev_lbl} avg / day", f"{prev_avg:,.0f} kWh" if prev_avg else "—"),
                ("Peak day", "—"),
                ("Target / day", f"{tgt_val:,.0f} kWh" if tgt_val > 0 else "Not set"),
                ("Days elapsed", f"{len(elapsed_days)} of {n_days_month}"),
            ]
        for k_idx, (lbl, val) in enumerate(kpis):
            c0 = 1 + k_idx * 3
            for rr in (r0 + 1, r0 + 2):
                ws8.merge_cells(start_row=rr, start_column=c0, end_row=rr, end_column=c0 + 2)
                for cc in range(c0, c0 + 3):
                    ws8.cell(row=rr, column=cc).fill = kpi_fill
            lc = ws8.cell(row=r0 + 1, column=c0, value=lbl)
            lc.font, lc.alignment = kpi_lbl_font, center
            vc = ws8.cell(row=r0 + 2, column=c0, value=val)
            vc.font, vc.alignment = kpi_val_font, center
            if (lbl == "Days above target" and tgt_val > 0 and has_data and above > 0) or lbl == "Status":
                vc.font = Font(name="Calibri", size=13, bold=True, color=TC_RED)
        ws8.row_dimensions[r0 + 1].height = 16
        ws8.row_dimensions[r0 + 2].height = 24

        notes = []
        if missing_days and has_data:
            notes.append(f"{missing_days} day(s) without meter readings are shown as gaps; outage-period "
                         f"energy is excluded from the next active shift.")
        if running_in_month:
            notes.append(f"{today_prod.strftime('%d %b')} is still running (07:00 → 07:00) and is not plotted.")
        if prev_avg is None:
            notes.append(f"No {prev_last_day.strftime('%b %Y')} data for the previous-month bar.")
        if notes:
            note = ws8.cell(row=r0 + 3, column=1, value="  " + "   ".join(notes))
            note.font = Font(name="Calibri", size=9, italic=True, color=TC_GREY)

        if not has_data and not prev_avg and tgt_val <= 0:
            next_trend_row = r0 + 5
            continue

        # ---- Chart: bars (prev month avg, MTD avg) + daily line + target, sharing one axis ----
        cats_ref = Reference(ws_cd, min_col=cb, max_col=cb, min_row=2, max_row=1 + n_cats)

        bar = BarChart()
        bar.type = "col"
        bar.grouping = "clustered"
        bar.gapWidth = 35
        bar.add_data(Reference(ws_cd, min_col=cb + 3, max_col=cb + 3, min_row=1, max_row=1 + n_cats), titles_from_data=True)
        bar.set_categories(cats_ref)
        b_ser = bar.series[0]
        b_ser.graphicalProperties = GraphicalProperties(solidFill=TC_MTD_BAR, ln=LineProperties(noFill=True))
        for idx, color in ((0, TC_PREV_BAR), (n_cats - 1, TC_MTD_BAR)):
            dp = DataPoint(idx=idx)
            dp.graphicalProperties = GraphicalProperties(solidFill=color, ln=LineProperties(noFill=True))
            b_ser.dPt.append(dp)
        b_ser.dLbls = DataLabelList()
        b_ser.dLbls.showVal = True
        for attr in ("showSerName", "showLegendKey", "showCatName", "showPercent"):
            setattr(b_ser.dLbls, attr, False)
        b_ser.dLbls.dLblPos = "outEnd"
        b_ser.dLbls.txPr = _txt(900, "1F2937", bold=True)

        line = LineChart()
        line.add_data(Reference(ws_cd, min_col=cb + 1, max_col=cb + 1, min_row=1, max_row=1 + n_cats), titles_from_data=True)
        line.set_categories(cats_ref)
        ser = line.series[0]
        ser.smooth = False
        ser.graphicalProperties.line.solidFill = TC_BLUE
        ser.graphicalProperties.line.width = 22225  # 1.75pt
        ser.marker.symbol = "circle"
        ser.marker.size = 6
        ser.marker.graphicalProperties = GraphicalProperties(solidFill="FFFFFF", ln=LineProperties(solidFill=TC_BLUE, w=15875))
        if has_data:
            ser.dLbls = DataLabelList()
            ser.dLbls.showVal = True
            for attr in ("showSerName", "showLegendKey", "showCatName", "showPercent"):
                setattr(ser.dLbls, attr, False)
            ser.dLbls.dLblPos = "t"
            ser.dLbls.txPr = _txt(800, TC_BLUE)
            # Points above target: solid red marker (line segment stays blue)
            if tgt_val > 0:
                for di, v in enumerate(series_vals):
                    if v is not None and v > tgt_val:
                        dp = DataPoint(idx=di + 1)   # +1: first category is the prev-month bar
                        dp.marker = Marker(symbol="circle", size=7)
                        dp.marker.graphicalProperties = GraphicalProperties(solidFill=TC_RED, ln=LineProperties(solidFill=TC_RED))
                        dp.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill=TC_BLUE, w=22225))
                        ser.dPt.append(dp)

        if tgt_val > 0:
            line.add_data(Reference(ws_cd, min_col=cb + 2, max_col=cb + 2, min_row=1, max_row=1 + n_cats), titles_from_data=True)
            tgt_ser = line.series[-1]
            tgt_ser.smooth = False
            tgt_ser.marker.symbol = "none"
            tgt_ser.graphicalProperties.line.solidFill = TC_RED
            tgt_ser.graphicalProperties.line.width = 19050  # 1.5pt
            tgt_ser.graphicalProperties.line.dashStyle = "dash"

        bar += line          # combine: bars drawn first (behind), line + target on top, same axes
        chart = bar
        chart.title = _title(
            f"{eq_name}  ·  daily kWh  ·  {month_lbl}" if has_data
            else f"{eq_name}  ·  No data recorded for {month_lbl}",
            color="1F2937" if has_data else TC_RED,
        )
        chart.style = None
        chart.width = 35.5
        chart.height = 13
        chart.display_blanks = "gap"
        chart.roundedCorners = False
        chart.graphical_properties = GraphicalProperties(ln=LineProperties(solidFill="D1D5DB", w=9525))

        chart.x_axis.delete = False
        chart.x_axis.tickLblPos = "low"
        chart.x_axis.majorTickMark = "none"
        chart.x_axis.txPr = _txt(900, TC_GREY)
        chart.x_axis.spPr = GraphicalProperties(ln=LineProperties(solidFill="D1D5DB", w=9525))
        chart.x_axis.title = None
        chart.y_axis.delete = False
        chart.y_axis.number_format = "#,##0"
        chart.y_axis.majorTickMark = "none"
        chart.y_axis.txPr = _txt(900, TC_GREY)
        chart.y_axis.spPr = GraphicalProperties(ln=LineProperties(noFill=True))
        chart.y_axis.majorGridlines = ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill=TC_GRID, w=6350)))
        chart.y_axis.scaling.min = 0
        if not has_data and not prev_avg:
            chart.y_axis.scaling.max = max(1000.0, tgt_val * 1.2)
        chart.y_axis.title = None

        chart.legend = Legend()
        chart.legend.position = "t"
        chart.legend.overlay = False
        chart.legend.txPr = _txt(900, "374151")

        ws8.add_chart(chart, f"A{r0 + 4}")
        next_trend_row = r0 + BLOCK_ROWS

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()


def render_control_panel_page():
    """Renders the dedicated Control Panel full page for configuring machine group & meter targets."""
    st.title("Control Panel")
    st.caption(
        "Daily energy targets (kWh per production day, 07:00 → 07:00) for equipment groups and individual meters. "
        "Banbury targets are preset to ~5% below their 30-day median daily use; edit as needed. "
        "Targets sync with the monthly report and reset when the page is refreshed."
    )

    # Render Download Report in sidebar on this page too
    render_download_report_sidebar()

    st.markdown("""
    <style>
    .cp-card {
        background: #11171F;
        border: 1px solid #1E2630;
        border-radius: 12px;
        padding: 20px 24px;
        margin-bottom: 24px;
    }
    .cp-card-header {
        font-size: 1.15rem;
        font-weight: 600;
        color: #2DD4BF;
        margin-bottom: 12px;
        display: flex;
        justify-content: space-between;
        align-items: center;
        border-bottom: 1px solid #1E2630;
        padding-bottom: 8px;
    }
    </style>
    """, unsafe_allow_html=True)

    for eq_name, meters_dict in EQUIPMENT_SPEC.items():
        with st.container():
            st.markdown(f'<div class="cp-card"><div class="cp-card-header"><span>🏭 {eq_name}</span></div>', unsafe_allow_html=True)
            
            c_grp, _ = st.columns([2, 3])
            with c_grp:
                # Widget state is wiped by Streamlit when the page is switched, so the
                # widget uses its own key and the value is mirrored into a plain
                # session key (target_grp_*) that persists for the whole session.
                g_key = f"target_grp_{eq_name}"
                st.session_state[g_key] = st.number_input(
                    f"**{eq_name} — Total Target (kWh)**",
                    min_value=0.0,
                    value=float(st.session_state.get(g_key, 0.0)),
                    step=1000.0,
                    key=f"w_{g_key}",
                    format="%.2f",
                    help=f"Target consumption for all meters combined in {eq_name}"
                )

            st.markdown("<div style='height: 8px;'></div>", unsafe_allow_html=True)
            st.markdown("<p style='font-size: 13px; color: #9AA4B2; font-weight: 600; margin-bottom: 6px;'>Sub-Meters Targets (kWh):</p>", unsafe_allow_html=True)

            m_cols = st.columns(min(len(meters_dict), 3))
            for idx, (m_lbl, m_id) in enumerate(meters_dict.items()):
                col_target = m_cols[idx % len(m_cols)]
                with col_target:
                    m_key = f"target_mtr_{m_id}"
                    st.session_state[m_key] = st.number_input(
                        f"⚡ {m_lbl}",
                        min_value=0.0,
                        value=float(st.session_state.get(m_key, 0.0)),
                        step=500.0,
                        key=f"w_{m_key}",
                        format="%.2f",
                        help=f"Machine ID: {m_id}"
                    )
            st.markdown('</div>', unsafe_allow_html=True)


def render_download_report_sidebar():
    """Renders the monthly Excel report download UI at the bottom of the sidebar."""
    st.sidebar.markdown("---")
    st.sidebar.subheader("📥 Download Report")

    # Production-day basis: between 00:00 and 07:00 on the 1st, the running production month is still the previous one
    now_ist_local = datetime.now(IST) - timedelta(hours=7)
    month_options = []
    for i in range(12):
        year = now_ist_local.year
        month = now_ist_local.month - i
        while month <= 0:
            month += 12
            year -= 1
        month_options.append(date(year, month, 1))

    month_labels = [d.strftime("%B %Y") for d in month_options]
    selected_month_label = st.sidebar.selectbox("Select Month", month_labels, index=0, key="report_month_picker")
    selected_month_date = month_options[month_labels.index(selected_month_label)]

    if st.sidebar.button("📊 Generate Report", use_container_width=True, type="primary"):
        with st.sidebar:
            with st.spinner(f"Generating {selected_month_date.strftime('%B %Y')} report..."):
                excel_bytes = generate_monthly_excel(selected_month_date)
                filename = f"Energy_Report_{selected_month_date.strftime('%b_%Y')}_Banmore.xlsx"
                st.session_state["generated_report_bytes"] = excel_bytes
                st.session_state["generated_report_name"] = filename

    if st.session_state.get("generated_report_bytes"):
        st.sidebar.download_button(
            label="⬇️ Download Excel Report",
            data=st.session_state["generated_report_bytes"],
            file_name=st.session_state.get("generated_report_name", "Energy_Report.xlsx"),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


def render_energy_dashboard() -> None:
    st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600&display=swap');
    html, body, .stApp, [class*="st-"] { font-family: 'Inter', system-ui, sans-serif; }
    .stApp { background: #0B0F14; color: #E6EAF0; font-variant-numeric: tabular-nums; }
    header, [data-testid="stHeader"], [data-testid="stToolbar"], #MainMenu, footer { display: none !important; }
    [data-testid="stSidebarHeader"] { display: none !important; }
    [data-testid="stSidebarCollapseButton"] { display: none !important; }
    button[title*="keyboard" i], button[aria-label*="keyboard" i], [title*="shortcut" i] { display: none !important; }
    [data-testid="stSidebar"] { background: #0E1319; border-right: 1px solid #1B232D; }
    [data-testid="stSidebarContent"] { padding-top: 1rem !important; }
    .block-container { padding-top: 2rem; padding-bottom: 4rem; max-width: 1280px; }

    h1 { font-size: 1.5rem !important; font-weight: 600 !important; letter-spacing: -0.02em; padding-bottom: 0.25rem; }
    h2, h3 { font-weight: 600 !important; letter-spacing: -0.01em; }
    [data-testid="stCaptionContainer"] { color: #9AA4B2; }

    /* Sidebar brand + navigation */
    .brand { font-size: 15px; font-weight: 600; letter-spacing: -0.01em; margin: 4px 0 12px 0; }
    .st-key-main_navigation div[role="radiogroup"] { gap: 2px; }
    .st-key-main_navigation div[role="radiogroup"] > label { padding: 8px 12px; border-radius: 8px; margin: 0; width: 100%; }
    .st-key-main_navigation div[role="radiogroup"] > label > div:first-child { display: none; }
    .st-key-main_navigation div[role="radiogroup"] > label:has(input:checked) { background: #18222D; }
    .st-key-main_navigation div[role="radiogroup"] > label:has(input:checked) p { color: #FFFFFF; font-weight: 600; }
    .st-key-main_navigation div[role="radiogroup"] > label p { color: #9AA4B2; font-size: 14px; }
    [data-testid="stSidebar"] h2, [data-testid="stSidebar"] h3 { font-size: 12px !important; font-weight: 500 !important; color: #9AA4B2; text-transform: none; }

    /* Inputs and buttons */
    div[data-baseweb="select"] > div, [data-testid="stDateInput"] input, [data-testid="stTextInput"] input {
        background: #0B0F14 !important; border-color: #26303B !important; border-radius: 8px !important;
    }
    button[kind="primary"] { background: #2DD4BF !important; color: #06201C !important; border: 0 !important; border-radius: 8px; font-weight: 600; }
    button[kind="primary"]:hover { background: #5EEAD4 !important; }
    button[kind="secondary"] { border-radius: 8px; border-color: #26303B; }

    /* Tabs */
    button[data-baseweb="tab"] { color: #9AA4B2; }
    button[data-baseweb="tab"][aria-selected="true"] { color: #FFFFFF; }
    [data-baseweb="tab-highlight"] { background-color: #2DD4BF !important; }
    [data-baseweb="tab-border"] { background-color: #1B232D !important; }

    /* Surfaces */
    [data-testid="stMetric"], [data-testid="stExpander"], [data-testid="stAlert"] {
        background: #11171F; border: 1px solid #1E2630; border-radius: 14px;
    }
    [data-testid="stMetric"] { padding: 20px 24px; }
    [data-testid="stDataFrame"] { border: 1px solid #1E2630; border-radius: 12px; overflow: hidden; }
    hr { border-color: #1B232D; }

    /* KPI cards */
    .hero-card { display: flex; flex-wrap: wrap; gap: 56px; align-items: flex-end; padding: 32px; margin-bottom: 20px;
        background: #11171F; border: 1px solid #1E2630; border-radius: 14px; }
    .hero-item { display: flex; flex-direction: column; gap: 8px; }
    .hero-item.has-tooltip { position: relative; cursor: help; }
    .hero-item.has-tooltip .hero-tooltip-box {
        display: none;
        position: absolute;
        bottom: calc(100% + 14px);
        left: 50%;
        transform: translateX(-50%);
        background: #0F172A;
        border: 1px solid #38BDF8;
        box-shadow: 0 12px 28px rgba(0, 0, 0, 0.7), 0 0 14px rgba(56, 189, 248, 0.25);
        border-radius: 10px;
        padding: 12px 16px;
        min-width: 280px;
        z-index: 9999;
        font-size: 12px;
        color: #E2E8F0;
        pointer-events: none;
        white-space: nowrap;
    }
    .hero-item.has-tooltip:hover .hero-tooltip-box { display: block; }
    .hero-item.has-tooltip .hero-tooltip-box::after {
        content: '';
        position: absolute;
        top: 100%;
        left: 50%;
        margin-left: -6px;
        border-width: 6px;
        border-style: solid;
        border-color: #38BDF8 transparent transparent transparent;
    }
    .tt-header { font-weight: 600; color: #38BDF8; margin-bottom: 6px; border-bottom: 1px solid rgba(56, 189, 248, 0.2); padding-bottom: 4px; font-size: 12px; }
    .tt-row { display: flex; justify-content: space-between; gap: 16px; margin: 4px 0; }
    .tt-k { color: #94A3B8; font-size: 11px; }
    .tt-v { color: #F1F5F9; font-weight: 600; font-size: 12px; }
    .tt-calc { margin-top: 8px; padding-top: 6px; border-top: 1px dashed #334155; font-family: monospace; font-size: 11px; color: #2DD4BF; }
    .hero-value { font-size: 56px; font-weight: 600; letter-spacing: -0.03em; line-height: 1; }
    .hero-sub { font-size: 28px; font-weight: 600; letter-spacing: -0.02em; line-height: 1.2; }
    .kpi-unit-lg { font-size: 20px; font-weight: 500; color: #9AA4B2; letter-spacing: 0; }
    .kpi-card { display: flex; flex-direction: column; gap: 14px; padding: 24px; background: #11171F;
        border: 1px solid #1E2630; border-radius: 14px; height: 100%; box-sizing: border-box; }
    .kpi-head { display: flex; justify-content: space-between; align-items: center; gap: 8px; min-height: 22px; }
    .kpi-label { font-size: 13px; color: #9AA4B2; }
    .kpi-value { font-size: 24px; font-weight: 600; letter-spacing: -0.02em; }
    .kpi-unit { font-size: 13px; font-weight: 500; color: #9AA4B2; letter-spacing: 0; }
    .kpi-sub { font-size: 12px; color: #F5B84B; font-weight: 600; }
    .kpi-tag { padding: 3px 8px; border-radius: 999px; background: rgba(245,184,75,0.14); color: #F5B84B; font-size: 11px; font-weight: 600; }
    .kpi-bar { height: 4px; border-radius: 2px; background: #1E2630; }
    .kpi-bar-fill { height: 4px; border-radius: 2px; background: #2DD4BF; }
    .section-label { font-size: 14px; font-weight: 600; margin: 18px 0 4px 0; }
    .section-label span { font-weight: 500; color: #9AA4B2; margin-left: 6px; }

    /* Custom Dual Analytics Cards (matching reference) */
    [data-testid="column"] > div:has(.dual-analytic-card) {
        height: 100% !important;
        display: flex !important;
        flex-direction: column !important;
    }
    .dual-analytic-card {
        background: #0B1321;
        border: 1px solid #17253B;
        border-radius: 16px;
        padding: 20px 22px 14px 22px;
        min-height: 295px;
        height: 100%;
        flex: 1 1 auto;
        display: flex;
        flex-direction: column;
        justify-content: space-between;
        box-shadow: 0 4px 20px rgba(0, 0, 0, 0.4);
        box-sizing: border-box;
        position: relative;
    }
    .dual-card-header {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 16px;
    }
    .dual-card-title {
        font-size: 15px;
        font-weight: 700;
        color: #FFFFFF;
        letter-spacing: 0.03em;
        text-transform: uppercase;
        display: flex;
        align-items: center;
        gap: 8px;
    }
    .dual-card-icons {
        display: flex;
        align-items: center;
        gap: 8px;
        color: #475569;
    }
    .dual-card-info-btn {
        position: relative;
        cursor: help;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        color: #64748B;
        transition: color 0.15s ease;
    }
    .dual-card-info-btn:hover {
        color: #38BDF8;
    }
    .dual-card-info-btn .custom-tooltip-box {
        display: none;
        position: absolute;
        top: calc(100% + 8px);
        right: 0;
        background: #0F172A;
        border: 1px solid #38BDF8;
        box-shadow: 0 12px 28px rgba(0, 0, 0, 0.75), 0 0 14px rgba(56, 189, 248, 0.25);
        border-radius: 10px;
        padding: 12px 16px;
        min-width: 320px;
        z-index: 99999;
        font-size: 12px;
        color: #E2E8F0;
        line-height: 1.5;
        pointer-events: none;
        text-align: left;
        white-space: normal;
    }
    .dual-card-info-btn:hover .custom-tooltip-box {
        display: block;
        animation: fadeInFast 0.08s ease-out;
    }
    @keyframes fadeInFast {
        from { opacity: 0; transform: translateY(-3px); }
        to { opacity: 1; transform: translateY(0); }
    }
    .dual-card-info-btn .custom-tooltip-box::after {
        content: '';
        position: absolute;
        bottom: 100%;
        right: 6px;
        border-width: 6px;
        border-style: solid;
        border-color: transparent transparent #38BDF8 transparent;
    }
    .ct-header {
        font-weight: 700;
        color: #38BDF8;
        margin-bottom: 6px;
        border-bottom: 1px solid rgba(56, 189, 248, 0.25);
        padding-bottom: 4px;
        font-size: 12px;
    }
    .ct-tag-badge {
        display: inline-block;
        background: rgba(56, 189, 248, 0.15);
        color: #7DD3FC;
        padding: 2px 6px;
        border-radius: 4px;
        font-family: monospace;
        font-size: 11px;
        margin-bottom: 6px;
    }
    .ct-item {
        margin: 5px 0;
        font-size: 11.5px;
        color: #CBD5E1;
    }
    .ct-item b {
        color: #F8FAFC;
    }
    .dual-metric-pair {
        display: flex;
        justify-content: space-around;
        align-items: flex-end;
        margin-bottom: 12px;
    }
    .dual-metric-col {
        text-align: center;
        flex: 1;
    }
    .dual-metric-label {
        font-size: 12px;
        color: #7DD3FC;
        font-weight: 500;
        margin-bottom: 4px;
    }
    .dual-metric-val {
        font-size: 26px;
        font-weight: 700;
        color: #FFFFFF;
        letter-spacing: -0.02em;
    }
    .dual-metric-unit {
        font-size: 14px;
        font-weight: 500;
        color: #94A3B8;
        margin-left: 3px;
    }
    .dual-spark-container {
        width: 100%;
        margin-top: auto;
        border-radius: 6px;
        overflow: hidden;
        flex: 1 1 auto;
        min-height: 120px;
        max-height: 150px;
        display: flex;
        align-items: stretch;
    }
    .dual-spark-container svg {
        width: 100%;
        height: 100%;
        display: block;
    }
    /* Card 1 & Card 2: Streamlit containers styled as matching cards (same fixed height) */
    .st-key-card1_box, .st-key-card2_box {
        background: #0B1321;
        border: 1px solid #17253B;
        border-radius: 16px;
        padding: 18px 22px 14px 22px !important;
        height: 400px !important;
        min-height: 400px !important;
        box-sizing: border-box !important;
        box-shadow: 0 4px 20px rgba(0, 0, 0, 0.4);
        gap: 0.6rem;
    }
    .st-key-card1_box .dual-card-title { gap: 6px; }
    .card1-info { margin-left: 4px; font-size: 14px; text-transform: none; font-weight: 400; }
    .card1-info .custom-tooltip-box { left: 0; right: auto; }
    .card1-info .custom-tooltip-box::after { left: 8px; right: auto; }
    .st-key-card1_gran_sel div[data-baseweb="select"] > div {
        background-color: #08101E !important;
        border: 1px solid #1E2E4A !important;
        border-radius: 6px !important;
        min-height: 32px !important;
        font-size: 12px !important;
        font-weight: 600 !important;
    }
    .card1-gran-badge {
        display: flex; align-items: center; height: 32px; box-sizing: border-box;
        background: #08101E; border: 1px solid #1E2E4A; border-radius: 6px;
        padding: 0 10px; font-size: 12px; font-weight: 600; color: #94A3B8; white-space: nowrap;
    }
    /* Header row of card 1: kill markdown margins so title, dropdown/badge and button share one centre line */
    .st-key-card1_head { min-height: 34px; align-items: center !important; }
    .st-key-card1_head [data-testid="stMarkdownContainer"] p,
    .st-key-card1_head [data-testid="stMarkdownContainer"] > div { margin: 0 !important; }
    /* Streamlit gives markdown a -1rem bottom margin; inside a centred flex row that shifts text 8px down */
    .st-key-card1_head [data-testid="stMarkdown"],
    .st-key-card1_head [data-testid="stMarkdown"] > div,
    .st-key-card1_head [data-testid="stMarkdownContainer"] { margin-bottom: 0 !important; }
    .st-key-card1_head [data-testid="stElementContainer"] {
        margin: 0 !important; align-self: center !important; display: flex; align-items: center;
    }
    .st-key-btn_c1_fs, .st-key-btn_c1_fs > div, .st-key-btn_c1_fs [data-testid="stTooltipHoverTarget"] {
        display: flex !important; align-items: center !important; margin: 0 !important;
    }
    .st-key-btn_c1_fs button { margin: 0 !important; }
    .st-key-card1_head .dual-card-title { line-height: 32px; }
    .st-key-card1_head .stSelectbox div[data-baseweb="select"] > div { min-height: 32px !important; height: 32px; }
    .st-key-btn_c1_fs button { height: 32px !important; width: 34px; }
    .card2-trend-label { font-size: 11px; color: #64748B; font-weight: 600; text-transform: uppercase; letter-spacing: 0.05em; margin: 4px 0 4px 0; }
    .card2-spark { height: 110px; border-radius: 6px; overflow: visible; }
    .st-key-btn_c1_fs button {
        background-color: #08101E !important;
        border: 1px solid #1E2E4A !important;
        color: #94A3B8 !important;
        border-radius: 6px !important;
        min-height: 32px !important;
        padding: 0 8px !important;
        transition: all 0.15s ease !important;
    }
    .st-key-btn_c1_fs button:hover {
        color: #38BDF8 !important;
        border-color: #38BDF8 !important;
        background: rgba(56, 189, 248, 0.15) !important;
    }
    .card1-spark { height: 230px; min-height: 230px; max-height: 230px; overflow: visible !important; }

    /* Instant hover tooltips for sparklines (HTML overlay; no browser tooltip delay) */
    .spk-wrap { position: relative; width: 100%; height: 100%; }
    .spk-col { position: absolute; top: 0; bottom: 0; cursor: crosshair; z-index: 2; }
    .spk-col .spk-dot, .spk-col .spk-tip { display: none; }
    .spk-col:hover::before {
        content: ''; position: absolute; left: 50%; top: 0; bottom: 0;
        border-left: 1px dashed rgba(148, 163, 184, 0.45);
    }
    .spk-col:hover .spk-dot {
        display: block; position: absolute; left: 50%; width: 10px; height: 10px; margin: -5px 0 0 -5px;
        border-radius: 50%; background: #FFFFFF; border: 2px solid #A5B4FC; box-sizing: border-box;
    }
    .spk-col:hover .spk-tip {
        display: block; position: absolute; left: 50%; transform: translate(-50%, calc(-100% - 10px));
        background: #0F172A; border: 1px solid #38BDF8; border-radius: 6px; padding: 5px 9px;
        font-size: 11px; color: #94A3B8; white-space: nowrap; z-index: 50; pointer-events: none;
        box-shadow: 0 6px 18px rgba(0, 0, 0, 0.55);
    }
    .spk-col .spk-tip b { display: block; color: #F1F5F9; font-size: 13px; font-weight: 700; }
    .spk-col.spk-l:hover .spk-tip { transform: translate(-12%, calc(-100% - 10px)); }
    .spk-col.spk-r:hover .spk-tip { transform: translate(-88%, calc(-100% - 10px)); }
    .card1-axis {
        display: flex; justify-content: space-between; gap: 8px;
        font-size: 11px; color: #64748B; font-family: monospace; margin-top: 4px;
    }
    .card2-inner { display: flex; flex-direction: column; height: 360px; }

    /* Smooth refresh: Streamlit fades "stale" elements to 33% while a rerun is in progress and snaps them
       back afterwards (the flash every live refresh). Replace with a gentle dim that only kicks in for slow
       refreshes, and ease back to full opacity. */
    [data-testid="stElementContainer"] { transition: opacity 0.35s ease !important; }
    [data-testid="stElementContainer"][data-stale="true"] {
        opacity: 0.85 !important;
        transition: opacity 0.4s ease 0.8s !important;
    }
    /* New / changed values fade in softly instead of popping */
    @keyframes softFadeIn { from { opacity: 0.35; } to { opacity: 1; } }
    .dual-metric-pair, .spk-wrap, .card2-inner, .kpi-card, .hero-card, .card1-axis {
        animation: softFadeIn 0.45s ease-out;
    }
    @media (prefers-reduced-motion: reduce) {
        .dual-metric-pair, .spk-wrap, .card2-inner, .kpi-card, .hero-card, .card1-axis { animation: none; }
        [data-testid="stElementContainer"], [data-testid="stElementContainer"][data-stale="true"] { transition: none !important; }
    }

    /* Keep Streamlit's icon font (the global Inter rule otherwise turns icons into text like "expand_more") */
    [data-testid="stIconMaterial"], span[class*="material-symbols"] {
        font-family: 'Material Symbols Rounded' !important;
    }

    /* Production date + time popover (top filter bar), label + button aligned with neighbouring selectboxes */
    .st-key-cons_range_box { gap: 0 !important; }
    .st-key-cons_range_box [data-testid="stElementContainer"] { margin: 0 !important; }
    .range-pop-label { font-size: 14px; color: #FAFAFA; height: 1.5rem; line-height: 1.5rem; margin: 0 0 0.25rem 0; }
    .st-key-cons_range_box [data-testid="stMarkdownContainer"] { margin-bottom: 0 !important; }
    .st-key-cons_range_box [data-testid="stPopover"],
    .st-key-cons_range_box [data-testid="stPopover"] > button,
    .st-key-cons_range_box [data-testid="stPopover"] > div > button {
        width: 100% !important; min-width: 0 !important;
    }
    .st-key-cons_range_box [data-testid="stPopover"] button {
        min-height: 40px; justify-content: space-between;
        background: #0B0F14 !important; border-color: #26303B !important; border-radius: 8px !important;
    }
    .st-key-cons_range_box [data-testid="stPopover"] button p { font-size: 14px !important; white-space: nowrap !important; }
    @media (max-width: 640px) {
        .st-key-card1_box, .st-key-card2_box { height: auto !important; min-height: 0 !important; }
        .card2-inner { height: auto; }
    }
    .stat-extremes-row {
        display: flex;
        gap: 12px;
        margin-top: 14px;
    }
    .stat-subcard {
        flex: 1;
        background: #08101E;
        border: 1px solid #14243D;
        border-radius: 12px;
        padding: 14px 12px;
        text-align: center;
    }
    .stat-subcard-title {
        font-size: 13px;
        font-weight: 600;
        color: #F8FAFC;
        margin-bottom: 8px;
        padding-bottom: 4px;
        border-bottom: 1px solid #1E293B;
    }
    .stat-val-row {
        font-size: 15px;
        font-weight: 700;
        display: flex;
        align-items: center;
        justify-content: center;
        gap: 5px;
        margin-top: 6px;
    }
    .stat-val-max { color: #10B981; }
    .stat-val-min { color: #F43F5E; }
    .stat-time-caption {
        font-size: 11px;
        color: #64748B;
        margin-top: 6px;
        font-family: monospace;
    }
    .dual-card-footer-pill {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        background: #061122;
        border: 1px solid #172B4D;
        border-radius: 6px;
        padding: 4px 10px;
        font-size: 11px;
        color: #94A3B8;
        margin-top: 14px;
        width: fit-content;
    }
    </style>
    """, unsafe_allow_html=True)
    # ==============================================================================
    # --- 5. Sidebar Navigation & Mode Execution ---
    # ==============================================================================
    st.sidebar.markdown('<div class="brand">Energy Dashboard</div>', unsafe_allow_html=True)
    selected_page = st.sidebar.radio(
        "Navigation",
        ["Consumption", "SLD", "Control Panel"],
        index=0,
        key="main_navigation",
        label_visibility="collapsed",
    )

    # Render Control Panel page if selected
    if selected_page == "Control Panel":
        render_control_panel_page()
        st.stop()

    # Render SLD page if selected (auto-refreshes every 30s)
    if selected_page == "SLD":
        render_download_report_sidebar()

        @st.fragment(run_every="30s")
        def _render_sld_live():
            render_integrated_sld()

        _render_sld_live()
        st.stop()


    # ------------------------------------------------------------------------------
    # PAGE: CONSUMPTION & TELEMETRY
    # ------------------------------------------------------------------------------
    st.title("Consumption")
    st.caption("Operational day 07:00 to 07:00 IST  ·  Shifts: 07-15, 15-23, 23-07")

    # Report download UI in sidebar
    render_download_report_sidebar()

    if not INFLUX_TOKEN or "<YOUR_" in str(INFLUX_TOKEN):
        st.error("No InfluxDB token found. Please set `INFLUX_TOKEN` at the top of `energy_dashboard3.py`.")
        st.stop()

    # ------------------------------------------------------------------------------
    # TOP SEARCH & SELECTION BAR (In-Page)
    # ------------------------------------------------------------------------------
    now_ist = datetime.now(IST)
    default_p_date = (now_ist - timedelta(days=1)).date() if now_ist.hour < 7 else now_ist.date()

    if "cons_date" not in st.session_state:
        st.session_state["cons_date"] = default_p_date

    col_mode, col_sel1, col_sel2, col_date = st.columns([1.5, 2.0, 2.0, 2.3])

    with col_mode:
        selection_mode = st.radio(
            "Search & Selection Mode",
            ["By Equipment", "By Energy Meter"],
            index=0,
            horizontal=True,
            key="cons_selection_mode"
        )

    if selection_mode == "By Equipment":
        with col_sel1:
            group_options = list(GROUPS.keys())
            selected_equipment = st.selectbox("Select Equipment", group_options, index=0, key="cons_equipment_select")
            base_meters = GROUPS[selected_equipment]
        with col_sel2:
            feeder_options = ["All Feeders / Meters"] + list(base_meters.keys())
            selected_feeder = st.selectbox("Specific Feeder / Meter", feeder_options, index=0, key="cons_feeder_select")
            if selected_feeder == "All Feeders / Meters":
                target_machines = base_meters
            else:
                target_machines = {selected_feeder: base_meters[selected_feeder]}
    else:
        with col_sel1:
            selected_meter_machine = st.selectbox(
                "Search / Select Energy Meter",
                options=ALL_ENERGY_METERS,
                index=None,
                placeholder="Select Energy Meter...",
                format_func=_format_meter_label,
                help=f"Search through all {len(ALL_ENERGY_METERS)} energy meters (e.g. 'em 331' or 'mixer')",
                key="cons_meter_select"
            )
            selected_equipment = selected_meter_machine
            base_meters = {selected_meter_machine: selected_meter_machine} if selected_meter_machine else {}
        with col_sel2:
            st.write("")

    def _production_dt(prod_date: date, t: time) -> datetime:
        """Maps a clock time onto its production day (07:00 -> 07:00 next morning)."""
        d = prod_date if t >= time(7, 0) else prod_date + timedelta(days=1)
        return datetime.combine(d, t, tzinfo=IST)


    def _reset_cons_window():
        """'Reset to current day' callback: drop any chosen dates / times / card-1 granularity and
        go back to the current production day 07:00 -> 07:00.

        The widget values are WRITTEN (not deleted): Streamlit only pushes a new value into a widget that
        is already shown in the browser when it is written via session_state, so writing is what makes the
        date/time inputs inside the dropdown update too. Runs before the rerun, where writes are allowed."""
        now_p = datetime.now(IST)
        cur_day = (now_p - timedelta(days=1)).date() if now_p.hour < 7 else now_p.date()
        st.session_state["cons_date_range"] = (cur_day, cur_day)
        st.session_state["cons_date_from_picker"] = cur_day
        st.session_state["cons_date_to_picker"] = cur_day
        st.session_state.pop("card1_gran_sel", None)


    def _window_from(dates):
        """(start_date, end_date, window_start_dt, window_end_dt) for inclusive production dates (07:00 -> next day 07:00)."""
        if isinstance(dates, (tuple, list)):
            dates = [d for d in dates if d is not None]
            s_d = dates[0] if dates else default_p_date
            e_d = dates[1] if len(dates) > 1 else s_d
        else:
            s_d = e_d = dates or default_p_date
        if s_d > e_d:
            s_d, e_d = e_d, s_d
        w_s = datetime.combine(s_d, time(7, 0), tzinfo=IST)
        w_e = datetime.combine(e_d + timedelta(days=1), time(7, 0), tzinfo=IST)
        return s_d, e_d, w_s, w_e


    with col_date:
        _saved_s, _saved_e = st.session_state.get("cons_date_range", (default_p_date, default_p_date))
        _lbl_s = st.session_state.get("cons_date_from_picker", _saved_s)
        _lbl_e = st.session_state.get("cons_date_to_picker", _saved_e)
        _ls, _le, _, _ = _window_from((_lbl_s, _lbl_e))
        range_btn_label = f"📅 {_ls.strftime('%d %b %Y')}" if _ls == _le else f"📅 {_ls.strftime('%d %b')} → {_le.strftime('%d %b %Y')}"

        with st.container(key="cons_range_box"):
            st.markdown('<div class="range-pop-label">Production Date</div>', unsafe_allow_html=True)
            with st.popover(range_btn_label, use_container_width=True):
                st.session_state.setdefault("cons_date_from_picker", _saved_s)
                st.session_state.setdefault("cons_date_to_picker", _saved_e)
                d_col_from, d_col_to = st.columns(2)
                with d_col_from:
                    date_from_sel = st.date_input(
                        "From date",
                        max_value=default_p_date,
                        key="cons_date_from_picker",
                        help="Start production date (begins at 07:00 AM IST).",
                    )
                with d_col_to:
                    date_to_sel = st.date_input(
                        "To date",
                        max_value=default_p_date,
                        key="cons_date_to_picker",
                        help="End production date (runs through 07:00 AM next morning).",
                    )
                st.caption("Each selected date runs 07:00 AM → 07:00 AM next morning.")
                st.button(
                    "Reset to current day", key="cons_time_reset", use_container_width=True,
                    on_click=_reset_cons_window,
                    help="Returns to today's production day (07:00 AM → 07:00 AM).",
                )

        start_date_sel, end_date_sel, range_start_dt, range_end_dt = _window_from((date_from_sel, date_to_sel))
        st.session_state["cons_date_range"] = (start_date_sel, end_date_sel)
        selected_date = start_date_sel

    if selection_mode == "By Energy Meter" and not selected_meter_machine:
        st.info("👆 Please select an Energy Meter from the dropdown above to view consumption.")
        st.stop()

    if selection_mode == "By Energy Meter":
        target_machines = {selected_meter_machine: selected_meter_machine}

    # ------------------------------------------------------------------------------
    # CONSUMPTION PRODUCTION DATE STATE & WINDOW CALCULATION
    # ------------------------------------------------------------------------------
    day_start = range_start_dt
    day_end = range_end_dt

    start_utc = range_start_dt.astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
    stop_utc = range_end_dt.astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")

    window_hours = (range_end_dt - range_start_dt).total_seconds() / 3600.0
    is_full_days = True
    if is_full_days:
        period_word = "Full day" if start_date_sel == end_date_sel else "Full Period"
    else:
        period_word = "Selected Window"

    is_live_today = (range_start_dt <= now_ist < range_end_dt)

    def _card1_buckets(gran, win_start: datetime, win_end: datetime, now: datetime):
        """
        Returns [(label, bucket_start, bucket_end), ...] for the card 1 trend, clipped to the
        selected window. Buckets that have not started yet (live view) are skipped.
        """
        buckets = []
        if gran in ("30-min", "Hourly"):
            step = timedelta(minutes=30) if gran == "30-min" else timedelta(hours=1)
            t = win_start
            while t < win_end and t < now:
                b_end = min(t + step, win_end)
                buckets.append((f"{t.strftime('%H:%M')} – {b_end.strftime('%H:%M')}", t, b_end))
                t += step
            return buckets

        first_day = (win_start - timedelta(hours=7)).date()
        last_day = (win_end - timedelta(hours=7, microseconds=1)).date()
        n_days = (last_day - first_day).days + 1
        multi = n_days > 1
        for i in range(n_days):
            d = first_day + timedelta(days=i)
            d07 = datetime.combine(d, time(7, 0), tzinfo=IST)
            if gran == "Day":
                defs = [(d.strftime("%b %d"), d07, d07 + timedelta(days=1))]
            else:
                pre = f"{d.strftime('%b %d')} " if multi else ""
                defs = [
                    (f"{pre}Shift 1", d07, d07 + timedelta(hours=8)),
                    (f"{pre}Shift 2", d07 + timedelta(hours=8), d07 + timedelta(hours=16)),
                    (f"{pre}Shift 3", d07 + timedelta(hours=16), d07 + timedelta(days=1)),
                ]
            for lbl, s, e in defs:
                s_c, e_c = max(s, win_start), min(e, win_end)
                if s_c < e_c and s_c < now:
                    buckets.append((lbl, s_c, e_c))
        return buckets


    def _bucket_consumption(df_wh: pd.DataFrame, machine_ids, buckets, max_gap_hours: float = 2.0):
        """
        kWh per bucket, summed over machines. Uses the meter reading at each bucket boundary
        (last reading at or before the boundary). If there is a >max_gap_hours outage before a
        bucket starts, uses the first reading inside that bucket instead of dumping multi-day
        unrecorded consumption into a single bucket.
        """
        totals = [0.0] * len(buckets)
        if df_wh.empty or not buckets:
            return totals
        max_gap_ns = int(max_gap_hours * 3600 * 1_000_000_000)
        for m in machine_ids:
            g = df_wh[df_wh["machine"] == m].sort_values("_time")
            if len(g) < 2:
                continue
            ts = np.array([t.value for t in g["_time"]], dtype="int64")
            vals = g["_value"].astype(float).to_numpy()

            for k, (_, s, e) in enumerate(buckets):
                s_ns = pd.Timestamp(s).value
                e_ns = pd.Timestamp(e).value
                idx_e = int(np.searchsorted(ts, e_ns, side="right")) - 1
                if idx_e < 0:
                    continue
                idx_s = int(np.searchsorted(ts, s_ns, side="right")) - 1

                # Check if the bucket has no points at all (entirely inside a gap)
                idx_first_in = int(np.searchsorted(ts, s_ns, side="left"))
                has_points_in_bucket = idx_first_in <= idx_e

                if idx_s < 0 or (s_ns - ts[idx_s]) > max_gap_ns:
                    # Gap > max_gap_hours before bucket start: measure only within [s, e]
                    if not has_points_in_bucket or idx_first_in >= idx_e:
                        continue
                    start_val = vals[idx_first_in]
                else:
                    start_val = vals[idx_s]

                totals[k] += max(0.0, (vals[idx_e] - start_val) / 1000.0)
        return [round(v, 2) for v in totals]


    def _total_power_series(watts_df: pd.DataFrame, grain: str = "1m") -> pd.Series:
        """
        Total active power (kW) across meters on a common time grid (1 / 5 / 15 min).
        Each meter: mean per grid step, carried forward up to 5 min; a step counts only when every meter has a value.
        """
        if watts_df is None or watts_df.empty:
            return pd.Series(dtype=float)
        step_min = int(grain.rstrip("m"))
        grid = (
            watts_df.pivot_table(index="_time", columns="machine", values="_value", aggfunc="mean")
            .sort_index().resample(f"{step_min}min").mean().ffill(limit=max(1, 5 // step_min))
        )
        return grid.sum(axis=1, min_count=grid.shape[1]).div(1000.0).dropna()


    def _sparkline_svg(series: dict, w_svg=460, h_svg=150, unit="kWh", grad_id="sparkFill30",
                       line_color="#A5B4FC", fill_top="#818CF8", fill_bottom="#312E81") -> str:
        """Area sparkline with straight segments and hover tooltips for each point."""
        if not series:
            return ""
        labels = list(series.keys())
        s_vals = [float(v) for v in series.values()]
        min_s, max_s = min(s_vals), max(s_vals)
        if max_s > min_s:
            span = max_s - min_s
            y_top, y_bot = max_s + 0.20 * span, max(0.0, min_s - 0.10 * span)
        else:
            y_top, y_bot = (max_s * 1.25 if max_s > 0 else 1.0), 0.0
        rng = (y_top - y_bot) or 1.0

        n_pts = len(s_vals)
        pad_top, pad_bottom, pad_x = 16, 12, 10
        usable_h = h_svg - pad_top - pad_bottom
        usable_w = w_svg - 2 * pad_x

        # Hover uses an HTML overlay (CSS :hover shows instantly). SVG <title> tooltips are avoided:
        # browsers delay those by ~1 s.
        pts, circles, overlay = [], [], []
        col_w = 100.0 / n_pts
        for idx, (lbl, v) in enumerate(zip(labels, s_vals)):
            x_p = round(pad_x + (idx / (n_pts - 1)) * usable_w, 1) if n_pts > 1 else round(w_svg / 2, 1)
            ratio = max(0.0, min(1.0, (v - y_bot) / rng))
            y_p = round(pad_top + (1.0 - ratio) * usable_h, 1)
            pts.append((x_p, y_p))
            show_dot = (n_pts <= 50) or idx in (0, n_pts - 1)
            if show_dot:
                circles.append(f'<circle cx="{x_p}" cy="{y_p}" r="2.8" fill="{line_color}" />')
            x_pct, y_pct = x_p / w_svg * 100.0, y_p / h_svg * 100.0
            edge = " spk-l" if idx < n_pts * 0.15 else (" spk-r" if idx > n_pts * 0.85 else "")
            overlay.append(
                f'<div class="spk-col{edge}" style="left:{x_pct - col_w / 2:.2f}%;width:{col_w:.2f}%">'
                f'<span class="spk-dot" style="top:{y_pct:.1f}%;border-color:{line_color}"></span>'
                f'<span class="spk-tip" style="top:{y_pct:.1f}%">{lbl}<b>{v:,.2f} {unit}</b></span></div>'
            )

        pts_str = " ".join(f"{x},{y}" for x, y in pts)
        area = (
            f'<polygon points="{pts[0][0]},{h_svg} {pts_str} {pts[-1][0]},{h_svg}" fill="url(#{grad_id})" />'
            if n_pts > 1 else ""
        )
        line = (
            f'<path d="M {" L ".join(f"{x},{y}" for x, y in pts)}" fill="none" stroke="{line_color}" '
            f'stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" />'
            if n_pts > 1 else ""
        )
        return (
            f'<div class="spk-wrap">'
            f'<svg width="100%" height="100%" viewBox="0 0 {w_svg} {h_svg}" preserveAspectRatio="none" style="display:block;">'
            f'<defs><linearGradient id="{grad_id}" x1="0" y1="0" x2="0" y2="1">'
            f'<stop offset="0%" stop-color="{fill_top}" stop-opacity="0.55"/>'
            f'<stop offset="100%" stop-color="{fill_bottom}" stop-opacity="0.05"/>'
            f'</linearGradient></defs>'
            f'{area}{line}{"".join(circles)}</svg>'
            f'{"".join(overlay)}</div>'
        )


    @st.dialog("Enlarged Energy Trend", width="large")
    def render_enlarged_sparkline_dialog(series_dict, eq_name, gran_name, range_str):
        st.markdown(f"#### ⚡ {eq_name} — {gran_name}-wise Energy Consumption")
        st.caption(f"Window: {range_str} (IST)  ·  Production day runs 07:00 → 07:00")
        if series_dict:
            x_vals = list(series_dict.keys())
            y_vals = list(series_dict.values())
            fig_enlarged = go.Figure()
            fig_enlarged.add_trace(go.Scatter(
                x=x_vals,
                y=y_vals,
                mode="lines+markers",
                line=dict(color="#818CF8", width=2.8),
                marker=dict(size=7, color="#A5B4FC", line=dict(width=1.5, color="#312E81")),
                fill="tozeroy",
                fillcolor="rgba(129, 140, 248, 0.22)",
                hovertemplate="%{x}<br><b>%{y:,.2f} kWh</b><extra></extra>"
            ))
            fig_enlarged.update_layout(
                height=420,
                margin=dict(l=45, r=20, t=25, b=50),
                plot_bgcolor="#0B1321",
                paper_bgcolor="#0B1321",
                showlegend=False,
                xaxis=dict(
                    showgrid=True,
                    gridcolor="rgba(255, 255, 255, 0.08)",
                    color="#8E9BAE",
                    tickangle=-30 if len(x_vals) > 6 else 0,
                    tickfont=dict(size=11, color="#8E9BAE")
                ),
                yaxis=dict(
                    title=dict(text="Energy (kWh)", font=dict(color="#8E9BAE", size=12)),
                    showgrid=True,
                    gridcolor="rgba(255, 255, 255, 0.08)",
                    color="#8E9BAE",
                    tickfont=dict(size=11, color="#8E9BAE")
                ),
                hovermode="x unified"
            )
            st.plotly_chart(fig_enlarged, use_container_width=True)
        else:
            st.info("No series data available to display.")


    @st.fragment(run_every="5s" if is_live_today else None)
    def render_consumption_live_section():
        # Fetch from 30 min before the window so the meter reading AT the window start (e.g. exactly 07:00)
        # is included. df_full is used for energy boundary readings; df is clipped to the window.
        # Power detail scales with the window (1 / 5 / 15 min) to keep long ranges fast.
        pad_start_utc = (range_start_dt - timedelta(minutes=30)).astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
        power_grain = "1m" if window_hours <= 24 else ("5m" if window_hours <= 24 * 7 else "15m")
        refresh_slot = int(datetime.now().timestamp() // 20) if is_live_today else 0
        df_full, fetch_err = fetch_consumption_data(
            tuple(target_machines.values()), pad_start_utc, stop_utc, power_grain, refresh_slot
        )
        if fetch_err:
            st.error(fetch_err)
        df = df_full[df_full["_time"] >= range_start_dt].copy() if not df_full.empty else df_full

        if not is_full_days:
            range_label_str = f"{range_start_dt.strftime('%d %b %Y %H:%M')} – {range_end_dt.strftime('%d %b %Y %H:%M')}"
        elif start_date_sel == end_date_sel:
            range_label_str = start_date_sel.strftime("%d %b %Y")
        else:
            range_label_str = f"{start_date_sel.strftime('%d %b %Y')} – {end_date_sel.strftime('%d %b %Y')}"

        if df.empty:
            st.warning(f"No records found for **{selected_equipment}** in date range **{range_label_str}**.")
            return

        live_badge = ""
        if is_live_today:
            now_time_str = datetime.now(IST).strftime("%H:%M:%S")
            live_badge = (
                f' <span style="font-size:11px; padding:3px 9px; border-radius:12px; '
                f'background:rgba(16,185,129,0.15); color:#34D399; border:1px solid rgba(16,185,129,0.3); '
                f'font-weight:600; display:inline-flex; align-items:center; gap:5px; margin-left:10px; vertical-align:middle;">'
                f'<span style="width:6px; height:6px; border-radius:50%; background:#10B981; box-shadow:0 0 6px #10b981;"></span>'
                f'LIVE · {now_time_str} IST</span>'
            )

        st.markdown(f'<div style="font-size:1.35rem; font-weight:700; margin:16px 0 16px 0; color:#F1F5F9;">{selected_equipment} — {range_label_str}{live_badge}</div>', unsafe_allow_html=True)

        df_day, tot_day, df_s1, tot_s1, df_s2, tot_s2, df_s3, tot_s3, df_matrix = calculate_day_and_shifts(
            df_full, target_machines, start_date_sel, end_date_sel,
            win_start=range_start_dt, win_end=range_end_dt,
        )

        # ----------------------------------------------------------------------
        # DUAL ANALYTIC SUMMARY CARDS
        # Card 1: Total Value (Wh_Received -> kWh) & Live Value (Watts_Total -> kW) + Unaggregated Sparkline
        # Card 2: Average, Max, Min of Active Power (Watts_Total -> kW)
        # ----------------------------------------------------------------------
        watts_df = df[df["tag_name"] == "Watts_Total"].copy() if (not df.empty and "tag_name" in df.columns) else pd.DataFrame()

        live_load_kw = 0.0
        avg_stat_val, max_val, min_val = 0.0, 0.0, 0.0
        max_time_str, min_time_str = "—", "—"

        # Meters report at different instants, so power is summed on a common 1-minute grid
        # (each meter's 1-min mean, carried forward up to 5 min). Summing by exact timestamp
        # would add only one meter at a time.
        watts_series = _total_power_series(watts_df, power_grain)
        if not watts_df.empty:
            live_load_kw = float(
                watts_df.sort_values("_time").groupby("machine")["_value"].last().sum() / 1000.0
            )
            if not watts_series.empty:
                avg_stat_val = float(watts_series.mean())
                max_val = float(watts_series.max())
                min_val = float(watts_series.min())
                max_time_str = watts_series.idxmax().strftime("%b %d, %Y %H:%M")
                min_time_str = watts_series.idxmin().strftime("%b %d, %Y %H:%M")

        # ----------------------------------------------------------------------
        # CARD 1 GRAPH RESOLUTION (driven by the selected date + time window)
        #   window < 24 h  -> 30-minute consumption points
        #   window = 24 h  -> hourly consumption points
        #   window > 24 h  -> user chooses Shift-wise or Day-wise (dropdown inside card)
        # ----------------------------------------------------------------------
        # Energy uses df_full (includes the reading just before the window start)
        df_wh = df_full[df_full["tag_name"] == "Wh_Received"] if (not df_full.empty and "tag_name" in df_full.columns) else pd.DataFrame()
        now_live = datetime.now(IST)
        live_lbl = "Live Value" if is_live_today else "Last Value"

        # Card 2 power trend: total kW downsampled to ~60 points across the window
        power_trend = {}
        if not watts_series.empty:
            step_min = max(1, int(round(window_hours * 60 / 60)))
            pw = watts_series.resample(f"{step_min}min").mean().dropna()
            power_trend = {t.strftime("%d %b %H:%M"): round(float(v), 1) for t, v in pw.items()}
        svg_power = _sparkline_svg(
            power_trend, w_svg=460, h_svg=110, unit="kW", grad_id="powerFill",
            line_color="#38BDF8", fill_top="#38BDF8", fill_bottom="#0C4A6E",
        ) if len(power_trend) >= 2 else ""
        multi_day_window = window_hours > 24.0 + 1e-9
        if window_hours < 24.0 - 1e-9:
            auto_gran = "30-min"
        elif not multi_day_window:
            auto_gran = "Hourly"
        else:
            auto_gran = None

        card1_label = "Total Value" if not multi_day_window else "Cumulative Range Total"
        card1_tooltip_html = (
            f'<div class="custom-tooltip-box">'
            f'<div class="ct-header">⚡ Energy & Power Telemetry</div>'
            f'<div class="ct-tag-badge">Wh_Received · Watts_Total</div>'
            f'<div class="ct-item"><b>Total Value:</b> Energy consumed (kWh) for {range_label_str}.</div>'
            f'<div class="ct-item"><b>Live Value:</b> Latest active load (kW) from <code>Watts_Total</code>.</div>'
            f'<div class="ct-item"><b>Trend:</b> under 24 h → every 30 min · exactly 24 h → hourly · '
            f'more than 24 h → shift-wise or day-wise (choose from the dropdown).</div>'
            f'</div>'
        )

        card2_tooltip_html = (
            f'<div class="custom-tooltip-box">'
            f'<div class="ct-header">📈 Active Power Analytics</div>'
            f'<div class="ct-tag-badge">Watts_Total (kW)</div>'
            f'<div class="ct-item"><b>Average Value:</b> Mean total active power (kW) across {range_label_str}.</div>'
            f'<div class="ct-item"><b>Trend:</b> total kW of all selected meters, aligned on a {power_grain[:-1]}-minute grid '
            f'(1 min up to 1 day, 5 min up to 7 days, 15 min beyond).</div>'
            f'<div class="ct-item"><b>Max / Min:</b> highest / lowest {power_grain[:-1]}-minute average total load, with timestamp.</div>'
            f'</div>'
        )
        card2_inner_html = (
            f'<div class="card2-inner">'
            f'<div class="dual-card-header" style="margin-bottom:8px;">'
            f'<div class="dual-card-title">{selected_equipment}</div>'
            f'<div class="dual-card-icons">'
            f'<span class="dual-card-info-btn">ⓘ{card2_tooltip_html}</span>'
            f'</div>'
            f'</div>'
            f'<div style="text-align: center; margin: 0 0 6px 0;">'
            f'<div style="font-size: 13px; color: #94A3B8; font-weight: 500; margin-bottom: 2px;">Average value</div>'
            f'<div style="font-size: 30px; font-weight: 700; color: #38BDF8; letter-spacing: -0.02em;">'
            f'{avg_stat_val:,.2f}<span class="dual-metric-unit" style="color:#7DD3FC; font-size:15px;"> kW</span>'
            f'</div>'
            f'</div>'
            f'<div class="card2-trend-label">Active power trend (kW)</div>'
            f'<div class="card2-spark">{svg_power}</div>'
            f'<div class="stat-extremes-row" style="margin-top: auto; margin-bottom: 4px;">'
            f'<div class="stat-subcard">'
            f'<div class="stat-subcard-title">Max</div>'
            f'<div class="stat-val-row stat-val-max">▲ {max_val:,.2f} kW</div>'
            f'<div class="stat-time-caption">{max_time_str}</div>'
            f'</div>'
            f'<div class="stat-subcard">'
            f'<div class="stat-subcard-title">Min</div>'
            f'<div class="stat-val-row stat-val-min">▼ {min_val:,.2f} kW</div>'
            f'<div class="stat-time-caption">{min_time_str}</div>'
            f'</div>'
            f'</div>'
            f'</div>'
        )

        col_c1, col_c2 = st.columns(2)
        with col_c1:
            with st.container(key="card1_box"):
                # Header row inside the card: one flex row, all items centred on the same line
                with st.container(key="card1_head", horizontal=True, vertical_alignment="center", gap="small"):
                    st.markdown(
                        f'<div class="dual-card-title">{selected_equipment}'
                        f'<span class="dual-card-info-btn card1-info">ⓘ{card1_tooltip_html}</span></div>',
                        unsafe_allow_html=True,
                    )
                    if multi_day_window:
                        active_gran = st.selectbox(
                            "Granularity", ["Shift", "Day"], index=0,
                            label_visibility="collapsed", key="card1_gran_sel",
                        )
                    else:
                        active_gran = auto_gran
                        badge_txt = "Every 30 min" if auto_gran == "30-min" else "Hourly"
                        st.markdown(f'<div class="card1-gran-badge">{badge_txt}</div>', unsafe_allow_html=True)
                    fs_clicked = st.button("⛶", key="btn_c1_fs", help="Full screen view")

                buckets = _card1_buckets(active_gran, range_start_dt, range_end_dt, now_live)
                bucket_vals = _bucket_consumption(df_wh, list(target_machines.values()), buckets)
                daily_series = {lbl: v for (lbl, _, _), v in zip(buckets, bucket_vals)}
                svg_daily_sparkline = _sparkline_svg(daily_series)

                if buckets:
                    axis_html = (
                        f'<div class="card1-axis"><span>{buckets[0][1].strftime("%d %b %H:%M")}</span>'
                        f'<span>{len(buckets)} points</span>'
                        f'<span>{buckets[-1][2].strftime("%d %b %H:%M")}</span></div>'
                    )
                else:
                    axis_html = '<div class="card1-axis"><span>No consumption data in this window yet</span></div>'

                st.markdown(
                    f'<div class="dual-metric-pair">'
                    f'<div class="dual-metric-col">'
                    f'<div class="dual-metric-label">{card1_label}</div>'
                    f'<div class="dual-metric-val">{tot_day:,.2f}<span class="dual-metric-unit">kWh</span></div>'
                    f'</div>'
                    f'<div class="dual-metric-col">'
                    f'<div class="dual-metric-label">{live_lbl}</div>'
                    f'<div class="dual-metric-val">{live_load_kw:,.2f}<span class="dual-metric-unit">kW</span></div>'
                    f'</div>'
                    f'</div>'
                    f'<div class="dual-spark-container card1-spark">{svg_daily_sparkline}</div>'
                    f'{axis_html}',
                    unsafe_allow_html=True,
                )
        with col_c2:
            with st.container(key="card2_box"):
                st.markdown(card2_inner_html, unsafe_allow_html=True)

        if fs_clicked:
            gran_title = {"30-min": "30-minute", "Hourly": "Hour", "Shift": "Shift", "Day": "Day"}.get(active_gran, active_gran)
            render_enlarged_sparkline_dialog(daily_series, selected_equipment, gran_title, range_label_str)

        st.write("")

        show_spc = (selection_mode == "By Equipment")
        prod_machine_name = PRODUCTION_MACHINE_NAMES.get(selected_equipment) if show_spc else None
        spc_value, spc_msg, prod_total = None, None, None
        spc_ct_value = None

        if show_spc:
            if prod_machine_name:
                counts, err = fetch_daily_production_counts(prod_machine_name, start_date_sel, end_date_sel, start_dt=range_start_dt, end_dt=range_end_dt)
                if counts:
                    prod_total = sum(counts.values())
                    spc_value = (tot_day / prod_total) if (prod_total and prod_total > 0) else None
                else:
                    spc_msg = err or f"No MES production records found for machine {prod_machine_name} in {range_label_str}."

            # Cured Tyre Count & SPC on CT from SMARTMESBTP.dbo.curingpcr (Cached for 1 hour)
            start_ct_str = range_start_dt.strftime("%Y-%m-%d %H:%M:%S")
            end_ct_str = range_end_dt.strftime("%Y-%m-%d %H:%M:%S")
            cured_count, ct_err = fetch_curing_tyre_count(start_ct_str, end_ct_str)
            spc_ct_value = (tot_day / cured_count) if (cured_count and cured_count > 0) else None

        shift_vals = [
            ("Shift 1", "07:00 to 15:00", tot_s1),
            ("Shift 2", "15:00 to 23:00", tot_s2),
            ("Shift 3", "23:00 to 07:00", tot_s3),
        ]
        top_shift = max(v for _, _, v in shift_vals)

        if not show_spc:
            # By Energy Meter mode: Only show total consumption (no SPC or SPC on CT)
            hero_banner_html = (
                f'<div class="hero-card">'
                f'<div class="hero-item"><div class="kpi-label">{period_word} Consumption ({TAG_NAME})</div><div class="hero-value">{tot_day:,.2f} <span class="kpi-unit-lg">kWh</span></div></div>'
                f'</div>'
            )
        else:
            if prod_machine_name is None:
                spc_html = ""
            elif spc_value is not None:
                spc_tooltip_title = f"SPC = Energy / Production&#10;• Numerator (Energy): {tot_day:,.2f} kWh&#10;• Denominator (Production): {prod_total:,} units&#10;• Result: {spc_value:,.2f} kWh/unit"
                spc_html = (
                    f'<div class="hero-item has-tooltip">'
                    f'<div class="kpi-label">SPC ⓘ</div>'
                    f'<div class="hero-sub">{spc_value:,.2f} <span class="kpi-unit">kWh / unit</span></div>'
                    f'<div class="hero-tooltip-box">'
                    f'<div class="tt-header">⚡ Specific Power Consumption (SPC)</div>'
                    f'<div class="tt-row"><span class="tt-k">Numerator ({period_word} Energy):</span><span class="tt-v">{tot_day:,.2f} kWh</span></div>'
                    f'<div class="tt-row"><span class="tt-k">Denominator (MES Production):</span><span class="tt-v">{prod_total:,} units</span></div>'
                    f'<div class="tt-calc">Formula: {tot_day:,.2f} ÷ {prod_total:,} = {spc_value:,.2f} kWh/unit</div>'
                    f'</div></div>'
                )
            else:
                spc_html = '<div class="hero-item"><div class="kpi-label">SPC</div><div class="hero-sub">N/A</div></div>'

            if spc_ct_value is not None:
                spc_ct_tooltip_title = f"SPC on CT = Energy / Cured Tyres&#10;• Numerator (Energy): {tot_day:,.2f} kWh&#10;• Denominator (Cured Tyres): {cured_count:,} tyres&#10;• Result: {spc_ct_value:,.4f} kWh/tyre"
                spc_ct_html = (
                    f'<div class="hero-item has-tooltip">'
                    f'<div class="kpi-label">SPC on CT ⓘ</div>'
                    f'<div class="hero-sub">{spc_ct_value:,.4f} <span class="kpi-unit">kWh / CT</span></div>'
                    f'<div class="hero-tooltip-box">'
                    f'<div class="tt-header">🏭 SPC on Cured Tyre (CT)</div>'
                    f'<div class="tt-row"><span class="tt-k">Numerator ({period_word} Energy):</span><span class="tt-v">{tot_day:,.2f} kWh</span></div>'
                    f'<div class="tt-row"><span class="tt-k">Denominator (Cured Tyres):</span><span class="tt-v">{cured_count:,} tyres</span></div>'
                    f'<div class="tt-calc">Formula: {tot_day:,.2f} ÷ {cured_count:,} = {spc_ct_value:,.4f} kWh/tyre</div>'
                    f'</div></div>'
                )
            else:
                spc_ct_html = '<div class="hero-item"><div class="kpi-label">SPC on CT</div><div class="hero-sub">N/A</div></div>'

            hero_banner_html = (
                f'<div class="hero-card">'
                f'<div class="hero-item"><div class="kpi-label">{period_word}</div><div class="hero-value">{tot_day:,.2f} <span class="kpi-unit-lg">kWh</span></div></div>'
                f'{spc_html}'
                f'{spc_ct_html}'
                f'</div>'
            )
        st.markdown(hero_banner_html, unsafe_allow_html=True)
        shift_cols = st.columns(3)
        for col, (name, window, val) in zip(shift_cols, shift_vals):
            col.markdown(
                kpi_card(
                    f"{name} · {window}", f"{val:,.2f}", "kWh",
                    tag="Highest" if (top_shift > 0 and val == top_shift) else None,
                    pct=(val / top_shift * 100) if top_shift > 0 else 0,
                ),
                unsafe_allow_html=True,
            )

        # Meter-wise Total for the Day in that grouping (Only for By Equipment selection)
        if show_spc and not df_day.empty:
            period_cap = period_word
            st.markdown(f'<div style="font-size: 13px; font-weight: 600; color: #94A3B8; text-transform: uppercase; letter-spacing: 0.05em; margin: 18px 0 10px 0;">⚡ Meter-wise Total Consumption ({period_cap})</div>', unsafe_allow_html=True)
            meter_cards_data = []
            for _, r in df_day.iterrows():
                m_title = r["Transformer / Meter"]
                m_kwh = r["Consumption (kWh)"]
                meter_cards_data.append((m_title, m_kwh))

            num_meters = len(meter_cards_data)
            if num_meters > 0:
                max_meter_kwh = max(k for _, k in meter_cards_data) if meter_cards_data else 0.0
                meter_cols = st.columns(min(num_meters, 4))
                for idx, (m_title, m_kwh) in enumerate(meter_cards_data):
                    col = meter_cols[idx % len(meter_cols)]
                    col.markdown(
                        kpi_card(
                            m_title, f"{m_kwh:,.2f}", "kWh",
                            tag=None,
                            pct=(m_kwh / max_meter_kwh * 100) if max_meter_kwh > 0 else 0,
                        ),
                        unsafe_allow_html=True,
                    )

        if spc_msg and "credentials not configured" not in spc_msg:
            st.caption(f"ℹ️ {spc_msg}")

        st.markdown("---")

        tab_matrix, tab_day, tab_shifts, tab_raw = st.tabs([
            "Shift comparison",
            "Full day",
            "Shifts",
            "Raw data"
        ])

        with tab_matrix:
            period_lbl = period_word
            st.markdown(f"#### Shift-wise vs {period_lbl} Consumption (kWh)")

            col_tot_name = "Full Period (kWh)" if "Full Period (kWh)" in df_matrix.columns else "Full Day (kWh)"
            total_row = pd.DataFrame([{
                "Transformer / Meter": "TOTAL",
                "Machine ID": "-",
                "Shift 1 (07-15) kWh": tot_s1,
                "Shift 2 (15-23) kWh": tot_s2,
                "Shift 3 (23-07) kWh": tot_s3,
                col_tot_name: tot_day
            }])
            summary_display = pd.concat([df_matrix, total_row], ignore_index=True)
            st.dataframe(summary_display, use_container_width=True)

        with tab_day:
            st.markdown(f"#### {period_lbl} Meter Readings ({range_label_str})")
            # "Data Points" is dropped: totals now come from boundary readings, not every raw reading
            st.dataframe(df_day.drop(columns=["Data Points"], errors="ignore"), use_container_width=True)
            st.caption("Start / End Value = meter reading (Wh) at the start and end of the selected window. "
                       "Consumption = (End − Start) ÷ 1000.")

        with tab_shifts:
            c1, c2, c3 = st.columns(3)
            shift_cols = ["Transformer / Meter", "Consumption (kWh)", "Start Value", "End Value"]
            with c1:
                st.markdown("**Shift 1 (07:00 - 15:00)**")
                st.dataframe(df_s1[shift_cols], use_container_width=True)
            with c2:
                st.markdown("**Shift 2 (15:00 - 23:00)**")
                st.dataframe(df_s2[shift_cols], use_container_width=True)
            with c3:
                st.markdown("**Shift 3 (23:00 - 07:00)**")
                st.dataframe(df_s3[shift_cols], use_container_width=True)

        with tab_raw:
            st.markdown("#### Raw Data Records with Assigned Shift")
            # Raw readings are large (~2,300 per meter per tag per day), so they load only on request.
            if window_hours > 24 * 7:
                st.info("Raw readings can be loaded for windows of up to 7 days. Narrow the date range to view them.")
                return
            if not st.toggle("Load raw meter readings", key="cons_load_raw",
                             help="Fetches every individual reading for the selected window (may take a few seconds)."):
                st.caption("Totals above use the meter reading at each boundary. Turn this on to see every raw reading.")
                return
            raw_df = _fetch_raw_cached(tuple(target_machines.items()), start_utc, stop_utc, refresh_slot)
            if raw_df.empty:
                st.info("No raw readings in this window.")
                return
            inv_map = {v: k for k, v in target_machines.items()}
            raw_df = raw_df.copy()
            raw_df['Transformer'] = raw_df['machine'].map(inv_map)
            display_cols = ['_time', 'shift', 'Transformer', 'machine', 'tag_name', '_value']
            sorted_raw = raw_df[[c for c in display_cols if c in raw_df.columns]].sort_values(by=['machine', '_time'])
            st.dataframe(sorted_raw, use_container_width=True)

            csv_data = sorted_raw.to_csv(index=False).encode('utf-8')
            safe_range_fname = range_label_str.replace(" ", "_").replace("–", "_").replace("-", "_")
            st.download_button(
                label="Download raw data as CSV",
                data=csv_data,
                file_name=f"energy_data_{selected_equipment}_{safe_range_fname}.csv",
                mime="text/csv"
            )

    render_consumption_live_section()

    # ==============================================================================
    # --- 6. Bottom Telemetry Chart Section (Independent Filter & Date Controls) ---
    # ==============================================================================
    st.write("")
    st.write("")
    st.markdown("---")

    # Initialize chart session states if not present
    if "chart_preset" not in st.session_state:
        st.session_state["chart_preset"] = "Today"
    if "chart_start_date" not in st.session_state:
        st.session_state["chart_start_date"] = default_p_date
    if "chart_end_date" not in st.session_state:
        st.session_state["chart_end_date"] = default_p_date

    # Build user-friendly meter options
    meter_display_names = {}
    known_meter_labels = {
        "MIXER_5_FOLLOWER_TR18_FDR_1": "EM - 351 TR-18 Mixer-5 Follower",
        "MIXER_5_MASTER_TR17_FDR_3": "EM - 352 TR-17 Mixer-5 Master",
        "MIXER_5_AUX_TR20_FDR_4": "EM - 353 TR-20 Mixer-5 Aux",
        "MIXER_6_MASTER_TR22_FDR_13": "EM - 361 TR-22 Mixer-6 Master",
        "MIXER_6_FOLLOWER_TR21_FDR_14": "EM - 362 TR-21 Mixer-6 Follower",
        "MIXER_6_AUX_TR25_FDR_01A": "EM - 363 TR-25 Mixer-6 Aux",
        "MIXER_7_TANDEM_1_TR23_FDR_04A": "EM - 348 TR-23 Mixer-7 Tandem 1",
        "MIXER_7_TANDEM_2_TR24_FDR_03A": "EM - 349 TR-24 Mixer-7 Tandem 2",
        "MIXER_7_AUX_TR26_FDR_11": "EM - 359 TR-26 Mixer-7 Aux",
        "PCR_EXTRUDER_TR19_FDR_9": "EM - 357 TR-19 Quintoplex Extruder",
        "QUINTOPLEX_EXTRUDER_FDR_11A": "Quintoplex Extruder (FDR 11A)"
    }
    for m in ALL_ENERGY_METERS:
        if m in known_meter_labels:
            meter_display_names[m] = known_meter_labels[m]
        else:
            clean_name = m.replace("_", " ")
            meter_display_names[m] = clean_name

    tag_display_names = {
        "PF_Ave": "Power Factor (PF)",
        "Watts_Total": "Active Power (Watts_Total)",
        "Wh_Received": "Active Energy (Wh_Received)",
        "Current_Total": "Current Total (A)",
        "Frequency": "Frequency (Hz)",
        "VLL_average": "Voltage Avg (V)",
        "VAR_Total": "Reactive Power (VAR_Total)",
        "VA_total": "Apparent Power (VA_total)"
    }
    for t, meta in TAG_CATALOG.items():
        if t not in tag_display_names:
            tag_display_names[t] = f"{t} ({meta.get('unit', '')})"

    # CSS for the Overview dark card and controls
    st.markdown("""
    <style>
    .chart-container-box {
        background: #060B14;
        border: 1px solid #132238;
        border-radius: 12px;
        padding: 18px 24px 14px 24px;
        margin-top: 8px;
        box-shadow: 0 8px 32px rgba(0, 0, 0, 0.45);
    }
    .metric-pill-box {
        display: flex;
        flex-direction: column;
        align-items: flex-start;
        justify-content: center;
        padding-left: 10px;
    }
    .metric-pill-label {
        font-size: 11px;
        font-weight: 500;
        color: #8E9BAE;
        margin-bottom: 2px;
        letter-spacing: 0.3px;
    }
    .metric-pill-value {
        font-size: 15px;
        font-weight: 700;
        color: #FFFFFF;
        font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
    }
    /* Ensure Overview date/time popover pill extends breadth without leaking to top filter bar */
    .st-key-overview_date_box [data-testid="stPopover"] {
        width: auto !important;
    }
    .st-key-overview_date_box [data-testid="stPopover"] > button {
        width: auto !important;
        min-width: 380px !important;
        white-space: nowrap !important;
    }
    .st-key-overview_date_box [data-testid="stPopover"] > button p {
        white-space: nowrap !important;
        overflow: visible !important;
        font-size: 13px !important;
    }
    </style>
    """, unsafe_allow_html=True)

    # TOP FILTER BAR INSIDE CARD
    c_title, c_meter, c_tag, c_grain, c_avg, c_live = st.columns([1.5, 2.5, 2.2, 1.8, 1.4, 1.4])

    with c_title:
        st.markdown("<h3 style='margin: 0; padding-top: 6px; font-size: 18px; font-weight: 600; color: #F1F5F9;'>Overview</h3>", unsafe_allow_html=True)

    with c_meter:
        meter_options = list(meter_display_names.keys())
        sel_meter = st.selectbox(
            "Meter",
            meter_options,
            index=None,
            placeholder="Select Energy Meter...",
            format_func=lambda x: _format_meter_label(meter_display_names.get(x, x)),
            label_visibility="collapsed",
            key="bottom_chart_meter"
        )

    with c_tag:
        tag_options = list(tag_display_names.keys())
        sel_tag = st.selectbox(
            "Tag",
            tag_options,
            index=None,
            placeholder="Select Tag...",
            format_func=lambda x: tag_display_names.get(x, x),
            label_visibility="collapsed",
            key="bottom_chart_tag"
        )

    with c_grain:
        grain_options = ["Unaggregated", "1m", "5m", "15m", "1h", "1d"]
        sel_grain = st.selectbox(
            "Grain",
            grain_options,
            index=None,
            placeholder="Select Grain...",
            format_func=lambda x: f"Grain | {x}",
            label_visibility="collapsed",
            key="bottom_chart_grain"
        )

    # Compute UTC range from inclusive production dates (07:00 AM -> next day 07:00 AM)
    _ov_s_date = st.session_state["chart_start_date"]
    _ov_e_date = st.session_state["chart_end_date"]
    if _ov_s_date > _ov_e_date:
        _ov_s_date, _ov_e_date = _ov_e_date, _ov_s_date
    dt_start = datetime.combine(_ov_s_date, time(7, 0), tzinfo=IST)
    dt_end = datetime.combine(_ov_e_date + timedelta(days=1), time(7, 0), tzinfo=IST)
    start_utc_str = dt_start.astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")
    stop_utc_str = dt_end.astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")

    chart_df = pd.DataFrame()
    unit_label = ""

    if sel_meter and sel_tag and sel_grain:
        # InfluxDB query
        client = get_influx_client()
        query_api = client.query_api()

        # Wh_Received is a cumulative counter: take the reading at each interval end (fn: last) and later
        # convert to consumption per interval (reading - previous reading). Other tags: mean per interval.
        is_energy_tag = (sel_tag == "Wh_Received")
        if sel_grain == "Unaggregated":
            grain_clause = ""
        else:
            grain_offset = {"1h": ", offset: 30m", "1d": ", offset: 1h30m"}.get(sel_grain, "")  # IST-aligned windows
            agg_fn = "last" if is_energy_tag else "mean"
            grain_clause = f'|> toFloat() |> aggregateWindow(every: {sel_grain}{grain_offset}, fn: {agg_fn}, createEmpty: false)'

        q_start_utc = start_utc_str
        if is_energy_tag:
            # one extra interval before the start, so the reading AT the window start is known
            pad_min = {"1m": 1, "5m": 5, "15m": 15, "1h": 60, "1d": 1440}.get(sel_grain, 30)
            q_start_utc = (dt_start - timedelta(minutes=pad_min)).astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")

        _ov_mach_filter = " or ".join(f'r.machine == "{m}"' for m in _expand_machine_ids([sel_meter]))
        flux_query = f'''
        from(bucket: "{BUCKET}")
          |> range(start: {q_start_utc}, stop: {stop_utc_str})
          |> filter(fn: (r) => ({_ov_mach_filter}) and r.tag_name == "{sel_tag}" and r._field == "value")
          {grain_clause}
          |> keep(columns: ["_time", "_value"])
          |> sort(columns: ["_time"])
        '''

        try:
            tables = query_api.query_data_frame(flux_query, org=INFLUX_ORG)
            if isinstance(tables, list):
                valid = [t for t in tables if not t.empty]
                chart_df = pd.concat(valid, ignore_index=True) if valid else pd.DataFrame()
            else:
                chart_df = tables
        except Exception as e:
            chart_df = pd.DataFrame()

        unit_label = TAG_CATALOG.get(sel_tag, {}).get("unit", "")
        if sel_tag == "PF_Ave":
            unit_label = "PF"

        # Energy: consumption = final reading - initial reading (window total and per interval)
        if is_energy_tag and not chart_df.empty and "_value" in chart_df.columns:
            cdf = chart_df.copy()
            cdf["_time"] = pd.to_datetime(cdf["_time"])
            cdf = cdf.sort_values("_time").reset_index(drop=True)
            readings = pd.to_numeric(cdf["_value"], errors="coerce")
            at_start = readings[cdf["_time"] <= dt_start]
            start_reading = at_start.iloc[-1] if not at_start.empty else readings.iloc[0]
            energy_window_kwh = max(0.0, (readings.iloc[-1] - start_reading) / 1000.0)
            cdf["_value"] = readings.diff().div(1000.0).clip(lower=0)
            chart_df = cdf[cdf["_time"] > dt_start].dropna(subset=["_value"])
            unit_label = "kWh"

    pill1_lbl, pill2_lbl = "Average Value", "Live Value"
    if not chart_df.empty and "_value" in chart_df.columns:
        val_series = pd.to_numeric(chart_df["_value"], errors="coerce").dropna()
        if sel_tag == "PF_Ave":
            val_series = val_series.abs()
        avg_val_num = val_series.mean() if not val_series.empty else None
        live_val_num = val_series.iloc[-1] if not val_series.empty else None
        avg_val_str = f"{avg_val_num:.3f} {unit_label}" if avg_val_num is not None else "--"
        live_val_str = f"{live_val_num:.3f} {unit_label}" if live_val_num is not None else "--"
        if sel_tag == "Wh_Received":
            pill1_lbl, pill2_lbl = "Consumed in window", "Last interval"
            avg_val_str = f"{energy_window_kwh:,.2f} kWh"
            live_val_str = f"{live_val_num:,.2f} kWh" if live_val_num is not None else "--"
    else:
        avg_val_str = "--"
        live_val_str = "--"

    with c_avg:
        st.markdown(f'''
        <div class="metric-pill-box">
            <div class="metric-pill-label">{pill1_lbl}</div>
            <div class="metric-pill-value">{avg_val_str}</div>
        </div>
        ''', unsafe_allow_html=True)

    with c_live:
        st.markdown(f'''
        <div class="metric-pill-box">
            <div class="metric-pill-label">{pill2_lbl}</div>
            <div class="metric-pill-value">{live_val_str}</div>
        </div>
        ''', unsafe_allow_html=True)

    # PLOTLY CHART MATCHING THE EXACT BLUE LINE & GRID DESIGN
    fig = go.Figure()

    if not chart_df.empty and "_time" in chart_df.columns and "_value" in chart_df.columns:
        times_ist = pd.to_datetime(chart_df["_time"]).dt.tz_convert(IST)
        plot_vals = pd.to_numeric(chart_df["_value"], errors="coerce")
        if sel_tag == "PF_Ave":
            plot_vals = plot_vals.abs()

        if sel_tag == "Wh_Received":
            # Consumption per interval (bar ends at the interval end time)
            fig.add_trace(go.Bar(
                x=times_ist,
                y=plot_vals,
                name="kWh per interval",
                marker=dict(color="#2563EB"),
                hovertemplate="until %{x|%d %b %Y, %H:%M}<br><b>%{y:,.2f} kWh</b><extra></extra>"
            ))
        else:
            fig.add_trace(go.Scatter(
                x=times_ist,
                y=plot_vals,
                mode="lines",
                name=unit_label or sel_tag,
                line=dict(color="#2563EB", width=2),
                hovertemplate="%{x|%d %b %Y, %H:%M:%S}<br><b>%{y:,.3f} " + unit_label + "</b><extra></extra>"
            ))
    else:
        empty_msg = "Select a Meter, Tag, and Grain above to plot telemetry" if not (sel_meter and sel_tag and sel_grain) else "No telemetry recorded for this meter & tag in selected time window"
        fig.add_annotation(
            text=empty_msg,
            xref="paper", yref="paper",
            x=0.5, y=0.5, showarrow=False,
            font=dict(color="#64748B", size=13)
        )

    fig.update_layout(
        height=320,
        margin=dict(l=45, r=20, t=15, b=25),
        plot_bgcolor="#060B14",
        paper_bgcolor="#060B14",
        showlegend=True,
        legend=dict(
            orientation="h",
            yanchor="top",
            y=-0.18,
            xanchor="center",
            x=0.5,
            font=dict(color="#CBD5E1", size=12)
        ),
        xaxis=dict(
            showgrid=False,
            zeroline=False,
            color="#8E9BAE",
            hoverformat="%d %b %Y, %H:%M:%S",
            tickfont=dict(size=11, color="#8E9BAE")
        ),
        yaxis=dict(
            title=dict(text=unit_label, font=dict(color="#8E9BAE", size=11)),
            showgrid=True,
            gridcolor="rgba(255, 255, 255, 0.12)",
            gridwidth=1,
            griddash="dot",
            zeroline=False,
            color="#8E9BAE",
            tickfont=dict(size=11, color="#8E9BAE")
        ),
        hovermode="x unified"
    )

    st.plotly_chart(fig, use_container_width=True, config={"displayModeBar": False})

    # BOTTOM-LEFT DATE SELECTOR PILL & POPOVER (07:00 AM -> 07:00 AM OPERATIONAL DAY)
    c_date_btn, _ = st.columns([5.5, 4.5])
    with c_date_btn:
        date_pill_label = (
            f"📅 {_ov_s_date.strftime('%b %d, %Y')}"
            if _ov_s_date == _ov_e_date
            else f"📅 {_ov_s_date.strftime('%b %d, %Y')} - {_ov_e_date.strftime('%b %d, %Y')}"
        )
        with st.container(key="overview_date_box"):
            with st.popover(date_pill_label, use_container_width=True):
                st.markdown("### Select date range")
                col_preset, col_cal = st.columns([1.4, 2.6])

                with col_preset:
                    st.caption("Quick Presets")
                    p_c1, p_c2 = st.columns(2)
                    with p_c1:
                        if st.button("Today", key="ch_btn_today", use_container_width=True):
                            st.session_state["chart_preset"] = "Today"
                            st.session_state["chart_start_date"] = default_p_date
                            st.session_state["chart_end_date"] = default_p_date
                            st.rerun()
                        if st.button("Last 15d", key="ch_btn_15d", use_container_width=True):
                            st.session_state["chart_preset"] = "Last 15 Days"
                            st.session_state["chart_start_date"] = default_p_date - timedelta(days=14)
                            st.session_state["chart_end_date"] = default_p_date
                            st.rerun()
                        if st.button("This Month", key="ch_btn_month", use_container_width=True):
                            st.session_state["chart_preset"] = "This Month"
                            st.session_state["chart_start_date"] = default_p_date.replace(day=1)
                            st.session_state["chart_end_date"] = default_p_date
                            st.rerun()
                    with p_c2:
                        if st.button("Last 7d", key="ch_btn_7d", use_container_width=True):
                            st.session_state["chart_preset"] = "Last 7 Days"
                            st.session_state["chart_start_date"] = default_p_date - timedelta(days=6)
                            st.session_state["chart_end_date"] = default_p_date
                            st.rerun()
                        if st.button("Last 30d", key="ch_btn_30d", use_container_width=True):
                            st.session_state["chart_preset"] = "Last 30 Days"
                            st.session_state["chart_start_date"] = default_p_date - timedelta(days=29)
                            st.session_state["chart_end_date"] = default_p_date
                            st.rerun()
                        if st.button("This Year", key="ch_btn_year", use_container_width=True):
                            st.session_state["chart_preset"] = "This Year"
                            st.session_state["chart_start_date"] = default_p_date.replace(month=1, day=1)
                            st.session_state["chart_end_date"] = default_p_date
                            st.rerun()

                    if st.button("Reset Dates", key="ch_btn_reset", use_container_width=True):
                        st.session_state["chart_start_date"] = default_p_date
                        st.session_state["chart_end_date"] = default_p_date
                        st.rerun()

                with col_cal:
                    st.caption("Custom Range (07:00 AM → 07:00 AM next day)")
                    cd1, cd2 = st.columns(2)
                    with cd1:
                        pop_start_date = st.date_input("From Date", value=_ov_s_date, max_value=default_p_date, key="pop_d_start")
                    with cd2:
                        pop_end_date = st.date_input("To Date", value=_ov_e_date, max_value=default_p_date, key="pop_d_end")

                    st.markdown("---")
                    if st.button("Apply", key="chart_apply_btn", type="primary", use_container_width=True):
                        st.session_state["chart_start_date"] = pop_start_date
                        st.session_state["chart_end_date"] = pop_end_date
                        st.rerun()

# ==============================================================================
# PORTAL ROUTER
# ==============================================================================
try:
    if st.session_state['active_portal_tab'] == 'explorer':
        render_plant_data_explorer()
    else:
        render_energy_dashboard()
finally:
    st.markdown(PORTAL_SHARED_CSS, unsafe_allow_html=True)
