import os
import io
import math
import traceback
from datetime import datetime
from typing import Any, Dict, List, Tuple

import numpy as np
import pandas as pd
import streamlit as st
import plotly.graph_objects as go

from building_project_predictor import BuildingPredictor

APP_VERSION = "V6.1 - Fixed Form + Exact Uploaded Prediction Logic"
EXCEL_PATH = "D_Building_2000_prediction_dataset.xlsx"
UNIVERSITY_LOGO = "university_logo.png"
APP_LOGO = "app_logo.png"

STUDENTS = ["Hashemi Sayed Baset", "Salehy Sayed Moh Meraj"]
SUPERVISOR = "Mikheev Pavel Yurievich"
UNIVERSITY = "Peter the Great St. Petersburg Polytechnic University (SPbSTU)"

COMPUTED_COLS = {
    "avg_floor_plate_m2",
    "planned_unit_cost_per_m2",
    "schedule_days_per_1000_m2",
}

CORE_INPUTS = [
    "gross_floor_area_m2",
    "floors_count",
    "planned_cost",
    "planned_duration",
    "complexity_level",
    "building_use_type",
]
SITE_INPUTS = [
    "climate_zone",
    "structural_system",
    "foundation_type",
    "soil_type",
    "seismic_zone_or_pga",
    "load_bearing_capacity",
    "temperature",
    "humidity",
    "weather_condition",
    "air_quality_index",
]
RESOURCE_INPUTS = [
    "equipment_utilization",
    "material_intensity_per_m2",
    "labor_intensity_hr_per_m2",
]

st.set_page_config(
    page_title="Building Project Prediction System",
    page_icon="🏗️",
    layout="wide",
    initial_sidebar_state="expanded",
)


def inject_css() -> None:
    st.markdown(
        """
        <style>
        .stApp {
            background: linear-gradient(135deg, #f8fafc 0%, #eef4ff 45%, #f8fafc 100%);
        }
        section[data-testid="stSidebar"] {
            background: linear-gradient(180deg, #0f172a 0%, #1e293b 100%);
        }
        section[data-testid="stSidebar"] * {
            color: #e5e7eb !important;
        }
        .hero-card {
            padding: 2.0rem 2.2rem;
            border-radius: 24px;
            background: linear-gradient(135deg, #0f172a 0%, #1d4ed8 55%, #2563eb 100%);
            color: white;
            box-shadow: 0 18px 40px rgba(15, 23, 42, 0.18);
            margin-bottom: 1.2rem;
        }
        .hero-card h1 {
            font-size: 2.25rem;
            margin-bottom: 0.5rem;
            color: white;
        }
        .hero-card p {
            font-size: 1.05rem;
            line-height: 1.65;
            color: #dbeafe;
            max-width: 1000px;
        }
        .version-pill {
            display: inline-block;
            margin-top: 0.75rem;
            padding: 0.35rem 0.75rem;
            border-radius: 999px;
            background: rgba(255,255,255,0.16);
            color: white;
            border: 1px solid rgba(255,255,255,0.25);
            font-size: 0.85rem;
        }
        .section-card {
            background: rgba(255,255,255,0.92);
            border: 1px solid rgba(148, 163, 184, 0.35);
            border-radius: 22px;
            padding: 1.25rem 1.35rem;
            box-shadow: 0 10px 28px rgba(15, 23, 42, 0.06);
            margin-bottom: 1rem;
        }
        .soft-title {
            color: #0f172a;
            font-weight: 800;
            font-size: 1.25rem;
            margin-bottom: 0.45rem;
        }
        .small-muted {
            color: #64748b;
            font-size: 0.92rem;
            line-height: 1.55;
        }
        .kpi-card {
            padding: 1rem;
            border-radius: 18px;
            background: white;
            border: 1px solid #e2e8f0;
            box-shadow: 0 10px 24px rgba(15,23,42,0.05);
        }
        .kpi-label {
            color: #64748b;
            font-size: 0.85rem;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.04em;
        }
        .kpi-value {
            color: #0f172a;
            font-size: 1.45rem;
            font-weight: 900;
            margin-top: 0.25rem;
        }
        .risk-low { color: #15803d; font-weight: 900; }
        .risk-medium { color: #b45309; font-weight: 900; }
        .risk-high { color: #b91c1c; font-weight: 900; }
        .recommendation-box {
            padding: 1rem 1.1rem;
            border-radius: 16px;
            border-left: 5px solid #2563eb;
            background: #eff6ff;
            margin-bottom: 0.6rem;
            color: #0f172a;
        }
        .warning-box {
            padding: 0.9rem 1rem;
            border-radius: 14px;
            background: #fff7ed;
            border: 1px solid #fed7aa;
            color: #9a3412;
            margin-bottom: 0.45rem;
        }
        div[data-testid="stMetric"] {
            background: white;
            border: 1px solid #e2e8f0;
            padding: 1rem;
            border-radius: 16px;
            box-shadow: 0 8px 20px rgba(15,23,42,0.04);
        }
        .stButton > button, .stDownloadButton > button {
            border-radius: 14px;
            border: 0px;
            background: linear-gradient(135deg, #1d4ed8 0%, #2563eb 100%);
            color: white;
            font-weight: 800;
            padding: 0.65rem 1.15rem;
        }
        .stTabs [data-baseweb="tab-list"] {
            gap: 0.5rem;
        }
        .stTabs [data-baseweb="tab"] {
            border-radius: 999px;
            background: white;
            border: 1px solid #dbe4f0;
            padding: 0.55rem 0.9rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def labelize(name: str) -> str:
    special = {
        "gross_floor_area_m2": "Gross Floor Area (m²)",
        "material_intensity_per_m2": "Material Intensity per m²",
        "labor_intensity_hr_per_m2": "Labor Intensity (hr/m²)",
        "planned_unit_cost_per_m2": "Planned Unit Cost per m²",
        "schedule_days_per_1000_m2": "Schedule Days per 1,000 m²",
        "avg_floor_plate_m2": "Average Floor Plate (m²)",
        "seismic_zone_or_pga": "Seismic Zone / PGA",
        "air_quality_index": "Air Quality Index",
    }
    return special.get(name, name.replace("_", " ").title())


def fmt_money(v: float) -> str:
    try:
        return f"${float(v):,.0f}"
    except Exception:
        return str(v)


def fmt_days(v: float) -> str:
    try:
        return f"{float(v):,.0f} days"
    except Exception:
        return str(v)


def fmt_pct(v: float) -> str:
    try:
        return f"{float(v) * 100:.2f}%"
    except Exception:
        return str(v)


def safe_float(value: Any, default: float = 0.0) -> float:
    try:
        if pd.isna(value):
            return default
        return float(value)
    except Exception:
        return default


def risk_class(risk: str) -> str:
    risk = str(risk).lower()
    if "low" in risk:
        return "risk-low"
    if "high" in risk:
        return "risk-high"
    return "risk-medium"


@st.cache_resource(show_spinner=False)
def load_system() -> BuildingPredictor:
    system = BuildingPredictor(EXCEL_PATH)
    system.load_data()
    system.train(system.data.copy())
    return system


def sidebar(system: BuildingPredictor) -> None:
    with st.sidebar:
        if os.path.exists(UNIVERSITY_LOGO):
            st.image(UNIVERSITY_LOGO, use_container_width=True)
        st.markdown("### Dashboard Overview")
        st.write(
            "This application supports early-stage building project decision-making by estimating "
            "cost performance, schedule performance, and risk level."
        )
        st.divider()
        st.markdown("**Developed by**")
        for s in STUDENTS:
            st.write(s)
        st.markdown("**Supervisor**")
        st.write(SUPERVISOR)
        st.markdown("**University**")
        st.write(UNIVERSITY)
        st.divider()
        st.caption(APP_VERSION)


def numeric_stats(system: BuildingPredictor, col_name: str) -> Tuple[float, float, float, bool]:
    vals = pd.to_numeric(system.inputs_df[col_name], errors="coerce").dropna()
    if vals.empty:
        return 0.0, 0.0, 0.0, False
    lo = float(vals.min())
    hi = float(vals.max())
    median = float(vals.median())
    int_like = bool(np.allclose(vals, np.round(vals)))
    return lo, hi, median, int_like


def broad_min_for_col(col_name: str, lo: float) -> float:
    if col_name == "temperature":
        return min(-50.0, float(lo))
    if col_name in {"floors_count"}:
        return 1.0
    return 0.0


def numeric_input_for(system: BuildingPredictor, col_name: str, key: str) -> float:
    lo, hi, median, int_like = numeric_stats(system, col_name)

    # Use only floats for Streamlit number_input parameters. This fixes StreamlitMixedNumericTypesError.
    min_value = float(broad_min_for_col(col_name, lo))
    value = float(median)

    if col_name in {"humidity", "equipment_utilization"}:
        max_value = 100.0
        step = 1.0 if int_like else 0.1
    elif col_name == "air_quality_index":
        max_value = 500.0
        step = 1.0
    else:
        max_value = None
        span = max(abs(hi - lo), 1.0)
        if int_like:
            step = max(1.0, round(span / 100.0))
        elif span > 1000:
            step = 100.0
        elif span > 100:
            step = 10.0
        elif span > 10:
            step = 1.0
        else:
            step = 0.1

    fmt = "%.0f" if int_like else "%.4f"
    user_val = st.number_input(
        labelize(col_name),
        min_value=float(min_value),
        max_value=(None if max_value is None else float(max_value)),
        value=float(value),
        step=float(step),
        format=fmt,
        key=key,
        help=f"Workbook reference range: {lo:,.2f} to {hi:,.2f}. Values outside this range are allowed but will generate a warning.",
    )
    st.caption(f"Reference range: {lo:,.2f} – {hi:,.2f}")
    return float(user_val)


def categorical_input_for(system: BuildingPredictor, col_name: str, key: str) -> str:
    options = [str(x) for x in system.inputs_df[col_name].dropna().astype(str).unique().tolist()]
    options = sorted(options, key=lambda x: x.lower())
    if not options:
        return st.text_input(labelize(col_name), value="", key=key)
    mode_series = system.inputs_df[col_name].mode(dropna=True)
    mode = str(mode_series.iloc[0]) if not mode_series.empty else options[0]
    default_index = options.index(mode) if mode in options else 0
    return st.selectbox(labelize(col_name), options=options, index=default_index, key=key)


def render_field(system: BuildingPredictor, col_name: str, raw: Dict[str, Any], container) -> None:
    with container:
        if col_name in system.numeric_columns:
            raw[col_name] = numeric_input_for(system, col_name, key=f"field_{col_name}")
        else:
            raw[col_name] = categorical_input_for(system, col_name, key=f"field_{col_name}")


def add_computed_fields(raw: Dict[str, Any]) -> Dict[str, Any]:
    area = max(safe_float(raw.get("gross_floor_area_m2"), 0.0), 0.0001)
    floors = max(safe_float(raw.get("floors_count"), 1.0), 1.0)
    planned_cost = safe_float(raw.get("planned_cost"), 0.0)
    planned_duration = safe_float(raw.get("planned_duration"), 0.0)

    raw["avg_floor_plate_m2"] = area / floors
    raw["planned_unit_cost_per_m2"] = planned_cost / area
    raw["schedule_days_per_1000_m2"] = planned_duration / (area / 1000.0)
    return raw


def build_input_form(system: BuildingPredictor) -> Tuple[pd.DataFrame, bool]:
    st.markdown('<div class="section-card">', unsafe_allow_html=True)
    st.markdown('<div class="soft-title">Project input form</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="small-muted">Enter the new building project initial data. The three consistency fields '
        '(average floor plate, unit cost per m², and schedule days per 1,000 m²) are calculated automatically.</div>',
        unsafe_allow_html=True,
    )
    st.markdown("</div>", unsafe_allow_html=True)

    raw: Dict[str, Any] = {"project_id": f"NEW_{datetime.now().strftime('%Y%m%d_%H%M%S')}"}
    editable_cols = [c for c in system.input_columns if c not in COMPUTED_COLS]

    with st.form("prediction_form", clear_on_submit=False):
        st.subheader("1. Project scale and planning")
        c1, c2 = st.columns(2)
        for i, col_name in enumerate([c for c in CORE_INPUTS if c in editable_cols]):
            render_field(system, col_name, raw, c1 if i % 2 == 0 else c2)

        st.subheader("2. Site and structural context")
        c3, c4 = st.columns(2)
        for i, col_name in enumerate([c for c in SITE_INPUTS if c in editable_cols]):
            render_field(system, col_name, raw, c3 if i % 2 == 0 else c4)

        st.subheader("3. Resource and productivity assumptions")
        c5, c6 = st.columns(2)
        for i, col_name in enumerate([c for c in RESOURCE_INPUTS if c in editable_cols]):
            render_field(system, col_name, raw, c5 if i % 2 == 0 else c6)

        remaining = [c for c in editable_cols if c not in set(CORE_INPUTS + SITE_INPUTS + RESOURCE_INPUTS)]
        if remaining:
            st.subheader("4. Additional model inputs")
            c7, c8 = st.columns(2)
            for i, col_name in enumerate(remaining):
                render_field(system, col_name, raw, c7 if i % 2 == 0 else c8)

        # The submit button fixes the Streamlit Missing Submit Button warning.
        submitted = st.form_submit_button("Predict project performance", type="primary", use_container_width=True)

    raw = add_computed_fields(raw)

    # Put columns in the exact order expected by the uploaded BuildingPredictor.
    ordered = {"project_id": raw.get("project_id")}
    for col in system.input_columns:
        if col in raw:
            ordered[col] = raw[col]
        elif col in system.numeric_columns:
            _, _, median, _ = numeric_stats(system, col)
            ordered[col] = float(median)
        else:
            mode_series = system.inputs_df[col].mode(dropna=True)
            ordered[col] = str(mode_series.iloc[0]) if not mode_series.empty else ""

    raw_df = pd.DataFrame([ordered], columns=["project_id"] + system.input_columns)

    # Cast integer-like fields back to integers when appropriate, matching the CLI behavior more closely.
    for col in system.numeric_columns:
        if col in raw_df.columns:
            vals = pd.to_numeric(system.inputs_df[col], errors="coerce").dropna()
            if len(vals) and np.allclose(vals, np.round(vals)):
                raw_df[col] = pd.to_numeric(raw_df[col], errors="coerce").round().astype(int)
            else:
                raw_df[col] = pd.to_numeric(raw_df[col], errors="coerce").astype(float)

    return raw_df, submitted


def hero() -> None:
    st.markdown(
        f"""
        <div class="hero-card">
            <h1>Building Project Prediction System</h1>
            <p>
            A professional decision-support dashboard for estimating actual cost, actual duration, cost and schedule overrun,
            risk level, risk score, and project management recommendations for early-stage building projects.
            </p>
            <span class="version-pill">{APP_VERSION}</span>
        </div>
        """,
        unsafe_allow_html=True,
    )


def how_to_use() -> None:
    with st.expander("How to use this application", expanded=True):
        st.markdown(
            """
            1. Enter the building project information in the input form.
            2. Click **Predict project performance**.
            3. Review the predicted actual cost, actual duration, cost/time scenarios, risk level, and risk scores.
            4. Read the warnings and management recommendations before using the result for decisions.
            5. Download the PDF report for presentation or documentation.

            **Important:** Values outside the workbook reference range are accepted. The system will show warnings because predictions become less reliable when inputs are very far from the training examples.
            """
        )


def kpi_card(label: str, value: str, caption: str = "") -> None:
    st.markdown(
        f"""
        <div class="kpi-card">
            <div class="kpi-label">{label}</div>
            <div class="kpi-value">{value}</div>
            <div class="small-muted">{caption}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def make_gauge(title: str, value: float, suffix: str = "", max_value: float = 100.0) -> go.Figure:
    fig = go.Figure(
        go.Indicator(
            mode="gauge+number",
            value=float(value),
            number={"suffix": suffix, "font": {"size": 34}},
            title={"text": title, "font": {"size": 16}},
            gauge={
                "axis": {"range": [0, max_value]},
                "bar": {"color": "#2563eb"},
                "bgcolor": "white",
                "borderwidth": 1,
                "bordercolor": "#cbd5e1",
                "steps": [
                    {"range": [0, max_value * 0.33], "color": "#dcfce7"},
                    {"range": [max_value * 0.33, max_value * 0.66], "color": "#fef3c7"},
                    {"range": [max_value * 0.66, max_value], "color": "#fee2e2"},
                ],
            },
        )
    )
    fig.update_layout(height=280, margin=dict(l=20, r=20, t=60, b=20), paper_bgcolor="rgba(0,0,0,0)")
    return fig


def risk_probability_chart(probs: Dict[str, float]) -> go.Figure:
    items = sorted(probs.items(), key=lambda kv: kv[0])
    labels = [k for k, _ in items]
    values = [100 * float(v) for _, v in items]
    fig = go.Figure(go.Bar(x=labels, y=values, text=[f"{v:.1f}%" for v in values], textposition="outside"))
    fig.update_traces(marker_color="#2563eb", marker_line_width=0)
    fig.update_layout(
        title="Risk probability distribution",
        yaxis_title="Probability (%)",
        xaxis_title="Risk level",
        height=340,
        margin=dict(l=20, r=20, t=60, b=40),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(255,255,255,0.8)",
        yaxis=dict(range=[0, max(100, max(values) + 10 if values else 100)]),
    )
    return fig


def cost_duration_chart(raw_df: pd.DataFrame, out: Dict[str, Any]) -> go.Figure:
    planned_cost = safe_float(raw_df.iloc[0]["planned_cost"])
    predicted_cost = safe_float(out["actual_cost"])
    planned_duration = safe_float(raw_df.iloc[0]["planned_duration"])
    predicted_duration = safe_float(out["actual_duration"])

    fig = go.Figure()
    fig.add_trace(go.Bar(name="Planned", x=["Cost", "Duration"], y=[planned_cost, planned_duration], text=[fmt_money(planned_cost), fmt_days(planned_duration)], textposition="outside"))
    fig.add_trace(go.Bar(name="Predicted", x=["Cost", "Duration"], y=[predicted_cost, predicted_duration], text=[fmt_money(predicted_cost), fmt_days(predicted_duration)], textposition="outside"))
    fig.update_layout(
        barmode="group",
        title="Planned vs predicted performance",
        height=360,
        margin=dict(l=20, r=20, t=60, b=40),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(255,255,255,0.8)",
        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
    )
    return fig


def score_bar_chart(out: Dict[str, Any]) -> go.Figure:
    labels = ["Overall risk", "Cost risk", "Schedule risk"]
    values = [safe_float(out.get("risk_score")), safe_float(out.get("cost_risk_score")), safe_float(out.get("schedule_risk_score"))]
    fig = go.Figure(go.Bar(x=labels, y=values, text=[f"{v:.1f}" for v in values], textposition="outside"))
    fig.update_traces(marker_color="#1d4ed8")
    fig.update_layout(
        title="Risk score comparison",
        yaxis_title="Score (0-100)",
        height=340,
        yaxis=dict(range=[0, 105]),
        margin=dict(l=20, r=20, t=60, b=40),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(255,255,255,0.8)",
    )
    return fig


def scenario_chart(out: Dict[str, Any]) -> go.Figure:
    values = [safe_float(out.get("cost_overrun_percentage")) * 100, safe_float(out.get("schedule_overrun_percentage")) * 100]
    labels = ["Cost overrun", "Schedule overrun"]
    fig = go.Figure(go.Bar(x=labels, y=values, text=[f"{v:.2f}%" for v in values], textposition="outside"))
    fig.update_traces(marker_color=["#2563eb", "#0f766e"])
    fig.update_layout(
        title="Overrun percentage profile",
        yaxis_title="Overrun (%)",
        height=340,
        margin=dict(l=20, r=20, t=60, b=40),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(255,255,255,0.8)",
    )
    return fig


def build_recommendations(result: Dict[str, Any]) -> List[str]:
    out = result["predicted_outputs"]
    recs: List[str] = []
    risk = str(out.get("risk_level", "Medium"))
    cost_scenario = str(out.get("cost_scenario", "Most Likely"))
    time_scenario = str(out.get("time_scenario", "Most Likely"))

    if risk.lower() == "high":
        recs.append("Treat this project as a high-priority control case: create a risk register before execution and assign owners for cost, schedule, procurement, and site coordination risks.")
    elif risk.lower() == "medium":
        recs.append("Use weekly monitoring because the project shows moderate risk exposure; compare planned and actual progress at every reporting cycle.")
    else:
        recs.append("Maintain standard project controls, but continue tracking cost and schedule indicators because early low risk can change during execution.")

    if cost_scenario == "Pessimistic":
        recs.append("Prepare a cost contingency plan and closely monitor material prices, procurement lead times, and high-value work packages.")
    elif cost_scenario == "Most Likely":
        recs.append("Keep cost tracking aligned with the baseline budget and update forecasts whenever scope, quantities, or market prices change.")
    else:
        recs.append("The cost scenario appears favorable, but avoid reducing controls because optimistic outputs can still be affected by external changes.")

    if time_scenario == "Pessimistic":
        recs.append("Strengthen schedule control by reviewing the critical path, resource availability, equipment allocation, and weather-sensitive activities before construction starts.")
    elif time_scenario == "Most Likely":
        recs.append("Use look-ahead planning and weekly progress checks to keep the predicted schedule deviation within manageable limits.")
    else:
        recs.append("The time scenario appears favorable; preserve schedule reliability through clear activity sequencing and early procurement planning.")

    for flag in result.get("input_driven_flags", [])[:4]:
        recs.append(flag)

    recs.append("Use the result as decision support together with engineering judgment, local site inspection, contract conditions, and updated market data.")
    # remove duplicates while preserving order
    return list(dict.fromkeys(recs))[:8]


def input_profile_table(raw_df: pd.DataFrame) -> pd.DataFrame:
    row = raw_df.iloc[0].to_dict()
    selected = CORE_INPUTS + SITE_INPUTS + RESOURCE_INPUTS + ["avg_floor_plate_m2", "planned_unit_cost_per_m2", "schedule_days_per_1000_m2"]
    rows = []
    for c in selected:
        if c in row:
            val = row[c]
            if isinstance(val, (int, float, np.number)):
                if c == "planned_cost":
                    val = fmt_money(float(val))
                elif c == "planned_duration":
                    val = fmt_days(float(val))
                else:
                    val = f"{float(val):,.2f}"
            rows.append({"Input": labelize(c), "Value": val})
    return pd.DataFrame(rows)


def result_table(result: Dict[str, Any]) -> pd.DataFrame:
    out = result["predicted_outputs"]
    return pd.DataFrame([
        {"Output": "Predicted actual cost", "Value": fmt_money(out["actual_cost"])},
        {"Output": "Predicted actual duration", "Value": fmt_days(out["actual_duration"])},
        {"Output": "Cost overrun", "Value": fmt_money(out["cost_overrun"])},
        {"Output": "Schedule deviation", "Value": fmt_days(out["schedule_deviation"])},
        {"Output": "Cost overrun percentage", "Value": fmt_pct(out["cost_overrun_percentage"])},
        {"Output": "Schedule overrun percentage", "Value": fmt_pct(out["schedule_overrun_percentage"])},
        {"Output": "Cost scenario", "Value": out["cost_scenario"]},
        {"Output": "Time scenario", "Value": out["time_scenario"]},
        {"Output": "Risk level", "Value": out["risk_level"]},
        {"Output": "Risk score", "Value": f"{safe_float(out['risk_score']):.2f}/100"},
        {"Output": "Cost risk score", "Value": f"{safe_float(out['cost_risk_score']):.2f}/100"},
        {"Output": "Schedule risk score", "Value": f"{safe_float(out['schedule_risk_score']):.2f}/100"},
    ])


def generate_pdf(raw_df: pd.DataFrame, result: Dict[str, Any], recommendations: List[str]) -> bytes:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak

    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=42, leftMargin=42, topMargin=36, bottomMargin=36)
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="Small", fontSize=8.5, leading=11, textColor=colors.HexColor("#475569")))
    styles.add(ParagraphStyle(name="TitleBlue", parent=styles["Title"], textColor=colors.HexColor("#0f172a"), fontSize=20, leading=24))
    styles.add(ParagraphStyle(name="HeaderBlue", parent=styles["Heading2"], textColor=colors.HexColor("#1d4ed8"), fontSize=13, leading=16))
    styles.add(ParagraphStyle(name="Body", parent=styles["BodyText"], fontSize=9.5, leading=13))

    story = []
    if os.path.exists(UNIVERSITY_LOGO):
        try:
            story.append(Image(UNIVERSITY_LOGO, width=4.4 * inch, height=2.0 * inch, kind="proportional"))
            story.append(Spacer(1, 8))
        except Exception:
            pass

    story.append(Paragraph("Building Project Prediction Report", styles["TitleBlue"]))
    story.append(Paragraph("A Data-Driven Integrated Risk Intelligence Framework for Predictive and Sustainable Construction Project Management", styles["Small"]))
    story.append(Spacer(1, 8))
    story.append(Paragraph(f"<b>Developed by:</b> {', '.join(STUDENTS)}", styles["Body"]))
    story.append(Paragraph(f"<b>Supervisor:</b> {SUPERVISOR}", styles["Body"]))
    story.append(Paragraph(f"<b>University:</b> {UNIVERSITY}", styles["Body"]))
    story.append(Paragraph(f"<b>Generated:</b> {datetime.now().strftime('%Y-%m-%d %H:%M')}", styles["Body"]))
    story.append(Spacer(1, 12))

    out = result["predicted_outputs"]
    summary_data = [
        ["Indicator", "Prediction"],
        ["Actual cost", fmt_money(out["actual_cost"])],
        ["Actual duration", fmt_days(out["actual_duration"])],
        ["Cost overrun percentage", fmt_pct(out["cost_overrun_percentage"])],
        ["Schedule overrun percentage", fmt_pct(out["schedule_overrun_percentage"])],
        ["Cost scenario", str(out["cost_scenario"])],
        ["Time scenario", str(out["time_scenario"])],
        ["Risk level", str(out["risk_level"])],
        ["Risk score", f"{safe_float(out['risk_score']):.2f}/100"],
        ["Cost risk score", f"{safe_float(out['cost_risk_score']):.2f}/100"],
        ["Schedule risk score", f"{safe_float(out['schedule_risk_score']):.2f}/100"],
    ]
    story.append(Paragraph("1. Executive prediction summary", styles["HeaderBlue"]))
    t = Table(summary_data, colWidths=[2.6 * inch, 3.6 * inch])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1d4ed8")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#cbd5e1")),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("BACKGROUND", (0, 1), (-1, -1), colors.HexColor("#f8fafc")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f8fafc")]),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
    ]))
    story.append(t)
    story.append(Spacer(1, 12))

    story.append(Paragraph("2. Likely explanation", styles["HeaderBlue"]))
    story.append(Paragraph(f"<b>Cost primary cause:</b> {result.get('cost_primary_cause', '')}", styles["Body"]))
    story.append(Paragraph(f"<b>Cost secondary cause:</b> {result.get('cost_secondary_cause', '')}", styles["Body"]))
    story.append(Paragraph(f"<b>Schedule primary cause:</b> {result.get('schedule_primary_cause', '')}", styles["Body"]))
    story.append(Paragraph(f"<b>Schedule secondary cause:</b> {result.get('schedule_secondary_cause', '')}", styles["Body"]))
    story.append(Paragraph(f"<b>Summary:</b> {result.get('result_reason_summary', '')}", styles["Body"]))
    story.append(Spacer(1, 12))

    story.append(Paragraph("3. Risk probabilities", styles["HeaderBlue"]))
    prob_rows = [["Risk level", "Probability"]]
    for k, v in sorted(result.get("risk_probabilities", {}).items()):
        prob_rows.append([str(k), f"{100*float(v):.2f}%"])
    if len(prob_rows) == 1:
        prob_rows.append(["Not available", "-"])
    pt = Table(prob_rows, colWidths=[2.6 * inch, 3.6 * inch])
    pt.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0f766e")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#cbd5e1")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f8fafc")]),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
    ]))
    story.append(pt)
    story.append(Spacer(1, 12))

    story.append(Paragraph("4. Input-driven warning and flags", styles["HeaderBlue"]))
    warnings = result.get("input_warnings", [])
    if warnings:
        for item in warnings:
            story.append(Paragraph(f"• {item}", styles["Body"]))
    else:
        story.append(Paragraph("No input warning was generated for the submitted project profile.", styles["Body"]))
    flags = result.get("input_driven_flags", [])
    if flags:
        story.append(Spacer(1, 6))
        for item in flags:
            story.append(Paragraph(f"• {item}", styles["Body"]))
    story.append(Spacer(1, 12))

    story.append(Paragraph("5. Project management recommendations", styles["HeaderBlue"]))
    for item in recommendations:
        story.append(Paragraph(f"• {item}", styles["Body"]))
    story.append(Spacer(1, 12))

    story.append(PageBreak())
    story.append(Paragraph("Appendix A. Submitted project input profile", styles["HeaderBlue"]))
    ip = input_profile_table(raw_df)
    input_rows = [["Input", "Value"]] + ip.astype(str).values.tolist()
    it = Table(input_rows, colWidths=[2.8 * inch, 3.4 * inch])
    it.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#334155")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#cbd5e1")),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f8fafc")]),
        ("FONTSIZE", (0, 0), (-1, -1), 8.5),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    story.append(it)
    story.append(Spacer(1, 12))
    story.append(Paragraph("Methodological note", styles["HeaderBlue"]))
    story.append(Paragraph(
        "The report is generated from the uploaded BuildingPredictor system. The prediction should be interpreted as a decision-support estimate, not as a final engineering or contractual value. Final decisions should also consider updated market prices, site investigation, engineering judgment, contract conditions, and project-specific constraints.",
        styles["Body"],
    ))

    doc.build(story)
    return buffer.getvalue()


def render_results(raw_df: pd.DataFrame, result: Dict[str, Any]) -> None:
    out = result["predicted_outputs"]
    recommendations = build_recommendations(result)

    st.markdown("## Prediction results")
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        kpi_card("Predicted actual cost", fmt_money(out["actual_cost"]), f"Overrun: {fmt_money(out['cost_overrun'])}")
    with c2:
        kpi_card("Predicted duration", fmt_days(out["actual_duration"]), f"Deviation: {fmt_days(out['schedule_deviation'])}")
    with c3:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">Risk level</div>
                <div class="kpi-value {risk_class(out['risk_level'])}">{out['risk_level']}</div>
                <div class="small-muted">Risk score: {safe_float(out['risk_score']):.2f}/100</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c4:
        kpi_card("Scenarios", f"{out['cost_scenario']} / {out['time_scenario']}", "Cost scenario / Time scenario")

    tabs = st.tabs(["Dashboard", "Explanation", "Input profile", "PDF report"])

    with tabs[0]:
        g1, g2 = st.columns([1, 1])
        with g1:
            st.plotly_chart(make_gauge("Overall risk score", safe_float(out.get("risk_score"))), use_container_width=True)
        with g2:
            st.plotly_chart(risk_probability_chart(result.get("risk_probabilities", {})), use_container_width=True)

        g3, g4 = st.columns([1, 1])
        with g3:
            st.plotly_chart(cost_duration_chart(raw_df, out), use_container_width=True)
        with g4:
            st.plotly_chart(score_bar_chart(out), use_container_width=True)

        st.plotly_chart(scenario_chart(out), use_container_width=True)

    with tabs[1]:
        st.markdown('<div class="section-card">', unsafe_allow_html=True)
        st.markdown('<div class="soft-title">Prediction interpretation</div>', unsafe_allow_html=True)
        st.write(result.get("result_reason_summary", ""))
        st.markdown("</div>", unsafe_allow_html=True)

        e1, e2 = st.columns(2)
        with e1:
            st.subheader("Cost explanation")
            st.write(f"**Primary cause:** {result.get('cost_primary_cause', '')}")
            st.write(f"**Secondary cause:** {result.get('cost_secondary_cause', '')}")
        with e2:
            st.subheader("Schedule explanation")
            st.write(f"**Primary cause:** {result.get('schedule_primary_cause', '')}")
            st.write(f"**Secondary cause:** {result.get('schedule_secondary_cause', '')}")

        warnings = result.get("input_warnings", [])
        if warnings:
            st.subheader("Input warnings")
            for item in warnings:
                st.markdown(f'<div class="warning-box">{item}</div>', unsafe_allow_html=True)

        st.subheader("Project management recommendations")
        for rec in recommendations:
            st.markdown(f'<div class="recommendation-box">{rec}</div>', unsafe_allow_html=True)

    with tabs[2]:
        st.subheader("Submitted project profile")
        st.dataframe(input_profile_table(raw_df), use_container_width=True, hide_index=True)
        st.subheader("Output table")
        st.dataframe(result_table(result), use_container_width=True, hide_index=True)

    with tabs[3]:
        pdf_bytes = generate_pdf(raw_df, result, recommendations)
        st.success("Detailed PDF report generated successfully.")
        st.download_button(
            "Download detailed PDF report",
            data=pdf_bytes,
            file_name=f"building_prediction_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )
        st.info("The PDF includes university branding, executive summary, risk interpretation, warnings, recommendations, and project input profile.")


def main() -> None:
    inject_css()

    with st.spinner("Loading exact uploaded prediction engine and workbook..."):
        try:
            system = load_system()
        except Exception as exc:
            st.error("The prediction system could not be loaded. Check that the Excel workbook and predictor file are uploaded in the same repository as app.py.")
            with st.expander("Technical error details"):
                st.code(traceback.format_exc())
            return

    sidebar(system)
    hero()
    how_to_use()

    raw_df, submitted = build_input_form(system)

    if not submitted:
        st.info("After entering project information, click **Predict project performance** to generate the dashboard and PDF report.")
        return

    try:
        with st.spinner("Running prediction using the uploaded BuildingPredictor logic..."):
            result = system.predict(raw_df)
        render_results(raw_df, result)
    except Exception:
        st.error("Prediction failed for the submitted input. Please check the values and try again.")
        with st.expander("Technical error details"):
            st.code(traceback.format_exc())


if __name__ == "__main__":
    main()
