import io
import math
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(
    page_title="Purlin & Girt Design Studio",
    page_icon="🏗️",
    layout="wide",
    initial_sidebar_state="expanded",
)

DEFAULT_FILE = Path("data/purlin_girt_design.xlsx")

THEME_CSS = """
<style>
    :root {
        --brand: #1f4e79;
        --brand-2: #2f75b5;
        --ink: #172033;
        --muted: #64748b;
        --card: rgba(255, 255, 255, 0.92);
        --line: #dbe4ef;
        --success: #12805c;
        --warning: #ad6500;
    }
    .stApp {
        background:
            radial-gradient(circle at top left, rgba(47,117,181,0.14), transparent 32rem),
            linear-gradient(180deg, #f7fafc 0%, #eef4f9 100%);
        color: var(--ink);
    }
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #102a43 0%, #1f4e79 100%);
    }
    [data-testid="stSidebar"] * { color: #f8fafc; }
    [data-testid="stSidebar"] .stSelectbox label,
    [data-testid="stSidebar"] .stFileUploader label,
    [data-testid="stSidebar"] .stCheckbox label,
    [data-testid="stSidebar"] .stTextInput label { color: #f8fafc !important; }
    .hero {
        padding: 2rem 2.25rem;
        border: 1px solid rgba(31,78,121,0.14);
        border-radius: 28px;
        background: linear-gradient(135deg, #ffffff 0%, #eaf3fb 100%);
        box-shadow: 0 20px 55px rgba(15, 23, 42, 0.08);
        margin-bottom: 1.35rem;
    }
    .eyebrow {
        color: var(--brand-2);
        font-weight: 800;
        text-transform: uppercase;
        letter-spacing: .1em;
        font-size: .78rem;
        margin-bottom: .35rem;
    }
    .hero h1 {
        color: var(--ink);
        margin: 0 0 .55rem 0;
        font-size: clamp(2.1rem, 4vw, 3.6rem);
        line-height: 1.04;
    }
    .hero p { color: var(--muted); max-width: 72rem; font-size: 1.05rem; margin: 0; }
    .section-card {
        background: var(--card);
        border: 1px solid var(--line);
        border-radius: 22px;
        padding: 1.25rem;
        box-shadow: 0 12px 36px rgba(15, 23, 42, 0.06);
        height: 100%;
    }
    .section-card h3 { margin-top: 0; color: var(--brand); }
    .status-pass {
        color: var(--success);
        font-weight: 800;
    }
    .status-review {
        color: var(--warning);
        font-weight: 800;
    }
    div[data-testid="stMetric"] {
        background: rgba(255,255,255,0.92);
        border: 1px solid var(--line);
        border-radius: 18px;
        padding: 1rem;
        box-shadow: 0 10px 28px rgba(15, 23, 42, 0.06);
    }
    div[data-testid="stMetric"] label { color: var(--muted) !important; }
    .small-note { color: var(--muted); font-size: .9rem; }
</style>
"""


@dataclass(frozen=True)
class DesignInputs:
    span_m: float
    bay_spacing_m: float
    effective_length_m: float
    member_spacing_m: float
    roof_slope_x: float
    roof_slope_y: float
    dead_load_kg_m2: float
    collateral_load_kg_m2: float
    live_load_kg_m2: float
    wind_load_kg_m2: float
    wind_pressure_coeff: float
    fy_mpa: float


@dataclass(frozen=True)
class SectionInputs:
    thickness_mm: float
    depth_mm: float
    b1_mm: float
    b2_mm: float
    lip1_mm: float
    lip2_mm: float


@dataclass(frozen=True)
class DesignResult:
    gravity_load_kg_m: float
    wind_load_kg_m: float
    span_moment_kg_m: float
    support_moment_kg_m: float
    governing_moment_kg_m: float
    demand_stress_kg_cm2: float
    allowable_stress_kg_cm2: float
    utilization: float
    load_direction: str


@st.cache_data(show_spinner=False)
def get_workbook_bytes(uploaded_bytes: bytes | None) -> bytes:
    if uploaded_bytes is not None:
        return uploaded_bytes
    return DEFAULT_FILE.read_bytes()


@st.cache_data(show_spinner=False)
def workbook_sheet_names(file_bytes: bytes) -> list[str]:
    workbook = load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=False)
    return workbook.sheetnames


@st.cache_data(show_spinner=False)
def workbook_stats(file_bytes: bytes) -> dict[str, Any]:
    workbook = load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=False)
    formula_count = 0
    populated_count = 0
    sheet_rows = []
    for sheet in workbook.worksheets:
        sheet_formula_count = 0
        sheet_populated_count = 0
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value is None:
                    continue
                sheet_populated_count += 1
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    sheet_formula_count += 1
        formula_count += sheet_formula_count
        populated_count += sheet_populated_count
        sheet_rows.append(
            {
                "Sheet": sheet.title,
                "Rows": sheet.max_row,
                "Columns": sheet.max_column,
                "Populated cells": sheet_populated_count,
                "Formula cells": sheet_formula_count,
            }
        )
    return {
        "sheet_count": len(workbook.sheetnames),
        "formula_count": formula_count,
        "populated_count": populated_count,
        "sheets": sheet_rows,
    }


@st.cache_data(show_spinner=False)
def read_sheet(file_bytes: bytes, sheet_name: str, header_row: int | None) -> pd.DataFrame:
    header = None if header_row is None else header_row
    df = pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name, header=header)
    return df.dropna(axis=0, how="all").dropna(axis=1, how="all")


@st.cache_data(show_spinner=False)
def extract_reference_items(file_bytes: bytes) -> pd.DataFrame:
    workbook = load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=False)
    rows: list[dict[str, Any]] = []
    keywords = ("LOAD", "COMBINATION", "CODE", "CLAUSE", "MOMENT", "SECTION", "AS PER")
    for sheet in workbook.worksheets:
        for row in sheet.iter_rows():
            values = [cell.value for cell in row if cell.value not in (None, "")]
            if not values:
                continue
            text = " | ".join(str(value).strip() for value in values)
            has_formula = any(isinstance(value, str) and value.startswith("=") for value in values)
            if has_formula or any(keyword in text.upper() for keyword in keywords):
                rows.append(
                    {
                        "Sheet": sheet.title,
                        "Row": row[0].row,
                        "Reference from workbook": text[:260],
                    }
                )
    return pd.DataFrame(rows)


def safe_float(value: Any, fallback: float = 0.0) -> float:
    try:
        if value is None or value == "":
            return fallback
        return float(value)
    except (TypeError, ValueError):
        return fallback


@st.cache_data(show_spinner=False)
def extract_design_defaults(file_bytes: bytes, sheet_name: str) -> tuple[DesignInputs, SectionInputs]:
    workbook = load_workbook(io.BytesIO(file_bytes), data_only=True)
    sheet = workbook[sheet_name]
    is_girt = "GIRT" in sheet_name.upper()
    section_row = 38 if is_girt else 45
    design = DesignInputs(
        span_m=safe_float(sheet["E6"].value, 35.5),
        bay_spacing_m=safe_float(sheet["E7"].value, 9.347),
        effective_length_m=safe_float(sheet["E8"].value, safe_float(sheet["E7"].value, 9.347)),
        member_spacing_m=safe_float(sheet["E9"].value, 1.5),
        roof_slope_x=safe_float(sheet["E10"].value, 10.0),
        roof_slope_y=safe_float(sheet["E11"].value, 1.0),
        dead_load_kg_m2=safe_float(sheet["E12"].value, 15.0),
        collateral_load_kg_m2=safe_float(sheet["E13"].value, 0.0),
        live_load_kg_m2=safe_float(sheet["E14"].value, 0.0),
        wind_load_kg_m2=safe_float(sheet["E15"].value, 130.0),
        wind_pressure_coeff=safe_float(sheet["E16"].value, 1.4),
        fy_mpa=safe_float(sheet["E17"].value, 345.0),
    )
    section = SectionInputs(
        thickness_mm=safe_float(sheet[f"B{section_row}"].value, 2.5),
        depth_mm=safe_float(sheet[f"H{section_row}"].value, 250.0),
        b1_mm=safe_float(sheet[f"D{section_row}"].value, 64.0),
        b2_mm=safe_float(sheet[f"E{section_row}"].value, 66.0),
        lip1_mm=safe_float(sheet[f"F{section_row}"].value, 20.0),
        lip2_mm=safe_float(sheet[f"G{section_row}"].value, 20.0),
    )
    return design, section


def section_properties(section: SectionInputs) -> dict[str, float]:
    t = section.thickness_mm
    web_mm = max(section.depth_mm - (2 * t), 0.0)
    area_cm2 = (web_mm * t + section.b1_mm * t + section.b2_mm * t + max(section.lip1_mm - t, 0) * t + max(section.lip2_mm - t, 0) * t) / 100
    weight_kg_m = 7850 * area_cm2 / 10000

    plates = [
        (t, web_mm, t / 2, t + web_mm / 2),
        (section.b1_mm, t, section.b1_mm / 2, t / 2),
        (section.b2_mm, t, section.b2_mm / 2, section.depth_mm - t / 2),
        (t, max(section.lip1_mm - t, 0), section.b1_mm - t / 2, t + max(section.lip1_mm - t, 0) / 2),
        (t, max(section.lip2_mm - t, 0), section.b2_mm - t / 2, section.depth_mm - t - max(section.lip2_mm - t, 0) / 2),
    ]
    total_area = sum(width * height for width, height, _, _ in plates)
    y_bar = sum(width * height * y for width, height, _, y in plates) / total_area if total_area else 0
    ixx_mm4 = sum((width * height**3) / 12 + width * height * (y - y_bar) ** 2 for width, height, _, y in plates)
    ixx_cm4 = ixx_mm4 / 10000
    z_top_cm3 = ixx_cm4 / (y_bar / 10) if y_bar else 0
    z_bottom_cm3 = ixx_cm4 / ((section.depth_mm - y_bar) / 10) if section.depth_mm > y_bar else 0
    controlling_z_cm3 = min(value for value in (z_top_cm3, z_bottom_cm3) if value > 0)
    return {
        "Web depth (mm)": web_mm,
        "Area (cm²)": area_cm2,
        "Weight (kg/m)": weight_kg_m,
        "Centroid from top (cm)": y_bar / 10,
        "Ixx (cm⁴)": ixx_cm4,
        "Z top (cm³)": z_top_cm3,
        "Z bottom (cm³)": z_bottom_cm3,
        "Controlling Zx (cm³)": controlling_z_cm3,
    }


def calculate_design(member_type: str, bay_type: str, design: DesignInputs, section: SectionInputs) -> DesignResult:
    is_girt = member_type == "Girt"
    is_end_bay = bay_type == "End bay"
    kx = design.roof_slope_x / math.sqrt(design.roof_slope_x**2 + design.roof_slope_y**2) if not is_girt else 1.0

    if is_girt:
        gravity_load = design.dead_load_kg_m2 * design.member_spacing_m
        wind_load = design.wind_load_kg_m2 * design.wind_pressure_coeff * design.member_spacing_m
    else:
        gravity_load = (design.dead_load_kg_m2 + design.live_load_kg_m2 + design.collateral_load_kg_m2) * design.member_spacing_m * kx
        wind_load = (design.wind_load_kg_m2 * design.wind_pressure_coeff - design.dead_load_kg_m2 * kx) * design.member_spacing_m

    if is_end_bay:
        span_coeff = 0.0772
        support_coeff = 0.1071
        moment_span_length = design.bay_spacing_m
    else:
        span_coeff = 0.0364
        support_coeff = 0.0714
        moment_span_length = design.effective_length_m

    span_moment = span_coeff * max(gravity_load, wind_load) * moment_span_length**2
    support_moment = support_coeff * max(gravity_load, wind_load) * moment_span_length**2
    governing_moment = max(span_moment, support_moment)
    props = section_properties(section)
    demand_stress = governing_moment * 100 / props["Controlling Zx (cm³)"] if props["Controlling Zx (cm³)"] else 0
    allowable_stress = 0.60 * design.fy_mpa * 10.1972
    utilization = demand_stress / allowable_stress if allowable_stress else 0
    return DesignResult(
        gravity_load_kg_m=gravity_load,
        wind_load_kg_m=wind_load,
        span_moment_kg_m=span_moment,
        support_moment_kg_m=support_moment,
        governing_moment_kg_m=governing_moment,
        demand_stress_kg_cm2=demand_stress,
        allowable_stress_kg_cm2=allowable_stress,
        utilization=utilization,
        load_direction="Wind uplift / lateral" if wind_load > gravity_load else "Gravity downward",
    )


def status_text(passed: bool) -> str:
    css_class = "status-pass" if passed else "status-review"
    label = "PASS" if passed else "REVIEW"
    return f"<span class='{css_class}'>{label}</span>"


def render_hero() -> None:
    st.markdown(
        """
        <div class="hero">
            <div class="eyebrow">Excel reference converted to a professional engineering app</div>
            <h1>Purlin & Girt Design Studio</h1>
            <p>Review workbook-derived design assumptions, run high-level member checks, inspect Z-section properties,
            and keep the original Excel calculation guide available as an auditable reference.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_metric_row(stats: dict[str, Any], result: DesignResult, props: dict[str, float]) -> None:
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Workbook sheets", f"{stats['sheet_count']}")
    col2.metric("Reference formulas", f"{stats['formula_count']:,}")
    col3.metric("Governing moment", f"{result.governing_moment_kg_m:,.0f} kg-m")
    col4.metric("Utilization", f"{result.utilization:.2f}", delta="Target ≤ 1.00")
    st.caption(f"Estimated section weight: {props['Weight (kg/m)']:.2f} kg/m · Direction: {result.load_direction}")


def main() -> None:
    st.markdown(THEME_CSS, unsafe_allow_html=True)

    with st.sidebar:
        st.header("Project setup")
        uploaded = st.file_uploader("Upload an updated Excel reference", type=["xlsx", "xlsm"])
        file_bytes = get_workbook_bytes(uploaded.getvalue() if uploaded else None)
        filename = uploaded.name if uploaded else DEFAULT_FILE.name
        sheet_names = workbook_sheet_names(file_bytes)
        design_sheet = st.selectbox("Reference sheet", sheet_names)
        member_type = "Girt" if "GIRT" in design_sheet.upper() else "Purlin"
        bay_type = "End bay" if "END BAY" in design_sheet.upper() else "Interior bay"
        st.success(f"Loaded {filename}")
        st.caption("Inputs below start from the selected workbook sheet and can be adjusted for quick scenarios.")

    stats = workbook_stats(file_bytes)
    workbook_design, workbook_section = extract_design_defaults(file_bytes, design_sheet)

    with st.sidebar:
        st.divider()
        st.subheader("Scenario inputs")
        span_m = st.number_input("Building span (m)", 0.0, 250.0, workbook_design.span_m, step=0.1)
        bay_spacing_m = st.number_input("Bay spacing L (m)", 0.1, 50.0, workbook_design.bay_spacing_m, step=0.1)
        effective_length_m = st.number_input("Effective length Le (m)", 0.1, 50.0, workbook_design.effective_length_m, step=0.1)
        member_spacing_m = st.number_input("Purlin/Girt spacing Ps (m)", 0.1, 10.0, workbook_design.member_spacing_m, step=0.1)
        dead_load = st.number_input("Dead load DL (kg/m²)", 0.0, 500.0, workbook_design.dead_load_kg_m2, step=1.0)
        collateral_load = st.number_input("Collateral load CL (kg/m²)", 0.0, 500.0, workbook_design.collateral_load_kg_m2, step=1.0)
        live_load = st.number_input("Live load LL (kg/m²)", 0.0, 500.0, workbook_design.live_load_kg_m2, step=1.0)
        wind_load = st.number_input("Wind load WL (kg/m²)", 0.0, 500.0, workbook_design.wind_load_kg_m2, step=1.0)
        wind_coeff = st.number_input("Wind pressure coefficient Cp", 0.0, 5.0, workbook_design.wind_pressure_coeff, step=0.1)
        fy_mpa = st.number_input("Steel grade Fy (MPa)", 100.0, 700.0, workbook_design.fy_mpa, step=5.0)

    design = DesignInputs(
        span_m=span_m,
        bay_spacing_m=bay_spacing_m,
        effective_length_m=effective_length_m,
        member_spacing_m=member_spacing_m,
        roof_slope_x=workbook_design.roof_slope_x,
        roof_slope_y=workbook_design.roof_slope_y,
        dead_load_kg_m2=dead_load,
        collateral_load_kg_m2=collateral_load,
        live_load_kg_m2=live_load,
        wind_load_kg_m2=wind_load,
        wind_pressure_coeff=wind_coeff,
        fy_mpa=fy_mpa,
    )

    render_hero()

    section_col1, section_col2, section_col3, section_col4, section_col5, section_col6 = st.columns(6)
    thickness = section_col1.number_input("t (mm)", 0.5, 10.0, workbook_section.thickness_mm, step=0.1)
    depth = section_col2.number_input("D (mm)", 50.0, 500.0, workbook_section.depth_mm, step=5.0)
    b1 = section_col3.number_input("b1 (mm)", 10.0, 200.0, workbook_section.b1_mm, step=1.0)
    b2 = section_col4.number_input("b2 (mm)", 10.0, 200.0, workbook_section.b2_mm, step=1.0)
    lip1 = section_col5.number_input("L1 (mm)", 0.0, 80.0, workbook_section.lip1_mm, step=1.0)
    lip2 = section_col6.number_input("L2 (mm)", 0.0, 80.0, workbook_section.lip2_mm, step=1.0)
    section = SectionInputs(thickness, depth, b1, b2, lip1, lip2)
    props = section_properties(section)
    result = calculate_design(member_type, bay_type, design, section)

    render_metric_row(stats, result, props)

    overview_tab, design_tab, section_tab, reference_tab = st.tabs(
        ["Executive summary", "Design workspace", "Section properties", "Workbook reference"]
    )

    with overview_tab:
        left, right = st.columns([1.15, 0.85])
        with left:
            st.markdown("<div class='section-card'>", unsafe_allow_html=True)
            st.subheader(f"{member_type} · {bay_type} review")
            summary_df = pd.DataFrame(
                [
                    {"Check": "Depth-to-thickness limit", "Workbook basis": "IS:801 clause 5.2.4", "Result": "PASS" if depth < 150 * thickness else "REVIEW"},
                    {"Check": "Preliminary bending utilization", "Workbook basis": "Moment / section modulus", "Result": "PASS" if result.utilization <= 1 else "REVIEW"},
                    {"Check": "Load case governing", "Workbook basis": "DL+LL+CL vs WL-DL", "Result": result.load_direction},
                ]
            )
            st.dataframe(summary_df, use_container_width=True, hide_index=True)
            st.markdown(
                "<p class='small-note'>This app preserves the workbook as the reference guide while presenting the design in a cleaner review workflow. Final engineering approval should use the governing project code, load path, bracing, connections, and signed calculations.</p>",
                unsafe_allow_html=True,
            )
            st.markdown("</div>", unsafe_allow_html=True)
        with right:
            st.markdown("<div class='section-card'>", unsafe_allow_html=True)
            st.subheader("Workbook intelligence")
            st.write(pd.DataFrame(stats["sheets"]))
            st.markdown("</div>", unsafe_allow_html=True)

    with design_tab:
        col_a, col_b = st.columns(2)
        with col_a:
            st.markdown("<div class='section-card'>", unsafe_allow_html=True)
            st.subheader("Load calculations")
            load_df = pd.DataFrame(
                [
                    {"Item": "Gravity combination", "Value": result.gravity_load_kg_m, "Unit": "kg/m"},
                    {"Item": "Wind combination", "Value": result.wind_load_kg_m, "Unit": "kg/m"},
                    {"Item": "Maximum span moment", "Value": result.span_moment_kg_m, "Unit": "kg-m"},
                    {"Item": "Maximum support moment", "Value": result.support_moment_kg_m, "Unit": "kg-m"},
                ]
            )
            st.dataframe(load_df, use_container_width=True, hide_index=True)
            st.markdown("</div>", unsafe_allow_html=True)
        with col_b:
            st.markdown("<div class='section-card'>", unsafe_allow_html=True)
            st.subheader("Design status")
            st.markdown(f"Depth check: {status_text(depth < 150 * thickness)}", unsafe_allow_html=True)
            st.markdown(f"Utilization check: {status_text(result.utilization <= 1)}", unsafe_allow_html=True)
            st.progress(min(result.utilization, 1.0), text=f"Bending utilization {result.utilization:.2f}")
            st.write(
                {
                    "Demand stress (kg/cm²)": round(result.demand_stress_kg_cm2, 2),
                    "Allowable screening stress (kg/cm²)": round(result.allowable_stress_kg_cm2, 2),
                    "Controlling Zx (cm³)": round(props["Controlling Zx (cm³)"], 2),
                }
            )
            st.markdown("</div>", unsafe_allow_html=True)

    with section_tab:
        st.subheader("Calculated Z-section properties")
        prop_df = pd.DataFrame([{"Property": key, "Value": value} for key, value in props.items()])
        st.dataframe(prop_df, use_container_width=True, hide_index=True)
        st.caption("Section-property calculations mirror the worksheet's Z-section intent and are intended for fast review, not a substitute for complete code design.")

    with reference_tab:
        st.subheader("Excel reference guide")
        ref_df = extract_reference_items(file_bytes)
        search_text = st.text_input("Search formulas, clauses, and workbook notes")
        if search_text:
            ref_df = ref_df[ref_df.astype(str).apply(lambda row: row.str.contains(search_text, case=False, na=False).any(), axis=1)]
        st.dataframe(ref_df, use_container_width=True, height=360, hide_index=True)

        with st.expander("Open raw worksheet"):
            raw_sheet = st.selectbox("Worksheet", sheet_names, key="raw_sheet")
            use_header = st.checkbox("Use first row as header", value=False)
            raw_df = read_sheet(file_bytes, raw_sheet, 0 if use_header else None)
            st.dataframe(raw_df, use_container_width=True, height=520)
            csv = raw_df.to_csv(index=False).encode("utf-8")
            st.download_button(
                "Download current worksheet as CSV",
                data=csv,
                file_name=f"{raw_sheet}_reference.csv".replace("/", "_"),
                mime="text/csv",
            )


if __name__ == "__main__":
    main()
