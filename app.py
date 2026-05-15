import io
from pathlib import Path

import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Excel Viewer - Purlin/Girt Design",
    page_icon="📊",
    layout="wide",
)

DEFAULT_FILE = Path("data/purlin_girt_design.xlsx")

st.title("📊 Excel-Based Streamlit App")
st.caption("View, filter, and download sheets from the uploaded Purlin/Girt Design workbook.")

@st.cache_data(show_spinner=False)
def load_workbook(file_bytes: bytes):
    xls = pd.ExcelFile(io.BytesIO(file_bytes))
    return xls.sheet_names

@st.cache_data(show_spinner=False)
def read_sheet(file_bytes: bytes, sheet_name: str, header_row: int | None):
    header = None if header_row is None else header_row
    return pd.read_excel(io.BytesIO(file_bytes), sheet_name=sheet_name, header=header)

with st.sidebar:
    st.header("Workbook")
    uploaded = st.file_uploader("Upload another Excel file", type=["xlsx", "xls"])
    st.info("By default, the app loads the Excel file included in the repository.")

if uploaded is not None:
    file_bytes = uploaded.getvalue()
    filename = uploaded.name
else:
    file_bytes = DEFAULT_FILE.read_bytes()
    filename = DEFAULT_FILE.name

try:
    sheet_names = load_workbook(file_bytes)
except Exception as exc:
    st.error(f"Could not read Excel file: {exc}")
    st.stop()

with st.sidebar:
    st.success(f"Loaded: {filename}")
    sheet = st.selectbox("Select sheet", sheet_names)
    use_header = st.checkbox("Use first row as header", value=True)
    header_row = 0 if use_header else None
    search_text = st.text_input("Search in displayed table")

try:
    df = read_sheet(file_bytes, sheet, header_row)
except Exception as exc:
    st.error(f"Could not read selected sheet: {exc}")
    st.stop()

# Remove completely empty rows/columns for cleaner viewing.
df = df.dropna(axis=0, how="all").dropna(axis=1, how="all")

filtered = df.copy()
if search_text:
    mask = filtered.astype(str).apply(
        lambda row: row.str.contains(search_text, case=False, na=False).any(), axis=1
    )
    filtered = filtered[mask]

col1, col2, col3 = st.columns(3)
col1.metric("Sheets", len(sheet_names))
col2.metric("Rows shown", len(filtered))
col3.metric("Columns", len(filtered.columns))

st.subheader(f"Sheet: {sheet}")
st.dataframe(filtered, use_container_width=True, height=650)

csv = filtered.to_csv(index=False).encode("utf-8")
st.download_button(
    "Download current view as CSV",
    data=csv,
    file_name=f"{sheet}_filtered.csv".replace("/", "_"),
    mime="text/csv",
)

with st.expander("Workbook sheet names"):
    st.write(sheet_names)
