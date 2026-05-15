# Purlin & Girt Design Studio

A professional Streamlit application that turns the supplied Excel workbook reference into an interactive structural-design review experience.

The included workbook remains the source reference:

`data/purlin_girt_design.xlsx`

## What the app does

- Loads the included Excel design guide by default, with support for uploading revised `.xlsx` / `.xlsm` references.
- Extracts workbook sheets, formula counts, populated-cell counts, default design inputs, and Z-section dimensions.
- Provides an executive summary for purlin and girt end/interior bay scenarios.
- Offers editable design inputs for load combinations, member spacing, steel grade, and Z-section geometry.
- Calculates high-level loads, moments, section properties, and preliminary utilization checks.
- Keeps the original workbook available in a searchable reference tab for auditability.
- Allows raw worksheet review and CSV export.

> Note: The app is a professional review and visualization layer around the workbook reference. Final structural design approval should still be completed by a qualified engineer using the governing project code, bracing assumptions, connections, and signed calculations.

## Run locally

Windows PowerShell:

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
streamlit run app.py
```

macOS/Linux:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

## Project structure

```text
.
├── app.py
├── requirements.txt
├── README.md
└── data/
    └── purlin_girt_design.xlsx
```
