# Streamlit Excel App

This repository contains a Streamlit app built around the uploaded Excel workbook:

`data/purlin_girt_design.xlsx`

## Features

- Loads the included Excel workbook by default
- Allows uploading another Excel file
- Sheet selector
- Table search/filter
- Row, column, and sheet count metrics
- Download current view as CSV

## Run locally

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

On macOS/Linux:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
```

## Project structure

```text
streamlit_excel_repo/
├── app.py
├── requirements.txt
├── README.md
├── .gitignore
├── .streamlit/
│   └── config.toml
└── data/
    └── purlin_girt_design.xlsx
```
