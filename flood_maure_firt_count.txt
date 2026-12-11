import io
import re
import time
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

st.set_page_config(page_title="Year-wise Treatment Event Extractor", layout="wide")
st.title("🌾 Year-wise Treatment Event Extractor")
st.write("Upload Excel workbooks and extract year-wise field events, fertilizer and manure amounts.")

EXCLUDED = {
    "README", "VALIDATIONS", "SITE", "INITIAL SOIL", "TREATMENT NAME",
    "RAW SOC_BD", "FINAL SOC_BD", "RAW_BIOMASS", "FINAL_BIOMASS",
    "COMPARISON SHEET", "RAW_GHG", "GHG VALUE", "GHG COMPARISON",
    "CULT LOOKUP TABLES", "TILLAGE MACHINE", "ESXPCXFC", "EXPERIMENT DETAILS"
}
FERTILIZERS = ["urea", "ammonium", "nitrate", "phosphate", "sulphate"]
MANURES = ["farmyard manure", "straw", "compost", "bean cake", "green manure", "sewage sludge"]
MANURE_LABELS = {
    "farmyard manure": "Farmyard manure", "straw": "Straw",
    "compost": "Compost", "bean cake": "Bean cake",
    "green manure": "Green manure", "sewage sludge": "Sewage sludge"
}
COLUMNS = [
    "Paper name", "Site name", "Site ID", "Treatment name", "Year",
    "No. of Flood start/year", "No. of Flood end/year",
    "No. of Tillage/year", "No. of Irrigation/year",
    "Urea amount/year/ha", "Ammonium amount/year/ha",
    "Nitrate amount/year/ha", "Phosphate amount/year/ha",
    "Sulphate amount/year/ha", "Farmyard manure amount/year/ha",
    "Straw amount/year/ha", "Compost amount/year/ha",
    "Bean cake amount/year/ha", "Green manure amount/year/ha",
    "Sewage sludge amount/year/ha", "Other manure types",
    "Fertilizer units", "Manure units"
]

def norm(x):
    if x is None or pd.isna(x):
        return ""
    return re.sub(r"\s+", " ", str(x).strip()).lower()

def find_col(columns, names):
    lookup = {norm(c): c for c in columns}
    for name in names:
        if norm(name) in lookup:
            return lookup[norm(name)]
    return None

def classify(description, categories):
    d = norm(description)
    for c in sorted(categories, key=len, reverse=True):
        if c in d:
            return c
    return ""

def excel_engine():
    try:
        import python_calamine  # noqa
        return "calamine"
    except ImportError:
        return "openpyxl"

ENGINE = excel_engine()

def inspect_workbook(data):
    """Read site metadata and treatment-sheet names/A1 values in one scan."""
    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    treatments = []
    try:
        sites = [("Unknown Site", "Unknown Site ID")]
        if "Site" in wb.sheetnames:
            ws = wb["Site"]
            rows = ws.iter_rows(values_only=True)
            header = next(rows, ())
            hmap = {norm(v): i for i, v in enumerate(header)}
            ni = next((hmap[norm(x)] for x in ["Site", "Site Name"] if norm(x) in hmap), None)
            si = next((hmap[norm(x)] for x in ["Site ID", "site_id"] if norm(x) in hmap), None)
            found = []
            for row in rows:
                if ni is not None and ni < len(row) and row[ni] not in (None, ""):
                    name = str(row[ni])
                    sid = str(row[si]) if si is not None and si < len(row) and row[si] not in (None, "") else "Unknown Site ID"
                    found.append((name, sid))
            if found:
                sites = list(dict.fromkeys(found))

        for name in wb.sheetnames:
            if name.strip().upper() in EXCLUDED:
                continue
            ws = wb[name]
            first = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
            if "event type" in [norm(v) for v in first]:
                treatment_name = str(first[0]).strip() if first and first[0] not in (None, "") else name