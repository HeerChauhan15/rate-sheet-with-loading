"""GCL rate sheet generator. Run: streamlit run app.py
Put the 14 .xlsx files in a 'rates' folder next to this file."""
from io import BytesIO
from pathlib import Path

import streamlit as st
from openpyxl import load_workbook

RATES_DIR = Path(__file__).parent / "rates"
HEADER_ROWS = 1  # rows at the top holding tenure labels
LABEL_COLS = 1   # columns on the left holding age labels
GST = 0.18

LOANS = {
    "Business Loan": "BL",
    "Car Loan": "CL",
    "Education Loan": "EL",
    "Home Loan": "Homeloan",
    "LAP": "Lap",
    "Personal Loan": "Personal-Loan",
    "Vehicle Loan": "VL",
}


def find_file(prefix, cover):
    """Match file names ignoring spaces and case. VL-Flat is VL Level."""
    if prefix == "VL" and cover == "Level":
        cover = "Flat"
    wanted = f"{prefix}-{cover}".replace(" ", "").lower()
    for path in RATES_DIR.glob("*.xlsx"):
        if path.stem.replace(" ", "").lower() == wanted:
            return path
    return None


def build_sheet(path, loader, gross):
    wb = load_workbook(path, data_only=True)
    factor = (1 + GST if gross else 1) / (1 - loader / 100)
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=HEADER_ROWS + 1, min_col=LABEL_COLS + 1):
            for cell in row:
                try:
                    rate = float(cell.value)  # also reads numbers stored as text
                except (TypeError, ValueError):
                    continue
                cell.value = rate * factor
                cell.number_format = "0.00"
    out = BytesIO()
    wb.save(out)
    return out.getvalue()


st.set_page_config(page_title="GCL Client Calculator", page_icon="💰", layout="wide")
st.title("💰 GCL Client Calculator")
st.write("Select plan details below")

left, right = st.columns(2)
loan = left.selectbox("Select Loan Type", list(LOANS))
cover = right.selectbox("Select Type of Cover", ["Level", "Reducing"])

st.header("⚙️ Loader")
col1, col2 = st.columns(2)
loader = col1.number_input(
    "Loader %", min_value=0.0, max_value=99.0, value=None,
    placeholder="Optional (defaults to 0)",
    help="Loaded rate = rate / (1 - loader%)",
) or 0.0
basis = col2.radio(
    "Rate type", ["Net (excl. GST)", "Gross (incl. 18% GST)"], horizontal=True
)

path = find_file(LOANS[loan], cover)
if path is None:
    st.error(f"No rate file found for {loan} ({cover}) in the 'rates' folder.")
else:
    gross = basis.startswith("Gross")
    name = f"{loan}_{cover}_{loader:g}pct_{'Gross' if gross else 'Net'}.xlsx"
    st.download_button(
        "Download rate sheet", build_sheet(path, loader, gross),
        file_name=name.replace(" ", "_"),
    )
