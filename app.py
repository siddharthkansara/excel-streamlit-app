# app.py
from datetime import datetime
from io import BytesIO

import streamlit as st

from excel_parser import process_excel
from grinding_parser import process_grinding_excel
from extractor_core import scan_months

st.title("Excel Production Data Extractor")

mode = st.radio(
    "What do you want to extract?",
    ["Heading machines (HD)", "Grinding machines (SG / WMW / CLG)"],
)

uploaded_file = st.file_uploader("Upload your Excel file", type=["xlsx", "xls"])


@st.cache_data(show_spinner=False)
def find_months(file_bytes: bytes):
    return scan_months(BytesIO(file_bytes))


@st.cache_data(show_spinner=False)
def run_extraction(mode_key: str, file_bytes: bytes, months: tuple):
    """Runs the chosen extractor once per (mode, file, months) so clicking download doesn't re-process."""
    source = BytesIO(file_bytes)
    chosen = list(months) or None
    if mode_key == "hd":
        result = process_excel(source, months=chosen)
    else:
        result = process_grinding_excel(source, months=chosen)
    return result.getvalue(), list(getattr(result, "warnings", []))


def month_label(m: str) -> str:
    return datetime.strptime(m, "%Y-%m").strftime("%b %Y")


if uploaded_file is not None:
    is_hd = mode.startswith("Heading")
    file_bytes = uploaded_file.getvalue()
    try:
        with st.spinner("Reading the months in your file..."):
            all_months = find_months(file_bytes)

        selected = st.multiselect(
            "Months to include in the report",
            options=all_months,
            default=all_months,
            format_func=month_label,
            help="The report also has a month picker inside Excel (Operator_Lookup and Operator_Ranking).",
        )
        if not selected:
            st.warning("Pick at least one month.")
        else:
            months_arg = tuple(selected) if len(selected) < len(all_months) else tuple()
            st.info("Processing file..." + ("" if is_hd else " (the grinding report builds many sheets, give it a moment)"))
            with st.spinner("Working..."):
                output_excel, warnings = run_extraction("hd" if is_hd else "grinding", file_bytes, months_arg)
            st.success("Processing complete!")
            for w in warnings:
                st.warning(w)
            st.download_button(
                label="Download Processed Excel" if is_hd else "Download Grinding Report",
                data=output_excel,
                file_name="processed_data.xlsx" if is_hd else "grinding_data.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
    except Exception as e:
        st.error(f"Error while processing: {e}")
