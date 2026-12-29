# app.py
from io import BytesIO

import streamlit as st

from excel_parser import process_excel
from grinding_parser import process_grinding_excel

st.title("Excel Production Data Extractor")

mode = st.radio(
    "What do you want to extract?",
    ["Heading machines (HD)", "Grinding machines (SG / WMW / CLG)"],
)

uploaded_file = st.file_uploader("Upload your Excel file", type=["xlsx", "xls"])


@st.cache_data(show_spinner=False)
def run_extraction(mode_key: str, file_bytes: bytes) -> bytes:
    """Runs the chosen extractor once per (mode, file) so clicking download doesn't re-process."""
    source = BytesIO(file_bytes)
    if mode_key == "hd":
        return process_excel(source).getvalue()
    return process_grinding_excel(source).getvalue()


if uploaded_file is not None:
    is_hd = mode.startswith("Heading")
    st.info("Processing file..." + ("" if is_hd else " (the grinding report builds many sheets, give it a moment)"))
    try:
        with st.spinner("Working..."):
            output_excel = run_extraction("hd" if is_hd else "grinding", uploaded_file.getvalue())
        st.success("Processing complete!")
        st.download_button(
            label="Download Processed Excel" if is_hd else "Download Grinding Report",
            data=output_excel,
            file_name="processed_data.xlsx" if is_hd else "grinding_data.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    except Exception as e:
        st.error(f"Error while processing: {e}")
