"""
PDF -> Excel converter, Streamlit app.

Run locally:   streamlit run app.py
Deploy:        see README.md
"""
import time

import pandas as pd
import pdfplumber
import streamlit as st

from converter import extract_tables, extract_text, extract_ocr, sheets_to_excel_bytes

st.set_page_config(page_title="PDF to Excel Converter", page_icon="\U0001F4C4", layout="wide")

st.title("\U0001F4C4 PDF \u2192 Excel Converter")
st.caption("Upload a PDF, choose how to read it, preview the result, and download an .xlsx file.")

with st.sidebar:
    st.header("How it works")
    st.markdown(
        "**Extract tables** \u2014 best for digital PDFs (exported reports, "
        "invoices, statements) that have real tables.\n\n"
        "**Extract all text** \u2014 fallback for digital PDFs without a clean "
        "table grid; one row per line of text.\n\n"
        "**OCR** \u2014 the only mode that works on **scanned / photographed** "
        "pages, since those are images with no text layer at all.\n\n"
        "\u26a0\ufe0f OCR reads printed/typed characters reasonably well, but "
        "**handwriting comes out unreliable** and needs manual review \u2014 "
        "it is not a substitute for reading the original."
    )
    st.divider()
    st.caption("Runs entirely on this server. Files aren't stored after your session ends.")

uploaded = st.file_uploader("Upload a PDF", type=["pdf"])

if uploaded is not None:
    pdf_bytes = uploaded.getvalue()
    try:
        with pdfplumber.open(pd.io.common.BytesIO(pdf_bytes)) as pdf:
            num_pages = len(pdf.pages)
    except Exception as e:
        st.error(f"Couldn't open this PDF: {e}")
        st.stop()

    st.success(f"Loaded **{uploaded.name}** \u2014 {num_pages} page(s).")

    col1, col2 = st.columns([1, 1])
    with col1:
        mode_label = st.radio(
            "Extraction mode",
            ["Extract tables", "Extract all text", "OCR (scanned / image PDFs)"],
            help="Not sure which to pick? Try 'Extract tables' first. If you get "
                 "an empty result, the app will tell you to switch to OCR.",
        )
    with col2:
        if num_pages > 1:
            page_from, page_to = st.slider(
                "Pages to process", 1, num_pages, (1, num_pages))
        else:
            page_from, page_to = 1, 1
            st.write("Single-page document \u2014 processing page 1.")

    with st.expander("Options"):
        split_columns = st.checkbox(
            "Try to split text into columns (on double-spaces / tabs)",
            value=True,
            help="Only applies to 'Extract all text' and 'OCR' modes.")
        combine = st.checkbox(
            "Combine everything into a single sheet (adds a 'Source' column)",
            value=False)
        dpi = st.slider("OCR image resolution (DPI)", 150, 400, 300, step=50,
                         help="Higher = more accurate but slower. Only applies to OCR mode.")

    if st.button("Convert", type="primary"):
        t0 = time.time()
        with st.spinner("Extracting\u2026"):
            if mode_label == "Extract tables":
                result = extract_tables(pdf_bytes, page_from, page_to)
            elif mode_label == "Extract all text":
                result = extract_text(pdf_bytes, page_from, page_to, split_columns=split_columns)
            else:
                progress = st.progress(0.0, text="Running OCR\u2026")
                result = extract_ocr(
                    pdf_bytes, page_from, page_to, dpi=dpi, split_columns=split_columns,
                    progress_callback=lambda frac: progress.progress(frac, text=f"Running OCR\u2026 {int(frac*100)}%"),
                )
                progress.empty()

        elapsed = time.time() - t0

        for w in result.warnings:
            st.warning(w)

        if result.sheets:
            st.subheader(f"Preview \u2014 {len(result.sheets)} sheet(s) in {elapsed:.1f}s")
            for name, df in result.sheets.items():
                with st.expander(f"{name}  \u00b7  {df.shape[0]} rows \u00d7 {df.shape[1]} cols", expanded=len(result.sheets) == 1):
                    st.dataframe(df, use_container_width=True)

            excel_bytes = sheets_to_excel_bytes(result.sheets, combine=combine)
            out_name = uploaded.name.rsplit(".", 1)[0] + "_converted.xlsx"
            st.download_button(
                "\u2b07\ufe0f Download Excel file",
                data=excel_bytes,
                file_name=out_name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
        else:
            st.info("Nothing was extracted from the selected pages with this mode.")
else:
    st.info("Upload a PDF to get started.")
