import re
from io import BytesIO

import fitz  # PyMuPDF
import pandas as pd
import streamlit as st

st.set_page_config(page_title="P&ID Text Extractor", layout="wide")
st.title("P&ID Text Extractor")
st.caption("Upload a vector P&ID PDF. The app finds tag numbers, pressures "
           "and capacities in the drawing text. Always verify against the drawing.")

# ---------------------------------------------------------------
# PATTERNS - edit these to match your company's drawing standard
# ---------------------------------------------------------------
# Tag numbers like P-101A, V-201, E-3001, PSV-1001, TK-101
TAG_PATTERN = r"\b[A-Z]{1,4}-\d{2,5}[A-Z]{0,2}\b"

# Pressure like 10 barg, 5.5 bar, 150 psig, 1.2 MPa, 3 kg/cm2g
PRESSURE_PATTERN = (
    r"(\d+(?:\.\d+)?)\s*"
    r"(barg|bara|bar\(g\)|bar|kpag|kpa|mpag|mpa|psig|psia|psi|"
    r"kg/cm2g|kg/cm²g|kg/cm2|kg/cm²)(?![A-Za-z])"
)

# Capacity like 50 m3/h, 120 L/min, 2000 kW, 10 t/h
CAPACITY_PATTERN = (
    r"(\d+(?:[.,]\d+)?)\s*"
    r"(nm3/h|nm³/h|m3/hr|m³/hr|m3/h|m³/h|m3|m³|l/min|lpm|l/s|"
    r"kg/hr|kg/h|t/h|tph|kw|mw|hp|usgpm|gpm|bpd|bbl)(?![A-Za-z])"
)
# ---------------------------------------------------------------


def snippet(text, start, end, width=40):
    """Return the text around a match so you can see its context."""
    return text[max(0, start - width): min(len(text), end + width)].strip()


uploaded = st.file_uploader("Upload a P&ID (PDF)", type="pdf")
extra = st.text_input(
    "Extra keywords to search for (comma separated), e.g. design pressure, MAWP, insulation"
)

if uploaded:
    pdf = fitz.open(stream=uploaded.read(), filetype="pdf")
    st.write(f"Pages: {len(pdf)}")

    tag_pages = {}
    pressure_rows, capacity_rows, keyword_rows = [], [], []
    pages_without_text = []

    keywords = [k.strip() for k in extra.split(",") if k.strip()]

    for i, page in enumerate(pdf):
        page_no = i + 1
        raw = page.get_text("text")
        if not raw.strip():
            pages_without_text.append(page_no)
            continue

        # Put the whole page on one line so values split across lines still match
        text = re.sub(r"\s+", " ", raw)

        for m in re.finditer(TAG_PATTERN, text):
            tag_pages.setdefault(m.group(0), set()).add(page_no)

        for m in re.finditer(PRESSURE_PATTERN, text, re.IGNORECASE):
            pressure_rows.append({
                "Page": page_no, "Value": m.group(1), "Unit": m.group(2),
                "Context": snippet(text, m.start(), m.end()),
            })

        for m in re.finditer(CAPACITY_PATTERN, text, re.IGNORECASE):
            capacity_rows.append({
                "Page": page_no, "Value": m.group(1), "Unit": m.group(2),
                "Context": snippet(text, m.start(), m.end()),
            })

        for kw in keywords:
            for m in re.finditer(re.escape(kw), text, re.IGNORECASE):
                keyword_rows.append({
                    "Page": page_no, "Keyword": kw,
                    "Context": snippet(text, m.start(), m.end(), width=60),
                })

    if pages_without_text:
        st.warning(
            f"No text found on page(s) {pages_without_text}. "
            "These may be scanned images, not vector PDF."
        )

    tags_df = pd.DataFrame(
        [{"Tag": t, "Pages": ", ".join(str(p) for p in sorted(pg))}
         for t, pg in sorted(tag_pages.items())],
        columns=["Tag", "Pages"],
    )
    pressure_df = pd.DataFrame(pressure_rows, columns=["Page", "Value", "Unit", "Context"])
    capacity_df = pd.DataFrame(capacity_rows, columns=["Page", "Value", "Unit", "Context"])
    keyword_df = pd.DataFrame(keyword_rows, columns=["Page", "Keyword", "Context"])

    tab1, tab2, tab3, tab4 = st.tabs(
        [f"Tags ({len(tags_df)})", f"Pressure ({len(pressure_df)})",
         f"Capacity ({len(capacity_df)})", f"Keywords ({len(keyword_df)})"]
    )
    with tab1:
        st.dataframe(tags_df)
    with tab2:
        st.dataframe(pressure_df)
    with tab3:
        st.dataframe(capacity_df)
    with tab4:
        st.dataframe(keyword_df)

    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        tags_df.to_excel(writer, sheet_name="Tags", index=False)
        pressure_df.to_excel(writer, sheet_name="Pressure", index=False)
        capacity_df.to_excel(writer, sheet_name="Capacity", index=False)
        keyword_df.to_excel(writer, sheet_name="Keywords", index=False)

    st.download_button(
        "Download as Excel",
        data=buffer.getvalue(),
        file_name="pid_extraction.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
