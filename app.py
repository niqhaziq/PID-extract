import streamlit as st
import fitz  # PyMuPDF, reads PDFs

st.title("P&ID Analyzer")

uploaded = st.file_uploader("Upload a P&ID (PDF)", type="pdf")

if uploaded:
    pdf = fitz.open(stream=uploaded.read(), filetype="pdf")
    st.write(f"Pages: {len(pdf)}")
    for i, page in enumerate(pdf):
        text = page.get_text()
        st.subheader(f"Page {i+1}")
        st.text_area("Extracted text", text, height=300, key=i)
