import streamlit as st
import pandas as pd
import io
import json
from pathlib import Path
import base64
from docx import Document  # still used for PDF->DOCX output
import pdfplumber

# =========================
# PAGE CONFIG
# =========================
st.set_page_config(
    page_title="File Converter Hub",
    page_icon="📂",
    layout="centered"
)

# =========================
# CUSTOM CSS
# =========================
st.markdown("""
    <style>
    .stApp {background: linear-gradient(to right, #eef2f3, #8e9eab);}
    .header-container {display: flex; justify-content: center; align-items: center; gap: 15px; margin-bottom: 1rem;}
    .header-title {color: #2c3e50; font-weight: 700; font-size: 2.2rem; margin: 0;}
    .welcome-box {background: white; padding: 20px; border-radius: 10px; border: 1px solid #ccc; text-align: center; margin-bottom: 1rem;}
    .stFileUploader {border: 2px dashed #2c3e50; border-radius: 10px; padding: 10px; background-color: #ffffffaa;}
    div.stButton > button:first-child {background-color: #2c3e50; color: white; border-radius: 8px; padding: 0.6em 1.2em; font-weight: bold;}
    div.stButton > button:first-child:hover {background-color: #1abc9c; transform: scale(1.05);}
    .stDownloadButton > button {background-color: #27ae60; color: white; border-radius: 8px; padding: 0.6em 1.2em; font-weight: bold;}
    .stDownloadButton > button:hover {background-color: #16a085; transform: scale(1.05);}
    </style>
""", unsafe_allow_html=True)

# =========================
# APP HEADER WITH LOGO
# =========================
logo_path = Path("assets/SP Logo.png")
if logo_path.exists():
    logo_base64 = base64.b64encode(logo_path.read_bytes()).decode()
    st.markdown(
        f"""
        <div class="header-container">
            <img src="data:image/png;base64,{logo_base64}" width="70">
            <h1 class="header-title">File Converter V2</h1>
        </div>
        """,
        unsafe_allow_html=True
    )
else:
    st.title("📂 Universal File Converter")

# =========================
# WELCOME SECTION
# =========================
st.markdown(
    """
    <div class="welcome-box">
        <h2>👋 Welcome</h2>
        <p>Convert between <b>Excel, CSV, JSON, TXT</b> formats.<br>
        Also supports <b>PDF → DOCX/TXT</b> if the PDF contains text.<br>
        Simple, fast, and user-friendly. ⚡</p>
    </div>
    """,
    unsafe_allow_html=True
)

# =========================
# FILE UPLOAD
# =========================
st.subheader("📤 Upload & Convert")
uploaded_file = st.file_uploader(
    "Upload your file",
    type=["csv", "xlsx", "xls", "json", "txt", "pdf"]
)

if uploaded_file is not None:
    file_ext = uploaded_file.name.split(".")[-1].lower()

    try:
        # ===================================
        # Excel / CSV / JSON / TXT Handling
        # ===================================
        if file_ext in ["xlsx", "xls", "csv", "json", "txt"]:
            df = None
            if file_ext in ["xlsx", "xls"]:
                df = pd.read_excel(uploaded_file)
            elif file_ext == "csv":
                df = pd.read_csv(uploaded_file)
            elif file_ext == "json":
                try:
                    df = pd.read_json(uploaded_file)
                except Exception:
                    uploaded_file.seek(0)
                    raw = json.load(uploaded_file)
                    df = pd.json_normalize(raw)
            elif file_ext == "txt":
                try:
                    df = pd.read_csv(uploaded_file, delimiter="\t")
                except Exception:
                    uploaded_file.seek(0)
                    df = pd.read_csv(uploaded_file, delimiter=",")

            if df is not None and not df.empty:
                st.success(f"✅ File loaded successfully! ({df.shape[0]} rows × {df.shape[1]} columns)")
                st.dataframe(df.head())

                if file_ext in ["xlsx", "xls"]:
                    options = ["CSV", "JSON"]
                elif file_ext == "csv":
                    options = ["Excel", "JSON"]
                elif file_ext == "json":
                    options = ["CSV", "Excel"]
                elif file_ext == "txt":
                    options = ["CSV", "Excel", "JSON"]
                else:
                    options = []

                output_format = st.selectbox("Choose output format", options)
                if st.button("Convert & Download"):
                    buffer = io.BytesIO()
                    try:
                        if output_format == "CSV":
                            st.download_button("📥 Download CSV",
                                data=df.to_csv(index=False).encode("utf-8"),
                                file_name="converted.csv", mime="text/csv")
                        elif output_format == "Excel":
                            with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
                                df.to_excel(writer, index=False)
                            st.download_button("📥 Download Excel",
                                data=buffer.getvalue(),
                                file_name="converted.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                        elif output_format == "JSON":
                            st.download_button("📥 Download JSON",
                                data=df.to_json(orient="records", indent=2),
                                file_name="converted.json", mime="application/json")
                    except Exception:
                        st.error("❌ Conversion not possible due to complex file content. Please verify your file.")
            else:
                st.warning("The file is empty. Nothing to convert.")

        # ===================================
        # PDF Handling
        # ===================================
        elif file_ext == "pdf":
            st.warning("⚠️ PDF conversions may lose formatting. Please verify the output carefully.")

            with pdfplumber.open(uploaded_file) as pdf:
                first_page = pdf.pages[0]
                text = first_page.extract_text()

            if text and text.strip():
                st.info("Detected text-based PDF ✅")
                options = ["DOCX", "TXT"]
                output_format = st.selectbox("Choose output format", options)

                if st.button("Convert & Download"):
                    try:
                        if output_format == "DOCX":
                            document = Document()
                            with pdfplumber.open(uploaded_file) as pdf:
                                for page in pdf.pages:
                                    page_text = page.extract_text()
                                    if page_text:
                                        document.add_paragraph(page_text)
                            buffer = io.BytesIO()
                            document.save(buffer)
                            st.download_button("📥 Download DOCX", buffer.getvalue(),
                                               file_name="converted.docx",
                                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
                        elif output_format == "TXT":
                            txt_out = ""
                            with pdfplumber.open(uploaded_file) as pdf:
                                for page in pdf.pages:
                                    txt_out += (page.extract_text() or "") + "\n"
                            st.download_button("📥 Download TXT", txt_out,
                                               file_name="converted.txt",
                                               mime="text/plain")
                    except Exception:
                        st.error("❌ Conversion not possible due to complex file content. Please verify your file.")
            else:
                st.warning("📌 This PDF looks like a scanned document. Only text-based PDFs are supported at this time.")

    except Exception:
        st.error("❌ Conversion not possible due to complex file content. Please verify your file.")
