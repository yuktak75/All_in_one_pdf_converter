import io
import time
import zipfile
import tempfile
import random
import subprocess
import shutil
from pathlib import Path

import streamlit as st
import comtypes
import comtypes.client
from docx2pdf import convert as docx_convert
from PIL import Image
from fpdf import FPDF

st.set_page_config(page_title="PDF-inator 3000", page_icon="🔥", layout="centered")

# --- Converter Functions ---
def office_to_pdf_libreoffice(input_path, output_dir):
    lo_cmd = shutil.which("libreoffice") or r"C:\Program Files\LibreOffice\program\soffice.exe"
    subprocess.run(
        [
            lo_cmd,
            "--headless",
            "--convert-to", "pdf",
            "--outdir", str(output_dir),
            str(input_path),
        ],
        check=True,
    )

def word_to_pdf(input_path, output_path):
    comtypes.CoInitialize()
    word = comtypes.client.CreateObject("Word.Application")
    word.Visible = False
    doc = None
    try:
        doc = word.Documents.Open(str(Path(input_path).resolve()), ReadOnly=True)
        doc.SaveAs(str(Path(output_path).resolve()), FileFormat=17)
    finally:
        if doc is not None:
            doc.Close(False)
        word.Quit()
        comtypes.CoUninitialize()

def ppt_to_pdf(input_path, output_path):
    comtypes.CoInitialize()
    powerpoint = comtypes.client.CreateObject("PowerPoint.Application")
    deck = None
    try:
        deck = powerpoint.Presentations.Open(
            str(Path(input_path).resolve()),
            ReadOnly=True,
            Untitled=False,
            WithWindow=False
        )
        deck.SaveAs(str(Path(output_path).resolve()), 32)
    finally:
        if deck is not None:
            deck.Close()
        powerpoint.Quit()
        comtypes.CoUninitialize()

def excel_to_pdf(input_path, output_path):
    comtypes.CoInitialize()
    excel = comtypes.client.CreateObject("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    wb = None
    try:
        wb = excel.Workbooks.Open(str(Path(input_path).resolve()), ReadOnly=True)
        wb.ExportAsFixedFormat(0, str(Path(output_path).resolve()))
    finally:
        if wb is not None:
            wb.Close(False)
        excel.Quit()
        comtypes.CoUninitialize()

def image_to_pdf(input_path, output_path):
    with Image.open(input_path) as img:
        img.convert("RGB").save(output_path, "PDF", resolution=100.0)

def text_to_pdf(input_path, output_path):
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    pdf.set_font("Courier", size=10)
    with open(input_path, "r", encoding="utf-8", errors="replace") as f:
        for line in f:
            safe_line = line.rstrip("\n").encode("latin-1", "replace").decode("latin-1")
            pdf.multi_cell(0, 5, text=safe_line)
    pdf.output(output_path)

def html_to_pdf(input_path, output_path):
    from weasyprint import HTML
    HTML(str(input_path)).write_pdf(str(output_path))


# --- Meme-Themed Web UI ---
st.title("🔥 The PDF-inator 3000")
st.caption("Because manually clicking 'Save As PDF' is a crime against humanity.")

SPINNER_JOKES = [
    "Bribing Microsoft Word with coffee to cooperate...",
    "Yelling at your slides to behave...",
    "Converting pixels into bureaucratic perfection...",
    "Doing black magic in the background (don't ask)...",
    "Pretending this doesn't take 5 seconds per slide...",
]

SUCCESS_JOKES = [
    "Boom. Shipped. Nailed it.",
    "Task failed successfully... just kidding, it actually worked!",
    "One fresh PDF, hot out of the toaster.",
    "Your file survived the transformation.",
]

ERROR_JOKES = [
    "It's not a bug, it's an undocumented disaster:",
    "Well, that escalated quickly:",
    "The file chose violence today:",
]

if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = 0
if "converted_results" not in st.session_state:
    st.session_state.converted_results = None
if "conversion_summary" not in st.session_state:
    st.session_state.conversion_summary = ""

def reset_app():
    st.session_state.uploader_key += 1
    st.session_state.converted_results = None
    st.session_state.conversion_summary = ""

st.markdown(
    """
    <style>
    .stButton > button[kind="primary"] {
        background-color: #ff4b4b;
        color: white;
        font-weight: bold;
        border-radius: 10px;
        border: 2px solid #1e1e1e;
        box-shadow: 3px 3px 0px #1e1e1e;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

ALLOWED_TYPES = [
    "docx", "doc", "rtf", "odt",
    "pptx", "ppt",
    "xlsx", "xls", "csv",
    "png", "jpg", "jpeg", "webp", "bmp", "tiff",
    "txt", "py", "md", "log", "json",
    "html", "htm",
]

st.markdown("### Step 1: Drop your files")
uploaded_files = st.file_uploader(
    "Drop your chaotic .docx, .pptx, .xlsx, images, or code here",
    type=ALLOWED_TYPES,
    accept_multiple_files=True,
    key=f"uploader_{st.session_state.uploader_key}",
)

if uploaded_files and st.button("Convert to PDF", type="primary", use_container_width=True):
    total_start = time.perf_counter()
    results = []
    progress = st.progress(0)

    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_path = Path(tmpdir)

        for i, uploaded_file in enumerate(uploaded_files, start=1):
            in_path = tmp_path / uploaded_file.name
            out_path = tmp_path / f"{Path(uploaded_file.name).stem}.pdf"
            in_path.write_bytes(uploaded_file.getbuffer())

            ext = in_path.suffix.lower()
            file_start = time.perf_counter()

            try:
                with st.spinner(random.choice(SPINNER_JOKES)):
                    if ext in (".docx", ".doc", ".rtf", ".odt", ".ppt", ".pptx", ".xlsx", ".xls", ".csv"):
                        try:
                            if ext == ".docx":
                                comtypes.CoInitialize()
                                try:
                                    docx_convert(str(in_path), str(out_path))
                                finally:
                                    comtypes.CoUninitialize()
                            elif ext in (".doc", ".rtf", ".odt"):
                                word_to_pdf(in_path, out_path)
                            elif ext in (".ppt", ".pptx"):
                                ppt_to_pdf(in_path, out_path)
                            else:
                                excel_to_pdf(in_path, out_path)
                        except Exception as office_err:
                            st.warning(f"MS Office failed ({office_err}), trying LibreOffice...")
                            office_to_pdf_libreoffice(in_path, tmp_path)
                    elif ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tiff"):
                        image_to_pdf(in_path, out_path)
                    elif ext in (".txt", ".py", ".md", ".log", ".json"):
                        text_to_pdf(in_path, out_path)
                    elif ext in (".html", ".htm"):
                        html_to_pdf(in_path, out_path)

                elapsed = time.perf_counter() - file_start
                results.append((out_path.name, out_path.read_bytes()))
                st.success(f"✅ {random.choice(SUCCESS_JOKES)} **{uploaded_file.name}** → **{out_path.name}** ({elapsed:.2f}s)")
            except Exception as e:
                st.error(f"💀 {random.choice(ERROR_JOKES)} {uploaded_file.name} ({e})")

            progress.progress(i / len(uploaded_files))

    total_elapsed = time.perf_counter() - total_start
    st.session_state.converted_results = results
    st.session_state.conversion_summary = (
        f"🎉 Survived {len(results)}/{len(uploaded_files)} file(s) in {total_elapsed:.2f} seconds."
    )

if st.session_state.converted_results:
    st.balloons()
    st.info(st.session_state.conversion_summary)
    results = st.session_state.converted_results

    col1, col2 = st.columns(2)
    with col1:
        if len(results) == 1:
            name, data = results[0]
            st.download_button(
                label=f"⬇️ Download {name}",
                data=data,
                file_name=name,
                mime="application/pdf",
                use_container_width=True,
                on_click=reset_app,
            )
        else:
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                for name, data in results:
                    zf.writestr(name, data)
            st.download_button(
                label=f"⬇️ Download All {len(results)} PDFs (ZIP)",
                data=zip_buffer.getvalue(),
                file_name="converted_pdfs.zip",
                mime="application/zip",
                use_container_width=True,
                on_click=reset_app,
            )

    with col2:
        st.button("🔄 Convert More Files", on_click=reset_app, use_container_width=True)