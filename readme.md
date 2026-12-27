# 🔥 The PDF-inator 3000

An all-in-one, meme-themed PDF converter built with **Streamlit** and **Python**—because manually clicking *"Save As PDF"* is a crime against humanity.

Convert Word documents, PowerPoint presentations, Excel sheets, images, code/text files, and HTML pages into PDFs in seconds, with batch support, ZIP downloads, and an automatic **LibreOffice headless fallback** when Microsoft Office isn't available.

---

## ✨ Features

- **Multi-Format Support:**
  - **Documents:** `.docx`, `.doc`, `.rtf`, `.odt`
  - **Presentations:** `.pptx`, `.ppt`
  - **Spreadsheets:** `.xlsx`, `.xls`, `.csv`
  - **Images:** `.png`, `.jpg`, `.jpeg`, `.webp`, `.bmp`, `.tiff`
  - **Text & Code:** `.txt`, `.py`, `.md`, `.log`, `.json`
  - **Web Pages:** `.html`, `.htm` *(via WeasyPrint)*
- **Smart Conversion Pipeline:** Uses Microsoft Office (`docx2pdf` + `comtypes`) on Windows by default, and automatically falls back to **LibreOffice (headless mode)** if Office isn't installed or throws a COM error.
- **Batch Processing & ZIP Export:** Upload one file for a direct PDF download, or upload multiple files to grab them all in a single `converted_pdfs.zip`.

---

## 🛠️ Tech Stack

- **Web UI:** [Streamlit](https://streamlit.io/)
- **Office Conversions:** `docx2pdf`, `comtypes`, and **LibreOffice** (headless fallback)
- **Images:** `Pillow`
- **Text/Code:** `fpdf2`
- **HTML:** `weasyprint` *(optional)*

---

## 🚀 Installation

### 1. Clone the repository
```bash
git clone https://github.com/yuktak75/All_in_one_pdf_converter.git
cd All_in_one_pdf_converter
```

### 2. Install Python dependencies
```bash
pip install streamlit pillow fpdf2 comtypes docx2pdf weasyprint
```
*(On Linux/macOS or Streamlit Cloud, omit `comtypes` and `docx2pdf`.)*

### 3. Install LibreOffice (Recommended)
Required for converting Office files on systems without Microsoft Office (and serves as a fallback on Windows):

- **Windows (via winget):**
  ```cmd
  winget install --id TheDocumentFoundation.LibreOffice
  ```
- **Ubuntu / Debian:**
  ```bash
  sudo apt-get install libreoffice
  ```
- **macOS (via Homebrew):**
  ```bash
  brew install --cask libreoffice
  ```

---

## 💻 Usage

Run the Streamlit app from your terminal:
```bash
streamlit run app.py
```
Open the local URL shown in your terminal (usually `http://localhost:8501`), drop your files in, hit **Convert to PDF**, and download your PDFs.

---

## 🌐 Sharing Temporarily via Cloudflare Tunnel

Want to share your locally running app with someone on a different network without deploying it?

1. Keep `streamlit run app.py` running in your first terminal.
2. In a second terminal, run:
   ```cmd
   cloudflared tunnel --url http://localhost:8501
   ```
   *(If Windows says `cloudflared` is not recognized, run `"C:\Program Files (x86)\cloudflared\cloudflared.exe" tunnel --url http://localhost:8501` instead.)*
3. Share the generated `https://*.trycloudflare.com` URL. Keep both terminals open while it's in use.

---

## ☁️ Deploying to Streamlit Community Cloud

Because `requirements.txt` and `packages.txt` are already included in this repo, you can deploy it directly on [share.streamlit.io](https://share.streamlit.io) by connecting your GitHub account, selecting `yuktak75/All_in_one_pdf_converter`, and setting the main file path to `app.py`.

---

## 📁 Project Structure

```text
All_in_one_pdf_converter/
├── app.py              # Streamlit web app (Office + LibreOffice fallback)
├── requirements.txt    # Python packages (for deployment)
├── packages.txt        # System packages (for Streamlit Cloud)
└── README.md
```

---

## 📄 License

This project is open source and available under the [MIT License](LICENSE).