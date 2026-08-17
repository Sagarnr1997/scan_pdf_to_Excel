# PDF → Excel Converter (Streamlit)

Upload a PDF, extract it as tables, plain text, or via OCR, preview the result, and
download it as a formatted `.xlsx` file.

## Files

| File              | Purpose                                                            |
|-------------------|---------------------------------------------------------------------|
| `app.py`          | Streamlit UI                                                       |
| `converter.py`    | Extraction logic (no Streamlit dependency — reusable/testable)     |
| `requirements.txt`| Python packages                                                    |
| `packages.txt`    | System packages (poppler, tesseract) needed for OCR mode           |

## Which mode do I need?

- **Extract tables** — digital PDFs with real tables (invoices, exported reports).
- **Extract all text** — digital PDFs without a clean table grid.
- **OCR** — scanned or photographed pages. These are images with no text layer,
  so tables/text mode will find nothing. OCR reads printed/typed text reasonably
  well, but **handwriting comes out unreliable** — treat it as a rough draft, not
  final data.

## Run it locally

```bash
pip install -r requirements.txt
# OCR mode also needs these installed on your system (not via pip):
#   macOS:   brew install poppler tesseract
#   Ubuntu:  sudo apt-get install poppler-utils tesseract-ocr
#   Windows: install poppler and Tesseract-OCR, add both to PATH

streamlit run app.py
```

Then open the local URL it prints (usually `http://localhost:8501`).

## Deploy it (free) — Streamlit Community Cloud

1. Push this folder to a **GitHub repo** (`app.py`, `converter.py`,
   `requirements.txt`, `packages.txt` all in the repo root, or note the path if
   nested).
2. Go to **share.streamlit.io** → sign in with GitHub → **New app**.
3. Pick the repo/branch and set **Main file path** to `app.py`.
4. Click **Deploy**. Streamlit Cloud installs `requirements.txt` automatically
   and `packages.txt` via `apt-get` — that's what makes OCR mode work there.
5. You'll get a public URL like `https://<your-app>.streamlit.app`.

Redeploys happen automatically on every push to the branch you selected.

## Deploy elsewhere

- **Docker / your own server**: install the two lines from `packages.txt` via
  your OS package manager, `pip install -r requirements.txt`, then run
  `streamlit run app.py --server.port 8501 --server.address 0.0.0.0`.
- **Hugging Face Spaces**: choose the "Streamlit" SDK, upload the same files
  (Spaces installs `packages.txt` the same way).

## Notes

- Nothing is written to disk — the PDF is held in memory and the Excel file is
  streamed straight to your browser via the download button.
- Sheet names are auto-sanitised to Excel's 31-character/no-special-character
  rule and de-duplicated.
- For large PDFs, OCR mode can take a while (roughly 1–4 seconds per page at
  300 DPI) — a progress bar tracks it.
