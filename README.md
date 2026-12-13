# TrustWord v3.0.0 — PDF to Word Converter

**TrustWord** is a desktop PDF-to-Word (`.docx`) converter designed to preserve tables, layout, Arabic/English text, and handwriting/stamps.

---

## Folder Structure

Ensure the published application folder keeps its files together in the same directory:

```text
<Application Folder>/
├── TrustWord.exe          # Main application executable (or desktop_app_4.py if running from source)
├── tesseract_stage/       # Bundled Tesseract OCR engine & language packs (ara, eng, etc.)
└── README.md              # This guide
```

> **Important:** Keep the `tesseract_stage` folder in the **exact same folder** as the application executable so OCR works out of the box without requiring a separate system installation. *(Note: If the application expects the folder name `tesseract` or `Tesseract-OCR` when scanning local directories, ensure `tesseract_stage` is either configured in your build/path or renamed to `tesseract` if OCR reports it cannot locate `tesseract.exe`.)*

---

## How to Run the Application

### Option 1: Run the Published Application (Recommended)
1. Open the published application folder.
2. Double-click **`TrustWord.exe`** (or the main `.exe` file in the folder).
   * If Windows SmartScreen appears, click **More info** → **Run anyway**.
3. No Python or external Tesseract installation is required when running the published build.

### Option 2: Run from Python Source (Developers)
If you are running the `.py` script directly instead of the compiled `.exe`:
1. Ensure **Python 3.10+** is installed.
2. Install the required packages:
   ```bash
   pip install pymupdf pytesseract python-docx pdf2docx pillow numpy opencv-python
   ```
3. Run the application from the same folder:
   ```bash
   python desktop_app_4.py
   ```

---

## Quick Usage Guide

1. **Select Input PDF:** Click **Browse PDF** and choose the `.pdf` file you want to convert.
2. **Verify Output Path:** An output `.docx` path (`<filename>_converted.docx`) is filled in automatically, or click **Save As...** to choose another location.
3. **Choose Conversion Settings:**
   * **Conversion Mode:**
     * `Auto (Smart Rebuild)` *(Recommended)* — Automatically detects digital vs. scanned pages, rebuilding native Word tables and keeping minimal pictures.
     * `Smart Rebuild - Digital PDF` — Forces digital vector/text extraction.
     * `Smart Rebuild - Scan / Handwriting` — Forces OCR + table/handwriting separation.
     * `Editable Flow` — Uses `pdf2docx` flow layout with PyMuPDF fallback.
     * `OCR Text Only` — Extracts plain/tabular OCR text from scans.
   * **OCR Language:** Choose `ara+eng`, `ara`, or `eng`.
   * **Pages (Optional):** Leave blank for all pages, or specify ranges like `1-3, 5`.
   * **Handwriting:** Choose whether to keep handwriting/stamps as transparent images or attempt OCR on everything.
   * **Scan DPI:** `300` is recommended for most scanned documents.
4. **Convert:** Click **Convert to Word** and monitor the progress log. Once finished, click **Open Output Folder** to view your `.docx` file.

---

## Troubleshooting

* **"Tesseract not found" message in the log:**
  * Make sure the **`tesseract_stage`** folder is located in the **same directory** as the executable and has not been moved or zipped away.
  * Check that `tesseract.exe` and the `tessdata/` folder (containing `eng.traineddata` and `ara.traineddata`) are inside it. *(If your build checks specifically for a folder named `tesseract`, rename `tesseract_stage` to `tesseract`.)*
* **Logs location:** Detailed runtime logs are saved automatically to `%LOCALAPPDATA%\TrustWord\logs\trustword.log`.

## License

This project is licensed under the **GNU Affero General Public License v3.0 (AGPL-3.0)** — see the [LICENSE](LICENSE) file for details.