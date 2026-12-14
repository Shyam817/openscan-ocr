# OpenScan OCR

A clean-room, open-source OCR web app in the spirit of desktop OCR suites. Built only on open components
(Tesseract, OpenCV, PyMuPDF, python-docx, openpyxl). It does not contain or derive from any proprietary code.

## Features
- PDF and image input (PNG, JPG, TIFF multi-page, BMP, WebP), page-parallel OCR
- Multi-language recognition (combine any installed Tesseract languages)
- Auto-deskew of tilted scans
- Exports: searchable PDF (original image + invisible text layer), Word .docx (paragraphs, alignment,
  font-size estimate, real tables), Excel .xlsx (one sheet per detected table), plain text
- In-browser preview with word-confidence overlay and detected-table outlines

## Setup
    sudo apt install tesseract-ocr tesseract-ocr-deu tesseract-ocr-fra   # add any languages you need
    pip install -r requirements.txt
    python app.py            # http://127.0.0.1:5000   (PORT / HOST env vars supported)

## Notes
- Table detection targets ruled (bordered) tables; borderless tables fall back to paragraph text.
- Uploaded jobs are kept in ./jobs for 2 hours, then deleted.
- Accuracy depends on Tesseract; low-confidence words are highlighted orange in the preview.
- For production, run behind gunicorn and add authentication.
