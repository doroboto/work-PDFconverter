# work-PDFconverter

Local Windows PDF converter for document files.

This app runs a small Flask server and converts supported office files to PDF using COM automation.

## Supported Input Formats

- `.doc`
- `.docx`
- `.ppt`
- `.pptx`
- `.hwp`

Output format:

- `.pdf`

## Features

- Drag and drop or click-to-select upload UI
- Automatic PDF download after conversion
- Optional PDF password encryption
- Password archive in browser local storage for quick reuse
- One-click server shutdown from UI

## Requirements

- Windows
- Python 3.14+ (tested on 3.14)
- Installed desktop apps for COM conversion:
  - Microsoft Word (for `.doc/.docx`)
  - Microsoft PowerPoint (for `.ppt/.pptx`)
  - Hancom HWP (for `.hwp`)

Install Python dependencies:

```bash
pip install -r requirements.txt
```

## Run (Python)

```bash
python app.py
```

Then open:

`http://127.0.0.1:5000`

## Build EXE

Build with PyInstaller:

```bash
python -m PyInstaller --clean convertPDF.spec
```

Output executable:

`dist/convertPDF.exe`

## Notes

- Max upload size is `200MB`.
- Temporary files are stored in the system temp folder and removed after each request.
- If `cryptography` is unavailable, password encryption falls back from AES-256 to RC4-128.

## Project Files

- `app.py`: Flask server and request handling
- `converter.py`: COM-based file conversion and PDF encryption
- `templates/index.html`: UI markup
- `static/script.js`: Client-side upload and interaction logic
- `static/style.css`: UI styles
- `convertPDF.spec`: PyInstaller build specification
