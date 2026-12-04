# PDF to Excel

A desktop app that turns PDFs into Excel (`.xlsx`) files. When something goes wrong, it repairs the problem on its own. Runs on Windows, macOS and Linux, with no Python install needed for the packaged app.

![App window](screenshot.png)

## Download and install

**Download page:** https://rileyabrego-web.github.io/pdf2excel/ (send this link to anyone)

Direct links (always the latest version):

| Computer | Link |
|---|---|
| Windows 10/11 | https://github.com/RileyAbrego-web/pdf2excel/releases/latest/download/PDF2Excel-Windows-Setup.exe |
| Mac (Apple chip) | https://github.com/RileyAbrego-web/pdf2excel/releases/latest/download/PDF2Excel-Mac-AppleChip.dmg |
| Mac (Intel) | https://github.com/RileyAbrego-web/pdf2excel/releases/latest/download/PDF2Excel-Mac-Intel.dmg |
| Linux | https://github.com/RileyAbrego-web/pdf2excel/releases/latest/download/PDF2Excel-Linux.tar.gz |

To publish a new version, bump `version` in `pyproject.toml` and push to `main`. GitHub Actions tests and builds all four installers, attaches them to a Release, and refreshes the download page, so the links above keep working.

**Optional:** to read scanned (image-only) PDFs, install [Tesseract OCR](https://github.com/tesseract-ocr/tesseract). The app finds it automatically.

## Using it

**Window:** add PDF files or a whole folder, then click **Convert to Excel**. By default each `.xlsx` is saved next to its PDF.

**Command line:** the same executable also works from a terminal.

```
PDF2Excel report.pdf                      # -> report.xlsx
PDF2Excel invoices/ -o excel/             # whole folder
PDF2Excel big.pdf --single-sheet          # all pages on one sheet
PDF2Excel locked.pdf --password secret
```

**What's in the workbook:** one sheet per page, or one sheet for everything. Tables keep their rows and columns, header rows are bold, and other text stays in reading order. Amounts such as `$1,200.50`, `(45)` and `12%` become real numbers; IDs with leading zeros, like `007`, stay text. A **Conversion Log** sheet lists the method used on each page and every fix the app made.

## How it fixes errors on its own

| Problem | What the app does |
|---|---|
| Password-protected PDF | Tries an empty password first, then asks you (up to 3 tries). |
| Corrupted or damaged PDF | Tries 4 repairs in order: rebuild with pypdf, re-save with PDFium, strip junk bytes (for example from a bad download), then rebuild the missing index and trailer by scanning every object. |
| Table without gridlines | Falls back step by step: ruled tables, then columns inferred from alignment, then layout text split into columns, then plain text. |
| Scanned page | Runs OCR (lowering resolution if memory runs out). Without Tesseract, it tells you how to enable OCR. |
| One page crashes the parser | Logs that page and continues with the rest. |
| Unexpected internal error | Re-runs the whole file once in safe mode (text only). |
| Excel file already open or locked | Saves as `name (1).xlsx`, and so on. If the folder isn't writable, saves to Documents, Desktop or home. |
| Excel limits | Removes illegal characters, shortens cells over 32,767 characters, fixes invalid or duplicate sheet names, and continues on a new sheet past 1,048,576 rows. |
| PDF text starting with `=` | Stored as text so it never runs as a formula. |
| Not a PDF, empty, or missing file | Shows a clear message instead of a crash. |

You only see an error when every fallback has failed, and the message explains it in plain language. Full details go to a log file: `%LOCALAPPDATA%\PDF2Excel\logs` on Windows, `~/.pdf2excel/logs` elsewhere. The **Open log** button opens it.

## Developing

```
pip install -r requirements-dev.txt
python run.py                 # run from source
python -m pytest -q tests     # 21 tests: real broken/encrypted/scanned PDFs
python build.py               # standalone app in dist/
```

Packaging scripts are in `packaging/`: the Inno Setup installer for Windows, the DMG script for macOS, and the tarball script for Linux.
