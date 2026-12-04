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

## Can I trust the result? Green / yellow / red

After converting, the app checks its own work. It re-reads every page with a second, independent PDF engine and compares all the text and every number with what actually landed in the Excel cells. Each page and each file gets a grade:

| Grade | Meaning | What happens |
|---|---|---|
| 🟢 **Good** | All text and numbers matched | Use it |
| 🟡 **Review** | Probably right; a person should look at the listed points | The app says exactly what to check, e.g. *"2 numbers not found in Excel: 1,240.00, 88"*, *"read from an image with OCR (93% confidence)"*, *"file was damaged and repaired"* |
| 🔴 **Don't trust** | Content missing or garbled (e.g. only 70% of the text arrived, many numbers missing, unreadable fonts, a scan with no OCR) | Sent back through automatically: other reading methods, then OCR of the page, then a whole-file re-run in thorough mode. If it is still red, **Try again** re-runs it, and nothing red should be used unchecked |

Where you see it:
- **The window:** each file's row is coloured green, yellow or red with a one-line verdict. Click a row for the list of what to check; double-click it to open the Excel file.
- **Excel:** sheet tabs are coloured per page. A **Quality Check** sheet holds the verdict, what to review, page-by-page grades and "% of text matched". It opens first whenever something needs review.
- **Command line:** a coloured `GREEN` / `YELLOW` / `RED` line. The exit code is 4 if anything is still red.

## What it can open

PDFs, of course, but it identifies files by their contents, not their names, so it also handles:

| File | What happens |
|---|---|
| Image (PNG, JPG, TIFF, BMP, GIF, WEBP) or a renamed one | Converted to PDF and read with OCR |
| CSV / TSV / text, any encoding | Imported directly; columns detected |
| Web page (HTML), e.g. a failed download saved as .pdf | Its tables are imported, and you're told the download probably failed |
| Word (.docx) | Its tables and paragraphs are imported |
| Excel (.xlsx) | Copied, since it's already a spreadsheet |
| ZIP of PDFs | All PDFs inside go into one workbook; any unreadable ones are skipped and listed |
| gzip / base64 / e-mail-wrapped PDF | Unwrapped automatically |
| Old .doc/.xls, RTF, random binary data | Clear message saying what the file is and how to fix it |

## How it fixes errors on its own

| Problem | What the app does |
|---|---|
| Password-protected PDF | Tries an empty password first, then asks you (up to 3 tries). |
| Corrupted or damaged PDF | Tries 4 repairs in order: rebuild with pypdf, re-save with PDFium, strip junk bytes (for example from a bad download), then rebuild the missing index and trailer by scanning every object. |
| Table without gridlines | Falls back step by step: ruled tables, then columns inferred from alignment, then layout text split into columns, then plain text. |
| Scanned page | Runs OCR (lowering resolution if memory runs out). Without Tesseract, it tells you how to enable OCR. |
| One page crashes the parser | Logs that page and continues with the rest. |
| Unexpected internal error | Re-runs the whole file once in safe mode (text only). |
| PDF structure destroyed | Rescues the text with PDFium, then pypdf, then a raw scan of the content streams. |
| "PDF bomb" (a page that inflates to a huge drawing) | Detected up front; that page is read in fast text mode. |
| A page freezes or crashes the reader | Every conversion runs in a supervised worker process. If a page freezes (2 min without progress) or crashes, the worker is restarted and that page is read in fast text mode. The window never goes down with it. |
| Window closed, Cancel, Ctrl+C or a forced quit mid-conversion | The worker stops at once. Saves are atomic, so you never get a half-written .xlsx, and temp files are cleaned up. |
| The app's own background process can't start | Converts directly in the main process instead. |
| Broken installation | Says "reinstall the app" instead of blaming your PDF. |
| Excel file already open or locked | Saves as `name (1).xlsx`, and so on. If the folder isn't writable, saves to Documents, Desktop or home. |
| Excel limits | Removes illegal characters, shortens cells over 32,767 characters, fixes invalid or duplicate sheet names, and continues on a new sheet past 1,048,576 rows. |
| PDF text starting with `=` | Stored as text so it never runs as a formula. |
| Not a PDF, empty, or missing file | Shows a clear message instead of a crash. |

You only see an error when every fallback has failed, and the message explains it in plain language. Full details go to a log file: `%LOCALAPPDATA%\PDF2Excel\logs` on Windows, `~/.pdf2excel/logs` elsewhere. The **Open log** button opens it.

## Developing

```
pip install -r requirements-dev.txt
python run.py                 # run from source
python -m pytest -q tests     # 70 tests: grading, broken/encrypted/scanned PDFs, wrong formats,
                              # freezes, crashes, cancel/close, disk full, repeated runs
xvfb-run -a python tools/gui_check.py      # drives the real window (close/cancel mid-conversion)
python tools/fuzz.py --count 600           # random corruption fuzzing (must end with 0 crashes/hangs)
python build.py               # standalone app in dist/
```

Packaging scripts are in `packaging/`: the Inno Setup installer for Windows, the DMG script for macOS, and the tarball script for Linux.
