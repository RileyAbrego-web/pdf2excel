"""Core PDF -> Excel conversion engine with automatic error recovery.

Every step that can fail has a fallback chain. The user only sees an error
when *every* recovery option for that step has been exhausted, and even then
the problem is reported in plain language. Individual bad pages never abort
the whole document: they are recorded in the "Conversion Log" sheet instead.

Recovery chains
---------------
Opening the PDF:
    open normally -> ask for password (encrypted files) -> rebuild with pypdf
    -> re-save with PDFium -> strip junk bytes around the PDF body
Extracting each page:
    ruled tables (+ surrounding text) -> whitespace-aligned tables
    -> layout text split into columns -> OCR (scanned pages) -> plain text
Writing the workbook:
    sanitise illegal characters / over-long cells / sheet names, spill rows
    past Excel's limit onto extra sheets, save atomically, and if the target
    is locked (open in Excel) or unwritable, save to an alternate name/folder.
Whole run:
    if an unexpected internal error happens, retry the entire document once
    in "safe mode" (text-only, the most tolerant strategies).
"""

from __future__ import annotations

import logging
import os
import re
import shutil
import subprocess
import tempfile
import threading
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Callable, Iterable, List, Optional, Sequence

log = logging.getLogger("pdf2excel")

EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_COLS = 16_384
EXCEL_MAX_CELL_CHARS = 32_767
MAX_PASSWORD_ATTEMPTS = 3

Row = List[object]
Table = List[Row]


# --------------------------------------------------------------------------
# Errors and reporting
# --------------------------------------------------------------------------
class ConversionError(Exception):
    """An error that could not be recovered from; message is user-facing."""


class PasswordRequired(ConversionError):
    pass


class Cancelled(ConversionError):
    pass


@dataclass
class LogEntry:
    page: str
    level: str  # INFO / FIXED / WARNING / ERROR
    message: str


@dataclass
class Report:
    source: Path
    output: Optional[Path] = None
    pages: int = 0
    tables: int = 0
    entries: List[LogEntry] = field(default_factory=list)
    methods: dict = field(default_factory=dict)  # page number -> method

    def add(self, level: str, message: str, page: object = "-") -> None:
        self.entries.append(LogEntry(str(page), level, message))
        getattr(log, "warning" if level in ("WARNING", "ERROR") else "info")(
            "[page %s] %s: %s", page, level, message
        )

    @property
    def fixes(self) -> List[LogEntry]:
        return [e for e in self.entries if e.level == "FIXED"]

    @property
    def problems(self) -> List[LogEntry]:
        return [e for e in self.entries if e.level in ("WARNING", "ERROR")]

    def summary(self) -> str:
        lines = [f"Converted {self.pages} page(s), {self.tables} table(s) -> {self.output}"]
        if self.fixes:
            lines.append(f"Automatically fixed {len(self.fixes)} problem(s):")
            lines += [f"  • {e.message}" for e in self.fixes]
        if self.problems:
            lines.append(f"{len(self.problems)} warning(s):")
            lines += [f"  • page {e.page}: {e.message}" for e in self.problems]
        return "\n".join(lines)


ProgressFn = Callable[[int, int, str], None]
PasswordFn = Callable[[int], Optional[str]]  # attempt number -> password or None


# --------------------------------------------------------------------------
# Opening the PDF (with repair)
# --------------------------------------------------------------------------
_PASSWORD_HINTS = ("PDFPasswordIncorrect", "PDFEncryptionError", "password", "encrypt")


def _is_password_error(exc: BaseException) -> bool:
    seen = set()
    while exc is not None and id(exc) not in seen:
        seen.add(id(exc))
        text = f"{type(exc).__name__} {exc!r}"
        if any(h.lower() in text.lower() for h in _PASSWORD_HINTS):
            return True
        exc = exc.__cause__ or exc.__context__
    return False


def _validate_input(path: Path) -> None:
    if not path.exists():
        raise ConversionError(f"The file '{path}' does not exist.")
    if path.is_dir():
        raise ConversionError(f"'{path}' is a folder, not a PDF file.")
    if path.stat().st_size == 0:
        raise ConversionError(f"'{path.name}' is empty (0 bytes).")
    with open(path, "rb") as fh:
        head = fh.read(1024 * 64)
    if b"%PDF" not in head:
        raise ConversionError(
            f"'{path.name}' is not a PDF (no PDF header found). "
            "If it is a scan or image, save it as PDF first."
        )


def _repair_with_pypdf(src: Path, password: str, workdir: Path) -> Path:
    from pypdf import PdfReader, PdfWriter

    reader = PdfReader(str(src), strict=False)
    if reader.is_encrypted:
        if not reader.decrypt(password or ""):
            raise ConversionError("wrong password")
    writer = PdfWriter()
    for page in reader.pages:
        writer.add_page(page)
    out = workdir / "repaired_pypdf.pdf"
    with open(out, "wb") as fh:
        writer.write(fh)
    return out


def _repair_with_pdfium(src: Path, password: str, workdir: Path) -> Path:
    import pypdfium2 as pdfium

    doc = pdfium.PdfDocument(str(src), password=password or None)
    out = workdir / "repaired_pdfium.pdf"
    try:
        with open(out, "wb") as fh:
            doc.save(fh)
    finally:
        doc.close()
    return out


def _strip_junk(src: Path, password: str, workdir: Path) -> Path:
    data = src.read_bytes()
    start = data.find(b"%PDF")
    end = data.rfind(b"%%EOF")
    body = data[max(start, 0): (end + 5) if end > start else len(data)]
    if not body.endswith(b"%%EOF"):
        body += b"\n%%EOF\n"
    out = workdir / "stripped.pdf"
    out.write_bytes(body)
    # Stripped files usually still need an xref rebuild.
    try:
        return _repair_with_pypdf(out, password, workdir)
    except Exception:
        return out


_OBJ_RE = re.compile(rb"(?<![0-9])(\d{1,10})\s+(\d{1,5})\s+obj\b")


def _rebuild_xref(src: Path, password: str, workdir: Path) -> Path:
    """Last-resort repair for files whose xref table *and* trailer are gone
    (e.g. truncated downloads): locate every 'N G obj', find the catalog,
    and write a brand-new xref table and trailer."""
    data = src.read_bytes()
    start = data.find(b"%PDF")
    data = data[start:] if start > 0 else data
    # Drop any old (broken) xref/trailer at the end.
    for marker in (b"\nxref", b"\ntrailer", b"\nstartxref"):
        cut = data.rfind(marker)
        last_obj = data.rfind(b"endobj")
        if cut != -1 and cut > last_obj:
            data = data[:cut]
    end = data.rfind(b"endobj")
    if end == -1:
        raise ValueError("no PDF objects found")
    data = data[: end + len(b"endobj")] + b"\n"

    offsets: dict = {}
    root = info = None
    for m in _OBJ_RE.finditer(data):
        num, gen = int(m.group(1)), int(m.group(2))
        offsets[num] = (m.start(), gen)  # later definitions win (incremental updates)
        body = data[m.end(): m.end() + 400]
        head = body.split(b"endobj", 1)[0]
        if re.search(rb"/Type\s*/Catalog\b", head):
            root = (num, gen)
        elif info is None and (b"/Producer" in head or b"/Creator" in head) and b"/Type" not in head:
            info = (num, gen)
    if root is None:
        raise ValueError("document catalog not found")
    size = max(offsets) + 1
    xref_pos = len(data)
    entries = [b"0000000000 65535 f \n"]
    for n in range(1, size):
        if n in offsets:
            off, gen = offsets[n]
            entries.append(f"{off:010d} {gen:05d} n \n".encode())
        else:
            entries.append(b"0000000000 65535 f \n")
    trailer = f"trailer\n<< /Size {size} /Root {root[0]} {root[1]} R"
    if info:
        trailer += f" /Info {info[0]} {info[1]} R"
    trailer += " >>\n"
    out_bytes = (data + b"xref\n" + f"0 {size}\n".encode() + b"".join(entries)
                 + trailer.encode() + f"startxref\n{xref_pos}\n%%EOF\n".encode())
    out = workdir / "rebuilt_xref.pdf"
    out.write_bytes(out_bytes)
    return out


def _open_pdf(path: Path, password: str):
    import pdfplumber

    pdf = pdfplumber.open(str(path), password=password or "")
    try:
        n = len(pdf.pages)  # forces the page tree to parse
        if n == 0:
            raise ValueError("document has no pages")
    except Exception:
        pdf.close()
        raise
    return pdf


def open_document(
    path: Path,
    report: Report,
    workdir: Path,
    password: Optional[str] = None,
    password_callback: Optional[PasswordFn] = None,
):
    """Open *path* with pdfplumber, repairing or decrypting as needed."""
    pw = password or ""
    attempts = 0
    first_error: Optional[BaseException] = None

    # 1) Open as-is, prompting for a password if needed.
    while True:
        try:
            pdf = _open_pdf(path, pw)
            if attempts:
                report.add("FIXED", "Unlocked the password-protected PDF.")
            return pdf, pw
        except Exception as exc:  # noqa: BLE001 - we classify below
            if _is_password_error(exc):
                if attempts >= MAX_PASSWORD_ATTEMPTS or password_callback is None:
                    raise PasswordRequired(
                        f"'{path.name}' is password-protected"
                        + (" and the password was not accepted." if attempts else ".")
                        + " Provide the correct password to convert it."
                    ) from exc
                attempts += 1
                new_pw = password_callback(attempts)
                if new_pw is None:
                    raise PasswordRequired(
                        f"'{path.name}' is password-protected and no password was given."
                    ) from exc
                pw = new_pw
                continue
            first_error = exc
            break

    report.add("INFO", f"PDF could not be opened directly ({first_error}); trying repairs.")

    # 2) Repair chain.
    repairs = [
        ("rebuilt the file structure with pypdf", _repair_with_pypdf),
        ("re-saved the file with the PDFium engine", _repair_with_pdfium),
        ("removed junk data around the PDF and rebuilt it", _strip_junk),
        ("rebuilt the missing index/trailer by scanning every object", _rebuild_xref),
    ]
    errors = [f"open: {first_error}"]
    for description, fn in repairs:
        try:
            fixed = fn(path, pw, workdir)
            pdf = _open_pdf(fixed, "")
            report.add("FIXED", f"Damaged PDF repaired: {description}.")
            return pdf, ""
        except Exception as exc:  # noqa: BLE001
            errors.append(f"{fn.__name__}: {exc}")
            log.debug("repair %s failed", fn.__name__, exc_info=True)

    raise ConversionError(
        f"'{path.name}' is too badly damaged to read, even after 4 automatic repair "
        "attempts. Try re-downloading it or re-exporting it from the original program.\n"
        "Details: " + " | ".join(errors)
    )


# --------------------------------------------------------------------------
# Cell cleaning
# --------------------------------------------------------------------------
_ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
_NUMBER = re.compile(
    r"^(?P<neg1>\()?(?P<neg2>-)?\s*(?P<cur>[$€£¥])?\s*"
    r"(?P<num>\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?|\.\d+)"
    r"\s*(?P<pct>%)?(?P<neg3>\))?$"
)


def to_number(text: str):
    """Convert '1,234.50', '(12)', '-$5', '45%' to numbers; else return None."""
    s = text.strip()
    m = _NUMBER.match(s)
    if not m:
        return None
    num = m.group("num")
    digits = num.replace(",", "").replace(".", "")
    # Keep IDs / ZIP codes / account numbers as text.
    if len(digits) > 15 or (len(num) > 1 and num.startswith("0") and not num.startswith("0.")):
        return None
    if bool(m.group("neg1")) != bool(m.group("neg3")):
        return None
    value = float(num.replace(",", ""))
    if m.group("neg1") or m.group("neg2"):
        value = -value
    if m.group("pct"):
        return value / 100.0
    return int(value) if value.is_integer() and "." not in num else value


def clean_cell(value, convert_numbers: bool = True):
    if value is None:
        return None
    if not isinstance(value, str):
        value = str(value)
    value = _ILLEGAL_XML.sub("", value).replace("\r", " ").replace("\n", " ")
    value = re.sub(r"[ \t]{2,}", " ", value).strip()
    if not value:
        return None
    if convert_numbers:
        n = to_number(value)
        if n is not None:
            return n
    if len(value) > EXCEL_MAX_CELL_CHARS:
        value = value[: EXCEL_MAX_CELL_CHARS - 15] + " …[truncated]"
    return value


def clean_table(table: Sequence[Sequence[object]], convert_numbers: bool = True) -> Table:
    rows = [[clean_cell(c, convert_numbers) for c in (row or [])] for row in (table or [])]
    rows = [r for r in rows if any(c is not None for c in r)]
    if not rows:
        return []
    width = max(len(r) for r in rows)
    rows = [r + [None] * (width - len(r)) for r in rows]
    keep = [i for i in range(width) if any(r[i] is not None for r in rows)]
    rows = [[r[i] for i in keep][:EXCEL_MAX_COLS] for r in rows]
    return rows


# --------------------------------------------------------------------------
# Page extraction strategies
# --------------------------------------------------------------------------
@dataclass
class Block:
    top: float
    rows: Table
    is_table: bool


def _good_table(t: Table) -> bool:
    return len(t) >= 2 and max((len(r) for r in t), default=0) >= 2


def strat_ruled_tables(page) -> Optional[List[Block]]:
    """Tables drawn with lines, plus any text outside them, in reading order."""
    found = page.find_tables({"vertical_strategy": "lines", "horizontal_strategy": "lines"})
    tables = [(t.bbox, clean_table(t.extract())) for t in found]
    tables = [(b, t) for b, t in tables if _good_table(t)]
    if not tables:
        return None
    blocks = [Block(b[1], t, True) for b, t in tables]
    rest = page
    for bbox, _ in tables:
        try:
            rest = rest.outside_bbox(bbox)
        except ValueError:
            pass
    for line in rest.extract_text_lines():
        cell = clean_cell(line.get("text"))
        if cell is not None:
            blocks.append(Block(line["top"], [[cell]], False))
    return sorted(blocks, key=lambda b: b.top)


def strat_aligned_tables(page) -> Optional[List[Block]]:
    """Tables without lines: columns inferred from text alignment."""
    settings = {"vertical_strategy": "text", "horizontal_strategy": "text",
                "min_words_vertical": 3, "min_words_horizontal": 1}
    found = page.find_tables(settings)
    blocks = []
    for t in found:
        rows = clean_table(t.extract())
        if _good_table(rows):
            blocks.append(Block(t.bbox[1], rows, True))
    if not blocks:
        return None
    # Reject degenerate results where most rows have only one filled cell.
    filled = [sum(c is not None for c in r) for b in blocks for r in b.rows]
    if sum(1 for f in filled if f >= 2) < max(2, len(filled) // 3):
        return None
    return blocks


def _split_layout_lines(lines: Iterable[str]) -> Table:
    rows = []
    for line in lines:
        if line.strip():
            rows.append(re.split(r"\s{2,}", line.strip()))
    return clean_table(rows)


def strat_layout_text(page) -> Optional[List[Block]]:
    """Text with its visual layout preserved, split into columns on wide gaps."""
    text = page.extract_text(layout=True) or ""
    rows = _split_layout_lines(text.splitlines())
    return [Block(0, rows, any(len(r) > 1 for r in rows))] if rows else None


def strat_plain_text(page) -> Optional[List[Block]]:
    text = page.extract_text() or ""
    rows = clean_table([[line] for line in text.splitlines()])
    return [Block(0, rows, False)] if rows else None


def find_tesseract() -> Optional[str]:
    exe = shutil.which("tesseract")
    if exe:
        return exe
    candidates = [
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
        "/opt/homebrew/bin/tesseract",
        "/usr/local/bin/tesseract",
        "/usr/bin/tesseract",
    ]
    return next((c for c in candidates if os.path.isfile(c)), None)


def ocr_page(pdf_path: Path, page_index: int, password: str, workdir: Path) -> Optional[List[Block]]:
    exe = find_tesseract()
    if not exe:
        return None
    import pypdfium2 as pdfium

    doc = pdfium.PdfDocument(str(pdf_path), password=password or None)
    try:
        for scale in (300 / 72, 200 / 72, 150 / 72):  # lower DPI if memory runs out
            try:
                img = doc[page_index].render(scale=scale).to_pil()
                break
            except MemoryError:
                continue
        else:
            return None
    finally:
        doc.close()
    img_path = workdir / f"ocr_{page_index}.png"
    img.save(img_path)
    flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
    result = subprocess.run(
        [exe, str(img_path), "stdout", "--psm", "6", "-c", "preserve_interword_spaces=1"],
        capture_output=True, text=True, timeout=180, creationflags=flags,
    )
    img_path.unlink(missing_ok=True)
    if result.returncode != 0:
        raise RuntimeError(result.stderr.strip() or "tesseract failed")
    rows = _split_layout_lines(result.stdout.splitlines())
    return [Block(0, rows, any(len(r) > 1 for r in rows))] if rows else None


def page_looks_scanned(page) -> bool:
    try:
        return len(page.chars) == 0 and len(page.images) > 0
    except Exception:  # noqa: BLE001
        return False


# --------------------------------------------------------------------------
# Workbook writing
# --------------------------------------------------------------------------
_BAD_SHEET_CHARS = re.compile(r"[\[\]:*?/\\]")


class SheetWriter:
    def __init__(self, wb, report: Report):
        self.wb = wb
        self.report = report
        self.names: set = set()

    def unique_name(self, base: str) -> str:
        base = _BAD_SHEET_CHARS.sub("_", base).strip("'") or "Sheet"
        base = base[:31]
        name, n = base, 2
        while name.lower() in self.names:
            suffix = f" ({n})"
            name = base[: 31 - len(suffix)] + suffix
            n += 1
        self.names.add(name.lower())
        return name

    def new_sheet(self, base: str):
        return self.wb.create_sheet(self.unique_name(base))


class _SpillingSheet:
    """Appends rows, moving to a continuation sheet at Excel's row limit."""

    def __init__(self, writer: SheetWriter, base: str):
        self.writer, self.base, self.part = writer, base, 1
        self.ws = writer.new_sheet(base)
        self.row = 0
        self.widths: dict = {}

    def append(self, values: Row, bold: bool = False):
        from openpyxl.styles import Font

        if self.row >= EXCEL_MAX_ROWS:
            self._autosize()
            self.part += 1
            self.writer.report.add(
                "FIXED", f"'{self.base}' exceeded Excel's row limit; continued on part {self.part}."
            )
            self.ws = self.writer.new_sheet(f"{self.base} pt{self.part}")
            self.row = 0
        self.row += 1
        for col, value in enumerate(values, start=1):
            if value is None:
                continue
            cell = self.ws.cell(row=self.row, column=col, value=value)
            if isinstance(value, str) and value.startswith("="):
                cell.data_type = "s"  # PDF text must never become a live formula
            if bold:
                cell.font = Font(bold=True)
            length = len(str(value))
            if length > self.widths.get(col, 0):
                self.widths[col] = length

    def blank(self):
        if self.row:
            self.row += 1

    def _autosize(self):
        from openpyxl.utils import get_column_letter

        for col, width in self.widths.items():
            self.ws.column_dimensions[get_column_letter(col)].width = min(max(8, width + 2), 60)

    def finish(self):
        self._autosize()


def _write_blocks(sheet: _SpillingSheet, blocks: List[Block], report: Report) -> None:
    prev_table = None
    for block in blocks:
        if block.is_table:
            sheet.blank() if prev_table is not None else None
            report.tables += 1
            for i, row in enumerate(block.rows):
                sheet.append(row, bold=(i == 0 and len(block.rows) > 1))
            prev_table = True
        else:
            if prev_table:
                sheet.blank()
            for row in block.rows:
                sheet.append(row)
            prev_table = False


def _write_log_sheet(writer: SheetWriter, report: Report) -> None:
    from openpyxl.styles import Font, PatternFill

    ws = writer.wb.create_sheet(writer.unique_name("Conversion Log"))
    ws.append(["Source", str(report.source)])
    ws.append(["Converted", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    ws.append(["Pages", report.pages])
    ws.append(["Tables found", report.tables])
    ws.append([])
    ws.append(["Page", "Method used"])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    for page, method in sorted(report.methods.items()):
        ws.append([page, method])
    ws.append([])
    ws.append(["Page", "Level", "Message"])
    for c in ws[ws.max_row]:
        c.font = Font(bold=True)
    colors = {"FIXED": "DDEBF7", "WARNING": "FFF2CC", "ERROR": "F8CBAD"}
    for e in report.entries:
        ws.append([e.page, e.level, clean_cell(e.message, convert_numbers=False)])
        if e.level in colors:
            for c in ws[ws.max_row]:
                c.fill = PatternFill("solid", fgColor=colors[e.level])
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 100


def _fallback_dirs() -> List[Path]:
    home = Path.home()
    return [home / "Documents", home / "Desktop", home, Path(tempfile.gettempdir())]


def safe_save(wb, target: Path, report: Report) -> Path:
    """Save atomically; recover from locked files, missing or read-only folders."""
    candidates: List[Path] = [target]
    for n in range(1, 20):
        candidates.append(target.with_name(f"{target.stem} ({n}){target.suffix}"))
    candidates += [d / target.name for d in _fallback_dirs()]

    last_error: Optional[BaseException] = None
    for path in candidates:
        try:
            path.parent.mkdir(parents=True, exist_ok=True)
            fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=str(path.parent))
            os.close(fd)
            try:
                wb.save(tmp)
                os.replace(tmp, path)
            finally:
                if os.path.exists(tmp):
                    os.unlink(tmp)
        except (PermissionError, OSError) as exc:
            last_error = exc
            log.info("could not save to %s: %s", path, exc)
            continue
        if path != target:
            reason = "is open in another program or locked" if isinstance(
                last_error, PermissionError) else "could not be written"
            report.add("FIXED", f"'{target}' {reason}; saved to '{path}' instead.")
        return path
    raise ConversionError(f"Could not save the Excel file anywhere. Last error: {last_error}")


# --------------------------------------------------------------------------
# Orchestration
# --------------------------------------------------------------------------
STRATEGIES = [
    ("ruled tables", strat_ruled_tables),
    ("aligned-text tables", strat_aligned_tables),
    ("layout text", strat_layout_text),
    ("plain text", strat_plain_text),
]
SAFE_STRATEGIES = [("layout text", strat_layout_text), ("plain text", strat_plain_text)]


def default_output_path(pdf_path: Path) -> Path:
    return pdf_path.with_suffix(".xlsx")


def _extract_page(pdf, idx, opened_path, pw, workdir, report, strategies, ocr):
    page = pdf.pages[idx]
    pno = idx + 1
    try:
        scanned = page_looks_scanned(page)
        if scanned and ocr:
            try:
                blocks = ocr_page(opened_path, idx, pw, workdir)
            except Exception as exc:  # noqa: BLE001
                blocks = None
                report.add("WARNING", f"OCR failed ({exc}).", pno)
            if blocks:
                report.methods[pno] = "OCR"
                report.add("FIXED", "Scanned page: text recovered with OCR.", pno)
                return blocks
            if find_tesseract() is None:
                report.add("WARNING", "Page is a scanned image. Install Tesseract OCR "
                                      "to extract its text automatically.", pno)
        errors = []
        for name, fn in strategies:
            try:
                blocks = fn(page)
            except MemoryError:
                errors.append(f"{name}: out of memory")
                continue
            except Exception as exc:  # noqa: BLE001
                errors.append(f"{name}: {exc}")
                log.debug("strategy %s failed on page %s", name, pno, exc_info=True)
                continue
            if blocks:
                if errors:
                    report.add("FIXED", f"Used '{name}' after: {'; '.join(errors)}", pno)
                report.methods[pno] = name
                return blocks
        report.methods[pno] = "none (empty)"
        if errors:
            report.add("ERROR", "Could not read this page: " + "; ".join(errors), pno)
        elif not scanned:
            report.add("INFO", "Page has no text.", pno)
        return []
    finally:
        try:
            page.close()  # release cached objects to keep memory flat
        except Exception:  # noqa: BLE001
            pass


def _convert_once(src, out, password, password_callback, single_sheet, ocr,
                  progress, cancel, report, safe_mode):
    from openpyxl import Workbook

    with tempfile.TemporaryDirectory(prefix="pdf2excel_") as tmp:
        workdir = Path(tmp)
        pdf, pw = open_document(src, report, workdir, password, password_callback)
        opened_path = Path(pdf.stream.name) if hasattr(pdf.stream, "name") else src
        try:
            total = len(pdf.pages)
            report.pages = total
            wb = Workbook()
            wb.remove(wb.active)
            writer = SheetWriter(wb, report)
            strategies = SAFE_STRATEGIES if safe_mode else STRATEGIES
            combined = _SpillingSheet(writer, "All Pages") if single_sheet else None
            for idx in range(total):
                if cancel is not None and cancel.is_set():
                    raise Cancelled("Conversion cancelled.")
                if progress:
                    progress(idx, total, f"Reading page {idx + 1} of {total}")
                blocks = _extract_page(pdf, idx, opened_path, pw, workdir,
                                       report, strategies, ocr)
                if combined is not None:
                    if blocks:
                        combined.blank()
                        combined.append([f"— Page {idx + 1} —"], bold=True)
                        _write_blocks(combined, blocks, report)
                else:
                    sheet = _SpillingSheet(writer, f"Page {idx + 1}")
                    if blocks:
                        _write_blocks(sheet, blocks, report)
                    else:
                        sheet.append(["(no extractable content on this page)"])
                    sheet.finish()
            if combined is not None:
                combined.finish()
            _write_log_sheet(writer, report)
            if progress:
                progress(total, total, "Saving Excel file")
            report.output = safe_save(wb, out, report)
            return report
        finally:
            pdf.close()


def convert(
    pdf_path,
    output_path=None,
    *,
    password: Optional[str] = None,
    password_callback: Optional[PasswordFn] = None,
    single_sheet: bool = False,
    ocr: bool = True,
    progress: Optional[ProgressFn] = None,
    cancel: Optional[threading.Event] = None,
) -> Report:
    """Convert a PDF to .xlsx. Returns a Report; raises ConversionError only
    when every recovery path has failed."""
    src = Path(pdf_path).expanduser().resolve()
    out = Path(output_path).expanduser() if output_path else default_output_path(src)
    if out.suffix.lower() != ".xlsx":
        out = out.with_suffix(".xlsx")
    _validate_input(src)

    report = Report(source=src)
    try:
        return _convert_once(src, out, password, password_callback, single_sheet,
                             ocr, progress, cancel, report, safe_mode=False)
    except ConversionError:
        raise
    except Exception as exc:  # noqa: BLE001 - last-resort self-healing
        log.exception("unexpected failure; retrying in safe mode")
        safe_report = Report(source=src)
        safe_report.add("FIXED", f"Unexpected error ({type(exc).__name__}: {exc}); "
                                 "re-ran the conversion in safe mode (text only).")
        try:
            return _convert_once(src, out, password, password_callback, single_sheet,
                                 ocr=False, progress=progress, cancel=cancel,
                                 report=safe_report, safe_mode=True)
        except ConversionError:
            raise
        except Exception as exc2:  # noqa: BLE001
            log.exception("safe mode failed too")
            raise ConversionError(
                f"Conversion failed even in safe mode: {type(exc2).__name__}: {exc2}. "
                f"A detailed log was saved to {log_file_path()}."
            ) from exc2


# --------------------------------------------------------------------------
# Logging setup
# --------------------------------------------------------------------------
def log_file_path() -> Path:
    base = Path(os.environ.get("LOCALAPPDATA") or Path.home() / ".pdf2excel")
    if os.environ.get("LOCALAPPDATA"):
        base = base / "PDF2Excel"
    return base / "logs" / "pdf2excel.log"


def setup_logging(verbose: bool = False) -> None:
    from logging.handlers import RotatingFileHandler

    root = logging.getLogger("pdf2excel")
    if root.handlers:
        return
    root.setLevel(logging.DEBUG)
    try:
        path = log_file_path()
        path.parent.mkdir(parents=True, exist_ok=True)
        fh = RotatingFileHandler(path, maxBytes=2_000_000, backupCount=3, encoding="utf-8")
        fh.setLevel(logging.DEBUG)
        fh.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(message)s"))
        root.addHandler(fh)
    except OSError:
        pass  # logging must never break the app
    if verbose:
        sh = logging.StreamHandler()
        sh.setLevel(logging.INFO)
        root.addHandler(sh)
    # pdfminer is extremely chatty about harmless font issues.
    for noisy in ("pdfminer", "pypdf"):
        logging.getLogger(noisy).setLevel(logging.ERROR)
