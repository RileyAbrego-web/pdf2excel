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
MAX_PAGES = 20_000
MAX_AUTO_OCR_RETRIES = 10      # per file; "Try again" (thorough) has no limit
MAX_PAGE_CONTENT = 25_000_000   # bytes of drawing commands before a page uses fast text mode
TEMP_PREFIX = ".~pdf2excel-"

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


class DamagedPDF(ConversionError):
    """Raised when the PDF structure can't be opened; text salvage may still work."""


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
    page_quality: dict = field(default_factory=dict)  # page number -> quality.PageQuality
    file_flags: list = field(default_factory=list)    # [(grade, reason)] for the whole file
    ocr_retries: int = 0                               # automatic OCR re-reads used so far

    def flag(self, grade: str, reason: str) -> None:
        self.file_flags.append((grade, reason))

    @property
    def grade(self) -> str:
        from .quality import worst
        return worst([q.grade for q in self.page_quality.values()] + [g for g, _ in self.file_flags])

    def review_points(self) -> List[str]:
        """Everything a reviewer should look at, most serious first."""
        from .quality import RANK
        items = [(RANK[g], r) for g, r in self.file_flags if RANK[g] > 0]
        for pno, q in sorted(self.page_quality.items()):
            items += [(RANK[q.grade], f"Page {pno}: {r}") for r in q.reasons if RANK[q.grade] > 0]
        return [r for _, r in sorted(items, key=lambda x: -x[0])]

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
        from .quality import LABEL, MEANING
        g = self.grade
        lines = [f"{g.upper()} ({LABEL[g]}): {MEANING[g]}",
                 f"Converted {self.pages} page(s), {self.tables} table(s) -> {self.output}"]
        points = self.review_points()
        if points:
            lines.append("Check:")
            lines += [f"  • {p}" for p in points[:15]]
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


def _is_install_problem(exc: BaseException) -> bool:
    """True when the failure is a broken installation, not a broken PDF."""
    seen = set()
    while exc is not None and id(exc) not in seen:
        seen.add(id(exc))
        text = str(exc)
        if isinstance(exc, ImportError) or "dlopen(" in text or "DLL load failed" in text \
                or "cannot open shared object" in text:
            return True
        exc = exc.__cause__ or exc.__context__
    return False


def _validate_input(path: Path) -> None:
    if not path.exists():
        raise ConversionError(f"The file '{path}' does not exist.")
    if path.is_dir():
        raise ConversionError(f"'{path}' is a folder, not a PDF file.")
    try:
        with open(path, "rb") as fh:
            fh.read(1)
    except PermissionError:
        raise ConversionError(f"No permission to read '{path.name}'. Copy it to your "
                              "Documents folder or check its permissions, then try again.")
    except OSError as exc:
        raise ConversionError(f"'{path.name}' could not be read: {exc.strerror or exc}. "
                              "If it is on a network drive or USB stick, copy it locally first.")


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
    from .salvage import PDFIUM_LOCK

    with PDFIUM_LOCK:
        return _repair_with_pdfium_unlocked(pdfium, src, password, workdir)


def _repair_with_pdfium_unlocked(pdfium, src: Path, password: str, workdir: Path) -> Path:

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
        if n > MAX_PAGES:
            raise ValueError(f"document claims {n} pages (limit {MAX_PAGES})")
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
            if _is_install_problem(exc):
                raise ConversionError(
                    "A part of the PDF to Excel app failed to load, so no PDF can be read. "
                    "Please reinstall the app from the download page. "
                    f"(Technical detail: {str(exc).splitlines()[0][:200]})") from exc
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
            report.flag("yellow", "The PDF was damaged and had to be repaired: check that no "
                                  "pages or rows are missing at the end.")
            return pdf, ""
        except Exception as exc:  # noqa: BLE001
            errors.append(f"{fn.__name__}: {exc}")
            log.debug("repair %s failed", fn.__name__, exc_info=True)

    raise DamagedPDF(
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


def clean_cell(value, convert_numbers: bool = False):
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


def clean_table(table: Sequence[Sequence[object]], convert_numbers: bool = False) -> Table:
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


def _tables_plus_text(page, tables) -> List[Block]:
    """Tables plus every line of text outside them, in reading order."""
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


def strat_ruled_tables(page) -> Optional[List[Block]]:
    """Tables drawn with lines, plus any text outside them, in reading order."""
    found = page.find_tables({"vertical_strategy": "lines", "horizontal_strategy": "lines"})
    tables = [(t.bbox, clean_table(t.extract())) for t in found]
    tables = [(b, t) for b, t in tables if _good_table(t)]
    return _tables_plus_text(page, tables) if tables else None


def strat_aligned_tables(page) -> Optional[List[Block]]:
    """Tables without lines (columns inferred from text alignment), plus surrounding text."""
    settings = {"vertical_strategy": "text", "horizontal_strategy": "text",
                "min_words_vertical": 3, "min_words_horizontal": 1}
    tables = [(t.bbox, clean_table(t.extract())) for t in page.find_tables(settings)]
    tables = [(b, t) for b, t in tables if _good_table(t)]
    if not tables:
        return None
    # Reject degenerate results where most rows have only one filled cell.
    filled = [sum(c is not None for c in r) for _, t in tables for r in t]
    if sum(1 for f in filled if f >= 2) < max(2, len(filled) // 3):
        return None
    return _tables_plus_text(page, tables)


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


def _rows_from_tesseract_tsv(tsv: str):
    """Rebuild rows/columns from Tesseract word boxes; returns (rows, mean confidence)."""
    lines: dict = {}
    confs, weights = [], []
    for raw in tsv.splitlines()[1:]:
        f = raw.split("\t")
        if len(f) < 12 or not f[11].strip():
            continue
        try:
            conf = float(f[10])
            left, width, height = int(f[6]), int(f[8]), int(f[9])
        except ValueError:
            continue
        if conf < 0:
            continue
        key = (int(f[2]), int(f[3]), int(f[4]))
        lines.setdefault(key, []).append((left, left + width, height, f[11].strip()))
        confs.append(conf * len(f[11].strip()))
        weights.append(len(f[11].strip()))
    rows = []
    for key in sorted(lines):
        words = sorted(lines[key])
        gap_limit = sorted(h for *_, h, _ in words)[len(words) // 2] * 1.2
        cells, cur, prev_right = [], [], None
        for left, right, _h, text in words:
            if prev_right is not None and left - prev_right > gap_limit:
                cells.append(" ".join(cur)); cur = []
            cur.append(text)
            prev_right = right
        cells.append(" ".join(cur))
        rows.append(cells)
    conf = sum(confs) / sum(weights) if weights else 0.0
    return clean_table(rows), conf


def ocr_page(pdf_path: Path, page_index: int, password: str, workdir: Path, dpi: int = 300):
    """Returns (blocks, confidence 0-100) or (None, None) when OCR is unavailable."""
    exe = find_tesseract()
    if not exe:
        return None, None
    import pypdfium2 as pdfium
    from .salvage import PDFIUM_LOCK

    with PDFIUM_LOCK:  # render under the lock; OCR itself runs outside it
        doc = pdfium.PdfDocument(str(pdf_path), password=password or None)
        try:
            for d in (dpi, 200, 150):  # lower DPI if memory runs out
                try:
                    img = doc[page_index].render(scale=d / 72).to_pil()
                    break
                except MemoryError:
                    continue
            else:
                return None, None
        finally:
            doc.close()
    img_path = workdir / f"ocr_{page_index}.png"
    img.save(img_path)
    flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
    try:
        result = subprocess.run([exe, str(img_path), "stdout", "--psm", "6", "tsv"],
                                capture_output=True, text=True, timeout=100, creationflags=flags)
    finally:
        img_path.unlink(missing_ok=True)
    if result.returncode != 0:
        raise RuntimeError(result.stderr.strip() or "tesseract failed")
    rows, conf = _rows_from_tesseract_tsv(result.stdout)
    return ([Block(0, rows, any(len(r) > 1 for r in rows))] if rows else []), conf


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
            if isinstance(value, str):
                number = to_number(value)
                if number is not None:
                    value = number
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
    """'Quality Check' sheet: the verdict in one big coloured line, then what to
    review, page by page grades, and the full log. Placed first when the result
    needs review so nobody misses it."""
    from openpyxl.styles import Alignment, Font, PatternFill
    from .quality import FILL, LABEL, MEANING, TAB

    g = report.grade
    ws = writer.wb.create_sheet(writer.unique_name("Quality Check"))
    ws.sheet_properties.tabColor = TAB[g]
    bold = Font(bold=True)
    icon = {"green": "✔", "yellow": "⚠", "red": "✖"}

    ws.append([f"{icon[g]}  {g.upper()}: {LABEL[g]}"])
    ws["A1"].font = Font(bold=True, size=16)
    ws.append([MEANING[g]])
    for row in (1, 2):
        for col in range(1, 6):
            ws.cell(row=row, column=col).fill = PatternFill("solid", fgColor=FILL[g])
    ws.append([])
    ws.append(["Source", clean_cell(str(report.source))])
    ws.append(["Converted", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    ws.append(["Pages", report.pages, "Tables found", report.tables])
    ws.append([])

    points = report.review_points()
    if points:
        ws.append(["What to check"])
        ws[ws.max_row][0].font = Font(bold=True, size=13)
        for p in points:
            ws.append(["•", clean_cell(p)])
        ws.append([])

    if report.page_quality:
        ws.append(["Page", "Grade", "Text matched", "Method", "Notes"])
        for c in ws[ws.max_row]:
            c.font = bold
        for pno, q in sorted(report.page_quality.items()):
            cov = f"{q.coverage:.0%}" if q.coverage is not None else "n/a"
            ws.append([pno, LABEL[q.grade], cov, (clean_cell(q.method) or "") + (" (retried)" if q.retried else ""),
                       clean_cell("; ".join(q.reasons)) or ""])
            ws.cell(row=ws.max_row, column=2).fill = PatternFill("solid", fgColor=FILL[q.grade])
        ws.append([])

    ws.append(["Full log"])
    ws[ws.max_row][0].font = Font(bold=True, size=13)
    ws.append(["Page", "Level", "Message"])
    for c in ws[ws.max_row]:
        c.font = bold
    for e in report.entries:
        ws.append([e.page, e.level, clean_cell(e.message)])
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["D"].width = 30
    ws.column_dimensions["E"].width = 90
    for row in ws.iter_rows(min_row=8):
        for c in row:
            c.alignment = Alignment(wrap_text=c.column >= 2 and c.column != 3, vertical="top")
    if g != "green":
        writer.wb.move_sheet(ws, offset=-(len(writer.wb.sheetnames) - 1))
        writer.wb.active = 0


def _fallback_dirs() -> List[Path]:
    home = Path.home()
    return [home / "Documents", home / "Desktop", home, Path(tempfile.gettempdir())]


def _clean_stale_temps(folder: Path, max_age: float = 600) -> None:
    import time
    try:
        for p in folder.glob(TEMP_PREFIX + "*"):
            if time.time() - p.stat().st_mtime > max_age:
                p.unlink()
    except OSError:
        pass


def safe_save(wb, target: Path, report: Report) -> Path:
    """Save atomically; recover from locked files, missing or read-only folders.
    *wb* is an openpyxl Workbook or a callable that writes to a given path."""
    write = wb if callable(wb) else wb.save
    candidates: List[Path] = [target]
    for n in range(1, 20):
        candidates.append(target.with_name(f"{target.stem} ({n}){target.suffix}"))
    candidates += [d / target.name for d in _fallback_dirs()]

    last_error: Optional[BaseException] = None
    for path in candidates:
        try:
            if path.exists() and path.is_dir():
                raise IsADirectoryError(f"'{path}' is a folder")
            path.parent.mkdir(parents=True, exist_ok=True)
            _clean_stale_temps(path.parent)
            fd, tmp = tempfile.mkstemp(prefix=TEMP_PREFIX, suffix=".xlsx", dir=str(path.parent))
            os.close(fd)
            try:
                write(tmp)
                os.replace(tmp, path)
            finally:
                if os.path.exists(tmp):
                    os.unlink(tmp)
        except (PermissionError, OSError) as exc:  # incl. disk full, read-only, too-long path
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
    from .cli import output_stem
    return pdf_path.with_name(output_stem(pdf_path) + ".xlsx")


def _content_size(page, cap: int) -> int:
    """Decompressed size of a page's drawing commands, counting no further than *cap*."""
    import zlib
    from pdfminer.pdftypes import PDFStream, resolve1

    total = 0
    try:
        contents = page.page_obj.contents or []
    except Exception:  # noqa: BLE001
        return 0
    for ref in contents:
        try:
            st = resolve1(ref)
            if not isinstance(st, PDFStream):
                continue
            raw = st.rawdata
            if raw is None:
                total += len(st.data or b"")
                continue
            names = [getattr(f, "name", str(f)) for f, _ in st.get_filters()]
            if names[:1] == ["FlateDecode"]:
                d, buf = zlib.decompressobj(), raw
                while buf and total <= cap:
                    total += len(d.decompress(buf, 1 << 20))
                    buf = d.unconsumed_tail
            else:
                total += len(raw)
        except Exception:  # noqa: BLE001
            continue
        if total > cap:
            break
    return total


def _fast_text_blocks(opened_path, idx, pw):
    from .salvage import pdfium_page_text
    rows = _split_layout_lines(pdfium_page_text(opened_path, idx, pw).splitlines())
    return [Block(0, rows, any(len(r) > 1 for r in rows))] if rows else []


def _test_hooks(idx):
    """Fault injection for the stability test-suite (env vars, never set in normal use)."""
    if os.environ.get("PDF2EXCEL_TEST_HANG_PAGE") == str(idx + 1):
        import time
        time.sleep(3600)
    if os.environ.get("PDF2EXCEL_TEST_CRASH_PAGE") == str(idx + 1):
        os._exit(139)  # simulate a hard crash (e.g. segfault in a native library)


def _reference_text(opened_path, idx, pw, page=None) -> str:
    """The page's text as seen by a second, independent engine (PDFium)."""
    from .salvage import pdfium_page_text
    try:
        return pdfium_page_text(opened_path, idx, pw)
    except Exception:  # noqa: BLE001
        try:
            return page.extract_text() if page is not None else ""
        except Exception:  # noqa: BLE001
            return ""


def _page_has_images(page) -> bool:
    try:
        return bool(page.images)
    except Exception:  # noqa: BLE001
        return False


def _page_has_text(page) -> bool:
    try:
        return bool(page.chars)
    except Exception:  # noqa: BLE001
        return True


def _record(report, pno, blocks, q):
    report.page_quality[pno] = q
    report.methods[pno] = q.method
    return blocks


def _extract_page(pdf, idx, opened_path, pw, workdir, report, strategies, ocr,
                  skip_pages=(), thorough=False):
    """Read one page, grade the result against an independent reading, and if
    it is not trustworthy send it back through the other methods."""
    from .quality import GREEN, RED, YELLOW, LABEL, PageQuality, grade_page

    pno = idx + 1
    if idx in skip_pages:
        ref = _reference_text(opened_path, idx, pw)
        try:
            blocks = _fast_text_blocks(opened_path, idx, pw)
        except Exception as exc:  # noqa: BLE001
            blocks = []
            report.add("ERROR", f"It crashed the reader and fast mode failed too ({exc}).", pno)
        return _record(report, pno, blocks,
                       grade_page(pno, blocks, "fast text (after crash/freeze)", ref))
    _test_hooks(idx)
    page = pdf.pages[idx]
    try:
        ref = _reference_text(opened_path, idx, pw, page)
        size = _content_size(page, MAX_PAGE_CONTENT)
        if size > MAX_PAGE_CONTENT:
            report.add("FIXED", f"Page has an abnormally large drawing (over "
                                f"{MAX_PAGE_CONTENT // 1_000_000} MB, possibly a 'PDF bomb'); "
                                "read it in fast text mode to avoid freezing.", pno)
            try:
                blocks = _fast_text_blocks(opened_path, idx, pw)
            except Exception as exc:  # noqa: BLE001
                report.add("ERROR", f"Fast text mode failed too ({exc}).", pno)
                blocks = []
            return _record(report, pno, blocks,
                           grade_page(pno, blocks, "fast text (oversized page)", ref))

        scanned = page_looks_scanned(page)
        if not scanned and not ref.strip() and not _page_has_text(page):
            q = PageQuality(page=pno, method="blank page")
            if report.file_flags:  # the file was damaged: an empty page may be a lost page
                q.worse(YELLOW, "Page is empty; it may have lost its content when the file was damaged.")
            return _record(report, pno, [], q)
        has_ocr = ocr and find_tesseract() is not None
        attempts = []   # (quality, blocks)
        errors = []

        def consider(name, blocks, conf=None):
            q = grade_page(pno, blocks, name, None if conf is not None else ref,
                           ocr_confidence=conf, scanned=scanned)
            attempts.append((q, blocks))
            return q

        def try_ocr(dpi):
            try:
                blocks, conf = ocr_page(opened_path, idx, pw, workdir, dpi=dpi)
            except Exception as exc:  # noqa: BLE001
                errors.append(f"OCR: {exc}")
                return
            if blocks:  # an OCR pass that finds no words is not a reading
                consider("OCR", blocks, conf)

        dpi = 400 if thorough else 300
        if scanned and has_ocr:
            try_ocr(dpi)
        elif scanned and find_tesseract() is None:
            report.add("WARNING", "Page is a scanned image. Install Tesseract OCR "
                                  "to extract its text automatically.", pno)

        if not (attempts and attempts[-1][0].grade == GREEN):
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
                if blocks and consider(name, blocks).grade == GREEN:
                    break

        best = max(attempts, key=lambda a: a[0].score) if attempts else None
        if best is None or best[0].grade == RED or (thorough and best[0].grade != GREEN):
            # Sent back through: a different engine, then OCR of the rendered page
            # (OCR also fixes PDFs whose fonts produce garbled text).
            try:
                blocks = _fast_text_blocks(opened_path, idx, pw)
                if blocks:
                    consider("PDFium text", blocks)
            except Exception as exc:  # noqa: BLE001
                errors.append(f"PDFium: {exc}")
            # OCR the rendered page only where it can help: garbled fonts or image-only
            # pages. Capped per file so a long damaged PDF can't take hours.
            from .quality import blocks_text, garbage_ratio
            garbled = any(garbage_ratio(blocks_text(b)) > 0.05 for _, b in attempts)
            useful = thorough or garbled or scanned or _page_has_images(page)
            if has_ocr and useful and not any(q.method == "OCR" for q, _ in attempts):
                if thorough or report.ocr_retries < MAX_AUTO_OCR_RETRIES:
                    report.ocr_retries += 1
                    try_ocr(dpi)
                elif report.ocr_retries == MAX_AUTO_OCR_RETRIES:
                    report.ocr_retries += 1
                    report.add("INFO", f"Re-read {MAX_AUTO_OCR_RETRIES} pages with OCR; skipped "
                                       "OCR on further pages to save time. Use Try again for a "
                                       "full, thorough pass.")

        if not attempts:
            q = grade_page(pno, [], "none", ref, scanned=scanned)
            if errors:
                q.worse(RED, "Could not read this page: " + "; ".join(errors))
                report.add("ERROR", "Could not read this page: " + "; ".join(errors), pno)
            elif ref.strip():
                q.worse(RED, "The page has text, but none of the methods could extract it.")
            return _record(report, pno, [], q)

        q, blocks = max(attempts, key=lambda a: a[0].score)
        first = attempts[0][0]
        if errors:
            report.add("FIXED", f"Some reading methods failed ({'; '.join(errors)}); "
                                f"used '{q.method}' instead.", pno)
        if q is not first and first.grade != GREEN:
            q.retried = True
            report.add("FIXED", f"First reading ('{first.method}') graded {LABEL[first.grade]}; "
                                f"re-checked with other methods and kept '{q.method}' "
                                f"({LABEL[q.grade]}).", pno)
        return _record(report, pno, blocks, q)
    finally:
        try:
            page.close()  # release cached objects to keep memory flat
        except Exception:  # noqa: BLE001
            pass


def _new_workbook(report):
    from openpyxl import Workbook

    wb = Workbook()
    wb.remove(wb.active)
    return wb, SheetWriter(wb, report)


def _color_tab(ws, report, label):
    from .quality import TAB
    if label.startswith("Page "):
        try:
            q = report.page_quality.get(int(label.split()[1]))
        except (ValueError, IndexError):
            q = None
        if q is not None:
            ws.sheet_properties.tabColor = TAB[q.grade]


def _write_pages(writer, pages, single_sheet, report):
    """pages: iterable of (label, blocks)."""
    combined = _SpillingSheet(writer, "All Pages") if single_sheet else None
    for label, blocks in pages:
        if combined is not None:
            if blocks:
                combined.blank()
                combined.append([f"— {label} —"], bold=True)
                _write_blocks(combined, blocks, report)
        else:
            sheet = _SpillingSheet(writer, label)
            if blocks:
                _write_blocks(sheet, blocks, report)
            else:
                sheet.append(["(no extractable content on this page)"])
            sheet.finish()
            _color_tab(sheet.ws, report, label)
    if combined is not None:
        if combined.row == 0:
            combined.append(["(no extractable content)"])
        combined.finish()
        from .quality import TAB
        combined.ws.sheet_properties.tabColor = TAB[report.grade]


def _check_cancel(cancel):
    if cancel is not None and cancel.is_set():
        raise Cancelled("Conversion cancelled. Nothing was saved.")


def _convert_once(src, out, password, password_callback, single_sheet, ocr,
                  progress, cancel, report, safe_mode, skip_pages=(), thorough=False):
    from . import inputs

    with tempfile.TemporaryDirectory(prefix="pdf2excel_") as tmp:
        workdir = Path(tmp)
        prepared = inputs.prepare(src, workdir)
        for level, msg in prepared.notes:
            report.add(level, msg)
            if level == "WARNING":
                report.flag("yellow", msg)
        _check_cancel(cancel)

        if prepared.xlsx is not None:                     # already Excel: copy through
            report.pages = 0
            report.output = safe_save(lambda p: shutil.copyfile(prepared.xlsx, p), out, report)
            return report

        wb, writer = _new_workbook(report)
        if prepared.sheets is not None:                   # CSV / text / HTML / Word
            report.pages = len(prepared.sheets)
            if progress:
                progress(0, 1, f"Importing {prepared.kind}")
            _write_pages(writer, prepared.sheets, False, report)
        else:
            try:
                pdf, pw = open_document(prepared.pdf, report, workdir, password, password_callback)
            except DamagedPDF as exc:
                pdf = None
                _salvage_into(writer, prepared.pdf, password or "", single_sheet, report, exc)
            if pdf is not None:
                opened_path = Path(pdf.stream.name) if hasattr(pdf.stream, "name") else prepared.pdf
                try:
                    total = len(pdf.pages)
                    report.pages = total
                    strategies = SAFE_STRATEGIES if safe_mode else STRATEGIES

                    def pages():
                        for idx in range(total):
                            _check_cancel(cancel)
                            if progress:
                                progress(idx, total, f"Reading page {idx + 1} of {total}")
                            yield f"Page {idx + 1}", _extract_page(
                                pdf, idx, opened_path, pw, workdir, report, strategies,
                                ocr, skip_pages, thorough)

                    _write_pages(writer, pages(), single_sheet, report)
                finally:
                    pdf.close()
        _check_cancel(cancel)
        _write_log_sheet(writer, report)
        if progress:
            progress(max(report.pages, 1), max(report.pages, 1), "Saving Excel file")
        _check_cancel(cancel)
        report.output = safe_save(wb, out, report)
        return report


def _salvage_into(writer, pdf_path, password, single_sheet, report, exc):
    from .salvage import salvage_pages

    texts, method = salvage_pages(pdf_path, password)
    if not texts:
        raise exc
    report.add("FIXED", f"PDF structure was beyond repair, but its text was rescued with the "
                        f"{method}. Table layout may be simplified.")
    report.flag("yellow", "The PDF was badly damaged; only its text could be rescued, so table "
                          "layout is simplified and some content may be missing.")
    report.pages = len(texts)
    from .quality import PageQuality, YELLOW
    pages = []
    for i, t in enumerate(texts):
        rows = _split_layout_lines(t.splitlines())
        q = PageQuality(page=i + 1, method=f"salvaged ({method})")
        q.worse(YELLOW, "Text rescued from a damaged file: compare with the original.")
        report.page_quality[i + 1] = q
        pages.append((f"Page {i + 1}", [Block(0, rows, any(len(r) > 1 for r in rows))] if rows else []))
    _write_pages(writer, pages, single_sheet, report)


def _clean_stale_workdirs(max_age: float = 6 * 3600) -> None:
    import time
    for d in Path(tempfile.gettempdir()).glob("pdf2excel_*"):
        try:
            if d.is_dir() and "fuzz" not in d.name and time.time() - d.stat().st_mtime > max_age:
                shutil.rmtree(d, ignore_errors=True)
        except OSError:
            pass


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
    skip_pages: Iterable[int] = (),
    thorough: bool = False,
) -> Report:
    """Convert a PDF (or image/CSV/HTML/Word/ZIP of PDFs) to .xlsx in this
    process. Returns a Report; raises ConversionError only when every
    recovery path has failed. GUI/CLI use supervisor.convert_supervised,
    which adds crash and freeze protection around this."""
    src = Path(pdf_path).expanduser().resolve()
    out = Path(output_path).expanduser() if output_path else default_output_path(src)
    if out.suffix.lower() != ".xlsx":
        known = ("", ".pdf", ".xls", ".csv", ".txt", ".png", ".jpg", ".jpeg", ".tif", ".tiff")
        out = out.with_suffix(".xlsx") if out.suffix.lower() in known else out.with_name(out.name + ".xlsx")
    if out.resolve() == src:
        out = out.with_name(out.stem + " (converted).xlsx")
    _validate_input(src)
    _clean_stale_workdirs()
    skip = set(skip_pages)

    report = Report(source=src)
    try:
        return _convert_once(src, out, password, password_callback, single_sheet,
                             ocr, progress, cancel, report, safe_mode=False, skip_pages=skip,
                             thorough=thorough)
    except ConversionError:
        raise
    except Exception as exc:  # noqa: BLE001 - last-resort self-healing
        log.exception("unexpected failure; retrying in safe mode")
        safe_report = Report(source=src)
        safe_report.add("FIXED", f"Unexpected error ({type(exc).__name__}: {exc}); "
                                 "re-ran the conversion in safe mode (text only).")
        safe_report.flag("yellow", "An internal error forced a simplified, text-only conversion.")
        try:
            return _convert_once(src, out, password, password_callback, single_sheet,
                                 ocr=False, progress=progress, cancel=cancel,
                                 report=safe_report, safe_mode=True, skip_pages=skip,
                                 thorough=thorough)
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
