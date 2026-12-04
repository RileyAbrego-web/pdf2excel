"""Work out what a file *really* is (by its bytes, not its name) and turn it
into something the converter can use.

Result is one of:
  * a PDF path (the original, or an unwrapped/converted copy in workdir)
  * ready-made sheets for tabular non-PDF sources (CSV, TXT, HTML, Word)
  * an existing Excel workbook to copy through
or a clear ConversionError for formats that cannot be handled.
"""

from __future__ import annotations

import base64
import binascii
import csv
import gzip
import io
import re
import zipfile
import zlib
from dataclasses import dataclass, field
from html.parser import HTMLParser
from pathlib import Path
from typing import List, Optional, Tuple
from xml.etree import ElementTree as ET

MAX_UNPACKED = 1_000_000_000       # refuse archives that inflate beyond 1 GB
MAX_TEXT_BYTES = 200_000_000
SUPPORTED = "PDF, images (PNG/JPG/TIFF/BMP/GIF/WEBP), CSV/TXT, HTML, Word (.docx), Excel (.xlsx) or a ZIP of PDFs"


@dataclass
class Prepared:
    kind: str                                    # what the file turned out to be
    pdf: Optional[Path] = None
    sheets: Optional[List[Tuple[str, list]]] = None   # [(sheet name, blocks)]
    xlsx: Optional[Path] = None
    notes: List[Tuple[str, str]] = field(default_factory=list)  # (level, message)


def _err(msg):
    from .converter import ConversionError
    return ConversionError(msg)


# ------------------------------------------------------------------ sniffing
_IMAGE_MAGIC = (b"\x89PNG\r\n\x1a\n", b"\xff\xd8\xff", b"GIF87a", b"GIF89a", b"II*\x00",
                b"MM\x00*", b"BM")


def _is_image(head: bytes) -> bool:
    return head.startswith(_IMAGE_MAGIC) or (head[:4] == b"RIFF" and head[8:12] == b"WEBP")


def _looks_binary(sample: bytes) -> bool:
    if not sample:
        return False
    if sample.startswith((b"\xff\xfe", b"\xfe\xff")):
        return False  # UTF-16 text
    ctrl = sum(1 for b in sample if b < 32 and b not in (9, 10, 12, 13))
    return ctrl > max(2, len(sample) // 100)


def _decode_text(data: bytes) -> str:
    for bom, enc in ((b"\xef\xbb\xbf", "utf-8-sig"), (b"\xff\xfe\x00\x00", "utf-32"),
                     (b"\xff\xfe", "utf-16"), (b"\xfe\xff", "utf-16")):
        if data.startswith(bom):
            return data.decode(enc, errors="replace")
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        return data.decode("cp1252", errors="replace")


# ------------------------------------------------------------------ parsers
def _blocks(rows, is_table=True):
    from .converter import Block, clean_table
    rows = clean_table(rows)
    return [Block(0, rows, is_table and any(len(r) > 1 for r in rows))] if rows else []


def _parse_delimited(text: str):
    lines = [l for l in text.splitlines() if l.strip()]
    if not lines:
        return []
    sample = "\n".join(lines[:200])
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        rows = list(csv.reader(io.StringIO("\n".join(lines)), dialect))
        widths = [len(r) for r in rows]
        common = max(set(widths), key=widths.count)
        if len(rows) >= 2 and common >= 2 and widths.count(common) >= len(rows) * 0.6:
            return rows
    except (csv.Error, ValueError):
        pass
    return [re.split(r"\t|\s{2,}", l.strip()) for l in lines]


class _HTMLTables(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.tables, self.text, self._stack = [], [], []
        self._cell = None
        self._skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style"):
            self._skip += 1
        elif tag == "table":
            self._stack.append([])
        elif tag == "tr" and self._stack:
            self._stack[-1].append([])
        elif tag in ("td", "th") and self._stack:
            if not self._stack[-1]:
                self._stack[-1].append([])
            self._cell = []
        elif tag in ("br", "p", "div", "li", "h1", "h2", "h3") and not self._stack:
            self.text.append("\n")

    def handle_endtag(self, tag):
        if tag in ("script", "style"):
            self._skip = max(0, self._skip - 1)
        elif tag in ("td", "th") and self._stack and self._cell is not None:
            self._stack[-1][-1].append(" ".join("".join(self._cell).split()))
            self._cell = None
        elif tag == "table" and self._stack:
            self.tables.append(self._stack.pop())

    def handle_data(self, data):
        if self._skip:
            return
        if self._cell is not None:
            self._cell.append(data)
        elif not self._stack:
            self.text.append(data)


def _parse_html(text: str):
    p = _HTMLTables()
    p.feed(text)
    p.close()
    sheets = [(f"Table {i + 1}", _blocks(t)) for i, t in enumerate(p.tables) if t]
    sheets = [(n, b) for n, b in sheets if b]
    if not sheets:
        lines = [[l.strip()] for l in "".join(p.text).splitlines() if l.strip()]
        b = _blocks(lines, is_table=False)
        sheets = [("Text", b)] if b else []
    return sheets


_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _parse_docx(z: zipfile.ZipFile):
    from .converter import Block, clean_cell, clean_table
    root = ET.fromstring(z.read("word/document.xml"))
    body = root.find(f"{_W}body")
    blocks = []
    for i, el in enumerate(list(body) if body is not None else []):
        if el.tag == f"{_W}p":
            t = clean_cell("".join(x.text or "" for x in el.iter(f"{_W}t")))
            if t is not None:
                blocks.append(Block(i, [[t]], False))
        elif el.tag == f"{_W}tbl":
            rows = [[" ".join(x.text or "" for x in tc.iter(f"{_W}t")) for tc in tr.iter(f"{_W}tc")]
                    for tr in el.iter(f"{_W}tr")]
            rows = clean_table(rows)
            if rows:
                blocks.append(Block(i, rows, True))
    return [("Document", blocks)] if blocks else []


# ------------------------------------------------------------------ main entry
def prepare(src: Path, workdir: Path, depth: int = 0) -> Prepared:
    size = src.stat().st_size
    if size == 0:
        raise _err(f"'{src.name}' is empty (0 bytes). Re-download or re-export it.")
    with open(src, "rb") as fh:
        head = fh.read(1024 * 64)

    # --- PDF (possibly with junk in front: BOM, HTTP headers, HTML error page).
    # Containers with their own signature (ZIP, gzip, Office, images) are checked
    # first: an uncompressed ZIP of PDFs also contains "%PDF-" near the start.
    pos = head.find(b"%PDF-")
    if pos == 0:
        return Prepared("PDF", pdf=src)
    container = head.startswith((b"PK\x03\x04", b"\x1f\x8b", b"\xd0\xcf\x11\xe0")) or _is_image(head)
    if pos > 0 and not container:
        fixed = workdir / f"unwrapped{depth}.pdf"
        fixed.write_bytes(src.read_bytes()[pos:])
        return Prepared("PDF", pdf=fixed, notes=[(
            "FIXED", f"Removed {pos} bytes of non-PDF data in front of the PDF "
                     "(typical of a broken download or e-mail attachment).")])
    if size < 8:
        raise _err(f"'{src.name}' is only {size} bytes, too small to be a PDF. Re-download it.")
    if depth > 3:
        raise _err(f"'{src.name}' is wrapped too many times to unpack.")

    # --- gzip-compressed file
    if head.startswith(b"\x1f\x8b"):
        out = workdir / f"gunzip{depth}"
        try:
            with gzip.open(src, "rb") as g, open(out, "wb") as fh:
                total = 0
                while chunk := g.read(1 << 20):
                    total += len(chunk)
                    if total > MAX_UNPACKED:
                        raise _err(f"'{src.name}' unpacks to more than 1 GB; refusing to continue.")
                    fh.write(chunk)
        except (OSError, EOFError, zlib.error) as exc:
            raise _err(f"'{src.name}' is a damaged .gz archive ({exc}).")
        inner = prepare(out, workdir, depth + 1)
        inner.notes.insert(0, ("FIXED", "File was gzip-compressed; unpacked it automatically."))
        return inner

    # --- ZIP based: Word, Excel, or an archive of PDFs
    if head.startswith(b"PK\x03\x04"):
        return _prepare_zip(src, workdir)

    # --- legacy Office (.doc/.xls/.ppt)
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        raise _err(f"'{src.name}' is an older Microsoft Office file (.doc/.xls), not a PDF. "
                   "Open it in Office and use File → Save As → PDF (or .xlsx), then convert that.")

    # --- images -> PDF (read later with OCR)
    if _is_image(head):
        try:
            return _prepare_image(src, workdir)
        except Exception:
            if not head.startswith(b"BM"):  # "BM" is also how some text files begin
                raise

    # --- text-based formats
    if _looks_binary(head[:8192]):
        raise _err(f"'{src.name}' is not a PDF and not a supported file type "
                   f"(it contains unrecognised binary data). Supported: {SUPPORTED}.")
    if size > MAX_TEXT_BYTES:
        raise _err(f"'{src.name}' is a {size // 1_000_000} MB text file, too large to import.")
    text = _decode_text(src.read_bytes())

    compact = re.sub(r"\s+", "", text)
    if compact.startswith("JVBER"):  # base64 of "%PDF"
        try:
            data = base64.b64decode(compact + "=" * (-len(compact) % 4))
            out = workdir / f"b64_{depth}.pdf"
            out.write_bytes(data)
            inner = prepare(out, workdir, depth + 1)
            inner.notes.insert(0, ("FIXED", "File was a base64-encoded PDF (common in e-mail "
                                            "exports); decoded it automatically."))
            return inner
        except (binascii.Error, ValueError):
            pass
    if text.lstrip().startswith("{\\rtf"):
        raise _err(f"'{src.name}' is a Rich Text (RTF) document. Open it and save as PDF first.")

    low = text[:5000].lower()
    if "<html" in low or "<table" in low or "<!doctype html" in low:
        sheets = _parse_html(text)
        if not sheets:
            raise _err(f"'{src.name}' is a web page with no readable content, not a PDF. "
                       "It may be a failed download; try downloading the PDF again.")
        level = "FIXED" if any(n.startswith("Table") for n, _ in sheets) else "WARNING"
        return Prepared("HTML", sheets=sheets, notes=[(
            level, "File is a web page (HTML), not a PDF. Imported its tables/text instead. "
                   "If you expected a PDF, the download may have failed.")])

    rows = _parse_delimited(text)
    blocks = _blocks(rows)
    if not blocks:
        raise _err(f"'{src.name}' contains no readable text.")
    kind = "CSV/text" if blocks[0].is_table else "text"
    return Prepared(kind, sheets=[("Data", blocks)], notes=[(
        "FIXED", f"File is plain {kind}, not a PDF; imported it directly.")])


def _prepare_image(src: Path, workdir: Path) -> Prepared:
    from PIL import Image, ImageSequence, UnidentifiedImageError
    try:
        with Image.open(src) as im:
            fmt = im.format or "image"
            frames = [f.convert("RGB") for f in ImageSequence.Iterator(im)][:500]
    except (UnidentifiedImageError, OSError, ValueError) as exc:
        raise _err(f"'{src.name}' looks like an image but is damaged ({exc}).")
    out = workdir / "image.pdf"
    frames[0].save(out, "PDF", resolution=300.0, save_all=True, append_images=frames[1:])
    return Prepared("image", pdf=out, notes=[(
        "FIXED", f"File is a {fmt} image ({len(frames)} page(s)), not a PDF; "
                 "converted it to PDF and read it with OCR.")])


def _prepare_zip(src: Path, workdir: Path) -> Prepared:
    try:
        z = zipfile.ZipFile(src)
        names = z.namelist()
        if sum(i.file_size for i in z.infolist()) > MAX_UNPACKED:
            raise _err(f"'{src.name}' unpacks to more than 1 GB; refusing to continue.")
    except zipfile.BadZipFile as exc:
        raise _err(f"'{src.name}' is a damaged ZIP/Office file ({exc}).")
    with z:
        if "word/document.xml" in names:
            try:
                sheets = _parse_docx(z)
            except (KeyError, ET.ParseError, zipfile.BadZipFile) as exc:
                raise _err(f"'{src.name}' is a damaged Word document ({exc}).")
            if not sheets:
                raise _err(f"'{src.name}' is a Word document with no text.")
            return Prepared("Word", sheets=sheets, notes=[(
                "FIXED", "File is a Word document, not a PDF; imported its tables and text.")])
        if "xl/workbook.xml" in names:
            from openpyxl import load_workbook
            named = workdir / "workbook.xlsx"   # openpyxl insists on an .xlsx name
            named.write_bytes(src.read_bytes())
            try:
                load_workbook(named, read_only=True).close()
            except Exception as exc:  # noqa: BLE001
                raise _err(f"'{src.name}' is a damaged Excel file ({exc}).")
            return Prepared("Excel", xlsx=named, notes=[(
                "FIXED", "File is already an Excel workbook; saved a copy as .xlsx.")])
        pdfs = [n for n in names if n.lower().endswith(".pdf") and not n.startswith("__MACOSX")]
        if not pdfs:
            raise _err(f"'{src.name}' is a ZIP archive with no PDFs inside. Supported: {SUPPORTED}.")
        from pypdf import PdfReader, PdfWriter
        writer, used, skipped = PdfWriter(), [], []
        for n in sorted(pdfs):
            try:
                reader = PdfReader(io.BytesIO(z.read(n)), strict=False)
                if reader.is_encrypted:
                    reader.decrypt("")
                start = len(writer.pages)
                for p in reader.pages:
                    writer.add_page(p)
                used.append(f"{Path(n).name} → pages {start + 1}-{len(writer.pages)}")
            except Exception as exc:  # noqa: BLE001
                skipped.append(f"{Path(n).name} ({exc})")
    if not used:
        raise _err(f"None of the PDFs inside '{src.name}' could be read: {'; '.join(skipped)}")
    out = workdir / "zip_merged.pdf"
    with open(out, "wb") as fh:
        writer.write(fh)
    notes = [("FIXED", f"File is a ZIP archive; converted the {len(used)} PDF(s) inside: "
                       + "; ".join(used))]
    if skipped:
        notes.append(("WARNING", "Skipped unreadable PDFs in the archive: " + "; ".join(skipped)))
    return Prepared("ZIP", pdf=out, notes=notes)
