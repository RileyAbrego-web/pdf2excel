"""Last-resort text recovery for PDFs too damaged for normal extraction.

Tried in order, first one that yields text wins:
  1. PDFium (Chrome's PDF engine, very tolerant of broken files)
  2. pypdf in non-strict mode, page by page
  3. raw scan: inflate every content stream found in the bytes and pull out
     the text-showing operators (Tj / TJ / ' / "), ignoring the document
     structure entirely
"""

from __future__ import annotations

import functools
import logging
import re
import threading
import zlib
from pathlib import Path
from typing import List, Optional, Tuple

log = logging.getLogger("pdf2excel")

MAX_STREAM = 50_000_000
MAX_STREAMS = 5000

# PDFium is not thread-safe: two threads inside it at once can crash the process.
PDFIUM_LOCK = threading.RLock()


def pdfium_locked(fn):
    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        with PDFIUM_LOCK:
            return fn(*args, **kwargs)
    return wrapper


@pdfium_locked
def pdfium_page_text(path: Path, index: int, password: str = "") -> str:
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(str(path), password=password or None)
    try:
        page = doc[index]
        tp = page.get_textpage()
        try:
            return tp.get_text_bounded() or ""
        finally:
            tp.close()
            page.close()
    finally:
        doc.close()


@pdfium_locked
def _pdfium_all(path: Path, password: str) -> List[str]:
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(str(path), password=password or None)
    out = []
    try:
        for i in range(min(len(doc), 10000)):
            try:
                page = doc[i]
                tp = page.get_textpage()
                out.append(tp.get_text_bounded() or "")
                tp.close()
                page.close()
            except Exception:  # noqa: BLE001
                out.append("")
    finally:
        doc.close()
    return out


def _pypdf_all(path: Path, password: str) -> List[str]:
    from pypdf import PdfReader
    r = PdfReader(str(path), strict=False)
    if r.is_encrypted:
        r.decrypt(password or "")
    out = []
    for i in range(min(len(r.pages), 10000)):
        try:
            out.append(r.pages[i].extract_text() or "")
        except Exception:  # noqa: BLE001
            out.append("")
    return out


_STREAM = re.compile(rb"stream\r?\n")
_ESC = {b"n": b"\n", b"r": b"\r", b"t": b"\t", b"b": b"\b", b"f": b"\f",
        b"(": b"(", b")": b")", b"\\": b"\\"}


def _pdf_string(s: bytes) -> str:
    out, i = bytearray(), 0
    while i < len(s):
        c = s[i:i + 1]
        if c == b"\\" and i + 1 < len(s):
            n = s[i + 1:i + 2]
            if n in _ESC:
                out += _ESC[n]; i += 2; continue
            m = re.match(rb"[0-7]{1,3}", s[i + 1:i + 4])
            if m:
                out.append(int(m.group(), 8) & 0xFF); i += 1 + len(m.group()); continue
            i += 1; continue
        out += c; i += 1
    return out.decode("cp1252", errors="replace")


_TEXT_OPS = re.compile(
    rb"\((?P<s>(?:\\.|[^\\)])*)\)\s*(?:Tj|'|\")"           # (text) Tj
    rb"|\[(?P<arr>[^\]]*)\]\s*TJ"                           # [(a) -20 (b)] TJ
    rb"|(?P<nl>T\*|Td|TD|ET)\b", re.S)


def _text_from_content(content: bytes) -> str:
    parts: List[str] = []
    for m in _TEXT_OPS.finditer(content):
        if m.group("s") is not None:
            parts.append(_pdf_string(m.group("s")))
        elif m.group("arr") is not None:
            for sub in re.finditer(rb"\(((?:\\.|[^\\)])*)\)|(-?\d+(?:\.\d+)?)", m.group("arr")):
                if sub.group(1) is not None:
                    parts.append(_pdf_string(sub.group(1)))
                elif float(sub.group(2)) < -200:   # big kerning gap = word/column space
                    parts.append("  ")
        elif parts and not parts[-1].endswith("\n"):
            parts.append("\n" if m.group("nl") in (b"ET", b"T*") else "  ")
    return "".join(parts)


def _inflate(raw: bytes) -> bytes:
    try:
        return zlib.decompressobj().decompress(raw, MAX_STREAM)
    except zlib.error:
        return b""


def _decode_stream(raw: bytes) -> bytes:
    """Undo the common filter chains without knowing the stream dictionary:
    Flate, ASCII85 -> Flate, ASCIIHex -> Flate, or none."""
    import base64
    import binascii

    out = _inflate(raw)
    if b"BT" in out:
        return out
    s = raw.strip()
    end = s.find(b"~>")
    if end != -1:
        try:
            a85 = base64.a85decode(s[: end + 2], adobe=False, ignorechars=b" \t\r\n~>")
            return _inflate(a85) or a85
        except (ValueError, binascii.Error):
            pass
    end = s.find(b">")
    if end != -1 and re.fullmatch(rb"[0-9A-Fa-f\s]+", s[:end] or b"x"):
        try:
            hx = binascii.unhexlify(re.sub(rb"\s", b"", s[:end]).ljust(2, b"0"))
            return _inflate(hx) or hx
        except binascii.Error:
            pass
    return raw  # maybe stored uncompressed


def _raw_scan(path: Path, password: str) -> List[str]:
    data = path.read_bytes()
    pages: List[str] = []
    for n, m in enumerate(_STREAM.finditer(data)):
        if n >= MAX_STREAMS:
            break
        start = m.end()
        end = data.find(b"endstream", start)
        raw = data[start: end if end != -1 else len(data)]
        content = _decode_stream(raw)
        if b"BT" not in content:
            continue
        text = _text_from_content(content)
        printable = sum(ch.isprintable() or ch in "\n\t" for ch in text)
        if text.strip() and printable > 0.9 * len(text):
            pages.append(text)
    return pages


def salvage_pages(path: Path, password: str = "") -> Tuple[List[str], Optional[str]]:
    for name, fn in (("PDFium engine", _pdfium_all), ("pypdf (lenient mode)", _pypdf_all),
                     ("raw content scan", _raw_scan)):
        try:
            pages = fn(path, password)
        except Exception as exc:  # noqa: BLE001
            log.debug("salvage via %s failed: %s", name, exc)
            continue
        if any(p.strip() for p in pages):
            return pages, name
    return [], None
