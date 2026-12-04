"""Grades how far each converted page can be trusted.

The check is independent of how the page was extracted: the page is
re-read with a *second* PDF engine (PDFium) and the text and every number
on it are compared with what actually ended up in the Excel cells.

  GREEN  - "Good": everything matched. Safe to use.
  YELLOW - "Review": probably right, but something deserves a human look
           (a few numbers unmatched, columns guessed, text read from an
           image, the file had to be repaired...). The reasons say what.
  RED    - "Don't trust": content is missing or garbled. The converter
           automatically retries red pages with other methods; if a page
           stays red, the file should be re-run (Try again) or checked
           against the original.
"""

from __future__ import annotations

import re
import unicodedata
from collections import Counter
from dataclasses import dataclass, field
from decimal import Decimal, InvalidOperation
from typing import Iterable, List, Optional

GREEN, YELLOW, RED = "green", "yellow", "red"
RANK = {GREEN: 0, YELLOW: 1, RED: 2}
LABEL = {GREEN: "Good", YELLOW: "Review", RED: "Don't trust"}
MEANING = {
    GREEN: "Verified: text and numbers match the PDF.",
    YELLOW: "Probably right; a person should check the points listed.",
    RED: "Content is missing or garbled. Do not use without checking; try again.",
}
FILL = {GREEN: "C6EFCE", YELLOW: "FFEB9C", RED: "FFC7CE"}     # Excel's own good/neutral/bad
TAB = {GREEN: "2E9E4F", YELLOW: "E0A800", RED: "D13438"}

# Methods that involve guessing, so can never be better than "review"
UNCERTAIN_METHODS = ("fast text", "PDFium text", "salvaged")


@dataclass
class PageQuality:
    page: int
    grade: str = GREEN
    reasons: List[str] = field(default_factory=list)
    structure: int = 0                     # rows that were split into several columns
    coverage: Optional[float] = None       # share of the PDF's text found in Excel
    missing_numbers: List[str] = field(default_factory=list)
    method: str = ""
    retried: bool = False

    def worse(self, grade: str, reason: str) -> None:
        if RANK[grade] > RANK[self.grade]:
            self.grade = grade
        if reason and reason not in self.reasons:
            self.reasons.append(reason)

    @property
    def score(self) -> tuple:  # for picking the best of several attempts
        cov = round(self.coverage, 2) if self.coverage is not None else 0.0
        return (-RANK[self.grade], cov, -len(self.missing_numbers), self.structure)


def worst(grades: Iterable[str]) -> str:
    g = GREEN
    for x in grades:
        if RANK[x] > RANK[g]:
            g = x
    return g


# ----------------------------------------------------------------- helpers
_NUM = re.compile(r"(?<![\w.])\(?-?[$€£¥]?\d[\d,]*(?:\.\d+)?%?\)?(?![\w])")


def _canon_number(tok: str) -> Optional[str]:
    t = tok.strip("()$€£¥%").replace(",", "").lstrip("-")
    if not t or not re.fullmatch(r"\d+(?:\.\d+)?", t):
        return None
    try:
        d = Decimal(t).normalize()
    except InvalidOperation:
        return None
    return format(d, "f")


def numbers_in(text: str) -> Counter:
    c = Counter()
    for m in _NUM.finditer(text):
        n = _canon_number(m.group())
        if n is not None:
            c[n] += 1
    return c


def _chars(text: str) -> Counter:
    text = unicodedata.normalize("NFKC", text).casefold()
    return Counter(ch for ch in text if ch.isalnum())


def garbage_ratio(text: str) -> float:
    """Share of the text that is undecodable font output ((cid:12), �, private-use)."""
    if not text:
        return 0.0
    bad = len(re.findall(r"\(cid:\d+\)", text)) * 6
    bad += sum(1 for ch in text if ch == "�" or 0xE000 <= ord(ch) <= 0xF8FF)
    return min(1.0, bad / max(1, len(text)))


def blocks_text(blocks) -> str:
    parts = []
    for b in blocks or []:
        for row in b.rows:
            parts.append(" ".join(str(c) for c in row if c is not None))
    return "\n".join(parts)


def looks_tabular(text: str) -> bool:
    """At least 3 lines carrying 2+ numbers each: the page holds a table."""
    return sum(1 for line in text.splitlines() if sum(numbers_in(line).values()) >= 2) >= 3


def ragged_tables(blocks) -> bool:
    """True when a table's rows disagree about how many columns are filled,
    a sign that columns were guessed and may be shifted."""
    for b in blocks or []:
        if not b.is_table or len(b.rows) < 4:
            continue
        filled = [sum(c is not None for c in r) for r in b.rows]
        common = max(set(filled), key=filled.count)
        if filled.count(common) < 0.6 * len(filled):
            return True
    return False


# ----------------------------------------------------------------- grading
def grade_page(pno: int, blocks, method: str, reference: Optional[str],
               ocr_confidence: Optional[float] = None, scanned: bool = False) -> PageQuality:
    q = PageQuality(page=pno, method=method)
    out_text = blocks_text(blocks)
    q.structure = sum(1 for b in blocks or [] for r in b.rows if sum(c is not None for c in r) > 1)

    if garbage_ratio(out_text) > 0.05:
        q.worse(RED, "Text came out garbled (the PDF uses a font the reader can't decode).")

    if ocr_confidence is not None:
        if ocr_confidence >= 90:
            q.worse(YELLOW, f"Read from an image with OCR ({ocr_confidence:.0f}% confidence): "
                            "spot-check the numbers.")
        elif ocr_confidence >= 70:
            q.worse(YELLOW, f"Read from an image with OCR at only {ocr_confidence:.0f}% "
                            "confidence: check the numbers carefully.")
        else:
            q.worse(RED, f"OCR confidence is very low ({ocr_confidence:.0f}%): the image is "
                         "probably blurry or skewed.")
        if not out_text.strip():
            q.worse(RED, "No text could be read from this scanned page.")
        return q

    if any(method.startswith(m) for m in UNCERTAIN_METHODS):
        q.worse(YELLOW, "Read in a simplified mode, so table layout may be lost.")

    ref = reference or ""
    if not ref.strip():
        if scanned:
            q.worse(RED, "This page is a scanned image and no text was read. "
                         "Install Tesseract OCR, then try again.")
        elif out_text.strip():
            q.worse(YELLOW, "Couldn't double-check this page (the second reader saw no text).")
        return q

    ref_chars, out_chars = _chars(ref), _chars(out_text)
    total = sum(ref_chars.values())
    found = sum((ref_chars & out_chars).values())
    q.coverage = found / total if total else 1.0
    if q.coverage < 0.90:
        q.worse(RED, f"Only {q.coverage:.0%} of the page's text reached Excel.")
    elif q.coverage < 0.98:
        q.worse(YELLOW, f"{q.coverage:.0%} of the page's text reached Excel; some may be missing.")

    ref_nums, out_nums = numbers_in(ref), numbers_in(out_text)
    missing = ref_nums - out_nums
    n_missing, n_total = sum(missing.values()), sum(ref_nums.values())
    if n_missing:
        q.missing_numbers = sorted(missing.elements(), key=lambda s: (len(s), s))[:12]
        shown = ", ".join(q.missing_numbers[:6]) + (" …" if n_missing > 6 else "")
        if n_missing > max(2, 0.02 * n_total):
            q.worse(RED, f"{n_missing} of {n_total} numbers were not found in Excel: {shown}")
        else:
            q.worse(YELLOW, f"{n_missing} number(s) not found in Excel: {shown}")

    if q.structure == 0 and looks_tabular(ref):
        q.worse(YELLOW, "The page looks like a table but came out as single-column lines; "
                        "columns may need splitting (Data → Text to Columns).")
    if ragged_tables(blocks):
        q.worse(YELLOW, "Columns were inferred from spacing and may be shifted in places.")
    return q
