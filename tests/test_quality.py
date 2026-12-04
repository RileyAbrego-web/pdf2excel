"""Green / yellow / red grading: is the transfer trustworthy?"""

import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

from pdf2excel import converter
from pdf2excel.converter import Block, convert
from pdf2excel.quality import (GREEN, RED, YELLOW, TAB, garbage_ratio, grade_page,
                               numbers_in)
from pdf2excel.supervisor import convert_supervised

sys.path.insert(0, str(Path(__file__).parent))
from test_converter import make_image_pdf, make_table_pdf  # noqa: E402

HAS_OCR = converter.find_tesseract() is not None


def tab_colors(path):
    wb = load_workbook(path)
    return {ws.title: (ws.sheet_properties.tabColor.rgb if ws.sheet_properties.tabColor else None)
            for ws in wb}, wb.sheetnames


# ------------------------------------------------------------- unit checks
def test_numbers_compare_by_value_not_formatting():
    assert numbers_in("Total $1,200.50 and (45) and 12%") == numbers_in("1200.5 45 12")


def test_garbage_detection():
    assert garbage_ratio("(cid:12)(cid:7)(cid:44) (cid:3)") > 0.5
    assert garbage_ratio("Perfectly normal text 123") == 0


def test_grade_rules():
    ref = "Item Qty Price\nApples 3 1.20\nPears 1,200 4.50"
    good = [Block(0, [["Item", "Qty", "Price"], ["Apples", "3", "1.20"], ["Pears", "1,200", "4.50"]], True)]
    assert grade_page(1, good, "ruled tables", ref).grade == GREEN
    one_missing = [Block(0, [["Item", "Qty", "Price"], ["Apples", "3", "1.20"], ["Pears", "1,200", ""]], True)]
    q = grade_page(1, one_missing, "ruled tables", ref)
    assert q.grade in (YELLOW, RED) and "4.5" in q.missing_numbers
    half = [Block(0, [["Item"]], False)]
    assert grade_page(1, half, "ruled tables", ref).grade == RED
    assert grade_page(1, good, "OCR", None, ocr_confidence=95).grade == YELLOW
    assert grade_page(1, good, "OCR", None, ocr_confidence=40).grade == RED
    assert grade_page(1, [], "none", "", scanned=True).grade == RED


# ------------------------------------------------------------ whole files
def test_clean_pdf_is_green_with_green_tabs(tmp_path):
    r = convert(make_table_pdf(tmp_path / "t.pdf", 2))
    assert r.grade == GREEN and all(q.coverage >= 0.98 for q in r.page_quality.values())
    colors, order = tab_colors(r.output)
    assert colors["Page 1"].endswith(TAB[GREEN])
    assert order[-1] == "Quality Check"          # green: the data comes first
    assert "GREEN" in r.summary()


def test_dropped_numbers_are_caught_and_page_is_sent_back_through(tmp_path, monkeypatch):
    def lossy(page):  # a reader that silently loses every number
        blocks = converter.strat_ruled_tables(page)
        for b in blocks or []:
            b.rows = [[c if not (isinstance(c, str) and any(ch.isdigit() for ch in c)) else None
                       for c in row] for row in b.rows]
        return blocks
    monkeypatch.setattr(converter, "STRATEGIES",
                        [("ruled tables", lossy)] + converter.STRATEGIES[1:])
    r = convert(make_table_pdf(tmp_path / "t.pdf", 1))
    q = r.page_quality[1]
    assert q.grade == GREEN and q.retried and q.method != "ruled tables"
    assert any("re-checked with other methods" in e.message for e in r.fixes)
    wb = load_workbook(r.output)
    assert 1200 in [c for row in wb["Page 1"].iter_rows(values_only=True) for c in row]


def test_garbled_text_is_red_and_flagged_first(tmp_path, monkeypatch):
    garbled = lambda page: [Block(0, [["(cid:12)(cid:7)(cid:44)", "(cid:3)(cid:9)"]] * 5, True)]
    monkeypatch.setattr(converter, "STRATEGIES", [("ruled tables", garbled)])
    monkeypatch.setattr(converter, "_fast_text_blocks", lambda *a: garbled(None))
    r = convert(make_table_pdf(tmp_path / "t.pdf", 1), ocr=False)
    assert r.grade == RED
    assert any("garbled" in p for p in r.review_points())
    colors, order = tab_colors(r.output)
    assert order[0] == "Quality Check"           # not trusted: the warning comes first
    assert colors["Page 1"].endswith(TAB[RED])
    ws = load_workbook(r.output)["Quality Check"]
    assert ws["A1"].value.startswith("✖  RED")


def test_scanned_page_without_ocr_is_red(tmp_path, monkeypatch):
    monkeypatch.setattr(converter, "find_tesseract", lambda: None)
    r = convert(make_image_pdf(tmp_path / "scan.pdf"))
    assert r.grade == RED
    assert any("Tesseract" in p for p in r.review_points())


@pytest.mark.skipif(not HAS_OCR, reason="Tesseract not installed")
def test_ocr_page_is_yellow_with_confidence(tmp_path):
    from PIL import Image, ImageDraw, ImageFont
    img = Image.new("RGB", (1600, 300), "white")
    try:
        font = ImageFont.truetype("DejaVuSans.ttf", 48)
    except OSError:
        font = ImageFont.load_default(size=48)
    ImageDraw.Draw(img).text((40, 100), "Total due 4520", fill="black", font=font)
    f = tmp_path / "scan.png"; img.save(f)
    r = convert(f)
    assert r.grade == YELLOW
    assert any("confidence" in p for p in r.review_points())


def test_truncated_file_is_yellow_and_says_what_to_check(tmp_path):
    data = make_table_pdf(tmp_path / "t.pdf", 6).read_bytes()
    (tmp_path / "cut.pdf").write_bytes(data[: int(len(data) * 0.7)])
    r = convert(tmp_path / "cut.pdf")
    assert r.grade == YELLOW
    assert any("missing" in p for p in r.review_points())


def test_csv_import_is_green(tmp_path):
    f = tmp_path / "d.csv"; f.write_text("a,b\n1,2\n3,4\n")
    assert convert(f).grade == GREEN


def test_grade_survives_the_worker_process(tmp_path):
    r = convert_supervised(make_table_pdf(tmp_path / "t.pdf", 2))
    assert r.grade == GREEN and len(r.page_quality) == 2


def test_thorough_retry_mode_runs(tmp_path):
    r = convert(make_table_pdf(tmp_path / "t.pdf", 1), thorough=True)
    assert r.grade == GREEN
