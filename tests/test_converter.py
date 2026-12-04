import io
import threading
from pathlib import Path

import pytest
from openpyxl import load_workbook
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.pdfgen import canvas

from pdf2excel import converter
from pdf2excel.converter import ConversionError, PasswordRequired, convert, to_number, clean_cell


DATA = [["Item", "Qty", "Price", "Total"],
        ["Apples", "3", "$1.20", "$3.60"],
        ["Pears", "1,200", "(4.50)", "45%"],
        ["=SUM(A1)", "007", "12", "x"]]


def make_table_pdf(path: Path, pages: int = 2):
    doc = SimpleDocTemplate(str(path), pagesize=letter)
    story = []
    for p in range(pages):
        story.append(Paragraph(f"Invoice report page {p + 1}", getSampleStyleSheet()["Title"]))
        t = Table(DATA)
        t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))
        story += [t, Spacer(1, 20), Paragraph("Footer note text", getSampleStyleSheet()["Normal"])]
        if p < pages - 1:
            from reportlab.platypus import PageBreak
            story.append(PageBreak())
    doc.build(story)
    return path


def make_columns_pdf(path: Path):
    c = canvas.Canvas(str(path), pagesize=letter)
    y = 700
    for row in [["Name", "City", "Score"], ["Ann", "Austin", "91"], ["Bob", "Boston", "78"],
                ["Cat", "Chicago", "88"], ["Dan", "Denver", "67"]]:
        for x, val in zip((72, 250, 430), row):
            c.drawString(x, y, val)
        y -= 18
    c.save()
    return path


def make_image_pdf(path: Path):
    from PIL import Image
    img = Image.new("RGB", (200, 100), "white")
    buf = io.BytesIO(); img.save(buf, "PNG"); buf.seek(0)
    from reportlab.lib.utils import ImageReader
    c = canvas.Canvas(str(path), pagesize=letter)
    c.drawImage(ImageReader(buf), 100, 500, 200, 100)
    c.save()
    return path


def encrypt(src: Path, dst: Path, user_pw: str):
    from pypdf import PdfReader, PdfWriter
    w = PdfWriter(clone_from=PdfReader(str(src)))
    w.encrypt(user_password=user_pw, owner_password="owner", algorithm="AES-128")
    with open(dst, "wb") as fh:
        w.write(fh)
    return dst


def sheet_values(path):
    wb = load_workbook(path)
    return wb, {ws.title: [[c for c in r] for r in ws.iter_rows(values_only=True)] for ws in wb}


def test_number_parsing():
    assert to_number("1,200") == 1200
    assert to_number("$1.20") == 1.2
    assert to_number("(4.50)") == -4.5
    assert to_number("45%") == 0.45
    assert to_number("007") is None  # IDs stay text
    assert to_number("12345678901234567") is None
    assert to_number("abc") is None
    assert clean_cell("a\x00b\x07c") == "abc"


def test_ruled_tables(tmp_path):
    pdf = make_table_pdf(tmp_path / "t.pdf")
    report = convert(pdf)
    assert report.output == tmp_path / "t.xlsx"
    assert report.tables == 2
    wb, sheets = sheet_values(report.output)
    assert list(sheets) == ["Page 1", "Page 2", "Conversion Log"]
    rows = sheets["Page 1"]
    flat = [c for r in rows for c in r if c is not None]
    assert "Invoice report page 1" in flat[0]
    assert ["Item", "Qty", "Price", "Total"] in [list(r[:4]) for r in rows]
    assert ["Pears", 1200, -4.5, 0.45] in [list(r[:4]) for r in rows]
    assert "Footer note text" in flat
    # PDF text must never become a formula, leading-zero IDs stay text
    ws = wb["Page 1"]
    cells = {c.value: c for row in ws.iter_rows() for c in row if c.value is not None}
    assert cells["=SUM(A1)"].data_type == "s"
    assert "007" in cells


def test_borderless_columns_split(tmp_path):
    report = convert(make_columns_pdf(tmp_path / "c.pdf"))
    _, sheets = sheet_values(report.output)
    rows = [[c for c in r if c is not None] for r in sheets["Page 1"]]
    assert ["Ann", "Austin", 91] in rows


def test_single_sheet_mode(tmp_path):
    report = convert(make_table_pdf(tmp_path / "t.pdf", pages=3), single_sheet=True)
    _, sheets = sheet_values(report.output)
    assert list(sheets) == ["All Pages", "Conversion Log"]
    markers = [r[0] for r in sheets["All Pages"] if r[0] and str(r[0]).startswith("— Page")]
    assert len(markers) == 3


def test_encrypted_empty_user_password_opens_silently(tmp_path):
    src = make_table_pdf(tmp_path / "t.pdf", 1)
    enc = encrypt(src, tmp_path / "enc.pdf", "")
    report = convert(enc)
    assert report.tables == 1


def test_encrypted_password_prompt_and_retry(tmp_path):
    src = make_table_pdf(tmp_path / "t.pdf", 1)
    enc = encrypt(src, tmp_path / "enc.pdf", "s3cret")
    asked = []

    def cb(attempt):
        asked.append(attempt)
        return "wrong" if attempt == 1 else "s3cret"

    report = convert(enc, password_callback=cb)
    assert asked == [1, 2]
    assert report.tables == 1
    assert any("Unlocked" in e.message for e in report.fixes)


def test_encrypted_without_password_gives_clear_error(tmp_path):
    enc = encrypt(make_table_pdf(tmp_path / "t.pdf", 1), tmp_path / "enc.pdf", "pw")
    with pytest.raises(PasswordRequired, match="password-protected"):
        convert(enc)


def test_broken_xref_is_repaired(tmp_path):
    src = make_table_pdf(tmp_path / "t.pdf", 1)
    data = src.read_bytes()
    i = data.rfind(b"startxref")
    broken = tmp_path / "broken.pdf"
    broken.write_bytes(data[:i] + b"startxref\n999999\n%%EOF\n")
    report = convert(broken)
    assert report.tables == 1


def test_junk_prefix_and_truncated_tail(tmp_path):
    src = make_table_pdf(tmp_path / "t.pdf", 1)
    data = src.read_bytes()
    junk = tmp_path / "junk.pdf"
    junk.write_bytes(b"HTTP/1.1 200 OK\r\nContent-Type: application/pdf\r\n\r\n" + data[:-40])
    report = convert(junk)
    assert report.pages == 1
    assert report.output.exists()


def test_text_file_named_pdf_is_imported(tmp_path):
    f = tmp_path / "fake.pdf"
    f.write_text("hello, I am a text file")
    report = convert(f)
    assert any("not a PDF" in e.message for e in report.fixes)
    _, sheets = sheet_values(report.output)
    assert sheets["Data"][0][0] == "hello, I am a text file"


def test_missing_and_empty(tmp_path):
    with pytest.raises(ConversionError, match="does not exist"):
        convert(tmp_path / "nope.pdf")
    (tmp_path / "empty.pdf").write_bytes(b"")
    with pytest.raises(ConversionError, match="empty"):
        convert(tmp_path / "empty.pdf")


def test_unrecoverable_garbage(tmp_path):
    f = tmp_path / "garbage.pdf"
    f.write_bytes(b"%PDF-1.4\n" + bytes(range(256)) * 50)
    with pytest.raises(ConversionError, match="damaged"):
        convert(f)


def test_scanned_page_without_ocr_reports_warning(tmp_path, monkeypatch):
    monkeypatch.setattr(converter, "find_tesseract", lambda: None)
    report = convert(make_image_pdf(tmp_path / "scan.pdf"))
    assert any("Tesseract" in e.message for e in report.problems)
    _, sheets = sheet_values(report.output)
    assert sheets["Page 1"][0][0].startswith("(no extractable")


def test_locked_output_saves_alternate(tmp_path, monkeypatch):
    pdf = make_table_pdf(tmp_path / "t.pdf", 1)
    target = tmp_path / "t.xlsx"
    real_replace = converter.os.replace

    def fake_replace(src, dst):
        if Path(dst) == target:
            raise PermissionError("file is open in Excel")
        return real_replace(src, dst)

    monkeypatch.setattr(converter.os, "replace", fake_replace)
    report = convert(pdf)
    assert report.output == tmp_path / "t (1).xlsx"
    assert any("open in another program" in e.message for e in report.fixes)


def test_failing_strategy_falls_back(tmp_path, monkeypatch):
    def boom(page):
        raise RuntimeError("simulated parser crash")
    monkeypatch.setattr(converter, "STRATEGIES",
                        [("ruled tables", boom)] + converter.STRATEGIES[1:])
    report = convert(make_table_pdf(tmp_path / "t.pdf", 1))
    assert report.methods[1] != "ruled tables"
    assert any("simulated parser crash" in e.message for e in report.fixes)


def test_unexpected_crash_retries_in_safe_mode(tmp_path, monkeypatch):
    calls = {"n": 0}
    real = converter._write_log_sheet

    def flaky(writer, report):
        calls["n"] += 1
        if calls["n"] == 1:
            raise KeyError("internal bug")
        return real(writer, report)

    monkeypatch.setattr(converter, "_write_log_sheet", flaky)
    report = convert(make_table_pdf(tmp_path / "t.pdf", 1))
    assert report.output.exists()
    assert any("safe mode" in e.message for e in report.fixes)


def test_cancel(tmp_path):
    ev = threading.Event(); ev.set()
    with pytest.raises(converter.Cancelled):
        convert(make_table_pdf(tmp_path / "t.pdf", 1), cancel=ev)


def test_sheet_name_sanitising():
    from openpyxl import Workbook
    w = converter.SheetWriter(Workbook(), converter.Report(Path("x")))
    names = [w.unique_name("a/b:c*?[d]" + "x" * 40) for _ in range(3)]
    assert len(set(names)) == 3 and all(len(n) <= 31 for n in names)
    assert not any(ch in n for n in names for ch in "/:*?[]")


def test_cli(tmp_path, capsys):
    from pdf2excel.cli import main
    make_table_pdf(tmp_path / "a.pdf", 1)
    make_columns_pdf(tmp_path / "b.pdf")
    (tmp_path / "bad.pdf").write_text("nope")
    out = tmp_path / "out"
    rc = main([str(tmp_path), "-o", str(out)])
    assert rc == 1  # bad.pdf fails, others succeed
    assert (out / "a.xlsx").exists() and (out / "b.xlsx").exists()


@pytest.mark.skipif(converter.find_tesseract() is None, reason="Tesseract not installed")
def test_ocr_scanned_table(tmp_path):
    from PIL import Image, ImageDraw, ImageFont
    from reportlab.lib.utils import ImageReader
    img = Image.new("RGB", (1700, 500), "white")
    draw = ImageDraw.Draw(img)
    try:
        font = ImageFont.truetype("DejaVuSans.ttf", 48)
    except OSError:
        font = ImageFont.load_default(size=48)
    for i, row in enumerate([["Region", "Sales", "Growth"], ["North", "1200", "15%"],
                             ["South", "980", "8%"]]):
        for x, val in zip((60, 700, 1300), row):
            draw.text((x, 60 + i * 120), val, fill="black", font=font)
    buf = io.BytesIO(); img.save(buf, "PNG"); buf.seek(0)
    pdf = tmp_path / "scan.pdf"
    c = canvas.Canvas(str(pdf), pagesize=letter)
    c.drawImage(ImageReader(buf), 20, 500, 570, 168)
    c.save()
    report = convert(pdf)
    assert report.methods[1] == "OCR"
    _, sheets = sheet_values(report.output)
    rows = [[c for c in r if c is not None] for r in sheets["Page 1"]]
    assert ["North", 1200, 0.15] in rows
