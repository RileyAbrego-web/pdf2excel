"""Stability tests: wrong formats, destroyed files, freezes, crashes,
cancelling, closing, interrupted saves and repeated runs."""

import base64
import gzip
import io
import os
import signal
import subprocess
import sys
import threading
import time
import zipfile
import zlib
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from pdf2excel import converter
from pdf2excel.cli import plan_outputs
from pdf2excel.converter import Cancelled, ConversionError, TEMP_PREFIX, convert
from pdf2excel.supervisor import convert_supervised

sys.path.insert(0, str(Path(__file__).parent))
from test_converter import make_columns_pdf, make_table_pdf, sheet_values  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
HAS_OCR = converter.find_tesseract() is not None


def all_text(path):
    wb = load_workbook(path)
    return " ".join(str(c) for ws in wb for r in ws.iter_rows(values_only=True) for c in r if c is not None)


def no_temp_files(folder: Path):
    return not list(folder.glob(TEMP_PREFIX + "*"))


# ---------------------------------------------------------------- wrong formats
def test_csv_renamed_to_pdf(tmp_path):
    f = tmp_path / "data.pdf"
    f.write_text("Name,Qty,Price\nBolt,10,2.50\nNut,250,0.10\n")
    r = convert(f)
    _, sheets = sheet_values(r.output)
    assert ["Bolt", 10, 2.5] in [list(x) for x in sheets["Data"]]


def test_semicolon_csv_cp1252(tmp_path):
    f = tmp_path / "eu.csv"
    f.write_bytes("Artikel;Menge\nKäse;3\nBrötchen;12\n".encode("cp1252"))
    _, sheets = sheet_values(convert(f).output)
    assert ["Käse", 3] in [list(x) for x in sheets["Data"]]


def test_utf16_tsv(tmp_path):
    f = tmp_path / "x.txt"
    f.write_bytes("A\tB\n1\t2\n3\t4\n".encode("utf-16"))
    _, sheets = sheet_values(convert(f).output)
    assert [3, 4] in [list(x) for x in sheets["Data"]]


def test_html_table(tmp_path):
    f = tmp_path / "page.pdf"
    f.write_text("<html><script>x=1</script><table><tr><th>Item</th><th>Cost</th></tr>"
                 "<tr><td>Pen</td><td>$1.50</td></tr></table></html>")
    _, sheets = sheet_values(convert(f).output)
    assert ["Pen", 1.5] in [list(x) for x in sheets["Table 1"]]


def test_html_error_page_explained(tmp_path):
    f = tmp_path / "download.pdf"
    f.write_text("<!DOCTYPE html><html><body><h1>404 Not Found</h1></body></html>")
    r = convert(f)
    assert any("download may have failed" in e.message for e in r.entries)


def test_docx(tmp_path):
    w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    doc = (f'<w:document xmlns:w="{w}"><w:body><w:p><w:r><w:t>Quarterly report</w:t></w:r></w:p>'
           '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Q1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>100</w:t>'
           '</w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>Q2</w:t></w:r></w:p></w:tc><w:tc><w:p>'
           '<w:r><w:t>250</w:t></w:r></w:p></w:tc></w:tr></w:tbl></w:body></w:document>')
    f = tmp_path / "report.docx"
    with zipfile.ZipFile(f, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", doc)
    _, sheets = sheet_values(convert(f).output)
    rows = [list(x) for x in sheets["Document"]]
    assert ["Q2", 250] in rows and rows[0][0] == "Quarterly report"


def test_real_xlsx_renamed_to_pdf_is_copied(tmp_path):
    wb = Workbook(); wb.active.append(["already", "excel"])
    f = tmp_path / "book.pdf"
    wb.save(tmp_path / "b.xlsx"); (tmp_path / "b.xlsx").rename(f)
    r = convert(f)
    assert load_workbook(r.output).active["A1"].value == "already"


def test_xlsx_input_never_overwrites_itself(tmp_path):
    wb = Workbook(); wb.active.append(["x"]); f = tmp_path / "same.xlsx"; wb.save(f)
    r = convert(f)
    assert r.output != f and f.exists()


def test_zip_of_pdfs(tmp_path):
    a, b = make_table_pdf(tmp_path / "a.pdf", 1), make_columns_pdf(tmp_path / "b.pdf")
    z = tmp_path / "bundle.zip"
    with zipfile.ZipFile(z, "w") as zf:
        zf.write(a, "a.pdf"); zf.write(b, "b.pdf"); zf.writestr("readme.txt", "hi")
        zf.writestr("bad.pdf", b"%PDF-broken")
    r = convert(z)
    assert r.pages == 2
    assert any("bad.pdf" in e.message for e in r.problems)


@pytest.mark.parametrize("wrap", ["gzip", "base64", "bom", "http"])
def test_wrapped_pdfs(tmp_path, wrap):
    data = make_table_pdf(tmp_path / "t.pdf", 1).read_bytes()
    wrapped = {"gzip": gzip.compress(data), "base64": base64.encodebytes(data),
               "bom": b"\xef\xbb\xbf" + data,
               "http": b"HTTP/1.1 200 OK\r\nContent-Type: application/pdf\r\n\r\n" + data}[wrap]
    f = tmp_path / "wrapped.pdf"; f.write_bytes(wrapped)
    r = convert(f)
    assert r.tables == 1 and r.fixes


@pytest.mark.parametrize("data,expect", [
    (b"", "empty"), (b"%", "too small"),
    (b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(600), "older Microsoft Office"),
    (os.urandom(4000).replace(b"%PDF", b"xxxx").replace(b"PK", b"xx")
     .replace(b"\x1f\x8b", b"xx").replace(b"BM", b"xx"), "not a supported file type"),
    (b"{\\rtf1 hello}", "Rich Text"),
    (b"PK\x03\x04garbage", "damaged ZIP"),
])
def test_unsupported_formats_refused_clearly(tmp_path, data, expect):
    f = tmp_path / "x.pdf"; f.write_bytes(data)
    with pytest.raises(ConversionError, match=expect):
        convert(f)


@pytest.mark.skipif(not HAS_OCR, reason="Tesseract not installed")
def test_image_renamed_to_pdf_is_ocrd(tmp_path):
    from PIL import Image, ImageDraw, ImageFont
    img = Image.new("RGB", (1400, 300), "white")
    try:
        font = ImageFont.truetype("DejaVuSans.ttf", 48)
    except OSError:
        font = ImageFont.load_default(size=48)
    ImageDraw.Draw(img).text((40, 100), "Invoice total 4520", fill="black", font=font)
    f = tmp_path / "scan.pdf"; img.save(f, "PNG")
    r = convert(f)
    assert "4520" in all_text(r.output)
    assert any("image" in e.message for e in r.fixes)


def test_folder_and_missing_inputs(tmp_path):
    with pytest.raises(ConversionError, match="folder"):
        convert(tmp_path)
    with pytest.raises(ConversionError, match="does not exist"):
        convert(tmp_path / "nope.pdf")


# ------------------------------------------------------------- destroyed PDFs
def test_structure_destroyed_text_salvaged(tmp_path):
    data = make_table_pdf(tmp_path / "t.pdf", 1).read_bytes()
    # wipe every object header, the catalog, xref and trailer: only content streams survive
    for key in (b" obj", b"/Catalog", b"xref", b"trailer", b"/Root", b"/Pages", b"/Page"):
        data = data.replace(key, b"#" * len(key))
    f = tmp_path / "wrecked.pdf"; f.write_bytes(data)
    r = convert(f)
    assert "Apples" in all_text(r.output)
    assert any("rescued" in e.message for e in r.fixes)


def test_pdf_bomb_does_not_freeze(tmp_path):
    z = zlib.compress(b"0 0 m 1 1 l S\n" * 3_000_000, 9)
    pdf = (b"%PDF-1.4\n1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj\n"
           b"2 0 obj<</Type/Pages/Kids[3 0 R]/Count 1>>endobj\n"
           b"3 0 obj<</Type/Page/Parent 2 0 R/MediaBox[0 0 612 792]/Contents 4 0 R>>endobj\n"
           b"4 0 obj<</Length " + str(len(z)).encode() + b"/Filter/FlateDecode>>stream\n" + z +
           b"\nendstream endobj\ntrailer<</Root 1 0 R>>\n%%EOF")
    f = tmp_path / "bomb.pdf"; f.write_bytes(pdf)
    t0 = time.time()
    r = convert(f)
    assert time.time() - t0 < 30
    assert r.methods[1].startswith("fast text")


def test_install_problem_is_not_blamed_on_pdf(tmp_path, monkeypatch):
    def broken(*a, **k):
        raise ImportError("dlopen(_rust.abi3.so): Symbol not found")
    monkeypatch.setattr(converter, "_open_pdf", broken)
    with pytest.raises(ConversionError, match="reinstall"):
        convert(make_table_pdf(tmp_path / "t.pdf", 1))


# ------------------------------------------------ saving: locked, full, folders
def test_output_path_is_a_folder(tmp_path):
    pdf = make_table_pdf(tmp_path / "t.pdf", 1)
    (tmp_path / "t.xlsx").mkdir()
    r = convert(pdf)
    assert r.output.name == "t (1).xlsx"


def test_disk_full_falls_back_to_documents(tmp_path, monkeypatch):
    pdf = make_table_pdf(tmp_path / "t.pdf", 1)
    home = tmp_path / "home"; (home / "Documents").mkdir(parents=True)
    monkeypatch.setattr(converter.Path, "home", classmethod(lambda cls: home))
    real = converter.os.replace

    def full(src, dst):
        if Path(dst).parent == tmp_path:
            raise OSError(28, "No space left on device")
        return real(src, dst)
    monkeypatch.setattr(converter.os, "replace", full)
    r = convert(pdf)
    assert r.output == home / "Documents" / "t.xlsx"
    assert no_temp_files(tmp_path)


def test_interrupted_save_leaves_no_partial_file(tmp_path, monkeypatch):
    pdf = make_table_pdf(tmp_path / "t.pdf", 1)

    def die(src, dst):
        raise KeyboardInterrupt  # like the app being killed mid-save
    monkeypatch.setattr(converter.os, "replace", die)
    with pytest.raises(KeyboardInterrupt):
        convert(pdf)
    assert not (tmp_path / "t.xlsx").exists()
    assert no_temp_files(tmp_path)


def test_stale_temp_files_are_cleaned(tmp_path):
    stale = tmp_path / (TEMP_PREFIX + "old.xlsx"); stale.write_bytes(b"x")
    os.utime(stale, (time.time() - 3600, time.time() - 3600))
    convert(make_table_pdf(tmp_path / "t.pdf", 1))
    assert not stale.exists()


def test_batch_output_names_never_collide(tmp_path):
    (tmp_path / "a").mkdir(); (tmp_path / "b").mkdir()
    files = [tmp_path / "a" / "report.pdf", tmp_path / "b" / "report.pdf", tmp_path / "a" / "Report.PDF"]
    plan = plan_outputs(files, tmp_path / "out")
    # (on Windows report.pdf and Report.PDF are the same file, so the plan has 2 entries)
    assert len({str(p).lower() for p in plan.values()}) == len(plan) >= 2


def test_unicode_and_spaces_in_paths(tmp_path):
    d = tmp_path / "Dossier été 2026 (copie)"; d.mkdir()
    pdf = make_table_pdf(d / "Relevé n°1 — März.pdf", 1)
    r = convert(pdf)
    assert r.output.exists() and r.output.parent == d


# ----------------------------------------------------- supervisor: freeze/crash
@pytest.mark.parametrize("hook", ["PDF2EXCEL_TEST_HANG_PAGE", "PDF2EXCEL_TEST_CRASH_PAGE"])
def test_frozen_or_crashing_page_is_skipped_and_rest_converted(tmp_path, monkeypatch, hook):
    monkeypatch.setenv(hook, "2")
    pdf = make_table_pdf(tmp_path / "t.pdf", 3)
    r = convert_supervised(pdf, page_timeout=4)
    assert r.methods[2].startswith("fast text")
    assert r.methods[1] == r.methods[3] == "ruled tables"
    assert any("Restarted automatically" in e.message for e in r.fixes)
    assert "Apples" in all_text(r.output)
    assert no_temp_files(tmp_path)


def test_supervised_password_and_cancel(tmp_path, monkeypatch):
    from test_converter import encrypt
    enc = encrypt(make_table_pdf(tmp_path / "t.pdf", 1), tmp_path / "e.pdf", "pw")
    r = convert_supervised(enc, password_callback=lambda a: "pw")
    assert r.tables == 1

    monkeypatch.setenv("PDF2EXCEL_TEST_HANG_PAGE", "1")
    ev = threading.Event()
    threading.Timer(2.0, ev.set).start()
    t0 = time.time()
    with pytest.raises(Cancelled):
        convert_supervised(make_table_pdf(tmp_path / "c.pdf", 1), cancel=ev)
    assert time.time() - t0 < 10
    assert not (tmp_path / "c.xlsx").exists() and no_temp_files(tmp_path)


@pytest.mark.skipif(os.name == "nt", reason="SIGINT delivery differs on Windows")
def test_cli_ctrl_c_stops_cleanly(tmp_path):
    pdf = make_table_pdf(tmp_path / "t.pdf", 1)
    env = dict(os.environ, PDF2EXCEL_TEST_HANG_PAGE="1", PYTHONPATH=str(ROOT))
    p = subprocess.Popen([sys.executable, "-m", "pdf2excel.cli", str(pdf)], env=env,
                         stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
    time.sleep(4)
    p.send_signal(signal.SIGINT)
    _, err = p.communicate(timeout=20)
    assert p.returncode == 130 and "Nothing was saved" in err
    assert not (tmp_path / "t.xlsx").exists() and no_temp_files(tmp_path)


@pytest.mark.skipif(os.name == "nt", reason="uses POSIX process tools")
def test_force_killed_app_leaves_no_worker_behind(tmp_path):
    pdf = make_table_pdf(tmp_path / "t.pdf", 1)
    env = dict(os.environ, PDF2EXCEL_TEST_HANG_PAGE="1", PYTHONPATH=str(ROOT))
    p = subprocess.Popen([sys.executable, "-m", "pdf2excel.cli", str(pdf)], env=env,
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    time.sleep(4)
    kids = subprocess.run(["pgrep", "-P", str(p.pid)], capture_output=True, text=True).stdout.split()
    assert kids, "worker process should be running"
    p.kill(); p.wait()
    time.sleep(4)
    def running(pid):  # exists and is not a zombie
        stat = subprocess.run(["ps", "-o", "stat=", "-p", pid], capture_output=True, text=True).stdout
        return bool(stat.strip()) and not stat.strip().startswith("Z")
    alive = [k for k in kids if running(k)]
    assert not alive, f"orphaned workers still running: {alive}"
    assert not (tmp_path / "t.xlsx").exists()


# ------------------------------------------------------------ repeated runs
def test_repeated_conversions_stay_stable(tmp_path):
    pdf = make_table_pdf(tmp_path / "t.pdf", 2)

    def rss():
        try:
            for line in open("/proc/self/status"):
                if line.startswith("VmRSS"):
                    return int(line.split()[1]) // 1024
        except OSError:
            return 0
    for _ in range(5):
        convert(pdf)  # warm-up
    before = rss()
    outputs = set()
    for i in range(40):
        r = convert(pdf, tmp_path / f"o{i % 3}.xlsx")
        outputs.add(len(all_text(r.output)))
    assert len(outputs) == 1                      # identical result every time
    assert rss() - before < 60                     # MB; no runaway memory growth


def test_parallel_conversions_of_same_file(tmp_path):
    pdf = make_table_pdf(tmp_path / "t.pdf", 2)
    errors, results = [], []

    def work(i):
        try:
            results.append(convert(pdf, tmp_path / f"p{i}.xlsx"))
        except Exception as exc:  # noqa: BLE001
            errors.append(exc)
    threads = [threading.Thread(target=work, args=(i,)) for i in range(8)]
    [t.start() for t in threads]; [t.join() for t in threads]
    assert not errors and len(results) == 8
    assert len({r.grade for r in results}) == 1   # same verdict every time


def test_worker_that_cannot_start_falls_back_to_direct_conversion(tmp_path, monkeypatch):
    import multiprocessing
    from pdf2excel import supervisor
    real = multiprocessing.get_context("spawn")

    class BrokenCtx:
        Pipe = staticmethod(real.Pipe)

        @staticmethod
        def Process(target, args, daemon):  # worker dies before it can say hello
            return real.Process(target=os._exit, args=(1,), daemon=daemon)
    monkeypatch.setattr(supervisor.mp, "get_context", lambda kind: BrokenCtx)
    r = convert_supervised(make_table_pdf(tmp_path / "t.pdf", 1))
    assert r.tables == 1
    assert any("converted directly" in e.message for e in r.fixes)
