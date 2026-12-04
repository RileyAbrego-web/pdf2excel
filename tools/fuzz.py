"""Stress / fuzz harness for the converter.

Builds a corpus of valid PDFs, derives hundreds of corrupted variants and
wrong-format files, then converts each one in its own process with a time
limit. Every file must end in exactly one of:

    OK      - a valid .xlsx was written (it is re-opened to prove it)
    REFUSED - a clean, user-readable ConversionError
and never in:
    CRASH   - any other exception / traceback
    HANG    - exceeded the time limit
    CORRUPT - an .xlsx was written but cannot be opened

    python tools/fuzz.py --count 400 --seed 1 --jobs 8
"""

from __future__ import annotations

import argparse
import io
import json
import os
import random
import subprocess
import sys
import tempfile
import time
import zipfile
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

RUNNER = r"""
import multiprocessing; multiprocessing.freeze_support()
import json, sys, traceback
sys.path.insert(0, sys.argv[1])
from pathlib import Path
from pdf2excel.converter import ConversionError
from pdf2excel.supervisor import convert_supervised
src, out = Path(sys.argv[2]), Path(sys.argv[3])
try:
    r = convert_supervised(src, out, password_callback=lambda a: None, page_timeout=30, open_timeout=60)
    from openpyxl import load_workbook
    try:
        wb = load_workbook(r.output, read_only=True)
        sheets = len(wb.sheetnames); wb.close()
    except Exception as e:
        print(json.dumps({"result": "CORRUPT", "detail": repr(e)})); sys.exit(0)
    print(json.dumps({"result": "OK", "detail": f"{r.pages}p {r.tables}t {len(r.fixes)} fixes {sheets} sheets"}))
except ConversionError as e:
    print(json.dumps({"result": "REFUSED", "detail": str(e)[:200]}))
except BaseException as e:
    print(json.dumps({"result": "CRASH", "detail": traceback.format_exc()[-1500:]}))
"""


# ---------------------------------------------------------------- corpus
def build_corpus(d: Path) -> list:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import letter, landscape, A3
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle, Paragraph,
                                    PageBreak, Spacer)
    from reportlab.pdfgen import canvas

    out = []
    ss = getSampleStyleSheet()

    def tablepdf(name, rows, pages=1, grid=True, size=letter):
        p = d / name
        doc = SimpleDocTemplate(str(p), pagesize=size)
        story = []
        for i in range(pages):
            t = Table(rows, repeatRows=1)
            if grid:
                t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))
            story += [Paragraph(f"Report section {i+1}", ss["Heading2"]), t, Spacer(1, 12)]
            if i < pages - 1:
                story.append(PageBreak())
        doc.build(story)
        out.append(p)

    rnd = random.Random(7)
    money = lambda: f"${rnd.randint(0, 99999):,}.{rnd.randint(0, 99):02d}"
    rows = [["ID", "Name", "Amount", "Pct", "Date"]] + [
        [f"{i:05d}", f"Item {i}", money(), f"{rnd.randint(0, 100)}%", f"2026-0{1 + i % 9}-1{i % 9}"]
        for i in range(40)]
    tablepdf("ruled.pdf", rows, pages=3)
    tablepdf("unruled.pdf", rows, pages=2, grid=False)
    tablepdf("wide.pdf", [[f"C{c}" for c in range(14)]] + [[str(r * c) for c in range(14)]
                                                         for r in range(20)], size=landscape(A3))
    tablepdf("long.pdf", rows * 12, pages=1)

    # Unicode / tricky text (built-in fonts can't do CJK; use a TTF if available)
    p = d / "unicode.pdf"
    c = canvas.Canvas(str(p))
    try:
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        for cand in ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
                     "C:/Windows/Fonts/arial.ttf", "/Library/Fonts/Arial Unicode.ttf"):
            if os.path.exists(cand):
                pdfmetrics.registerFont(TTFont("U", cand)); c.setFont("U", 11); break
    except Exception:
        pass
    y = 760
    for line in ["Café  Naïve  Ünïcödé", "Ελληνικά   Русский   עברית", "=cmd|' /C calc'!A0",
                 "+1+1   -2   @SUM(A1)", "Tab\there", "\u200bzero-width", "😀 emoji"] * 3:
        c.drawString(50, y, line); y -= 18
    c.showPage()
    c.showPage()  # blank page
    c.setPageRotation(90); c.drawString(100, 500, "Rotated page   value   42"); c.showPage()
    c.save(); out.append(p)

    # Scanned image page
    from PIL import Image, ImageDraw
    from reportlab.lib.utils import ImageReader
    img = Image.new("RGB", (900, 300), "white")
    ImageDraw.Draw(img).text((40, 40), "Scanned  Total  123", fill="black")
    b = io.BytesIO(); img.save(b, "PNG"); b.seek(0)
    p = d / "scanned.pdf"
    c = canvas.Canvas(str(p)); c.drawImage(ImageReader(b), 50, 500, 450, 150); c.save()
    out.append(p)

    # Encrypted variants
    from pypdf import PdfReader, PdfWriter
    for name, kw in [("enc_owner_only.pdf", dict(user_password="", owner_password="o", algorithm="AES-256")),
                     ("enc_rc4.pdf", dict(user_password="", owner_password="o", algorithm="RC4-40")),
                     ("enc_user_pw.pdf", dict(user_password="secret", owner_password="o", algorithm="AES-128"))]:
        w = PdfWriter(clone_from=PdfReader(str(d / "ruled.pdf")))
        w.encrypt(**kw)
        with open(d / name, "wb") as fh:
            w.write(fh)
        out.append(d / name)

    # Incremental update + object streams + many pages
    w = PdfWriter(clone_from=PdfReader(str(d / "ruled.pdf")))
    w.add_blank_page()
    with open(d / "incremental.pdf", "wb") as fh:
        w.write(fh)
    out.append(d / "incremental.pdf")
    w = PdfWriter()
    for _ in range(40):
        for pg in PdfReader(str(d / "ruled.pdf")).pages:
            w.add_page(pg)
    w.compress_identical_objects()
    with open(d / "many_pages.pdf", "wb") as fh:
        w.write(fh)
    out.append(d / "many_pages.pdf")
    return out


# ---------------------------------------------------------- mutations
def mutate(data: bytes, rnd: random.Random) -> tuple:
    n = len(data)
    kind = rnd.choice(["bitflip", "bytes", "truncate", "delete", "dup", "shuffle",
                       "zero", "insert", "xref", "stream", "multi"])
    b = bytearray(data)
    if kind == "bitflip":
        for _ in range(rnd.randint(1, 50)):
            i = rnd.randrange(n); b[i] ^= 1 << rnd.randrange(8)
    elif kind == "bytes":
        for _ in range(rnd.randint(1, 200)):
            b[rnd.randrange(n)] = rnd.randrange(256)
    elif kind == "truncate":
        b = b[: rnd.randint(10, n - 1)]
    elif kind == "delete":
        i = rnd.randrange(n); del b[i: i + rnd.randint(1, 5000)]
    elif kind == "dup":
        i = rnd.randrange(n); j = min(n, i + rnd.randint(1, 3000)); b[i:i] = b[i:j]
    elif kind == "shuffle":
        chunks = [bytes(b[i:i + 4096]) for i in range(0, n, 4096)]
        head = chunks[0]; rest = chunks[1:]; rnd.shuffle(rest); b = bytearray(head + b"".join(rest))
    elif kind == "zero":
        i = rnd.randrange(n); b[i:i + rnd.randint(1, 8000)] = bytes(min(8000, n - i))
    elif kind == "insert":
        i = rnd.randrange(n); b[i:i] = os.urandom(rnd.randint(1, 4000))
    elif kind == "xref":
        for key in (b"xref", b"startxref", b"trailer", b"/Root", b"/Pages", b"/Kids", b"/Count"):
            if rnd.random() < 0.4:
                b = bytearray(bytes(b).replace(key, bytes(rnd.randrange(97, 122) for _ in key), 1))
    elif kind == "stream":
        # corrupt inside compressed streams (FlateDecode errors)
        s = bytes(b)
        idx = [i for i in range(len(s)) if s.startswith(b"stream", i)][:50]
        for i in rnd.sample(idx, min(len(idx), rnd.randint(1, 5))):
            for k in range(rnd.randint(1, 30)):
                j = i + 8 + rnd.randrange(200)
                if j < len(b):
                    b[j] = rnd.randrange(256)
    elif kind == "multi":
        for _ in range(3):
            b = bytearray(mutate(bytes(b), rnd)[0])
    return bytes(b), kind


def wrong_formats(d: Path, corpus: list) -> list:
    """Files that are not (plain) PDFs, often with a .pdf name."""
    from PIL import Image, ImageDraw
    out = []
    pdf = corpus[0].read_bytes()

    def put(name, data):
        p = d / name; p.write_bytes(data); out.append(p)

    img = Image.new("RGB", (1200, 400), "white")
    dr = ImageDraw.Draw(img)
    try:
        from PIL import ImageFont
        f = ImageFont.truetype("DejaVuSans.ttf", 40)
    except Exception:
        f = None
    for i, row in enumerate([["Name", "Qty", "Price"], ["Bolt", "10", "2.50"], ["Nut", "250", "0.10"]]):
        for x, v in zip((40, 500, 850), row):
            dr.text((x, 40 + i * 100), v, fill="black", font=f)
    for fmt, ext in [("PNG", "png"), ("JPEG", "jpg"), ("TIFF", "tif"), ("BMP", "bmp"), ("GIF", "gif"), ("WEBP", "webp")]:
        b = io.BytesIO(); img.save(b, fmt); data = b.getvalue()
        put(f"image_{ext}.{ext}", data)
        put(f"image_{ext}_renamed.pdf", data)
    put("csv_renamed.pdf", b"Name,Qty,Price\nBolt,10,2.50\nNut,250,0.10\n")
    put("tsv.txt", b"Name\tQty\tPrice\nBolt\t10\t2.50\n")
    put("text.pdf", "Just some text, not a PDF at all. Ünïcödé.\n".encode())
    put("utf16.pdf", "Name,Qty\nBolt,10\n".encode("utf-16"))
    put("html.pdf", b"<html><body><table><tr><td>a</td><td>1</td></tr></table></body></html>")
    put("pdf_as_txt.txt", pdf)
    put("pdf_no_ext", pdf)
    put("pdf_upper.PDF", pdf)
    put("pdf in spaces & ünïcode (1).pdf", pdf)
    put("pdf_gzip.pdf.gz", __import__("gzip").compress(pdf))
    put("pdf_base64.pdf", __import__("base64").b64encode(pdf))
    put("pdf_bom.pdf", b"\xef\xbb\xbf" + pdf)
    put("pdf_html_wrapped.pdf", b"<!DOCTYPE html><html>error page</html>\n" + pdf)
    put("pdf_crlf.pdf", pdf.replace(b"\n", b"\r\n"))
    put("pdf_twice.pdf", pdf + pdf)
    put("empty.pdf", b"")
    put("one_byte.pdf", b"%")
    put("header_only.pdf", b"%PDF-1.7\n")
    put("header_eof.pdf", b"%PDF-1.4\n%%EOF\n")
    put("random.pdf", os.urandom(50_000))
    put("nulls.pdf", bytes(100_000))
    put("pdf_header_random.pdf", b"%PDF-1.4\n" + os.urandom(80_000))
    for name, inner in [("zip_with_pdf.zip", "inside.pdf"), ("docx_renamed.pdf", "word/document.xml"),
                        ("xlsx_renamed.pdf", "xl/workbook.xml")]:
        b = io.BytesIO()
        with zipfile.ZipFile(b, "w") as z:
            z.writestr(inner, pdf if inner.endswith(".pdf") else b"<xml/>")
            if "word" in inner:
                z.writestr("[Content_Types].xml", "<Types/>")
        put(name, b.getvalue())
    # Pathological structures
    put("deep_nesting.pdf", b"%PDF-1.4\n1 0 obj\n" + b"[" * 100_000 + b"]" * 100_000 + b"\nendobj\n%%EOF")
    put("self_ref_pages.pdf", b"%PDF-1.4\n1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj\n"
        b"2 0 obj<</Type/Pages/Kids[2 0 R]/Count 1>>endobj\ntrailer<</Root 1 0 R>>\n%%EOF")
    put("huge_count.pdf", b"%PDF-1.4\n1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj\n"
        b"2 0 obj<</Type/Pages/Kids[]/Count 999999999>>endobj\ntrailer<</Root 1 0 R>>\n%%EOF")
    put("zip_bomb_stream.pdf", b"%PDF-1.4\n1 0 obj<</Type/Catalog/Pages 2 0 R>>endobj\n"
        b"2 0 obj<</Type/Pages/Kids[3 0 R]/Count 1>>endobj\n"
        b"3 0 obj<</Type/Page/Parent 2 0 R/MediaBox[0 0 612 792]/Contents 4 0 R>>endobj\n"
        b"4 0 obj<</Length " + str(len(z := __import__("zlib").compress(b"0 0 m " * 20_000_000, 9))).encode()
        + b"/Filter/FlateDecode>>stream\n" + z + b"\nendstream endobj\ntrailer<</Root 1 0 R>>\n%%EOF")
    return out


# ------------------------------------------------------------------ run
def run_one(path: Path, outdir: Path, timeout: int) -> dict:
    out = outdir / (path.name + ".xlsx")
    t0 = time.time()
    try:
        r = subprocess.run([sys.executable, "-c", RUNNER, str(ROOT), str(path), str(out)],
                           capture_output=True, text=True, timeout=timeout)
        lines = [l for l in r.stdout.splitlines() if l.startswith("{")]
        res = json.loads(lines[-1]) if lines else {"result": "CRASH",
                                                     "detail": (r.stderr or "no output")[-1500:]}
    except subprocess.TimeoutExpired:
        res = {"result": "HANG", "detail": f">{timeout}s"}
    res["file"] = path.name
    res["secs"] = round(time.time() - t0, 1)
    return res


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--count", type=int, default=300, help="number of random mutations")
    ap.add_argument("--seed", type=int, default=1)
    ap.add_argument("--jobs", type=int, default=os.cpu_count() or 4)
    ap.add_argument("--timeout", type=int, default=90)
    ap.add_argument("--keep", help="directory to keep failing samples in")
    args = ap.parse_args()

    rnd = random.Random(args.seed)
    work = Path(tempfile.mkdtemp(prefix="pdf2excel_fuzz_"))
    corpus_dir, mut_dir, out_dir = work / "corpus", work / "mut", work / "out"
    for p in (corpus_dir, mut_dir, out_dir):
        p.mkdir()
    corpus = build_corpus(corpus_dir)
    files = list(corpus) + wrong_formats(mut_dir, corpus)
    for i in range(args.count):
        src = rnd.choice(corpus)
        data, kind = mutate(src.read_bytes(), rnd)
        p = mut_dir / f"m{i:04d}_{kind}_{src.stem}.pdf"
        p.write_bytes(data)
        files.append(p)

    print(f"Running {len(files)} files with {args.jobs} workers (work dir {work})", flush=True)
    t0 = time.time()
    with ThreadPoolExecutor(args.jobs) as ex:
        results = list(ex.map(lambda f: run_one(f, out_dir, args.timeout), files))
    counts = Counter(r["result"] for r in results)
    bad = [r for r in results if r["result"] in ("CRASH", "HANG", "CORRUPT")]
    slow = sorted(results, key=lambda r: -r["secs"])[:5]
    print(f"\n{len(results)} files in {time.time() - t0:.0f}s: " +
          ", ".join(f"{k} {v}" for k, v in sorted(counts.items())))
    print("Slowest:", ", ".join(f"{r['file']} {r['secs']}s" for r in slow))
    for r in results:
        if r["result"] == "REFUSED" and not r["file"].startswith("m"):
            print(f"  refused {r['file']}: {r['detail'][:110]}")
    for r in bad:
        print(f"\n### {r['result']} {r['file']} ({r['secs']}s)\n{r['detail']}")
        if args.keep:
            Path(args.keep).mkdir(parents=True, exist_ok=True)
            src = next(f for f in files if f.name == r["file"])
            (Path(args.keep) / src.name).write_bytes(src.read_bytes())
    leftovers = [p for p in out_dir.iterdir() if not p.name.endswith(".xlsx")]
    tmp_left = list(Path(tempfile.gettempdir()).glob("pdf2excel_*"))
    print(f"\nStray files in output dir: {len(leftovers)}; temp dirs left: "
          f"{len([t for t in tmp_left if t != work and 'fuzz' not in t.name])}")
    json.dump(results, open(work / "results.json", "w"), indent=1)
    sys.exit(1 if bad else 0)


if __name__ == "__main__":
    main()
