"""Drive the real window: close/cancel mid-conversion, close during the
password prompt. Needs a display (use xvfb-run on Linux CI).

    xvfb-run -a python tools/gui_check.py
"""
import multiprocessing as mp
import os
import sys
import tempfile
import time
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parent.parent
sys.path[:0] = [str(ROOT), str(ROOT / "tests")]

from pdf2excel import gui  # noqa: E402
from pdf2excel.converter import TEMP_PREFIX  # noqa: E402
from test_converter import make_table_pdf  # noqa: E402


def encrypt(src, dst, pw):
    from pypdf import PdfReader, PdfWriter
    w = PdfWriter(clone_from=PdfReader(str(src)))
    w.encrypt(user_password=pw, owner_password="o", algorithm="RC4-128")  # no extra deps
    with open(dst, "wb") as fh:
        w.write(fh)
    return dst

results = []


def check(name, cond, detail=""):
    results.append((name, bool(cond)))
    print(("PASS " if cond else "FAIL ") + name + (f"  ({detail})" if detail and not cond else ""))


def run_app(files, script, timeout=60, **patches):
    """Start the app, run script(app) after 0.5 s, return (app, closed_in_seconds)."""
    mb = {"askyesno": lambda *a, **k: True, "showwarning": lambda *a, **k: None,
          **patches.get("mb", {})}
    sd = {"askstring": lambda *a, **k: None, **patches.get("sd", {})}
    with mock.patch.multiple(gui.messagebox, **mb), mock.patch.multiple(gui.simpledialog, **sd):
        app = gui.App(files)
        t0 = time.monotonic()
        app.after(500, lambda: script(app))
        app.after(int(timeout * 1000), app.destroy)  # safety net
        app.mainloop()
        return app, time.monotonic() - t0


def leftovers(d: Path):
    return list(d.glob(TEMP_PREFIX + "*")) + list(d.glob("*.xlsx"))


def main():
    d = Path(tempfile.mkdtemp())
    three = make_table_pdf(d / "three.pdf", 3)

    # 1. Close mid-conversion and confirm "stop": window closes fast, nothing saved, no orphans
    os.environ["PDF2EXCEL_TEST_HANG_PAGE"] = "2"
    def close_soon(app):
        app._start()
        app.after(2500, app._on_close)
    app, secs = run_app([three], close_soon, mb={"askyesno": lambda *a, **k: True})
    time.sleep(1)
    check("close mid-conversion closes the window quickly", secs < 15, f"{secs:.1f}s")
    check("close mid-conversion saves no partial file", not leftovers(d), leftovers(d))
    check("close mid-conversion leaves no worker processes", not mp.active_children(),
          mp.active_children())

    # 2. Close but answer "no": conversion keeps running and finishes
    os.environ.pop("PDF2EXCEL_TEST_HANG_PAGE")
    state = {}
    def close_then_keep(app):
        app._start()
        app.after(300, app._on_close)
        def wait():
            if app.worker and not app.worker.is_alive():
                state["status"] = app.status.cget("text")
                app.destroy()
            else:
                app.after(200, wait)
        app.after(600, wait)
    run_app([three], close_then_keep, mb={"askyesno": lambda *a, **k: False})
    check("answering 'no' keeps converting to the end",
          "1 converted" in state.get("status", ""), state)
    check("finished file is saved", (d / "three.xlsx").exists())
    (d / "three.xlsx").unlink(missing_ok=True)

    # 3. Close while the password box is waiting
    enc = encrypt(make_table_pdf(d / "plain.pdf", 1), d / "locked.pdf", "pw")
    (d / "plain.pdf").unlink()
    def close_during_password(app):
        app._start()
    holder = {}

    def close_from_dialog(*a, **k):  # the user closes the app while the password box is open
        holder["app"]._on_close()
        return None
    orig_init = gui.App.__init__

    def init(self, *a, **k):
        holder["app"] = self
        orig_init(self, *a, **k)
    with mock.patch.object(gui.App, "__init__", init):
        app, secs = run_app([enc], close_during_password, mb={"askyesno": lambda *a, **k: True},
                            sd={"askstring": close_from_dialog})
    check("close during password prompt does not hang", secs < 20, f"{secs:.1f}s")
    check("no partial file after closing at password prompt", not leftovers(d), leftovers(d))

    # 4. Cancel button mid-batch, then convert again in the same window
    os.environ["PDF2EXCEL_TEST_HANG_PAGE"] = "1"
    state = {}
    def cancel_then_retry(app):
        app._start()
        app.after(2500, app.cancel_btn.invoke)
        def after_cancel():
            if app.worker and not app.worker.is_alive():
                state["cancel_status"] = app.status.cget("text")
                os.environ.pop("PDF2EXCEL_TEST_HANG_PAGE", None)
                app._start()
                def done():
                    if app.worker and not app.worker.is_alive() and "cancel_status" in state \
                            and app.convert_btn.instate(["!disabled"]):
                        state["retry_status"] = app.status.cget("text")
                        app.destroy()
                    else:
                        app.after(300, done)
                app.after(500, done)
            else:
                app.after(200, after_cancel)
        app.after(3000, after_cancel)
    run_app([three], cancel_then_retry)
    check("cancel stops the conversion", "0 converted" in state.get("cancel_status", ""), state)
    check("app works normally after a cancel", "1 converted" in state.get("retry_status", ""), state)

    # 5. Mixed batch shows a coloured verdict per file; red gets "Try again"
    from test_converter import make_image_pdf
    mix = Path(tempfile.mkdtemp())
    good = make_table_pdf(mix / "Invoice-March.pdf", 2)
    data = make_table_pdf(mix / "full.pdf", 6).read_bytes()
    (mix / "full.pdf").unlink()
    (mix / "Statement-damaged.pdf").write_bytes(data[: int(len(data) * 0.7)])
    make_image_pdf(mix / "Scanned-receipt.pdf")
    (mix / "Notes.pdf").write_bytes(os.urandom(3000).replace(b"%PDF", b"xxxx").replace(b"PK", b"xx")
                                    .replace(b"\x1f\x8b", b"xx").replace(b"BM", b"xx"))
    batch = [good, mix / "Statement-damaged.pdf", mix / "Scanned-receipt.pdf", mix / "Notes.pdf"]
    state = {}
    shot = os.environ.get("GUI_SCREENSHOT")
    with mock.patch("pdf2excel.converter.find_tesseract", lambda: None):
        def run_batch(app):
            app._start()
            def wait():
                if app.worker and not app.worker.is_alive() and app.convert_btn.instate(["!disabled"]):
                    state["rows"] = {p.name: (app.tree.item(app.rows[p], "tags")[0],
                                              app.tree.item(app.rows[p], "values")[1]) for p in batch}
                    app.tree.selection_set(app.rows[batch[2]])
                    app.update()
                    state["retry"] = app.retry_btn.instate(["!disabled"])
                    state["details"] = app.output.get("1.0", "end")
                    if shot:
                        from PIL import ImageGrab
                        app.update(); time.sleep(0.5); app.update()
                        x, y = app.winfo_rootx(), app.winfo_rooty()
                        ImageGrab.grab(bbox=(x, y, x + app.winfo_width(), y + app.winfo_height())).save(shot)
                    app.destroy()
                else:
                    app.after(300, wait)
            app.after(500, wait)
        run_app(batch, run_batch, timeout=120)
    rows = state.get("rows", {})
    check("good PDF shows GREEN", rows.get("Invoice-March.pdf", ("",))[0] == "green", rows)
    check("damaged PDF shows YELLOW with review points",
          rows.get("Statement-damaged.pdf", ("", ""))[0] == "yellow"
          and "to check" in rows.get("Statement-damaged.pdf", ("", ""))[1], rows)
    check("unreadable scan shows RED", rows.get("Scanned-receipt.pdf", ("",))[0] == "red", rows)
    check("non-PDF junk shows as failed", rows.get("Notes.pdf", ("",))[0] == "failed", rows)
    check("red result offers Try again", state.get("retry"), state.get("retry"))
    check("details explain what to check", "Tesseract" in state.get("details", ""),
          state.get("details", "")[:200])

    failed = [n for n, ok in results if not ok]
    print(f"\n{len(results) - len(failed)}/{len(results)} GUI checks passed")
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    mp.freeze_support()
    main()
