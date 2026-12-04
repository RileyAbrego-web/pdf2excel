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
        def try_close():
            if app._pending_password is not None:
                app._on_close()
            else:
                app.after(200, try_close)
        app.after(300, try_close)
    blocker = lambda *a, **k: (time.sleep(0.2), None)[1]  # user never answers
    app, secs = run_app([enc], close_during_password, mb={"askyesno": lambda *a, **k: True},
                        sd={"askstring": blocker})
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

    failed = [n for n, ok in results if not ok]
    print(f"\n{len(results) - len(failed)}/{len(results)} GUI checks passed")
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    mp.freeze_support()
    main()
