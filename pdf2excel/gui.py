"""Desktop window (Tkinter, ships with Python on Windows/macOS).

One idea drives the layout: every file gets a coloured row.
  green  = Good (verified)      yellow = Review (check what's listed)
  red    = Don't trust (sent back through automatically; Try again if it stays red)
Click a row to see exactly what to check; double-click to open the Excel file.
"""

from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
import time
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk

from . import __version__
from .cli import plan_outputs
from .converter import Cancelled, ConversionError, log_file_path, setup_logging
from .quality import FILL, GREEN, LABEL, MEANING, RED, YELLOW
from .supervisor import convert_supervised

ROW_BG = {**{g: "#" + c for g, c in FILL.items()}, "failed": "#FFC7CE", "busy": "#DDEBF7",
          "waiting": "#FFFFFF", "stopped": "#EEEEEE"}
DOT = {GREEN: "●", YELLOW: "●", RED: "●", "failed": "✖", "busy": "…", "waiting": "○",
       "stopped": "○"}
FILETYPES = [
    ("PDF files", "*.pdf *.PDF"),
    ("All supported", "*.pdf *.PDF *.png *.jpg *.jpeg *.tif *.tiff *.bmp *.gif *.webp "
                      "*.csv *.txt *.html *.htm *.docx *.xlsx *.zip *.gz"),
    ("All files", "*.*"),
]


def open_path(path: Path) -> None:
    try:
        if sys.platform.startswith("win"):
            os.startfile(str(path))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except Exception as exc:  # noqa: BLE001
        messagebox.showinfo("PDF to Excel", f"File saved at:\n{path}\n\n({exc})")


def verdict(report) -> str:
    g = report.grade
    n = len(report.review_points())
    if g == GREEN:
        return "Good: verified"
    if g == YELLOW:
        return f"Review: {n} thing{'s' if n != 1 else ''} to check"
    return "Don't trust: check or try again"


class App(tk.Tk):
    def __init__(self, initial_files=()):
        super().__init__()
        self.title(f"PDF to Excel {__version__}")
        self.geometry("780x600")
        self.minsize(620, 480)
        self.files: list[Path] = []
        self.results: dict = {}          # Path -> Report | str (error message)
        self.rows: dict = {}             # Path -> tree item id
        self.last_output: Path | None = None
        self.events: "queue.Queue[tuple]" = queue.Queue()
        self.cancel = threading.Event()
        self.worker: threading.Thread | None = None

        self.single_sheet = tk.BooleanVar(value=False)
        self.use_ocr = tk.BooleanVar(value=True)
        self.out_dir = tk.StringVar(value="")

        self._closing = False
        self._pending_password = None
        self._build()
        self._add_files(initial_files)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._poll_id = self.after(100, self._poll)

    # ------------------------------------------------------------ closing
    def destroy(self):
        try:
            self.after_cancel(self._poll_id)
        except (tk.TclError, AttributeError, ValueError):
            pass
        self._closing = True
        self.cancel.set()  # never leave a worker running behind a closed window
        super().destroy()

    def _on_close(self):
        """Closing mid-conversion: stop the worker, save nothing half-done, then quit."""
        if self.worker and self.worker.is_alive():
            if not messagebox.askyesno(
                    "Stop conversion?",
                    "A conversion is still running.\n\nStop it and close? Files already "
                    "finished are kept; the one in progress is not saved.", parent=self):
                return
            self._closing = True
            self.cancel.set()
            if self._pending_password is not None:   # unblock a waiting password prompt
                self._pending_password.set()
            self.status.configure(text="Stopping…")
            self._wait_then_close(time.monotonic())
        else:
            self.destroy()

    def _wait_then_close(self, started):
        if self.worker and self.worker.is_alive() and time.monotonic() - started < 10:
            self.after(100, self._wait_then_close, started)
        else:
            self.destroy()

    # ------------------------------------------------------------ layout
    def _build(self):
        pad = {"padx": 12, "pady": 4}
        style = ttk.Style(self)
        style.configure("Treeview", rowheight=26)
        style.configure("Big.TButton", padding=(14, 6))

        top = ttk.Frame(self)
        top.pack(fill="x", padx=12, pady=(12, 4))
        ttk.Button(top, text="Add files…", command=self._choose_files).pack(side="left")
        ttk.Button(top, text="Add folder…", command=self._choose_folder).pack(side="left", padx=6)
        ttk.Button(top, text="Clear", command=self._clear).pack(side="left")

        frame = ttk.Frame(self)
        frame.pack(fill="both", expand=True, **pad)
        self.tree = ttk.Treeview(frame, columns=("file", "result"), show="headings",
                                 selectmode="browse", height=7)
        self.tree.heading("file", text="File")
        self.tree.heading("result", text="Result")
        self.tree.column("file", width=330, anchor="w")
        self.tree.column("result", width=330, anchor="w")
        for tag, color in ROW_BG.items():
            self.tree.tag_configure(tag, background=color)
        sb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._show_details())
        self.tree.bind("<Double-1>", lambda e: self._open_selected())

        legend = ttk.Frame(self)
        legend.pack(fill="x", padx=12)
        for g, text in ((GREEN, "Good: verified"), (YELLOW, "Review: check the listed points"),
                        (RED, "Don't trust: check or try again")):
            tk.Label(legend, text=f"  {text}  ", bg=ROW_BG[g]).pack(side="left", padx=(0, 6))

        actions = ttk.Frame(self)
        actions.pack(fill="x", padx=12, pady=(10, 2))
        self.convert_btn = ttk.Button(actions, text="Convert to Excel", style="Big.TButton",
                                      command=self._start)
        self.convert_btn.pack(side="left")
        self.cancel_btn = ttk.Button(actions, text="Cancel", command=self.cancel.set,
                                     state="disabled")
        self.cancel_btn.pack(side="left", padx=6)
        self.open_btn = ttk.Button(actions, text="Open Excel file", state="disabled",
                                   command=self._open_selected)
        self.open_btn.pack(side="right")
        self.retry_btn = ttk.Button(actions, text="Try again", state="disabled",
                                    command=self._retry_selected)
        self.retry_btn.pack(side="right", padx=6)

        self.progress = ttk.Progressbar(self, mode="determinate")
        self.progress.pack(fill="x", **pad)
        self.status = ttk.Label(self, text="Add one or more files to begin.")
        self.status.pack(fill="x", padx=12)

        box = ttk.LabelFrame(self, text="Details")
        box.pack(fill="both", expand=True, padx=12, pady=6)
        self.output = tk.Text(box, height=8, wrap="word", state="disabled", relief="flat",
                              font="TkDefaultFont")
        self.output.pack(fill="both", expand=True, padx=6, pady=6)
        self.output.tag_configure("head", font=("TkDefaultFont", 12, "bold"))
        for g in (GREEN, YELLOW, RED):
            self.output.tag_configure(g, background=ROW_BG[g])

        opts = ttk.Frame(self)
        opts.pack(fill="x", padx=12, pady=(0, 10))
        ttk.Checkbutton(opts, text="All pages on one sheet", variable=self.single_sheet).pack(side="left")
        ttk.Checkbutton(opts, text="Read scans (OCR)", variable=self.use_ocr).pack(side="left", padx=10)
        ttk.Label(opts, text="Save to:").pack(side="left")
        ttk.Entry(opts, textvariable=self.out_dir, width=18).pack(side="left", padx=4)
        ttk.Button(opts, text="…", width=3, command=self._choose_out).pack(side="left")
        ttk.Button(opts, text="Open log", command=self._open_log).pack(side="right")

    # ------------------------------------------------------------ file list
    def _set_row(self, path: Path, state: str, text: str):
        item = self.rows.get(path)
        if item is not None and self.tree.exists(item):
            self.tree.item(item, values=(f"{DOT.get(state, '')}  {path.name}", text), tags=(state,))

    def _add_files(self, paths):
        for p in paths:
            p = Path(p)
            try:
                items = sorted(x for x in p.iterdir() if x.is_file() and x.suffix.lower() == ".pdf") \
                    if p.is_dir() else [p]
            except OSError as exc:
                messagebox.showwarning("PDF to Excel", f"Can't open folder {p}:\n{exc}")
                continue
            for item in items:
                if item not in self.files:
                    self.files.append(item)
                    self.rows[item] = self.tree.insert("", "end")
                    self._set_row(item, "waiting", "Waiting")

    def _choose_files(self):
        self._add_files(filedialog.askopenfilenames(title="Choose files", filetypes=FILETYPES))

    def _choose_folder(self):
        d = filedialog.askdirectory(title="Choose a folder of PDFs")
        if d:
            self._add_files([d])

    def _choose_out(self):
        d = filedialog.askdirectory(title="Save Excel files to")
        if d:
            self.out_dir.set(d)

    def _clear(self):
        if self.worker and self.worker.is_alive():
            return
        self.files.clear()
        self.results.clear()
        self.rows.clear()
        self.tree.delete(*self.tree.get_children())
        self._details([])

    def _open_log(self):
        path = log_file_path()
        if path.exists():
            open_path(path)
        else:
            messagebox.showinfo("Log", "No log file yet.")

    def _selected(self) -> Path | None:
        sel = self.tree.selection()
        for path, item in self.rows.items():
            if sel and item == sel[0]:
                return path
        return None

    def _open_selected(self):
        path = self._selected()
        result = self.results.get(path) if path else None
        target = getattr(result, "output", None) or self.last_output
        if target:
            open_path(target)

    # ------------------------------------------------------------ details
    def _write(self, text, tag=None):
        self.output.configure(state="normal")
        self.output.insert("end", text + "\n", tag or ())
        self.output.see("end")
        self.output.configure(state="disabled")

    def _details(self, lines):
        self.output.configure(state="normal")
        self.output.delete("1.0", "end")
        self.output.configure(state="disabled")
        for text, tag in lines:
            self._write(text, tag)
        self.output.see("1.0")

    def _show_details(self):
        path = self._selected()
        if path is None:
            return
        result = self.results.get(path)
        busy = bool(self.worker and self.worker.is_alive())
        if result is None:
            self._details([(path.name, "head"), ("Not converted yet.", None)])
            self.retry_btn.configure(state="disabled")
            self.open_btn.configure(state="disabled")
            return
        if isinstance(result, str):
            self._details([(f"Could not convert {path.name}", "head"), (result, RED)])
            self.retry_btn.configure(state="disabled" if busy else "normal")
            self.open_btn.configure(state="disabled")
            return
        g = result.grade
        lines = [(f"{LABEL[g].upper()}: {path.name}", "head"), (MEANING[g], g)]
        points = result.review_points()
        if points:
            lines.append(("What to check:", "head"))
            lines += [(f"• {p}", None) for p in points]
        fixes = [e.message for e in result.fixes]
        if fixes:
            lines.append(("Fixed automatically:", "head"))
            lines += [(f"• {m}", None) for m in fixes[:10]]
        lines.append((f"Saved to: {result.output}", None))
        self._details(lines)
        self.open_btn.configure(state="normal")
        self.retry_btn.configure(state="normal" if g != GREEN and not busy else "disabled")

    # ------------------------------------------------------------ converting
    def _start(self, files=None, thorough=False):
        files = files if files is not None else list(self.files)
        if not files:
            messagebox.showwarning("PDF to Excel", "Add at least one file first.")
            return
        self.cancel.clear()
        self.convert_btn.configure(state="disabled")
        self.retry_btn.configure(state="disabled")
        self.cancel_btn.configure(state="normal")
        self.open_btn.configure(state="disabled")
        for f in files:
            self._set_row(f, "waiting", "Waiting")
        opts = dict(single_sheet=self.single_sheet.get(), ocr=self.use_ocr.get())
        out_dir = Path(self.out_dir.get()) if self.out_dir.get().strip() else None
        self.worker = threading.Thread(target=self._run, args=(files, out_dir, opts, thorough),
                                       daemon=True)
        self.worker.start()

    def _retry_selected(self):
        path = self._selected()
        if path is not None:
            self._start([path], thorough=True)

    def _ask_password_threadsafe(self, name: str, attempt: int):
        """Called from the worker thread; asks on the UI thread and waits."""
        answer: dict = {}
        done = threading.Event()
        self._pending_password = done
        self.events.put(("password", name, attempt, answer, done))
        done.wait()
        self._pending_password = None
        if self.cancel.is_set():
            return None
        return answer.get("pw")

    def _convert_one(self, pdf, out, i, n, opts, thorough):
        def progress(done, total, msg):
            self.events.put(("progress", ((i - 1) + done / max(total, 1)) / n * 100,
                             f"[{i}/{n}] {pdf.name}: {msg}"))
        return convert_supervised(
            pdf, out, progress=progress, cancel=self.cancel, thorough=thorough,
            password_callback=lambda a: self._ask_password_threadsafe(pdf.name, a), **opts)

    def _run(self, files, out_dir, opts, thorough):
        ok = failed = 0
        plan = plan_outputs(files, out_dir)
        for i, pdf in enumerate(files, 1):
            if self.cancel.is_set():
                break
            self.events.put(("row", pdf, "busy", "Converting…"))
            try:
                report = self._convert_one(pdf, plan[pdf], i, len(files), opts, thorough)
                if report.grade == RED and not thorough:
                    # Not trustworthy: send it back through once, as thoroughly as possible.
                    self.events.put(("row", pdf, "busy", "Not trusted: trying again, thoroughly…"))
                    again = self._convert_one(pdf, plan[pdf], i, len(files), opts, True)
                    if again.grade != RED or len(again.review_points()) < len(report.review_points()):
                        report = again
                ok += 1
                self.events.put(("done_file", pdf, report))
            except Cancelled:
                self.events.put(("row", pdf, "stopped", "Stopped: nothing saved"))
                break
            except ConversionError as exc:
                failed += 1
                self.events.put(("failed", pdf, str(exc)))
            except Exception as exc:  # noqa: BLE001 - UI must never crash
                failed += 1
                self.events.put(("failed", pdf, f"Unexpected error: {exc}"))
        self.events.put(("finished", ok, failed))

    def _poll(self):
        try:
            while True:
                ev = self.events.get_nowait()
                kind = ev[0]
                if kind == "progress":
                    self.progress["value"] = ev[1]
                    self.status.configure(text=ev[2])
                elif kind == "row":
                    self._set_row(ev[1], ev[2], ev[3])
                elif kind == "password":
                    _, name, attempt, answer, done = ev
                    if self._closing or self.cancel.is_set():
                        done.set()
                        continue
                    msg = f"'{name}' is password-protected.\nEnter its password:" if attempt == 1 \
                        else f"Wrong password for '{name}'. Try again:"
                    answer["pw"] = simpledialog.askstring("Password needed", msg, show="•", parent=self)
                    done.set()
                elif kind == "done_file":
                    _, path, report = ev
                    self.results[path] = report
                    self.last_output = report.output
                    self._set_row(path, report.grade, verdict(report))
                    self.tree.selection_set(self.rows[path])
                elif kind == "failed":
                    _, path, message = ev
                    self.results[path] = message
                    self._set_row(path, "failed", "Failed: click for details")
                    self.tree.selection_set(self.rows[path])
                elif kind == "finished":
                    _, ok, failed = ev
                    reports = [r for r in self.results.values() if not isinstance(r, str)]
                    counts = {g: sum(1 for r in reports if r.grade == g) for g in (GREEN, YELLOW, RED)}
                    tally = ", ".join(f"{counts[g]} {LABEL[g]}" for g in (GREEN, YELLOW, RED) if counts[g])
                    self.progress["value"] = 100
                    self.status.configure(text=f"Done: {ok} converted, {failed} failed."
                                               + (f" ({tally})" if tally else ""))
                    self.convert_btn.configure(state="normal")
                    self.cancel_btn.configure(state="disabled")
                    self._show_details()
        except queue.Empty:
            pass
        except Exception as exc:  # noqa: BLE001 - the window must survive anything
            self._write(f"Internal display error (ignored): {exc}")
        if not self._closing or (self.worker and self.worker.is_alive()):
            try:
                self._poll_id = self.after(100, self._poll)
            except tk.TclError:
                pass


def main(files=()):
    setup_logging()
    try:
        app = App(files)
    except tk.TclError as exc:
        print(f"Cannot open a window ({exc}). Use the command line: pdf2excel file.pdf",
              file=sys.stderr)
        return 1
    app.mainloop()
    return 0
