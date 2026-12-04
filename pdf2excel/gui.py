"""Desktop window (Tkinter, ships with Python on Windows/macOS)."""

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
from .converter import ConversionError, Cancelled, log_file_path, setup_logging
from .supervisor import convert_supervised
from .cli import plan_outputs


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


class App(tk.Tk):
    def __init__(self, initial_files=()):
        super().__init__()
        self.title(f"PDF to Excel {__version__}")
        self.geometry("720x520")
        self.minsize(560, 420)
        self.files: list[Path] = []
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

    # ---------- layout ----------
    def _build(self):
        pad = {"padx": 10, "pady": 5}
        top = ttk.Frame(self)
        top.pack(fill="x", **pad)
        ttk.Button(top, text="Add PDF files…", command=self._choose_files).pack(side="left")
        ttk.Button(top, text="Add folder…", command=self._choose_folder).pack(side="left", padx=5)
        ttk.Button(top, text="Clear", command=self._clear).pack(side="left")

        self.listbox = tk.Listbox(self, height=6, selectmode="extended")
        self.listbox.pack(fill="x", **pad)

        opts = ttk.LabelFrame(self, text="Options")
        opts.pack(fill="x", **pad)
        ttk.Checkbutton(opts, text="Put all pages on one sheet",
                        variable=self.single_sheet).grid(row=0, column=0, sticky="w", padx=5)
        ttk.Checkbutton(opts, text="Use OCR for scanned pages (needs Tesseract)",
                        variable=self.use_ocr).grid(row=0, column=1, sticky="w", padx=5)
        ttk.Label(opts, text="Save to:").grid(row=1, column=0, sticky="w", padx=5, pady=4)
        out = ttk.Frame(opts)
        out.grid(row=1, column=1, sticky="ew")
        ttk.Entry(out, textvariable=self.out_dir, width=40).pack(side="left", fill="x", expand=True)
        ttk.Button(out, text="Browse…", command=self._choose_out).pack(side="left", padx=4)
        ttk.Label(opts, text="(blank = next to each PDF)").grid(row=2, column=1, sticky="w")

        actions = ttk.Frame(self)
        actions.pack(fill="x", **pad)
        self.convert_btn = ttk.Button(actions, text="Convert to Excel", command=self._start)
        self.convert_btn.pack(side="left")
        self.cancel_btn = ttk.Button(actions, text="Cancel", command=self.cancel.set,
                                     state="disabled")
        self.cancel_btn.pack(side="left", padx=5)
        self.open_btn = ttk.Button(actions, text="Open result", state="disabled",
                                   command=lambda: self.last_output and open_path(self.last_output))
        self.open_btn.pack(side="left")
        ttk.Button(actions, text="Open log", command=self._open_log).pack(side="right")

        self.progress = ttk.Progressbar(self, mode="determinate")
        self.progress.pack(fill="x", **pad)
        self.status = ttk.Label(self, text="Add one or more PDF files to begin.")
        self.status.pack(fill="x", padx=10)

        self.output = tk.Text(self, height=10, wrap="word", state="disabled")
        self.output.pack(fill="both", expand=True, **pad)

    # ---------- file selection ----------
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
                    self.listbox.insert("end", str(item))

    def _choose_files(self):
        self._add_files(filedialog.askopenfilenames(
            title="Choose files", filetypes=[
                ("PDF files", "*.pdf *.PDF"),
                ("All supported", "*.pdf *.PDF *.png *.jpg *.jpeg *.tif *.tiff *.bmp *.gif *.webp "
                                  "*.csv *.txt *.html *.htm *.docx *.xlsx *.zip *.gz"),
                ("All files", "*.*")]))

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
        self.listbox.delete(0, "end")

    def _open_log(self):
        path = log_file_path()
        if path.exists():
            open_path(path)
        else:
            messagebox.showinfo("Log", "No log file yet.")

    def _write(self, text):
        self.output.configure(state="normal")
        self.output.insert("end", text + "\n")
        self.output.see("end")
        self.output.configure(state="disabled")

    # ---------- conversion (background thread) ----------
    def _start(self):
        if not self.files:
            messagebox.showwarning("PDF to Excel", "Add at least one PDF file first.")
            return
        self.cancel.clear()
        self.convert_btn.configure(state="disabled")
        self.cancel_btn.configure(state="normal")
        self.open_btn.configure(state="disabled")
        opts = dict(single_sheet=self.single_sheet.get(), ocr=self.use_ocr.get())
        out_dir = Path(self.out_dir.get()) if self.out_dir.get().strip() else None
        self.worker = threading.Thread(
            target=self._run, args=(list(self.files), out_dir, opts), daemon=True)
        self.worker.start()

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

    def _run(self, files, out_dir, opts):
        ok = failed = 0
        plan = plan_outputs(files, out_dir)
        for i, pdf in enumerate(files, 1):
            if self.cancel.is_set():
                break
            self.events.put(("log", f"▶ {pdf.name}"))
            out = plan[pdf]

            def progress(done, total, msg, i=i, n=len(files)):
                self.events.put(("progress", ((i - 1) + done / max(total, 1)) / n * 100,
                                 f"[{i}/{n}] {pdf.name}: {msg}"))
            try:
                report = convert_supervised(
                    pdf, out, progress=progress, cancel=self.cancel,
                    password_callback=lambda a, name=pdf.name: self._ask_password_threadsafe(name, a),
                    **opts)
                ok += 1
                self.events.put(("done_file", report))
            except Cancelled:
                self.events.put(("log", "  Stopped. Nothing was saved for this file."))
                break
            except ConversionError as exc:
                failed += 1
                self.events.put(("log", f"  ✖ {exc}"))
            except Exception as exc:  # noqa: BLE001 - UI must never crash
                failed += 1
                self.events.put(("log", f"  ✖ Unexpected error: {exc}"))
        self.events.put(("finished", ok, failed))

    def _poll(self):
        try:
            while True:
                ev = self.events.get_nowait()
                kind = ev[0]
                if kind == "log":
                    self._write(ev[1])
                elif kind == "progress":
                    self.progress["value"] = ev[1]
                    self.status.configure(text=ev[2])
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
                    report = ev[1]
                    self.last_output = report.output
                    self._write("\n".join("  " + l for l in report.summary().splitlines()))
                elif kind == "finished":
                    _, ok, failed = ev
                    self.progress["value"] = 100
                    self.status.configure(text=f"Done: {ok} converted, {failed} failed.")
                    self.convert_btn.configure(state="normal")
                    self.cancel_btn.configure(state="disabled")
                    if self.last_output:
                        self.open_btn.configure(state="normal")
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
