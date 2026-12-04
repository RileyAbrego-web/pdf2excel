"""Crash- and freeze-proof wrapper around converter.convert.

Each conversion runs in a separate worker process that reports a heartbeat
for every page. The supervisor (the window or command line) watches it:

* worker freezes on a page (no heartbeat for PAGE_TIMEOUT s)  -> kill it,
  restart, and read that page in fast-text mode instead
* worker crashes hard (native-library segfault, out of memory) -> same
* user cancels / closes the window -> worker is killed at once; its
  half-written temp files are removed, so no partial .xlsx is ever left

Because the worker is a separate process, none of this can take the window
down with it.
"""

from __future__ import annotations

import multiprocessing as mp
import shutil
import tempfile
import threading
import time
import traceback
from pathlib import Path
from typing import Callable, Optional

from .converter import (TEMP_PREFIX, Cancelled, ConversionError, PasswordRequired, Report,
                        default_output_path, log)

PAGE_TIMEOUT = 120.0      # seconds without progress before a page counts as frozen
OPEN_TIMEOUT = 180.0      # opening/repairing a damaged file may take longer
MAX_RESTARTS = 4

_ERRORS = {"ConversionError": ConversionError, "PasswordRequired": PasswordRequired,
           "Cancelled": Cancelled}


def _child_main(conn, tmp_root, src, out, opts):
    """Runs in the worker process."""
    tempfile.tempdir = tmp_root  # everything temporary lands where the parent can clean it
    _exit_when_orphaned()
    from .converter import convert, setup_logging

    setup_logging()
    conn.send(("started",))

    def progress(done, total, msg):
        conn.send(("progress", done, total, msg, done if done < total else None))

    def ask_password(attempt):
        conn.send(("password", attempt))
        return conn.recv()

    try:
        report = convert(src, out, progress=progress, password_callback=ask_password, **opts)
        conn.send(("done", report))
    except ConversionError as exc:
        conn.send(("error", type(exc).__name__, str(exc)))
    except BaseException as exc:  # noqa: BLE001
        conn.send(("error", "ConversionError",
                   f"Unexpected error: {exc}\n{traceback.format_exc(limit=3)}"))
    finally:
        conn.close()


def _exit_when_orphaned():
    """If the app is force-quit, its worker must not linger in the background."""
    import os

    parent = mp.parent_process()
    if parent is None:
        return

    def watch():
        while True:
            time.sleep(1)
            if not parent.is_alive():
                os._exit(0)
    threading.Thread(target=watch, daemon=True).start()


def _kill(proc):
    if proc.is_alive():
        proc.terminate()
        proc.join(3)
    if proc.is_alive():
        proc.kill()
        proc.join(3)


def _remove_partial_outputs(out: Path, started: float):
    for folder in {out.parent}:
        try:
            for p in folder.glob(TEMP_PREFIX + "*"):
                if p.stat().st_mtime >= started - 1:
                    p.unlink()
        except OSError:
            pass


def convert_supervised(
    pdf_path,
    output_path=None,
    *,
    password: Optional[str] = None,
    password_callback: Optional[Callable[[int], Optional[str]]] = None,
    single_sheet: bool = False,
    ocr: bool = True,
    progress: Optional[Callable[[int, int, str], None]] = None,
    cancel: Optional[threading.Event] = None,
    page_timeout: float = PAGE_TIMEOUT,
    open_timeout: float = OPEN_TIMEOUT,
    thorough: bool = False,
) -> Report:
    src = Path(pdf_path).expanduser().resolve()
    out = Path(output_path).expanduser() if output_path else default_output_path(src)
    ctx = mp.get_context("spawn")
    skip: set = set()
    notes = []
    pw = password

    for attempt in range(MAX_RESTARTS + 1):
        tmp_root = tempfile.mkdtemp(prefix="pdf2excel_run_")
        parent, child = ctx.Pipe()
        opts = dict(password=pw, single_sheet=single_sheet, ocr=ocr, skip_pages=sorted(skip),
                    thorough=thorough)
        proc = ctx.Process(target=_child_main, args=(child, tmp_root, str(src), str(out), opts),
                           daemon=True)
        started = time.time()
        page = None          # page currently being read (0-based), None while opening
        problem = None
        started_ok = False
        try:
            proc.start()     # can fail if security software kills the new process instantly
        except Exception as exc:  # noqa: BLE001
            problem = f"the background converter could not start ({exc})"
        child.close()
        last_beat = time.monotonic()
        try:
            while problem is None:
                if cancel is not None and cancel.is_set():
                    _kill(proc)
                    _remove_partial_outputs(out, started)
                    raise Cancelled("Conversion cancelled. Nothing was saved.")
                try:
                    ready = parent.poll(0.2)   # Windows raises here if the worker already died
                except (EOFError, OSError):
                    ready, broken = True, True
                else:
                    broken = False
                if ready:
                    try:
                        msg = None if broken else parent.recv()
                    except (EOFError, OSError):
                        msg = None
                    if msg is None:
                        proc.join(2)
                        problem = f"the reader crashed (exit code {proc.exitcode})"
                        break
                    kind = msg[0]
                    if kind == "started":
                        started_ok = True
                        last_beat = time.monotonic()
                    elif kind == "progress":
                        _, done, total, text, page = msg
                        last_beat = time.monotonic()
                        if progress:
                            progress(done, total, text)
                    elif kind == "password":
                        answer = password_callback(msg[1]) if password_callback else None
                        if answer is not None:
                            pw = answer
                        parent.send(answer)
                        last_beat = time.monotonic()
                    elif kind == "done":
                        report: Report = msg[1]
                        report.entries[:0] = notes
                        return report
                    elif kind == "error":
                        raise _ERRORS.get(msg[1], ConversionError)(msg[2])
                elif not proc.is_alive():
                    problem = f"the reader crashed (exit code {proc.exitcode})"
                    break
                else:
                    limit = open_timeout if page is None else page_timeout
                    if time.monotonic() - last_beat > limit:
                        problem = f"the reader froze for over {int(limit)} seconds"
                        break
        finally:
            _kill(proc)
            parent.close()
            shutil.rmtree(tmp_root, ignore_errors=True)
            if problem:
                _remove_partial_outputs(out, started)

        log.warning("worker problem on %s (page %s): %s", src.name, page, problem)
        if not started_ok:
            # The background process itself could not start (e.g. blocked by security
            # software). Convert in this process instead: no crash protection, but it works.
            from .converter import convert
            report = convert(src, out, password=pw, password_callback=password_callback,
                             single_sheet=single_sheet, ocr=ocr, progress=progress, cancel=cancel,
                             thorough=thorough)
            report.entries[:0] = notes + [_entry(
                "FIXED", "The background converter could not start, so the file was "
                         "converted directly instead.")]
            return report
        if page is None:
            if attempt >= 1:
                raise ConversionError(
                    f"'{src.name}' could not be opened: {problem} twice. The file is probably "
                    "damaged in a way that can't be repaired automatically.")
            notes.append(_entry("WARNING", f"While opening the file {problem}; retried."))
            continue
        skip.add(page)
        notes.append(_entry("FIXED", f"Page {page + 1}: {problem}. Restarted automatically and "
                                     "read this page in fast text mode.", page + 1))
    raise ConversionError(f"'{src.name}' kept crashing the reader on {len(skip)} pages; gave up "
                          "to protect your computer. Try re-saving the PDF from its original program.")


def _entry(level, message, page="-"):
    from .converter import LogEntry
    return LogEntry(str(page), level, message)
