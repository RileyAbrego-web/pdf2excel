"""Command-line interface. Runs when the app is started with file arguments."""

from __future__ import annotations

import argparse
import getpass
import os
import sys
from pathlib import Path

from . import __version__
from .converter import ConversionError, Cancelled, log_file_path, setup_logging
from .supervisor import convert_supervised


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="pdf2excel",
        description="Convert PDF files to Excel (.xlsx), repairing problems automatically.",
        epilog="Every result is graded: GREEN = verified, YELLOW = review the listed points, "
               "RED = don't trust (retried automatically). Exit codes: 0 all green/yellow, "
               "1 a file failed, 4 a result is still red, 130 stopped.",
    )
    p.add_argument("pdfs", nargs="+", help="PDF file(s) or folder(s) of PDFs")
    p.add_argument("-o", "--output", help="output .xlsx file (single input) or folder")
    p.add_argument("--single-sheet", action="store_true",
                   help="put all pages on one sheet instead of one sheet per page")
    p.add_argument("--password", help="password for encrypted PDFs")
    p.add_argument("--no-ocr", action="store_true", help="skip OCR on scanned pages")
    p.add_argument("--thorough", action="store_true",
                   help="slowest, most careful mode (also used automatically for red results)")
    p.add_argument("-q", "--quiet", action="store_true")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def expand_inputs(items) -> list:
    files = []
    for item in items:
        path = Path(item).expanduser()
        if path.is_dir():
            files += sorted(p for p in path.iterdir() if p.is_file() and p.suffix.lower() == ".pdf")
        else:
            files.append(path)
    seen, unique = set(), []
    for f in files:
        key = str(f.resolve()).lower()
        if key not in seen:
            seen.add(key)
            unique.append(f)
    return unique


def output_stem(f: Path) -> str:
    """report.pdf -> report, report.pdf.gz -> report"""
    name = f.name
    for ext in (".gz", ".pdf", ".zip", ".txt", ".csv"):
        if name.lower().endswith(ext) and len(name) > len(ext):
            name = name[: -len(ext)]
    return name if name != f.name else f.stem


def plan_outputs(files, out_dir=None) -> dict:
    """Give every input its own output name, even if two inputs share a name
    (e.g. a/report.pdf and b/report.pdf, or report.pdf and report.PDF)."""
    used, plan = set(), {}
    for f in files:
        base = (Path(out_dir) if out_dir else f.parent) / (output_stem(f) + ".xlsx")
        cand, n = base, 2
        while str(cand).lower() in used:
            cand = base.with_name(f"{base.stem} ({n}).xlsx")
            n += 1
        used.add(str(cand).lower())
        plan[f] = cand
    return plan


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    setup_logging(verbose=False)
    files = expand_inputs(args.pdfs)
    if not files:
        print("No PDF files found.", file=sys.stderr)
        return 2

    out_arg = Path(args.output).expanduser() if args.output else None
    interactive = sys.stdin is not None and sys.stdin.isatty()

    import threading
    cancel = threading.Event()
    live = sys.stdout is not None and sys.stdout.isatty() and not args.quiet

    def ask_password(attempt: int):
        if not interactive:
            return None
        prompt = "Password: " if attempt == 1 else "Wrong password, try again: "
        return getpass.getpass(prompt)

    failures = 0
    grades = []
    if out_arg is not None and len(files) == 1 and out_arg.suffix.lower() == ".xlsx":
        plan = {files[0]: out_arg}
    else:
        plan = plan_outputs(files, out_arg)
    for pdf in files:
        out = plan[pdf]

        def progress(done, total, msg):
            if live:
                print(f"\r  {msg}".ljust(60), end="", flush=True)

        if not args.quiet:
            print(f"{pdf.name}:")
        def run(thorough):
            return convert_supervised(pdf, out, password=args.password,
                                      password_callback=ask_password,
                                      single_sheet=args.single_sheet, ocr=not args.no_ocr,
                                      progress=progress, cancel=cancel, thorough=thorough)
        try:
            report = run(args.thorough)
            if report.grade == "red" and not args.thorough:
                if not args.quiet:
                    print(("\r" if live else "") + "  RED: not trusted, trying again thoroughly…")
                again = run(True)
                if again.grade != "red" or len(again.review_points()) < len(report.review_points()):
                    report = again
        except KeyboardInterrupt:
            cancel.set()
            print("\nStopped. Nothing was saved for the file in progress.", file=sys.stderr)
            return 130
        except Cancelled:
            print("\nStopped. Nothing was saved for the file in progress.", file=sys.stderr)
            return 130
        except ConversionError as exc:
            failures += 1
            print(f"\n  FAILED: {exc}", file=sys.stderr)
            continue
        grades.append(report.grade)
        if not args.quiet:
            text = report.summary().splitlines()
            color = {"green": "32", "yellow": "33", "red": "31"}[report.grade]
            if live and os.environ.get("NO_COLOR") is None:
                text[0] = f"\033[1;{color}m{text[0]}\033[0m"
            print(("\r" + " " * 60 + "\r" if live else "") + "\n".join("  " + l for l in text))
    if failures:
        print(f"\n{failures} file(s) failed. Log: {log_file_path()}", file=sys.stderr)
        return 1
    if "red" in grades:
        print(f"\n{grades.count('red')} result(s) are RED: do not use them without checking.",
              file=sys.stderr)
        return 4
    return 0


if __name__ == "__main__":
    sys.exit(main())
