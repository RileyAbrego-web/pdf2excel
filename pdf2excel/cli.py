"""Command-line interface. Runs when the app is started with file arguments."""

from __future__ import annotations

import argparse
import getpass
import sys
from pathlib import Path

from . import __version__
from .converter import ConversionError, convert, log_file_path, setup_logging


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="pdf2excel",
        description="Convert PDF files to Excel (.xlsx), repairing problems automatically.",
    )
    p.add_argument("pdfs", nargs="+", help="PDF file(s) or folder(s) of PDFs")
    p.add_argument("-o", "--output", help="output .xlsx file (single input) or folder")
    p.add_argument("--single-sheet", action="store_true",
                   help="put all pages on one sheet instead of one sheet per page")
    p.add_argument("--password", help="password for encrypted PDFs")
    p.add_argument("--no-ocr", action="store_true", help="skip OCR on scanned pages")
    p.add_argument("-q", "--quiet", action="store_true")
    p.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return p


def expand_inputs(items) -> list:
    files = []
    for item in items:
        path = Path(item).expanduser()
        if path.is_dir():
            files += sorted(p for p in path.iterdir() if p.suffix.lower() == ".pdf")
        else:
            files.append(path)
    return files


def main(argv=None) -> int:
    args = build_parser().parse_args(argv)
    setup_logging(verbose=False)
    files = expand_inputs(args.pdfs)
    if not files:
        print("No PDF files found.", file=sys.stderr)
        return 2

    out_arg = Path(args.output).expanduser() if args.output else None
    interactive = sys.stdin is not None and sys.stdin.isatty()

    live = sys.stdout is not None and sys.stdout.isatty() and not args.quiet

    def ask_password(attempt: int):
        if not interactive:
            return None
        prompt = "Password: " if attempt == 1 else "Wrong password, try again: "
        return getpass.getpass(prompt)

    failures = 0
    for pdf in files:
        if out_arg is None:
            out = None
        elif len(files) == 1 and out_arg.suffix.lower() == ".xlsx":
            out = out_arg
        else:
            out = out_arg / (pdf.stem + ".xlsx")

        def progress(done, total, msg):
            if live:
                print(f"\r  {msg}".ljust(60), end="", flush=True)

        if not args.quiet:
            print(f"{pdf.name}:")
        try:
            report = convert(pdf, out, password=args.password, password_callback=ask_password,
                             single_sheet=args.single_sheet, ocr=not args.no_ocr,
                             progress=progress)
        except ConversionError as exc:
            failures += 1
            print(f"\n  FAILED: {exc}", file=sys.stderr)
            continue
        if not args.quiet:
            print(("\r" + " " * 60 + "\r" if live else "") + "\n".join("  " + l for l in report.summary().splitlines()))
    if failures:
        print(f"\n{failures} file(s) failed. Log: {log_file_path()}", file=sys.stderr)
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
