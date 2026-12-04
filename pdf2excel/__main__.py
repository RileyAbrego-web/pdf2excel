"""Entry point: no arguments (or only file paths, e.g. 'Open with…') -> window;
options such as -o/--single-sheet or a terminal session -> command line."""

import sys


def main() -> int:
    import multiprocessing
    multiprocessing.freeze_support()
    args = sys.argv[1:]
    wants_cli = any(a.startswith("-") for a in args) or (
        args and sys.stdout is not None and sys.stdout.isatty())
    if not wants_cli:
        try:
            from .gui import main as gui_main
            return gui_main(args)
        except ImportError:
            if not args:
                print("No GUI available on this system. Usage: pdf2excel file.pdf", file=sys.stderr)
                return 2
    from .cli import main as cli_main
    return cli_main(args)


if __name__ == "__main__":
    sys.exit(main())
