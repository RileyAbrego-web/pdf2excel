"""Launcher used by PyInstaller and for running from source: python run.py"""
import multiprocessing
import sys

if __name__ == "__main__":
    multiprocessing.freeze_support()  # lets the packaged app start its worker processes
    from pdf2excel.__main__ import main
    sys.exit(main())
