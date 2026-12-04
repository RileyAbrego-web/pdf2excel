"""Build a standalone app for the current OS with PyInstaller.

    pip install -r requirements-dev.txt
    python build.py

Output: dist/PDF2Excel(.exe | .app | binary). Installers are made by
packaging/ scripts (see README) or automatically by GitHub Actions.
"""
import sys
import PyInstaller.__main__

args = [
    "run.py",
    "--name=PDF2Excel",
    "--noconfirm",
    "--clean",
    "--windowed",
    "--collect-data=pdfminer",     # font metrics/cmaps used for text decoding
    "--collect-binaries=pypdfium2_raw",
    "--collect-data=pypdfium2_raw",
    "--hidden-import=pypdfium2_raw",
]
if sys.platform == "darwin":
    args += ["--osx-bundle-identifier=com.pdf2excel.app"]
else:
    args += ["--onefile"]

PyInstaller.__main__.run(args)
