"""Double-click this file to open the report menu without a console window.

On Windows `.pyw` files are started with pythonw.exe, so no black terminal
window appears — the desktop picker opens straight away.  On macOS and
Linux it behaves like `python report_gui.py`.
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from report_gui import run  # noqa: E402

if __name__ == "__main__":
    raise SystemExit(0 if run() else 1)
