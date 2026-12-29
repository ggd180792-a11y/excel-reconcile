"""Entry point for the PyInstaller single-file Windows build.

Double-click -> GUI. Drag two files onto the exe -> reconcile them.
"""
from excel_reconcile.cli import main

if __name__ == "__main__":
    raise SystemExit(main())
