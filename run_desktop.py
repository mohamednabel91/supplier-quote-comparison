# =============================================================================
# Project     : Supplier Quote Comparison
# File        : run_desktop.py
# Description : Starts the optional PySide6 desktop interface.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Starts the optional PySide6 desktop interface."""

import sys
from importlib.util import find_spec
from pathlib import Path


def main():
    sys.path.insert(0, str(Path(__file__).resolve().parent / "src"))
    if find_spec("PySide6") is None:
        print(
            "PySide6 is missing. Run: python -m pip install -r requirements-gui.txt",
            file=sys.stderr,
        )
        return 1
    from quote_comparison.desktop_ui import main as run_desktop

    return run_desktop()


if __name__ == "__main__":
    raise SystemExit(main())
