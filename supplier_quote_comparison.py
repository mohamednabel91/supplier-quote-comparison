#!/usr/bin/env python3
# =============================================================================
# Project     : Supplier Quote Comparison
# File        : supplier_quote_comparison.py
# Description : Runs the Supplier Quote Comparison command-line tool.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Runs the Supplier Quote Comparison command-line tool."""

import sys
from pathlib import Path

if __name__ == "__main__":
    sys.path.insert(0, str(Path(__file__).resolve().parent / "src"))
    from quote_comparison import cli

    cli.main()
