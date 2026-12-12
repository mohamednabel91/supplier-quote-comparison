# =============================================================================
# Project     : Supplier Quote Comparison
# File        : conftest.py
# Description : Sets up imports for the test suite.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Sets up imports for the test suite."""

import sys
from pathlib import Path

# Put the source directory on the import path for the tests.
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))
