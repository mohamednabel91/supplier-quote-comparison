# =============================================================================
# Project     : Supplier Quote Comparison
# File        : test_launcher.py
# Description : Tests the script entry point with closed standard input.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Tests the script entry point with closed standard input."""

import subprocess
import sys
from pathlib import Path


def test_launcher_exits_cleanly_with_closed_stdin(tmp_path):
    launcher = Path(__file__).resolve().parents[1] / "supplier_quote_comparison.py"
    result = subprocess.run(
        [sys.executable, "-X", "utf8", str(launcher)],
        cwd=tmp_path,
        stdin=subprocess.DEVNULL,
        capture_output=True,
        encoding="utf-8",
        timeout=10,
        check=False,
    )

    assert result.returncode == 0
    assert "Choose mode" in result.stdout
    assert result.stdout.endswith("\nExiting.\n")
    assert result.stderr == ""
