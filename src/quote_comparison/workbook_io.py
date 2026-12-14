# =============================================================================
# Project     : Supplier Quote Comparison
# File        : workbook_io.py
# Description : Saves workbooks safely and opens them in the default application.
# Author      : Mohamed Nabel
# GitHub      : https://github.com/mohamednabel91
# Copyright   : (c) 2026 Mohamed Nabel
# =============================================================================

"""Saves workbooks safely and opens them in the default application."""

import os
from itertools import count
from pathlib import Path


def _save_workbook(workbook, filename, *, unique=True):
    """Reserve a new file, optionally trying a numbered name on collision."""
    base = Path(filename)
    for suffix in count() if unique else (0,):
        path = base.with_stem(f"{base.stem}_{suffix}") if suffix else base
        try:
            try:
                stream = path.open("xb")
            except FileExistsError:
                if unique:
                    continue
                raise
            try:
                with stream:
                    workbook.save(stream)
            except BaseException:
                try:
                    path.unlink(missing_ok=True)
                except OSError as cleanup_error:
                    print(f"Could not remove incomplete file '{path}': {cleanup_error}")
                raise
        except FileExistsError:
            raise
        except OSError as error:
            raise OSError(
                f"Could not save '{path}': {error}. "
                "Check folder permissions and free disk space, then try again."
            ) from error
        return str(path)


def open_workbook(filename):
    """Open a file in its default app (Excel on Windows)."""
    open_file = getattr(os, "startfile", None)
    try:
        if open_file is None:
            raise OSError("Opening files is not supported on this system")
        open_file(filename)
    except OSError:
        print(f"Open the file manually: {filename}")
