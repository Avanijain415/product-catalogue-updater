"""Workbook loading (by content, not extension) and header detection."""
from __future__ import annotations

import io
import re
import warnings
from dataclasses import dataclass

import openpyxl

ZIP_MAGIC = b"PK\x03\x04"          # .xlsx / .xlsm (even when misnamed .xls)
OLE_MAGIC = b"\xd0\xcf\x11\xe0"    # legacy binary .xls


class InputError(Exception):
    """A problem with an input file that the user must fix."""


def load_workbook_any(path, data_only: bool = False):
    """Open an Excel file by sniffing its bytes.

    Returns (workbook, fmt) where fmt is 'xlsx' or 'xls'. A legacy .xls is
    converted to an in-memory openpyxl workbook (values only).
    """
    try:
        with open(path, "rb") as fh:
            raw = fh.read()
    except OSError as e:
        raise InputError(f"Cannot open {path}: {e}") from e

    if raw.startswith(ZIP_MAGIC):
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)   # unknown extensions
            return openpyxl.load_workbook(io.BytesIO(raw), data_only=data_only), "xlsx"

    if raw.startswith(OLE_MAGIC):
        try:
            import xlrd
        except ImportError as e:
            raise InputError("Legacy .xls file needs the 'xlrd' package") from e
        book = xlrd.open_workbook(file_contents=raw)
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        for sh in book.sheets():
            ws = wb.create_sheet(sh.name)
            for r in range(sh.nrows):
                ws.append(sh.row_values(r))
        return wb, "xls"

    raise InputError(f"{path} is not an Excel workbook (.xlsx or .xls)")


def norm_header(h) -> str:
    return re.sub(r"[^a-z0-9]", "", str(h or "").lower())


@dataclass
class SheetLayout:
    sheet_name: str
    header_row: int
    cols: dict          # logical field -> 1-based column index
    headers: dict       # logical field -> header text as found


def locate_columns(wb, aliases: dict, required: list, scan_rows: int = 15) -> SheetLayout:
    """Find the sheet and header row that contain every required column.

    Column order and exact header spelling don't matter: each logical field
    has a list of accepted header names in config.json.
    """
    best_missing = None
    for ws in wb.worksheets:
        for r in range(1, min(ws.max_row, scan_rows) + 1):
            found = {norm_header(c.value): (c.column, c.value) for c in ws[r] if c.value is not None}
            cols, headers = {}, {}
            for field, names in aliases.items():
                for n in names:
                    hit = found.get(norm_header(n))
                    if hit and hit[0] not in cols.values():
                        cols[field], headers[field] = hit
                        break
            missing = [f for f in required if f not in cols]
            if not missing:
                return SheetLayout(ws.title, r, cols, headers)
            if best_missing is None or len(missing) < len(best_missing):
                best_missing = missing
    raise InputError(
        "Could not find required columns " + ", ".join(best_missing or required)
        + ". Add the header names you use to 'columns' in config.json."
    )
