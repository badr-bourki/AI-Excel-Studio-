"""Read-only analysis of an uploaded .xlsx. The original is never modified."""
import io
from collections import Counter

from openpyxl import load_workbook

MAX_UPLOAD_BYTES = 10 * 1024 * 1024
ERROR_VALUES = {"#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#N/A", "#NUM!"}


class InvalidWorkbook(ValueError):
    pass


def _header_row(ws) -> int:
    """Row (within the first 5) with the most text cells; our files use row 2."""
    best_row, best_count = 1, -1
    for r in range(1, min(ws.max_row, 5) + 1):
        count = sum(1 for c in ws[r] if isinstance(c.value, str) and c.value.strip())
        if count > best_count:
            best_row, best_count = r, count
    return best_row


def _type_name(value) -> str:
    if value is None or (isinstance(value, str) and not value.strip()):
        return "empty"
    if isinstance(value, bool):
        return "boolean"
    if isinstance(value, (int, float)):
        return "number"
    if hasattr(value, "isoformat") and not isinstance(value, str):
        return "date"
    if isinstance(value, str) and value.startswith("="):
        return "formula"
    return "text"


def analyze_workbook(data: bytes) -> dict:
    if len(data) > MAX_UPLOAD_BYTES:
        raise InvalidWorkbook("file too large (max 10 MB)")
    if not data.startswith(b"PK\x03\x04"):  # xlsx is a zip archive
        raise InvalidWorkbook("not an .xlsx file")
    try:
        wb = load_workbook(io.BytesIO(data), data_only=False, read_only=True)
    except Exception as exc:  # corrupted archive etc.
        raise InvalidWorkbook(f"could not open workbook: {exc}") from exc

    sheets = []
    for ws in wb.worksheets:
        header_r = _header_row(ws)
        headers = [str(c.value).strip() if c.value is not None else f"عمود {i+1}"
                   for i, c in enumerate(ws[header_r])]
        rows = [tuple(c.value for c in row)
                for row in ws.iter_rows(min_row=header_r + 1)]
        def _is_totals_row(r) -> bool:
            first = str(r[0]).strip().lower() if r and r[0] is not None else ""
            return first in ("المجموع", "total", "totaux", "summe", "gesamt")

        non_empty = [r for r in rows if not _is_totals_row(r)
                     and any(v is not None and str(v).strip() != "" for v in r)]
        seen, duplicates = set(), 0
        for row in non_empty:
            key = tuple("" if v is None else str(v).strip() for v in row)
            if key in seen:
                duplicates += 1
            seen.add(key)
        missing = sum(1 for row in non_empty for v in row
                      if v is None or (isinstance(v, str) and not v.strip()))
        formula_errors = sum(1 for row in rows for v in row
                             if isinstance(v, str) and v in ERROR_VALUES)
        columns = []
        for i, header in enumerate(headers):
            types = Counter(_type_name(r[i]) if i < len(r) else "empty"
                            for r in non_empty)
            columns.append({"header": header, "types": dict(types)})
        sheets.append({
            "name": ws.title, "header_row": header_r,
            "data_rows": len(non_empty), "columns_count": len(headers),
            "missing_cells": missing, "duplicate_rows": duplicates,
            "formula_errors": formula_errors, "columns": columns,
        })
    wb.close()
    return {"sheets": sheets, "sheets_count": len(sheets)}
