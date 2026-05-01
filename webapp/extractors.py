from __future__ import annotations

import json
import os
import platform
import subprocess
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
import xlrd


class ExtractionError(RuntimeError):
    """Raised when Order control extraction cannot be completed."""


def _skip_sheet(sheet_name: str) -> bool:
    return "FilterDatabase" in sheet_name or "Print_Area" in sheet_name


def _clean_cell_value(value: Any) -> Any:
    if value in ("", None):
        return None
    if isinstance(value, float) and value.is_integer():
        return int(value)
    if isinstance(value, datetime):
        return value.isoformat(sep=" ", timespec="seconds")
    return value


def _trim_empty_tail(cells: list[Any]) -> list[Any]:
    while cells and cells[-1] is None:
        cells.pop()
    return cells


def _write_record(handle, sheet_name: str, source_row: int, cells: list[Any]) -> None:
    record = {
        "sheet_name": sheet_name,
        "source_row": source_row,
        "cells": _trim_empty_tail(cells),
    }
    handle.write(json.dumps(record, ensure_ascii=False, separators=(",", ":")) + "\n")


def _extract_xlsx(source_path: Path, output_jsonl: Path) -> dict[str, Any]:
    workbook = openpyxl.load_workbook(source_path, data_only=True, read_only=True)
    rows = 0
    sheets: list[str] = []
    try:
        with output_jsonl.open("w", encoding="utf-8", newline="\n") as handle:
            for worksheet in workbook.worksheets:
                if _skip_sheet(worksheet.title):
                    continue
                sheets.append(worksheet.title)
                for row_index, row in enumerate(worksheet.iter_rows(values_only=True), start=1):
                    cells = [_clean_cell_value(value) for value in row]
                    _write_record(handle, worksheet.title, row_index, cells)
                    rows += 1
    finally:
        workbook.close()
    return {"method": "openpyxl", "rows": rows, "sheets": sheets}


def _xlrd_cell_value(book: xlrd.book.Book, cell: xlrd.sheet.Cell) -> Any:
    if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
        return None
    if cell.ctype == xlrd.XL_CELL_DATE:
        try:
            return _clean_cell_value(xlrd.xldate_as_datetime(cell.value, book.datemode))
        except (OverflowError, ValueError, xlrd.XLDateError):
            return cell.value
    if cell.ctype == xlrd.XL_CELL_BOOLEAN:
        return bool(cell.value)
    if cell.ctype == xlrd.XL_CELL_ERROR:
        return None
    return _clean_cell_value(cell.value)


def _extract_xls(source_path: Path, output_jsonl: Path) -> dict[str, Any]:
    book = xlrd.open_workbook(str(source_path), on_demand=True)
    rows = 0
    sheets: list[str] = []
    try:
        with output_jsonl.open("w", encoding="utf-8", newline="\n") as handle:
            for sheet_name in book.sheet_names():
                if _skip_sheet(sheet_name):
                    continue
                sheet = book.sheet_by_name(sheet_name)
                sheets.append(sheet_name)
                for row_index in range(sheet.nrows):
                    cells = [
                        _xlrd_cell_value(book, sheet.cell(row_index, col_index))
                        for col_index in range(sheet.ncols)
                    ]
                    _write_record(handle, sheet_name, row_index + 1, cells)
                    rows += 1
    finally:
        book.release_resources()
    return {"method": "xlrd", "rows": rows, "sheets": sheets}


def extract_with_python(source_path: Path, output_jsonl: Path) -> dict[str, Any]:
    output_jsonl.parent.mkdir(parents=True, exist_ok=True)
    suffix = source_path.suffix.lower()
    if suffix == ".xls":
        return _extract_xls(source_path, output_jsonl)
    if suffix in {".xlsx", ".xlsm"}:
        return _extract_xlsx(source_path, output_jsonl)
    raise ExtractionError(f"Unsupported Order control file type: {source_path.suffix}")


def extract_with_oledb(source_path: Path, output_jsonl: Path, root_dir: Path) -> dict[str, Any]:
    script_path = root_dir / "scripts" / "extract_order_control_raw.ps1"
    if not script_path.exists():
        raise ExtractionError(f"OLEDB extractor not found: {script_path}")
    command = [
        "powershell.exe",
        "-ExecutionPolicy",
        "Bypass",
        "-File",
        str(script_path),
        "-SourceXls",
        str(source_path),
        "-OutputJsonl",
        str(output_jsonl),
    ]
    completed = subprocess.run(command, capture_output=True, text=True)
    if completed.returncode != 0:
        message = completed.stderr.strip() or completed.stdout.strip()
        raise ExtractionError(f"OLEDB extraction failed: {message}")
    row_count = 0
    sheets: set[str] = set()
    with output_jsonl.open("r", encoding="utf-8") as handle:
        for line in handle:
            if not line.strip():
                continue
            row_count += 1
            try:
                sheets.add(str(json.loads(line).get("sheet_name", "")))
            except json.JSONDecodeError:
                pass
    return {"method": "oledb-powershell", "rows": row_count, "sheets": sorted(sheets)}


def extract_order_control(source_path: Path, output_jsonl: Path, root_dir: Path) -> dict[str, Any]:
    mode = os.getenv("ORDERFILL_EXTRACTOR", "auto").strip().lower()
    if mode not in {"auto", "python", "oledb"}:
        raise ExtractionError("ORDERFILL_EXTRACTOR must be one of: auto, python, oledb")

    if mode == "oledb":
        return extract_with_oledb(source_path, output_jsonl, root_dir)

    try:
        return extract_with_python(source_path, output_jsonl)
    except Exception as exc:
        fallback_enabled = os.getenv("ORDERFILL_OLEDB_FALLBACK", "").strip().lower() in {
            "1",
            "true",
            "yes",
        }
        if mode == "auto" and fallback_enabled and platform.system().lower() == "windows":
            return extract_with_oledb(source_path, output_jsonl, root_dir)
        raise ExtractionError(str(exc)) from exc
