"""Compare two Excel workbooks by sheet order, dimensions, and cell values."""

from __future__ import annotations

import argparse
import json
import math
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


def normalize(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, float) and math.isnan(value):
        return "NaN"
    return value


def values_equal(left: Any, right: Any, tolerance: float) -> bool:
    if left == right:
        return True
    if isinstance(left, (int, float)) and isinstance(right, (int, float)):
        if math.isnan(float(left)) and math.isnan(float(right)):
            return True
        return abs(float(left) - float(right)) <= tolerance
    return False


def compare(
    left_path: Path,
    right_path: Path,
    tolerance: float,
    max_mismatches: int,
    ignore_sheets: set[str] | None = None,
) -> dict[str, Any]:
    left_wb = load_workbook(left_path, read_only=False, data_only=False)
    right_wb = load_workbook(right_path, read_only=False, data_only=False)
    ignore_sheets = ignore_sheets or set()
    left_sheets = [sheet for sheet in left_wb.sheetnames if sheet not in ignore_sheets]
    right_sheets = [sheet for sheet in right_wb.sheetnames if sheet not in ignore_sheets]
    result: dict[str, Any] = {
        "left": str(left_path),
        "right": str(right_path),
        "status": "matched",
        "left_sheets": left_sheets,
        "right_sheets": right_sheets,
        "compared_cells": 0,
        "mismatch_count": 0,
        "first_mismatches": [],
    }
    if left_sheets != right_sheets:
        result["status"] = "sheet_mismatch"
        return result

    for sheet in left_sheets:
        left_ws = left_wb[sheet]
        right_ws = right_wb[sheet]
        if (left_ws.max_row, left_ws.max_column) != (right_ws.max_row, right_ws.max_column):
            result["status"] = "dimension_mismatch"
            result["dimension_mismatch"] = {
                "sheet": sheet,
                "left": [left_ws.max_row, left_ws.max_column],
                "right": [right_ws.max_row, right_ws.max_column],
            }
            return result
        for left_row, right_row in zip(left_ws.iter_rows(), right_ws.iter_rows()):
            for left_cell, right_cell in zip(left_row, right_row):
                result["compared_cells"] += 1
                left_value = normalize(left_cell.value)
                right_value = normalize(right_cell.value)
                if values_equal(left_value, right_value, tolerance):
                    continue
                result["mismatch_count"] += 1
                if len(result["first_mismatches"]) < max_mismatches:
                    result["first_mismatches"].append(
                        {
                            "sheet": sheet,
                            "cell": left_cell.coordinate,
                            "left": repr(left_value),
                            "right": repr(right_value),
                        }
                    )
    if result["mismatch_count"]:
        result["status"] = "value_mismatch"
    return result


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--left", type=Path, required=True)
    parser.add_argument("--right", type=Path, required=True)
    parser.add_argument("--report", type=Path)
    parser.add_argument("--tol", type=float, default=1e-10)
    parser.add_argument("--max-mismatches", type=int, default=30)
    parser.add_argument("--ignore-sheet", action="append", default=[])
    args = parser.parse_args()

    result = compare(
        args.left.resolve(),
        args.right.resolve(),
        args.tol,
        args.max_mismatches,
        set(args.ignore_sheet),
    )
    text = json.dumps(result, ensure_ascii=False, indent=2)
    print(text)
    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(text, encoding="utf-8")
    if result["status"] != "matched":
        raise SystemExit(1)


if __name__ == "__main__":
    main()
