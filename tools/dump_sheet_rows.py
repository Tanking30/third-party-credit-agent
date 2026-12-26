"""Dump non-empty rows from selected columns in an Excel sheet."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from openpyxl import load_workbook


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("workbook", type=Path)
    parser.add_argument("sheet")
    parser.add_argument("--cols", type=int, default=8)
    args = parser.parse_args()

    wb = load_workbook(args.workbook, read_only=True, data_only=True)
    ws = wb[args.sheet]
    print(json.dumps({"workbook": str(args.workbook), "sheet": ws.title, "rows": ws.max_row, "cols": ws.max_column}, ensure_ascii=False))
    for row_idx in range(1, ws.max_row + 1):
        row = [ws.cell(row_idx, col).value for col in range(1, min(args.cols, ws.max_column) + 1)]
        if any(value is not None for value in row):
            print(json.dumps({"row": row_idx, "values": row}, ensure_ascii=False, default=str))


if __name__ == "__main__":
    main()
