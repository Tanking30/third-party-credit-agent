"""Print workbook sheet names, dimensions, and top-left cells."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from openpyxl import load_workbook


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("workbook")
    parser.add_argument("--rows", type=int, default=3)
    parser.add_argument("--cols", type=int, default=8)
    args = parser.parse_args()

    path = Path(args.workbook)
    wb = load_workbook(path, read_only=True, data_only=True)
    print(json.dumps({"sheets": wb.sheetnames}, ensure_ascii=False))
    for ws in wb.worksheets:
        preview = []
        for row in range(1, min(ws.max_row, args.rows) + 1):
            preview.append(
                [ws.cell(row, col).value for col in range(1, min(ws.max_column, args.cols) + 1)]
            )
        print(
            json.dumps(
                {
                    "sheet": ws.title,
                    "rows": ws.max_row,
                    "cols": ws.max_column,
                    "preview": preview,
                },
                ensure_ascii=False,
                default=str,
            )
        )


if __name__ == "__main__":
    main()
