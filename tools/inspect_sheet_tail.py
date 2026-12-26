"""Inspect values and styles in selected tail rows of a sheet."""

from __future__ import annotations

import argparse
import json
from pathlib import Path

from openpyxl import load_workbook


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("workbook", type=Path)
    parser.add_argument("sheet")
    parser.add_argument("--rows", default="45,46,47")
    args = parser.parse_args()

    wb = load_workbook(args.workbook, read_only=False, data_only=False)
    ws = wb[args.sheet]
    print(json.dumps({"rows": ws.max_row, "cols": ws.max_column}, ensure_ascii=False))
    for row_idx in [int(item) for item in args.rows.split(",") if item]:
        values = []
        styled = []
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row_idx, col_idx)
            if cell.value is not None:
                values.append([col_idx, repr(cell.value)])
            if cell.has_style:
                styled.append(col_idx)
        print(
            json.dumps(
                {
                    "row": row_idx,
                    "values": values[:50],
                    "value_count": len(values),
                    "styled_count": len(styled),
                    "first_styled_cols": styled[:20],
                    "height": ws.row_dimensions[row_idx].height,
                },
                ensure_ascii=False,
            )
        )


if __name__ == "__main__":
    main()
