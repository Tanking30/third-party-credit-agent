"""Report generation for Excel and Markdown outputs."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd


def write_excel_report(
    path: str | Path,
    sheets: dict[str, pd.DataFrame],
    nested_sheets: dict[str, dict[str, pd.DataFrame]] | None = None,
) -> Path:
    """Write report tables to Excel with third-party test report styling."""
    output = Path(path)
    output.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
        workbook = writer.book
        formats = _build_formats(workbook)
        all_sheet_names = list(sheets.keys()) + list((nested_sheets or {}).keys())
        _write_contents_sheet(writer, all_sheet_names, formats)
        for sheet_name, df in sheets.items():
            safe_name = _safe_sheet_name(sheet_name)
            worksheet = workbook.add_worksheet(safe_name)
            writer.sheets[safe_name] = worksheet
            _write_sheet_title(worksheet, safe_name, formats)
            _write_dataframe_block(
                worksheet,
                df if df is not None else pd.DataFrame(),
                start_row=3,
                start_col=0,
                title=safe_name,
                formats=formats,
                include_index=False,
            )

        for sheet_name, tables in (nested_sheets or {}).items():
            safe_name = _safe_sheet_name(sheet_name)
            worksheet = workbook.add_worksheet(safe_name)
            writer.sheets[safe_name] = worksheet
            _write_sheet_title(worksheet, safe_name, formats)
            if sheet_name == "测试综述":
                start_row = 2
                for title, df in tables.items():
                    end_row, _ = _write_dataframe_block(
                        worksheet,
                        df if df is not None else pd.DataFrame(),
                        start_row=start_row,
                        start_col=0,
                        title=title,
                        formats=formats,
                        include_index=False,
                    )
                    start_row = end_row + 3
                continue
            start_row = 2
            start_col = 0
            max_height_in_band = 0
            for title, df in tables.items():
                df = df if df is not None else pd.DataFrame()
                table_width = (len(df.columns) if not df.empty else 1) + 1
                header_height = df.columns.nlevels if isinstance(df.columns, pd.MultiIndex) else 1
                table_height = (len(df) if not df.empty else 1) + header_height + 2
                if start_col and start_col + table_width > 68:
                    start_col = 0
                    start_row += max_height_in_band + 3
                    max_height_in_band = 0
                _write_dataframe_block(
                    worksheet,
                    df,
                    start_row=start_row,
                    start_col=start_col,
                    title=title,
                    formats=formats,
                    include_index=sheet_name not in {"画像", "画像24"},
                )
                start_col += table_width + 2
                max_height_in_band = max(max_height_in_band, table_height)
    return output


def write_summary(path: str | Path, summary: dict[str, Any]) -> Path:
    """Write a concise Markdown summary."""
    output = Path(path)
    output.parent.mkdir(parents=True, exist_ok=True)
    lines = [
        f"# {summary.get('task_name', '三方测试')} Summary",
        "",
        f"- 任务类型: `{summary.get('task_type', '')}`",
        f"- 样本量: `{summary.get('rows', 0)}`",
        f"- 拼接命中率: `{summary.get('match_rate', float('nan')):.2%}`",
        f"- 机器初判: **{summary.get('decision', '待判断')}**",
        "",
        "## 关键指标",
        "",
    ]
    metrics = summary.get("key_metrics")
    if isinstance(metrics, pd.DataFrame) and not metrics.empty:
        lines.extend(_dataframe_to_markdown(metrics.head(30)))
    else:
        lines.append("暂无关键指标。")
    lines.extend(["", "## 主要说明", ""])
    for note in summary.get("notes", []):
        lines.append(f"- {note}")
    output.write_text("\n".join(lines), encoding="utf-8")
    return output


def _safe_sheet_name(name: str) -> str:
    invalid = "[]:*?/\\"
    for char in invalid:
        name = name.replace(char, "_")
    return name[:31]


def _build_formats(workbook: Any) -> dict[str, Any]:
    """Create formats inspired by the reference Excel reports."""
    border = 1
    return {
        "cover_title": workbook.add_format(
            {
                "bold": True,
                "font_name": "等线",
                "font_size": 14,
                "font_color": "#FFFFFF",
                "bg_color": "#5B9BD5",
                "align": "center",
                "valign": "vcenter",
            }
        ),
        "section_title": workbook.add_format(
            {
                "bold": True,
                "font_name": "Arial Black",
                "font_size": 14,
                "align": "left",
                "valign": "vcenter",
            }
        ),
        "red_note": workbook.add_format(
            {"font_color": "#FF0000", "font_name": "Calibri", "font_size": 11}
        ),
        "header": workbook.add_format(
            {
                "bold": True,
                "font_name": "Arial",
                "font_size": 11,
                "bg_color": "#CCFFCC",
                "border": border,
                "align": "center",
                "valign": "vcenter",
                "text_wrap": True,
            }
        ),
        "index": workbook.add_format(
            {
                "bold": True,
                "font_name": "Arial",
                "font_size": 11,
                "border": border,
                "align": "right",
                "valign": "vcenter",
            }
        ),
        "text": workbook.add_format(
            {
                "font_name": "Arial Narrow",
                "font_size": 11,
                "border": border,
                "align": "right",
            }
        ),
        "int": workbook.add_format(
            {
                "font_name": "Arial Narrow",
                "font_size": 11,
                "border": border,
                "align": "right",
                "num_format": "#,##0 ;-#,##0 ",
            }
        ),
        "float": workbook.add_format(
            {
                "font_name": "Arial Narrow",
                "font_size": 11,
                "border": border,
                "align": "right",
                "num_format": "0.0000 ;-0.0000 ",
            }
        ),
        "float2": workbook.add_format(
            {
                "font_name": "Arial Narrow",
                "font_size": 11,
                "border": border,
                "align": "right",
                "num_format": "0.00 ;-0.00 ",
            }
        ),
        "pct": workbook.add_format(
            {
                "font_name": "Arial Narrow",
                "font_size": 11,
                "border": border,
                "align": "right",
                "num_format": "0.0% ;-0.0% ",
            }
        ),
        "link": workbook.add_format(
            {
                "font_name": "Arial",
                "font_color": "#0563C1",
                "underline": True,
            }
        ),
        "blank": workbook.add_format({"font_name": "Arial Narrow"}),
    }


def _write_contents_sheet(
    writer: pd.ExcelWriter, sheet_names: list[str], formats: dict[str, Any]
) -> None:
    workbook = writer.book
    worksheet = workbook.add_worksheet("目录")
    writer.sheets["目录"] = worksheet
    worksheet.set_column(0, 0, 34)
    worksheet.set_column(1, 1, 58)
    worksheet.merge_range(1, 0, 1, 7, "三方测试自动化报告", formats["cover_title"])
    worksheet.write(3, 1, "1.测试结果原始报告上传到钉钉共享文件夹", formats["red_note"])
    worksheet.write(4, 1, "2.测试结果总结报告上传到钉钉共享文件夹", formats["red_note"])
    worksheet.merge_range(6, 0, 6, 7, "一.综述", formats["cover_title"])
    worksheet.write(8, 0, "Sheet", formats["header"])
    worksheet.write(8, 1, "说明", formats["header"])
    for idx, sheet_name in enumerate(sheet_names, start=9):
        safe_name = _safe_sheet_name(sheet_name)
        worksheet.write_url(
            idx,
            0,
            f"internal:'{safe_name}'!A1",
            formats["link"],
            string=safe_name,
        )
        worksheet.write(idx, 1, _sheet_description(sheet_name), formats["text"])


def _write_sheet_title(
    worksheet: Any, sheet_name: str, formats: dict[str, Any]
) -> None:
    worksheet.set_zoom(90)
    worksheet.hide_gridlines(2)
    worksheet.set_row(0, 24)
    worksheet.write(0, 0, sheet_name, formats["section_title"])
    worksheet.write_formula(
        0,
        3,
        '=HYPERLINK("#目录!A1","返回目录")',
        formats["link"],
    )
    worksheet.freeze_panes(3, 0)


def _write_dataframe_block(
    worksheet: Any,
    df: pd.DataFrame,
    start_row: int,
    start_col: int,
    title: str,
    formats: dict[str, Any],
    include_index: bool,
) -> tuple[int, int]:
    """Write a styled dataframe block and return end row/col."""
    if isinstance(df.columns, pd.MultiIndex):
        return _write_multiindex_dataframe_block(
            worksheet,
            df,
            start_row=start_row,
            start_col=start_col,
            title=title,
            formats=formats,
        )

    worksheet.write(start_row, start_col, title, formats["section_title"])
    header_row = start_row + 2
    if df is None or df.empty:
        worksheet.write(header_row, start_col, "no data", formats["header"])
        return header_row, start_col

    table = df.copy()
    if include_index:
        index_name = table.index.name or ""
        table = table.reset_index().rename(columns={"index": index_name})

    for col_offset, col_name in enumerate(table.columns):
        worksheet.write(header_row, start_col + col_offset, str(col_name), formats["header"])
        width = max(10, min(24, len(str(col_name)) + 3))
        worksheet.set_column(start_col + col_offset, start_col + col_offset, width)

    for row_offset, (_, row) in enumerate(table.iterrows(), start=1):
        for col_offset, col_name in enumerate(table.columns):
            value = _excel_value(row[col_name])
            fmt = _cell_format(col_name, value, col_offset, formats, include_index)
            if pd.isna(value):
                worksheet.write(header_row + row_offset, start_col + col_offset, "-", fmt)
            else:
                worksheet.write(
                    header_row + row_offset,
                    start_col + col_offset,
                    value,
                    fmt,
                )

    end_row = header_row + len(table)
    end_col = start_col + len(table.columns) - 1
    if end_row > header_row and end_col > start_col:
        worksheet.conditional_format(
            header_row + 1,
            start_col + (1 if include_index else 0),
            end_row,
            end_col,
            {
                "type": "3_color_scale",
                "min_color": "#63BE7B",
                "mid_color": "#FFEB84",
                "max_color": "#F8696B",
            },
        )
    return end_row, end_col


def _write_multiindex_dataframe_block(
    worksheet: Any,
    df: pd.DataFrame,
    start_row: int,
    start_col: int,
    title: str,
    formats: dict[str, Any],
) -> tuple[int, int]:
    """Write a dataframe with multi-row headers and merged metric blocks."""
    worksheet.write(start_row, start_col, title, formats["section_title"])
    header_row = start_row + 2
    if df is None or df.empty:
        worksheet.write(header_row, start_col, "no data", formats["header"])
        return header_row, start_col

    table = df.copy()
    nlevels = table.columns.nlevels
    columns = list(table.columns)

    for level in range(nlevels):
        col_offset = 0
        while col_offset < len(columns):
            value = "" if columns[col_offset][level] is None else str(columns[col_offset][level])
            end_offset = col_offset
            if level == 0 and value:
                while (
                    end_offset + 1 < len(columns)
                    and str(columns[end_offset + 1][level]) == value
                ):
                    end_offset += 1
            if end_offset > col_offset:
                worksheet.merge_range(
                    header_row + level,
                    start_col + col_offset,
                    header_row + level,
                    start_col + end_offset,
                    value,
                    formats["header"],
                )
            else:
                worksheet.write(
                    header_row + level,
                    start_col + col_offset,
                    value,
                    formats["header"],
                )
            col_offset = end_offset + 1

    for col_offset, col_name in enumerate(columns):
        display_name = str(col_name[-1]) if isinstance(col_name, tuple) else str(col_name)
        width = max(8, min(28, len(display_name) + 3))
        worksheet.set_column(start_col + col_offset, start_col + col_offset, width)

    data_start = header_row + nlevels
    for row_offset, (_, row) in enumerate(table.iterrows()):
        row_label = row[columns[0]]
        for col_offset, col_name in enumerate(columns):
            value = row[col_name]
            fmt = _cell_format(col_name, value, col_offset, formats, include_index=False)
            if pd.isna(value):
                worksheet.write(data_start + row_offset, start_col + col_offset, "-", fmt)
            else:
                worksheet.write(
                    data_start + row_offset,
                    start_col + col_offset,
                    _excel_value(value),
                    _portrait_cell_format(col_name, row_label, value, formats, fmt),
                )

    end_row = data_start + len(table) - 1
    end_col = start_col + len(columns) - 1
    _add_multiindex_conditional_formats(
        worksheet,
        columns,
        data_start,
        end_row,
        start_col,
    )
    return end_row, end_col


def _add_multiindex_conditional_formats(
    worksheet: Any,
    columns: list[Any],
    data_start: int,
    end_row: int,
    start_col: int,
) -> None:
    current_metric = None
    group_start = None
    for idx, col_name in enumerate(columns[1:], start=1):
        metric = col_name[0] if isinstance(col_name, tuple) else col_name
        if current_metric is None:
            current_metric = metric
            group_start = idx
        elif metric != current_metric:
            worksheet.conditional_format(
                data_start,
                start_col + group_start,
                end_row,
                start_col + idx - 1,
                {
                    "type": "3_color_scale",
                    "min_color": "#63BE7B",
                    "mid_color": "#FFEB84",
                    "max_color": "#F8696B",
                },
            )
            current_metric = metric
            group_start = idx
    if group_start is not None:
        worksheet.conditional_format(
            data_start,
            start_col + group_start,
            end_row,
            start_col + len(columns) - 1,
            {
                "type": "3_color_scale",
                "min_color": "#63BE7B",
                "mid_color": "#FFEB84",
                "max_color": "#F8696B",
            },
        )


def _cell_format(
    col_name: Any,
    value: Any,
    col_offset: int,
    formats: dict[str, Any],
    include_index: bool,
) -> Any:
    if include_index and col_offset == 0:
        return formats["index"]
    if isinstance(col_name, tuple):
        name = " ".join(str(part).lower() for part in col_name)
    else:
        name = str(col_name).lower()
    if any(key in name for key in ["ks", "auc", "rate", "coverage", "gain", "iv"]):
        return formats["pct"]
    if isinstance(value, (int, np.integer)):
        return formats["int"]
    if isinstance(value, (float, np.floating)):
        return formats["pct"] if -1.5 <= float(value) <= 1.5 else formats["float"]
    return formats["text"]


def _portrait_cell_format(
    col_name: Any,
    row_label: Any,
    value: Any,
    formats: dict[str, Any],
    fallback: Any,
) -> Any:
    if isinstance(col_name, tuple):
        metric = str(col_name[0]).lower()
        if col_name[1] == "bin":
            return formats["index"]
        if metric == "count" and str(row_label).lower() not in {"ks", "auc"}:
            return formats["int"]
        if metric.startswith("mob") or metric.endswith("_cum"):
            return formats["pct"]
        if isinstance(value, (int, float, np.integer, np.floating)):
            return formats["float2"]
    return fallback


def _excel_value(value: Any) -> Any:
    """Convert unsupported Python objects to Excel-safe values."""
    if isinstance(value, (list, tuple, set)):
        return ", ".join(str(item) for item in value)
    if isinstance(value, dict):
        return "; ".join(f"{key}={val}" for key, val in value.items())
    return value


def _sheet_description(sheet_name: str) -> str:
    name = sheet_name.lower()
    if "vintage" in name:
        return "按渠道横向排放 KS/AUC Vintage 与 MOB count 表。"
    if "gain" in name:
        return "组合分相对 benchmark 的 KS/AUC 增益表。"
    if "cross" in name:
        return "benchmark 分箱与三方分/类别交叉分析。"
    if "correlation" in name:
        return "三方分、组合分与 benchmark 相关性。"
    if "quality" in name or "profile" in name:
        return "样本量、覆盖率、缺失率、分布等数据质量检查。"
    return "标准测试结果明细。"


def _dataframe_to_markdown(df: pd.DataFrame) -> list[str]:
    """Render a small dataframe as Markdown without optional dependencies."""
    text_df = df.copy()
    for col in text_df.columns:
        if pd.api.types.is_float_dtype(text_df[col]):
            text_df[col] = text_df[col].map(
                lambda value: "" if pd.isna(value) else f"{value:.4f}"
            )
        else:
            text_df[col] = text_df[col].astype(str)
    headers = [str(col) for col in text_df.columns]
    rows = text_df.astype(str).values.tolist()
    output = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join(["---"] * len(headers)) + " |",
    ]
    for row in rows:
        output.append("| " + " | ".join(row) + " |")
    return output
