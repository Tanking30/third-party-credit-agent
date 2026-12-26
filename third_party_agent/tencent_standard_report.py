"""Tencent-style standard report folder and merged workbook generation."""

from __future__ import annotations

from copy import copy
from datetime import datetime
import math
from pathlib import Path
import re
import shutil
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .progress import progress


STANDARD_FOLDER_NAME = "\u8054\u5408\u6570\u636e\u5efa\u6a21_\u817e\u8baf\u65b0"
DEFAULT_TEMPLATE = (
    Path(__file__).resolve().parents[1]
    / "\u65b0\u5ba224"
    / "\u5206\u6570\u7c7b"
    / "\u817e\u8baf\u8054\u5408\u5efa\u6a21\u62a5\u544a20260424.xlsx"
)

SOURCE_FILES = {
    "score_api": "\u8d44\u4fe1\u6807\u51c6\u4ea7\u54c1\u6d4b\u8bd5_\u65b0\u5ba2_\u589e\u76ca_api_rh_a9mob3_30A9.xlsx",
    "score_xxl": "\u8d44\u4fe1\u6807\u51c6\u4ea7\u54c1\u6d4b\u8bd5_\u65b0\u5ba2_\u589e\u76ca_xxl_rh_a9mob3_30A9.xlsx",
    "score_app": "\u8d44\u4fe1\u6807\u51c6\u4ea7\u54c1\u6d4b\u8bd5_\u65b0\u5ba2_\u589e\u76ca_app_rh_a9mob3_30A9.xlsx",
    "score24_api": "24_lgb_\u8d44\u4fe1\u6807\u51c6\u4ea7\u54c1\u6d4b\u8bd5_\u65b0\u5ba2_\u589e\u76ca_api_rh_a9mob3_30A9.xlsx",
    "score24_xxl": "24_lgb_\u8d44\u4fe1\u6807\u51c6\u4ea7\u54c1\u6d4b\u8bd5_\u65b0\u5ba2_\u589e\u76ca_xxl_rh_a9mob3_30A9.xlsx",
    "score_lr_api": "\u5927\u76d8_lr_\u8d44\u4fe1\u6807\u51c6\u4ea7\u54c1\u6d4b\u8bd5_\u65b0\u5ba2_\u589e\u76ca_api_rh_a9mob3_30A9.xlsx",
    "score_lr_xxl": "\u5927\u76d8_lr_\u8d44\u4fe1\u6807\u51c6\u4ea7\u54c1\u6d4b\u8bd5_\u65b0\u5ba2_\u589e\u76ca_xxl_rh_a9mob3_30A9.xlsx",
    "score_lr_app": "\u5927\u76d8_lr_\u8d44\u4fe1\u6807\u51c6\u4ea7\u54c1\u6d4b\u8bd5_\u65b0\u5ba2_\u589e\u76ca_app_rh_a9mob3_30A9.xlsx",
    "score24_lr_api": "24_lr_\u8d44\u4fe1\u6807\u51c6\u4ea7\u54c1\u6d4b\u8bd5_\u65b0\u5ba2_\u589e\u76ca_api_rh_a9mob3_30A9.xlsx",
    "score24_lr_xxl": "24_lr_\u8d44\u4fe1\u6807\u51c6\u4ea7\u54c1\u6d4b\u8bd5_\u65b0\u5ba2_\u589e\u76ca_xxl_rh_a9mob3_30A9.xlsx",
}

REQUIRED_SOURCE_KEYS = {"score_api", "score_xxl", "score_app", "score24_api", "score24_xxl"}

PORTRAIT_SHEET_API = "API_\u4eba\u5934\u903e\u671fby\u6708\u5206\u7bb1"
PORTRAIT_SHEET_XXL = "\u4fe1\u606f\u6d41_\u4eba\u5934\u903e\u671fby\u6708\u5206\u7bb1"
GAIN_SHEET = "qudao3_Vintage\u5bf9\u6bd4\u5206\u6790"
CROSS_SHEET = "AllBenchmark"


def build_tencent_standard_outputs(
    task_name: str,
    output_dir: str | Path,
    source_report_dir: str | Path,
    template_path: str | Path | None = None,
    include_reference_sheet: bool = True,
    report_folder_name: str | None = None,
    overview_report_path: str | Path | None = None,
    apply_color_scales: bool = True,
) -> dict[str, Path]:
    """Copy raw standard reports and build the merged Tencent workbook.

    Args:
        task_name: Task name used in the merged workbook filename.
        output_dir: Task output directory. Reports are written under
            ``<output_dir>/report``.
        source_report_dir: Folder containing the 10 standard raw report files.
        template_path: Optional Tencent merged workbook template.

    Returns:
        Paths for the copied folder and merged workbook.
    """
    output = Path(output_dir)
    report_output_dir = output / "report"
    copied_report_dir = report_output_dir / (report_folder_name or STANDARD_FOLDER_NAME)
    source_dir = Path(source_report_dir)
    if not source_dir.is_dir():
        raise FileNotFoundError(f"standard report folder not found: {source_dir}")

    progress(f"复制标准报告文件夹: {source_dir} -> {copied_report_dir}")
    copy_report_folder(source_dir, copied_report_dir)
    merged_path = report_output_dir / f"{task_name}_\u4e09\u65b9\u6d4b\u8bd5\u62a5\u544a.xlsx"
    progress(f"生成合并报告工作簿: {merged_path}")
    build_tencent_merged_workbook(
        source_report_dir=copied_report_dir,
        output_path=merged_path,
        template_path=template_path,
        include_reference_sheet=include_reference_sheet,
    )
    if overview_report_path:
        progress("插入通用测试综述 sheet")
        insert_sheet_from_workbook(
            target_path=merged_path,
            source_path=overview_report_path,
            source_sheet="\u6d4b\u8bd5\u7efc\u8ff0",
            target_index=0,
        )
        update_overview_cross_summary(merged_path)
    if apply_color_scales:
        progress("应用报告色阶条件格式")
        apply_report_color_scales(merged_path)
    return {
        "standard_report_dir": copied_report_dir,
        "merged_report_path": merged_path,
    }


def build_kuangshi_style_from_generic(
    generic_report_path: str | Path,
    output_path: str | Path,
    template_path: str | Path,
    config: dict[str, Any],
    apply_color_scales: bool = True,
) -> Path:
    """Build a Kuangshi-layout workbook from the current task's generic results.

    This keeps the manual Kuangshi workbook sheet order and formatting, but all
    values are sourced from the freshly calculated generic report.
    """
    generic_path = Path(generic_report_path)
    output = Path(output_path)
    template = Path(template_path)
    if not generic_path.exists():
        raise FileNotFoundError(f"generic report not found: {generic_path}")
    if not template.exists():
        raise FileNotFoundError(f"Kuangshi style template not found: {template}")

    progress(f"按旷视样式重排本次结果: {output}")
    generic_wb = load_workbook(generic_path, data_only=False)
    template_wb = load_workbook(template, data_only=False)
    wb = Workbook()
    wb.remove(wb.active)

    sheet_names = [
        "测试综述",
        "画像",
        "画像24",
        "api 大盘增益",
        "信息流 大盘增益",
        "APP 大盘增益",
        "api 24增益",
        "信息流 24增益",
        "api 大盘lr增益",
        "信息流 大盘lr增益",
        "APP 大盘lr增益",
        "api 24lr增益",
        "信息流 24lr增益",
        "api 交叉分析",
        "信息流 交叉分析",
        "APP 交叉分析",
    ]
    for sheet_name in sheet_names:
        ws = wb.create_sheet(sheet_name)
        template_name = sheet_name if sheet_name in template_wb.sheetnames else _base_template_name(sheet_name)
        _apply_template_sheet_layout(ws, template_wb, template_name)

    if "测试综述" in generic_wb.sheetnames:
        _paste_values(generic_wb["测试综述"], wb["测试综述"])
    else:
        wb["测试综述"]["A1"] = "测试综述"
    if "画像" in generic_wb.sheetnames:
        _populate_portrait_sheet_from_generic(wb["画像"], generic_wb["画像"])
    if "画像24" in generic_wb.sheetnames:
        _populate_portrait_sheet_from_generic(wb["画像24"], generic_wb["画像24"])

    vintage_tables = _extract_generic_tables(generic_wb["vintage"]) if "vintage" in generic_wb.sheetnames else {}
    gain_tables = _extract_generic_tables(generic_wb["gain"]) if "gain" in generic_wb.sheetnames else {}
    vintage24_tables = (
        _extract_generic_tables(generic_wb["vintage24"])
        if "vintage24" in generic_wb.sheetnames
        else vintage_tables
    )
    gain24_tables = (
        _extract_generic_tables(generic_wb["gain24"])
        if "gain24" in generic_wb.sheetnames
        else gain_tables
    )
    vintage_lr_tables = (
        _extract_generic_tables(generic_wb["vintage_lr"])
        if "vintage_lr" in generic_wb.sheetnames
        else vintage_tables
    )
    gain_lr_tables = (
        _extract_generic_tables(generic_wb["gain_lr"])
        if "gain_lr" in generic_wb.sheetnames
        else gain_tables
    )
    vintage24_lr_tables = (
        _extract_generic_tables(generic_wb["vintage24_lr"])
        if "vintage24_lr" in generic_wb.sheetnames
        else vintage24_tables
    )
    gain24_lr_tables = (
        _extract_generic_tables(generic_wb["gain24_lr"])
        if "gain24_lr" in generic_wb.sheetnames
        else gain24_tables
    )
    cross_tables = _extract_generic_tables(generic_wb["cross"]) if "cross" in generic_wb.sheetnames else {}

    score_cfg = config.get("score_test", {})
    target_scores = [str(item) for item in score_cfg.get("target_scores", [])]
    benchmark_by_channel = score_cfg.get("benchmark_by_channel", {})
    channel_map = {
        "api": "api",
        "信息流": "信息流",
        "APP": "APP自然流量",
    }
    for sheet_name, channel, sheet_vintage_tables, sheet_gain_tables in [
        ("api 大盘增益", "api", vintage_tables, gain_tables),
        ("信息流 大盘增益", "信息流", vintage_tables, gain_tables),
        ("APP 大盘增益", "APP自然流量", vintage_tables, gain_tables),
        ("api 24增益", "api", vintage24_tables, gain24_tables),
        ("信息流 24增益", "信息流", vintage24_tables, gain24_tables),
        ("api 大盘lr增益", "api", vintage_lr_tables, gain_lr_tables),
        ("信息流 大盘lr增益", "信息流", vintage_lr_tables, gain_lr_tables),
        ("APP 大盘lr增益", "APP自然流量", vintage_lr_tables, gain_lr_tables),
        ("api 24lr增益", "api", vintage24_lr_tables, gain24_lr_tables),
        ("信息流 24lr增益", "信息流", vintage24_lr_tables, gain24_lr_tables),
    ]:
        _populate_gain_sheet(
            wb[sheet_name],
            channel=channel,
            target_scores=target_scores,
            benchmark=_benchmark_for_standard_channel(benchmark_by_channel, channel),
            vintage_tables=sheet_vintage_tables,
            gain_tables=sheet_gain_tables,
            mob_cols=_standard_gain_mob_cols(config),
        )

    for sheet_name, channel in [
        ("api 交叉分析", "api"),
        ("信息流 交叉分析", "信息流"),
        ("APP 交叉分析", "APP自然流量"),
    ]:
        benchmark = _benchmark_for_standard_channel(benchmark_by_channel, channel)
        _populate_cross_sheet(
            wb[sheet_name],
            channel=channel,
            benchmark=benchmark,
            target_scores=target_scores,
            cross_tables=cross_tables,
            config=config,
        )

    _apply_report_wrap_text(wb)
    output.parent.mkdir(parents=True, exist_ok=True)
    output = _save_workbook_with_fallback(wb, output)
    if apply_color_scales:
        apply_report_color_scales(output)
    _write_style_source_folder(
        output_path=output,
        generic_wb=generic_wb,
        config=config,
    )
    return output


def _save_workbook_with_fallback(wb: Workbook, output: Path) -> Path:
    """Save workbook, falling back to a timestamped file if the target is open."""
    try:
        wb.save(output)
        return output
    except PermissionError:
        fallback = output.with_name(
            f"{output.stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}{output.suffix}"
        )
        progress(f"目标报告被占用，改写到新文件: {fallback}")
        wb.save(fallback)
        return fallback


def copy_report_folder(source_dir: str | Path, target_dir: str | Path) -> Path:
    """Copy all files from a standard report folder to a task output folder."""
    source = Path(source_dir)
    target = Path(target_dir)
    target.mkdir(parents=True, exist_ok=True)
    if source.resolve() == target.resolve():
        return target

    source_files = {path.relative_to(source) for path in source.rglob("*") if path.is_file()}
    for existing in sorted(target.rglob("*"), reverse=True):
        if existing.is_file() and existing.relative_to(target) not in source_files:
            existing.unlink()
        elif existing.is_dir() and not any(existing.iterdir()):
            existing.rmdir()

    for src in source.rglob("*"):
        rel = src.relative_to(source)
        dst = target / rel
        if src.is_dir():
            dst.mkdir(parents=True, exist_ok=True)
        else:
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, dst)
    return target


def build_tencent_merged_workbook(
    source_report_dir: str | Path,
    output_path: str | Path,
    template_path: str | Path | None = None,
    include_reference_sheet: bool = True,
) -> Path:
    """Merge raw standard report sheets into Tencent summary workbook format."""
    source_dir = Path(source_report_dir)
    output = Path(output_path)
    template = Path(template_path) if template_path else DEFAULT_TEMPLATE

    _validate_sources(source_dir)
    progress(f"校验标准报告源文件完成: {source_dir}")
    template_wb = load_workbook(template) if template.exists() else None

    wb = Workbook()
    wb.remove(wb.active)
    _build_summary_placeholder_sheet(wb, template_wb, source_dir)
    progress("已生成测试综述 sheet")

    _build_portrait_sheet(
        wb,
        target_name="\u753b\u50cf",
        source_dir=source_dir,
        source_file=SOURCE_FILES["score_api"],
        api_start_row=4,
        xxl_start_row=33,
        template_wb=template_wb,
    )
    progress("已生成画像 sheet")
    _build_portrait_sheet(
        wb,
        target_name="\u753b\u50cf24",
        source_dir=source_dir,
        source_file=SOURCE_FILES["score24_api"],
        api_start_row=1,
        xxl_start_row=29,
        template_wb=template_wb,
    )
    progress("已生成画像24 sheet")
    _copy_single_source_sheet(
        wb,
        target_name="api \u5927\u76d8\u589e\u76ca",
        source_path=source_dir / SOURCE_FILES["score_api"],
        source_sheet=GAIN_SHEET,
        template_wb=template_wb,
    )
    progress("已生成 api 大盘增益 sheet")
    _copy_single_source_sheet(
        wb,
        target_name="\u4fe1\u606f\u6d41 \u5927\u76d8\u589e\u76ca",
        source_path=source_dir / SOURCE_FILES["score_xxl"],
        source_sheet=GAIN_SHEET,
        template_wb=template_wb,
    )
    progress("已生成 信息流 大盘增益 sheet")
    _copy_single_source_sheet(
        wb,
        target_name="APP \u5927\u76d8\u589e\u76ca",
        source_path=source_dir / SOURCE_FILES["score_app"],
        source_sheet=GAIN_SHEET,
        template_wb=template_wb,
    )
    progress("已生成 APP 大盘增益 sheet")
    _copy_single_source_sheet(
        wb,
        target_name="api 24\u589e\u76ca",
        source_path=source_dir / SOURCE_FILES["score24_api"],
        source_sheet=GAIN_SHEET,
        template_wb=template_wb,
    )
    progress("已生成 api 24增益 sheet")
    _copy_single_source_sheet(
        wb,
        target_name="\u4fe1\u606f\u6d41 24\u589e\u76ca",
        source_path=source_dir / SOURCE_FILES["score24_xxl"],
        source_sheet=GAIN_SHEET,
        template_wb=template_wb,
    )
    progress("已生成 信息流 24增益 sheet")
    _build_optional_lr_gain_sheets(wb, source_dir, template_wb)
    _build_optional_cross_sheets(wb, source_dir)
    _ensure_required_merged_sheets(wb, template_wb)
    if include_reference_sheet:
        _build_reference_sheet(wb, template_wb)

    _apply_report_wrap_text(wb)
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
    progress(f"合并报告保存完成: {output}")
    return output


def _validate_sources(source_dir: Path) -> None:
    missing = [
        SOURCE_FILES[key]
        for key in sorted(REQUIRED_SOURCE_KEYS)
        if not (source_dir / SOURCE_FILES[key]).exists()
    ]
    if missing:
        raise FileNotFoundError(f"missing standard report files: {missing}")


REQUIRED_MERGED_SHEETS = [
    "测试综述",
    "画像",
    "画像24",
    "api 大盘增益",
    "信息流 大盘增益",
    "APP 大盘增益",
    "api 24增益",
    "信息流 24增益",
    "api 大盘lr增益",
    "信息流 大盘lr增益",
    "APP 大盘lr增益",
    "api 24lr增益",
    "信息流 24lr增益",
    "api 交叉分析",
    "信息流 交叉分析",
    "APP 交叉分析",
]


def _build_summary_placeholder_sheet(
    wb: Workbook,
    template_wb: Workbook | None,
    source_dir: Path,
) -> Worksheet:
    ws = wb.create_sheet("测试综述")
    _apply_template_sheet_layout(ws, template_wb, "测试综述")
    if ws.max_row <= 1 and ws.max_column <= 1 and ws["A1"].value is None:
        ws["A1"] = "测试综述"
    ws["A3"] = "一.综述"
    ws["A5"] = "项目"
    ws["B5"] = "内容"
    rows = [
        ("报告来源", str(source_dir)),
        ("说明", "本汇总报告按标准三方测试版式生成，数值来自当前任务输入数据或配置的标准明细报告。"),
    ]
    for offset, (key, value) in enumerate(rows, start=6):
        ws.cell(offset, 1).value = key
        ws.cell(offset, 2).value = value
    return ws


def _ensure_required_merged_sheets(wb: Workbook, template_wb: Workbook | None) -> None:
    for sheet_name in REQUIRED_MERGED_SHEETS:
        if sheet_name in wb.sheetnames:
            continue
        ws = wb.create_sheet(sheet_name)
        template_name = sheet_name if template_wb and sheet_name in template_wb.sheetnames else _base_template_name(sheet_name)
        _apply_template_sheet_layout(ws, template_wb, template_name)
        ws["A1"] = sheet_name

    for index, sheet_name in enumerate(REQUIRED_MERGED_SHEETS):
        if sheet_name in wb.sheetnames:
            wb._sheets.insert(index, wb._sheets.pop(wb.sheetnames.index(sheet_name)))


def _build_portrait_sheet(
    wb: Workbook,
    target_name: str,
    source_dir: Path,
    source_file: str,
    api_start_row: int,
    xxl_start_row: int,
    template_wb: Workbook | None,
) -> None:
    ws = wb.create_sheet(target_name)
    _apply_template_sheet_layout(ws, template_wb, target_name)
    source_wb = load_workbook(source_dir / source_file)
    max_row = template_wb[target_name].max_row if template_wb and target_name in template_wb.sheetnames else None
    max_col = template_wb[target_name].max_column if template_wb and target_name in template_wb.sheetnames else None
    _paste_sheet(
        source_wb[PORTRAIT_SHEET_API],
        ws,
        start_row=api_start_row,
        start_col=1,
        max_target_row=max_row,
        max_target_col=max_col,
    )
    _paste_sheet(
        source_wb[PORTRAIT_SHEET_XXL],
        ws,
        start_row=xxl_start_row,
        start_col=1,
        max_target_row=max_row,
        max_target_col=max_col,
    )


def _copy_single_source_sheet(
    wb: Workbook,
    target_name: str,
    source_path: Path,
    source_sheet: str,
    template_wb: Workbook | None,
    template_sheet_name: str | None = None,
) -> None:
    ws = wb.create_sheet(target_name)
    template_name = template_sheet_name or target_name
    _apply_template_sheet_layout(ws, template_wb, template_name)
    source_wb = load_workbook(source_path)
    if source_sheet == GAIN_SHEET:
        _paste_gain_sheet(
            source_wb[source_sheet],
            ws,
            template_wb[template_name] if template_wb and template_name in template_wb.sheetnames else None,
        )
        return
    max_row = template_wb[template_name].max_row if template_wb and template_name in template_wb.sheetnames else None
    max_col = template_wb[template_name].max_column if template_wb and template_name in template_wb.sheetnames else None
    _paste_sheet(
        source_wb[source_sheet],
        ws,
        start_row=1,
        start_col=1,
        max_target_row=max_row,
        max_target_col=max_col,
    )


def _build_reference_sheet(wb: Workbook, template_wb: Workbook | None) -> None:
    """Keep the template's extra Sheet1 structure without stale formulas elsewhere."""
    ws = wb.create_sheet("Sheet1")
    if template_wb and "Sheet1" in template_wb.sheetnames:
        _paste_sheet(template_wb["Sheet1"], ws, start_row=1, start_col=1)
    else:
        ws["A1"] = "Tencent merged report"


def _base_template_name(sheet_name: str) -> str:
    if "lr增益" in sheet_name:
        return sheet_name.replace("lr增益", "增益")
    return sheet_name


def _write_style_source_folder(
    output_path: Path,
    generic_wb: Workbook,
    config: dict[str, Any],
) -> Path | None:
    cfg = config.get("standard_reports", {})
    folder_name = cfg.get("folder_name")
    if not folder_name:
        return None
    folder = output_path.parent / str(folder_name)
    folder.mkdir(parents=True, exist_ok=True)

    final_wb = load_workbook(output_path, data_only=False)
    gain_sources = {
        "score_api": "api 大盘增益",
        "score_xxl": "信息流 大盘增益",
        "score_app": "APP 大盘增益",
        "score24_api": "api 24增益",
        "score24_xxl": "信息流 24增益",
        "score_lr_api": "api 大盘lr增益",
        "score_lr_xxl": "信息流 大盘lr增益",
        "score_lr_app": "APP 大盘lr增益",
        "score24_lr_api": "api 24lr增益",
        "score24_lr_xxl": "信息流 24lr增益",
    }
    for source_key, report_sheet in gain_sources.items():
        wb = Workbook()
        wb.remove(wb.active)
        if report_sheet in final_wb.sheetnames:
            _copy_sheet_into_workbook(final_wb[report_sheet], wb, GAIN_SHEET)
        if source_key == "score_api" and "画像" in final_wb.sheetnames:
            _copy_sheet_into_workbook(final_wb["画像"], wb, PORTRAIT_SHEET_API)
            _copy_sheet_into_workbook(final_wb["画像"], wb, PORTRAIT_SHEET_XXL)
        if source_key == "score24_api" and "画像24" in final_wb.sheetnames:
            _copy_sheet_into_workbook(final_wb["画像24"], wb, PORTRAIT_SHEET_API)
            _copy_sheet_into_workbook(final_wb["画像24"], wb, PORTRAIT_SHEET_XXL)
        wb.save(folder / SOURCE_FILES[source_key])

    corr_wb = Workbook()
    corr_wb.remove(corr_wb.active)
    for sheet_name in ["overall_metrics", "correlation", "测试综述"]:
        if sheet_name in generic_wb.sheetnames:
            _copy_sheet_into_workbook(generic_wb[sheet_name], corr_wb, sheet_name)
    corr_wb.save(folder / "corr_iv_新客_新分VS老分资信标准产品测试_新客_增益_.xlsx")

    vintage_wb = Workbook()
    vintage_wb.remove(vintage_wb.active)
    for sheet_name in ["vintage", "gain"]:
        if sheet_name in generic_wb.sheetnames:
            _copy_sheet_into_workbook(generic_wb[sheet_name], vintage_wb, sheet_name)
    vintage_wb.save(folder / "全渠道Vintage汇总.xlsx")

    cross_targets = {
        "api": "api 交叉分析",
        "xxl": "信息流 交叉分析",
        "app": "APP 交叉分析",
    }
    existing_cross_files = sorted(folder.glob("*分段对比*.xlsx"))
    cross_file_by_key = {
        "api": folder / "腾讯分段对比_api.xlsx",
        "xxl": folder / "腾讯分段对比_xxl.xlsx",
        "app": folder / "腾讯分段对比_app.xlsx",
    }
    for idx, key in enumerate(["api", "xxl", "app"]):
        if idx < len(existing_cross_files):
            cross_file_by_key[key] = existing_cross_files[idx]
    for key, report_sheet in cross_targets.items():
        cross_wb = Workbook()
        cross_wb.remove(cross_wb.active)
        if report_sheet in final_wb.sheetnames:
            _copy_sheet_into_workbook(final_wb[report_sheet], cross_wb, CROSS_SHEET)
        cross_wb.save(cross_file_by_key[key])

    progress(f"已同步旷视样式明细报告文件夹: {folder}")
    return folder


def _copy_sheet_into_workbook(source_ws: Worksheet, target_wb: Workbook, target_name: str) -> Worksheet:
    if target_name in target_wb.sheetnames:
        del target_wb[target_name]
    target_ws = target_wb.create_sheet(target_name)
    _paste_sheet(source_ws, target_ws, start_row=1, start_col=1)
    return target_ws


def _benchmark_for_standard_channel(benchmark_by_channel: dict[str, str], channel: str) -> str:
    return (
        benchmark_by_channel.get(channel)
        or benchmark_by_channel.get("APP自然流量" if channel == "APP" else channel)
        or benchmark_by_channel.get("ALL")
        or next(iter(benchmark_by_channel.values()), "")
    )


def _paste_values(
    source_ws: Worksheet,
    target_ws: Worksheet,
    start_row: int = 1,
    start_col: int = 1,
    max_row: int | None = None,
    max_col: int | None = None,
) -> None:
    for row in source_ws.iter_rows():
        for source_cell in row:
            target_row = source_cell.row + start_row - 1
            target_col = source_cell.column + start_col - 1
            if max_row and target_row > max_row:
                continue
            if max_col and target_col > max_col:
                continue
            target_ws.cell(target_row, target_col).value = source_cell.value


def _populate_portrait_sheet_from_generic(target_ws: Worksheet, source_ws: Worksheet) -> None:
    """Populate portrait sheets in the manual Tencent layout from generic tables."""
    tables = _extract_portrait_generic_tables(source_ws)
    if not tables:
        _paste_values(source_ws, target_ws)
        return

    _clear_ranges(target_ws, 1, target_ws.max_row, [(1, target_ws.max_column)])
    if target_ws.title == "画像24":
        blocks = [
            ("api", "API", 1, 2, 3, 4, 5),
            ("信息流", "信息流", 29, 30, 31, 32, 33),
        ]
    else:
        blocks = [
            ("api", "API", 4, 5, 6, 7, 8),
            ("信息流", "信息流", 33, 34, 35, 36, 37),
        ]

    for key, display_name, title_row, date_row, metric_row, score_row, data_row in blocks:
        table = _find_portrait_table(tables, key)
        if not table:
            continue
        target_ws.cell(title_row, 1).value = display_name
        target_ws.cell(title_row, 4).value = "返回目录"
        target_ws.cell(date_row, 1).value = table["date_label"]
        _write_portrait_table_block(
            target_ws=target_ws,
            table=table,
            metric_row=metric_row,
            score_row=score_row,
            data_start_row=data_row,
        )


def _extract_portrait_generic_tables(ws: Worksheet) -> list[dict[str, Any]]:
    tables: list[dict[str, Any]] = []
    for row_idx in range(1, ws.max_row + 1):
        title = ws.cell(row_idx, 1).value
        if not isinstance(title, str) or "~" not in title:
            continue
        header_row = row_idx + 2
        score_row = row_idx + 3
        data_start = row_idx + 4
        if header_row > ws.max_row or score_row > ws.max_row:
            continue

        max_col = 1
        for col_idx in range(1, ws.max_column + 1):
            if _cell_value_with_merged(ws, score_row, col_idx) is not None:
                max_col = col_idx
        if max_col < 2:
            continue

        metrics = [_cell_value_with_merged(ws, header_row, col_idx) for col_idx in range(1, max_col + 1)]
        scores = [_cell_value_with_merged(ws, score_row, col_idx) for col_idx in range(1, max_col + 1)]
        rows: list[list[Any]] = []
        for data_row in range(data_start, ws.max_row + 1):
            row_label = ws.cell(data_row, 1).value
            if row_label is None:
                break
            rows.append([ws.cell(data_row, col_idx).value for col_idx in range(1, max_col + 1)])
        if not rows:
            continue

        channel, date_label = _split_portrait_title(title)
        tables.append(
            {
                "channel": channel,
                "date_label": date_label,
                "metrics": metrics,
                "scores": scores,
                "rows": rows,
                "max_col": max_col,
            }
        )
    return tables


def _split_portrait_title(title: str) -> tuple[str, str]:
    parts = title.split(maxsplit=1)
    if len(parts) == 2:
        return parts[0], parts[1]
    return title, ""


def _find_portrait_table(tables: list[dict[str, Any]], key: str) -> dict[str, Any] | None:
    normalized_key = key.lower()
    for table in tables:
        channel = str(table.get("channel", "")).lower()
        if normalized_key == "api" and channel == "api":
            return table
        if normalized_key == "信息流" and "信息流" in channel:
            return table
    return None


def _write_portrait_table_block(
    target_ws: Worksheet,
    table: dict[str, Any],
    metric_row: int,
    score_row: int,
    data_start_row: int,
) -> None:
    metrics = table["metrics"]
    scores = table["scores"]
    rows = table["rows"]
    max_col = int(table["max_col"])

    # Column 1 is the bin / row-label column. Metric blocks start at B.
    target_ws.cell(metric_row, 1).value = None
    target_ws.cell(score_row, 1).value = None
    metric_style = copy(target_ws.cell(metric_row, 2)._style)
    score_style = copy(target_ws.cell(score_row, 2)._style)
    group_start = 2
    current_metric = metrics[1]
    for col_idx in range(2, max_col + 2):
        next_metric = metrics[col_idx - 1] if col_idx <= max_col else None
        if col_idx == max_col + 1 or next_metric != current_metric:
            group_end = col_idx - 1
            if current_metric not in {None, ""}:
                for style_col in range(group_start, group_end + 1):
                    cell = target_ws.cell(metric_row, style_col)
                    cell._style = copy(metric_style)
                    cell.fill = PatternFill(fill_type="solid", fgColor="CCFFCC")
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                target_ws.cell(metric_row, group_start).value = current_metric
                if group_end > group_start:
                    target_ws.merge_cells(
                        start_row=metric_row,
                        start_column=group_start,
                        end_row=metric_row,
                        end_column=group_end,
                    )
            group_start = col_idx
            current_metric = next_metric

    for col_idx in range(2, max_col + 1):
        cell = target_ws.cell(score_row, col_idx)
        cell._style = copy(score_style)
        cell.fill = PatternFill(fill_type="solid", fgColor="CCFFCC")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.value = scores[col_idx - 1]

    for row_offset, row_values in enumerate(rows):
        target_row = data_start_row + row_offset
        for col_idx, value in enumerate(row_values, start=1):
            cell = target_ws.cell(target_row, col_idx)
            cell.value = value if value is not None else "-"
            metric = metrics[col_idx - 1] if col_idx - 1 < len(metrics) else None
            _set_portrait_number_format(cell, metric, row_values[0], col_idx)


def _set_portrait_number_format(cell, metric: Any, row_label: Any, col_idx: int) -> None:
    if col_idx == 1:
        cell.number_format = "General"
        return
    metric_text = str(metric or "").lower()
    if metric_text == "count":
        cell.number_format = "#,##0\\ ;\\-#,##0\\ "
    elif metric_text.startswith("mob") or metric_text.endswith("_cum"):
        cell.number_format = "0.0%\\ ;\\-0.0%\\ "
    else:
        cell.number_format = "0.00\\ ;\\-0.00\\ "


def _cell_value_with_merged(ws: Worksheet, row_idx: int, col_idx: int) -> Any:
    cell = ws.cell(row_idx, col_idx)
    if cell.value is not None:
        return cell.value
    for merged_range in ws.merged_cells.ranges:
        if (
            merged_range.min_row <= row_idx <= merged_range.max_row
            and merged_range.min_col <= col_idx <= merged_range.max_col
        ):
            return ws.cell(merged_range.min_row, merged_range.min_col).value
    return None


def _extract_generic_tables(ws: Worksheet) -> dict[str, list[list[Any]]]:
    tables: dict[str, list[list[Any]]] = {}
    for row in ws.iter_rows():
        for cell in row:
            title = cell.value
            if not isinstance(title, str) or not title.strip():
                continue
            if title in {ws.title, "month"} or "_X_" not in title and "_" not in title:
                continue
            header_row = cell.row + 2
            data_start = cell.row + 3
            start_col = cell.column + 1
            headers: list[Any] = []
            for col_idx in range(start_col, ws.max_column + 1):
                value = ws.cell(header_row, col_idx).value
                if value is None:
                    break
                headers.append(value)
            if not headers:
                continue

            rows: list[list[Any]] = [headers]
            for row_idx in range(data_start, ws.max_row + 1):
                row_values = [ws.cell(row_idx, start_col + idx).value for idx in range(len(headers))]
                if all(value is None for value in row_values):
                    break
                rows.append(row_values)
            if len(rows) > 1:
                tables[title] = rows
    return tables


def _populate_gain_sheet(
    ws: Worksheet,
    channel: str,
    target_scores: list[str],
    benchmark: str,
    vintage_tables: dict[str, list[list[Any]]],
    gain_tables: dict[str, list[list[Any]]],
    mob_cols: list[str],
) -> None:
    _clear_sheet_values_and_styles(ws)
    ws["A1"] = "qudao3_Vintage对比分析"
    score_blocks = _standard_gain_score_blocks(
        channel=channel,
        target_scores=target_scores,
        benchmark=benchmark,
        vintage_tables=vintage_tables,
    )
    mob_cols = _effective_gain_mob_cols(
        channel=channel,
        score_blocks=score_blocks,
        benchmark=benchmark,
        vintage_tables=vintage_tables,
        gain_tables=gain_tables,
        mob_cols=mob_cols,
    )
    table_width = len(mob_cols) + 1
    start_cols = {
        "ks": 1,
        "ks_gain": table_width + 3,
        "auc": table_width * 2 + 5,
        "auc_gain": table_width * 3 + 7,
        "count": table_width * 4 + 9,
    }
    ws.cell(2, start_cols["ks"]).value = "KS Vintage"
    ws.cell(2, start_cols["ks_gain"]).value = "KS 增益"
    ws.cell(2, start_cols["auc"]).value = "AUC Vintage"
    ws.cell(2, start_cols["auc_gain"]).value = "AUC 增益"
    ws.cell(2, start_cols["count"]).value = "MOB 计数"
    _style_gain_section_titles(ws)

    current_row = 4
    count_table = _slice_standard_table(
        vintage_tables.get(f"{channel}_MOB_COUNT", []),
        ["month", *mob_cols],
    )
    bad_count_table = _slice_standard_table(
        vintage_tables.get(f"{channel}_MOB_BAD_COUNT", []),
        ["month", *mob_cols],
    )
    for idx, score in enumerate(score_blocks):
        is_benchmark = score == benchmark
        ks_table = _slice_standard_table(
            vintage_tables.get(f"{channel}_KS_{score}", []),
            ["month", *mob_cols],
        )
        auc_table = _slice_standard_table(
            vintage_tables.get(f"{channel}_AUC_{score}", []),
            ["month", *mob_cols],
        )
        if is_benchmark:
            ks_gain_table = []
            auc_gain_table = []
        else:
            ks_gain_table = _slice_standard_table(
                gain_tables.get(f"{channel}_KS_GAIN_combo__{channel}__{score}__minus__{benchmark}", []),
                ["month", *mob_cols],
            )
            auc_gain_table = _slice_standard_table(
                gain_tables.get(f"{channel}_AUC_GAIN_combo__{channel}__{score}__minus__{benchmark}", []),
                ["month", *mob_cols],
            )
        _write_standard_table(
            ws,
            title=score,
            table=ks_table,
            start_row=current_row,
            start_col=start_cols["ks"],
        )
        _write_standard_table(
            ws,
            title="" if is_benchmark else f"{score}+A9—{benchmark}",
            table=ks_gain_table,
            start_row=current_row,
            start_col=start_cols["ks_gain"],
        )
        _write_standard_table(
            ws,
            title=score,
            table=auc_table,
            start_row=current_row,
            start_col=start_cols["auc"],
        )
        _write_standard_table(
            ws,
            title="" if is_benchmark else f"{score}+A9—{benchmark}",
            table=auc_gain_table,
            start_row=current_row,
            start_col=start_cols["auc_gain"],
        )
        count_block = count_table if idx == 0 else bad_count_table if idx == 1 else []
        if idx < 2:
            _write_standard_table(
                ws,
                title="MOB COUNT" if idx == 0 else "MOB BAD COUNT",
                table=count_block,
                start_row=current_row,
                start_col=start_cols["count"],
                integer_values=True,
            )
        data_rows = max(
            [
                len(table) - 1
                for table in [
                    ks_table,
                    ks_gain_table,
                    auc_table,
                    auc_gain_table,
                    count_block,
                ]
                if table
            ]
            or [0]
        )
        current_row += max(data_rows, 1) + 4
    _hide_unused_rows_and_columns(ws, last_row=current_row - 1, last_col=start_cols["count"] + table_width - 1)


def _write_standard_table(
    ws: Worksheet,
    title: str,
    table: list[list[Any]],
    start_row: int,
    start_col: int,
    integer_values: bool = False,
) -> None:
    title_cell = ws.cell(start_row, start_col)
    title_cell.value = title
    _style_gain_title_cell(title_cell)
    if not table:
        return
    for col_offset, header in enumerate(table[0]):
        cell = ws.cell(start_row + 1, start_col + col_offset)
        cell.value = header
        _style_gain_header_cell(cell)
    for row_offset, row_values in enumerate(table[1:], start=2):
        for col_offset, value in enumerate(row_values):
            cell = ws.cell(start_row + row_offset, start_col + col_offset)
            cell.value = value
            _style_gain_value_cell(cell, col_offset, integer_values=integer_values)


def _style_gain_section_titles(ws: Worksheet) -> None:
    for row_idx in [1, 2]:
        for cell in ws[row_idx]:
            if cell.value is None:
                continue
            cell.font = Font(name="Arial", bold=True)
            cell.alignment = Alignment(horizontal="left", vertical="center")


def _style_gain_title_cell(cell) -> None:
    if cell.value in (None, ""):
        return
    cell.fill = PatternFill(fill_type="solid", fgColor="FFFF00")
    cell.font = Font(name="Arial", bold=True)
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)


def _style_gain_header_cell(cell) -> None:
    thin = Side(style="thin", color="000000")
    cell.fill = PatternFill(fill_type="solid", fgColor="CCFFCC")
    cell.font = Font(name="Arial", bold=True)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    cell.number_format = "General"


def _style_gain_value_cell(cell, col_offset: int, integer_values: bool = False) -> None:
    thin = Side(style="thin", color="000000")
    cell.font = Font(name="Arial Narrow", bold=False)
    cell.alignment = Alignment(horizontal="right", vertical="center")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    if col_offset == 0:
        cell.number_format = "General"
    elif integer_values:
        cell.number_format = "#,##0\\ ;\\-#,##0\\ "
    else:
        cell.number_format = "0.0%\\ ;\\-0.0%\\ "


def _apply_report_wrap_text(wb: Workbook) -> None:
    """Apply wrap-text to standard portrait and gain table header rows."""
    for ws in wb.worksheets:
        if ws.title in {"画像", "画像24"}:
            _apply_portrait_wrap_text(ws)
        if "增益" in ws.title:
            _apply_gain_wrap_text(ws)


def _apply_portrait_wrap_text(ws: Worksheet) -> None:
    for header_row in range(1, ws.max_row):
        labels = [ws.cell(header_row, col_idx).value for col_idx in range(1, ws.max_column + 1)]
        if not any(str(value or "").strip().lower() == "count" for value in labels):
            continue
        next_row_has_values = any(
            ws.cell(header_row + 1, col_idx).value is not None
            for col_idx in range(1, ws.max_column + 1)
        )
        if not next_row_has_values:
            continue
        _set_row_wrap_text(ws, header_row)
        _set_row_wrap_text(ws, header_row + 1)


def _apply_gain_wrap_text(ws: Worksheet) -> None:
    for row_idx in range(1, ws.max_row + 1):
        row_has_values = any(
            ws.cell(row_idx, col_idx).value is not None for col_idx in range(1, ws.max_column + 1)
        )
        if not row_has_values:
            continue
        next_row_values = (
            [ws.cell(row_idx + 1, col_idx).value for col_idx in range(1, ws.max_column + 1)]
            if row_idx < ws.max_row
            else []
        )
        current_row_values = [
            ws.cell(row_idx, col_idx).value for col_idx in range(1, ws.max_column + 1)
        ]
        next_is_header = any(str(value or "").strip().lower() == "month" for value in next_row_values)
        current_is_header = any(str(value or "").strip().lower() == "month" for value in current_row_values)
        if next_is_header or current_is_header:
            _set_row_wrap_text(ws, row_idx)


def _set_row_wrap_text(ws: Worksheet, row_idx: int) -> None:
    for cell in ws[row_idx]:
        if cell.value is not None:
            _set_cell_wrap_text(cell)


def _set_cell_wrap_text(cell) -> None:
    alignment = copy(cell.alignment)
    alignment.wrap_text = True
    cell.alignment = alignment


def _slice_standard_table(table: list[list[Any]], headers: list[str]) -> list[list[Any]]:
    if not table:
        return []
    source_headers = [str(item) for item in table[0]]
    indexes = [source_headers.index(header) for header in headers if header in source_headers]
    if not indexes:
        return table
    return [[row[idx] if idx < len(row) else None for idx in indexes] for row in table]


def _effective_gain_mob_cols(
    channel: str,
    score_blocks: list[str],
    benchmark: str,
    vintage_tables: dict[str, list[list[Any]]],
    gain_tables: dict[str, list[list[Any]]],
    mob_cols: list[str],
) -> list[str]:
    """Keep only MOB columns that contain data in the current gain report."""
    if not mob_cols:
        return []

    related_tables: list[list[list[Any]]] = []
    for score in score_blocks:
        related_tables.extend(
            [
                vintage_tables.get(f"{channel}_KS_{score}", []),
                vintage_tables.get(f"{channel}_AUC_{score}", []),
            ]
        )
        if score != benchmark:
            related_tables.extend(
                [
                    gain_tables.get(
                        f"{channel}_KS_GAIN_combo__{channel}__{score}__minus__{benchmark}",
                        [],
                    ),
                    gain_tables.get(
                        f"{channel}_AUC_GAIN_combo__{channel}__{score}__minus__{benchmark}",
                        [],
                    ),
                ]
            )

    effective = [
        mob_col
        for mob_col in mob_cols
        if any(_table_column_has_value(table, mob_col) for table in related_tables)
    ]
    return effective or mob_cols[:1]


def _table_column_has_value(table: list[list[Any]], column_name: str) -> bool:
    if not table:
        return False
    headers = [str(item) for item in table[0]]
    if column_name not in headers:
        return False
    col_idx = headers.index(column_name)
    for row in table[1:]:
        if col_idx < len(row) and _is_populated_excel_value(row[col_idx]):
            return True
    return False


def _is_populated_excel_value(value: Any) -> bool:
    if value is None:
        return False
    if isinstance(value, str):
        return value.strip() not in {"", "-", "nan", "NaN", "None"}
    if isinstance(value, float) and math.isnan(value):
        return False
    return True


def _standard_gain_score_blocks(
    channel: str,
    target_scores: list[str],
    benchmark: str,
    vintage_tables: dict[str, list[list[Any]]],
) -> list[str]:
    """Return gain sheet score blocks from actual available Vintage tables."""
    configured = [str(score) for score in target_scores if score]
    available_prefix = f"{channel}_KS_"
    available_scores = [
        key[len(available_prefix) :]
        for key, table in vintage_tables.items()
        if key.startswith(available_prefix) and table
    ]
    ordered = [score for score in configured if score in available_scores]
    for score in available_scores:
        if score not in ordered and not score.startswith("combo__"):
            ordered.append(score)
    if benchmark and benchmark in available_scores and benchmark not in ordered:
        ordered.append(benchmark)
    return ordered


def _standard_gain_mob_cols(config: dict[str, Any]) -> list[str]:
    configured = config.get("standard_reports", {}).get("gain_mob_cols")
    if not configured:
        configured = config.get("score_test", {}).get("mob_list")
    if not configured:
        configured = config.get("portrait", {}).get("label_cols", [])[:4]
    return [str(item) for item in configured]


def _clear_sheet_values_and_styles(ws: Worksheet) -> None:
    for row in ws.iter_rows():
        for cell in row:
            cell.value = None
            cell.number_format = "General"
            cell.fill = PatternFill(fill_type=None)
            cell.border = Border()
            cell.alignment = Alignment()
            cell.font = Font(name="Calibri", size=11)
    ws.conditional_formatting._cf_rules.clear()
    for merged_range in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merged_range))


def _hide_unused_rows_and_columns(ws: Worksheet, last_row: int, last_col: int) -> None:
    if ws.max_column > last_col:
        ws.delete_cols(last_col + 1, ws.max_column - last_col)
    if ws.max_row > last_row:
        ws.delete_rows(last_row + 1, ws.max_row - last_row)


def _populate_cross_sheet(
    ws: Worksheet,
    channel: str,
    benchmark: str,
    target_scores: list[str],
    cross_tables: dict[str, list[list[Any]]],
    config: dict[str, Any],
) -> None:
    _clear_sheet_values_and_styles(ws)
    channel_key = {"api": "a9_api", "信息流": "a9_xxl", "APP自然流量": "a9_app"}.get(channel, channel)
    label_cols = _standard_cross_label_cols(config, channel, benchmark, cross_tables)
    last_row = 2
    last_col = 2
    for label_idx, label_col in enumerate(label_cols):
        start_col = 2 + label_idx * 18
        last_col = max(last_col, start_col + 15)
        ws.cell(2, start_col).value = f"{channel_key}_{label_col}"
        _style_cross_title_cell(ws.cell(2, start_col))
        score_blocks = _standard_cross_score_blocks(
            channel=channel,
            benchmark=benchmark,
            target_scores=target_scores,
            cross_tables=cross_tables,
            label_col=label_col,
        )
        for idx, score in enumerate(score_blocks):
            start_row = 3 + idx * 9
            count = _get_cross_table(cross_tables, channel, benchmark, score, label_col, "count")
            bad_rate = _get_cross_table(cross_tables, channel, benchmark, score, label_col, "bad_rate")
            lift = _get_cross_table(cross_tables, channel, benchmark, score, label_col, "lift")
            if not lift:
                lift = _lift_table(bad_rate)
            _write_cross_block(
                ws,
                score=channel_key if score == benchmark else score,
                benchmark=benchmark,
                metric_label=label_col,
                count=count,
                bad_rate=bad_rate,
                lift=lift,
                start_row=start_row,
                start_col=start_col,
            )
            last_row = max(last_row, start_row + 7)
    _hide_unused_rows_and_columns(ws, last_row=last_row, last_col=last_col)


def _standard_cross_score_blocks(
    channel: str,
    benchmark: str,
    target_scores: list[str],
    cross_tables: dict[str, list[list[Any]]],
    label_col: str,
) -> list[str]:
    """Return cross-analysis score blocks from actual available cross tables."""
    configured = [str(score) for score in target_scores if score]
    available = []
    for key, table in cross_tables.items():
        parsed = _parse_cross_key(key, channel, benchmark)
        if not parsed or not table:
            continue
        score, parsed_label, metric = parsed
        if metric == "count" and parsed_label == label_col:
            available.append(score)
    ordered = []
    if benchmark in available:
        ordered.append(benchmark)
    ordered.extend(score for score in configured if score in available and score not in ordered)
    for score in available:
        if score not in ordered:
            ordered.append(score)
    return ordered


def _standard_cross_label_cols(
    config: dict[str, Any],
    channel: str,
    benchmark: str,
    cross_tables: dict[str, list[list[Any]]],
) -> list[str]:
    configured = (
        config.get("cross_analysis", {}).get("label_cols")
        or config.get("standard_reports", {}).get("cross_label_cols")
    )
    if not configured:
        portrait_cfg = config.get("portrait", {}) or {}
        configured = [
            portrait_cfg.get("primary_filter_col"),
            portrait_cfg.get("secondary_filter_col"),
        ]
    labels = [str(item) for item in configured or [] if item]
    available: list[str] = []
    for key, table in cross_tables.items():
        parsed = _parse_cross_key(key, channel, benchmark)
        if parsed and table:
            _, label_col, metric = parsed
            if metric == "count" and label_col not in available:
                available.append(label_col)
    ordered = [label for label in labels if label in available]
    ordered.extend(label for label in available if label not in ordered)
    return ordered or labels[:1]


def _parse_cross_key(key: str, channel: str, benchmark: str) -> tuple[str, str | None, str] | None:
    prefix = f"{channel}_{benchmark}_X_"
    if not key.startswith(prefix):
        return None
    rest = key[len(prefix) :]
    for metric in ("bad_rate", "bad_count", "count", "lift"):
        suffix = f"_{metric}"
        if not rest.endswith(suffix):
            continue
        body = rest[: -len(suffix)]
        if "_Y_" in body:
            score, label_col = body.rsplit("_Y_", 1)
        else:
            score, label_col = body, None
        return score, label_col, metric
    return None


def _get_cross_table(
    cross_tables: dict[str, list[list[Any]]],
    channel: str,
    benchmark: str,
    score: str,
    label_col: str,
    metric: str,
) -> list[list[Any]]:
    return (
        cross_tables.get(f"{channel}_{benchmark}_X_{score}_Y_{label_col}_{metric}", [])
        or cross_tables.get(f"{channel}_{benchmark}_X_{score}_{metric}", [])
    )


def _write_cross_block(
    ws: Worksheet,
    score: str,
    benchmark: str,
    metric_label: str,
    count: list[list[Any]],
    bad_rate: list[list[Any]],
    lift: list[list[Any]],
    start_row: int,
    start_col: int,
) -> None:
    ws.cell(start_row, start_col).value = score
    _style_cross_title_cell(ws.cell(start_row, start_col))
    ws.cell(start_row + 1, start_col).value = f"{benchmark}_bin5"
    _style_cross_header_cell(ws.cell(start_row + 1, start_col))
    for offset, label in [(1, "order_number"), (6, metric_label), (11, f"{metric_label}_lift")]:
        ws.cell(start_row + 1, start_col + offset).value = label
        if offset in {1, 6, 11}:
            ws.merge_cells(
                start_row=start_row + 1,
                start_column=start_col + offset,
                end_row=start_row + 1,
                end_column=start_col + offset + 4,
            )
            _style_cross_header_cell(ws.cell(start_row + 1, start_col + offset))
        for idx in range(5):
            ws.cell(start_row + 2, start_col + offset + idx).value = idx + 1
            _style_cross_header_cell(ws.cell(start_row + 2, start_col + offset + idx))

    for row_offset in range(5):
        ws.cell(start_row + 3 + row_offset, start_col).value = row_offset
        _style_cross_index_cell(ws.cell(start_row + 3 + row_offset, start_col))
    _write_cross_values(ws, count, start_row + 3, start_col + 1)
    _write_cross_values(ws, bad_rate, start_row + 3, start_col + 6, number_format="0.0%\\ ;\\-0.0%\\ ")
    _write_cross_values(ws, lift, start_row + 3, start_col + 11, number_format="0.00\\ ;\\-0.00\\ ")


def _write_cross_values(
    ws: Worksheet,
    table: list[list[Any]],
    start_row: int,
    start_col: int,
    number_format: str = "#,##0\\ ;\\-#,##0\\ ",
) -> None:
    if not table:
        return
    rows = table[1:6]
    for row_offset, row_values in enumerate(rows):
        for col_offset, value in enumerate(row_values[:5]):
            cell = ws.cell(start_row + row_offset, start_col + col_offset)
            cell.value = value
            _style_cross_value_cell(cell, number_format=number_format)


def _style_cross_title_cell(cell) -> None:
    cell.font = Font(name="Arial Black", size=14, bold=True)
    cell.alignment = Alignment(horizontal="left", vertical="center")


def _style_cross_header_cell(cell) -> None:
    thin = Side(style="thin", color="000000")
    cell.fill = PatternFill(fill_type="solid", fgColor="CCFFCC")
    cell.font = Font(name="Arial", size=11, bold=True)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    cell.number_format = "General"


def _style_cross_index_cell(cell) -> None:
    thin = Side(style="thin", color="000000")
    cell.font = Font(name="Arial", size=11, bold=True)
    cell.alignment = Alignment(horizontal="right", vertical="center")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    cell.number_format = "General"


def _style_cross_value_cell(cell, number_format: str) -> None:
    thin = Side(style="thin", color="000000")
    cell.font = Font(name="Arial Narrow", size=11, bold=False)
    cell.alignment = Alignment(horizontal="right", vertical="center")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    cell.number_format = number_format


def _lift_table(bad_rate: list[list[Any]]) -> list[list[Any]]:
    if not bad_rate:
        return []
    numeric_values: list[float] = []
    for row in bad_rate[1:6]:
        for value in row[:5]:
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                numeric_values.append(float(value))
    if not numeric_values:
        return bad_rate
    base = sum(numeric_values) / len(numeric_values)
    rows = [bad_rate[0]]
    for row in bad_rate[1:]:
        new_row = []
        for value in row[:5]:
            if isinstance(value, (int, float)) and not isinstance(value, bool) and base:
                new_row.append(float(value) / base)
            else:
                new_row.append(value)
        rows.append(new_row)
    return rows


def insert_sheet_from_workbook(
    target_path: str | Path,
    source_path: str | Path,
    source_sheet: str,
    target_index: int = 0,
) -> Path:
    """Copy one sheet from a workbook into another workbook."""
    target = Path(target_path)
    source = Path(source_path)
    if not target.exists() or not source.exists():
        return target

    target_wb = load_workbook(target)
    source_wb = load_workbook(source)
    if source_sheet not in source_wb.sheetnames:
        return target
    if source_sheet in target_wb.sheetnames:
        del target_wb[source_sheet]

    target_ws = target_wb.create_sheet(source_sheet, target_index)
    _paste_sheet(source_wb[source_sheet], target_ws, start_row=1, start_col=1)
    target_wb.save(target)
    return target


def update_overview_cross_summary(path: str | Path) -> Path:
    """Write a compact cross-analysis summary into the overview sheet."""
    output = Path(path)
    wb = load_workbook(output)
    if "\u6d4b\u8bd5\u7efc\u8ff0" not in wb.sheetnames:
        return output

    summaries = _collect_cross_summaries(wb)
    if not summaries:
        return output

    ws = wb["\u6d4b\u8bd5\u7efc\u8ff0"]
    heading_row = None
    for row_idx in range(1, ws.max_row + 1):
        if ws.cell(row_idx, 1).value == "\u56db.\u4ea4\u53c9\u5206\u6790":
            heading_row = row_idx
            break
    if heading_row is None:
        heading_row = ws.max_row + 2
        ws.cell(heading_row, 1).value = "\u56db.\u4ea4\u53c9\u5206\u6790"

    start_row = heading_row + 2
    end_clear = max(ws.max_row, start_row + len(summaries) + 2)
    for row_idx in range(start_row, end_clear + 1):
        for col_idx in range(1, 8):
            ws.cell(row_idx, col_idx).value = None

    headers = [
        "\u6e20\u9053",
        "mob",
        "\u5206\u6570",
        "\u6700\u5927lift",
        "\u6700\u5927lift\u4f4d\u7f6e",
        "\u6700\u5c0flift",
        "\u6700\u5c0flift\u4f4d\u7f6e",
    ]
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(start_row, col_idx)
        cell.value = header
        if ws.max_row >= 31:
            _copy_cell_style(ws.cell(31, min(col_idx, ws.max_column)), cell)

    for row_offset, item in enumerate(summaries, start=1):
        row_idx = start_row + row_offset
        values = [
            item["channel"],
            item["mob"],
            item["score"],
            item["max_lift"],
            item["max_pos"],
            item["min_lift"],
            item["min_pos"],
        ]
        for col_idx, value in enumerate(values, start=1):
            cell = ws.cell(row_idx, col_idx)
            cell.value = value
            if ws.max_row >= 32:
                _copy_cell_style(ws.cell(32, min(col_idx, ws.max_column)), cell)
            if col_idx in {4, 6}:
                cell.number_format = "0.0000"

    wb.save(output)
    return output


def _collect_cross_summaries(wb: Workbook) -> list[dict[str, Any]]:
    summaries: list[dict[str, Any]] = []
    for sheet_name in [
        "api \u4ea4\u53c9\u5206\u6790",
        "\u4fe1\u606f\u6d41 \u4ea4\u53c9\u5206\u6790",
        "APP \u4ea4\u53c9\u5206\u6790",
    ]:
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        channel = sheet_name.replace(" \u4ea4\u53c9\u5206\u6790", "").replace("\u4ea4\u53c9\u5206\u6790", "")
        panel_cols = [
            cell.column
            for cell in ws[2]
            if isinstance(cell.value, str) and cell.value.strip()
        ]
        for panel_col in panel_cols:
            title = str(ws.cell(2, panel_col).value or "")
            match = re.search(r"mob\d+_\d+", title)
            mob = match.group(0) if match else title
            for block_row in range(3, ws.max_row + 1):
                score = ws.cell(block_row, panel_col).value
                next_value = ws.cell(block_row + 1, panel_col).value if block_row < ws.max_row else None
                if not score or "_bin" not in str(next_value or ""):
                    continue
                lift_cells: list[tuple[float, str]] = []
                for row_idx in range(block_row + 3, min(block_row + 8, ws.max_row + 1)):
                    row_bin = ws.cell(row_idx, panel_col).value
                    if not isinstance(row_bin, (int, float)):
                        continue
                    for col_idx in range(panel_col + 11, min(panel_col + 16, ws.max_column + 1)):
                        value = ws.cell(row_idx, col_idx).value
                        if not isinstance(value, (int, float)) or isinstance(value, bool):
                            continue
                        col_bin = ws.cell(block_row + 2, col_idx).value
                        position = f"benchmark={int(row_bin)}, score={col_bin}"
                        lift_cells.append((float(value), position))
                if not lift_cells:
                    continue
                max_lift, max_pos = max(lift_cells, key=lambda item: item[0])
                min_lift, min_pos = min(lift_cells, key=lambda item: item[0])
                summaries.append(
                    {
                        "channel": channel,
                        "mob": mob,
                        "score": str(score),
                        "max_lift": max_lift,
                        "max_pos": max_pos,
                        "min_lift": min_lift,
                        "min_pos": min_pos,
                    }
                )
    return summaries


def apply_report_color_scales(path: str | Path) -> Path:
    """Add three-color scale conditional formatting to numeric report regions."""
    output = Path(path)
    wb = load_workbook(output)
    for ws in wb.worksheets:
        ws.conditional_formatting._cf_rules.clear()
        if ws.title in {"\u76ee\u5f55", "\u6d4b\u8bd5\u7efc\u8ff0"}:
            continue
        if ws.max_row < 5 or ws.max_column < 2:
            continue
        if "\u589e\u76ca" in ws.title:
            ranges = _gain_color_scale_ranges(ws)
        elif ws.title in {"\u753b\u50cf", "\u753b\u50cf24"}:
            ranges = _portrait_color_scale_ranges(ws)
        elif "\u4ea4\u53c9\u5206\u6790" in ws.title:
            ranges = _cross_color_scale_ranges(ws)
        else:
            ranges = [(5, ws.max_row, 2, ws.max_column)]
        for item in ranges:
            if isinstance(item, str):
                cell_range = item
            else:
                min_row, max_row, min_col, max_col = item
                if min_row > ws.max_row or min_col > ws.max_column:
                    continue
                cell_range = (
                    f"{get_column_letter(min_col)}{min_row}:"
                    f"{get_column_letter(min(max_col, ws.max_column))}{min(max_row, ws.max_row)}"
                )
            ws.conditional_formatting.add(
                cell_range,
                ColorScaleRule(
                    start_type="min",
                    start_color="63BE7B",
                    mid_type="percentile",
                    mid_value=50,
                    mid_color="FFEB84",
                    end_type="max",
                    end_color="F8696B",
                ),
            )
    wb.save(output)
    return output


def _portrait_color_scale_ranges(ws: Worksheet) -> list[str]:
    """Return one color-scale range per portrait metric block."""
    ranges: list[str] = []
    for header_row in range(1, ws.max_row):
        headers: list[tuple[int, str]] = []
        for col_idx in range(2, ws.max_column + 1):
            value = ws.cell(header_row, col_idx).value
            if isinstance(value, str) and value.strip():
                headers.append((col_idx, value.strip()))
        if not headers or not any(label.lower() == "count" for _, label in headers):
            continue

        score_row = header_row + 1
        if not any(ws.cell(score_row, col_idx).value is not None for col_idx, _ in headers):
            continue

        data_start = header_row + 2
        data_end = data_start - 1
        for row_idx in range(data_start, ws.max_row + 1):
            row_label = ws.cell(row_idx, 1).value
            if isinstance(row_label, str) and row_label.strip().lower() in {"ks", "auc"}:
                break
            if not isinstance(row_label, (int, float)) or isinstance(row_label, bool):
                break
            data_end = row_idx
        if data_end < data_start:
            continue

        for index, (start_col, label) in enumerate(headers):
            if label.lower() == "count":
                continue
            end_col = (headers[index + 1][0] - 1) if index + 1 < len(headers) else ws.max_column
            ranges.append(
                f"{get_column_letter(start_col)}{data_start}:"
                f"{get_column_letter(end_col)}{data_end}"
            )
    return ranges


def _gain_color_scale_ranges(ws: Worksheet) -> list[str]:
    """Return color-scale ranges for each populated gain/vintage table body."""
    ranges: list[str] = []
    for row_idx in range(1, ws.max_row):
        for col_idx in range(1, ws.max_column + 1):
            if str(ws.cell(row_idx, col_idx).value).strip().lower() != "month":
                continue
            end_col = col_idx
            for scan_col in range(col_idx + 1, ws.max_column + 1):
                if ws.cell(row_idx, scan_col).value in (None, ""):
                    break
                end_col = scan_col
            if end_col <= col_idx:
                continue
            data_start = row_idx + 1
            data_end = data_start - 1
            for scan_row in range(data_start, ws.max_row + 1):
                month_value = ws.cell(scan_row, col_idx).value
                if month_value in (None, ""):
                    break
                data_end = scan_row
            if data_end >= data_start:
                ranges.append(
                    f"{get_column_letter(col_idx + 1)}{data_start}:"
                    f"{get_column_letter(end_col)}{data_end}"
                )
    return ranges


def _cross_color_scale_ranges(ws: Worksheet) -> list[str]:
    """Return one color-scale range per cross-analysis metric sub-block."""
    ranges: list[str] = []
    group_names = {"order_number"}
    for row_idx in range(1, ws.max_row):
        for col_idx in range(1, ws.max_column + 1):
            value = ws.cell(row_idx, col_idx).value
            if isinstance(value, str) and value.startswith("mob"):
                group_names.add(value)

    for header_row in range(1, ws.max_row):
        groups: list[tuple[int, str]] = []
        for col_idx in range(2, ws.max_column + 1):
            value = ws.cell(header_row, col_idx).value
            if isinstance(value, str) and value in group_names:
                groups.append((col_idx, value))
        if not groups:
            continue

        data_start = header_row + 2
        data_end = data_start - 1
        row_label_col = groups[0][0] - 1
        for data_row in range(data_start, min(data_start + 5, ws.max_row + 1)):
            row_label = ws.cell(data_row, row_label_col).value
            if isinstance(row_label, (int, float)) and not isinstance(row_label, bool) and 0 <= int(row_label) <= 4:
                data_end = data_row
                continue
            break
        if data_end < data_start:
            continue

        for index, (start_col, _) in enumerate(groups):
            next_group_col = (groups[index + 1][0] - 1) if index + 1 < len(groups) else ws.max_column
            end_col = start_col
            for col_idx in range(start_col, next_group_col + 1):
                sub_header = ws.cell(header_row + 1, col_idx).value
                if sub_header is None:
                    break
                end_col = col_idx
            ranges.append(
                f"{get_column_letter(start_col)}{data_start}:"
                f"{get_column_letter(end_col)}{data_end}"
            )
    return ranges


def _apply_template_sheet_layout(
    target_ws: Worksheet,
    template_wb: Workbook | None,
    sheet_name: str,
) -> None:
    if not template_wb or sheet_name not in template_wb.sheetnames:
        return
    template_ws = template_wb[sheet_name]
    target_ws.sheet_view.showGridLines = template_ws.sheet_view.showGridLines
    target_ws.freeze_panes = template_ws.freeze_panes
    target_ws.sheet_format = copy(template_ws.sheet_format)
    target_ws.sheet_properties = copy(template_ws.sheet_properties)
    target_ws.page_margins = copy(template_ws.page_margins)
    target_ws.page_setup = copy(template_ws.page_setup)

    for row_idx, dimension in template_ws.row_dimensions.items():
        target_ws.row_dimensions[row_idx].height = dimension.height
        target_ws.row_dimensions[row_idx].hidden = dimension.hidden
    for col_key, dimension in template_ws.column_dimensions.items():
        target_ws.column_dimensions[col_key].width = dimension.width
        target_ws.column_dimensions[col_key].hidden = dimension.hidden

    for row in template_ws.iter_rows():
        for template_cell in row:
            target_cell = target_ws.cell(row=template_cell.row, column=template_cell.column)
            _copy_cell_style(template_cell, target_cell)
            if template_cell.value == "返回目录":
                target_cell.value = template_cell.value
    if template_ws.max_row and template_ws.max_column:
        anchor = target_ws.cell(row=template_ws.max_row, column=template_ws.max_column)
        if not anchor.has_style:
            anchor.fill = PatternFill(fill_type="solid", fgColor="FFFFFF")


def _paste_sheet(
    source_ws: Worksheet,
    target_ws: Worksheet,
    start_row: int,
    start_col: int,
    max_target_row: int | None = None,
    max_target_col: int | None = None,
) -> None:
    row_offset = start_row - 1
    col_offset = start_col - 1
    _copy_dimensions(source_ws, target_ws, row_offset, col_offset)

    for row in source_ws.iter_rows():
        for source_cell in row:
            target_cell = target_ws.cell(
                row=source_cell.row + row_offset,
                column=source_cell.column + col_offset,
            )
            if max_target_row and target_cell.row > max_target_row:
                continue
            if max_target_col and target_cell.column > max_target_col:
                continue
            if source_cell.value is not None:
                target_cell.value = source_cell.value
            _copy_cell_style(source_cell, target_cell)

    for merged_range in source_ws.merged_cells.ranges:
        shifted = _shift_range(str(merged_range), row_offset, col_offset)
        from openpyxl.utils.cell import range_boundaries

        _, _, max_col, max_row = range_boundaries(shifted)
        if max_target_row and max_row > max_target_row:
            continue
        if max_target_col and max_col > max_target_col:
            continue
        if shifted not in {str(item) for item in target_ws.merged_cells.ranges}:
            target_ws.merge_cells(shifted)


def _paste_gain_sheet(
    source_ws: Worksheet,
    target_ws: Worksheet,
    template_ws: Worksheet | None,
) -> None:
    max_row = template_ws.max_row if template_ws else None
    max_col = template_ws.max_column if template_ws else None
    _paste_rows(
        source_ws,
        target_ws,
        source_start_row=1,
        source_end_row=min(source_ws.max_row, max_row or source_ws.max_row),
        target_start_row=1,
        max_target_row=max_row,
        max_target_col=max_col,
    )

    blocks = _gain_blocks(source_ws)
    target_starts = _gain_target_starts(template_ws, [block[0] for block in blocks])
    fallback_start = 6
    _clear_ranges(
        target_ws,
        row_start=4,
        row_end=max_row or target_ws.max_row,
        col_ranges=[(1, 13), (16, 28), (31, 43), (46, 58)],
    )
    for index, (name, source_start, source_end) in enumerate(blocks):
        target_start = target_starts.get(name)
        if target_start is None:
            target_start = fallback_start
            fallback_start += 16
            if index == len(blocks) - 2:
                fallback_start += 2
        _paste_rows_columns(
            source_ws,
            target_ws,
            source_start_row=source_start,
            source_end_row=source_end,
            target_start_row=target_start,
            col_start=1,
            col_end=13,
            max_target_row=max_row,
            max_target_col=max_col,
        )
        _paste_rows_columns(
            source_ws,
            target_ws,
            source_start_row=source_start,
            source_end_row=source_end,
            target_start_row=target_start,
            col_start=31,
            col_end=43,
            max_target_row=max_row,
            max_target_col=max_col,
        )
    for col_start, col_end in [(16, 28), (46, 58)]:
        combo_blocks = _gain_blocks(
            source_ws,
            name_col=col_start,
            predicate=lambda value: "+A9" in str(value),
        )
        combo_starts = _gain_target_starts(
            template_ws,
            [block[0] for block in combo_blocks],
            name_col=col_start,
        )
        combo_fallback_start = 4
        for name, source_start, source_end in combo_blocks:
            target_start = combo_starts.get(name)
            if target_start is None:
                target_start = combo_fallback_start
                combo_fallback_start += 16
            _paste_rows_columns(
                source_ws,
                target_ws,
                source_start_row=source_start,
                source_end_row=source_end,
                target_start_row=target_start,
                col_start=col_start,
                col_end=col_end,
                max_target_row=max_row,
                max_target_col=max_col,
            )


def _build_optional_lr_gain_sheets(
    wb: Workbook,
    source_dir: Path,
    template_wb: Workbook | None,
) -> None:
    lr_sheets = [
        ("score_lr_api", "api \u5927\u76d8lr\u589e\u76ca", "api \u5927\u76d8\u589e\u76ca"),
        ("score_lr_xxl", "\u4fe1\u606f\u6d41 \u5927\u76d8lr\u589e\u76ca", "\u4fe1\u606f\u6d41 \u5927\u76d8\u589e\u76ca"),
        ("score_lr_app", "APP \u5927\u76d8lr\u589e\u76ca", "APP \u5927\u76d8\u589e\u76ca"),
        ("score24_lr_api", "api 24lr\u589e\u76ca", "api 24\u589e\u76ca"),
        ("score24_lr_xxl", "\u4fe1\u606f\u6d41 24lr\u589e\u76ca", "\u4fe1\u606f\u6d41 24\u589e\u76ca"),
    ]
    for source_key, target_name, template_name in lr_sheets:
        source_path = source_dir / SOURCE_FILES[source_key]
        if not source_path.exists():
            continue
        _copy_single_source_sheet(
            wb,
            target_name=target_name,
            source_path=source_path,
            source_sheet=GAIN_SHEET,
            template_wb=template_wb,
            template_sheet_name=template_name,
        )


def _build_optional_cross_sheets(wb: Workbook, source_dir: Path) -> None:
    cross_files = _discover_cross_files(source_dir)
    for key, target_name in [
        ("api", "api \u4ea4\u53c9\u5206\u6790"),
        ("xxl", "\u4fe1\u606f\u6d41 \u4ea4\u53c9\u5206\u6790"),
        ("app", "APP \u4ea4\u53c9\u5206\u6790"),
    ]:
        source_path = cross_files.get(key)
        if not source_path:
            continue
        _copy_single_source_sheet(
            wb,
            target_name=target_name,
            source_path=source_path,
            source_sheet=CROSS_SHEET,
            template_wb=None,
        )


def _discover_cross_files(source_dir: Path) -> dict[str, Path]:
    markers = {
        "a9_api": "api",
        "a9_xxl": "xxl",
        "a9_app": "app",
    }
    discovered: dict[str, Path] = {}
    for path in sorted(source_dir.glob("*\u5206\u6bb5\u5bf9\u6bd4*.xlsx")):
        try:
            source_wb = load_workbook(path, read_only=True, data_only=True)
            if CROSS_SHEET not in source_wb.sheetnames:
                source_wb.close()
                continue
            marker_value = source_wb[CROSS_SHEET]["B2"].value
            source_wb.close()
        except Exception:
            continue
        marker_text = str(marker_value or "")
        for marker, key in markers.items():
            if marker in marker_text and key not in discovered:
                discovered[key] = path
    return discovered


def _clear_ranges(
    target_ws: Worksheet,
    row_start: int,
    row_end: int,
    col_ranges: list[tuple[int, int]],
) -> None:
    for row_idx in range(row_start, row_end + 1):
        for col_start, col_end in col_ranges:
            for col_idx in range(col_start, col_end + 1):
                target_ws.cell(row_idx, col_idx).value = None


def _paste_rows_columns(
    source_ws: Worksheet,
    target_ws: Worksheet,
    source_start_row: int,
    source_end_row: int,
    target_start_row: int,
    col_start: int,
    col_end: int,
    max_target_row: int | None = None,
    max_target_col: int | None = None,
) -> None:
    row_offset = target_start_row - source_start_row
    for row in source_ws.iter_rows(
        min_row=source_start_row,
        max_row=source_end_row,
        min_col=col_start,
        max_col=col_end,
    ):
        for source_cell in row:
            target_cell = target_ws.cell(
                row=source_cell.row + row_offset,
                column=source_cell.column,
            )
            if max_target_row and target_cell.row > max_target_row:
                continue
            if max_target_col and target_cell.column > max_target_col:
                continue
            if source_cell.value is not None:
                target_cell.value = source_cell.value
            _copy_cell_style(source_cell, target_cell)


def _gain_blocks(
    source_ws: Worksheet,
    name_col: int = 1,
    predicate=None,
) -> list[tuple[str, int, int]]:
    starts: list[tuple[str, int]] = []
    for row_idx in range(1, source_ws.max_row):
        name = source_ws.cell(row_idx, name_col).value
        next_value = source_ws.cell(row_idx + 1, name_col).value
        if not name or next_value != "month":
            continue
        if predicate is None:
            keep = "+" not in str(name)
        else:
            keep = predicate(name)
        if keep:
            starts.append((str(name), row_idx))

    blocks: list[tuple[str, int, int]] = []
    for name, start in starts:
        end = start
        for row_idx in range(start, source_ws.max_row + 1):
            if row_idx > start and _row_is_empty(source_ws, row_idx):
                break
            end = row_idx
        blocks.append((name, start, end))
    return blocks


def _gain_target_starts(
    template_ws: Worksheet | None,
    names: list[str],
    name_col: int = 1,
) -> dict[str, int]:
    if template_ws is None:
        return {}
    wanted = set(names)
    starts: dict[str, int] = {}
    for row_idx in range(1, template_ws.max_row + 1):
        value = template_ws.cell(row_idx, name_col).value
        if value in wanted:
            starts[str(value)] = row_idx
    return starts


def _row_is_empty(ws: Worksheet, row_idx: int) -> bool:
    for col_idx in range(1, ws.max_column + 1):
        if ws.cell(row_idx, col_idx).value is not None:
            return False
    return True


def _paste_rows(
    source_ws: Worksheet,
    target_ws: Worksheet,
    source_start_row: int,
    source_end_row: int,
    target_start_row: int,
    max_target_row: int | None = None,
    max_target_col: int | None = None,
) -> None:
    row_offset = target_start_row - source_start_row
    for row in source_ws.iter_rows(min_row=source_start_row, max_row=source_end_row):
        for source_cell in row:
            target_cell = target_ws.cell(
                row=source_cell.row + row_offset,
                column=source_cell.column,
            )
            if max_target_row and target_cell.row > max_target_row:
                continue
            if max_target_col and target_cell.column > max_target_col:
                continue
            if source_cell.value is not None:
                target_cell.value = source_cell.value
            _copy_cell_style(source_cell, target_cell)


def _copy_cell_style(source_cell, target_cell) -> None:
    if source_cell.has_style:
        target_cell._style = copy(source_cell._style)
    if source_cell.number_format:
        target_cell.number_format = source_cell.number_format
    if source_cell.font:
        target_cell.font = copy(source_cell.font)
    if source_cell.fill:
        target_cell.fill = copy(source_cell.fill)
    if source_cell.border:
        target_cell.border = copy(source_cell.border)
    if source_cell.alignment:
        target_cell.alignment = copy(source_cell.alignment)
    if source_cell.protection:
        target_cell.protection = copy(source_cell.protection)
    if source_cell.comment:
        target_cell.comment = copy(source_cell.comment)


def _copy_dimensions(
    source_ws: Worksheet,
    target_ws: Worksheet,
    row_offset: int,
    col_offset: int,
) -> None:
    for row_idx, dimension in source_ws.row_dimensions.items():
        target_ws.row_dimensions[row_idx + row_offset].height = dimension.height
        target_ws.row_dimensions[row_idx + row_offset].hidden = dimension.hidden
    for col_key, dimension in source_ws.column_dimensions.items():
        source_idx = source_ws[col_key + "1"].column
        target_key = get_column_letter(source_idx + col_offset)
        if dimension.width:
            target_ws.column_dimensions[target_key].width = dimension.width
        target_ws.column_dimensions[target_key].hidden = dimension.hidden


def _shift_range(cell_range: str, row_offset: int, col_offset: int) -> str:
    from openpyxl.utils.cell import range_boundaries

    min_col, min_row, max_col, max_row = range_boundaries(cell_range)
    return (
        f"{get_column_letter(min_col + col_offset)}{min_row + row_offset}:"
        f"{get_column_letter(max_col + col_offset)}{max_row + row_offset}"
    )


def maybe_build_tencent_outputs(
    config: dict[str, Any],
    output_dir: str | Path,
    overview_report_path: str | Path | None = None,
) -> dict[str, Path] | None:
    """Build Tencent outputs when configured or when a default folder exists."""
    cfg = config.get("standard_reports", {})
    enabled = cfg.get("enabled")
    if enabled is False:
        return None
    source_dir = _resolve_standard_report_source(config, output_dir)
    if not source_dir.is_dir():
        if enabled:
            raise FileNotFoundError(f"standard report folder not found: {source_dir}")
        return None

    template = _resolve_standard_report_template(config, output_dir)

    effective_cfg = dict(cfg)
    if overview_report_path:
        effective_cfg["_overview_report_path"] = str(overview_report_path)

    return build_tencent_standard_outputs(
        task_name=config["task"]["task_name"],
        output_dir=output_dir,
        source_report_dir=source_dir,
        template_path=template,
        include_reference_sheet=effective_cfg.get("include_reference_sheet", False),
        report_folder_name=_standard_report_folder_name(config, source_dir),
        overview_report_path=effective_cfg.get("_overview_report_path"),
        apply_color_scales=effective_cfg.get("apply_color_scales", True),
    )


def can_build_tencent_outputs(config: dict[str, Any], output_dir: str | Path) -> bool:
    """Return whether a standard report source is configured or auto-discoverable."""
    cfg = config.get("standard_reports", {})
    if cfg.get("enabled") is False:
        return False
    if cfg.get("enabled") is True:
        return True
    return _resolve_standard_report_source(config, output_dir).is_dir()


def _resolve_standard_report_source(config: dict[str, Any], output_dir: str | Path) -> Path:
    cfg = config.get("standard_reports", {})
    report_dir = cfg.get("report_dir")
    if report_dir:
        source_dir = Path(report_dir)
        if not source_dir.is_absolute():
            config_path = Path(config.get("_config_path", ".")).resolve()
            source_dir = (config_path.parent / source_dir).resolve()
        return source_dir

    for candidate in _candidate_standard_report_dirs(config, output_dir):
        if candidate.is_dir() and _has_required_standard_files(candidate):
            return candidate
    return Path(output_dir) / "report" / _standard_report_folder_name(config)


def _candidate_standard_report_dirs(config: dict[str, Any], output_dir: str | Path) -> list[Path]:
    output = Path(output_dir)
    report_output_dir = output / "report"
    folder_name = _standard_report_folder_name(config)
    candidates = [
        report_output_dir / folder_name,
        report_output_dir / STANDARD_FOLDER_NAME,
        output / folder_name,
        output / STANDARD_FOLDER_NAME,
    ]
    if report_output_dir.is_dir():
        candidates.extend(
            path
            for path in sorted(report_output_dir.iterdir())
            if path.is_dir() and "联合数据建模" in path.name
        )
    return list(dict.fromkeys(candidates))


def _has_required_standard_files(path: Path) -> bool:
    return all((path / SOURCE_FILES[key]).exists() for key in REQUIRED_SOURCE_KEYS)


def _resolve_standard_report_template(config: dict[str, Any], output_dir: str | Path) -> Path:
    cfg = config.get("standard_reports", {})
    template_path = cfg.get("template_path")
    if template_path:
        template = Path(template_path)
        if not template.is_absolute():
            config_path = Path(config.get("_config_path", ".")).resolve()
            template = (config_path.parent / template).resolve()
        return template

    report_output_dir = Path(output_dir) / "report"
    if report_output_dir.is_dir():
        task_name = str(config.get("task", {}).get("task_name", ""))
        preferred = sorted(
            report_output_dir.glob(f"{task_name}*分块色阶修正版*_三方测试报告.xlsx"),
            key=lambda item: item.stat().st_mtime,
            reverse=True,
        )
        if preferred:
            return preferred[0]
        preferred = sorted(
            report_output_dir.glob("*分块色阶修正版*_三方测试报告.xlsx"),
            key=lambda item: item.stat().st_mtime,
            reverse=True,
        )
        if preferred:
            return preferred[0]
    return DEFAULT_TEMPLATE


def _standard_report_folder_name(
    config: dict[str, Any], source_dir: Path | None = None
) -> str:
    cfg = config.get("standard_reports", {})
    if cfg.get("folder_name"):
        return str(cfg["folder_name"])
    if source_dir and source_dir.name != STANDARD_FOLDER_NAME:
        return source_dir.name
    task = config.get("task", {})
    company_name = cfg.get("company_name") or task.get("company_name")
    if not company_name:
        task_name = str(task.get("task_name", ""))
        company_name = (
            task_name.replace("_score_test", "")
            .replace("_feature_test", "")
            .replace("_joined_test", "")
            .split("_")[0]
        )
    if company_name:
        return f"{company_name}\u8054\u5408\u6570\u636e\u5efa\u6a21"
    return STANDARD_FOLDER_NAME
