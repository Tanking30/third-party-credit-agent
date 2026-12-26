from __future__ import annotations

import argparse
from collections import Counter
from datetime import datetime
from pathlib import Path
import re
import sys
from typing import Any

import yaml
from openpyxl import load_workbook


REQUIRED_SHEETS = [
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

GAIN_SHEETS = [name for name in REQUIRED_SHEETS if "增益" in name]
PORTRAIT_SHEETS = ["画像", "画像24"]
CROSS_SHEETS = ["api 交叉分析", "信息流 交叉分析", "APP 交叉分析"]
GENERIC_SCORE_RE = re.compile(r"(?<![A-Za-z0-9_])score(?:[1-9]|1[0-9])(?:_\d+)?(?![A-Za-z0-9_])")
MOB_RE = re.compile(r"^mob\d+_30$")


def main() -> int:
    parser = argparse.ArgumentParser(description="QA standard third-party credit test report.")
    parser.add_argument("--config", required=True, help="YAML config path.")
    parser.add_argument("--report", help="Generated merged report path.")
    parser.add_argument("--output", help="Markdown QA output path.")
    args = parser.parse_args()

    config_path = Path(args.config).resolve()
    config = _load_yaml(config_path)
    task_name = str(config.get("task", {}).get("task_name") or config_path.stem)
    output_dir = _resolve_config_path(config_path, config.get("paths", {}).get("output_dir", "."))
    report_path = Path(args.report).resolve() if args.report else output_dir / "report" / f"{task_name}_三方测试报告.xlsx"
    qa_path = Path(args.output).resolve() if args.output else output_dir / "report" / f"{task_name}_报告QA检查.md"

    checks: list[dict[str, str]] = []
    _add_check(checks, report_path.exists(), "FAIL", "报告文件存在", str(report_path), "请先运行三方测试生成标准合并报告。")
    if not report_path.exists():
        _write_report(qa_path, config_path, report_path, config, checks)
        return 1

    wb = load_workbook(report_path, data_only=False)
    try:
        _check_sheet_order(wb.sheetnames, checks)
        text_cache = {sheet: _sheet_text(wb[sheet]) for sheet in wb.sheetnames}
        all_text = "\n".join(text_cache.values())
        _check_standard_folder(config, config_path, output_dir, checks)
        _check_score_replacement(config, all_text, checks)
        _check_portrait_sheets(wb, config, text_cache, checks)
        _check_gain_sheets(wb, config, text_cache, checks)
        _check_cross_sheets(wb, config, text_cache, checks)
        _check_output_files(config, output_dir, task_name, checks)
    finally:
        wb.close()

    _write_report(qa_path, config_path, report_path, config, checks)
    print(f"QA report written: {qa_path}")
    return 1 if any(item["status"] == "FAIL" for item in checks) else 0


def _load_yaml(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8") as file:
        data = yaml.safe_load(file) or {}
    if not isinstance(data, dict):
        raise ValueError(f"Config root must be a mapping: {path}")
    return data


def _resolve_config_path(config_path: Path, value: Any) -> Path:
    path = Path(str(value))
    if path.is_absolute():
        return path
    return (config_path.parent / path).resolve()


def _add_check(
    checks: list[dict[str, str]],
    passed: bool,
    fail_status: str,
    item: str,
    detail: str = "",
    suggestion: str = "",
) -> None:
    checks.append(
        {
            "status": "PASS" if passed else fail_status,
            "item": item,
            "detail": detail,
            "suggestion": "" if passed else suggestion,
        }
    )


def _check_sheet_order(sheetnames: list[str], checks: list[dict[str, str]]) -> None:
    missing = [name for name in REQUIRED_SHEETS if name not in sheetnames]
    _add_check(
        checks,
        not missing,
        "FAIL",
        "标准 sheet 完整性",
        f"缺失: {missing}" if missing else "16 个标准 sheet 均存在。",
        "检查 standard_reports.style_from_generic、template_path、报告生成是否完整执行。",
    )
    actual_prefix = sheetnames[: len(REQUIRED_SHEETS)]
    wrong_order = actual_prefix != REQUIRED_SHEETS
    _add_check(
        checks,
        not wrong_order,
        "WARN",
        "标准 sheet 顺序",
        f"当前前 {len(REQUIRED_SHEETS)} 个: {actual_prefix}",
        "如需交付标准格式，请按 REQUIRED_SHEETS 顺序输出。",
    )


def _check_standard_folder(
    config: dict[str, Any],
    config_path: Path,
    output_dir: Path,
    checks: list[dict[str, str]],
) -> None:
    report_cfg = config.get("standard_reports", {}) or {}
    folder_name = report_cfg.get("folder_name")
    if not folder_name:
        _add_check(checks, False, "WARN", "标准明细文件夹配置", "未配置 folder_name。", "建议配置 standard_reports.folder_name。")
        return
    folder = output_dir / "report" / str(folder_name)
    _add_check(
        checks,
        folder.exists(),
        "WARN",
        "标准明细文件夹存在",
        str(folder),
        "检查 standard_reports.folder_name 或报告生成逻辑。",
    )


def _check_score_replacement(config: dict[str, Any], all_text: str, checks: list[dict[str, str]]) -> None:
    target_scores = [str(score) for score in (config.get("score_test", {}) or {}).get("target_scores", [])]
    _add_check(
        checks,
        bool(target_scores),
        "FAIL",
        "target_scores 配置",
        ", ".join(target_scores) if target_scores else "未配置 target_scores。",
        "请在 score_test.target_scores 中配置本次三方分。",
    )
    for score in target_scores:
        _add_check(
            checks,
            score in all_text,
            "WARN",
            f"报告出现三方分 {score}",
            "已找到。" if score in all_text else "未在报告文本中找到。",
            "检查 target_scores 是否真实参与计算，以及报告是否从本次 generic 结果生成。",
        )
    allowed = set(target_scores)
    stale = sorted({match.group(0) for match in GENERIC_SCORE_RE.finditer(all_text) if match.group(0) not in allowed})
    _add_check(
        checks,
        not stale,
        "WARN",
        "历史 score1-scoreN 残留",
        f"发现: {stale}" if stale else "未发现未配置的 score1-scoreN。",
        "检查报告是否复用了旧模板值，或 score_test.target_scores 是否未正确替换。",
    )


def _check_portrait_sheets(
    wb,
    config: dict[str, Any],
    text_cache: dict[str, str],
    checks: list[dict[str, str]],
) -> None:
    portrait_cfg = config.get("portrait", {}) or {}
    label_cols = [str(item) for item in portrait_cfg.get("label_cols", [])]
    profile_cols = [str(item) for item in portrait_cfg.get("profile_cols", [])]
    for sheet in PORTRAIT_SHEETS:
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        header_rows = _portrait_header_rows(ws)
        _add_check(
            checks,
            bool(header_rows),
            "WARN",
            f"{sheet} 表头识别",
            f"识别到表头行: {header_rows}" if header_rows else "未识别到 count 表头行。",
            "检查画像 sheet 是否按 count + score 两行表头生成。",
        )
        wrap_missing = []
        for row_idx in header_rows:
            for check_row in [row_idx, row_idx + 1]:
                if not _row_has_wrap(ws, check_row):
                    wrap_missing.append(check_row)
        _add_check(
            checks,
            not wrap_missing,
            "WARN",
            f"{sheet} 前两行自动换行",
            f"未换行行: {sorted(set(wrap_missing))}" if wrap_missing else "已开启自动换行。",
            "检查 tencent_standard_report 的画像表头 wrap_text 逻辑。",
        )
        sheet_text = text_cache.get(sheet, "")
        missing_labels = [col for col in label_cols if col not in sheet_text]
        _add_check(
            checks,
            not missing_labels,
            "WARN",
            f"{sheet} y 标展示",
            f"缺失: {missing_labels}" if missing_labels else "配置 y 标均出现在画像中。",
            "检查 portrait.label_cols 和输入数据字段。",
        )
        missing_profiles = [col for col in profile_cols if col not in sheet_text]
        _add_check(
            checks,
            not missing_profiles,
            "WARN",
            f"{sheet} 画像字段展示",
            f"缺失: {missing_profiles[:20]}" if missing_profiles else "配置画像字段均出现在画像中。",
            "不存在的画像字段会被跳过；如需展示请确认输入表字段名。",
        )


def _check_gain_sheets(
    wb,
    config: dict[str, Any],
    text_cache: dict[str, str],
    checks: list[dict[str, str]],
) -> None:
    configured_mobs = _configured_gain_mobs(config)
    for sheet in GAIN_SHEETS:
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        sheet_text = text_cache.get(sheet, "")
        required_tokens = ["KS Vintage", "KS 增益", "AUC Vintage", "AUC 增益", "MOB 计数", "MOB COUNT", "MOB BAD COUNT"]
        missing = [token for token in required_tokens if token not in sheet_text]
        _add_check(
            checks,
            not missing,
            "WARN",
            f"{sheet} 增益基础结构",
            f"缺失: {missing}" if missing else "基础结构完整。",
            "检查增益 sheet 写表逻辑和 MOB count 输出。",
        )
        header_rows = _gain_header_rows(ws)
        wrap_missing = [row_idx for row_idx in header_rows if not _row_has_wrap(ws, row_idx)]
        _add_check(
            checks,
            not wrap_missing,
            "WARN",
            f"{sheet} 首行自动换行",
            f"未换行行: {wrap_missing}" if wrap_missing else "已开启自动换行。",
            "检查 tencent_standard_report 的增益表头 wrap_text 逻辑。",
        )
        report_mobs = _mob_headers(ws)
        if configured_mobs:
            unexpected = sorted(report_mobs - set(configured_mobs))
            _add_check(
                checks,
                not unexpected,
                "WARN",
                f"{sheet} MOB 列裁剪",
                f"额外 MOB: {unexpected}" if unexpected else "未发现超出配置的 MOB 列。",
                "检查 standard_reports.gain_mob_cols 或自动 MOB 裁剪逻辑。",
            )


def _check_cross_sheets(
    wb,
    config: dict[str, Any],
    text_cache: dict[str, str],
    checks: list[dict[str, str]],
) -> None:
    target_scores = [str(score) for score in (config.get("score_test", {}) or {}).get("target_scores", [])]
    label_cols = [str(item) for item in (config.get("cross_analysis", {}) or {}).get("label_cols", [])]
    if not label_cols:
        portrait_cfg = config.get("portrait", {}) or {}
        label_cols = [str(item) for item in [portrait_cfg.get("primary_filter_col"), portrait_cfg.get("secondary_filter_col")] if item]
    for sheet in CROSS_SHEETS:
        if sheet not in wb.sheetnames:
            continue
        sheet_text = text_cache.get(sheet, "")
        missing_scores = [score for score in target_scores if score not in sheet_text]
        _add_check(
            checks,
            not missing_scores,
            "WARN",
            f"{sheet} 三方分交叉分析",
            f"缺失: {missing_scores}" if missing_scores else "target_scores 均出现。",
            "检查 cross_analysis 是否按所有 target_scores 生成。",
        )
        missing_labels = [label for label in label_cols if label not in sheet_text]
        _add_check(
            checks,
            not missing_labels,
            "WARN",
            f"{sheet} y 标交叉分析",
            f"缺失: {missing_labels}" if missing_labels else "配置 y 标均出现。",
            "检查 cross_analysis.label_cols 和输入数据字段。",
        )


def _check_output_files(config: dict[str, Any], output_dir: Path, task_name: str, checks: list[dict[str, str]]) -> None:
    expected = [
        output_dir / "report" / f"{task_name}_summary.md",
        output_dir / "data" / "data_all.parquet",
    ]
    for path in expected:
        _add_check(
            checks,
            path.exists(),
            "WARN",
            f"输出产物存在: {path.name}",
            str(path),
            "检查 pipeline 是否完整运行，或输出路径是否被修改。",
        )


def _sheet_text(ws) -> str:
    values = []
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                values.append(str(cell.value))
    return "\n".join(values)


def _portrait_header_rows(ws) -> list[int]:
    rows = []
    for row_idx in range(1, ws.max_row):
        values = [str(ws.cell(row_idx, col_idx).value or "").strip().lower() for col_idx in range(1, ws.max_column + 1)]
        if "count" in values and any(ws.cell(row_idx + 1, col_idx).value is not None for col_idx in range(1, ws.max_column + 1)):
            rows.append(row_idx)
    return rows


def _gain_header_rows(ws) -> list[int]:
    rows = set()
    for row_idx in range(1, ws.max_row + 1):
        current = [str(ws.cell(row_idx, col_idx).value or "").strip().lower() for col_idx in range(1, ws.max_column + 1)]
        next_row = (
            [str(ws.cell(row_idx + 1, col_idx).value or "").strip().lower() for col_idx in range(1, ws.max_column + 1)]
            if row_idx < ws.max_row
            else []
        )
        if "month" in current:
            rows.add(row_idx)
        if "month" in next_row:
            rows.add(row_idx)
    return sorted(rows)


def _row_has_wrap(ws, row_idx: int) -> bool:
    cells = [cell for cell in ws[row_idx] if cell.value is not None]
    return bool(cells) and all(bool(cell.alignment.wrap_text) for cell in cells)


def _mob_headers(ws) -> set[str]:
    result = set()
    for row in ws.iter_rows():
        for cell in row:
            value = str(cell.value or "").strip()
            if MOB_RE.match(value):
                result.add(value)
    return result


def _configured_gain_mobs(config: dict[str, Any]) -> list[str]:
    report_cfg = config.get("standard_reports", {}) or {}
    score_cfg = config.get("score_test", {}) or {}
    configured = report_cfg.get("gain_mob_cols")
    if configured:
        return [str(item) for item in configured]
    return [str(item) for item in score_cfg.get("mob_list", []) if item]


def _write_report(
    output_path: Path,
    config_path: Path,
    report_path: Path,
    config: dict[str, Any],
    checks: list[dict[str, str]],
) -> None:
    output_path.parent.mkdir(parents=True, exist_ok=True)
    counts = Counter(item["status"] for item in checks)
    task_name = str(config.get("task", {}).get("task_name") or "")
    lines = [
        "# 三方测试报告 QA 检查",
        "",
        "## 基本信息",
        "",
        f"- 检查时间：{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"- 任务名称：{task_name}",
        f"- 配置文件：{config_path}",
        f"- 报告文件：{report_path}",
        "",
        "## 结果汇总",
        "",
        f"- PASS：{counts.get('PASS', 0)}",
        f"- WARN：{counts.get('WARN', 0)}",
        f"- FAIL：{counts.get('FAIL', 0)}",
        "",
        "## 检查明细",
        "",
        "| 状态 | 检查项 | 详情 | 修复建议 |",
        "|---|---|---|---|",
    ]
    for item in checks:
        lines.append(
            "| {status} | {item_name} | {detail} | {suggestion} |".format(
                status=item["status"],
                item_name=_escape_md(item["item"]),
                detail=_escape_md(item["detail"]),
                suggestion=_escape_md(item["suggestion"]),
            )
        )
    lines.extend(
        [
            "",
            "## 判定规则",
            "",
            "- `FAIL`：交付前必须修复。",
            "- `WARN`：需要人工确认，通常是配置、字段或样式口径不一致。",
            "- `PASS`：该项检查通过。",
            "",
        ]
    )
    output_path.write_text("\n".join(lines), encoding="utf-8")


def _escape_md(value: str) -> str:
    return str(value or "").replace("|", "\\|").replace("\n", "<br>")


if __name__ == "__main__":
    sys.exit(main())
