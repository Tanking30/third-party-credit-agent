"""Task pipelines."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

from .config import resolve_path
from .amount_overdue import generate_amount_overdue_outputs
from .data import (
    feature_coverage,
    join_data,
    normalize_missing_values,
    profile_data,
    split_by_time,
)
from .io import ensure_dir, read_many_tables, read_table, write_table
from .metrics import (
    benchmark_segment_cross_tables,
    binary_auc,
    binary_ks,
    correlation_matrix,
    iv_table,
    overall_metrics,
    vintage_tables,
)
from .modeling import (
    predict_proba,
    train_feature_score,
    train_score_blender,
    train_score_logistic_blender,
)
from .progress import progress
from .reporting import write_excel_report, write_summary
from .tencent_standard_report import (
    build_kuangshi_style_from_generic,
    can_build_tencent_outputs,
    maybe_build_tencent_outputs,
)


def run_score_pipeline(config: dict[str, Any]) -> dict[str, Any]:
    """Run a score-type third-party test."""
    task = config["task"]
    progress(f"开始分数类三方测试: {task['task_name']}", 1, 10)
    context = _load_context(config)
    data = context["data"]
    progress(f"数据准备完成: rows={len(data)}, cols={len(data.columns)}", 2, 10)
    score_test = config["score_test"]
    split_cfg = config.get("split", {})
    output_dir = ensure_dir(resolve_path(config, config["paths"]["output_dir"]))
    report_dir = ensure_dir(output_dir / "report")
    metrics_dir = ensure_dir(output_dir / "metrics")
    data_dir = ensure_dir(output_dir / "data")

    label_y = task["label_y"]
    time_col = task["time_col"]
    channel_col = task.get("channel_col")
    mob_cols = score_test.get("mob_list") or [label_y]
    target_scores = score_test["target_scores"]
    benchmark_by_channel = score_test["benchmark_by_channel"]
    all_score_cols = sorted(set(target_scores + list(benchmark_by_channel.values())))

    progress("计算数据质量、分数覆盖和相关性", 3, 10)
    quality = profile_data(data, target_scores, mob_cols, channel_col, time_col)
    corr = correlation_matrix(data, all_score_cols).reset_index().rename(columns={"index": "score"})

    progress("按时间切分训练集和 OOT 样本", 4, 10)
    train, _, oot = split_by_time(
        data,
        time_col=time_col,
        train_start=split_cfg.get("train_start", str(data[time_col].min())),
        train_end=split_cfg.get("train_end", str(data[time_col].max())),
        oot_start=split_cfg.get("oot_start"),
        validation_frac=float(split_cfg.get("validation_frac", 0.25)),
        validation_method=str(split_cfg.get("validation_method", "chronological")),
        random_seed=int(split_cfg.get("random_seed", 0)),
    )

    score_summary_frames: list[pd.DataFrame] = []
    vintage_nested: dict[str, pd.DataFrame] = {}
    gain_nested: dict[str, pd.DataFrame] = {}
    vintage24_nested: dict[str, pd.DataFrame] = {}
    gain24_nested: dict[str, pd.DataFrame] = {}
    vintage_lr_nested: dict[str, pd.DataFrame] = {}
    gain_lr_nested: dict[str, pd.DataFrame] = {}
    vintage24_lr_nested: dict[str, pd.DataFrame] = {}
    gain24_lr_nested: dict[str, pd.DataFrame] = {}
    cross_nested: dict[str, pd.DataFrame] = {}
    combo_scores: list[str] = []

    channels = score_test.get("channels") or ["ALL"]
    channel_groups = score_test.get("channel_groups", {})
    progress(f"开始按渠道训练组合分并计算 Vintage / 增益: channels={len(channels)}", 5, 10)
    for channel_idx, channel in enumerate(channels, start=1):
        channel_data = _filter_channel(data, channel_col, channel, channel_groups)
        channel_train = _filter_channel(train, channel_col, channel, channel_groups)
        channel_oot = _filter_channel(oot, channel_col, channel, channel_groups)
        benchmark = _benchmark_for_channel(benchmark_by_channel, channel)
        if benchmark not in data.columns:
            progress(f"跳过渠道 {channel}: benchmark 字段不存在 {benchmark}")
            continue
        score_cols = [score for score in target_scores if score in data.columns]
        score_cols_with_benchmark = score_cols + [benchmark]
        progress(
            f"渠道 {channel_idx}/{len(channels)} {channel}: "
            f"all={len(channel_data)}, train={len(channel_train)}, oot={len(channel_oot)}, "
            f"scores={len(score_cols)}"
        )

        for score_idx, score in enumerate(score_cols, start=1):
            combo_name = f"combo__{channel}__{score}"
            progress(f"训练组合分 {channel} {score_idx}/{len(score_cols)}: {score}+benchmark")
            model_train = channel_train
            if score_test.get("blender_filter_benchmark", True):
                model_train = model_train.loc[model_train[benchmark].notna()].copy()
            model = train_score_blender(
                model_train,
                [benchmark, score],
                label_y,
                params=score_test.get("blender_params"),
            )
            data[combo_name] = predict_proba(model, data)
            channel_data = data.loc[channel_data.index]
            score_cols_with_benchmark.append(combo_name)
            combo_scores.append(combo_name)

        progress(f"计算渠道 {channel} 的整体 KS/AUC")
        channel_oot = data.loc[channel_oot.index].copy()
        overall = overall_metrics(channel_oot, score_cols_with_benchmark, label_y)
        overall.insert(0, "channel", channel)
        score_summary_frames.append(overall)

        progress(f"计算渠道 {channel} 的 KS/AUC Vintage 和增益")
        channel_vintage_data = _apply_vintage_filters(
            data.loc[channel_data.index].copy(),
            config=config,
            benchmark=benchmark,
            target_scores=target_scores,
        )
        channel_vintage_data = _apply_report_time_window(
            channel_vintage_data,
            time_col=time_col,
            config=config,
            window_key="vintage",
        )
        vintage = vintage_tables(
            channel_vintage_data,
            score_cols_with_benchmark,
            mob_cols,
            time_col,
            benchmark_col=benchmark,
        )
        for score, table in vintage.ks_tables.items():
            vintage_nested[f"{channel}_KS_{score}"] = table
        for score, table in vintage.auc_tables.items():
            vintage_nested[f"{channel}_AUC_{score}"] = table
        for score, table in vintage.ks_gain_tables.items():
            gain_nested[f"{channel}_KS_GAIN_{score}"] = table
        for score, table in vintage.auc_gain_tables.items():
            gain_nested[f"{channel}_AUC_GAIN_{score}"] = table
        vintage_nested[f"{channel}_MOB_COUNT"] = vintage.mob_count
        vintage_nested[f"{channel}_MOB_BAD_COUNT"] = vintage.mob_bad_count

        extra_gain_variants = _build_standard_gain_variants(
            data=data,
            channel_data=channel_data,
            channel_train=channel_train,
            config=config,
            channel=channel,
            benchmark=benchmark,
            score_cols=score_cols,
            target_scores=target_scores,
            mob_cols=mob_cols,
            time_col=time_col,
            label_y=label_y,
        )
        _merge_vintage_variant(extra_gain_variants.get("24"), channel, vintage24_nested, gain24_nested)
        _merge_vintage_variant(extra_gain_variants.get("lr"), channel, vintage_lr_nested, gain_lr_nested)
        _merge_vintage_variant(extra_gain_variants.get("24lr"), channel, vintage24_lr_nested, gain24_lr_nested)

        progress(f"计算渠道 {channel} 的交叉分析")
        channel_cross_oot = _apply_report_time_window(
            channel_oot,
            time_col=time_col,
            config=config,
            window_key="cross",
        )
        cross_label_cols = _cross_label_columns(data, config, label_y)
        cross_cfg = config.get("cross_analysis", {}) or {}
        cross = benchmark_segment_cross_tables(
            channel_cross_oot,
            benchmark_col=benchmark,
            score_cols=score_cols,
            label_cols=cross_label_cols,
            id_col=task.get("id_col", "order_number"),
            base_filter_col=_cross_base_filter_col(config, cross_label_cols),
            row_bins=int(cross_cfg.get("benchmark_bins", 5)),
            col_bins=int(cross_cfg.get("score_bins", 5)),
        )
        for name, table in cross.items():
            try:
                score, label_col, metric_name = name.split("__", 2)
            except ValueError:
                continue
            cross_nested[f"{channel}_{benchmark}_X_{score}_Y_{label_col}_{metric_name}"] = table

    metrics_df = (
        pd.concat(score_summary_frames, ignore_index=True)
        if score_summary_frames
        else pd.DataFrame()
    )
    portrait_cfg = config.get("portrait", {})
    portrait_filter_col = portrait_cfg.get("filter_col") or portrait_cfg.get("primary_filter_col")
    portrait24_filter_col = (
        portrait_cfg.get("filter_col_24")
        or portrait_cfg.get("portrait24_filter_col")
        or portrait_cfg.get("secondary_filter_col")
    )
    progress("生成测试综述、画像和画像24数据", 6, 10)
    overview_nested = _build_overview_tables(
        config=config,
        context=context,
        data=data,
        metrics_df=metrics_df,
        correlation_df=corr,
        cross_nested=cross_nested,
    )
    portrait_nested = _build_portrait_tables(
        data=data,
        channels=channels,
        channel_col=channel_col,
        mob_filter_col=portrait_filter_col or (mob_cols[0] if mob_cols else label_y),
        time_col=time_col,
        config=config,
        sheet_key="portrait",
    )
    portrait24_nested = _build_portrait_tables(
        data=data,
        channels=channels,
        channel_col=channel_col,
        mob_filter_col=portrait24_filter_col or label_y,
        time_col=time_col,
        config=config,
        sheet_key="portrait24",
    )
    progress("保存中间数据和通用 Excel 报告", 7, 10)
    data_path = write_table(data, data_dir / "data_all.parquet")
    final_report_path = report_dir / f"{task['task_name']}_\u4e09\u65b9\u6d4b\u8bd5\u62a5\u544a.xlsx"
    standard_report_cfg = config.get("standard_reports", {})
    standard_enabled = can_build_tencent_outputs(config, output_dir)
    kuangshi_style_enabled = bool(standard_report_cfg.get("style_from_generic"))
    generic_report_path = (
        report_dir / f"{task['task_name']}_\u901a\u7528\u4e09\u65b9\u6d4b\u8bd5\u62a5\u544a.xlsx"
        if standard_enabled or kuangshi_style_enabled
        else final_report_path
    )
    excel_path = write_excel_report(
        generic_report_path,
        {
            "join_diagnostics": pd.DataFrame([context["join_diagnostics"]]),
            "overall_metrics": metrics_df,
            "correlation": corr,
            **quality,
        },
        {
            "测试综述": overview_nested,
            "画像": portrait_nested,
            "画像24": portrait24_nested,
            "vintage": vintage_nested,
            "gain": gain_nested,
            "vintage24": vintage24_nested,
            "gain24": gain24_nested,
            "vintage_lr": vintage_lr_nested,
            "gain_lr": gain_lr_nested,
            "vintage24_lr": vintage24_lr_nested,
            "gain24_lr": gain24_lr_nested,
            "cross": cross_nested,
        },
    )
    if standard_enabled:
        progress("合并标准报告和腾讯格式总报告", 8, 10)
    else:
        progress("跳过标准报告合并: standard_reports 未开启", 8, 10)
    tencent_outputs = maybe_build_tencent_outputs(
        config,
        output_dir,
        overview_report_path=excel_path if standard_enabled else None,
    )
    if tencent_outputs:
        excel_path = tencent_outputs["merged_report_path"]
    elif kuangshi_style_enabled:
        template_path = standard_report_cfg.get("template_path")
        if not template_path:
            raise ValueError("standard_reports.template_path is required when style_from_generic is true.")
        progress("生成旷视样式本次结果报告")
        excel_path = build_kuangshi_style_from_generic(
            generic_report_path=generic_report_path,
            output_path=final_report_path,
            template_path=resolve_path(config, template_path),
            config=config,
            apply_color_scales=standard_report_cfg.get("apply_color_scales", True),
        )
    amount_overdue_outputs = {}
    if config.get("amount_overdue", {}).get("enabled"):
        progress("生成金额逾期分箱汇总和结果图", 9, 10)
        amount_overdue_outputs = generate_amount_overdue_outputs(data, config, report_dir)
    else:
        progress("跳过金额逾期输出: amount_overdue.enabled 未开启", 9, 10)
    write_excel_report(metrics_dir / "metrics_tables.xlsx", {"overall": metrics_df})

    progress("写入 Markdown 摘要并完成任务", 10, 10)
    summary = _build_summary(config, context, data, metrics_df)
    summary_path = write_summary(report_dir / f"{task['task_name']}_summary.md", summary)
    return {
        "data_path": data_path,
        "excel_path": excel_path,
        "standard_report_dir": (
            tencent_outputs.get("standard_report_dir") if tencent_outputs else None
        ),
        "amount_overdue_outputs": amount_overdue_outputs,
        "summary_path": summary_path,
        "summary": summary,
    }


def run_existing_standard_report_pipeline(config: dict[str, Any]) -> dict[str, Any]:
    """Build outputs directly from an existing standard report folder."""
    task = config["task"]
    progress(f"使用已有标准明细报告生成输出: {task['task_name']}", 1, 2)
    output_dir = ensure_dir(resolve_path(config, config["paths"]["output_dir"]))
    report_dir = ensure_dir(output_dir / "report")
    tencent_outputs = maybe_build_tencent_outputs(config, output_dir, overview_report_path=None)
    if not tencent_outputs:
        raise FileNotFoundError("standard_reports.report_dir 未找到或缺少标准明细报告文件。")

    progress("写入已有报告模式摘要", 2, 2)
    summary = {
        "task_name": task["task_name"],
        "task_type": task["task_type"],
        "rows": 0,
        "match_rate": 1.0,
        "decision": "使用已有标准报告",
        "key_metrics": None,
        "notes": [
            "本次未重新训练模型，直接同步 standard_reports.report_dir 中的标准明细报告并生成汇总报告。"
        ],
    }
    summary_path = write_summary(report_dir / f"{task['task_name']}_summary.md", summary)
    return {
        "data_path": None,
        "excel_path": tencent_outputs["merged_report_path"],
        "standard_report_dir": tencent_outputs.get("standard_report_dir"),
        "amount_overdue_outputs": {},
        "summary_path": summary_path,
        "summary": summary,
    }


def _build_standard_gain_variants(
    data: pd.DataFrame,
    channel_data: pd.DataFrame,
    channel_train: pd.DataFrame,
    config: dict[str, Any],
    channel: str,
    benchmark: str,
    score_cols: list[str],
    target_scores: list[str],
    mob_cols: list[str],
    time_col: str,
    label_y: str,
) -> dict[str, Any]:
    """Build 24/LR gain variants required by the 16-sheet standard report."""
    report_cfg = config.get("standard_reports", {}) or {}
    if not report_cfg.get("style_from_generic"):
        return {}

    variants = [
        ("24", "lgb", True),
        ("lr", "lr", False),
        ("24lr", "lr", True),
    ]
    result: dict[str, Any] = {}
    for variant_name, model_type, use_24_sample in variants:
        variant_data = data.loc[channel_data.index].copy()
        variant_train = channel_train.copy()
        if use_24_sample:
            portrait_cfg = config.get("portrait", {}) or {}
            variant_data = _apply_portrait_filters(variant_data, portrait_cfg, "portrait24")
            variant_train = _apply_portrait_filters(variant_train, portrait_cfg, "portrait24")
        if variant_data.empty or variant_train.empty:
            continue

        score_cols_with_benchmark = [score for score in score_cols if score in variant_data.columns]
        score_cols_with_benchmark.append(benchmark)
        for score_idx, score in enumerate(score_cols, start=1):
            combo_name = f"combo__{channel}__{score}"
            progress(
                f"训练增益变体 {variant_name} {channel} "
                f"{score_idx}/{len(score_cols)}: {score}+benchmark"
            )
            model_train = variant_train
            score_test = config.get("score_test", {}) or {}
            if score_test.get("blender_filter_benchmark", True):
                model_train = model_train.loc[model_train[benchmark].notna()].copy()
            try:
                if model_type == "lr":
                    model = train_score_logistic_blender(
                        model_train,
                        [benchmark, score],
                        label_y,
                        params=score_test.get("blender_lr_params"),
                    )
                else:
                    model = train_score_blender(
                        model_train,
                        [benchmark, score],
                        label_y,
                        params=score_test.get("blender_24_params")
                        or score_test.get("blender_params"),
                    )
            except ValueError as exc:
                progress(f"跳过增益变体 {variant_name} {channel} {score}: {exc}")
                continue
            variant_data[combo_name] = predict_proba(model, variant_data)
            score_cols_with_benchmark.append(combo_name)

        variant_vintage_data = _apply_vintage_filters(
            variant_data,
            config=config,
            benchmark=benchmark,
            target_scores=target_scores,
        )
        variant_vintage_data = _apply_report_time_window(
            variant_vintage_data,
            time_col=time_col,
            config=config,
            window_key="vintage",
        )
        result[variant_name] = vintage_tables(
            variant_vintage_data,
            score_cols_with_benchmark,
            mob_cols,
            time_col,
            benchmark_col=benchmark,
        )
    return result


def _merge_vintage_variant(
    vintage: Any,
    channel: str,
    vintage_nested: dict[str, pd.DataFrame],
    gain_nested: dict[str, pd.DataFrame],
) -> None:
    if not vintage:
        return
    for score, table in vintage.ks_tables.items():
        vintage_nested[f"{channel}_KS_{score}"] = table
    for score, table in vintage.auc_tables.items():
        vintage_nested[f"{channel}_AUC_{score}"] = table
    for score, table in vintage.ks_gain_tables.items():
        gain_nested[f"{channel}_KS_GAIN_{score}"] = table
    for score, table in vintage.auc_gain_tables.items():
        gain_nested[f"{channel}_AUC_GAIN_{score}"] = table
    if not vintage.mob_count.empty:
        vintage_nested[f"{channel}_MOB_COUNT"] = vintage.mob_count
        vintage_nested[f"{channel}_MOB_BAD_COUNT"] = vintage.mob_bad_count


def run_feature_pipeline(config: dict[str, Any]) -> dict[str, Any]:
    """Run a feature-type third-party test."""
    progress(f"开始特征类三方测试: {config['task']['task_name']}", 1, 6)
    context = _load_context(config)
    data = context["data"]
    progress(f"数据准备完成: rows={len(data)}, cols={len(data.columns)}", 2, 6)
    task = config["task"]
    feature_cfg = config["feature_test"]
    split_cfg = config.get("split", {})
    output_dir = ensure_dir(resolve_path(config, config["paths"]["output_dir"]))
    feature_dir = ensure_dir(output_dir / "feature")

    label_y = task["label_y"]
    time_col = task["time_col"]
    exclude_cols = set(feature_cfg.get("exclude_cols", []))
    configured = feature_cfg.get("candidate_features", "auto")
    if configured == "auto":
        feature_cols = [
            col
            for col in data.columns
            if col not in exclude_cols and col != label_y and col != time_col
        ]
    else:
        feature_cols = [col for col in configured if col in data.columns]

    progress(f"计算特征覆盖度和 IV: candidates={len(feature_cols)}", 3, 6)
    coverage = feature_coverage(data, feature_cols)
    iv = iv_table(data, feature_cols, label_y, bins=feature_cfg.get("iv_bins", 10))
    selection = coverage.merge(iv, on="feature", how="left")
    selected = selection.loc[
        (selection["coverage"] >= feature_cfg.get("min_coverage", 0.2))
        & (selection["iv"] >= feature_cfg.get("iv_threshold", 0.02))
    ].sort_values("iv", ascending=False)
    selected_features = selected["feature"].head(feature_cfg.get("max_features", 80)).tolist()
    if not selected_features:
        selected_features = selection.sort_values("iv", ascending=False)["feature"].head(10).tolist()

    progress("训练特征拟合分", 4, 6)
    train, _, _ = split_by_time(
        data,
        time_col=time_col,
        train_start=split_cfg.get("train_start", str(data[time_col].min())),
        train_end=split_cfg.get("train_end", str(data[time_col].max())),
        oot_start=split_cfg.get("oot_start"),
    )
    model = train_feature_score(train, selected_features, label_y)
    data["new_score"] = predict_proba(model, data)
    progress(f"特征筛选完成并生成 new_score: selected={len(selected_features)}", 5, 6)
    write_table(data[[config["task"].get("id_col", "order_number"), "new_score"]], feature_dir / "new_score.parquet")
    write_excel_report(
        feature_dir / "feature_iv_coverage.xlsx",
        {"iv_coverage": selection, "selected_features": selected},
    )

    score_config = _feature_to_score_config(config, data)
    progress("转入分数类增益评估流程", 6, 6)
    return run_score_pipeline(score_config)


def _load_context(config: dict[str, Any]) -> dict[str, Any]:
    data_sources = config["data_sources"]
    missing_values = config.get("missing_values", [None, "", -1, -999, 999])
    if data_sources.get("joined"):
        progress("读取已拼接总表")
        data = read_table(config, data_sources["joined"])
        progress("清洗缺失值并做通用字段处理")
        data = _normalize_missing_values_for_config(data, config, missing_values)
        diagnostics = {
            "source_type": "joined",
            "base_rows": len(data),
            "third_rows": len(data),
            "joined_rows": len(data),
            "join_keys": [],
            "match_rate": 1.0,
            "row_growth_rate": 1.0,
        }
        data = _finalize_loaded_data(config, data)
        return {"data": data, "join_diagnostics": diagnostics}

    progress("读取基表")
    base = read_table(config, data_sources["base"])
    progress(f"基表读取完成: rows={len(base)}, cols={len(base.columns)}")
    third = (
        read_many_tables(config, data_sources["third_party"])
        if data_sources.get("third_party")
        else pd.DataFrame()
    )
    if data_sources.get("third_party"):
        progress(f"三方表读取完成: rows={len(third)}, cols={len(third.columns)}")
    base = _normalize_missing_values_for_config(base, config, missing_values)
    third = _normalize_missing_values_for_config(third, config, missing_values)
    progress("拼接基表和三方表")
    join_result = join_data(
        base,
        third,
        config["join"]["keys"],
        config["join"].get("fallback_keys"),
    )
    data = join_result.data
    data = _finalize_loaded_data(config, data)
    progress(f"拼接完成: rows={len(data)}, cols={len(data.columns)}")
    return {"data": data, "join_diagnostics": join_result.diagnostics}


def _normalize_missing_values_for_config(
    data: pd.DataFrame,
    config: dict[str, Any],
    missing_values: list[Any] | None,
) -> pd.DataFrame:
    """Normalize generic missing markers while preserving score markers when requested."""
    if data.empty:
        return data
    score_cfg = config.get("score_test", {}) or {}
    if not score_cfg.get("preserve_score_missing_markers", True):
        return normalize_missing_values(data, missing_values)
    preserve_cols = set(score_cfg.get("target_scores", []) or [])
    preserve_cols.update((score_cfg.get("benchmark_by_channel", {}) or {}).values())
    preserve_cols = {col for col in preserve_cols if col in data.columns}
    if not preserve_cols:
        return normalize_missing_values(data, missing_values)

    result = data.copy()
    normalize_cols = [col for col in result.columns if col not in preserve_cols]
    if normalize_cols:
        result.loc[:, normalize_cols] = normalize_missing_values(
            result.loc[:, normalize_cols],
            missing_values,
        )
    return result


def _finalize_loaded_data(config: dict[str, Any], data: pd.DataFrame) -> pd.DataFrame:
    """Apply common post-load cleanup for both joined and split inputs."""
    data = _apply_field_aliases(config, data)
    data = _apply_field_defaults(config, data)
    time_col = config["task"]["time_col"]
    if time_col not in data.columns:
        raise ValueError(f"time column not found in input data: {time_col}")
    data[time_col] = pd.to_datetime(data[time_col])

    exclude_labels = set(config.get("split", {}).get("exclude_labels", []))
    label_col = config.get("task", {}).get("sample_label_col", "label")
    if exclude_labels and label_col in data.columns:
        data = data.loc[~data[label_col].isin(exclude_labels)].copy()
    return data


def _apply_field_aliases(config: dict[str, Any], data: pd.DataFrame) -> pd.DataFrame:
    """Rename company-specific columns to canonical names from config."""
    aliases = config.get("field_aliases", {}) or {}
    if not aliases:
        return data
    result = data.copy()
    rename_map: dict[str, str] = {}
    for canonical, candidates in aliases.items():
        if canonical in result.columns:
            continue
        if isinstance(candidates, str):
            candidates = [candidates]
        for candidate in candidates or []:
            if candidate in result.columns:
                rename_map[candidate] = canonical
                break
    if rename_map:
        progress(
            "字段别名映射: "
            + ", ".join(f"{src}->{dst}" for src, dst in rename_map.items())
        )
        result = result.rename(columns=rename_map)
    return result


def _apply_field_defaults(config: dict[str, Any], data: pd.DataFrame) -> pd.DataFrame:
    """Create configured default columns when a company does not provide them."""
    defaults = config.get("field_defaults", {}) or {}
    if not defaults:
        return data
    result = data.copy()
    created = []
    for column, value in defaults.items():
        if column not in result.columns:
            result[column] = value
            created.append(column)
    if created:
        progress("补充默认字段: " + ", ".join(created))
    return result


def _filter_channel(
    df: pd.DataFrame,
    channel_col: str | None,
    channel: str,
    channel_groups: dict[str, list[str]] | None = None,
) -> pd.DataFrame:
    if channel == "ALL" or not channel_col or channel_col not in df.columns:
        return df.copy()
    if channel_groups and channel in channel_groups:
        return df.loc[df[channel_col].isin(channel_groups[channel])].copy()
    return df.loc[df[channel_col] == channel].copy()


def _benchmark_for_channel(benchmark_by_channel: dict[str, str], channel: str) -> str:
    return benchmark_by_channel.get(channel) or benchmark_by_channel.get("ALL") or next(
        iter(benchmark_by_channel.values())
    )


def _build_summary(
    config: dict[str, Any],
    context: dict[str, Any],
    data: pd.DataFrame,
    metrics_df: pd.DataFrame,
) -> dict[str, Any]:
    decision = "待判断"
    notes = []
    if not metrics_df.empty:
        gains = []
        benchmarks = config.get("score_test", {}).get("benchmark_by_channel", {})
        for _, combo_row in metrics_df[
            metrics_df["score"].str.startswith("combo__", na=False)
        ].iterrows():
            channel = combo_row["channel"]
            benchmark = _benchmark_for_channel(benchmarks, channel)
            benchmark_row = metrics_df.loc[
                (metrics_df["channel"] == channel) & (metrics_df["score"] == benchmark)
            ]
            if benchmark_row.empty:
                continue
            gain = combo_row["ks"] - benchmark_row.iloc[0]["ks"]
            gains.append(
                {
                    "channel": channel,
                    "combo_score": combo_row["score"],
                    "benchmark": benchmark,
                    "ks_gain": gain,
                }
            )
        gain_df = pd.DataFrame(gains)
        best_third_ks = metrics_df.loc[
            ~metrics_df["score"].str.startswith("combo__", na=False), "ks"
        ].max()
        if not gain_df.empty:
            best_gain = gain_df["ks_gain"].max()
            positive_rate = (gain_df["ks_gain"] > 0).mean()
            notes.append(
                f"同渠道组合分相对 benchmark 的最佳 KS 提升 {best_gain:.2%}，"
                f"正增益组合占比 {positive_rate:.1%}。"
            )
            if best_gain >= 0.02 and positive_rate >= 0.5 and best_third_ks >= 0.10:
                decision = "建议接入"
            elif best_gain > 0 and positive_rate > 0:
                decision = "谨慎接入"
            else:
                decision = "暂不接入"
    return {
        "task_name": config["task"]["task_name"],
        "task_type": config["task"]["task_type"],
        "rows": len(data),
        "match_rate": context["join_diagnostics"].get("match_rate", np.nan),
        "decision": decision,
        "key_metrics": metrics_df,
        "notes": notes,
    }


def _build_overview_tables(
    config: dict[str, Any],
    context: dict[str, Any],
    data: pd.DataFrame,
    metrics_df: pd.DataFrame,
    correlation_df: pd.DataFrame,
    cross_nested: dict[str, pd.DataFrame],
) -> dict[str, pd.DataFrame]:
    """Build summary-sheet sections matching the manual SOP report."""
    task = config["task"]
    summary = _build_summary(config, context, data, metrics_df)
    overview = pd.DataFrame(
        [
            {"项目": "任务名称", "内容": task["task_name"]},
            {"项目": "任务类型", "内容": task["task_type"]},
            {"项目": "样本量", "内容": len(data)},
            {"项目": "拼接命中率", "内容": context["join_diagnostics"].get("match_rate")},
            {"项目": "机器初判", "内容": summary["decision"]},
            {"项目": "样本开始时间", "内容": str(data[task["time_col"]].min())},
            {"项目": "样本结束时间", "内容": str(data[task["time_col"]].max())},
        ]
    )

    corr = correlation_df.copy()
    if not corr.empty:
        corr = corr.head(30)

    gain_summary = _gain_summary(config, metrics_df)
    cross_summary = _cross_summary(cross_nested)

    return {
        "一.综述": overview,
        "二.分数相关性": corr,
        "三.KS及增益": gain_summary,
        "四.交叉分析": cross_summary,
    }


def _gain_summary(config: dict[str, Any], metrics_df: pd.DataFrame) -> pd.DataFrame:
    """Summarize same-channel benchmark-vs-combo KS gains."""
    if metrics_df.empty:
        return pd.DataFrame()
    rows = []
    benchmarks = config.get("score_test", {}).get("benchmark_by_channel", {})
    for _, combo_row in metrics_df[
        metrics_df["score"].str.startswith("combo__", na=False)
    ].iterrows():
        channel = combo_row["channel"]
        benchmark = _benchmark_for_channel(benchmarks, channel)
        benchmark_row = metrics_df.loc[
            (metrics_df["channel"] == channel) & (metrics_df["score"] == benchmark)
        ]
        if benchmark_row.empty:
            continue
        base = benchmark_row.iloc[0]
        rows.append(
            {
                "channel": channel,
                "combo_score": combo_row["score"],
                "benchmark": benchmark,
                "combo_ks": combo_row["ks"],
                "benchmark_ks": base["ks"],
                "ks_gain": combo_row["ks"] - base["ks"],
                "combo_auc": combo_row["auc"],
                "benchmark_auc": base["auc"],
                "auc_gain": combo_row["auc"] - base["auc"],
            }
        )
    if not rows:
        return pd.DataFrame()
    return pd.DataFrame(rows).sort_values("ks_gain", ascending=False)


def _cross_summary(cross_nested: dict[str, pd.DataFrame]) -> pd.DataFrame:
    """Summarize cross-table spread for the overview sheet."""
    rows = []
    for name, table in cross_nested.items():
        if "bad_rate" not in name or table.empty:
            continue
        numeric = table.apply(pd.to_numeric, errors="coerce")
        body = numeric.drop(index=["total"], errors="ignore").drop(
            columns=["total"], errors="ignore"
        )
        rows.append(
            {
                "cross_table": name,
                "min_bad_rate": body.min().min(),
                "max_bad_rate": body.max().max(),
                "bad_rate_spread": body.max().max() - body.min().min(),
            }
        )
    if not rows:
        return pd.DataFrame()
    return pd.DataFrame(rows).sort_values("bad_rate_spread", ascending=False)


def _first_channel_group_values(channel_groups: dict[str, list[str]] | None) -> dict[str, list[str]]:
    """Map each logical channel to its first physical value for portrait sheets."""
    result: dict[str, list[str]] = {}
    for channel, values in (channel_groups or {}).items():
        if isinstance(values, list) and values:
            result[channel] = [values[0]]
    return result


def _build_portrait_tables(
    data: pd.DataFrame,
    channels: list[str],
    channel_col: str | None,
    mob_filter_col: str,
    time_col: str,
    config: dict[str, Any],
    sheet_key: str,
) -> dict[str, pd.DataFrame]:
    """Build portrait/profile tables like the Tencent report portrait sheets."""
    profile_cols = _profile_columns(data, config)
    portrait_cfg = config.get("portrait", {})
    score_cfg = config.get("score_test", {})
    target_scores = [score for score in score_cfg.get("target_scores", []) if score in data.columns]
    if not target_scores:
        return {}
    label_cols = _portrait_label_columns(data, config)
    if not label_cols:
        return {}
    # Portrait sheets in the standard notebooks use exact display channels
    # (API / 信息流 / APP自然流量).  Vintage/gain can still use broader
    # channel_groups, but portrait grouping must be opt-in via portrait.channel_groups.
    channel_groups = portrait_cfg.get("channel_groups")
    if channel_groups is None:
        channel_groups = _first_channel_group_values(
            config.get("score_test", {}).get("channel_groups", {})
        )
    benchmark_by_channel = score_cfg.get("benchmark_by_channel", {})
    bins = int(portrait_cfg.get("bins", 10))
    bins_by_channel = portrait_cfg.get("bins_by_channel", {})
    tables: dict[str, pd.DataFrame] = {}
    for channel in channels:
        channel_data = _filter_channel(data, channel_col, channel, channel_groups)
        channel_data = _apply_report_time_window(
            channel_data,
            time_col=time_col,
            config=config,
            window_key=sheet_key,
        )
        channel_data = _apply_portrait_filters(channel_data, portrait_cfg, sheet_key)
        if mob_filter_col in channel_data.columns:
            channel_data = channel_data.loc[channel_data[mob_filter_col].notna()].copy()
        if channel_data.empty:
            continue
        score_source_channel = _portrait_score_source_channel(portrait_cfg, sheet_key, channel)
        benchmark = _benchmark_for_channel(benchmark_by_channel, score_source_channel)
        prefilter_scores = portrait_cfg.get("prefilter_scores")
        if prefilter_scores is None:
            prefilter_scores = [target_scores[0]] if target_scores else []
        elif not isinstance(prefilter_scores, list):
            prefilter_scores = [prefilter_scores]
        required_cols = [
            col
            for col in [benchmark, *[str(item) for item in prefilter_scores]]
            if col and col in channel_data.columns
        ]
        for required_col in required_cols:
            channel_data = channel_data.loc[channel_data[required_col].notna()].copy()
        channel_scores = _portrait_score_columns(
            data=data,
            channel=score_source_channel,
            target_scores=target_scores,
            benchmark=benchmark,
            portrait_cfg=portrait_cfg,
        )
        if not channel_scores:
            continue
        channel_bins = int(bins_by_channel.get(channel, bins))
        score_labels = _portrait_score_labels(
            channel_scores,
            channel=score_source_channel,
            portrait_cfg=portrait_cfg,
        )
        title = f"{channel} {_report_window_label(channel_data, time_col, config, sheet_key)}"
        tables[title] = _portrait_table(
            channel_data,
            channel_scores,
            label_cols=label_cols,
            profile_cols=profile_cols,
            bins=channel_bins,
            ascending=bool(portrait_cfg.get("ascending", True)),
            score_labels=score_labels,
            binning_method=str(portrait_cfg.get("binning_method", "rank")),
        )
    return tables


def _report_window_label(
    df: pd.DataFrame,
    time_col: str,
    config: dict[str, Any],
    window_key: str,
) -> str:
    """Return the configured display window, falling back to actual data dates."""
    windows = config.get("report_windows", {}) or {}
    fallback_start = None
    fallback_end = None
    if window_key == "portrait24":
        fallback_start = windows.get("portrait_start")
        fallback_end = windows.get("portrait_end")
    if window_key == "cross":
        fallback_start = windows.get("vintage_start")
        fallback_end = windows.get("vintage_end")

    start = _resolve_report_window_bound(
        windows.get(f"{window_key}_start", fallback_start),
        config=config,
    )
    end = _resolve_report_window_bound(
        windows.get(f"{window_key}_end", fallback_end),
        config=config,
    )
    if start or end:
        start_label = str(pd.Timestamp(start).date()) if start else str(df[time_col].min().date())
        end_label = str(pd.Timestamp(end).date()) if end else str(df[time_col].max().date())
        return f"{start_label} ~ {end_label}"
    return f"{df[time_col].min().date()} ~ {df[time_col].max().date()}"


def _apply_report_time_window(
    df: pd.DataFrame,
    time_col: str,
    config: dict[str, Any],
    window_key: str,
) -> pd.DataFrame:
    """Filter report-only windows without changing the training split."""
    windows = config.get("report_windows", {}) or {}
    fallback_start = None
    fallback_end = None
    if window_key == "portrait24":
        fallback_start = windows.get("portrait_start")
        fallback_end = windows.get("portrait_end")
    if window_key == "cross":
        fallback_start = windows.get("vintage_start")
        fallback_end = windows.get("vintage_end")

    start = _resolve_report_window_bound(
        windows.get(f"{window_key}_start", fallback_start),
        config=config,
    )
    end = _resolve_report_window_bound(
        windows.get(f"{window_key}_end", fallback_end),
        config=config,
    )
    if not start and not end:
        return df
    if time_col not in df.columns or df.empty:
        return df

    result = df.copy()
    result[time_col] = pd.to_datetime(result[time_col])
    mask = pd.Series(True, index=result.index)
    if start:
        mask &= result[time_col] >= pd.Timestamp(start)
    if end:
        end_ts = pd.Timestamp(end)
        if end_ts.time() == pd.Timestamp(end_ts.date()).time():
            end_ts = end_ts + pd.Timedelta(days=1) - pd.Timedelta(nanoseconds=1)
        mask &= result[time_col] <= end_ts
    return result.loc[mask].copy()


def _apply_vintage_filters(
    df: pd.DataFrame,
    config: dict[str, Any],
    benchmark: str | None,
    target_scores: list[str],
) -> pd.DataFrame:
    """Apply the same pre-Vintage sample filters as the standard notebooks."""
    score_cfg = config.get("score_test", {})
    result = df.copy()
    if score_cfg.get("vintage_filter_benchmark", True) and benchmark in result.columns:
        benchmark_mask = result[benchmark].notna()
        if score_cfg.get("vintage_filter_benchmark_markers", True):
            benchmark_mask &= ~result[benchmark].isin(config.get("missing_values", []))
        result = result.loc[benchmark_mask].copy()

    prefilter_scores = score_cfg.get("vintage_prefilter_scores")
    if prefilter_scores is None:
        prefilter_scores = (
            target_scores[:1]
            if score_cfg.get("vintage_prefilter_first_target_score", True)
            else []
        )
    elif not isinstance(prefilter_scores, list):
        prefilter_scores = [prefilter_scores]
    for score in prefilter_scores:
        if score in result.columns:
            result = result.loc[result[score].notna()].copy()

    id_col = config.get("task", {}).get("id_col")
    if score_cfg.get("vintage_drop_duplicates", False) and id_col in result.columns:
        result = result.drop_duplicates(subset=[id_col], keep="last").copy()
    return result


def _resolve_report_window_bound(value: Any, config: dict[str, Any]) -> Any:
    if isinstance(value, str) and value.lower() in {"train_end", "split.train_end"}:
        return config.get("split", {}).get("train_end")
    if isinstance(value, str) and value.lower() in {"oot_start", "split.oot_start"}:
        return config.get("split", {}).get("oot_start")
    return value


def _portrait_table(
    df: pd.DataFrame,
    score_cols: list[str],
    label_cols: list[str],
    profile_cols: list[str],
    bins: int,
    ascending: bool = True,
    score_labels: dict[str, str] | None = None,
    binning_method: str = "rank",
) -> pd.DataFrame:
    """Create a Tencent-style portrait wide table: metric blocks by score columns."""
    score_labels = score_labels or {}
    label_cols = [col for col in label_cols if col in df.columns]
    profile_cols = [col for col in profile_cols if col in df.columns]
    metric_order = ["count", *label_cols, *[f"{col}_cum" for col in label_cols], *profile_cols]
    row_labels: list[Any] = [*range(bins), "ks", "auc"]
    row_values: dict[Any, dict[tuple[str, str], Any]] = {
        label: {("", "bin"): label} for label in row_labels
    }

    for score in score_cols:
        output_score = score_labels.get(score, score)
        score_data = df[[score, *label_cols, *profile_cols]].copy()
        score_data[score] = pd.to_numeric(score_data[score], errors="coerce")
        for label_col in label_cols:
            score_data[label_col] = pd.to_numeric(score_data[label_col], errors="coerce")
        for profile_col in profile_cols:
            score_data[profile_col] = pd.to_numeric(score_data[profile_col], errors="coerce")
        score_data = score_data.dropna(subset=[score])
        if score_data.empty or score_data[score].nunique() < 2:
            continue
        try:
            q = min(bins, int(score_data[score].nunique()))
            if binning_method == "qcut":
                bin_source = score_data[score] if ascending else -score_data[score]
                score_data["bin"] = pd.qcut(
                    bin_source,
                    q=q,
                    labels=False,
                    duplicates="drop",
                )
            else:
                score_data["bin"] = pd.qcut(
                    score_data[score].rank(method="first", ascending=ascending),
                    q=q,
                    labels=False,
                    duplicates="drop",
                )
        except ValueError:
            continue
        score_data = score_data.dropna(subset=["bin"])
        score_data["bin"] = score_data["bin"].astype(int)

        grouped = score_data.groupby("bin", observed=False)
        count = grouped[score].count()
        for bin_id in count.index:
            row_key = int(bin_id)
            row_values[row_key][("count", output_score)] = count.loc[bin_id]
        for label_col in label_cols:
            bad_rate = grouped[label_col].mean()
            bad_count = grouped[label_col].sum(min_count=1)
            cumulative_rate = bad_count.cumsum() / count.cumsum().replace(0, np.nan)
            for bin_id in count.index:
                row_key = int(bin_id)
                row_values[row_key][(label_col, output_score)] = bad_rate.loc[bin_id]
                row_values[row_key][(f"{label_col}_cum", output_score)] = cumulative_rate.loc[bin_id]
            valid = score_data[[label_col, score]].dropna()
            if not valid.empty and valid[label_col].nunique() > 1:
                row_values["ks"][(label_col, output_score)] = binary_ks(valid[label_col], valid[score])
                row_values["auc"][(label_col, output_score)] = binary_auc(valid[label_col], valid[score])
        for profile_col in profile_cols:
            profile_values = grouped[profile_col].mean()
            for bin_id in profile_values.index:
                row_values[int(bin_id)][(profile_col, output_score)] = profile_values.loc[bin_id]

    output_scores = [score_labels.get(score, score) for score in score_cols]
    value_columns = [
        (metric, score)
        for metric in metric_order
        for score in output_scores
        if any((metric, score) in row for row in row_values.values())
    ]
    if not value_columns:
        return pd.DataFrame()
    columns = pd.MultiIndex.from_tuples([("", "bin"), *value_columns])
    table = pd.DataFrame(
        [{column: row_values[label].get(column, np.nan) for column in columns} for label in row_values],
        columns=columns,
    )
    return table


def _portrait_score_columns(
    data: pd.DataFrame,
    channel: str,
    target_scores: list[str],
    benchmark: str | None,
    portrait_cfg: dict[str, Any],
) -> list[str]:
    """Return portrait score columns in the report order used by standard outputs."""
    score_order_cfg = portrait_cfg.get("score_order")
    if score_order_cfg:
        resolved = [
            str(item).format(channel=channel, benchmark=benchmark or "")
            for item in score_order_cfg
        ]
        return list(dict.fromkeys(score for score in resolved if score in data.columns))

    scores = [score for score in target_scores if score in data.columns]
    combos = {
        score: f"combo__{channel}__{score}"
        for score in scores
        if f"combo__{channel}__{score}" in data.columns
    }
    primary_combo_score = portrait_cfg.get("primary_combo_score")
    if primary_combo_score is None and scores:
        primary_combo_score = scores[-1]

    ordered: list[str] = []
    primary_combo = combos.get(str(primary_combo_score))
    if primary_combo:
        ordered.append(primary_combo)
    ordered.extend(scores)
    if benchmark and benchmark in data.columns:
        ordered.append(benchmark)
    ordered.extend(
        combo for score, combo in combos.items() if combo != primary_combo
    )
    return list(dict.fromkeys(score for score in ordered if score in data.columns))


def _portrait_score_source_channel(
    portrait_cfg: dict[str, Any],
    sheet_key: str,
    channel: str,
) -> str:
    source = (
        portrait_cfg.get(f"{sheet_key}_score_source_channel")
        or portrait_cfg.get("score_source_channel")
    )
    if isinstance(source, dict):
        return str(source.get(channel, channel))
    if source:
        return str(source)
    return channel


def _portrait_score_labels(
    score_cols: list[str],
    channel: str,
    portrait_cfg: dict[str, Any],
) -> dict[str, str]:
    """Map internal combo score names to report display names."""
    label_map = {
        str(raw).format(channel=channel): str(display)
        for raw, display in (portrait_cfg.get("score_display_map") or {}).items()
    }
    combo_suffix = portrait_cfg.get("combo_display_suffix", "+A9")
    for score in score_cols:
        prefix = f"combo__{channel}__"
        if score.startswith(prefix):
            label_map.setdefault(score, f"{score[len(prefix):]}{combo_suffix}")
    return label_map


def _portrait_label_columns(df: pd.DataFrame, config: dict[str, Any]) -> list[str]:
    configured = config.get("portrait", {}).get("label_cols")
    if configured:
        return [col for col in configured if col in df.columns]
    mob_list = config.get("score_test", {}).get("mob_list") or []
    labels = [col for col in mob_list if col in df.columns and col.startswith("mob")]
    return labels[:4]


def _cross_label_columns(df: pd.DataFrame, config: dict[str, Any], label_y: str) -> list[str]:
    cross_cfg = config.get("cross_analysis", {}) or {}
    configured = cross_cfg.get("label_cols") or config.get("standard_reports", {}).get("cross_label_cols")
    if configured:
        labels = [col for col in configured if col in df.columns]
    else:
        portrait_cfg = config.get("portrait", {}) or {}
        labels = [
            portrait_cfg.get("primary_filter_col"),
            portrait_cfg.get("secondary_filter_col"),
        ]
        labels = [col for col in labels if col in df.columns]
    if not labels and label_y in df.columns:
        labels = [label_y]
    return list(dict.fromkeys(labels))


def _cross_base_filter_col(config: dict[str, Any], label_cols: list[str]) -> str | None:
    cross_cfg = config.get("cross_analysis", {}) or {}
    portrait_cfg = config.get("portrait", {}) or {}
    return (
        cross_cfg.get("base_filter_col")
        or portrait_cfg.get("primary_filter_col")
        or (label_cols[0] if label_cols else None)
    )


def _apply_portrait_filters(
    df: pd.DataFrame, portrait_cfg: dict[str, Any], sheet_key: str
) -> pd.DataFrame:
    """Apply optional sheet-level filters, especially for the 24 portrait sample."""
    result = df.copy()
    filter_cfg = portrait_cfg.get(f"{sheet_key}_filters", {})
    if sheet_key == "portrait24":
        sample_type_col = portrait_cfg.get("sample_type_col") or portrait_cfg.get("portrait24_sample_type_col")
        if sample_type_col and sample_type_col in result.columns:
            allowed = portrait_cfg.get("sample_type_values") or portrait_cfg.get(
                "portrait24_sample_type_values", [1]
            )
            if not isinstance(allowed, list):
                allowed = [allowed]
            result = result.loc[result[sample_type_col].isin(allowed)].copy()
    for col, allowed in filter_cfg.items():
        if col not in result.columns:
            continue
        if not isinstance(allowed, list):
            allowed = [allowed]
        result = result.loc[result[col].isin(allowed)].copy()
    return result


def _profile_columns(df: pd.DataFrame, config: dict[str, Any]) -> list[str]:
    configured = config.get("portrait", {}).get("profile_cols")
    if configured:
        return [col for col in configured if col in df.columns]
    defaults = [
        "\u4eba\u884c",
        "education_int",
        "monthly_income_int",
        "\u767e\u878dm3\u975e\u94f6\u591a\u5934",
        "\u540c\u76fem3\u975e\u94f6\u591a\u5934",
        "\u989d\u5ea6",
        "\u91d1\u989d",
        "final_amt",
        "due_amt",
        "\u5df2\u5a5a",
        "\u6709\u623f\u8d37",
        "\u672c\u79d1\u4ee5\u4e0a\u5b66\u5386",
    ]
    cols = [col for col in defaults if col in df.columns]
    if "\u989d\u5ea6" not in cols and "final_amt" in df.columns:
        df["\u989d\u5ea6"] = pd.to_numeric(df["final_amt"], errors="coerce")
        cols.append("\u989d\u5ea6")
    if "\u91d1\u989d" not in cols and "due_amt" in df.columns:
        df["\u91d1\u989d"] = pd.to_numeric(df["due_amt"], errors="coerce") / 100
        cols.append("\u91d1\u989d")
    return list(dict.fromkeys(cols))


def _feature_to_score_config(config: dict[str, Any], data: pd.DataFrame) -> dict[str, Any]:
    score_config = dict(config)
    score_config["task"] = dict(config["task"])
    score_config["task"]["task_type"] = "score"
    score_config["data_sources"] = {"base": {"type": "none"}}
    score_config["score_test"] = dict(config.get("score_test", {}))
    score_config["score_test"]["target_scores"] = ["new_score"]
    if not score_config["score_test"].get("benchmark_by_channel"):
        raise ValueError("Feature pipeline needs score_test.benchmark_by_channel.")

    temp_dir = ensure_dir(resolve_path(config, config["paths"]["output_dir"]) / "_tmp")
    temp_path = temp_dir / "feature_score_data.parquet"
    data.to_parquet(temp_path, index=False)
    score_config["data_sources"] = {"base": {"type": "parquet", "path": str(temp_path)}}
    score_config["join"] = {"keys": config["join"]["keys"]}
    return score_config
