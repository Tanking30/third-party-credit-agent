"""Amount-overdue chart generation."""

from __future__ import annotations

from pathlib import Path
import re
from typing import Any

import numpy as np
import pandas as pd

from .io import ensure_dir
from .progress import progress


def generate_amount_overdue_outputs(
    data: pd.DataFrame,
    config: dict[str, Any],
    output_dir: str | Path,
) -> dict[str, Any]:
    """Generate amount-overdue summaries and charts.

    Amount overdue rate follows the notebook logic:
    ``sum(mobN_30_amt) / sum(mobN_30_出账)``. The billed amount column is
    derived from ``due_amt`` for rows where the corresponding mob label exists.
    """
    amount_cfg = config.get("amount_overdue", {})
    if amount_cfg.get("enabled") is False:
        return {}

    chart_dir = ensure_dir(Path(output_dir) / "amount_overdue")
    summary_path = chart_dir / "金额逾期分箱汇总.xlsx"
    progress(f"金额逾期输出目录: {chart_dir}")

    df = data.copy()
    denominator_col = amount_cfg.get("denominator_col", "due_amt")
    denominator_divisor = float(amount_cfg.get("denominator_divisor", 100))
    mob_windows = [int(item) for item in amount_cfg.get("mob_windows", [1, 3])]
    bins = int(amount_cfg.get("bins", 10))

    if denominator_col not in df.columns:
        raise KeyError(f"amount overdue denominator column not found: {denominator_col}")
    _prepare_bill_amount_columns(df, mob_windows, denominator_col, denominator_divisor)

    task = config.get("task", {})
    score_cfg = config.get("score_test", {})
    split_cfg = config.get("split", {})
    channel_col = task.get("channel_col", "qudao3")
    time_col = task.get("time_col", "decision_time")
    channels = amount_cfg.get("channels") or score_cfg.get("channels") or ["ALL"]
    channel_groups = amount_cfg.get("channel_groups") or score_cfg.get("channel_groups", {})
    target_scores = amount_cfg.get("score_cols") or score_cfg.get("target_scores", [])
    benchmark_by_channel = amount_cfg.get("benchmark_by_channel") or score_cfg.get(
        "benchmark_by_channel", {}
    )
    oot_start = amount_cfg.get("oot_start", split_cfg.get("oot_start"))
    if oot_start and time_col in df.columns:
        df[time_col] = pd.to_datetime(df[time_col])
        df = df.loc[df[time_col] >= pd.to_datetime(oot_start)].copy()

    all_summary: list[pd.DataFrame] = []
    chart_paths: list[Path] = []
    total_jobs = 0
    for channel in channels:
        channel_df = _filter_channel(df, channel_col, channel, channel_groups)
        if channel_df.empty:
            continue
        score_cols = [score for score in target_scores if score in channel_df.columns]
        benchmark = benchmark_by_channel.get(channel)
        if benchmark and benchmark in channel_df.columns and benchmark not in score_cols:
            score_cols = [benchmark, *score_cols]
        total_jobs += len(mob_windows) * len(score_cols)

    completed_jobs = 0
    for channel in channels:
        channel_df = _filter_channel(df, channel_col, channel, channel_groups)
        if channel_df.empty:
            progress(f"金额逾期跳过渠道 {channel}: 无样本")
            continue
        score_cols = [score for score in target_scores if score in channel_df.columns]
        benchmark = benchmark_by_channel.get(channel)
        if benchmark and benchmark in channel_df.columns and benchmark not in score_cols:
            score_cols = [benchmark, *score_cols]
        progress(f"金额逾期处理渠道 {channel}: rows={len(channel_df)}, scores={len(score_cols)}")

        for mob_window in mob_windows:
            label_col = f"mob{mob_window}_30"
            overdue_amt_col = f"mob{mob_window}_30_amt"
            bill_amt_col = f"mob{mob_window}_30_出账"
            if overdue_amt_col not in channel_df.columns:
                progress(f"金额逾期跳过 {channel} {label_col}: 缺少 {overdue_amt_col}")
                continue
            if label_col not in channel_df.columns:
                progress(f"金额逾期跳过 {channel} {label_col}: 缺少 {label_col}")
                continue
            for score_col in score_cols:
                completed_jobs += 1
                progress(
                    f"金额逾期分箱作图 {completed_jobs}/{total_jobs}: "
                    f"{channel} {label_col} {score_col}"
                )
                summary = amount_overdue_by_score_bin(
                    channel_df,
                    score_col=score_col,
                    label_col=label_col,
                    overdue_amt_col=overdue_amt_col,
                    bill_amt_col=bill_amt_col,
                    bins=bins,
                )
                if summary.empty:
                    continue
                summary.insert(0, "score", score_col)
                summary.insert(0, "mob", label_col)
                summary.insert(0, "channel", channel)
                all_summary.append(summary)
                chart_paths.append(
                    _plot_amount_overdue_summary(
                        summary,
                        chart_dir / f"{_safe_filename(channel)}_{label_col}_{_safe_filename(score_col)}.png",
                    )
                )

    result = pd.concat(all_summary, ignore_index=True) if all_summary else pd.DataFrame()
    result.to_excel(summary_path, index=False)
    progress(f"金额逾期完成: charts={len(chart_paths)}, summary={summary_path}")
    return {
        "summary_path": summary_path,
        "chart_dir": chart_dir,
        "chart_count": len(chart_paths),
    }


def amount_overdue_by_score_bin(
    df: pd.DataFrame,
    score_col: str,
    label_col: str,
    overdue_amt_col: str,
    bill_amt_col: str,
    bins: int = 10,
) -> pd.DataFrame:
    """Summarize amount overdue rate by score bins."""
    required = [score_col, label_col, overdue_amt_col, bill_amt_col]
    work = df[required].copy()
    for col in required:
        work[col] = pd.to_numeric(work[col], errors="coerce")
    work = work.dropna(subset=[score_col, label_col, bill_amt_col])
    work = work.loc[work[bill_amt_col] > 0].copy()
    if work.empty or work[score_col].nunique(dropna=True) < 2:
        return pd.DataFrame()

    work["score_bin"] = _score_bins_with_minus_one(work[score_col], bins)
    work = work.dropna(subset=["score_bin"])
    grouped = work.groupby("score_bin", observed=True)
    summary = grouped.agg(
        count=(label_col, "size"),
        bad_count=(label_col, "sum"),
        user_bad_rate=(label_col, "mean"),
        overdue_amt=(overdue_amt_col, "sum"),
        bill_amt=(bill_amt_col, "sum"),
        score_min=(score_col, "min"),
        score_max=(score_col, "max"),
    ).reset_index()
    summary["amount_overdue_rate"] = np.where(
        summary["bill_amt"] > 0, summary["overdue_amt"] / summary["bill_amt"], np.nan
    )
    total_rate = work[overdue_amt_col].sum() / work[bill_amt_col].sum()
    summary["amount_overdue_lift"] = summary["amount_overdue_rate"] / total_rate
    return summary


def _prepare_bill_amount_columns(
    df: pd.DataFrame,
    mob_windows: list[int],
    denominator_col: str,
    denominator_divisor: float,
) -> None:
    denominator = pd.to_numeric(df[denominator_col], errors="coerce") / denominator_divisor
    for mob_window in mob_windows:
        label_col = f"mob{mob_window}_30"
        if label_col not in df.columns:
            continue
        df[f"mob{mob_window}_30_出账"] = np.where(df[label_col].notna(), denominator, np.nan)


def _score_bins_with_minus_one(score: pd.Series, bins: int) -> pd.Series:
    result = pd.Series(index=score.index, dtype="object")
    minus_one = score == -1
    result.loc[minus_one] = "-1"
    other = score.loc[~minus_one].dropna()
    if other.empty:
        return result
    q = min(bins, int(other.nunique()))
    if q < 2:
        result.loc[other.index] = "0"
        return result
    labels = [str(i) for i in range(q)]
    ranked = other.rank(method="first")
    result.loc[other.index] = pd.qcut(ranked, q=q, labels=labels, duplicates="drop").astype(str)
    return result


def _filter_channel(
    df: pd.DataFrame,
    channel_col: str | None,
    channel: str,
    channel_groups: dict[str, list[str]] | None,
) -> pd.DataFrame:
    if channel == "ALL" or not channel_col or channel_col not in df.columns:
        return df.copy()
    if channel_groups and channel in channel_groups:
        return df.loc[df[channel_col].isin(channel_groups[channel])].copy()
    return df.loc[df[channel_col] == channel].copy()


def _plot_amount_overdue_summary(summary: pd.DataFrame, output_path: Path) -> Path:
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    plt.rcParams["font.sans-serif"] = ["SimHei", "Microsoft YaHei", "Arial Unicode MS"]
    plt.rcParams["axes.unicode_minus"] = False

    plot_df = summary.copy()
    plot_df["score_bin"] = plot_df["score_bin"].astype(str)
    x_values = np.arange(len(plot_df))

    fig, ax1 = plt.subplots(figsize=(11, 4.8))
    ax1.bar(x_values, plot_df["count"], color="#8ecae6", alpha=0.78, label="count")
    ax1.set_ylabel("count")
    ax1.tick_params(axis="y")

    ax2 = ax1.twinx()
    ax2.plot(
        x_values,
        plot_df["amount_overdue_rate"],
        color="#d62828",
        marker="o",
        linewidth=1.8,
        label="amount overdue rate",
    )
    ax2.set_ylabel("amount overdue rate")
    ax2.tick_params(axis="y")

    title = f"{summary['channel'].iat[0]} {summary['mob'].iat[0]} {summary['score'].iat[0]}"
    ax1.set_title(title)
    ax1.set_xticks(x_values)
    ax1.set_xticklabels(plot_df["score_bin"], rotation=0)
    ax1.set_xlabel("score bin")

    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left")
    fig.tight_layout()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(output_path, dpi=160)
    plt.close(fig)
    return output_path


def _safe_filename(value: str) -> str:
    return re.sub(r"[^0-9A-Za-z\u4e00-\u9fff._-]+", "_", str(value)).strip("_")
