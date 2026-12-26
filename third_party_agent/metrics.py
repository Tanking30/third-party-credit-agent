"""Credit model metrics and analysis tables."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

import numpy as np
import pandas as pd
from scipy.stats import ks_2samp
from sklearn import metrics as sk_metrics


def binary_auc(y_true: pd.Series, score: pd.Series) -> float:
    """Calculate orientation-invariant AUC."""
    frame = pd.DataFrame({"y": y_true, "score": score}).replace(
        r"^\s*$", np.nan, regex=True
    )
    frame = frame.apply(pd.to_numeric, errors="coerce").dropna()
    if frame.empty or frame["y"].nunique() < 2 or frame["score"].nunique() < 2:
        return np.nan
    auc = sk_metrics.roc_auc_score(frame["y"], frame["score"])
    return float(max(auc, 1 - auc))


def binary_ks(y_true: pd.Series, score: pd.Series) -> float:
    """Calculate KS statistic for a binary target."""
    frame = pd.DataFrame({"y": y_true, "score": score}).replace(
        r"^\s*$", np.nan, regex=True
    )
    frame = frame.apply(pd.to_numeric, errors="coerce").dropna()
    if frame.empty or frame["y"].nunique() < 2 or frame["score"].nunique() < 2:
        return np.nan
    bad_scores = frame.loc[frame["y"] == 1, "score"]
    good_scores = frame.loc[frame["y"] == 0, "score"]
    if bad_scores.empty or good_scores.empty:
        return np.nan
    return float(ks_2samp(bad_scores, good_scores).statistic)


def information_value(
    df: pd.DataFrame, feature_col: str, target_col: str, bins: int = 10
) -> float:
    """Calculate IV with equal-frequency numeric binning."""
    frame = df[[feature_col, target_col]].copy()
    frame[target_col] = pd.to_numeric(frame[target_col], errors="coerce")
    frame[feature_col] = pd.to_numeric(frame[feature_col], errors="coerce")
    frame = frame.dropna()
    if frame.empty or frame[target_col].nunique() < 2:
        return np.nan
    try:
        frame["bin"] = pd.qcut(
            frame[feature_col].rank(method="first"),
            q=min(bins, frame[feature_col].nunique()),
            duplicates="drop",
        )
    except ValueError:
        return np.nan

    total_bad = (frame[target_col] == 1).sum()
    total_good = (frame[target_col] == 0).sum()
    if total_bad == 0 or total_good == 0:
        return np.nan

    grouped = frame.groupby("bin", observed=False)[target_col].agg(["count", "sum"])
    grouped["bad"] = grouped["sum"]
    grouped["good"] = grouped["count"] - grouped["sum"]
    eps = 1e-8
    grouped["bad_pct"] = grouped["bad"] / total_bad + eps
    grouped["good_pct"] = grouped["good"] / total_good + eps
    grouped["woe"] = np.log(grouped["bad_pct"] / grouped["good_pct"])
    grouped["iv"] = (grouped["bad_pct"] - grouped["good_pct"]) * grouped["woe"]
    return float(grouped["iv"].sum())


def iv_table(
    df: pd.DataFrame,
    feature_cols: list[str],
    target_col: str,
    bins: int = 10,
) -> pd.DataFrame:
    """Calculate IV for many features."""
    rows = []
    for col in feature_cols:
        if col not in df.columns:
            continue
        rows.append({"feature": col, "iv": information_value(df, col, target_col, bins)})
    return pd.DataFrame(rows).sort_values("iv", ascending=False)


@dataclass
class VintageResult:
    """Vintage result collections."""

    ks_tables: dict[str, pd.DataFrame] = field(default_factory=dict)
    auc_tables: dict[str, pd.DataFrame] = field(default_factory=dict)
    ks_gain_tables: dict[str, pd.DataFrame] = field(default_factory=dict)
    auc_gain_tables: dict[str, pd.DataFrame] = field(default_factory=dict)
    mob_count: pd.DataFrame = field(default_factory=pd.DataFrame)
    mob_bad_count: pd.DataFrame = field(default_factory=pd.DataFrame)


def vintage_tables(
    df: pd.DataFrame,
    score_cols: list[str],
    mob_cols: list[str],
    time_col: str,
    benchmark_col: str | None = None,
) -> VintageResult:
    """Calculate KS/AUC vintage and optional benchmark gains."""
    data = df.copy()
    data[time_col] = pd.to_datetime(data[time_col])
    data["month"] = data[time_col].dt.strftime("%Y-%m")

    result = VintageResult()
    existing_scores = [col for col in score_cols if col in data.columns]
    existing_mobs = [col for col in mob_cols if col in data.columns]

    for score in existing_scores:
        ks_rows: list[dict[str, Any]] = []
        auc_rows: list[dict[str, Any]] = []
        for month, month_df in data.groupby("month"):
            row_ks = {"month": month}
            row_auc = {"month": month}
            for mob in existing_mobs:
                row_ks[mob] = binary_ks(month_df[mob], month_df[score])
                row_auc[mob] = binary_auc(month_df[mob], month_df[score])
            ks_rows.append(row_ks)
            auc_rows.append(row_auc)
        result.ks_tables[score] = pd.DataFrame(ks_rows)
        result.auc_tables[score] = pd.DataFrame(auc_rows)

    result.mob_count = (
        data.groupby("month")[existing_mobs].count().reset_index()
        if existing_mobs
        else pd.DataFrame()
    )
    result.mob_bad_count = (
        data.groupby("month")[existing_mobs].sum().reset_index()
        if existing_mobs
        else pd.DataFrame()
    )

    if benchmark_col and benchmark_col in result.ks_tables:
        benchmark_ks = result.ks_tables[benchmark_col].set_index("month")
        benchmark_auc = result.auc_tables[benchmark_col].set_index("month")
        for score in existing_scores:
            if score == benchmark_col:
                continue
            ks_gain = result.ks_tables[score].set_index("month") - benchmark_ks
            auc_gain = result.auc_tables[score].set_index("month") - benchmark_auc
            result.ks_gain_tables[f"{score}__minus__{benchmark_col}"] = (
                ks_gain.reset_index()
            )
            result.auc_gain_tables[f"{score}__minus__{benchmark_col}"] = (
                auc_gain.reset_index()
            )
    return result


def overall_metrics(
    df: pd.DataFrame, score_cols: list[str], label_col: str
) -> pd.DataFrame:
    """Calculate overall KS/AUC for many scores."""
    rows = []
    for score in score_cols:
        if score not in df.columns:
            continue
        rows.append(
            {
                "score": score,
                "coverage": float(df[score].notna().mean()),
                "ks": binary_ks(df[label_col], df[score]),
                "auc": binary_auc(df[label_col], df[score]),
            }
        )
    return pd.DataFrame(rows).sort_values("ks", ascending=False)


def correlation_matrix(df: pd.DataFrame, score_cols: list[str]) -> pd.DataFrame:
    """Calculate score correlation matrix."""
    existing = [col for col in score_cols if col in df.columns]
    if not existing:
        return pd.DataFrame()
    numeric = df[existing].apply(pd.to_numeric, errors="coerce")
    return numeric.corr(method="pearson", min_periods=1)


def cross_table(
    df: pd.DataFrame,
    row_score: str,
    col_value: str,
    label_col: str,
    row_bins: int = 5,
    col_bins: int = 5,
) -> dict[str, pd.DataFrame]:
    """Build count, bad count, and bad rate cross tables."""
    data = df[[row_score, col_value, label_col]].copy()
    data[row_score] = pd.to_numeric(data[row_score], errors="coerce")
    data[label_col] = pd.to_numeric(data[label_col], errors="coerce")
    data = data.dropna(subset=[row_score, col_value, label_col])
    if data.empty:
        return {}

    data[f"{row_score}_bin"] = _qcut_labels(data[row_score], row_bins)
    if pd.api.types.is_numeric_dtype(data[col_value]):
        data[f"{col_value}_bin"] = _qcut_labels(
            pd.to_numeric(data[col_value], errors="coerce"), col_bins
        )
    else:
        data[f"{col_value}_bin"] = data[col_value].astype(str)

    row_key = f"{row_score}_bin"
    col_key = f"{col_value}_bin"
    count = data.pivot_table(
        index=row_key,
        columns=col_key,
        values=label_col,
        aggfunc="count",
        fill_value=0,
        observed=False,
    )
    bad = data.pivot_table(
        index=row_key,
        columns=col_key,
        values=label_col,
        aggfunc="sum",
        fill_value=0,
        observed=False,
    )
    bad_rate = bad / count.replace(0, np.nan)
    return {
        "count": _with_totals(count),
        "bad_count": _with_totals(bad),
        "bad_rate": _bad_rate_with_totals(bad, count),
    }


def benchmark_segment_cross_tables(
    df: pd.DataFrame,
    benchmark_col: str,
    score_cols: list[str],
    label_cols: list[str],
    id_col: str = "order_number",
    base_filter_col: str | None = None,
    row_bins: int = 5,
    col_bins: int = 5,
) -> dict[str, pd.DataFrame]:
    """Build notebook-style benchmark-segment cross tables.

    The benchmark is first split into ``row_bins`` global buckets labelled
    0..N-1.  Within each benchmark bucket, each score is split into
    ``col_bins`` buckets labelled 1..N.  For every label column, the result
    contains count, bad-rate, and lift tables with benchmark buckets as rows
    and score buckets as columns.
    """
    required = [id_col, benchmark_col, *score_cols, *label_cols]
    if base_filter_col and base_filter_col not in required:
        required.append(base_filter_col)
    existing = [col for col in required if col in df.columns]
    if id_col not in existing or benchmark_col not in existing:
        return {}

    data = df[existing].copy()
    data[benchmark_col] = pd.to_numeric(data[benchmark_col], errors="coerce")
    if base_filter_col and base_filter_col in data.columns:
        data = data[data[base_filter_col].notna()]
    data = data.dropna(subset=[benchmark_col])
    if data.empty:
        return {}

    benchmark_bin_col = f"{benchmark_col}_bin5"
    benchmark_bins = _qcut_integer_labels(data[benchmark_col], row_bins, start=0)
    data[benchmark_bin_col] = benchmark_bins
    data = data.dropna(subset=[benchmark_bin_col])
    if data.empty:
        return {}
    data[benchmark_bin_col] = data[benchmark_bin_col].astype(int)

    score_bin_cols: dict[str, str] = {}
    for score in [benchmark_col, *score_cols]:
        if score not in data.columns:
            continue
        score_bin_col = f"{score}_bin"
        score_bin_cols[score] = score_bin_col
        data[score_bin_col] = np.nan
        for benchmark_bin in sorted(data[benchmark_bin_col].dropna().unique()):
            mask = data[benchmark_bin_col] == benchmark_bin
            labels = _qcut_integer_labels(
                pd.to_numeric(data.loc[mask, score], errors="coerce"),
                col_bins,
                start=1,
            )
            data.loc[mask, score_bin_col] = labels

    tables: dict[str, pd.DataFrame] = {}
    row_index = list(range(row_bins))
    col_index = list(range(1, col_bins + 1))
    for label_col in label_cols:
        if label_col not in data.columns:
            continue
        label_data = data[data[label_col].notna()].copy()
        if label_data.empty:
            continue
        label_data[label_col] = pd.to_numeric(label_data[label_col], errors="coerce")
        label_data = label_data.dropna(subset=[label_col])
        if label_data.empty:
            continue
        overall_rate = label_data[label_col].mean()
        for score, score_bin_col in score_bin_cols.items():
            score_data = label_data.dropna(subset=[score_bin_col]).copy()
            if score_data.empty:
                continue
            score_data[score_bin_col] = score_data[score_bin_col].astype(int)
            count = score_data.pivot_table(
                index=benchmark_bin_col,
                columns=score_bin_col,
                values=id_col,
                aggfunc="count",
                fill_value=0,
                observed=False,
            ).reindex(index=row_index, columns=col_index)
            bad_rate = score_data.pivot_table(
                index=benchmark_bin_col,
                columns=score_bin_col,
                values=label_col,
                aggfunc="mean",
                observed=False,
            ).reindex(index=row_index, columns=col_index)
            lift = bad_rate / overall_rate if overall_rate else bad_rate * np.nan
            tables[f"{score}__{label_col}__count"] = count
            tables[f"{score}__{label_col}__bad_rate"] = bad_rate
            tables[f"{score}__{label_col}__lift"] = lift
    return tables


def _qcut_labels(series: pd.Series, bins: int) -> pd.Series:
    ranked = series.rank(method="first")
    q = min(bins, int(series.nunique()))
    return pd.qcut(ranked, q=q, labels=[f"bin_{i}" for i in range(1, q + 1)])


def _qcut_integer_labels(series: pd.Series, bins: int, start: int) -> pd.Series:
    numeric = pd.to_numeric(series, errors="coerce")
    valid = numeric.dropna()
    if valid.empty:
        return pd.Series(np.nan, index=series.index)
    q = min(bins, int(valid.nunique()))
    if q <= 0:
        return pd.Series(np.nan, index=series.index)
    labels = list(range(start, start + q))
    try:
        cut = pd.qcut(numeric, q=q, labels=labels, duplicates="drop")
    except ValueError:
        ranked = numeric.rank(method="first")
        q = min(bins, int(ranked.dropna().nunique()))
        if q <= 0:
            return pd.Series(np.nan, index=series.index)
        labels = list(range(start, start + q))
        cut = pd.qcut(ranked, q=q, labels=labels, duplicates="drop")
    return pd.to_numeric(pd.Series(cut, index=series.index), errors="coerce")


def _with_totals(table: pd.DataFrame) -> pd.DataFrame:
    result = table.copy()
    result["total"] = result.sum(axis=1)
    result.loc["total"] = result.sum(axis=0)
    return result


def _bad_rate_with_totals(bad: pd.DataFrame, count: pd.DataFrame) -> pd.DataFrame:
    rate = bad / count.replace(0, np.nan)
    rate["total"] = bad.sum(axis=1) / count.sum(axis=1).replace(0, np.nan)
    total_row = bad.sum(axis=0) / count.sum(axis=0).replace(0, np.nan)
    total_row["total"] = bad.values.sum() / count.values.sum()
    rate.loc["total"] = total_row
    return rate
