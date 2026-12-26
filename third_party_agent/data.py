"""Data joining, profiling, and sample splitting."""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any

import numpy as np
import pandas as pd


@dataclass
class JoinResult:
    """Joined data and join diagnostics."""

    data: pd.DataFrame
    diagnostics: dict[str, Any]


def normalize_missing_values(
    df: pd.DataFrame, missing_values: list[Any] | None = None
) -> pd.DataFrame:
    """Replace configured missing markers with NaN."""
    if not missing_values:
        return df
    normalized = df.copy()
    for marker in missing_values:
        normalized = normalized.replace(marker, np.nan)
    normalized = normalized.replace(r"^\s*$", np.nan, regex=True)
    return normalized


def join_data(
    base_df: pd.DataFrame,
    third_df: pd.DataFrame,
    join_keys: list[str],
    fallback_keys: list[str] | None = None,
) -> JoinResult:
    """Left join third-party data onto base data."""
    if third_df.empty:
        joined = base_df.copy()
        return JoinResult(
            joined,
            {
                "base_rows": len(base_df),
                "third_rows": 0,
                "joined_rows": len(joined),
                "join_keys": [],
                "match_rate": 1.0,
            },
        )

    keys = [key for key in join_keys if key in base_df.columns and key in third_df.columns]
    if not keys and fallback_keys:
        keys = [
            key
            for key in fallback_keys
            if key in base_df.columns and key in third_df.columns
        ]
    if not keys:
        raise ValueError("No usable join key exists in both base and third-party data.")

    before_rows = len(base_df)
    dedup_third = third_df.drop_duplicates(keys, keep="first")
    marker = "__third_match__"
    dedup_third[marker] = 1
    joined = base_df.merge(dedup_third, how="left", on=keys, suffixes=("", "_third"))
    match_rate = joined[marker].notna().mean()
    joined = joined.drop(columns=[marker])

    diagnostics = {
        "base_rows": before_rows,
        "third_rows": len(third_df),
        "third_rows_after_dedup": len(dedup_third),
        "joined_rows": len(joined),
        "join_keys": keys,
        "match_rate": float(match_rate),
        "row_growth_rate": float(len(joined) / before_rows) if before_rows else np.nan,
    }
    return JoinResult(joined, diagnostics)


def add_month_column(df: pd.DataFrame, time_col: str) -> pd.DataFrame:
    """Add a YYYY-MM month column from the task time column."""
    data = df.copy()
    data[time_col] = pd.to_datetime(data[time_col])
    data["month"] = data[time_col].dt.strftime("%Y-%m")
    return data


def profile_data(
    df: pd.DataFrame,
    target_cols: list[str],
    label_cols: list[str],
    channel_col: str | None,
    time_col: str,
) -> dict[str, pd.DataFrame]:
    """Build standard data quality tables."""
    data = add_month_column(df, time_col)

    overview = pd.DataFrame(
        [
            {
                "rows": len(data),
                "columns": data.shape[1],
                "start_time": data[time_col].min(),
                "end_time": data[time_col].max(),
            }
        ]
    )

    channel_counts = pd.DataFrame()
    if channel_col and channel_col in data.columns:
        channel_counts = (
            data.groupby(channel_col, dropna=False)
            .size()
            .rename("rows")
            .reset_index()
        )

    label_coverage = _coverage_by_month(data, label_cols)
    target_coverage = _coverage_by_month(data, target_cols)
    feature_profile = feature_coverage(data, target_cols)

    return {
        "overview": overview,
        "channel_counts": channel_counts,
        "label_coverage_by_month": label_coverage,
        "target_coverage_by_month": target_coverage,
        "target_profile": feature_profile,
    }


def feature_coverage(df: pd.DataFrame, columns: list[str]) -> pd.DataFrame:
    """Calculate coverage and distribution for columns."""
    rows = []
    for col in columns:
        if col not in df.columns:
            rows.append({"feature": col, "exists": False})
            continue
        series = df[col]
        numeric = pd.to_numeric(series, errors="coerce")
        row = {
            "feature": col,
            "exists": True,
            "coverage": float(series.notna().mean()),
            "missing_rate": float(series.isna().mean()),
            "nunique": int(series.nunique(dropna=True)),
            "zero_rate": float((numeric == 0).mean()) if numeric.notna().any() else np.nan,
            "mean": float(numeric.mean()) if numeric.notna().any() else np.nan,
            "min": float(numeric.min()) if numeric.notna().any() else np.nan,
            "p25": float(numeric.quantile(0.25)) if numeric.notna().any() else np.nan,
            "p50": float(numeric.quantile(0.5)) if numeric.notna().any() else np.nan,
            "p75": float(numeric.quantile(0.75)) if numeric.notna().any() else np.nan,
            "max": float(numeric.max()) if numeric.notna().any() else np.nan,
        }
        rows.append(row)
    return pd.DataFrame(rows)


def split_by_time(
    df: pd.DataFrame,
    time_col: str,
    train_start: str,
    train_end: str,
    oot_start: str | None = None,
    validation_frac: float = 0.25,
    validation_method: str = "chronological",
    random_seed: int = 0,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """Split data into train, validation, and OOT by application time."""
    data = df.copy()
    data[time_col] = pd.to_datetime(data[time_col])
    train_mask = (data[time_col] >= pd.Timestamp(train_start)) & (
        data[time_col] <= pd.Timestamp(train_end)
    )
    train_full = data.loc[train_mask].copy()
    if train_full.empty:
        raise ValueError("Training window has no rows.")
    if validation_method == "random":
        np.random.seed(random_seed)
        threshold = int(round(validation_frac * 100))
        random_mask = np.random.randint(1, 101, len(data)) <= threshold
        validation_index = data.index[train_mask & random_mask]
        train_index = data.index[train_mask & ~random_mask]
        validation = data.loc[validation_index].copy()
        train = data.loc[train_index].copy()
    else:
        train_full = train_full.sort_values(time_col)
        split_idx = max(1, int(len(train_full) * (1 - validation_frac)))
        train = train_full.iloc[:split_idx].copy()
        validation = train_full.iloc[split_idx:].copy()
    if validation.empty:
        validation = train.copy()

    if oot_start:
        oot = data.loc[data[time_col] >= pd.Timestamp(oot_start)].copy()
    else:
        oot = data.loc[data[time_col] > pd.Timestamp(train_end)].copy()
    if oot.empty:
        oot = validation.copy()
    return train, validation, oot


def _coverage_by_month(df: pd.DataFrame, columns: list[str]) -> pd.DataFrame:
    existing = [col for col in columns if col in df.columns]
    if not existing:
        return pd.DataFrame()
    rows = []
    for month, group in df.groupby("month"):
        row = {"month": month, "rows": len(group)}
        for col in existing:
            row[f"{col}_coverage"] = float(group[col].notna().mean())
            if pd.api.types.is_numeric_dtype(group[col]):
                row[f"{col}_bad_count"] = float(group[col].sum(skipna=True))
        rows.append(row)
    return pd.DataFrame(rows)
