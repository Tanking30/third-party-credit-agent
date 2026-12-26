"""Generate deterministic demo data for smoke testing."""

from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook


def generate_demo_data(output_dir: str | Path, rows: int = 6000) -> dict[str, Path]:
    """Generate score and feature demo data with meaningful third-party lift."""
    rng = np.random.default_rng(20260520)
    output = Path(output_dir)
    output.mkdir(parents=True, exist_ok=True)

    order_number = np.arange(1, rows + 1)
    months = pd.date_range("2025-01-01", periods=12, freq="MS")
    decision_time = rng.choice(months, size=rows) + pd.to_timedelta(
        rng.integers(0, 25, size=rows), unit="D"
    )
    channels = rng.choice(["API", "信息流", "短信", "APP自然流量"], size=rows, p=[0.35, 0.3, 0.15, 0.2])
    base_risk = rng.normal(0, 1, size=rows)
    third_signal = rng.normal(0, 1, size=rows)
    weak_signal = rng.normal(0, 1, size=rows)
    channel_adj = np.where(channels == "API", 0.15, np.where(channels == "信息流", 0.05, 0.0))
    logit = -1.65 + 0.85 * base_risk + 0.75 * third_signal + channel_adj
    bad_prob = 1 / (1 + np.exp(-logit))
    mob3_30 = rng.binomial(1, bad_prob)

    base = pd.DataFrame(
        {
            "order_number": order_number,
            "random_id": [f"RID{x:06d}" for x in order_number],
            "decision_time": decision_time,
            "qudao3": channels,
            "label": "正常",
            "sample_type": rng.choice([1, 0], size=rows, p=[0.72, 0.28]),
            "final_amt": rng.normal(8000, 2500, rows).clip(500, 30000),
            "due_amt": rng.normal(5000, 2000, rows).clip(100, 20000),
            "百融m3非银多头": rng.poisson(2.5 + np.clip(base_risk, -1, 2), rows),
            "同盾m3非银多头": rng.poisson(2.0 + np.clip(base_risk, -1, 2), rows),
            "education_int": rng.choice([1, 2, 3, 4], size=rows, p=[0.2, 0.32, 0.32, 0.16]),
            "monthly_income_int": rng.choice([1, 2, 3, 4, 5, 6], size=rows, p=[0.1, 0.2, 0.3, 0.22, 0.13, 0.05]),
            "已婚": rng.binomial(1, 0.55, rows),
            "有房贷": rng.binomial(1, 0.18, rows),
            "本科以上学历": rng.binomial(1, 0.25, rows),
            "人行": _sigmoid(0.6 * base_risk + rng.normal(0, 0.75, rows)),
            "benchmark_api": _sigmoid(0.9 * base_risk + rng.normal(0, 0.55, rows)),
            "benchmark_xxl": _sigmoid(0.75 * base_risk + rng.normal(0, 0.65, rows)),
            "benchmark_all": _sigmoid(0.82 * base_risk + rng.normal(0, 0.6, rows)),
            "mob3_30": mob3_30,
        }
    )
    for i in range(1, 13):
        noise = rng.normal(0, 0.12 + i * 0.01, rows)
        prob = np.clip(bad_prob + noise, 0.01, 0.95)
        label = rng.binomial(1, prob)
        # Later MOBs are unavailable for the latest months.
        unavailable = pd.to_datetime(decision_time).month > (13 - min(i, 11))
        base[f"mob{i}_30"] = np.where(unavailable, np.nan, label)

    third_scores = pd.DataFrame(
        {
            "order_number": order_number,
            "third_score_alpha": _sigmoid(1.0 * third_signal + 0.25 * base_risk + rng.normal(0, 0.5, rows)),
            "third_score_beta": _sigmoid(0.55 * third_signal + rng.normal(0, 0.8, rows)),
            "third_score_weak": _sigmoid(0.15 * weak_signal + rng.normal(0, 1.0, rows)),
        }
    )
    miss_mask = rng.random(rows) < 0.08
    third_scores.loc[miss_mask, "third_score_beta"] = np.nan

    feature_data = pd.DataFrame(
        {
            "order_number": order_number,
            "tp_feat_signal_1": third_signal + rng.normal(0, 0.35, rows),
            "tp_feat_signal_2": 0.6 * third_signal + rng.normal(0, 0.6, rows),
            "tp_feat_base_corr": 0.7 * base_risk + rng.normal(0, 0.5, rows),
            "tp_feat_noise_1": rng.normal(0, 1, rows),
            "tp_feat_noise_2": rng.normal(0, 1, rows),
        }
    )
    feature_data.loc[rng.random(rows) < 0.05, "tp_feat_signal_2"] = np.nan
    joined_scores = base.merge(third_scores, on="order_number", how="left")
    joined_features = base.merge(feature_data, on="order_number", how="left")

    paths = {
        "template": output / "demo_template.xlsx",
        "base": output / "demo_base.csv",
        "third_scores": output / "demo_third_scores.csv",
        "third_features": output / "demo_third_features.csv",
        "joined_scores": output / "demo_joined_scores.csv",
        "joined_features": output / "demo_joined_features.csv",
    }
    Workbook().save(paths["template"])
    base.to_csv(paths["base"], index=False, encoding="utf-8-sig")
    third_scores.to_csv(paths["third_scores"], index=False, encoding="utf-8-sig")
    feature_data.to_csv(paths["third_features"], index=False, encoding="utf-8-sig")
    joined_scores.to_csv(paths["joined_scores"], index=False, encoding="utf-8-sig")
    joined_features.to_csv(paths["joined_features"], index=False, encoding="utf-8-sig")
    return paths


def _sigmoid(values: np.ndarray) -> np.ndarray:
    return 1 / (1 + np.exp(-values))
