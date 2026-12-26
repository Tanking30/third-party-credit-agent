from __future__ import annotations

from pathlib import Path

import pandas as pd

from third_party_agent.amount_overdue import generate_amount_overdue_outputs


def test_amount_overdue_outputs(tmp_path: Path) -> None:
    df = pd.DataFrame(
        {
            "order_number": range(20),
            "decision_time": pd.date_range("2025-04-01", periods=20, freq="D"),
            "qudao3": ["API"] * 20,
            "due_amt": [10000] * 20,
            "mob1_30": [0, 1] * 10,
            "mob1_30_amt": [0, 80] * 10,
            "score1": list(range(20)),
            "benchmark_api": list(range(20, 0, -1)),
        }
    )
    config = {
        "task": {"time_col": "decision_time", "channel_col": "qudao3"},
        "split": {"oot_start": "2025-04-01"},
        "score_test": {
            "channels": ["api"],
            "channel_groups": {"api": ["API"]},
            "target_scores": ["score1"],
            "benchmark_by_channel": {"api": "benchmark_api"},
        },
        "amount_overdue": {"enabled": True, "mob_windows": [1], "bins": 5},
    }

    outputs = generate_amount_overdue_outputs(df, config, tmp_path)

    assert outputs["chart_count"] == 2
    assert outputs["summary_path"].exists()
    assert len(list(outputs["chart_dir"].glob("*.png"))) == 2
