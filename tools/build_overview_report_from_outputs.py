"""Build a lightweight workbook containing the testing overview sheet."""

from __future__ import annotations

import argparse
from pathlib import Path
import sys

import pandas as pd


WORKSPACE = Path(__file__).resolve().parents[1]
if str(WORKSPACE) not in sys.path:
    sys.path.insert(0, str(WORKSPACE))

from third_party_agent.config import load_config, resolve_path  # noqa: E402
from third_party_agent.metrics import correlation_matrix  # noqa: E402
from third_party_agent.pipelines import _build_overview_tables  # noqa: E402
from third_party_agent.reporting import write_excel_report  # noqa: E402


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--config", required=True)
    parser.add_argument("--data", required=True)
    parser.add_argument("--metrics", required=True)
    parser.add_argument("--output", required=True)
    args = parser.parse_args()

    config = load_config(args.config)
    data = pd.read_parquet(args.data)
    metrics_df = pd.read_excel(args.metrics, sheet_name="overall", header=5)
    score_test = config.get("score_test", {})
    score_cols = sorted(
        set(score_test.get("target_scores", []) + list(score_test.get("benchmark_by_channel", {}).values()))
    )
    corr = correlation_matrix(data, [col for col in score_cols if col in data.columns]).reset_index().rename(
        columns={"index": "score"}
    )
    diagnostics = {
        "source_type": "joined",
        "base_rows": len(data),
        "third_rows": len(data),
        "joined_rows": len(data),
        "join_keys": [],
        "match_rate": 1.0,
        "row_growth_rate": 1.0,
    }
    overview = _build_overview_tables(
        config=config,
        context={"data": data, "join_diagnostics": diagnostics},
        data=data,
        metrics_df=metrics_df,
        correlation_df=corr,
        cross_nested={},
    )
    write_excel_report(Path(args.output), {}, {"\u6d4b\u8bd5\u7efc\u8ff0": overview})
    print(f"overview_report={Path(args.output).resolve()}")


if __name__ == "__main__":
    main()
