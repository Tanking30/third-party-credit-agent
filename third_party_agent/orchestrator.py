"""Pipeline orchestration."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from .config import load_config, validate_config
from .pipelines import (
    run_existing_standard_report_pipeline,
    run_feature_pipeline,
    run_score_pipeline,
)


def run_task(config_path: str | Path) -> dict[str, Any]:
    """Run a configured third-party testing task."""
    config = load_config(config_path)
    validate_config(config)
    if config.get("standard_reports", {}).get("use_existing_only"):
        return run_existing_standard_report_pipeline(config)
    if config["task"]["task_type"] == "score":
        return run_score_pipeline(config)
    return run_feature_pipeline(config)
