"""Configuration loading and validation."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import yaml


class ConfigError(ValueError):
    """Raised when task configuration is invalid."""


def load_config(config_path: str | Path) -> dict[str, Any]:
    """Load a YAML configuration file."""
    path = Path(config_path)
    if not path.exists():
        raise ConfigError(f"Config file does not exist: {path}")
    with path.open("r", encoding="utf-8") as file:
        config = yaml.safe_load(file) or {}
    if not isinstance(config, dict):
        raise ConfigError("Config root must be a mapping.")
    config["_config_path"] = str(path.resolve())
    return config


def validate_config(config: dict[str, Any]) -> None:
    """Validate required fields for a task."""
    task = config.get("task", {})
    paths = config.get("paths", {})
    join = config.get("join", {})
    data_sources = config.get("data_sources", {})
    has_joined_source = bool(data_sources.get("joined"))

    required_task = ["task_name", "task_type", "label_y", "time_col"]
    missing = [key for key in required_task if not task.get(key)]
    if missing:
        raise ConfigError(f"Missing task fields: {missing}")
    if task["task_type"] not in {"score", "feature"}:
        raise ConfigError("task.task_type must be 'score' or 'feature'.")
    if not paths.get("output_dir"):
        raise ConfigError("paths.output_dir is required.")
    if has_joined_source:
        joined = data_sources["joined"]
        joined_type = joined.get("type", "csv").lower()
        if joined_type == "odps":
            if not joined.get("table"):
                raise ConfigError("data_sources.joined.table is required for odps sources.")
        elif not joined.get("path") and joined_type != "none":
            raise ConfigError("data_sources.joined.path is required.")
    else:
        if not join.get("keys"):
            raise ConfigError("join.keys is required unless data_sources.joined is used.")
        if not data_sources.get("base"):
            raise ConfigError("data_sources.base is required unless data_sources.joined is used.")

    if task["task_type"] == "score":
        score_test = config.get("score_test", {})
        if not score_test.get("target_scores"):
            raise ConfigError("score_test.target_scores is required.")
        if not score_test.get("benchmark_by_channel"):
            raise ConfigError("score_test.benchmark_by_channel is required.")

    if task["task_type"] == "feature":
        feature_test = config.get("feature_test", {})
        if not feature_test:
            raise ConfigError("feature_test section is required.")

    _validate_standard_report_mode(config)


def _validate_standard_report_mode(config: dict[str, Any]) -> None:
    """Validate report generation mode so runs do not silently switch logic."""
    report_cfg = config.get("standard_reports", {}) or {}
    enabled = bool(report_cfg.get("enabled"))
    style_from_generic = bool(report_cfg.get("style_from_generic"))
    use_existing_only = bool(report_cfg.get("use_existing_only"))
    report_dir = report_cfg.get("report_dir")

    selected_modes = sum(
        [
            use_existing_only,
            style_from_generic,
            enabled and not use_existing_only and not style_from_generic,
        ]
    )
    if selected_modes > 1:
        raise ConfigError(
            "standard_reports mode is ambiguous: choose only one of "
            "use_existing_only, style_from_generic, or enabled standard merge."
        )

    if use_existing_only:
        if not enabled:
            raise ConfigError("standard_reports.use_existing_only requires enabled: true.")
        if style_from_generic:
            raise ConfigError(
                "standard_reports.use_existing_only cannot be combined with style_from_generic."
            )
        if not report_dir:
            raise ConfigError("standard_reports.use_existing_only requires report_dir.")

    if style_from_generic and report_dir:
        raise ConfigError(
            "standard_reports.style_from_generic computes from the joined table; "
            "remove report_dir or switch to use_existing_only."
        )


def resolve_path(config: dict[str, Any], value: str | Path) -> Path:
    """Resolve a config path relative to the config file directory."""
    path = Path(value)
    if path.is_absolute():
        return path
    config_path = Path(config.get("_config_path", ".")).resolve()
    return (config_path.parent / path).resolve()
