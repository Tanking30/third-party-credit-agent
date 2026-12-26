"""Smoke tests for score and feature pipelines."""

from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from third_party_agent.demo_data import generate_demo_data
from third_party_agent.orchestrator import run_task


def _check_report(path: Path) -> None:
    workbook = load_workbook(path, read_only=True)
    try:
        assert len(workbook.sheetnames) == 16
        for sheet in workbook:
            assert any(isinstance(v, (int, float)) for row in sheet.values for v in row), sheet.title
    finally:
        workbook.close()


def test_score_demo_runs() -> None:
    generate_demo_data("examples/data", rows=1200)
    result = run_task("examples/config_score_demo.yaml")
    _check_report(Path(result["excel_path"]))
    assert result["summary"]["decision"] in {"建议接入", "谨慎接入"}


def test_feature_demo_runs() -> None:
    generate_demo_data("examples/data", rows=1200)
    result = run_task("examples/config_feature_demo.yaml")
    _check_report(Path(result["excel_path"]))
    assert result["summary"]["decision"] in {"建议接入", "谨慎接入"}

