"""Build demo_score_test_三方测试报告.xlsx from a standard report folder."""

from __future__ import annotations

import argparse
from pathlib import Path
import sys


WORKSPACE = Path(__file__).resolve().parents[1]
if str(WORKSPACE) not in sys.path:
    sys.path.insert(0, str(WORKSPACE))

from third_party_agent.tencent_standard_report import (  # noqa: E402
    DEFAULT_TEMPLATE,
    build_tencent_merged_workbook,
)


DEFAULT_SOURCE = (
    WORKSPACE
    / "outputs"
    / "tencent_standard_clone"
    / "\u8054\u5408\u6570\u636e\u5efa\u6a21_\u817e\u8baf\u65b0"
)
DEFAULT_OUTPUT = (
    WORKSPACE
    / "outputs"
    / "demo_score_test"
    / "report"
    / "demo_score_test_\u4e09\u65b9\u6d4b\u8bd5\u62a5\u544a.xlsx"
)


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--source", type=Path, default=DEFAULT_SOURCE)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--template", type=Path, default=DEFAULT_TEMPLATE)
    args = parser.parse_args()

    output = build_tencent_merged_workbook(
        source_report_dir=args.source,
        output_path=args.output,
        template_path=args.template,
    )
    print(f"merged_report={output.resolve()}")


if __name__ == "__main__":
    main()
