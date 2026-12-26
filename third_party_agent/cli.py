"""Command-line entry point."""

from __future__ import annotations

import argparse
import sys
import warnings

from .demo_data import generate_demo_data
from .orchestrator import run_task


def main(argv: list[str] | None = None) -> int:
    """Run the CLI."""
    warnings.filterwarnings("ignore", category=FutureWarning, module=r"sklearn\..*")
    warnings.filterwarnings(
        "ignore",
        message=r"This Pipeline instance is not fitted yet.*",
        category=FutureWarning,
    )
    parser = argparse.ArgumentParser(prog="third-party-agent")
    subparsers = parser.add_subparsers(dest="command", required=True)

    run_parser = subparsers.add_parser("run", help="Run a task config.")
    run_parser.add_argument("config", help="Path to YAML config.")

    demo_parser = subparsers.add_parser("generate-demo", help="Generate demo data.")
    demo_parser.add_argument(
        "--output-dir", default="examples/data", help="Output directory."
    )
    demo_parser.add_argument("--rows", type=int, default=6000)

    args = parser.parse_args(argv)
    if args.command == "generate-demo":
        paths = generate_demo_data(args.output_dir, args.rows)
        for name, path in paths.items():
            print(f"{name}: {path}")
        return 0

    result = run_task(args.config)
    print(f"Excel report: {result['excel_path']}")
    if result.get("standard_report_dir"):
        print(f"Standard report folder: {result['standard_report_dir']}")
    if result.get("amount_overdue_outputs"):
        outputs = result["amount_overdue_outputs"]
        print(f"Amount overdue summary: {outputs.get('summary_path')}")
        print(f"Amount overdue chart dir: {outputs.get('chart_dir')}")
    print(f"Summary: {result['summary_path']}")
    print(f"Decision: {result['summary']['decision']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
