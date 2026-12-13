"""Command-line interface for Delivery Plan Generator."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .application import generate
from .validation import ConfigError

DEFAULT_CONFIG_PATH = Path(__file__).resolve().parents[1] / "sddr_config.json"


def resolve_default_config(cwd: Path | None = None) -> Path:
    """Return ./sddr_config.json if present in cwd, otherwise the package root sddr_config.json."""
    local_config = (cwd or Path.cwd()) / "sddr_config.json"
    return local_config if local_config.is_file() else DEFAULT_CONFIG_PATH


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Generate PowerPoint and Excel delivery-plan views from JSON."
    )
    parser.add_argument(
        "config",
        nargs="?",
        default=None,
        help="Path to JSON configuration (defaults to config.json)",
    )
    parser.add_argument("--output-dir", help="Optional output directory")
    args = parser.parse_args(argv)

    config_path = Path(args.config) if args.config else resolve_default_config()

    try:
        project = generate(config_path, args.output_dir)
        print(f"PASS: Validated project '{project.name}'.")

        output_dir = (
            Path(args.output_dir)
            if args.output_dir
            else config_path.resolve().parent
        )
        if "swimlane" in project.outputs:
            print(f"Created: {output_dir / project.pptx_file}")
        if "gantt" in project.outputs or "excel_grouped_plan" in project.outputs:
            print(f"Created: {output_dir / project.xlsx_file}")
        return 0

    except ConfigError as exc:
        print(str(exc), file=sys.stderr)
        return 2
    except Exception as exc:
        print(
            f"ERROR: Generation failed: {type(exc).__name__}: {exc}",
            file=sys.stderr,
        )
        return 1


if __name__ == "__main__":
    raise SystemExit(main())