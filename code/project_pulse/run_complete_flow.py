"""Project Pulse End-to-End Pipeline Orchestrator.

Runs all four independent modules in sequence:
1. jira_data_collection.py (Preflight + Jira API snapshot)
2. project_analysis.py (Bottom-up rollups + health/label/holiday checks)
3. excel_reporting.py (Audit Excel workbook)
4. powerpoint_reporting.py (Executive/Program/Domain slide deck)

Stops cleanly if the user declines the Jira preflight prompt [N].
"""

import json
import os
import subprocess
import sys
from pathlib import Path
from path_manager import ROOT, ensure, resolve

SCRIPT_DIR = Path(__file__).resolve().parent


def _read_json(path: Path) -> dict:
    return json.loads(path.read_text(encoding="utf-8")) if path.is_file() else {}


def get_output_paths() -> dict[str, Path]:
    """Resolve output file paths dynamically from stage configs (supports folder prefixes)."""
    q_out = _read_json(resolve("config_query.json")).get("output", {})
    a_out = _read_json(resolve("config_analysis.json")).get("output", {})
    r_out = _read_json(resolve("config_reporting.json")).get("output", {})

    return {
        "snapshot": resolve(q_out.get("snapshot_file", "output/data/jira_scope_snapshot.json")),
        "analysis": resolve(a_out.get("analysis_file", "output/data/project_analysis.json")),
        "excel": resolve(a_out.get("excel_file", "output/data/project_forecast_report.xlsx")),
        "pptx": resolve(r_out.get("pptx_file", "output/reports/project_forecast.pptx")),
    }


def run_stage(script_name: str) -> None:
    env = dict(os.environ)
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    print(f"\n> {script_name}")
    result = subprocess.run(
        [sys.executable, str(SCRIPT_DIR / script_name)],
        cwd=SCRIPT_DIR,
        env=env,
        check=False,
    )
    if result.returncode != 0:
        raise SystemExit(result.returncode)


def main() -> None:
    ensure()
    outputs = get_output_paths()
    snapshot_file = outputs["snapshot"]
    snapshot_file.unlink(missing_ok=True)

    run_stage("jira_data_collection.py")

    if not snapshot_file.exists():
        print()
        print("=" * 72)
        print("RUN CANCELLED")
        print("=" * 72)
        print("The Jira query was not executed. Downstream analysis and reporting skipped.")
        print("=" * 72)
        return

    run_stage("project_analysis.py")
    run_stage("excel_reporting.py")
    run_stage("powerpoint_reporting.py")

    print()
    print("=" * 72)
    print("PROJECT PULSE COMPLETE")
    print("=" * 72)
    print(f"Snapshot:   {outputs['snapshot']}")
    print(f"Analysis:   {outputs['analysis']}")
    print(f"Excel:      {outputs['excel']}")
    print(f"PowerPoint: {outputs['pptx']}")


if __name__ == "__main__":
    main()