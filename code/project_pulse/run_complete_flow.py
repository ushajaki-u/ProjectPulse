"""Project Pulse End-to-End Pipeline Orchestrator.

Runs all four independent modules in sequence:
1. jira_data_collection.py (Preflight + Jira API snapshot)
2. project_analysis.py (Bottom-up rollups + health/label/holiday checks)
3. excel_reporting.py (Audit Excel workbook)
4. powerpoint_reporting.py (Executive/Program/Domain slide deck)

Stops cleanly if the user declines the Jira preflight prompt [N].
"""

import os
import subprocess
import sys
from path_manager import ROOT, ensure

SNAPSHOT_FILE = ROOT / "output" / "data" / "jira_scope_snapshot.json"


def run_stage(script_name):
    env = dict(os.environ)
    env["PYTHONDONTWRITEBYTECODE"] = "1"
    print(f"\n> {script_name}")
    result = subprocess.run(
        [sys.executable, script_name],
        cwd=ROOT,
        env=env,
        check=False,
    )
    if result.returncode != 0:
        raise SystemExit(result.returncode)


def main():
    ensure()
    SNAPSHOT_FILE.unlink(missing_ok=True)

    run_stage("jira_data_collection.py")

    if not SNAPSHOT_FILE.exists():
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
    print(f"Snapshot: {SNAPSHOT_FILE}")
    print(f"Analysis: {ROOT / 'output' / 'data' / 'project_analysis.json'}")
    print(f"Excel: {ROOT / 'output' / 'data' / 'project_forecast_report.xlsx'}")
    print(f"PowerPoint: {ROOT / 'output' / 'reports' / 'project_forecast.pptx'}")


if __name__ == "__main__":
    main()
