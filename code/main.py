"""Project Delivery & Intelligence Suite — Unified Entry Point."""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
PROJECTS_DIR = BASE_DIR / "projects"
PULSE_DIR = BASE_DIR / "project_pulse"
DPG_DIR = BASE_DIR / "delivery_plan_generator"


def discover_projects() -> list[Path]:
    """Return sorted list of project directories containing a config.json."""
    if not PROJECTS_DIR.exists():
        return []
    return sorted(
        p for p in PROJECTS_DIR.iterdir()
        if p.is_dir() and (p / "config.json").is_file()
    )


def select_project(projects: list[Path]) -> Path:
    """Prompt user to choose a project workspace."""
    if not projects:
        print(f"No projects found in {PROJECTS_DIR}. Create e.g. projects/SDDR/config.json.")
        raise SystemExit(1)

    if len(projects) == 1:
        print(f"Loaded project workspace: {projects[0].name}")
        return projects[0]

    print("\nAvailable Project Workspaces:")
    for idx, proj in enumerate(projects, start=1):
        print(f"  [{idx}] {proj.name}")

    while True:
        choice = input("\nSelect project number: ").strip()
        if choice.isdigit() and 1 <= int(choice) <= len(projects):
            return projects[int(choice) - 1]
        print("Invalid selection. Enter a valid project number.")


def prefix_filename(rel_path: str, prefix: str) -> str:
    """Prefix the filename portion of a path with '<folder>_' if not already prefixed."""
    p = Path(rel_path)
    tag = f"{prefix.lower()}_"
    if p.name.lower().startswith(tag):
        return rel_path
    return str(p.with_name(f"{tag}{p.name}")).replace("\\", "/")


def sync_pulse_configs(workspace_dir: Path, unified_cfg: dict) -> None:
    """Materialize stage configs inside the project workspace with folder-prefixed outputs."""
    prefix = workspace_dir.name.lower()
    raw_in = unified_cfg.get("input", {})
    raw_out = unified_cfg.get("output", {})

    snapshot_path = prefix_filename(
        raw_out.get("snapshot_file", "output/data/jira_scope_snapshot.json"), prefix
    )
    analysis_path = prefix_filename(
        raw_out.get("analysis_file", "output/data/project_analysis.json"), prefix
    )
    excel_path = prefix_filename(
        raw_out.get("excel_file", "output/data/project_forecast_report.xlsx"), prefix
    )
    pptx_path = prefix_filename(
        raw_out.get("pptx_file", "output/reports/project_forecast.pptx"), prefix
    )

    query_cfg = {
        "jira": unified_cfg.get("jira", {}),
        "scope": unified_cfg.get("scope", {}),
        "query": unified_cfg.get("query", {}),
        "fields": unified_cfg.get("fields", []),
        "output": {
            "snapshot_file": snapshot_path
        },
    }
    analysis_cfg = {
        "input": {
            "snapshot_file": prefix_filename(
                raw_in.get("snapshot_file", "output/data/jira_scope_snapshot.json"), prefix
            )
        },
        "project": {
            "delivery_date": unified_cfg.get("project", {}).get("delivery_date", "")
        },
        "forecasting": unified_cfg.get("forecasting", {}),
        "epic_health_check": unified_cfg.get("epic_health_check", {}),
        "holiday_warnings": unified_cfg.get("holiday_warnings", {}),
        "locations": unified_cfg.get("locations", {}),
        "team_locations": unified_cfg.get("team_locations", {}),
        "output": {
            "analysis_file": analysis_path,
            "excel_file": excel_path,
        },
    }
    reporting_cfg = {
        "input": {
            "analysis_file": prefix_filename(
                raw_in.get("analysis_file", "output/data/project_analysis.json"), prefix
            )
        },
        "reporting_structure": unified_cfg.get("reporting_structure", {}),
        "output": {
            "pptx_file": pptx_path
        },
    }

    (workspace_dir / "config_query.json").write_text(json.dumps(query_cfg, indent=2), encoding="utf-8")
    (workspace_dir / "config_analysis.json").write_text(json.dumps(analysis_cfg, indent=2), encoding="utf-8")
    (workspace_dir / "config_reporting.json").write_text(json.dumps(reporting_cfg, indent=2), encoding="utf-8")


def run_project_pulse(workspace_dir: Path, unified_cfg: dict) -> int:
    """Option 1: Run Project Pulse against the selected project workspace."""
    sync_pulse_configs(workspace_dir, unified_cfg)
    env = dict(os.environ)
    env["PROJECT_WORKSPACE_DIR"] = str(workspace_dir)
    env["PYTHONDONTWRITEBYTECODE"] = "1"

    result = subprocess.run(
        [sys.executable, str(PULSE_DIR / "run_complete_flow.py")],
        cwd=PULSE_DIR,
        env=env,
        check=False,
    )
    return result.returncode


def run_delivery_plan(workspace_dir: Path, unified_cfg: dict) -> int:
    """Option 2: Run Delivery Plan Generator against the selected project workspace."""
    prefix = workspace_dir.name.lower()
    dpg_cfg = {"project": dict(unified_cfg.get("project", {}))}
    dpg_cfg["project"]["pptx_file"] = prefix_filename(
        dpg_cfg["project"].get("pptx_file", "swimlane.pptx"), prefix
    )
    dpg_cfg["project"]["xlsx_file"] = prefix_filename(
        dpg_cfg["project"].get("xlsx_file", "plan.xlsx"), prefix
    )

    staged_dpg_config = workspace_dir / "config_dpg.json"
    staged_dpg_config.write_text(json.dumps(dpg_cfg, indent=2), encoding="utf-8")

    output_dir = workspace_dir / "output"
    output_dir.mkdir(parents=True, exist_ok=True)

    env = dict(os.environ)
    env["PYTHONDONTWRITEBYTECODE"] = "1"

    result = subprocess.run(
        [
            sys.executable,
            str(DPG_DIR / "delivery_plan_generator.py"),
            str(staged_dpg_config),
            "--output-dir",
            str(output_dir),
        ],
        cwd=DPG_DIR,
        env=env,
        check=False,
    )
    return result.returncode

def main() -> int:
    print("=" * 64)
    print("PROJECT DELIVERY & INTELLIGENCE SUITE")
    print("=" * 64)

    projects = discover_projects()
    workspace_dir = select_project(projects)
    unified_cfg = json.loads((workspace_dir / "config.json").read_text(encoding="utf-8"))
    project_title = unified_cfg.get("project", {}).get("name", workspace_dir.name)

    while True:
        print("\n" + "-" * 64)
        print(f"Active Project: {project_title} ({workspace_dir.name})")
        print("-" * 64)
        print("  [1] Project Pulse (Jira Status, Forecast & Executive Deck)")
        print("  [2] Delivery Plan Generator (Visual Swimlane Roadmap & Excel)")
        print("  [3] TBD 1 (Reserved)")
        print("  [4] TBD 2 (Reserved)")
        print("  [5] TBD 3 (Reserved)")
        print("  [0] Exit")

        choice = input("\nSelect an option [0-5]: ").strip()

        if choice == "1":
            run_project_pulse(workspace_dir, unified_cfg)
        elif choice == "2":
            run_delivery_plan(workspace_dir, unified_cfg)
        elif choice in {"3", "4", "5"}:
            print(f"\nOption [{choice}] is currently TBD and reserved for a future module.")
        elif choice == "0":
            print("Exiting suite.")
            return 0
        else:
            print("Invalid choice. Please enter 0 through 5.")


if __name__ == "__main__":
    raise SystemExit(main())