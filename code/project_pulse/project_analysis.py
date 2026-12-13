"""Stage 2: Standalone Project Forecast & Data Hygiene Analysis Engine ().

Responsibilities:
- Read raw snapshot (jira_scope_snapshot.json) and config_analysis.json.
- Compute bottom-up schedule dates from leaf tasks to root Epics.
- Evaluate schedule variance, due-date coverage confidence, Epic health signals,
  phase-label compliance (respecting enabled/disabled scope), and holiday warnings.
- Write enriched analytical artifact to output/data/project_analysis.json.
- Completely independent of Jira API calls and presentation libraries (openpyxl/pptx).
"""

import json
from datetime import datetime, timedelta
from path_manager import ROOT, resolve, ensure

QUERY_CONFIG_PATH = ROOT / "config_query.json"
ANALYSIS_CONFIG_PATH = ROOT / "config_analysis.json"


def parse_date(value):
    if not value:
        return None
    return datetime.strptime(str(value)[:10], "%Y-%m-%d").date()


def get_excluded_statuses(analysis_cfg):
    return {s.strip().lower() for s in analysis_cfg["forecasting"]["excluded_statuses"]}


def resolve_team_location(analysis_cfg, assignee):
    team_locations = analysis_cfg.get("team_locations", {})
    if not assignee or assignee == "Unassigned":
        return "UNKNOWN"
    if assignee in team_locations:
        return team_locations[assignee]
    normalized = {str(name).strip().lower(): code for name, code in team_locations.items()}
    return normalized.get(str(assignee).strip().lower(), "UNKNOWN")


def build_combined_metadata(query_cfg, analysis_cfg):
    labels_cfg = query_cfg["scope"]["labels"]
    active_labels = labels_cfg["values"] if labels_cfg["enabled"] else []
    return {
        "project": {
            "project_key": query_cfg["scope"]["project_key"],
            "label": active_labels[0] if active_labels else "Multiple/Unspecified",
            "delivery_date": analysis_cfg["project"]["delivery_date"],
        },
        "forecasting": analysis_cfg["forecasting"],
        "epic_health_check": analysis_cfg["epic_health_check"],
        "holiday_warnings": analysis_cfg["holiday_warnings"],
        "locations": analysis_cfg["locations"],
        "team_locations": analysis_cfg["team_locations"],
        "output": analysis_cfg["output"],
    }


def create_row(analysis_cfg, item, query_timestamp):
    fields = item.get("fields", {})
    status = (fields.get("status") or {}).get("name", "Unknown")
    excluded_statuses = get_excluded_statuses(analysis_cfg)
    excluded = status.strip().lower() in excluded_statuses

    assignee = "Unassigned"
    if fields.get("assignee"):
        assignee = fields["assignee"].get("displayName", "Unassigned")

    components = ", ".join(
        comp.get("name", "")
        for comp in (fields.get("components") or [])
        if comp.get("name")
    )

    return {
        "query_timestamp": query_timestamp,
        "epic_key": item["epic_key"],
        "key": item["key"],
        "parent_key": item["parent_key"],
        "level": item["level"],
        "issue_type": (fields.get("issuetype") or {}).get("name", "Unknown"),
        "summary": fields.get("summary", ""),
        "status": status,
        "assignee": assignee,
        "team_location": resolve_team_location(analysis_cfg, assignee),
        "components": components or "None",
        "labels": list(fields.get("labels") or []),
        "updated": fields.get("updated"),
        "start_date": fields.get("startdate"),
        "documented_due_date": fields.get("duedate"),
        "calculated_due_date": None,
        "variance_to_delivery_days": None,
        "forecast_status": None,
        "forecast_color": None,
        "excluded_from_calculation": excluded,
        "exclusion_reason": status if excluded else "",
    }


def calculate_dates_bottom_up(all_rows):
    rows_by_key = {row["key"]: row for row in all_rows}
    children_by_parent = {}
    for row in all_rows:
        parent_key = row["parent_key"]
        if parent_key:
            children_by_parent.setdefault(parent_key, []).append(row["key"])

    def calculate_one(issue_key):
        row = rows_by_key[issue_key]
        if row["excluded_from_calculation"]:
            row["calculated_due_date"] = None
            row["forecast_status"] = "Excluded from calculation"
            row["forecast_color"] = "Green"
            return None

        child_keys = children_by_parent.get(issue_key, [])
        if not child_keys:
            calculated_date = parse_date(row["documented_due_date"])
        else:
            active_child_dates = []
            for child_key in child_keys:
                child_date = calculate_one(child_key)
                if child_date is not None:
                    active_child_dates.append(child_date)
            calculated_date = max(active_child_dates) if active_child_dates else None

        row["calculated_due_date"] = calculated_date.isoformat() if calculated_date else None
        return calculated_date

    for epic_row in [r for r in all_rows if r["parent_key"] is None]:
        calculate_one(epic_row["key"])


def classify_variance(analysis_cfg, variance_days):
    if variance_days is None:
        return "Insufficient Data", None
    orange_threshold = analysis_cfg["forecasting"]["orange_threshold_days"]
    red_threshold = analysis_cfg["forecasting"]["red_threshold_days"]
    if variance_days > red_threshold:
        return "Delayed - Critical", "Red"
    if variance_days > orange_threshold:
        return "Delayed - Warning", "Orange"
    if variance_days > 0:
        return "Delayed - Within Threshold", None
    if variance_days == 0:
        return "On Target", None
    return "Ahead", None


def calculate_epic_health(analysis_cfg, all_rows):
    health_cfg = analysis_cfg["epic_health_check"]
    if not health_cfg.get("enabled", True):
        return
    excluded = get_excluded_statuses(analysis_cfg)
    blocked_statuses = {s.strip().lower() for s in health_cfg["blocked_statuses"]}
    backlog_statuses = {s.strip().lower() for s in health_cfg["backlog_statuses"]}
    warning_days = int(health_cfg["backlog_release_warning_days"])
    today = datetime.now().date()
    project_delivery = parse_date(analysis_cfg["project"]["delivery_date"])

    for epic in [r for r in all_rows if r["parent_key"] is None]:
        if epic["status"].strip().lower() in excluded:
            epic["health_status"] = "Not Applicable - Epic Closed or Excluded"
            epic["blocked_count"] = epic["backlog_count"] = 0
            epic["backlog_missing_due_date_count"] = epic["backlog_near_release_count"] = 0
            epic["other_active_status_count"] = 0
            continue

        descendants = [r for r in all_rows if r["epic_key"] == epic["key"] and r["key"] != epic["key"]]
        active = [r for r in descendants if r["status"].strip().lower() not in excluded]
        blocked = [r for r in active if r["status"].strip().lower() in blocked_statuses]
        backlog = [r for r in active if r["status"].strip().lower() in backlog_statuses]
        backlog_missing = [r for r in backlog if not r["documented_due_date"]]
        release_date = parse_date(epic["documented_due_date"]) or project_delivery
        days_to_release = (release_date - today).days if release_date else None
        near_release = backlog if days_to_release is not None and days_to_release <= warning_days else []
        known = blocked_statuses | backlog_statuses
        other_active = [r for r in active if r["status"].strip().lower() not in known]

        epic["blocked_count"] = len(blocked)
        epic["backlog_count"] = len(backlog)
        epic["backlog_missing_due_date_count"] = len(backlog_missing)
        epic["backlog_near_release_count"] = len(near_release)
        epic["other_active_status_count"] = len(other_active)

        signals = []
        if blocked:
            signals.append(f"{len(blocked)} Blocked")
        if backlog_missing:
            signals.append(f"{len(backlog_missing)} Backlog without due date")
        if near_release:
            signals.append(f"{len(near_release)} Backlog within {warning_days} days of release")
        epic["health_status"] = "Attention Required - " + "; ".join(signals) if signals else "No Configured Health Signals"


def check_descendant_labels(rows, selected_labels):
    """Verify descendants carry the parent Epic's active scope label(s)."""
    normalized_selected = {str(lbl).strip().lower() for lbl in selected_labels if str(lbl).strip()}
    epics = [r for r in rows if r["parent_key"] is None]

    for epic in epics:
        epic_labels = {str(lbl).strip().lower() for lbl in epic.get("labels", []) if str(lbl).strip()}
        expected = normalized_selected & epic_labels
        missing = []

        for row in rows:
            if row["epic_key"] != epic["key"] or row["key"] == epic["key"]:
                continue
            if not expected:
                row["phase_label_check"] = "OK"
                row["missing_phase_label"] = False
                continue

            row_labels = {str(lbl).strip().lower() for lbl in row.get("labels", []) if str(lbl).strip()}
            ok = bool(expected & row_labels)
            row["phase_label_check"] = "OK" if ok else "Missing " + ", ".join(sorted(expected))
            row["missing_phase_label"] = not ok
            if not ok:
                missing.append(row["key"])

        epic["phase_label_check"] = "Root Epic"
        epic["missing_phase_label"] = False
        epic["missing_phase_label_count"] = len(missing)
        epic["missing_phase_label_ticket_keys"] = missing


def calculate_upcoming_holidays(analysis_cfg, report_date=None):
    holiday_cfg = analysis_cfg.get("holiday_warnings", {})
    if not holiday_cfg.get("enabled", False):
        return {
            "warning_days": int(holiday_cfg.get("warning_days", 14)),
            "total_count": 0,
            "locations": [],
            "summary": "Holiday warnings disabled",
        }

    start_date = report_date or datetime.now().date()
    warning_days = int(holiday_cfg.get("warning_days", 14))
    end_date = start_date + timedelta(days=warning_days)
    locations = analysis_cfg.get("locations", {})
    team_locations = analysis_cfg.get("team_locations", {})
    active_location_codes = sorted(set(team_locations.values()))

    warnings = []
    for location_code in active_location_codes:
        location = locations.get(location_code, {})
        upcoming = []
        for holiday in location.get("holidays", []):
            holiday_date = parse_date(holiday.get("date"))
            if holiday_date and start_date <= holiday_date <= end_date:
                upcoming.append({
                    "name": holiday.get("name", "Holiday"),
                    "date": holiday_date.isoformat(),
                    "days_away": (holiday_date - start_date).days,
                })
        if upcoming:
            members = sorted(name for name, code in team_locations.items() if code == location_code)
            warnings.append({
                "location_code": location_code,
                "location_name": location.get("name", location_code),
                "team_member_count": len(members),
                "team_members": members,
                "holidays": sorted(upcoming, key=lambda item: item["date"]),
                "holiday_count": len(upcoming),
            })

    total_count = sum(item["holiday_count"] for item in warnings)
    summary = (
        " | ".join(f"{item['location_code']}: {item['holiday_count']}" for item in warnings)
        if warnings
        else f"No configured holidays in the next {warning_days} days"
    )
    return {
        "warning_days": warning_days,
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "total_count": total_count,
        "locations": warnings,
        "summary": summary,
    }


def calculate_project_forecast(combined_cfg, all_rows, epic_count, query_timestamp):
    project_delivery_date = parse_date(combined_cfg["project"]["delivery_date"])
    minimum_coverage = combined_cfg["forecasting"]["minimum_due_date_coverage_percent"]
    active_rows = [row for row in all_rows if not row["excluded_from_calculation"]]
    excluded_rows = [row for row in all_rows if row["excluded_from_calculation"]]
    epic_rows = [row for row in all_rows if row["parent_key"] is None]
    eligible_epic_dates = []

    for epic in epic_rows:
        all_descendants = [row for row in all_rows if row["epic_key"] == epic["key"] and row["key"] != epic["key"]]
        all_descendants_done = bool(all_descendants) and all(row["status"].strip().lower() == "done" for row in all_descendants)
        active_descendants_exist = any(row["status"].strip().lower() not in {"done", "deprecated"} for row in all_descendants)
        active_descendants = [row for row in active_rows if row["epic_key"] == epic["key"] and row["key"] != epic["key"]]
        dated_descendants = [row for row in active_descendants if row["documented_due_date"]]
        total_count = len(active_descendants)
        dated_count = len(dated_descendants)
        coverage = round((dated_count / total_count) * 100, 1) if total_count else 0.0

        epic["active_descendant_count"] = total_count
        epic["dated_descendant_count"] = dated_count
        epic["missing_due_date_count"] = total_count - dated_count
        epic["due_date_coverage_percent"] = coverage
        epic["forecast_confidence"] = (
            "Low - Coverage Below Minimum" if coverage < minimum_coverage else "Meets Minimum Coverage"
        )

        documented = parse_date(epic["documented_due_date"])
        calculated = parse_date(epic["calculated_due_date"])
        epic_status_normalized = epic["status"].strip().lower()

        if epic_status_normalized == "done" and active_descendants_exist:
            epic["forecast_status"] = "Data Issue - Epic is Done but active descendants exist"
            epic["forecast_color"] = "Orange"
            epic["variance_to_delivery_days"] = None
        elif epic_status_normalized == "done":
            epic["forecast_status"] = "Excluded - Epic is Done"
            epic["forecast_color"] = "Green"
            epic["variance_to_delivery_days"] = None
        elif epic_status_normalized == "deprecated":
            epic["forecast_status"] = "Excluded - Epic is Deprecated"
            epic["forecast_color"] = "Green"
            epic["variance_to_delivery_days"] = None
        elif all_descendants_done:
            epic["forecast_status"] = (
                "Review Required - Epic is active but all descendants are Done; "
                "confirm whether the Epic should be closed or work is undocumented"
            )
            epic["forecast_color"] = "Orange"
            epic["variance_to_delivery_days"] = None
        elif not documented:
            epic["forecast_status"] = "Insufficient Data - Epic Due Date Missing"
            epic["forecast_color"] = None
            epic["variance_to_delivery_days"] = None
        elif calculated is None:
            epic["forecast_status"] = "Insufficient Data - No Calculated Date"
            epic["forecast_color"] = None
            epic["variance_to_delivery_days"] = None
        else:
            variance = (calculated - documented).days
            epic["variance_to_delivery_days"] = variance
            epic["forecast_status"], epic["forecast_color"] = classify_variance(combined_cfg, variance)
            eligible_epic_dates.append(max(documented, calculated))

    for row in all_rows:
        if row["parent_key"] is None:
            continue
        if row["excluded_from_calculation"]:
            row["forecast_status"] = "Excluded from calculation"
            row["forecast_color"] = "Green"
            row["variance_to_delivery_days"] = None
            continue
        calculated = parse_date(row["calculated_due_date"])
        documented = parse_date(row["documented_due_date"])
        if calculated and documented:
            variance = (calculated - documented).days
            row["variance_to_delivery_days"] = variance
            row["forecast_status"], row["forecast_color"] = classify_variance(combined_cfg, variance)
        else:
            row["variance_to_delivery_days"] = None
            row["forecast_status"] = "Insufficient Data"
            row["forecast_color"] = None

    project_descendants = [row for row in active_rows if row["key"] != row["epic_key"]]
    dated_project_descendants = [row for row in project_descendants if row["documented_due_date"]]
    total_descendants = len(project_descendants)
    dated_descendants = len(dated_project_descendants)
    missing_descendants = total_descendants - dated_descendants
    project_coverage = round((dated_descendants / total_descendants) * 100, 1) if total_descendants else 0.0
    project_forecast_confidence = (
        "Low - Coverage Below Minimum" if project_coverage < minimum_coverage else "Meets Minimum Coverage"
    )

    if not eligible_epic_dates:
        maximum_variance = None
        calculated_project_date = None
        project_status = "Unavailable - No Usable Epic Forecast Dates"
        project_color = None
    else:
        calculated_project_date = max([project_delivery_date] + eligible_epic_dates)
        maximum_variance = (calculated_project_date - project_delivery_date).days
        project_status, project_color = classify_variance(combined_cfg, maximum_variance)

    unique_keys = {row["key"] for row in all_rows}
    missing_phase_label_rows = [row for row in all_rows if row.get("missing_phase_label", False)]
    top_level_epics = [row for row in all_rows if row["parent_key"] is None]
    progress_epics = [row for row in top_level_epics if row["status"].strip().lower() != "deprecated"]
    done_epics = [row for row in progress_epics if row["status"].strip().lower() == "done"]
    epic_completion_percent = round((len(done_epics) / len(progress_epics)) * 100, 1) if progress_epics else 0.0

    return {
        "query_timestamp": query_timestamp,
        "project_key": combined_cfg["project"]["project_key"],
        "label": combined_cfg["project"]["label"],
        "delivery_date": project_delivery_date.isoformat(),
        "tickets_analyzed_count": len(all_rows),
        "unique_ticket_count": len(unique_keys),
        "duplicate_ticket_count": len(all_rows) - len(unique_keys),
        "epic_count": epic_count,
        "progress_epic_count": len(progress_epics),
        "done_epic_count": len(done_epics),
        "epic_completion_percent": epic_completion_percent,
        "active_work_item_count": len(active_rows),
        "excluded_work_item_count": len(excluded_rows),
        "missing_phase_label_count": len(missing_phase_label_rows),
        "missing_phase_label_ticket_keys": [row["key"] for row in missing_phase_label_rows],
        "active_descendant_count": total_descendants,
        "descendants_with_due_date_count": dated_descendants,
        "missing_due_date_count": missing_descendants,
        "due_date_coverage_percent": project_coverage,
        "minimum_coverage_percent": minimum_coverage,
        "forecast_confidence": project_forecast_confidence,
        "maximum_epic_variance_days": maximum_variance,
        "calculated_project_date": calculated_project_date.isoformat() if calculated_project_date else None,
        "variance_days": maximum_variance,
        "status": project_status,
        "color": project_color,
        "holiday_warning": calculate_upcoming_holidays(combined_cfg),
    }


def main():
    ensure()
    if not QUERY_CONFIG_PATH.exists() or not ANALYSIS_CONFIG_PATH.exists():
        raise FileNotFoundError("Missing config_query.json or config_analysis.json.")

    query_cfg = json.loads(QUERY_CONFIG_PATH.read_text(encoding="utf-8"))
    analysis_cfg = json.loads(ANALYSIS_CONFIG_PATH.read_text(encoding="utf-8"))

    snapshot_path = resolve(analysis_cfg["input"]["snapshot_file"])
    if not snapshot_path.exists():
        raise FileNotFoundError(
            f"Snapshot not found at {snapshot_path}. Run jira_data_collection.py first."
        )

    snapshot = json.loads(snapshot_path.read_text(encoding="utf-8"))
    combined_cfg = build_combined_metadata(query_cfg, analysis_cfg)

    rows = [
        create_row(analysis_cfg, item, snapshot["query_timestamp"])
        for item in snapshot.get("items", [])
    ]

    calculate_dates_bottom_up(rows)
    calculate_epic_health(analysis_cfg, rows)

    # Fix: only enforce label check when labels scope is enabled
    active_labels = query_cfg["scope"]["labels"]["values"] if query_cfg["scope"]["labels"]["enabled"] else []
    check_descendant_labels(rows, active_labels)

    forecast = calculate_project_forecast(
        combined_cfg=combined_cfg,
        all_rows=rows,
        epic_count=snapshot.get("root_epic_count", len([r for r in rows if r["parent_key"] is None])),
        query_timestamp=snapshot["query_timestamp"],
    )
    forecast["scope"] = query_cfg["scope"]
    forecast["source_jql"] = snapshot.get("jql", "")

    out_path = resolve(analysis_cfg["output"]["analysis_file"])
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(
        json.dumps(
            {
                "analysis_version": "8.1",
                "combined_config": combined_cfg,
                "rows": rows,
                "forecast": forecast,
            },
            indent=2,
        ),
        encoding="utf-8",
    )
    print(f"Analysis complete: {out_path}")
    print(f"Project Status: {forecast['status']} | Coverage: {forecast['due_date_coverage_percent']}%")


if __name__ == "__main__":
    main()
