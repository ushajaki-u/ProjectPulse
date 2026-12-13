"""Stage 3A: Standalone Excel Audit Workbook Generator ().

Responsibilities:
- Read enriched analysis artifact (project_analysis.json).
- Generate two-sheet Excel workbook (Data with 4-level outline grouping + Final Report).
- Write directly to output/data/project_forecast_report.xlsx with no temp-file shuffling.
"""

import json
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from path_manager import ROOT, resolve, ensure

ANALYSIS_CONFIG_PATH = ROOT / "config_analysis.json"


def clean_excel_value(value):
    if value is None:
        return ""
    if isinstance(value, str):
        return ILLEGAL_CHARACTERS_RE.sub("", value)
    return value


def apply_row_fill(worksheet, row_number, fill, font=None):
    for cell in worksheet[row_number]:
        cell.fill = fill
        if font is not None:
            cell.font = font


def generate_excel_report(all_rows, forecast, destination_path):
    dest = Path(destination_path)
    dest.parent.mkdir(parents=True, exist_ok=True)
    temp_file = dest.with_name(dest.stem + "_tmp.xlsx")

    workbook = Workbook()
    green_fill = PatternFill("solid", fgColor="C6EFCE")
    green_font = Font(color="006100")
    orange_fill = PatternFill("solid", fgColor="F4B183")
    orange_font = Font(color="7F6000", bold=True)
    red_fill = PatternFill("solid", fgColor="FFC7CE")
    red_font = Font(color="9C0006", bold=True)
    yellow_fill = PatternFill("solid", fgColor="FFF2CC")
    yellow_font = Font(color="7F6000", bold=True)
    header_font = Font(bold=True)

    # Sheet 1: Detailed Hierarchy
    data_sheet = workbook.active
    data_sheet.title = "Data"
    data_sheet.sheet_properties.outlinePr.summaryBelow = False
    data_sheet.sheet_properties.outlinePr.applyStyles = False

    headers = [
        "Hierarchy", "Status", "Summary", "Assignee", "Location", "Components",
        "Documented Due Date", "Calculated Due Date", "Forecast Status",
        "Issue Type", "Key", "Parent Key", "Level", "Epic Key",
        "Start Date", "Included in Calculation", "Exclusion Reason",
        "Variance Days", "Query Timestamp", "Project Key", "Label",
        "Delivery Date", "Issue Labels", "Phase 1 Label Check", "Last Updated",
    ]
    data_sheet.append(headers)
    for cell in data_sheet[1]:
        cell.font = header_font

    for row in all_rows:
        values = [
            " " * row["level"] + row["key"],
            row["status"],
            row["summary"],
            row["assignee"],
            row.get("team_location", "UNKNOWN"),
            row["components"],
            row["documented_due_date"] or "",
            row["calculated_due_date"] or "",
            row["forecast_status"] or "",
            row["issue_type"],
            row["key"],
            row["parent_key"] or "",
            row["level"],
            row["epic_key"],
            row["start_date"] or "",
            "No" if row["excluded_from_calculation"] else "Yes",
            row["exclusion_reason"] or "",
            row["variance_to_delivery_days"] if row["variance_to_delivery_days"] is not None else "",
            row["query_timestamp"],
            forecast["project_key"],
            forecast["label"],
            forecast["delivery_date"],
            ", ".join(row.get("labels") or []),
            row.get("phase_label_check", ""),
            row.get("updated") or "",
        ]
        data_sheet.append([clean_excel_value(v) for v in values])
        excel_row = data_sheet.max_row
        level = min(max(int(row["level"]), 0), 4)
        if level > 0:
            data_sheet.row_dimensions[excel_row].outlineLevel = level
            data_sheet.row_dimensions[excel_row].hidden = True
        if row["excluded_from_calculation"]:
            apply_row_fill(data_sheet, excel_row, green_fill, green_font)
        if row.get("missing_phase_label", False):
            label_cell = data_sheet.cell(row=excel_row, column=headers.index("Phase 1 Label Check") + 1)
            label_cell.fill = yellow_fill
            label_cell.font = yellow_font

    data_sheet.sheet_view.showOutlineSymbols = True

    # Sheet 2: Executive & Epic Summary
    report_sheet = workbook.create_sheet("Final Report")
    report_sheet.append(["PROJECT HEALTH & FORECAST ENGINE - VERSION 8.1"])
    report_sheet["A1"].font = header_font

    summary = [
        ("Project", forecast["project_key"]),
        ("Label", forecast["label"]),
        ("Query Timestamp", forecast["query_timestamp"]),
        ("Tickets Analyzed", forecast["tickets_analyzed_count"]),
        ("Unique Tickets", forecast["unique_ticket_count"]),
        ("Duplicate Tickets", forecast["duplicate_ticket_count"]),
        ("Configured Delivery Date", forecast["delivery_date"]),
        ("Maximum Eligible Epic Variance Days", forecast["maximum_epic_variance_days"]),
        ("Forecast Date (Available Data)", forecast["calculated_project_date"] or "Unavailable"),
        ("Project Status", forecast["status"]),
        ("Data Coverage Percent", forecast["due_date_coverage_percent"]),
        ("Forecast Confidence", forecast["forecast_confidence"]),
        ("Minimum Coverage Reference", forecast["minimum_coverage_percent"]),
        ("Active Missing Due Dates", forecast["missing_due_date_count"]),
        ("Excluded Status Items", forecast["excluded_work_item_count"]),
        ("Descendants Missing Phase 1 Label", forecast["missing_phase_label_count"]),
        ("Holiday Warning Window Days", forecast["holiday_warning"]["warning_days"]),
        ("Upcoming Holidays in Window", forecast["holiday_warning"]["total_count"]),
        ("Upcoming Holidays by Location", forecast["holiday_warning"]["summary"]),
    ]
    for label, value in summary:
        report_sheet.append([clean_excel_value(label), clean_excel_value(value)])

    if forecast["color"] == "Red":
        for row_num in range(2, 2 + len(summary)):
            apply_row_fill(report_sheet, row_num, red_fill, red_font)
    elif forecast["color"] == "Orange":
        for row_num in range(2, 2 + len(summary)):
            apply_row_fill(report_sheet, row_num, orange_fill, orange_font)

    report_sheet.append([])
    report_sheet.append(["UPCOMING HOLIDAY WARNINGS BY LOCATION"])
    report_sheet[report_sheet.max_row][0].font = header_font
    report_sheet.append(["Location", "Team Members", "Holiday", "Date", "Days Away"])
    for cell in report_sheet[report_sheet.max_row]:
        cell.font = header_font

    holiday_locations = forecast["holiday_warning"].get("locations", [])
    if holiday_locations:
        for location in holiday_locations:
            for holiday in location["holidays"]:
                report_sheet.append([
                    location["location_name"],
                    location["team_member_count"],
                    holiday["name"],
                    holiday["date"],
                    holiday["days_away"],
                ])
    else:
        report_sheet.append([forecast["holiday_warning"]["summary"]])

    report_sheet.append([])
    report_headers = [
        "Epic Key", "Epic Summary", "Forecast Status", "Epic Health Status",
        "Forecast Confidence", "Epic Documented Due Date",
        "Forecast Date (Available Data)", "Variance Days",
        "Active Descendants", "Descendants With Due Dates",
        "Active Missing Due Dates", "Due Date Coverage Percent",
        "Blocked Count", "Backlog Count", "Backlog Without Due Date",
        "Backlog Near Release", "Other Active Status Count",
        "Missing Phase 1 Labels", "Tickets Missing Phase 1 Label",
    ]
    report_sheet.append(report_headers)
    for cell in report_sheet[report_sheet.max_row]:
        cell.font = header_font

    for epic in [r for r in all_rows if r["parent_key"] is None]:
        values = [
            epic["key"],
            epic["summary"],
            epic["forecast_status"] or "",
            epic.get("health_status", ""),
            epic.get("forecast_confidence", ""),
            epic["documented_due_date"] or "",
            epic["calculated_due_date"] or "",
            epic["variance_to_delivery_days"] if epic["variance_to_delivery_days"] is not None else "",
            epic.get("active_descendant_count", 0),
            epic.get("dated_descendant_count", 0),
            epic.get("missing_due_date_count", 0),
            epic.get("due_date_coverage_percent", 0.0),
            epic.get("blocked_count", 0),
            epic.get("backlog_count", 0),
            epic.get("backlog_missing_due_date_count", 0),
            epic.get("backlog_near_release_count", 0),
            epic.get("other_active_status_count", 0),
            epic.get("missing_phase_label_count", 0),
            ", ".join(epic.get("missing_phase_label_ticket_keys", [])),
        ]
        report_sheet.append([clean_excel_value(v) for v in values])
        excel_row = report_sheet.max_row
        if epic["excluded_from_calculation"]:
            apply_row_fill(report_sheet, excel_row, green_fill, green_font)
        elif epic["forecast_color"] == "Red":
            apply_row_fill(report_sheet, excel_row, red_fill, red_font)
        elif epic["forecast_color"] == "Orange":
            apply_row_fill(report_sheet, excel_row, orange_fill, orange_font)

        if epic.get("missing_phase_label_count", 0) > 0:
            for col_name in ("Missing Phase 1 Labels", "Tickets Missing Phase 1 Label"):
                cell = report_sheet.cell(row=excel_row, column=report_headers.index(col_name) + 1)
                cell.fill = yellow_fill
                cell.font = yellow_font
                cell.alignment = Alignment(wrap_text=True, vertical="top")

    workbook.save(temp_file)
    check = load_workbook(temp_file, read_only=False)
    check.close()
    if dest.exists():
        dest.unlink()
    temp_file.replace(dest)
    return dest


def main():
    ensure()
    if not ANALYSIS_CONFIG_PATH.exists():
        raise FileNotFoundError(f"Missing analysis config: {ANALYSIS_CONFIG_PATH}")

    analysis_cfg = json.loads(ANALYSIS_CONFIG_PATH.read_text(encoding="utf-8"))
    analysis_path = resolve(analysis_cfg["output"]["analysis_file"])
    if not analysis_path.exists():
        raise FileNotFoundError(
            f"Analysis file not found at {analysis_path}. Run project_analysis.py first."
        )

    analysis = json.loads(analysis_path.read_text(encoding="utf-8"))
    dest = resolve(analysis_cfg["output"]["excel_file"])
    created = generate_excel_report(analysis["rows"], analysis["forecast"], dest)
    print(f"Excel report generated: {created}")


if __name__ == "__main__":
    main()
