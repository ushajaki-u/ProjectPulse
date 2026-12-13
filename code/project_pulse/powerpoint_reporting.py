"""Stage 3B: Standalone PowerPoint Executive Deck Generator ().

Responsibilities:
- Read enriched analysis artifact (project_analysis.json) and config_reporting.json.
- Support Level 1 (Executive), Level 2 (Program Management), and Level 3 (Domain Delivery).
- Fix: When Level 3 domain filtering is active, recalculate project-level forecast metrics
  on the filtered Epic subset so Slide 1 KPIs match Slide 2 domain Epics.
"""

import json
from datetime import datetime
from pathlib import Path
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt
from path_manager import ROOT, resolve, ensure
from project_analysis import calculate_project_forecast, parse_date, get_excluded_statuses

REPORTING_CONFIG_PATH = ROOT / "config_reporting.json"


def generate_pptx_report(combined_cfg, all_rows, forecast, destination_path, subtitle_tag="Executive Summary"):
    dest = Path(destination_path)
    dest.parent.mkdir(parents=True, exist_ok=True)

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    navy = RGBColor(17, 53, 93)
    white = RGBColor(255, 255, 255)
    dark = RGBColor(31, 31, 31)
    gray = RGBColor(89, 89, 89)
    border = RGBColor(214, 220, 228)
    green = RGBColor(112, 173, 71)
    orange = RGBColor(237, 125, 49)
    red = RGBColor(192, 0, 0)
    light = RGBColor(242, 244, 247)

    target_date = parse_date(forecast.get("delivery_date"))
    forecast_date = parse_date(forecast.get("calculated_project_date"))
    is_on_track = bool(target_date and forecast_date and forecast_date <= target_date)
    executive_status = "On Track" if is_on_track else "Not On Track"
    status_color = green if is_on_track else red

    def add_text(slide, text, x, y, w, h, size=16, bold=False, color=dark, align=PP_ALIGN.LEFT):
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = box.text_frame
        tf.clear()
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = str(text)
        run.font.name = "Aptos"
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = color
        return box

    def add_card(slide, x, y, w, title, value, note, accent):
        sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(1.35))
        sh.fill.solid()
        sh.fill.fore_color.rgb = white
        sh.line.color.rgb = border
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(0.08), Inches(1.35))
        bar.fill.solid()
        bar.fill.fore_color.rgb = accent
        bar.line.fill.background()
        add_text(slide, title.upper(), x + 0.18, y + 0.10, w - 0.30, 0.20, 9, True, gray)
        add_text(slide, value, x + 0.18, y + 0.34, w - 0.30, 0.42, 20, True, dark)
        add_text(slide, note, x + 0.18, y + 1.01, w - 0.30, 0.22, 8.5, False, gray)

    def fmt_date(v):
        if not v:
            return "Unavailable"
        try:
            return datetime.strptime(str(v), "%Y-%m-%d").strftime("%b %d, %Y")
        except Exception:
            return str(v)

    def exception_color(n):
        return green if int(n or 0) == 0 else red

    def forecast_color():
        f = parse_date(forecast.get("calculated_project_date"))
        t = parse_date(forecast.get("delivery_date"))
        if not f or not t:
            return navy
        if f <= t:
            return green
        days = (f - t).days
        if days <= combined_cfg["forecasting"].get("orange_threshold_days", 7):
            return orange
        return red

    excluded = get_excluded_statuses(combined_cfg)
    hc = combined_cfg["epic_health_check"]
    blocked_statuses = {x.strip().lower() for x in hc["blocked_statuses"]}
    backlog_statuses = {x.strip().lower() for x in hc["backlog_statuses"]}
    active = [r for r in all_rows if r["status"].strip().lower() not in excluded]
    blocked = sum(1 for r in active if r["status"].strip().lower() in blocked_statuses)
    backlog = sum(1 for r in active if r["status"].strip().lower() in backlog_statuses)
    today = datetime.now().date()
    past_due = sum(
        1 for r in active
        if parse_date(r.get("documented_due_date")) and parse_date(r.get("documented_due_date")) < today
    )
    target = parse_date(forecast.get("delivery_date"))
    days_to_target = (target - today).days if target else None
    near_release = days_to_target is not None and days_to_target <= hc.get("backlog_release_warning_days", 14)
    backlog_accent = green if backlog == 0 else (red if near_release else orange)

    # Slide 1: Delivery Outlook & Quality Checks
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.94))
    header.fill.solid()
    header.fill.fore_color.rgb = navy
    header.line.fill.background()

    add_text(slide, "PROJECT DELIVERY FORECAST", 0.42, 0.16, 7.2, 0.34, 24, True, white)
    add_text(slide, f"Project {forecast['project_key']} | {subtitle_tag}", 0.43, 0.52, 7.2, 0.22, 10, False, RGBColor(218, 230, 242))
    add_text(slide, f"Generated {forecast['query_timestamp']}", 9.15, 0.29, 3.7, 0.28, 10, False, white, PP_ALIGN.RIGHT)

    add_text(slide, "Delivery outlook", 0.42, 1.12, 12.48, 0.32, 17, True, navy)
    add_card(slide, 0.42, 1.52, 2.42, "Project Status", executive_status, "Forecast compared with target date", status_color)
    add_card(slide, 2.96, 1.52, 2.12, "Today", datetime.now().strftime("%b %d, %Y"), "Report date", navy)
    add_card(slide, 5.20, 1.52, 2.12, "Target Date", fmt_date(forecast.get("delivery_date")), "Committed delivery date", navy)
    add_card(slide, 7.44, 1.52, 2.12, "Forecast Date", fmt_date(forecast.get("calculated_project_date")), "Based on available Jira dates", forecast_color())
    add_card(slide, 9.68, 1.52, 3.23, "Epic Progress", f"{forecast.get('epic_completion_percent', 0):.1f}%", f"{forecast.get('done_epic_count', 0)} of {forecast.get('progress_epic_count', 0)} Epics Done", green)

    add_text(slide, "Data quality and delivery checks", 0.42, 3.34, 12.48, 0.32, 17, True, navy)
    cards = [
        ("Missing Due Dates", forecast.get("missing_due_date_count", 0), "Active tickets missing due dates", exception_color(forecast.get("missing_due_date_count", 0))),
        ("Missing Phase Labels", forecast.get("missing_phase_label_count", 0), "Descendants missing phase label", exception_color(forecast.get("missing_phase_label_count", 0))),
        ("Blocked Tickets", blocked, "Active blocked tickets", exception_color(blocked)),
        ("Past Due Tickets", past_due, "Active tickets past due", exception_color(past_due)),
        ("Backlog Tickets", backlog, "Active backlog items", backlog_accent),
    ]
    for x, (title, val, note, accent) in zip([0.42, 2.94, 5.46, 7.98, 10.50], cards):
        add_card(slide, x, 3.74, 2.31, title, str(val), note, accent)

    add_text(slide, "Green = healthy/no exception | Orange = warning | Red = action required | Navy = informational", 0.42, 5.48, 12.48, 0.24, 9, False, gray)

    holiday_warning = forecast.get("holiday_warning", {})
    if holiday_warning.get("total_count", 0) > 0:
        holiday_parts = [
            f"{loc['location_name']}: " + ", ".join(f"{h['name']} ({fmt_date(h['date'])})" for h in loc["holidays"])
            for loc in holiday_warning.get("locations", [])
        ]
        holiday_text = (
            f"HOLIDAY WARNING - {holiday_warning['total_count']} holiday(s) in the next "
            f"{holiday_warning['warning_days']} days | " + " | ".join(holiday_parts)
        )
        banner = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.42), Inches(5.90), Inches(12.49), Inches(0.60))
        banner.fill.solid()
        banner.fill.fore_color.rgb = RGBColor(255, 242, 204)
        banner.line.color.rgb = orange
        add_text(slide, holiday_text, 0.62, 5.98, 12.08, 0.40, 10, True, RGBColor(127, 96, 0))
    else:
        add_text(slide, holiday_warning.get("summary", "No configured holidays in warning window"), 0.42, 5.96, 12.48, 0.24, 9, False, gray)

    # Slide 2: Open Epics Table
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    header = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(0.94))
    header.fill.solid()
    header.fill.fore_color.rgb = navy
    header.line.fill.background()

    add_text(slide, "OPEN EPIC FORECAST AND DELIVERY SIGNALS", 0.42, 0.16, 9.0, 0.34, 24, True, white)
    add_text(slide, f"Project {forecast['project_key']} | Active Epic Summary", 0.43, 0.52, 7.2, 0.22, 10, False, RGBColor(218, 230, 242))
    add_text(slide, f"Generated {forecast['query_timestamp']}", 9.15, 0.29, 3.7, 0.28, 10, False, white, PP_ALIGN.RIGHT)

    open_epics = [row for row in all_rows if row["parent_key"] is None and row["status"].strip().lower() not in excluded]
    epic_rows = []
    for epic in open_epics:
        active_descendants = [
            row for row in all_rows
            if row["epic_key"] == epic["key"]
            and row["key"] != epic["key"]
            and row["status"].strip().lower() not in excluded
        ]
        missing_labels = sum(1 for row in active_descendants if row.get("missing_phase_label", False))
        missing_dates = sum(1 for row in active_descendants if not row.get("documented_due_date"))
        past_due_count = sum(
            1 for row in active_descendants
            if parse_date(row.get("documented_due_date")) and parse_date(row.get("documented_due_date")) < today
        )
        blocked_count = sum(1 for row in active_descendants if row["status"].strip().lower() in blocked_statuses)
        backlog_count = sum(1 for row in active_descendants if row["status"].strip().lower() in backlog_statuses)

        epic_rows.append({
            "key": epic["key"],
            "summary": epic.get("summary", ""),
            "forecast": fmt_date(epic.get("calculated_due_date")),
            "variance": epic.get("variance_to_delivery_days"),
            "missing_labels": missing_labels,
            "past_due": past_due_count,
            "missing_dates": missing_dates,
            "blocked": blocked_count,
            "backlog": backlog_count,
        })

    epic_rows.sort(
        key=lambda item: (
            -(item["blocked"] + item["past_due"] + item["missing_dates"] + item["missing_labels"] + item["backlog"]),
            -(item["variance"] or 0),
            item["key"],
        )
    )
    epic_rows = epic_rows[:8]
    row_count = max(2, len(epic_rows) + 1)
    shape = slide.shapes.add_table(row_count, 9, Inches(0.25), Inches(1.28), Inches(12.83), Inches(5.82))
    table = shape.table
    for i, w in enumerate([0.82, 3.05, 1.12, 0.78, 1.05, 0.90, 1.12, 0.82, 0.82]):
        table.columns[i].width = Inches(w)

    headers = ["Epic", "Summary", "Forecast", "Variance", "Missing Labels", "Past Due", "Missing Dates", "Blocked", "Backlog"]
    for c, h in enumerate(headers):
        cell = table.cell(0, c)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = navy
        p = cell.text_frame.paragraphs[0]
        p.font.name = "Aptos"
        p.font.size = Pt(8.5)
        p.font.bold = True
        p.font.color.rgb = white
        p.alignment = PP_ALIGN.CENTER

    for rr, item in enumerate(epic_rows, 1):
        variance = item["variance"]
        values = [
            item["key"],
            item["summary"],
            item["forecast"],
            "N/A" if variance is None else f"{variance:+d}",
            item["missing_labels"],
            item["past_due"],
            item["missing_dates"],
            item["blocked"],
            item["backlog"],
        ]
        for c, v in enumerate(values):
            cell = table.cell(rr, c)
            cell.text = str(v)
            cell.fill.solid()
            cell.fill.fore_color.rgb = white if rr % 2 else light
            p = cell.text_frame.paragraphs[0]
            p.font.name = "Aptos"
            p.font.size = Pt(8.5)
            p.font.color.rgb = dark
            p.alignment = PP_ALIGN.LEFT if c in (0, 1, 2) else PP_ALIGN.CENTER
            if c >= 4 and int(v or 0) > 0:
                cell.fill.fore_color.rgb = RGBColor(255, 199, 206)
                p.font.color.rgb = RGBColor(156, 0, 6)
                p.font.bold = True

    add_text(slide, "Only open Epics and active descendants are included. Done and Deprecated work is excluded.", 0.42, 7.12, 12.48, 0.22, 9, False, gray)
    prs.save(dest)
    return dest


def main():
    ensure()
    if not REPORTING_CONFIG_PATH.exists():
        raise FileNotFoundError(f"Missing reporting config: {REPORTING_CONFIG_PATH}")

    rep_cfg = json.loads(REPORTING_CONFIG_PATH.read_text(encoding="utf-8"))
    analysis_path = resolve(rep_cfg["input"]["analysis_file"])
    if not analysis_path.exists():
        raise FileNotFoundError(
            f"Analysis file not found at {analysis_path}. Run project_analysis.py first."
        )

    analysis = json.loads(analysis_path.read_text(encoding="utf-8"))
    level = str(rep_cfg["reporting_structure"]["selected_level"])
    combined_cfg = analysis["combined_config"]
    rows = analysis["rows"]
    forecast = analysis["forecast"]
    subtitle = rep_cfg["reporting_structure"]["levels"][level]["name"]

    # Fix: When Level 3 domain filter is active, recalculate KPIs on the filtered Epic slice
    if level == "3":
        domain_filter = rep_cfg["reporting_structure"]["levels"]["3"]["domain_filter"]
        if domain_filter.get("enabled", True):
            field_name = domain_filter["field"]
            target_val = domain_filter["value"].strip().lower()
            matching_epics = {
                r["key"] for r in rows
                if r["parent_key"] is None and target_val in str(r.get(field_name, "")).lower()
            }
            rows = [r for r in rows if r["epic_key"] in matching_epics]
            forecast = calculate_project_forecast(
                combined_cfg=combined_cfg,
                all_rows=rows,
                epic_count=len(matching_epics),
                query_timestamp=forecast["query_timestamp"],
            )
            subtitle = f"Domain Delivery ({domain_filter['value']})"

    dest = resolve(rep_cfg["output"]["pptx_file"])
    created = generate_pptx_report(combined_cfg, rows, forecast, dest, subtitle_tag=subtitle)
    print(f"PowerPoint (Level {level}) generated: {created}")


if __name__ == "__main__":
    main()
