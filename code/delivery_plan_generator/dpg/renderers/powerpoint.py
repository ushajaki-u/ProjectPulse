"""Editable PowerPoint swimlane renderer."""
from __future__ import annotations
from datetime import date
from pathlib import Path
from ..models import Project
from ..timeline import timeline_buckets
from ..formatting import _rgb, lighten_hex

def render_powerpoint(project: Project, output_path: Path) -> None:
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    left, right, top, bottom = 2.35, 12.95, 1.55, 7.05
    title = slide.shapes.add_textbox(Inches(.35), Inches(.18), Inches(12.5), Inches(.48)).text_frame
    title.text = project.name; title.paragraphs[0].font.size = Pt(24); title.paragraphs[0].font.bold = True
    if project.subtitle:
        tb = slide.shapes.add_textbox(Inches(.37), Inches(.72), Inches(12), Inches(.3)); tb.text_frame.text = project.subtitle; tb.text_frame.paragraphs[0].font.size = Pt(11)
    datebox = slide.shapes.add_textbox(Inches(.37), Inches(1.08), Inches(12), Inches(.25)); datebox.text_frame.text = f"{project.start_date:%b %d, %Y} – {project.end_date:%b %d, %Y}"; datebox.text_frame.paragraphs[0].font.size = Pt(9)
    lanes = [(t.swimlane.name, t.swimlane) for t in project.teams]
    if project.project_milestones: lanes.append(("Project Milestones", None))
    lane_h = (bottom-top) / max(1, len(lanes)); total_days = max(1, (project.end_date-project.start_date).days)
    def x_for(d): return Inches(left + (right-left) * ((d-project.start_date).days / total_days))
    # Header grid and labels; actual item coordinates always use actual dates.
    buckets = timeline_buckets(project.start_date, project.end_date, project.timeline.division)
    for bs, be, label in buckets:
        x = x_for(bs); shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, Inches(1.42), Inches(.012), Inches(bottom-1.42)); shp.fill.background(); shp.line.color.rgb = RGBColor(210,210,210); shp.line.width = Pt(.5)
        tx = slide.shapes.add_textbox(x, Inches(1.23), Inches(max(.35, (right-left)*(be-bs).days/total_days + .08)), Inches(.18)); tx.text_frame.text = label; tx.text_frame.paragraphs[0].font.size = Pt(7)
    positions: dict[str, tuple[float,float,float,float]] = {}
    for idx, (lane_name, lane) in enumerate(lanes):
        y = top + idx*lane_h
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(.3), Inches(y), Inches(12.8), Inches(lane_h-.03))
        bg.fill.solid()
        bg_rgb = RGBColor(*_rgb(lane.color)) if lane else RGBColor(253, 242, 242)
        bg.fill.fore_color.rgb = bg_rgb
        bg.line.color.rgb = RGBColor(225,228,232)
        label = slide.shapes.add_textbox(Inches(.38), Inches(y+.06), Inches(1.8), Inches(lane_h-.1)); label.text_frame.text = lane_name; label.text_frame.paragraphs[0].font.size = Pt(10); label.text_frame.paragraphs[0].font.bold = True
        items = []
        if lane:
            items.extend((t, t.start_date, t.end_date, "task") for t in lane.tasks)
            items.extend((m, m.date, m.date, "milestone") for m in lane.milestones)
        else:
            items.extend((m, m.date, m.date, "milestone") for m in project.project_milestones)
        # Deterministic vertical stacking within lane prevents same-lane overlaps.
        row_h = max(.22, min(.42, (lane_h-.16)/max(1, len(items))))
        for j, (item, ds, de, kind) in enumerate(items):
            yy = y+.08+j*row_h; x1 = x_for(ds); x2 = x_for(de)
            if kind == "task":
                width = max(Inches(.045), x2-x1)
                bar_height = Inches(max(.13,row_h-.035))
                base_hex = lighten_hex(item.color, 0.65)
                # Full-duration background communicates the planned duration.
                background = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x1, Inches(yy), width, bar_height)
                background.name = f"Task Background - {item.id}"
                background.fill.solid(); background.fill.fore_color.rgb = RGBColor(*_rgb(base_hex))
                background.line.color.rgb = RGBColor(*_rgb(base_hex))
                # Saturated foreground communicates the PM-entered completion percentage.
                progress_width = int(width * (item.percent_complete / 100.0))
                if item.percent_complete > 0 and progress_width > 0:
                    progress = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x1, Inches(yy), progress_width, bar_height)
                    progress.name = f"Progress Overlay - {item.id}"
                    progress.fill.solid(); progress.fill.fore_color.rgb = RGBColor(*_rgb(item.color))
                    progress.line.color.rgb = RGBColor(*_rgb(item.color))
                # Keep task label legible on both the pale and saturated portions.
                label_box = slide.shapes.add_textbox(x1, Inches(yy), width, bar_height)
                label_box.name = f"Task Label - {item.id}"
                tf=label_box.text_frame; tf.clear(); tf.margin_left=Pt(3); tf.margin_right=Pt(2); tf.vertical_anchor=MSO_ANCHOR.MIDDLE
                p=tf.paragraphs[0]; p.text=item.name + (f" ({item.percent_complete}%)" if item.percent_complete > 0 else "")
                p.font.size=Pt(7); p.font.color.rgb=RGBColor(255,255,255) if item.percent_complete >= 35 else RGBColor(35,45,55); p.font.bold=True
                if project.timeline.show_task_dates:
                    badge_width = Inches(.88)
                    badge_x = x1 + width
                    # Place the compact date badge beside the bar only when it fits on the slide.
                    if badge_x + badge_width <= Inches(right):
                        badge = slide.shapes.add_textbox(badge_x + Inches(.035), Inches(yy), badge_width, bar_height)
                        badge.text_frame.text = f"{item.start_date:%m/%d}–{item.end_date:%m/%d}"
                        badge.text_frame.paragraphs[0].font.size = Pt(6)
                        badge.text_frame.paragraphs[0].font.color.rgb = RGBColor(75,75,75)
                positions[item.id]=(int(x1),int(Inches(yy)),int(width),int(bar_height))
            else:
                shape_type={"star":MSO_SHAPE.STAR_5_POINT,"diamond":MSO_SHAPE.DIAMOND,"circle":MSO_SHAPE.OVAL,"triangle":MSO_SHAPE.ISOSCELES_TRIANGLE}[item.shape]
                marker=slide.shapes.add_shape(shape_type, x1-Inches(.075), Inches(yy+.015), Inches(.15), Inches(.15)); marker.name = f"Milestone Marker - {item.id}"; marker.fill.solid(); marker.fill.fore_color.rgb=RGBColor(*_rgb(item.color)); marker.line.color.rgb=RGBColor(*_rgb(item.color))
                lab_w = Inches(1.45)
                if x1 + Inches(.08) + lab_w > Inches(right + 0.1):
                    lab = slide.shapes.add_textbox(x1 - lab_w - Inches(.08), Inches(yy), lab_w, Inches(.2))
                    lab.text_frame.paragraphs[0].alignment = PP_ALIGN.RIGHT
                else:
                    lab = slide.shapes.add_textbox(x1+Inches(.08), Inches(yy), lab_w, Inches(.2))
                lab.text_frame.text=f"{item.name} ({ds:%m/%d})"; lab.text_frame.paragraphs[0].font.size=Pt(7)
                positions[item.id]=(int(x1),int(Inches(yy+.015)),int(Inches(.15)),int(Inches(.15)))
    # System-date marker: deterministic for the machine's current local date.
    today = date.today()
    if project.start_date <= today <= project.end_date:
        marker = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x_for(today)-Inches(.008), Inches(top), Inches(.016), Inches(bottom-top))
        marker.name = "Today Marker"
        marker.fill.solid(); marker.fill.fore_color.rgb = RGBColor(220, 45, 45)
        marker.line.fill.background()
        marker_text = slide.shapes.add_textbox(x_for(today)+Inches(.035), Inches(top-.22), Inches(.55), Inches(.18))
        marker_text.text_frame.text = "TODAY"
        marker_text.text_frame.paragraphs[0].font.size = Pt(7)
        marker_text.text_frame.paragraphs[0].font.bold = True
        marker_text.text_frame.paragraphs[0].font.color.rgb = RGBColor(190, 35, 35)
    # Native editable connectors, routed from predecessor to dependent item.
    for item in project.all_items():
        for dep in item.depends_on:
            if dep not in positions or item.id not in positions: continue
            px,py,pw,ph=positions[dep]; tx,ty,tw,th=positions[item.id]
            conn=slide.shapes.add_connector(MSO_CONNECTOR.ELBOW, int(px+pw), int(py+ph/2), int(tx), int(ty+th/2))
            conn.line.color.rgb=RGBColor(90,90,90); conn.line.width=Pt(1)
    # Keep dependency connectors behind task bars and milestone markers so they
    # communicate relationships without obscuring progress labels or symbols.
    item_prefixes = ("Task Background - ", "Task Label - ", "Milestone Marker - ")
    first_item = next((sh for sh in slide.shapes if sh.name.startswith(item_prefixes)), None)
    if first_item is not None:
        sp_tree = slide.shapes._spTree
        insert_at = sp_tree.index(first_item._element)
        connector_elements = [sh._element for sh in slide.shapes if sh.shape_type == 9]
        for element in connector_elements:
            sp_tree.remove(element)
            sp_tree.insert(insert_at, element)
            insert_at += 1
    prs.save(output_path)
