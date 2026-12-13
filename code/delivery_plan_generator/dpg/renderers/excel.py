"""Excel Gantt and grouped-plan renderer."""
from __future__ import annotations
from pathlib import Path
from ..models import Project
from ..timeline import timeline_buckets

def render_excel(project: Project, output_path: Path) -> None:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.dimensions import ColumnDimension
    wb=Workbook(); default=wb.active; wb.remove(default)
    header_fill=PatternFill("solid", fgColor="1F4E78")
    def style_header(ws, row=1):
        for c in ws[row]: c.font=Font(bold=True,color="FFFFFF"); c.fill=header_fill; c.alignment=Alignment(wrap_text=True,vertical="center")
        ws.row_dimensions[row].height=28
    if "excel_grouped_plan" in project.outputs:
        ws=wb.create_sheet("Grouped Plan")
        ws.append(["Team / Group","Type","Work Item","Start","Finish / Date","% Complete","Color","Depends On"]); style_header(ws)
        for team in project.teams:
            ws.append([team.name,"Team",team.name,None,None,None,None,None]); group_row=ws.max_row; ws.row_dimensions[group_row].outlineLevel=0
            for task in team.swimlane.tasks:
                ws.append([team.name,"Task",task.name,task.start_date,task.end_date,task.percent_complete,"#"+task.color,", ".join(task.depends_on)]); ws.row_dimensions[ws.max_row].outlineLevel=1
            for m in team.swimlane.milestones:
                ws.append([team.name,"Milestone",m.name,m.date,m.date,None,"#"+m.color,", ".join(m.depends_on)]); ws.row_dimensions[ws.max_row].outlineLevel=1
        if project.project_milestones:
            ws.append(["Project Milestones","Group","Project Milestones",None,None,None,None,None]); group_row=ws.max_row
            for m in project.project_milestones:
                ws.append(["Project Milestones","Milestone",m.name,m.date,m.date,None,"#"+m.color,", ".join(m.depends_on)]); ws.row_dimensions[ws.max_row].outlineLevel=1
        ws.sheet_properties.outlinePr.summaryBelow=False; ws.freeze_panes="A2"; ws.auto_filter.ref=ws.dimensions
    if "gantt" in project.outputs:
        ws=wb.create_sheet("Gantt")
        buckets=timeline_buckets(project.start_date,project.end_date,project.timeline.division)
        ws.append(["Team","Type","Work Item","Start","Finish / Date","Depends On","% Complete"]+[b[2] for b in buckets]); style_header(ws)
        for team in project.teams:
            for task in team.swimlane.tasks:
                row=[team.name,"Task",task.name,task.start_date,task.end_date,", ".join(task.depends_on),task.percent_complete]
                row += ["■" if task.start_date <= be and task.end_date >= bs else "" for bs,be,_ in buckets]
                ws.append(row)
                for ci,(bs,be,_) in enumerate(buckets,8):
                    if task.start_date <= be and task.end_date >= bs: ws.cell(ws.max_row,ci).fill=PatternFill("solid",fgColor=task.color)
            for m in team.swimlane.milestones:
                row=[team.name,"Milestone",m.name,m.date,m.date,", ".join(m.depends_on),None] + ["◆" if bs<=m.date<=be else "" for bs,be,_ in buckets]; ws.append(row)
        for m in project.project_milestones:
            row=["Project Milestones","Milestone",m.name,m.date,m.date,", ".join(m.depends_on),None] + ["◆" if bs<=m.date<=be else "" for bs,be,_ in buckets]; ws.append(row)
        ws.freeze_panes="H2"
    for ws in wb.worksheets:
        ws.column_dimensions["A"].width=22
        for col in range(2,ws.max_column+1): ws.column_dimensions[get_column_letter(col)].width=16 if col<7 else 13
        for row in ws.iter_rows(min_row=2):
            for c in row:
                if hasattr(c.value,"year"): c.number_format="yyyy-mm-dd"
                c.alignment=Alignment(vertical="center",wrap_text=True)
    wb.save(output_path)

