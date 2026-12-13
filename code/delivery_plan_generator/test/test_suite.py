import json, sys, tempfile, unittest
from pathlib import Path
from datetime import date
from openpyxl import load_workbook
from pptx import Presentation
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
from delivery_plan_generator import load_project, generate, ConfigError, PlanValidationError, timeline_buckets
FIX=Path(__file__).parent/'fixtures'

class DeliveryPlanTests(unittest.TestCase):
    def test_valid_configuration_and_domain_relationships(self):
        p=load_project(FIX/'valid_all_outputs.json')
        self.assertEqual(len(p.teams),3); self.assertEqual(p.teams[0].swimlane.tasks[0].id,'DATA-01'); self.assertEqual(p.teams[0].swimlane.tasks[0].percent_complete,50)
        self.assertEqual(p.project_milestones[0].id,'PM-01')
    def test_invalid_fixtures(self):
        expected={'invalid_project_dates.json':'Project end date','invalid_task_dates.json':'cannot precede start date','invalid_duplicate_ids.json':'Duplicate work item ID','invalid_missing_dependency.json':'unknown dependency ID','invalid_self_dependency.json':'cannot depend on itself','invalid_circular_dependency.json':'Circular dependency','invalid_shape.json':'shape','invalid_color.json':'color','invalid_output.json':'Invalid output','invalid_percent_complete.json':'percent_complete'}
        for filename, message in expected.items():
            with self.subTest(filename=filename), self.assertRaises(ConfigError) as ctx: load_project(FIX/filename)
            self.assertIn(message,str(ctx.exception))
    def test_timeline_divisions(self):
        q=timeline_buckets(date(2027,1,1),date(2027,12,31),'quarterly')
        self.assertEqual([x[2] for x in q],['Q1 2027','Q2 2027','Q3 2027','Q4 2027'])
        self.assertFalse(any('–' in x[2] for x in q))
        self.assertEqual(len(timeline_buckets(date(2027,1,1),date(2027,1,3),'daily')),3)
        self.assertEqual(len(timeline_buckets(date(2027,1,1),date(2027,1,14),'weekly')),2)
        self.assertEqual([x[2] for x in timeline_buckets(date(2027,1,1),date(2027,3,31),'monthly')],['Jan 2027','Feb 2027','Mar 2027'])
    def test_end_to_end_artifacts_and_independent_expectations(self):
        with tempfile.TemporaryDirectory() as td:
            p=generate(FIX/'valid_all_outputs.json',td); ppt=Path(td)/p.pptx_file; xlsx=Path(td)/p.xlsx_file
            self.assertTrue(ppt.exists()); self.assertTrue(xlsx.exists())
            prs=Presentation(ppt); self.assertAlmostEqual(prs.slide_width/prs.slide_height,16/9,places=2)
            texts=[sh.text for sl in prs.slides for sh in sl.shapes if sh.has_text_frame]
            for label in ['Integrated Delivery Plan','Prepare Dataset','Production Launch','Data Engineering']:
                self.assertTrue(any(label in t for t in texts),label)
            expected_connectors=sum(len(i.depends_on) for i in p.all_items())
            actual_connectors=sum(1 for sl in prs.slides for sh in sl.shapes if sh.shape_type==9)
            self.assertEqual(actual_connectors,expected_connectors)
            first_task_bg=next(sh for sh in prs.slides[0].shapes if sh.name.startswith('Task Background - '))
            first_connector=next(sh for sh in prs.slides[0].shapes if sh.shape_type==9)
            self.assertLess(prs.slides[0].shapes._spTree.index(first_connector._element),prs.slides[0].shapes._spTree.index(first_task_bg._element))
            for sl in prs.slides:
                for sh in sl.shapes:
                    if sh.shape_type==9:
                        self.assertGreater(sh.begin_y,0)
                        self.assertGreater(sh.end_y,0)
                        self.assertLess(sh.begin_y,prs.slide_height)
                        self.assertLess(sh.end_y,prs.slide_height)
            wb=load_workbook(xlsx,data_only=True)
            self.assertIn('Grouped Plan',wb.sheetnames); self.assertIn('Gantt',wb.sheetnames)
            self.assertIn('% Complete',[c.value for c in wb['Grouped Plan'][1]])
            self.assertIn('% Complete',[c.value for c in wb['Gantt'][1]])
            ws=wb['Grouped Plan']; self.assertTrue(any(r.outlineLevel>0 for r in ws.row_dimensions.values()))
            data_row=next(r for r in ws.iter_rows(min_row=2,values_only=True) if r[2]=='Prepare Dataset')
            self.assertEqual(data_row[5],50)
            gantt=wb['Gantt']; headers=[c.value for c in gantt[1]]
            self.assertIn('Jan 2027',headers); self.assertIn('Jun 2027',headers)
            # Independent expected-bucket calculation: Apr 1-Jun 30 occupies Apr, May, Jun.
            start=date(2027,4,1); finish=date(2027,6,30)
            expected=[]
            for month in (1,2,3,4,5,6):
                bs=date(2027,month,1); be=date(2027,month+1,1)-__import__('datetime').timedelta(days=1) if month<12 else date(2027,12,31)
                if start<=be and finish>=bs: expected.append(month)
            self.assertEqual(expected,[4,5,6])
            # Verify the rendered Gantt row for a task spanning Apr-Jun uses those three buckets.
            row=next(r for r in gantt.iter_rows(min_row=2,values_only=True) if r[2]=='System Validation')
            self.assertEqual(row[6],50)
            self.assertEqual([i+1 for i,v in enumerate(row[7:],7) if v=='■'],[11,12,13])
    def test_quarterly_gantt_april_through_june_fills_q2_only(self):
        raw=json.loads((FIX/'valid_all_outputs.json').read_text())
        raw['project']['timeline']['division']='quarterly'
        with tempfile.TemporaryDirectory() as td:
            cfg=Path(td)/'quarterly.json'; cfg.write_text(json.dumps(raw)); p=generate(cfg,td)
            wb=load_workbook(Path(td)/p.xlsx_file,data_only=True); ws=wb['Gantt']
            headers=[c.value for c in ws[1]]
            self.assertEqual(headers[7:],['Q1 2027','Q2 2027'])
            row=next(r for r in ws.iter_rows(min_row=2,values_only=True) if r[2]=='System Validation')
            # Independent expectation: Apr 1-Jun 30 intersects Q2, not Q1.
            self.assertEqual([i for i,v in enumerate(row[7:]) if v=='■'],[1])


    def test_percent_complete_validation_and_defaults(self):
        raw=json.loads((FIX/'valid_all_outputs.json').read_text())
        task=raw['project']['teams'][0]['swimlane']['tasks'][0]
        for bad in (-5,101,50.5,'50',True):
            with self.subTest(value=bad):
                candidate=json.loads(json.dumps(raw)); candidate['project']['teams'][0]['swimlane']['tasks'][0]['percent_complete']=bad
                with tempfile.TemporaryDirectory() as td:
                    cfg=Path(td)/'bad.json'; cfg.write_text(json.dumps(candidate))
                    with self.assertRaises(PlanValidationError) as ctx: load_project(cfg)
                    self.assertIn('percent_complete',str(ctx.exception))
        task.pop('percent_complete',None)
        with tempfile.TemporaryDirectory() as td:
            cfg=Path(td)/'default.json'; cfg.write_text(json.dumps(raw))
            self.assertEqual(load_project(cfg).teams[0].swimlane.tasks[0].percent_complete,0)
        for good in (0,25,50,75,100):
            candidate=json.loads(json.dumps(raw)); candidate['project']['teams'][0]['swimlane']['tasks'][0]['percent_complete']=good
            with tempfile.TemporaryDirectory() as td:
                cfg=Path(td)/'good.json'; cfg.write_text(json.dumps(candidate))
                self.assertEqual(load_project(cfg).teams[0].swimlane.tasks[0].percent_complete,good)

    def test_progress_overlay_is_exact_percentage_of_full_bar(self):
        with tempfile.TemporaryDirectory() as td:
            p=generate(FIX/'valid_all_outputs.json',td)
            prs=Presentation(Path(td)/p.pptx_file)
            shapes={sh.name:sh for sh in prs.slides[0].shapes}
            bg=shapes['Task Background - DATA-01']
            overlay=shapes['Progress Overlay - DATA-01']
            self.assertEqual(overlay.width,round(bg.width*0.5))
            self.assertEqual(shapes['Task Background - DATA-02'].width,shapes['Progress Overlay - DATA-02'].width*4)
            self.assertNotIn('Progress Overlay - PLAT-02',shapes)  # 0% has no saturated overlay.
            self.assertEqual(shapes['Task Background - QA-01'].width,shapes['Progress Overlay - QA-01'].width)  # 100% fills the bar.

    def test_today_marker_uses_system_date_when_within_project_period(self):
        today=date.today()
        raw={'project':{'name':'Today Marker Test','start_date':today.isoformat(),'end_date':today.isoformat(),'outputs':['swimlane'],'timeline':{'division':'daily'},'teams':[{'name':'Team','swimlane':{'tasks':[],'milestones':[]}}]}}
        with tempfile.TemporaryDirectory() as td:
            cfg=Path(td)/'today.json'; cfg.write_text(json.dumps(raw)); p=generate(cfg,td)
            prs=Presentation(Path(td)/p.pptx_file)
            self.assertTrue(any(sh.name=='Today Marker' for sh in prs.slides[0].shapes))

    def test_task_date_badges_are_optional(self):
        default_project=load_project(FIX/'valid_all_outputs.json')
        self.assertFalse(default_project.timeline.show_task_dates)
        raw=json.loads((FIX/'valid_all_outputs.json').read_text())
        raw['project']['timeline']['show_task_dates']=True
        with tempfile.TemporaryDirectory() as td:
            cfg=Path(td)/'dates.json'; cfg.write_text(json.dumps(raw)); p=generate(cfg,td)
            prs=Presentation(Path(td)/p.pptx_file)
            texts=[sh.text for sh in prs.slides[0].shapes if sh.has_text_frame]
            self.assertTrue(any('01/10–02/15' in text for text in texts))

    def test_swimlane_only_does_not_create_excel(self):
        with tempfile.TemporaryDirectory() as td:
            p=generate(FIX/'valid_swimlane_only.json',td)
            self.assertTrue((Path(td)/p.pptx_file).exists()); self.assertFalse((Path(td)/p.xlsx_file).exists())
    def test_all_four_division_labels(self):
        for div in ('daily','weekly','monthly','quarterly'):
            raw=json.loads((FIX/'valid_all_outputs.json').read_text()); raw['project']['timeline']['division']=div
            with tempfile.TemporaryDirectory() as td:
                cfg=Path(td)/'cfg.json'; cfg.write_text(json.dumps(raw)); p=generate(cfg,td)
                wb=load_workbook(Path(td)/p.xlsx_file,read_only=True); self.assertGreater(wb['Gantt'].max_column,6)

if __name__=='__main__': unittest.main(verbosity=2)
