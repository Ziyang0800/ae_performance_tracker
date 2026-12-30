"""Employment gaps, exact-day assessment and transactional change workflows."""
import io
import json
import sqlite3
import unittest
from unittest.mock import patch
import openpyxl
from pptx import Presentation
import test_regressions
import staff_lifecycle as life


class StaffLifecycleTests(test_regressions.RegressionTests):
    def token(self):
        self.assertEqual(self.client.get('/team').status_code,200)
        with self.client.session_transaction() as session:
            return session['team_token']

    def change(self, action, when=None, commit=True, **extra):
        with self.connection() as conn:
            version=life.version(conn,1)
        if action=='depart' and when=='2026-10-20':
            extra.setdefault('quality_reviews',{'1-2026-10':{'count':1,'note':'Reviewed original October count'}})
        return self.client.post('/team/change',json=dict(token=self.token(),engineer_id=1,version=version,
            action=action,effective_date=when,commit=commit,**extra))

    def context(self, period='2026-11'):
        with self.web.app.test_request_context('/',query_string={'period':period}):
            with patch.object(self.web,'render_template',side_effect=lambda _,**ctx:ctx):
                return self.web.dashboard()

    def seed_daily(self):
        with self.connection() as conn:
            conn.execute("UPDATE engineers SET joined_date='2026-10-01' WHERE id=1")
            conn.execute('DELETE FROM calibrations WHERE cal_month=11')
            conn.execute('DELETE FROM attendance WHERE month=11')
            for day in (1,9,10,20,24,25,30):
                conn.execute("INSERT INTO calibrations(model_id,cal_by,cal_date,cal_day,cal_month,cal_year,category,mos) VALUES ('MODEL','test.ae',?, ?,11,2026,'CRD_ETE',0)",(f'2026-11-{day:02d}',day))
                conn.execute("INSERT INTO attendance(formal_name,day,month,year,raw_status,actual_hours,capped_hours) VALUES (' Test   Engineer ',?,11,2026,'10',10,10)",(day,))
            conn.execute("INSERT INTO model_groups(model_id,group_name) VALUES ('MODEL','CSG')")

    def test_backfill_admin_preview_history_and_incentives(self):
        self.seed_daily()
        with self.connection() as conn:
            conn.execute("INSERT INTO staff_roles VALUES(1,'Admin')")
            conn.execute('UPDATE engineers SET track_performance=0 WHERE id=1')
        before=self.snapshot()
        ctx=self.context()
        self.assertFalse(ctx['unmapped_techs'])
        self.assertEqual(ctx['checks']['excluded'][0]['units'],7)
        self.assertIn('History unavailable',self.client.get('/history?mode=engineer&target=1').text)
        preview=self.change('role','2026-11-10',commit=False,to_role='Admin',note='Original transfer')
        self.assertEqual(preview.status_code,200,preview.text)
        self.assertIn('6 active AE, 0 training, 5 Admin',preview.json['impact'])  # Oct 4 + Nov 2
        self.assertFalse(self.context()['summary'])
        saved=self.change('role','2026-11-10',to_role='Admin',note='Original transfer')
        self.assertEqual(saved.status_code,200,saved.text)
        self.assertEqual(self.snapshot(),before)
        ctx=self.context()
        self.assertEqual(ctx['summary'][0]['total_units'],2)
        self.assertEqual(ctx['checks']['excluded'][0]['units'],5)
        self.assertEqual(ctx['checks']['awards'][0]['worked_days'],2)
        self.assertEqual(self.context('2026-10')['checks']['awards'][0]['station'],'Signal Analyzer')
        self.assertIn('Role change',self.client.get('/activity?category=Transfers').text)
        self.assertEqual(self.history_context(mode='engineer',target=1)['ledger'][0]['units'],2)
        book=openpyxl.load_workbook(io.BytesIO(self.client.get('/export_incentives?year=2026').data))
        self.assertEqual(book['Monthly results']['E3'].value,2)
        with self.connection() as conn:
            self.assertEqual(life.state_at(conn,1,'2026-11-09'),'active')
            self.assertEqual(life.state_at(conn,1,'2026-11-10'),'support')
            event=conn.execute("SELECT id FROM staff_lifecycle_events WHERE action='role'").fetchone()[0]
        self.assertEqual(self.change('void',event_id=event,note='Wrong date').status_code,200)
        self.assertFalse(self.context()['summary'])
        self.assertEqual(self.snapshot(),before)

    def test_role_round_trip_excludes_admin_month_and_preserves_first_month(self):
        self.seed_daily()
        with self.connection() as conn:
            conn.execute("INSERT INTO staff_roles VALUES(1,'AE')")
        original=self.context('2026-10')
        self.assertEqual(self.change('role','2026-11-01',to_role='Admin',note='Admin move').status_code,200)
        self.assertEqual(self.context('2026-10')['summary'],original['summary'])
        self.assertEqual(self.context('2026-10')['checks']['awards'],original['checks']['awards'])
        self.assertFalse(self.context()['checks']['awards'])
        self.assertFalse(self.context()['unmapped_techs'])
        self.assertEqual(self.change('role','2026-11-01',to_role='AE',note='Duplicate').status_code,400)
        self.assertEqual(self.change('role','2026-11-20',to_role='Admin',note='Conflict').status_code,400)
        self.assertEqual(self.change('role','2026-11-20',to_role='AE',note='Return').status_code,200)
        self.assertEqual(self.context()['summary'][0]['total_units'],4)
        self.assertEqual(self.context()['checks']['awards'][0]['worked_days'],4)
        self.assertEqual(self.change('role','2026-11-22',to_role='Admin',note='').status_code,400)

    def test_mech_split_role_uses_only_ae_attendance_and_units(self):
        self.seed_daily()
        with self.connection() as conn:
            conn.execute("INSERT INTO staff_roles VALUES(1,'AE')")
            conn.execute("UPDATE stations SET name='MECH LAB' WHERE id=?",(self.station_b,))
        self.assertEqual(self.change('role','2026-11-10',to_role='Admin',note='Admin move').status_code,200)
        result=self.context()['checks']['awards'][0]
        self.assertEqual((result['output'],result['worked_days'],result['total']),(2,2,150))
        with self.connection() as conn:
            conn.execute("DELETE FROM attendance WHERE month=11 AND day<10")
        self.assertEqual(self.context()['checks']['awards'][0]['total'],0)

    def test_role_change_requires_dated_quality_review_and_respects_gaps(self):
        self.seed_daily()
        with self.connection() as conn:
            conn.execute("INSERT INTO staff_roles VALUES(1,'AE')")
            conn.execute("INSERT INTO quality_logs (engineer_id,year,month,mistakes) VALUES (1,2026,11,2)")
        change=dict(to_role='Admin',note='Support role')
        self.assertEqual(self.change('role','2026-11-10',**change).status_code,400)
        self.assertEqual(self.change('role','2026-11-10',quality_reviews={
            '1-2026-11':dict(count=1,note='Reviewed active dates')},**change).status_code,200)
        self.assertEqual(self.context()['summary'][0]['mistakes'],1)
        self.assertEqual(self.change('depart','2026-11-21',note='Left').status_code,200)
        self.assertEqual(self.change('role','2026-11-30',to_role='AE',note='During gap').status_code,400)

    def test_activity_lists_committed_transfers_and_their_actor(self):
        response = self.change('transfer','2026-12',station_id=self.station_a,note='December move')
        self.assertEqual(response.status_code,200,response.text)
        activity = self.client.get('/activity?category=Transfers&q=December').text
        self.assertIn('December move',activity)
        self.assertIn('test.owner',activity)
        self.assertIn('2026-12',activity)

    def test_preview_is_read_only_and_commit_requires_csrf_and_version(self):
        before=self.snapshot()
        response=self.change('train','2026-11-10',commit=False)
        self.assertEqual(response.status_code,200,response.data)
        with self.connection() as conn:
            self.assertFalse(life.managed(conn,1))
            self.assertEqual(life.version(conn,1),0)
        self.assertEqual(before,self.snapshot())
        response=self.client.post('/team/change',json={'action':'train','engineer_id':1,'effective_date':'2026-11-10'})
        self.assertEqual(response.status_code,400)
        self.assertEqual(self.change('train','2026-11-10').status_code,200)
        response=self.client.post('/team/change',json={'token':self.token(),'action':'activate','engineer_id':1,'version':0,'effective_date':'2026-11-25','commit':True})
        self.assertEqual(response.status_code,400)

    def test_training_filters_both_units_and_fractional_days_without_changing_source(self):
        self.seed_daily();raw=self.snapshot()
        self.assertEqual(self.change('train','2026-11-10').status_code,200)
        self.assertEqual(self.change('activate','2026-11-25').status_code,200)
        person=self.context()['summary'][0]
        self.assertEqual(person['total_units'],4) # 1,9,25,30
        self.assertEqual(person['total_hours'],40)
        self.assertEqual(person['pi'],0.8) # 4 / (40/8), no rounding of denominator
        self.assertEqual(raw,self.snapshot())
        history=self.history_context(mode='engineer',target=1)
        self.assertEqual(history['ledger'][0]['units'],4)
        response=self.client.get('/export_excel?period=2026-11')
        book=openpyxl.load_workbook(io.BytesIO(response.data),data_only=True)
        self.assertEqual(book['P.I. & Quality Summary']['C2'].value,4)
        self.assertEqual(self.client.get('/analytics?quarter=Q1%20FY%2727').status_code,200)
        for url in ('/export_pptx?period=2026-11','/export_quarterly_pptx?quarter=Q1%20FY%2727'):
            response=self.client.get(url)
            self.assertEqual(response.status_code,200)
            self.assertGreater(len(Presentation(io.BytesIO(response.data)).slides),1)

    def test_departure_rejoin_preserves_gap_and_earlier_service(self):
        self.seed_daily();raw=self.snapshot()
        self.assertEqual(self.change('depart','2026-10-20').status_code,200)
        self.assertEqual(self.change('rejoin','2026-11-10',station_id=self.station_b,initial_status='training').status_code,200)
        self.assertEqual(self.change('activate','2026-11-25').status_code,200)
        self.assertEqual(self.context()['summary'][0]['total_units'],2)
        with self.connection() as conn:
            self.assertEqual(life.state_at(conn,1,'2026-10-21'),'departed')
            self.assertEqual(life.state_at(conn,1,'2026-11-09'),'departed')
            self.assertEqual(life.state_at(conn,1,'2026-11-10'),'training')
            self.assertEqual(life.state_at(conn,1,'2026-11-25'),'active')
            self.assertEqual(conn.execute('SELECT resigned_date FROM engineers WHERE id=1').fetchone()[0],None)
            self.assertEqual(life.employment_in_month(conn,1,2026,11),(True,True,False))
        self.assertEqual(raw,self.snapshot())

    def test_quarterly_pptx_lists_managed_departure_and_rejoin(self):
        self.seed_daily()
        self.assertEqual(self.change('depart','2026-10-20').status_code,200)
        self.assertEqual(self.change('rejoin','2026-11-10',station_id=self.station_b,initial_status='training').status_code,200)
        before=self.snapshot()
        for quarter,month,row in [("Q4 FY'26",'Oct',3),("Q1 FY'27",'Nov',4)]:
            response=self.client.get('/export_quarterly_pptx',query_string={'quarter':quarter})
            self.assertEqual(response.status_code,200)
            deck=Presentation(io.BytesIO(response.data))
            table=next(shape.table for slide in deck.slides for shape in slide.shapes if shape.has_table and shape.table.cell(1,0).text=='HEADCOUNT')
            column=next(i for i in range(1,4) if month.lower() in table.cell(0,i).text.lower())
            self.assertIn('Test Engineer',table.cell(row,column).text)
        self.assertEqual(before,self.snapshot())

    def test_quarterly_comparison_matches_analytics_and_discloses_exclusions(self):
        with self.connection() as conn:
            conn.execute("UPDATE calibrations SET model_id='MAPPED'")
            conn.execute("INSERT INTO model_groups(model_id,group_name) VALUES ('MAPPED','CSG')")
            conn.execute("UPDATE calibrations SET model_id='UNMAPPED' WHERE id=(SELECT MAX(id) FROM calibrations)")
            conn.execute("INSERT INTO rejection_logs(cal_by,model_id,reject_year,reject_month) VALUES ('test.ae','MAPPED',2026,10)")
        before=self.snapshot()
        with self.web.app.test_request_context('/analytics',query_string={'quarter':"Q1 FY'27"}):
            with patch.object(self.web,'render_template',side_effect=lambda _,**ctx:ctx):
                analytics=self.web.analytics()
        response=self.client.get('/export_quarterly_pptx',query_string={'quarter':"Q1 FY'27"})
        self.assertEqual(response.status_code,200)
        deck=Presentation(io.BytesIO(response.data))
        slide=next(slide for slide in deck.slides if any(shape.has_text_frame and shape.text=='QUARTER OVERVIEW & QoQ' for shape in slide.shapes))
        table=next(shape.table for shape in slide.shapes if shape.has_table)
        expected=analytics['overall_row']
        overall_index=len(table.rows)-1
        self.assertEqual(table.cell(overall_index,1).text.splitlines()[0],str(expected['volume']))
        self.assertEqual(table.cell(overall_index,2).text.splitlines()[0],f"{expected['pi']:.1f}")
        self.assertEqual(table.cell(overall_index,3).text.splitlines()[0].split()[0],f"{expected['tat']}%")
        self.assertEqual(table.cell(overall_index,4).text.splitlines()[0].split()[0],f"{expected['quality']:.1f}%")
        self.assertEqual(table.cell(overall_index,5).text.splitlines()[1],'-1 QoQ')
        self.assertEqual(str(table.cell(overall_index,5).text_frame.paragraphs[1].font.color.rgb),'A9F1D7')
        self.assertEqual(len(table.rows),len(analytics['quarterly_group_data'])+2)
        text=lambda slide:' '.join(shape.text for shape in slide.shapes if shape.has_text_frame)
        self.assertFalse(any(shape.name in ('Coverage note','Period coverage') for shape in slide.shapes))
        from pptx.enum.text import PP_ALIGN
        self.assertTrue(all(p.alignment==PP_ALIGN.CENTER for row in table.rows for cell in row.cells for p in cell.text_frame.paragraphs))
        self.assertNotIn(' pp', '\n'.join(cell.text for row in table.rows for cell in row.cells))
        titles=[text(slide) for slide in deck.slides]
        self.assertNotIn('coverage', ' '.join(titles).lower())
        resources=next(i for i,title in enumerate(titles) if 'Appendix: Resources' in title)
        self.assertIn('QUARTER OVERVIEW & QoQ',titles[resources-1])
        self.assertGreater(resources,6)
        self.assertEqual(before,self.snapshot())

    def test_quarterly_comparison_missing_baseline_and_empty_group_are_na(self):
        response=self.client.get('/export_quarterly_pptx',query_string={'quarter':"Q4 FY'26"})
        self.assertEqual(response.status_code,200)
        deck=Presentation(io.BytesIO(response.data))
        slide=next(slide for slide in deck.slides if any(shape.has_text_frame and shape.text=='QUARTER OVERVIEW & QoQ' for shape in slide.shapes))
        table=next(shape.table for shape in slide.shapes if shape.has_table)
        for column in range(1,6):
            self.assertEqual(table.cell(len(table.rows)-1,column).text.splitlines()[1],'N/A')
        self.assertEqual(table.cell(len(table.rows)-1,3).text.splitlines()[0],'N/A')
        text=' '.join(shape.text for shape in slide.shapes if shape.has_text_frame)
        self.assertIn('partial data',text)
        self.assertNotIn('months with data',text)

    def test_quarterly_comparison_gap_uses_explicit_period_and_neutral_zero(self):
        with self.connection() as conn:
            conn.execute("UPDATE calibrations SET cal_year=2025 WHERE cal_month=10")
            conn.execute("UPDATE attendance SET year=2025 WHERE month=10")
        response=self.client.get('/export_quarterly_pptx',query_string={'quarter':"Q1 FY'27"})
        self.assertEqual(response.status_code,200)
        deck=Presentation(io.BytesIO(response.data))
        slide=next(slide for slide in deck.slides if any(shape.has_text_frame and shape.text=='QUARTER OVERVIEW & QoQ' for shape in slide.shapes))
        table=next(shape.table for shape in slide.shapes if shape.has_table)
        self.assertEqual(table.cell(len(table.rows)-1,1).text.splitlines()[1],'0 change')
        text=' '.join(shape.text for shape in slide.shapes if shape.has_text_frame)
        self.assertIn('previous available quarter',text)
        self.assertIn("Q4 FY'25",text)

    def test_quarterly_justifications_omit_pi_and_keep_summary_clear(self):
        from pptx.util import Inches
        with self.connection() as conn:
            for index in range(2,28):
                username=f'test.{index}'
                conn.execute("INSERT INTO engineers(id,formal_name,username,station_id,shift_hours,activation_date) VALUES (?,?,?,?,8,'2026-11-01')",(index,f'Engineer {index}',username,self.station_b))
                conn.execute("INSERT INTO calibrations(cal_by,cal_year,cal_month,cal_day,category,mos) VALUES (?,2026,11,1,'CRD_ETE',0)",(username,))
            conn.execute("UPDATE kpi_configs SET target_value=99 WHERE kpi_key='pi'")
        response=self.client.get('/export_quarterly_pptx',query_string={'quarter':"Q1 FY'27"})
        self.assertEqual(response.status_code,200)
        deck=Presentation(io.BytesIO(response.data))
        self.assertIn('The following slides explain missed TAT targets.',
                      [shape.text for slide in deck.slides for shape in slide.shapes if shape.has_text_frame])
        justification_slides=[]
        for slide in deck.slides:
            text=' '.join(shape.text for shape in slide.shapes if shape.has_text_frame)
            self.assertNotIn('MISSED PRODUCTIVITY INDEX',text)
            self.assertNotIn('JUSTIFICATION FOR MISSED P.I.',text)
            summaries=[shape for shape in slide.shapes if shape.name=='KPI summary']
            if not summaries:
                continue
            justification_slides.append(slide)
            summary=summaries[0]
            for shape in slide.shapes:
                if shape.has_table and shape.shape_id != summary.shape_id:
                    self.assertGreaterEqual(shape.top,summary.top+summary.height+Inches(.25))
                    self.assertLessEqual(shape.top+shape.height,Inches(7.2))
            tables=[shape for shape in slide.shapes if shape.has_table]
            for previous,current in zip(tables,tables[1:]):
                self.assertGreaterEqual(current.top,previous.top+previous.height)
        self.assertGreaterEqual(len(justification_slides),3)
        self.assertTrue(any(shape.has_table and 'Productivity Index' in '\n'.join(cell.text for row in shape.table.rows for cell in row.cells) for slide in deck.slides for shape in slide.shapes))

    def team_timeline(self):
        import re
        response=self.client.get('/team')
        self.assertEqual(response.status_code,200)
        data=json.loads(re.search(r'<script id="teamData" type="application/json">(.*?)</script>',response.get_data(as_text=True),re.S).group(1))
        return data['timeline']

    def test_visual_timeline_preserves_gap_and_exact_recorded_dates(self):
        self.seed_daily()
        self.assertEqual(self.change('depart','2026-10-20').status_code,200)
        self.assertEqual(self.change('rejoin','2026-11-10',station_id=self.station_b,initial_status='training').status_code,200)
        self.assertEqual(self.change('activate','2026-11-25').status_code,200)
        self.assertEqual(self.change('transfer','2026-12',station_id=self.station_a).status_code,200)
        before=self.snapshot()
        person=next(p for p in self.team_timeline()['staff'] if p['id']==1)
        events={(e['action'],e['date']) for e in person['events']}
        self.assertIn(('depart','2026-10-20'),events)
        self.assertIn(('rejoin','2026-11-10'),events)
        self.assertFalse(any(s['start_date']<='2026-11-05'<=s['end_date'] for s in person['segments']))
        training=next(s for s in person['segments'] if s['status']=='training')
        self.assertEqual((training['start_date'],training['end_date']),('2026-11-10','2026-11-24'))
        self.assertEqual(next(e for e in person['events'] if e['action']=='transfer')['precision'],'month')
        self.assertEqual(before,self.snapshot())

    def test_same_date_timeline_events_follow_recorded_order(self):
        self.seed_daily()
        self.assertEqual(self.change('train','2026-11-10').status_code,200)
        self.assertEqual(self.change('activate','2026-11-10').status_code,200)
        person=next(p for p in self.team_timeline()['staff'] if p['id']==1)
        self.assertEqual([e['action'] for e in person['events'] if e['date']=='2026-11-10'],['train','activate'])

    def test_original_timeline_does_not_invent_join_date(self):
        person=self.team_timeline()['staff'][0]
        self.assertTrue(person['history_incomplete'])
        self.assertFalse(any(e['action']=='join' for e in person['events']))
        self.assertEqual(person['segments'][0]['start_date'],'2026-10-01')

    def test_dashboard_training_activity_keeps_assessed_results_separate(self):
        self.seed_daily()
        self.assertEqual(self.change('train','2026-11-10').status_code,200)
        self.assertEqual(self.change('activate','2026-11-25').status_code,200)
        before=self.snapshot()
        context=self.context()
        self.assertEqual(context['summary'][0]['total_units'],4)
        self.assertEqual(context['dept_total_units'],4)
        self.assertEqual(context['station_metrics']['PNA']['headcount'],1)
        trainee=context['training_staff'][0]
        self.assertEqual(trainee['units'],3)
        self.assertEqual(trainee['intervals'],[('2026-11-10','2026-11-24')])
        self.assertEqual(trainee['active_from'],['2026-11-25'])
        self.assertFalse(trainee['new_hire'])
        self.assertEqual(before,self.snapshot())

    def test_training_only_dashboard_shows_staff_without_assessed_kpis(self):
        self.seed_daily()
        self.assertEqual(self.change('train','2026-11-01').status_code,200)
        context=self.context()
        self.assertTrue(context['empty'])
        self.assertEqual(context['dept_total_units'],0)
        self.assertEqual(context['training_staff'][0]['units'],7)
        html=self.client.get('/?period=2026-11').get_data(as_text=True)
        self.assertIn('Under training',html)
        self.assertIn('Not assessed during training',html)
        with self.connection() as conn:
            conn.execute("INSERT OR REPLACE INTO system_settings(setting_key,setting_val) VALUES ('show_working_hours','0')")
        hidden=self.client.get('/?period=2026-11').get_data(as_text=True)
        self.assertIn('Recorded hours',hidden)
        self.assertIn('>Hidden</span>',hidden)
        self.assertNotIn('70.0 hrs',hidden)
        self.assertEqual(self.context()['training_staff'][0]['hours'],70.0)


    def test_new_hire_badge_and_raw_activity_before_join_is_excluded(self):
        before=self.context()['dept_total_units']
        payload={'action':'hire','effective_date':'2026-11-10','formal_name':'New Engineer','username':'new.ae','role':'AE','station_id':self.station_b,'shift_hours':8,'token':self.token(),'commit':True}
        self.assertEqual(self.client.post('/team/change',json=payload).status_code,200)
        with self.connection() as conn:
            for day in (5,10,15):
                conn.execute("INSERT INTO calibrations(cal_by,cal_year,cal_month,cal_day,category,mos) VALUES ('new.ae',2026,11,?,'CRD_ETE',0)",(day,))
        context=self.context()
        self.assertEqual(context['dept_total_units'],before)
        self.assertEqual(context['training_staff'][0]['units'],2)
        self.assertTrue(context['training_staff'][0]['new_hire'])
        self.assertIn('New hire',self.client.get('/?period=2026-11').get_data(as_text=True))

    def test_current_training_month_available_before_import_without_changing_default(self):
        from datetime import date
        today=date.today()
        payload={'action':'hire','effective_date':today.isoformat(),'formal_name':'Current Trainee','username':'current.ae','role':'AE','station_id':self.station_b,'shift_hours':8,'token':self.token(),'commit':True}
        self.assertEqual(self.client.post('/team/change',json=payload).status_code,200)
        period=today.strftime('%Y-%m')
        with self.web.app.test_request_context('/'):
            with patch.object(self.web,'render_template',side_effect=lambda _,**ctx:ctx):
                context=self.web.dashboard()
        self.assertEqual(context['selected_period'],'2026-11')
        self.assertIn(period,[p['val'] for p in context['available_periods']])
        if period not in ('2026-10','2026-11'):
            health=self.client.get('/data-health?period='+period).text
            self.assertIn('Awaiting import',health)
            self.assertNotIn('Missing Attendance Record:',health)
        trainee=next(p for p in self.context(period)['training_staff'] if p['name']=='Current Trainee')
        self.assertEqual(trainee['units'],0)
        self.assertTrue(trainee['new_hire'])

    def test_training_without_join_date_is_visible_without_inferred_activity(self):
        from datetime import date
        with self.connection() as conn:
            conn.execute('UPDATE engineers SET joined_date=NULL,activation_date=NULL WHERE id=1')
        context=self.context(date.today().strftime('%Y-%m'))
        trainee=context['training_staff'][0]
        self.assertTrue(trainee['unknown_dates'])
        self.assertIsNone(trainee['units'])
        self.assertEqual(trainee['intervals'],[])
        html=self.client.get('/?period='+date.today().strftime('%Y-%m')).get_data(as_text=True)
        self.assertIn('Joining date not recorded',html)
        self.assertIn('Date review needed',html)
        self.assertEqual(self.context('2026-11')['training_staff'],[])

    def test_full_gap_month_is_not_assessed_even_when_raw_records_exist(self):
        self.seed_daily()
        self.assertEqual(self.change('depart','2026-10-20').status_code,200)
        self.assertEqual(self.change('rejoin','2026-12-10',station_id=self.station_b,initial_status='active').status_code,200)
        self.assertEqual(self.context()['summary'],[])
        with self.connection() as conn:
            self.assertFalse(life.assessed_in_month(conn,1,2026,11))

    def test_invalid_sequences_and_dates_rollback(self):
        for action,when,extra in [('rejoin','2026-11-10',{'station_id':self.station_b}),('activate','2026-11-10',{}),('depart','2026-02-30',{}),('train','2026-09-01',{})]:
            result=self.change(action,when,**extra)
            self.assertEqual(result.status_code,400,result.data)
        with self.connection() as conn:
            self.assertFalse(life.managed(conn,1))
        self.assertEqual(self.change('depart','2026-11-10').status_code,200)
        self.assertEqual(self.change('rejoin','2026-11-10',station_id=self.station_b).status_code,400)

    def test_new_hire_training_default_and_unique_identity(self):
        payload={'action':'hire','effective_date':'2026-11-10','formal_name':'New Engineer','username':'new.ae','role':'AE','station_id':self.station_b,'shift_hours':8,'token':self.token(),'commit':True}
        response=self.client.post('/team/change',json=payload)
        self.assertEqual(response.status_code,200,response.data)
        eid=response.json['engineer_id']
        with self.connection() as conn:
            self.assertEqual(life.state_at(conn,eid,'2026-11-10'),'training')
            self.assertEqual(conn.execute('SELECT track_performance FROM engineers WHERE id=?',(eid,)).fetchone()[0],1)
        self.assertEqual(self.client.post('/team/change',json=payload).status_code,400)

    def test_quality_review_required_not_prorated_and_invalidated_after_source_edit(self):
        self.seed_daily()
        with self.connection() as conn:
            conn.execute('INSERT INTO quality_logs(engineer_id,year,month,mistakes) VALUES (1,2026,11,3)')
        result=self.change('train','2026-11-10',commit=False)
        self.assertEqual(len(result.json['quality_reviews']),1)
        self.assertEqual(self.change('train','2026-11-10').status_code,400)
        reviews={'1-2026-11':{'count':1,'note':'Checked against dated quality evidence'}}
        self.assertEqual(self.change('train','2026-11-10',quality_reviews=reviews).status_code,200)
        self.assertEqual(self.context()['summary'][0]['mistakes'],1)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT mistakes FROM quality_logs WHERE year=2026 AND month=11').fetchone()[0],3)
            conn.execute('UPDATE quality_logs SET mistakes=4 WHERE year=2026 AND month=11')
        self.assertEqual(self.client.get('/?period=2026-11').status_code,409)
        self.assertEqual(self.change('review_quality',quality_reviews=reviews).status_code,200)
        self.assertEqual(self.client.get('/?period=2026-11').status_code,200)

    def test_exact_dated_rejections_resolve_quality_without_override(self):
        self.seed_daily()
        with self.connection() as conn:
            for day in (1,20):
                conn.execute("INSERT INTO rejection_logs(cal_by,reject_date,reject_month,reject_year) VALUES ('test.ae',?,11,2026)",(f'2026-11-{day:02d}',))
            conn.execute('INSERT INTO quality_logs(engineer_id,year,month,mistakes) VALUES (1,2026,11,2)')
        self.assertEqual(self.change('train','2026-11-10').status_code,200)
        self.assertEqual(self.context()['summary'][0]['mistakes'],1)

    def test_correction_retains_audit_and_restores_results(self):
        self.seed_daily()
        self.assertEqual(self.change('train','2026-11-10').status_code,200)
        with self.connection() as conn:
            event=conn.execute("SELECT id FROM staff_lifecycle_events WHERE action='train'").fetchone()[0]
        self.assertEqual(self.change('void',event_id=event).status_code,400)
        self.assertEqual(self.change('void',event_id=event,note='Wrong training date').status_code,200)
        self.assertEqual(self.context()['summary'][0]['total_units'],7)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT void_reason FROM staff_lifecycle_events WHERE id=?',(event,)).fetchone()[0],'Wrong training date')

    def test_transfer_month_and_future_station_do_not_change_current_profile(self):
        self.seed_daily()
        result=self.change('transfer','2027-02',station_id=self.station_a)
        self.assertEqual(result.status_code,200,result.data)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT station_id FROM engineers WHERE id=1').fetchone()[0],self.station_b)
            conn.row_factory=sqlite3.Row
            self.assertEqual(self.web.resolve_engineer_station(conn,1,self.station_b,2027,2)[0],self.station_a)
        self.assertEqual(self.change('transfer','2027-02',station_id=self.station_b).status_code,400)

    def test_raw_unit_export_discloses_training_and_gap_records(self):
        self.seed_daily()
        self.assertEqual(self.change('depart','2026-10-20').status_code,200)
        self.assertEqual(self.change('rejoin','2026-11-10',station_id=self.station_b,initial_status='training').status_code,200)
        self.assertEqual(self.change('activate','2026-11-25').status_code,200)
        response=self.client.get('/export_engineer_calibrations/1')
        book=openpyxl.load_workbook(io.BytesIO(response.data),data_only=True)
        rows=list(book.active.values);idx=rows[0].index('Lifecycle status')
        states={row[idx] for row in rows[1:]}
        self.assertTrue({'KPI active','Under training','Outside service'}<=states)
        self.assertEqual(len(rows)-1,11)

    def test_legacy_reactivate_does_not_erase_departure(self):
        with self.connection() as conn:
            conn.execute("UPDATE engineers SET resigned_date='2026-02-20' WHERE id=1")
        self.assertEqual(self.client.post('/team/reactivate/1').status_code,302)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT resigned_date FROM engineers WHERE id=1').fetchone()[0],'2026-02-20')

    def test_original_station_assignment_can_be_reviewed_corrected_and_replaced(self):
        from team_workspace import workspace_data
        with self.connection() as conn:
            assignment=conn.execute('SELECT id FROM engineer_station_history WHERE engineer_id=1 AND effective_month=11').fetchone()[0]
            conn.row_factory=sqlite3.Row
            person=workspace_data(conn)['people'][0]
            self.assertIn(-assignment,[e['id'] for e in person['events']])
        result=self.change('void',event_id=-assignment,note='Wrong original station month',commit=False)
        self.assertEqual(result.status_code,200,result.data)
        with self.connection() as conn:
            self.assertIsNotNone(conn.execute('SELECT 1 FROM engineer_station_history WHERE id=?',(assignment,)).fetchone())
        self.assertEqual(self.change('void',event_id=-assignment,note='Wrong original station month').status_code,200)
        self.assertEqual(self.change('transfer','2026-11',station_id=self.station_a).status_code,200)
        with self.connection() as conn:
            recorded=conn.execute("SELECT details FROM staff_lifecycle_events WHERE action='assignment_corrected'").fetchone()[0]
            self.assertEqual(json.loads(recorded)['original_assignment']['station_id'],self.station_b)
            self.assertEqual(conn.execute('SELECT station_id FROM engineer_station_history WHERE engineer_id=1 AND effective_month=11').fetchone()[0],self.station_a)

    def test_initial_month_station_correction_does_not_reinsert_conflicting_baseline(self):
        self.assertEqual(self.change('void',event_id=-1,note='Correct initial station').status_code,200)
        result=self.change('transfer','2026-10',station_id=self.station_b)
        self.assertEqual(result.status_code,200,result.data)

    def test_undated_quality_review_rejects_fractional_mistakes(self):
        self.seed_daily()
        with self.connection() as conn:
            conn.execute('INSERT INTO quality_logs(engineer_id,year,month,mistakes) VALUES (1,2026,11,3)')
        result=self.change('train','2026-11-10',quality_reviews={'1-2026-11':{'count':1.9,'note':'Invalid fractional count'}})
        self.assertEqual(result.status_code,400)


if __name__ == '__main__':
    unittest.main()
