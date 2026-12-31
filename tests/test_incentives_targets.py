import io
import sqlite3
import unittest
from contextlib import closing
from unittest.mock import patch
import openpyxl
import test_regressions
from incentives import awards
from pi_targets import record_change, version, station_target, individual_target
import staff_lifecycle as life


class IncentiveTargetTests(unittest.TestCase):
    connection=test_regressions.RegressionTests.connection
    snapshot=test_regressions.RegressionTests.snapshot

    @classmethod
    def setUpClass(cls): test_regressions.RegressionTests.setUpClass.__func__(cls)
    @classmethod
    def tearDownClass(cls): test_regressions.RegressionTests.tearDownClass.__func__(cls)

    def setUp(self):
        test_regressions.RegressionTests.setUp(self)
        with self.connection() as conn:
            conn.execute("INSERT OR IGNORE INTO staff_roles VALUES (1,'AE')")

    def change(self,kind,eid,period,value):
        with closing(self.web.get_db()) as conn:
            with conn:
                record_change(conn,kind,eid,period,value,'Reviewed target change','test.owner',version(conn,kind,eid))

    def context(self,period='2026-11'):
        with self.web.app.test_request_context('/?period='+period):
            return self.web.monthly_dashboard_context(period)

    def rows(self,period='2026-11'):
        with patch.object(self.web,'render_template',side_effect=lambda _,**ctx:ctx):
            # Blueprint functions import render_template from their own module.
            with patch('incentives.render_template',side_effect=lambda _,**ctx:ctx):
                with self.web.app.test_request_context('/incentives?period='+period):
                    return self.web.app.view_functions['incentive_report']()['rows']

    def test_calendar_year_and_range_sum_monthly_results_after_transfer(self):
        monthly=[self.rows(period)[0] for period in ('2026-10','2026-11')]
        response=self.client.get('/incentives?year=2026')
        self.assertEqual(response.status_code,200)
        self.assertIn('2 of 12 months with data',response.text)
        self.assertIn('months-1',response.text)
        book=openpyxl.load_workbook(io.BytesIO(self.client.get('/export_incentives?year=2026').data))
        overview=book['AE summary']
        self.assertEqual(overview['M2'].value,sum(row['total'] for row in monthly))
        self.assertEqual(overview['E2'].value,sum(row['output'] for row in monthly))
        for i,row in enumerate(monthly,2):
            values=[book['Monthly results'].cell(i,col).value for col in (3,5,6,7,8,9,10,14)]
            self.assertEqual(values,[row[k] for k in ('station','output','mistakes','quality','tat','pi','target','total')])
        scoped=openpyxl.load_workbook(io.BytesIO(self.client.get('/export_incentives?start=2026-10&end=2026-11&station=PNA').data))
        self.assertEqual(scoped.active['C2'].value,1)
        self.assertEqual(scoped.active['M2'].value,monthly[-1]['total'])
        self.assertEqual(scoped['Monthly results']['A2'].value,'2026-11')

    def test_fiscal_year_boundary_and_previous_period(self):
        for fy, period in ((2026, '2026-10'), (2027, '2026-11')):
            response=self.client.get(f'/export_incentives?fy={fy}')
            book=openpyxl.load_workbook(io.BytesIO(response.data))
            self.assertEqual(book['Monthly results']['A2'].value,period)
            self.assertEqual(book['AE summary']['M2'].value,self.rows(period)[0]['total'])
        page=self.client.get('/incentives?fy=2027&compare=1')
        self.assertIn('Previous 2025-11',page.text)
        self.assertIn('Incomplete coverage',page.text)
        self.assertEqual(self.client.get('/incentives?fy=bad').status_code,400)

    def test_long_heatmap_displays_every_month_once_in_full_width_sections(self):
        page=self.client.get('/incentives?start=2025-11&end=2027-01').text
        self.assertEqual(page.count('class="table mb-0 award-map"'),2)
        self.assertIn('Nov 2025 – Oct 2026',page)
        self.assertIn('Nov 2026 – Jan 2027',page)
        self.assertEqual(page.count('Full range total'),2)
        for month in ('2026-10','2026-11'):
            self.assertEqual(page.count(f'data-open-award="1-{month}"'),1)
        self.assertEqual(self.client.get('/incentives?year=2026').text.count('class="table mb-0 award-map"'),1)

    def test_confirmed_and_pending_components_have_both_annual_filters(self):
        with patch('incentives.awards',return_value=awards(None,95,3,2)):
            page=self.client.get('/incentives?year=2026').text
            self.assertIn('data-amount="100" data-filter="paid review"',page)
            book=openpyxl.load_workbook(io.BytesIO(self.client.get('/export_incentives?year=2026&ae=1').data))
            self.assertEqual(book['AE summary']['M2'].value,100)

    def test_heatmap_and_filtered_workbook_include_only_selected_staff(self):
        with self.connection() as c:
            c.execute("INSERT INTO engineers (id,formal_name,username,station_id,activation_date) VALUES (2,'Next Engineer','next.ae',?,'2026-10-01')",(self.station_a,))
            c.execute("INSERT INTO staff_roles VALUES (2,'AE')")
        self.assertIn('data-open-award="1-2026-10"',self.client.get('/incentives?year=2026').text)
        self.assertEqual(self.client.get('/export_incentives?year=2026&ae=wrong').status_code,400)
        book=openpyxl.load_workbook(io.BytesIO(self.client.get('/export_incentives?year=2026&ae=1').data))
        summary=list(book['AE summary'].values)
        rows=list(book['Monthly results'].values)
        self.assertEqual(len(summary),3)
        self.assertEqual({r[1] for r in rows[1:-1]},{'Test Engineer'})
        self.assertEqual(summary[-1][12],sum(r[13] for r in rows[1:-1]))

    def test_invalid_and_empty_ranges_do_not_use_another_month(self):
        for query in ('year=0000','start=2026-12&end=2026-03','start=2026-11','scope=invalid'):
            self.assertEqual(self.client.get('/incentives?'+query).status_code,400)
        self.assertIn('0 of 12 months with data',self.client.get('/incentives?year=2019').text)

    def test_award_boundaries_and_independent_components(self):
        self.assertEqual(awards(98,90,1.4,1.4)['total'],150)
        self.assertEqual(awards(97.9,100,1.4,1.4)['total'],50)
        self.assertEqual(awards(100,89,1.3,1.4)['total'],0)
        self.assertEqual(awards(100,90,1.3,1.4)['total'],100)

    def test_missing_and_no_activity_are_not_automatic_passes(self):
        result=awards(None,100,2,1)
        self.assertTrue(result['pending']);self.assertIsNone(result['qt_award']);self.assertEqual(result['total'],50)
        result=awards(None,None,0,1,no_activity=True)
        self.assertFalse(result['pending']);self.assertEqual(result['total'],0)
        self.assertEqual(awards(None,None,None,None,mech=True)['total'],150)
        self.assertEqual(awards(100,100,5,1,attended=False,mech=True)['total'],0)

    def test_future_target_retains_baseline_and_individual_override_priority(self):
        before=self.context()['summary'][0]['target_pi']
        self.change('station',self.station_b,'2026-12',7)
        self.assertEqual(self.context()['summary'][0]['target_pi'],before)
        with closing(self.web.get_db()) as conn:
            self.assertEqual(station_target(conn,self.station_b,2026,12,999),7)
            self.assertEqual(station_target(conn,self.station_b,2026,11,999),before)
        self.change('engineer',1,'2026-11',1.1)
        self.assertEqual(self.context()['summary'][0]['target_pi'],1.1)
        self.change('engineer',1,'2026-12','')
        with closing(self.web.get_db()) as conn:
            self.assertEqual(individual_target(conn,1,2026,12,7,42),7)

    def test_station_transfers_use_reporting_month_targets(self):
        self.change('station',self.station_a,'2026-10',0.5)
        self.change('station',self.station_b,'2026-11',4)
        self.assertEqual(self.context('2026-10')['summary'][0]['target_pi'],0.5)
        self.assertEqual(self.context('2026-11')['summary'][0]['target_pi'],4)
        row=self.rows()[0]
        self.assertEqual(row['target'],4);self.assertEqual(row['pi_award'],0)

    def test_retroactive_correction_retains_events_and_source_records(self):
        before=self.snapshot()
        self.change('station',self.station_b,'2026-11',4)
        self.change('station',self.station_b,'2026-11',1)
        self.assertEqual(self.rows()[0]['pi_award'],50)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM pi_target_events').fetchone()[0],2)
        self.assertEqual(before,self.snapshot())

    def test_target_preview_is_not_saved_and_stale_confirmation_is_rejected(self):
        with closing(self.web.get_db()) as conn: token=version(conn,'station',self.station_b)
        data=dict(period='2026-11',value='1',note='Reviewed',version=token,action='preview')
        route=f'/team/targets/station/{self.station_b}'
        self.assertIn(b'Confirm target change',self.client.post(route,data=data).data)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM pi_target_events').fetchone()[0],0)
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM pi_target_baselines').fetchone()[0],0)
        self.change('station',self.station_b,'2026-12',5)
        data['action']='confirm'
        self.assertIn(b'changed in another tab',self.client.post(route,data=data).data)

    def test_target_validation_and_authenticated_actor(self):
        with closing(self.web.get_db()) as conn: token=version(conn,'station',self.station_b)
        route=f'/team/targets/station/{self.station_b}'
        for value in ('nan','inf','-1','0','10001'):
            result=self.client.post(route,data=dict(period='2026-11',value=value,note='Review',version=token,action='confirm'))
            self.assertIn(b'Target must',result.data)
        result=self.client.post(route,data=dict(period='2026-11',value='1',note='Review',version=token,action='confirm',actor='forged'))
        self.assertEqual(result.status_code,302)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT actor FROM pi_target_events').fetchone()[0],'test.owner')

    def test_mech_fixed_award_with_training_attendance_and_none_without_attendance(self):
        with self.connection() as conn:
            station=conn.execute("INSERT INTO stations(name,target_pi,is_active) VALUES ('MECH LAB',24,0)").lastrowid
            conn.execute('UPDATE engineers SET station_id=?,activation_date=? WHERE id=1',(station,'2026-12-01'))
            conn.execute('UPDATE engineer_station_history SET station_id=? WHERE engineer_id=1 AND effective_month=11',(station,))
        row=self.rows()[0]
        self.assertEqual(row['fixed_award'],150);self.assertFalse(row['pending'])
        with self.connection() as conn: conn.execute('DELETE FROM attendance WHERE year=2026 AND month=11')
        self.assertEqual(self.rows()[0]['total'],0)

    def test_standard_training_only_and_zero_hours_do_not_qualify(self):
        with self.connection() as conn:
            conn.execute("UPDATE engineers SET activation_date='2026-12-01' WHERE id=1")
        row=self.rows()[0]
        self.assertEqual(row['total'],0);self.assertIn('training',row['reason'])
        with self.connection() as conn:
            conn.execute("UPDATE engineers SET activation_date='2026-10-01' WHERE id=1")
            conn.execute('UPDATE attendance SET actual_hours=0 WHERE month=11')
        self.assertEqual(self.rows()[0]['total'],0)

    def test_partial_month_uses_assessed_data_and_full_fixed_awards(self):
        with self.connection() as conn:
            conn.execute("UPDATE engineers SET joined_date='2026-11-01',activation_date='2026-11-10' WHERE id=1")
            conn.row_factory=sqlite3.Row
            life.begin_management(conn,1);life.rebuild(conn,1)
            conn.execute("INSERT INTO attendance(formal_name,day,month,year,raw_status,actual_hours,capped_hours) VALUES ('Test Engineer',10,11,2026,'8',8,8)")
            conn.execute("INSERT INTO calibrations(cal_by,cal_day,cal_month,cal_year,cal_date,category,mos) VALUES ('test.ae',10,11,2026,'2026-11-10','CRD_ETE',1)")
        self.change('station',self.station_b,'2026-11',0.5)
        row=self.rows()[0]
        self.assertEqual(row['output'],1);self.assertEqual(row['total'],150)

    def test_excel_matches_report_and_historical_target(self):
        self.change('engineer',1,'2026-11',4)
        report=self.rows()[0]
        response=self.client.get('/export_incentives?period=2026-11')
        self.assertEqual(response.status_code,200)
        ws=openpyxl.load_workbook(io.BytesIO(response.data))['Performance incentives']
        self.assertEqual(ws.cell(2,10).value,4)
        self.assertEqual(ws.cell(2,14).value,report['total'])
        monthly=self.client.get('/export_excel?period=2026-11')
        ws=openpyxl.load_workbook(io.BytesIO(monthly.data))['P.I. & Quality Summary']
        self.assertEqual(ws.cell(2,9).value,4)

    def test_station_and_engineer_history_use_dated_targets(self):
        self.change('station',self.station_b,'2026-11',4)
        self.assertIn(b'4.0',self.client.get('/history?mode=engineer&target=1').data)
        self.assertEqual(self.client.get('/history?mode=station&target=PNA').status_code,200)
        self.assertEqual(self.client.get('/incentives?period=2026-13').status_code,400)

    def test_incentive_and_excel_order_follow_dashboard_station_sequence(self):
        with self.connection() as conn:
            conn.execute("INSERT INTO engineers(id,formal_name,username,station_id,shift_hours,activation_date) VALUES (2,'Alpha Engineer','alpha.ae',?,8,'2026-10-01')",(self.station_a,))
            conn.execute("INSERT INTO staff_roles VALUES (2,'AE')")
            conn.execute("INSERT INTO attendance(formal_name,day,month,year,raw_status,actual_hours,capped_hours) VALUES ('Alpha Engineer',1,11,2026,'8',8,8)")
            conn.execute('UPDATE stations SET sort_order=1 WHERE id=?',(self.station_b,))
            conn.execute('UPDATE stations SET sort_order=99 WHERE id=?',(self.station_a,))
        expected=[r['formal_name'] for r in self.context()['summary']]
        self.assertEqual(expected,['Test Engineer','Alpha Engineer'])
        self.assertEqual([r['formal_name'] for r in self.rows()],expected)
        response=self.client.get('/export_incentives?period=2026-11')
        ws=openpyxl.load_workbook(io.BytesIO(response.data)).active
        self.assertEqual([ws.cell(i,2).value for i in (2,3)],expected)

    def test_output_and_mistakes_match_assessed_report_and_excel(self):
        row=self.rows('2026-10')[0]
        self.assertEqual((row['output'],row['mistakes']),(4,1))
        response=self.client.get('/export_incentives?period=2026-10')
        ws=openpyxl.load_workbook(io.BytesIO(response.data)).active
        self.assertEqual((ws.cell(2,5).value,ws.cell(2,6).value),(4,1))
        html=self.client.get('/incentives?period=2026-10').data
        self.assertIn(b'<th>Output</th><th>Mistakes</th>',html)

    def test_departed_staff_placeholders_do_not_extend_monthly_service(self):
        with self.connection() as conn:
            conn.execute("UPDATE engineers SET resigned_date='2026-10-31' WHERE id=1")
            conn.execute("UPDATE attendance SET raw_status='RES',actual_hours=0,capped_hours=0 WHERE month=11")
            conn.execute("INSERT INTO attendance(formal_name,day,month,year,raw_status,actual_hours,capped_hours) VALUES ('Test Engineer',30,11,2026,'NW',0,0)")
        before=self.snapshot()
        self.assertEqual(self.rows('2026-11'),[])
        self.assertEqual(len(self.rows('2026-10')),1)
        self.assertEqual(before,self.snapshot())

    def test_employment_gap_is_omitted_but_rejoining_month_is_retained(self):
        with self.connection() as conn:
            conn.execute("UPDATE engineers SET joined_date='2026-10-01',resigned_date='2026-10-31' WHERE id=1")
            conn.row_factory=sqlite3.Row
            life.begin_management(conn,1)
            life.add_event(conn,1,'rejoin','2026-12-10',{'status':'active'},'Rejoining')
            life.rebuild(conn,1)
        self.assertEqual(self.rows('2026-11'),[])
        self.assertEqual(len(self.rows('2026-12')),1)

    def test_mech_counts_are_recorded_totals_without_changing_fixed_award(self):
        with self.connection() as conn:
            station=conn.execute("INSERT INTO stations(name,target_pi,is_active) VALUES ('MECH LAB',24,0)").lastrowid
            conn.execute('UPDATE engineers SET station_id=? WHERE id=1',(station,))
            conn.execute('UPDATE engineer_station_history SET station_id=? WHERE engineer_id=1',(station,))
        row=self.rows('2026-10')[0]
        self.assertEqual((row['output'],row['mistakes'],row['total']),(4,1,150))


if __name__=='__main__': unittest.main()
