import io
import json
import sqlite3
import time
import unittest
from contextlib import closing
from unittest.mock import patch
import openpyxl
import pandas as pd
from pptx import Presentation
import test_regressions
from tat_adjustments import snapshot
from tat_exceptions import with_tat_status, STATION, DEFAULT_MODELS, save_rule
import staff_lifecycle as life


class TatAdjustmentTests(unittest.TestCase):
    connection=test_regressions.RegressionTests.connection
    snapshot_inputs=test_regressions.RegressionTests.snapshot

    @classmethod
    def setUpClass(cls): test_regressions.RegressionTests.setUpClass.__func__(cls)
    @classmethod
    def tearDownClass(cls): test_regressions.RegressionTests.tearDownClass.__func__(cls)

    def setUp(self):
        test_regressions.RegressionTests.setUp(self)
        with self.connection() as conn:
            conn.execute("INSERT OR IGNORE INTO staff_roles VALUES (1,'AE')")
            conn.execute("UPDATE calibrations SET model_id='TEST_A',sender_dept='KRS'")
            conn.execute("INSERT INTO model_groups(model_id,group_name) VALUES ('TEST_A','CSG')")
            self.late=conn.execute('SELECT id FROM calibrations WHERE cal_month=11 AND mos=0').fetchone()[0]

    def state(self,period='2026-11'):
        with closing(self.web.get_reporting_db()) as conn:
            return snapshot(conn,1,period,self.web.TAT_CATEGORIES)

    def preview(self,value=1,**extra):
        state=self.state()
        data=dict(eid=1,period='2026-11',version=state['version'],changes=[dict(id=self.late,value=value)],justification='Reviewed customer delay; ticket TEST-123')
        data.update(extra)
        return self.client.post('/api/tat-adjustments/preview',json=data)

    def apply(self,preview=None):
        preview=preview or self.preview()
        self.assertEqual(preview.status_code,200,preview.data)
        return self.client.post('/api/tat-adjustments/apply',json={'token':preview.json['token']})

    def context(self,endpoint='dashboard',**query):
        with self.web.app.test_request_context('/',query_string=query):
            with patch.object(self.web,'render_template',side_effect=lambda _,**ctx:ctx):
                return getattr(self.web,endpoint)()

    def incentive(self):
        with self.web.app.test_request_context('/incentives?period=2026-11'):
            with patch('incentives.render_template',side_effect=lambda _,**ctx:ctx):
                return self.web.app.view_functions['incentive_report']()['rows'][0]

    def test_preview_then_apply_recalculates_only_tat_and_incentive_component(self):
        before=self.snapshot_inputs()
        old=self.context(period='2026-11')['summary'][0]
        self.assertEqual(self.incentive()['total'],50)
        preview=self.preview(desired={'ETE':4,'NEW':0,'PSC_EXT':0,'PSC_INT':0})
        self.assertEqual(preview.status_code,200,preview.data)
        self.assertEqual(preview.json['before']['tat'],75)
        self.assertEqual(preview.json['after']['tat'],100)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM tat_adjustment_batches').fetchone()[0],0)
        self.assertEqual(self.apply(preview).status_code,200)
        after=self.context(period='2026-11')['summary'][0]
        self.assertEqual(after['overall_tat_val'],100)
        for key in ('total_units','pi','quality_pct','effective_days','total_hours','mistakes','target_pi'):
            self.assertEqual(old[key],after[key],key)
        self.assertEqual(self.incentive()['total'],150)
        self.assertEqual(before,self.snapshot_inputs())

    def test_justification_and_exact_scoped_units_required(self):
        self.assertEqual(self.preview(justification=' ').status_code,400)
        self.assertEqual(self.preview(changes=[]).status_code,400)
        self.assertEqual(self.preview(changes=[dict(id=-1,value=1)]).status_code,400)
        self.assertEqual(self.preview(changes=[dict(id=self.late,value=2)]).status_code,400)
        self.assertEqual(self.preview(changes=[dict(id=self.late,value=1)]*2).status_code,400)
        with self.connection() as conn: october=conn.execute('SELECT id FROM calibrations WHERE cal_month=10 LIMIT 1').fetchone()[0]
        self.assertEqual(self.preview(changes=[dict(id=october,value=1)]).status_code,400)
        self.assertEqual(self.preview(desired={'ETE':3}).status_code,400)
        self.assertEqual(self.client.post('/api/tat-adjustments/preview',json=[1]).status_code,400)

    def test_confirmation_token_cannot_be_forged_replayed_or_used_by_another_account(self):
        preview=self.preview(actor='forged')
        self.assertEqual(self.client.post('/api/tat-adjustments/apply',json={'token':preview.json['token']+'x'}).status_code,400)
        from access_control import new_session
        with self.connection() as conn:
            manager=conn.execute("INSERT INTO access_users(username,role,password_hash,created_at) VALUES ('test.manager','manager',?,0)",(type(self).owner_test_hash,)).lastrowid
            sid=new_session(conn,manager)
        other=self.web.app.test_client()
        with other.session_transaction() as session:
            session['access_sid']=sid;session['_access_csrf']='synthetic-csrf'
        self.assertEqual(other.post('/api/tat-adjustments/apply',json={'token':preview.json['token']},headers={'X-CSRF-Token':'synthetic-csrf'}).status_code,400)
        self.assertEqual(self.apply(preview).status_code,200)
        self.assertEqual(self.apply(preview).status_code,400)
        with self.connection() as conn:
            row=conn.execute('SELECT actor,justification FROM tat_adjustment_batches').fetchone()
            self.assertEqual(row,('test.owner','Reviewed customer delay; ticket TEST-123'))
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM tat_adjustment_units').fetchone()[0],1)

    def test_preview_expires_and_failed_insert_rolls_back_the_whole_batch(self):
        preview=self.preview()
        with patch('itsdangerous.timed.TimestampSigner.get_timestamp',return_value=int(time.time())+901):
            self.assertEqual(self.apply(preview).status_code,400)
        with self.connection() as conn:
            conn.execute("CREATE TRIGGER reject_test_adjustment BEFORE INSERT ON tat_adjustment_units BEGIN SELECT RAISE(ABORT,'Synthetic insert failure'); END")
        with self.assertRaises(sqlite3.IntegrityError): self.apply(preview)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM tat_adjustment_batches').fetchone()[0],0)
            self.assertEqual(conn.execute('SELECT mos FROM calibrations WHERE id=?',(self.late,)).fetchone()[0],0)

    def test_training_units_are_not_available_for_an_active_period_adjustment(self):
        with self.connection() as conn:
            conn.execute("UPDATE engineers SET joined_date='2026-11-01',activation_date='2026-11-10' WHERE id=1")
            conn.row_factory=sqlite3.Row
            life.begin_management(conn,1);life.rebuild(conn,1)
            uid=conn.execute("INSERT INTO calibrations(cal_by,cal_year,cal_month,cal_day,category,mos,model_id) VALUES ('test.ae',2026,11,10,'CRD_ETE',0,'TEST_A')").lastrowid
        self.assertEqual([u['id'] for u in self.state()['units']],[uid])
        self.assertEqual(self.preview().status_code,400)
        self.assertEqual(self.apply(self.preview(changes=[dict(id=uid,value=1)])).status_code,200)

    def test_stale_import_or_rule_change_rejects_confirmation(self):
        preview=self.preview()
        with self.connection() as conn: conn.execute('UPDATE calibrations SET serial_no=? WHERE id=?',('Changed import',self.late))
        self.assertEqual(self.apply(preview).status_code,400)
        preview=self.preview()
        with self.connection() as conn: save_rule(conn,False,'\n'.join(DEFAULT_MODELS))
        self.assertEqual(self.apply(preview).status_code,400)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM tat_adjustment_batches').fetchone()[0],0)

    def test_clear_is_audited_and_original_mos_remains_unchanged(self):
        self.assertEqual(self.apply().status_code,200)
        reversal=self.preview(value=None,justification='Reversed after reviewing supporting evidence',desired={'ETE':3})
        self.assertEqual(self.apply(reversal).status_code,200)
        self.assertEqual(self.state()['actual']['tat'],75)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT mos FROM calibrations WHERE id=?',(self.late,)).fetchone()[0],0)
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM tat_adjustment_batches').fetchone()[0],2)
            self.assertIsNone(conn.execute('SELECT new_mos FROM tat_adjustment_units ORDER BY id DESC LIMIT 1').fetchone()[0])
        html=self.client.get('/history/tat-review/1?period=2026-11').data
        self.assertIn(b'Reversed after reviewing supporting evidence',html)
        self.assertIn(b'Superseded',html)

    def test_adjustment_does_not_follow_changed_or_replaced_source(self):
        self.apply()
        with self.connection() as conn:
            conn.execute("UPDATE calibrations SET serial_no='Replacement source' WHERE id=?",(self.late,))
        state=self.state()
        row=next(u for u in state['units'] if u['id']==self.late)
        self.assertTrue(row['stale']);self.assertEqual(row['effective_mos'],0)
        self.assertEqual(state['actual']['tat'],75)
        self.assertIn(b'Source changed or removed',self.client.get('/history/tat-review/1?period=2026-11').data)
        with self.connection() as conn:
            conn.execute('DELETE FROM calibrations WHERE id=?',(self.late,))
            conn.execute("INSERT INTO calibrations(cal_by,cal_year,cal_month,cal_day,category,mos,model_id) VALUES ('test.ae',2026,11,1,'CRD_ETE',0,'TEST_A')")
        self.assertEqual(self.state()['actual']['tat'],75)

    def test_mxg_rule_keeps_all_four_models_met_and_protects_against_late_adjustment(self):
        with self.connection() as conn:
            sid=conn.execute('SELECT id FROM stations WHERE name=?',(STATION,)).fetchone()[0]
            conn.execute('UPDATE engineer_station_history SET station_id=? WHERE engineer_id=1 AND effective_month=11',(sid,))
            ids=[r[0] for r in conn.execute('SELECT id FROM calibrations WHERE cal_month=11 ORDER BY id')]
            for uid,model in zip(ids,DEFAULT_MODELS): conn.execute('UPDATE calibrations SET model_id=?,mos=0 WHERE id=?',(model,uid))
        self.assertEqual(self.state()['actual']['tat'],100)
        self.assertTrue(all(u['exception'] for u in self.state()['units']))
        rejected=self.preview(value=0)
        self.assertEqual(rejected.status_code,400)
        self.assertIn('takes priority',rejected.json['error'])
        self.assertEqual(self.context(period='2026-10')['summary'][0]['overall_tat_val'],75)
        self.assertEqual(self.context(period='2026-11')['summary'][0]['overall_tat_val'],100)

    def test_mxg_rule_also_overrides_an_earlier_valid_late_unit_adjustment(self):
        with self.connection() as conn:
            uid=conn.execute('SELECT id FROM calibrations WHERE cal_month=11 AND mos=1 LIMIT 1').fetchone()[0]
            conn.execute("UPDATE calibrations SET model_id='SMA100A' WHERE id=?",(uid,))
        self.assertEqual(self.apply(self.preview(changes=[dict(id=uid,value=0)])).status_code,200)
        self.assertEqual(self.state()['actual']['tat'],50)
        with self.connection() as conn:
            sid=conn.execute('SELECT id FROM stations WHERE name=?',(STATION,)).fetchone()[0]
            conn.execute('UPDATE engineer_station_history SET station_id=? WHERE engineer_id=1 AND effective_month=11',(sid,))
        state=self.state()
        self.assertEqual(state['actual']['tat'],75)
        self.assertEqual(next(u['effective_mos'] for u in state['units'] if u['id']==uid),1)

    def test_history_analytics_and_exports_use_the_same_effective_tat(self):
        before=self.context('analytics',quarter="Q1 FY'27")
        self.apply()
        history=self.context('history',mode='engineer',target=1)
        self.assertEqual(history['ledger'][0]['tat_num'],100)
        self.assertEqual(history['ledger'][1]['tat_num'],75)
        after=self.context('analytics',quarter="Q1 FY'27")
        self.assertNotEqual(before,after)
        for route in ('/export_engineer_calibrations/1','/export_station_calibrations/PNA'):
            response=self.client.get(route);self.assertEqual(response.status_code,200)
            rows=list(openpyxl.load_workbook(io.BytesIO(response.data)).active.values)
            records=[dict(zip(rows[0],r)) for r in rows[1:]]
            adjusted=next(r for r in records if r['Calibration ID']==self.late)
            self.assertEqual(adjusted['TAT Status (MOS)'],'Late')
            self.assertEqual(adjusted['Effective TAT Status'],'Met')
            self.assertEqual(adjusted['Unit TAT Adjustment Applied'],'Yes')
            self.assertEqual(adjusted['Unit TAT Adjustment Justification'],'Reviewed customer delay; ticket TEST-123')
        response=self.client.get('/export_quarterly_data?quarter=Q1%20FY%2727')
        rows=list(openpyxl.load_workbook(io.BytesIO(response.data))['Calibrations Breakdown'].values)
        self.assertTrue(all(r[-2]=='Met' for r in rows[1:]))

    def test_monthly_and_quarterly_powerpoint_recalculate_tat_without_other_kpi_changes(self):
        def tables(route):
            response=self.client.get(route);self.assertEqual(response.status_code,200)
            deck=Presentation(io.BytesIO(response.data))
            return [[[' '.join(c.text.split()) for c in row.cells] for row in shape.table.rows] for slide in deck.slides for shape in slide.shapes if shape.has_table]
        routes=['/export_pptx?period=2026-11','/export_quarterly_pptx?quarter=Q1%20FY%2727']
        before=[tables(route) for route in routes]
        self.apply()
        after=[tables(route) for route in routes]
        for old,new in zip(before,after):
            self.assertNotEqual(old,new)
            for metric in ['Trade Unit (CRD)','KRS Unit (CRD)','KGSO External CRD','Productivity Index']:
                a=[r for table in old for r in table if r and metric in r[0]]
                b=[r for table in new for r in table if r and metric in r[0]]
                self.assertEqual(a,b,metric)

    def test_unassessed_scope_and_invalid_month_cannot_be_applied(self):
        self.assertEqual(self.client.get('/history/tat-review/1?period=2026-13').status_code,400)
        with self.connection() as conn: conn.execute('UPDATE engineers SET track_performance=0 WHERE id=1')
        self.assertEqual(self.client.get('/history/tat-review/1?period=2026-11').status_code,400)

    def test_history_has_a_direct_read_only_saved_adjustments_button(self):
        html=self.client.get('/history?mode=engineer&target=1').data
        self.assertIn(b'href="/history/tat-adjustments/1"',html)
        response=self.client.get('/history/tat-adjustments/1')
        self.assertEqual(response.status_code,200)
        self.assertIn(b'No saved TAT adjustments',response.data)
        self.assertNotIn(b'Apply reviewed changes',response.data)
        self.assertEqual(self.client.post('/history/tat-adjustments/1').status_code,405)
        self.assertEqual(self.web.app.test_client().get('/history/tat-adjustments/1').status_code,302)

    def test_saved_adjustments_can_be_filtered_by_month(self):
        self.apply()
        with self.connection() as conn:
            october=conn.execute('SELECT id FROM calibrations WHERE cal_month=10 AND mos=0').fetchone()[0]
        preview=self.preview(period='2026-10',version=self.state('2026-10')['version'],changes=[dict(id=october,value=1)],justification='Separate October adjustment')
        self.assertEqual(self.apply(preview).status_code,200)
        all_months=self.client.get('/history/tat-adjustments/1').data
        self.assertIn(b'Separate October adjustment',all_months)
        self.assertIn(b'Reviewed customer delay; ticket TEST-123',all_months)
        november=self.client.get('/history/tat-adjustments/1?period=2026-11').data
        self.assertNotIn(b'Separate October adjustment',november)
        self.assertIn(b'Reviewed customer delay; ticket TEST-123',november)
        self.assertIn(b'TEST_A',november)
        self.assertEqual(self.client.get('/history/tat-adjustments/1?period=2026-13').status_code,400)

    def test_saved_audit_survives_changed_scope_source_and_blocked_reporting_projection(self):
        self.apply()
        with self.connection() as conn:
            conn.execute('UPDATE engineers SET track_performance=0 WHERE id=1')
            conn.execute("UPDATE calibrations SET serial_no='Changed source' WHERE id=?",(self.late,))
        with patch.object(self.web,'reporting_views',side_effect=AssertionError('Audit must not require reporting projections')):
            response=self.client.get('/history/tat-adjustments/1')
        self.assertEqual(response.status_code,200)
        self.assertIn(b'Archived reporting scope',response.data)
        self.assertIn(b'Source changed or removed',response.data)
        self.assertIn(b'Reviewed customer delay; ticket TEST-123',response.data)


if __name__=='__main__': unittest.main()
