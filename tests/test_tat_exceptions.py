import io
import json
from unittest.mock import patch
import openpyxl
import pandas as pd
from pptx import Presentation
import test_regressions
from tat_exceptions import DEFAULT_MODELS, STATION, get_rule, save_rule, init_rules, with_tat_status
from pptx_generator import _calc_cat_stats


class TatExceptionTests(test_regressions.RegressionTests):
    def seed_exception_data(self):
        with self.connection() as conn:
            sid = conn.execute('SELECT id FROM stations WHERE name=?', (STATION,)).fetchone()[0]
            conn.execute('UPDATE engineers SET station_id=? WHERE id=1', (sid,))
            conn.execute('UPDATE engineer_station_history SET station_id=? WHERE engineer_id=1 AND effective_month=11', (sid,))
            for mo in (10, 11):
                ids = [r[0] for r in conn.execute('SELECT id FROM calibrations WHERE cal_month=? ORDER BY id', (mo,))]
                for key, model in zip(ids, DEFAULT_MODELS):
                    conn.execute('UPDATE calibrations SET model_id=?,mos=0 WHERE id=?', (model, key))
            for model in DEFAULT_MODELS:
                conn.execute("INSERT INTO model_groups(model_id,group_name) VALUES (?,'CSG')", (model,))

    def enabled(self, value):
        with self.connection() as conn:
            save_rule(conn, value, '\n'.join(DEFAULT_MODELS))

    def context(self, endpoint='dashboard', **query):
        with self.web.app.test_request_context('/', query_string=query):
            with patch.object(self.web, 'render_template', side_effect=lambda _, **ctx: ctx):
                return getattr(self.web, endpoint)()

    def quarter(self):
        with self.connection() as conn:
            conn.row_factory = __import__('sqlite3').Row
            return self.web.calculate_quarterly_engine(conn, "Q1 FY'27")

    def post_rule(self, **data):
        self.client.get('/history?mode=engineer&target=1')
        with self.client.session_transaction() as sess:
            token = sess['tat_rule_token']
        return self.client.post('/history/tat-exception', data=dict(
            token=token, mode=data.pop('mode', 'engineer'), target=data.pop('target', '1'), **data))

    def book(self, route):
        response = self.client.get(route)
        self.assertEqual(response.status_code, 200)
        return openpyxl.load_workbook(io.BytesIO(response.data), data_only=True)

    def test_defaults_and_restart_preserve_saved_rule(self):
        with self.connection() as conn:
            rule = get_rule(conn)
            self.assertTrue(rule['enabled'])
            self.assertEqual(rule['models'], DEFAULT_MODELS)
            save_rule(conn, False, ' smbv100a \nSMBV100A;SMA100A ')
            init_rules(conn)
            self.assertFalse(get_rule(conn)['enabled'])
            self.assertEqual(get_rule(conn)['models'], ['SMA100A', 'SMBV100A'])

    def test_exact_models_all_categories_and_historical_transfers(self):
        self.seed_exception_data()
        models = DEFAULT_MODELS + ['SMU200A-EXTRA', 'SMU200', '', None, ' smiq03b ']
        frame = pd.DataFrame([dict(cal_by=' TEST.AE ', model_id=model, mos=0,
                                  category=cat, cal_year=2026, cal_month=mo)
                              for cat in ['CRD_ETE','CRD_NEW','PSC_EXT','PSC_INT']
                              for mo in [10,11] for model in models])
        raw = frame.copy(deep=True)
        with self.connection() as conn:
            result = with_tat_status(conn, frame)
            self.assertEqual(int(result['tat_mos'].sum()), 20)
            self.assertEqual(int(result['tat_exception'].sum()), 20)
            self.assertEqual(int(result[result.cal_month == 10]['tat_mos'].sum()), 0)
            self.assertEqual(result['mos'].tolist(), raw['mos'].tolist())
            bad = frame.iloc[:1].copy()
            bad['cal_year'] = None
            self.assertFalse(with_tat_status(conn, bad)['tat_exception'].any())
            bad['cal_by'] = 'unknown'
            self.assertFalse(with_tat_status(conn, bad)['tat_exception'].any())
        pd.testing.assert_frame_equal(frame, raw)
        self.enabled(False)
        with self.connection() as conn:
            self.assertFalse(with_tat_status(conn, frame)['tat_exception'].any())

    def test_both_history_controls_share_one_rule_and_hide_elsewhere(self):
        self.seed_exception_data()
        for query in [dict(mode='engineer',target=1),dict(mode='station',target=STATION)]:
            ctx = self.history_context(**query)
            self.assertEqual(ctx['tat_rule']['models'], DEFAULT_MODELS)
        self.assertIsNone(self.history_context(mode='station',target='PNA')['tat_rule'])
        self.assertIn(b'Save shared TAT rule', self.client.get('/history?mode=engineer&target=1').data)
        result = self.post_rule(mode='station', target=STATION, models='SMA100A')
        self.assertEqual(result.status_code, 302)
        self.assertFalse(self.history_context(mode='engineer',target=1)['tat_rule']['enabled'])
        result = self.post_rule(models='SMIQ03B\nSMU200A', enabled='1')
        self.assertEqual(result.status_code, 302)
        self.assertEqual(self.history_context(mode='station',target=STATION)['tat_rule']['models'], ['SMIQ03B','SMU200A'])
        with self.connection() as conn:
            conn.execute('UPDATE engineers SET station_id=? WHERE id=1', (self.station_b,))
        self.assertIsNotNone(self.history_context(mode='engineer',target=1)['tat_rule'])

    def test_invalid_save_and_cross_site_posts_preserve_rule(self):
        self.seed_exception_data()
        with self.connection() as conn:
            original = get_rule(conn)
        self.assertEqual(self.client.post('/history/tat-exception',data={'enabled':'1'}).status_code,400)
        for text in ['', 'SM*', '<script>']:
            self.assertEqual(self.post_rule(models=text,enabled='1').status_code,302)
            with self.connection() as conn:
                self.assertEqual(get_rule(conn), original)
        self.assertEqual(self.post_rule(mode='station',target='PNA',models='SMA100A').status_code,400)

    def test_history_dashboard_analytics_quarter_and_other_kpis(self):
        self.seed_exception_data()
        raw = self.snapshot()
        self.enabled(False)
        before = self.context(period='2026-11')['summary'][0]
        hist_before = self.history_context(mode='engineer',target=1)['ledger']
        analytics_before = self.context('analytics',quarter="Q1 FY'27")
        quarter_before = self.quarter()
        self.enabled(True)
        after = self.context(period='2026-11')['summary'][0]
        hist_after = self.history_context(mode='engineer',target=1)['ledger']
        analytics_after = self.context('analytics',quarter="Q1 FY'27")
        quarter_after = self.quarter()
        self.assertNotEqual(before, after)
        for k in ('total_units','pi','quality_pct','effective_days','total_hours','mistakes'):
            self.assertEqual(before[k], after[k], k)
        self.assertEqual(hist_before[0]['tat_num'], 0)
        self.assertEqual(hist_after[0]['tat_num'], 100)
        self.assertEqual(hist_after[1]['tat_num'], 0)  # Previous station.
        station = self.history_context(mode='station', target=STATION)
        self.assertEqual(station['station_peers_ledger'][0]['peers'][0]['tat'], '4/4 (100%)')
        for a,b in zip(hist_before,hist_after):
            for k in ('units','hours','equiv_days','pi','mistakes','quality'):
                self.assertEqual(a[k],b[k],k)
        for k in ('monthly_pi_vols','monthly_pis','monthly_qualities','monthly_errors'):
            self.assertEqual(analytics_before[k],analytics_after[k],k)
        self.assertNotEqual(analytics_before['four_panel_data'],analytics_after['four_panel_data'])
        for k in ('volume','pi','errors','quality'):
            self.assertEqual(quarter_before[1][k],quarter_after[1][k],k)
        self.assertEqual(quarter_before[1]['tat'],0)
        self.assertEqual(quarter_after[1]['tat'],100)
        self.assertEqual(quarter_before[3],quarter_after[3])  # Exact labor rows.
        self.assertEqual(raw,self.snapshot())

    def test_excel_details_preserve_original_and_explain_effective_status(self):
        self.seed_exception_data()
        for route in ['/export_engineer_calibrations/1','/export_station_calibrations/MXG/VXG/XSG']:
            sheet = self.book(route).worksheets[0]
            rows = list(sheet.values)
            records = [dict(zip(rows[0],r)) for r in rows[1:]]
            nov = [r for r in records if r['Month']==11]
            self.assertEqual(len(nov),4)
            self.assertTrue(all(r['TAT Status (MOS)']=='Late' and r['Effective TAT Status']=='Met' and r['TAT Exception Applied']=='Yes' for r in nov))
        book=self.book('/export_quarterly_data?quarter=Q1%20FY%2727')
        records=list(book['Calibrations Breakdown'].values)
        self.assertTrue(all(r[-2:]==('Met','Yes') for r in records[1:]))
        self.assertTrue(all(r[8]=='Late' for r in records[1:]))
        self.enabled(False)
        old=self.book('/export_excel?period=2026-11')
        self.enabled(True)
        new=self.book('/export_excel?period=2026-11')
        self.assertEqual(list(old.worksheets[0].values),list(new.worksheets[0].values))
        self.assertNotEqual(list(old.worksheets[1].values),list(new.worksheets[1].values))
        full=self.book('/export_quarterly_data?quarter=FULL_FY_2027')
        self.assertTrue(all(r[-2:]==('Met','Yes') for r in list(full['Calibrations Breakdown'].values)[1:]))

    def test_powerpoint_tat_changes_and_other_metrics_remain(self):
        self.seed_exception_data()
        with self.connection() as conn:
            conn.execute("UPDATE calibrations SET category='CRD_NEW',sender_dept='KRS' WHERE model_id='SMBV100A'")
            conn.execute("UPDATE calibrations SET category='PSC_EXT' WHERE model_id='SMIQ03B'")
        def tables(route):
            response=self.client.get(route)
            self.assertEqual(response.status_code,200)
            deck=Presentation(io.BytesIO(response.data))
            return [[[' '.join(c.text.split()) for c in row.cells] for row in shape.table.rows]
                    for slide in deck.slides for shape in slide.shapes if shape.has_table]
        for route in ['/export_pptx?period=2026-11','/export_quarterly_pptx?quarter=Q1%20FY%2727']:
            self.enabled(False)
            old=tables(route)
            self.enabled(True)
            new=tables(route)
            self.assertNotEqual(old,new)
            for metric in ['Trade Unit (CRD)','KRS Unit (CRD)','KGSO External CRD','Productivity Index']:
                a=[r for t in old for r in t if r and metric in r[0]]
                b=[r for t in new for r in t if r and metric in r[0]]
                self.assertTrue(a,metric)
                self.assertEqual(a,b,metric)
        with self.connection() as conn:
            frame=with_tat_status(conn,pd.read_sql('SELECT * FROM calibrations WHERE cal_month=11',conn))
            self.assertEqual(_calc_cat_stats(frame)[0],0)
            self.assertEqual(_calc_cat_stats(frame,effective_tat=True)[0],100)
