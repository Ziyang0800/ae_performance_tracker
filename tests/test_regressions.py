import importlib
from contextlib import closing, contextmanager
import json
import io
import re
from pathlib import Path
import random
import shutil
import sqlite3
import subprocess
import tempfile
import unittest
from unittest.mock import patch

import pandas as pd

import database
import parser


class RegressionTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        # app performs migrations on import: redirect that connection too.
        cls.bootstrap = tempfile.TemporaryDirectory()
        cls.old_db_path = database.DB_PATH
        bootstrap_db = str(Path(cls.bootstrap.name) / 'bootstrap.db')
        database.DB_PATH = bootstrap_db
        database.init_db()
        connect = sqlite3.connect
        with patch('sqlite3.connect', side_effect=lambda *a, **kw: connect(bootstrap_db, **kw)):
            cls.web = importlib.import_module('app')

    @classmethod
    def tearDownClass(cls):
        database.DB_PATH = cls.old_db_path
        cls.bootstrap.cleanup()

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.db_path = str(Path(self.tmp.name) / 'test.db')
        database.DB_PATH = self.db_path
        database.init_db()
        self.web.DB_PATH = self.db_path
        self.web.migrate_and_clean_database()
        parser.DB_PATH = self.db_path
        self.web.TEMP_UPLOAD_DIR = self.tmp.name
        self.web.app.config.update(TESTING=True)
        self.web.app.config['SESSION_COOKIE_SECURE'] = False
        self.client = self.web.app.test_client()
        # Calculation regressions run as an authenticated Owner. Access-control
        # tests use fresh ordinary clients, so no production/test auth bypass exists.
        import secrets
        from access_control import HASHER, new_session
        if not hasattr(type(self),'owner_test_hash'):
            type(self).owner_test_hash=HASHER.hash('Synthetic owner passphrase 2026!')
        with self.connection() as conn:
            owner=conn.execute("INSERT INTO access_users(username,role,password_hash,created_at) VALUES ('test.owner','owner',?,0)",(type(self).owner_test_hash,)).lastrowid
            sid=new_session(conn,owner)
        with self.client.session_transaction() as auth_session:
            auth_session['access_sid']=sid
            auth_session['_access_csrf']=secrets.token_urlsafe(32)
        original_open=self.client.open
        def with_csrf(*args,**kwargs):
            if kwargs.get('method','GET').upper() not in ('GET','HEAD','OPTIONS'):
                from werkzeug.datastructures import Headers
                headers=Headers(kwargs.get('headers'))
                with self.client.session_transaction() as auth_session:
                    headers.setdefault('X-CSRF-Token',auth_session.get('_access_csrf',''))
                kwargs['headers']=headers
            return original_open(*args,**kwargs)
        self.client.open=with_csrf
        with self.connection() as conn:
            self.station_a = conn.execute("SELECT id FROM stations WHERE name='Signal Analyzer'").fetchone()[0]
            self.station_b = conn.execute("SELECT id FROM stations WHERE name='PNA'").fetchone()[0]
            conn.execute("INSERT INTO engineers (id, formal_name, username, station_id, shift_hours, activation_date) VALUES (1, 'Test Engineer', 'test.ae', ?, 8, '2026-10-01')", (self.station_b,))
            conn.executemany("INSERT INTO engineer_station_history (engineer_id,station_id,effective_year,effective_month) VALUES (1,?,2026,?)", [(self.station_a, 10), (self.station_b, 11)])
            for month in (10, 11):
                conn.execute("INSERT INTO attendance (formal_name,day,month,year,raw_status,actual_hours,capped_hours) VALUES ('Test Engineer',1,?,2026,'10',10,10)", (month,))
                for n in range(4):
                    conn.execute("INSERT INTO calibrations (cal_by,cal_day,cal_month,cal_year,cal_date,category,mos) VALUES ('test.ae',1,?,2026,?,'CRD_ETE',?)", (month, f'2026-{month}-01', int(n < 3)))
            conn.execute("INSERT INTO quality_logs (engineer_id,year,month,mistakes) VALUES (1,2026,10,1)")

    def history_context(self, **query):
        with self.web.app.test_request_context('/history', query_string=query):
            with patch.object(self.web, 'render_template', side_effect=lambda _, **context: context):
                return self.web.history()

    @contextmanager
    def connection(self):
        with closing(sqlite3.connect(self.db_path)) as conn:
            with conn:
                yield conn

    def snapshot(self):
        with self.connection() as conn:
            return {table: conn.execute(f'SELECT * FROM {table} ORDER BY id').fetchall()
                    for table in ('calibrations', 'attendance', 'quality_logs', 'rejection_logs', 'model_groups')}

    def write_uploads(self):
        pd.DataFrame([{'CalBy': 'test.ae', 'CalDate': '2026-11-02', 'Failed Date': '2026-11-03', 'Category': 'CRD_ETE', 'MOS': 1, 'ModelID': 'MODEL-X'}]).to_excel(Path(self.tmp.name) / 'pending_cal.xlsx', index=False)
        with pd.ExcelWriter(Path(self.tmp.name) / 'pending_att.xlsx') as writer:
            pd.DataFrame([['2026-11-01']]).to_excel(writer, header=False, index=False)
            pd.DataFrame([{'Emp Code': 1, 'Name': 'Test Engineer', '1': 8}]).to_excel(writer, startrow=2, index=False)
        pd.DataFrame([{'CalBy': 'test.ae', 'Approved/Reject Date': '2026-11-03', 'Status': 'Rejected', 'Failure Reason': 'Test'}]).to_excel(Path(self.tmp.name) / 'pending_rej.xlsx', index=False)

    def inspect_uploads(self):
        self.write_uploads()
        data = {key + '_file': (io.BytesIO((Path(self.tmp.name) / f'pending_{kind}.xlsx').read_bytes()), f'{kind}.xlsx')
                for key, kind in [('calibration','cal'), ('attendance','att'), ('rejection','rej')]}
        response = self.client.post('/upload/inspect', data=data)
        self.assertEqual(response.status_code, 200)
        return re.search(r'name="preview_token" value="(\w+)"', response.text)[1]

    def test_engineer_months_and_simulation_are_unique(self):
        ctx = self.history_context(mode='engineer', target=1)
        self.assertEqual([(r['year'], r['month_num']) for r in ctx['ledger']], [(2026, 11), (2026, 10)])
        self.assertEqual(ctx['appraisal_summary']['total_months'], 2)
        self.assertEqual(ctx['appraisal_summary']['pi_met_cnt'], 2)
        self.assertEqual(ctx['lifetime']['total_units'], 8)
        self.assertEqual(ctx['lifetime']['total_mistakes'], 1)
        self.assertEqual(len(json.loads(ctx['chart_labels'])), 2)
        sim = json.loads(ctx['sim_history_json'])
        self.assertEqual(len(sim), 2)
        for row in sim:
            self.assertEqual(row['sim_cats']['ete']['total'], 4)
            self.assertEqual(row['sim_cats']['ete']['met'], 3)

    def test_station_transfer_excludes_output_at_other_station(self):
        a = self.history_context(mode='station', target='Signal Analyzer')
        b = self.history_context(mode='station', target='PNA')
        self.assertEqual(a['lifetime']['total_units'], 4)
        self.assertEqual(b['lifetime']['total_units'], 4)
        self.assertEqual([r['period_label'] for r in a['station_peers_ledger']], ['October 2026'])
        self.assertEqual([r['period_label'] for r in b['station_peers_ledger']], ['November 2026'])
        self.assertEqual(json.loads(a['station_ae_output_datasets'])[0]['data'], [4, None])
        self.assertEqual(json.loads(b['station_ae_output_datasets'])[0]['data'], [None, 4])

    def test_station_pi_uses_fractional_days(self):
        ctx = self.history_context(mode='station', target='PNA')
        month = ctx['station_peers_ledger'][0]
        self.assertEqual(month['peers'][0]['equiv_days'], 1)
        self.assertEqual(month['station_pi'], 3.2)  # 4 / (10 / 8), not 4 / 1

    def test_combined_import_success_commits_all_files_and_mappings(self):
        token = self.inspect_uploads()
        response = self.client.post('/upload/confirm', data={'preview_token':token, 'new_model_id': 'MODEL-X', 'group_for_MODEL-X': 'CSG'})
        self.assertEqual(response.status_code, 302)
        self.assertEqual(response.location, '/')
        with self.connection() as conn:
            self.assertEqual(conn.execute("SELECT COUNT(*) FROM calibrations WHERE cal_month=11").fetchone()[0], 1)
            self.assertEqual(conn.execute("SELECT cal_day,actual_cal_date,failed_date FROM calibrations WHERE cal_month=11").fetchone(), (3, None, '2026-11-03'))
            self.assertEqual(conn.execute("SELECT capped_hours FROM attendance WHERE month=11").fetchone()[0], 8)
            self.assertEqual(conn.execute("SELECT mistakes FROM quality_logs WHERE month=11").fetchone()[0], 1)
            self.assertEqual(conn.execute("SELECT group_name FROM model_groups WHERE model_id='MODEL-X'").fetchone()[0], 'CSG')
        self.assertFalse(list(Path(self.tmp.name).glob('preview-*.xlsx')))

    def test_combined_import_failure_rolls_back_every_file_and_mapping(self):
        token = self.inspect_uploads()
        before = self.snapshot()
        original = self.web.ingest_rejections

        def fail_after_writes(stream, conn=None):
            original(stream, conn=conn)
            raise ValueError('Injected failure after final importer writes')

        with patch.object(self.web, 'ingest_rejections', side_effect=fail_after_writes):
            response = self.client.post('/upload/confirm', data={'preview_token':token, 'new_model_id': 'MODEL-X', 'group_for_MODEL-X': 'CSG'})
        self.assertEqual(response.location, '/upload')
        self.assertEqual(self.snapshot(), before)
        with self.connection() as conn:
            self.assertEqual(conn.execute("SELECT COUNT(*) FROM workspace_events WHERE kind='Imports'").fetchone()[0],0)
        with self.client.session_transaction() as session:
            self.assertIn('no changes were saved', session['_flashes'][-1][1])

    def test_no_pending_files_does_not_save_mappings(self):
        before = self.snapshot()
        response = self.client.post('/upload/confirm', data={'new_model_id': 'MODEL-X', 'group_for_MODEL-X': 'CSG'})
        self.assertEqual(response.location, '/upload')
        self.assertEqual(self.snapshot(), before)

    def test_standalone_importers_still_commit(self):
        self.write_uploads()
        for filename, importer in [('cal', parser.ingest_calibrations), ('att', parser.ingest_attendance), ('rej', parser.ingest_rejections)]:
            with open(Path(self.tmp.name) / f'pending_{filename}.xlsx', 'rb') as stream:
                self.assertGreater(importer(stream), 0)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM rejection_logs').fetchone()[0], 1)

    def test_history_pages_render(self):
        for query in ('mode=engineer&target=1', 'mode=station&target=PNA'):
            self.assertEqual(self.client.get('/history?' + query).status_code, 200)
        with self.connection() as conn:
            conn.execute('DELETE FROM engineers')
        self.assertEqual(self.client.get('/history').status_code, 200)

    @unittest.skipUnless(shutil.which('node'), 'Node.js is needed to exercise the simulator')
    def test_simulator_matches_backend_rounding_and_reset(self):
        html = self.client.get('/history?mode=engineer&target=1').get_data(as_text=True)
        # Exercise the actual rendered simulator script with a small DOM harness.
        script = html.split('// Use the same monthly records and weights as the backend.')[1].split('</script>')[0]
        rng = random.Random(23)
        cases = []
        weights = [15, 35, 35, 15]
        pairs = [[(1, 8), (0, 0), (0, 0), (0, 0)], [(1, 1), (0, 0), (0, 0), (1, 8)]]
        for _ in range(3000):
            totals = [rng.randrange(0, 201) for _ in weights]
            pairs.append([(rng.randrange(total + 1), total) for total in totals])
        for values in pairs:
            cats = {}
            num, active = 0.0, 0.0
            for key, weight, (met, total) in zip(['ete', 'new', 'psc_ext', 'psc_int'], weights, values):
                cats[key] = dict(met=met, total=total, weight=weight, label=key)
                if total:
                    num += int(round(met / total * 100)) * (weight / 100.0)
                    active += weight / 100.0
            cases.append(dict(cats=cats, expected=int(round(num / active)) if active else None))
        cases.append(dict(cats={key: dict(met=0, total=0, weight=weight, label=key) for key, weight in zip(['ete', 'new', 'psc_ext', 'psc_int'], weights)}, expected=None))
        result = subprocess.run(['node', str(Path(__file__).with_name('simulator_harness.js'))], input=json.dumps(dict(script=script, cases=cases)), text=True, capture_output=True)
        self.assertEqual(result.returncode, 0, result.stderr)


if __name__ == '__main__':
    unittest.main()
