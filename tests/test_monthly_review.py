import io
import re
from pathlib import Path
from unittest.mock import patch

import openpyxl
import pandas as pd
from pptx import Presentation

import test_regressions


class MonthlyReviewTests(test_regressions.RegressionTests):
    def setUp(self):
        super().setUp()
        with self.connection() as conn:
            conn.execute("INSERT OR IGNORE INTO staff_roles VALUES (1,'AE')")

    def test_period_selection_uses_same_rows_for_history_and_downloads(self):
        for kind, target, path in [('engineer','1','/export_engineer_calibrations/1'),
                                   ('station','PNA','/export_station_calibrations/PNA')]:
            data = self.history_context(mode=kind, target=target, span='custom', start='2026-11', end='2026-11')
            self.assertEqual(data['lifetime']['total_units'], 4)
            self.assertEqual(len(data['window']['current']), 1)
            response = self.client.get(path+'?start=2026-11&end=2026-11')
            sheet = openpyxl.load_workbook(io.BytesIO(response.data),read_only=True).active
            self.assertEqual(sheet.max_row, 5)
        self.assertEqual(self.history_context(span='3')['window']['start'], '2026-09')
        self.assertEqual(self.history_context(span='fy')['window']['start'], '2026-11')
        self.assertEqual(self.history_context(span='prev')['window']['end'], '2026-10')
        self.assertEqual(self.client.get('/history?span=custom&start=2026-11&end=2026-10').status_code,400)

    def test_history_comparison_uses_only_immediately_preceding_months(self):
        with self.connection() as conn:
            conn.execute("UPDATE engineers SET activation_date='2026-01-01' WHERE id=1")
            conn.execute("INSERT INTO engineer_station_history (engineer_id,station_id,effective_year,effective_month) VALUES (1,?,2026,1)", (self.station_a,))
            for month in range(4,10):
                conn.execute("INSERT INTO attendance (formal_name,day,month,year,raw_status,actual_hours,capped_hours) VALUES ('Test Engineer',1,?,2026,'8',8,8)", (month,))
                conn.execute("INSERT INTO calibrations (cal_by,cal_day,cal_month,cal_year,cal_date,category,mos) VALUES ('test.ae',1,?,2026,?,'CRD_ETE',1)", (month,f'2026-{month:02d}-01'))
        for mode,target in [('engineer','1'),('station','Signal Analyzer')]:
            query = dict(mode=mode,target=target)
            expected = self.history_context(**query,span='custom',start='2026-05',end='2026-07')['lifetime']
            self.assertEqual(expected['total_units'],3)
            for _ in range(2):
                data = self.history_context(**query,span='3',anchor='2026-10')
                self.assertEqual(data['prior']['lifetime'],expected)
                with self.connection() as conn:
                    conn.execute("UPDATE calibrations SET mos=1-mos WHERE cal_month IN (4,8)")
                    conn.execute("UPDATE attendance SET capped_hours=capped_hours+1 WHERE month IN (4,8)")

    def test_manager_library_is_read_only_and_omits_contact_history(self):
        import json
        import slide_publish as drive
        state = dict(month='November 2026',filename='monthly.pptx',published='30 November 2026 08:30 UTC',
                     link='https://drive.google.com/file/d/old/view',version=2,
                     events=[dict(email='private@example.test',status='Shared')])
        with patch.object(self.web.app,'instance_path',self.tmp.name), patch.object(drive,'_request',side_effect=AssertionError):
            with drive.store(self.tmp.name) as db, db:
                db.execute('INSERT INTO reports VALUES (?,?,0)',('old',json.dumps(state)))
            centre = self.client.get('/publications?period=2026-11').text
            self.assertIn('Open V2', centre)
            self.assertIn('Quarterly · Q1 FY27', centre)
            self.assertIn('#sharing', centre)
            self.assertNotIn('private@example.test', centre)
            with self.connection() as conn:
                conn.execute("UPDATE access_users SET role='manager' WHERE username='test.owner'")
            self.assertEqual(self.client.get('/publications').status_code,403)
            for path in ('/?period=2026-11','/reports/published?fy=2027'):
                html=self.client.get(path).text
                self.assertIn(state['link'],html)
                self.assertIn('V2',html)
                self.assertNotIn('private@example.test',html)
                self.assertNotIn('id="publishSlides"',html)
            self.assertNotIn(state['link'],self.client.get('/?period=2026-11&station=PNA').text)
            self.assertEqual(self.client.get('/api/publications').status_code,403)
            with drive.store(self.tmp.name) as db:
                self.assertEqual(json.loads(db.execute('SELECT state FROM reports').fetchone()[0]),state)

    def test_model_notices_use_assessed_staff_only(self):
        with self.connection() as conn:
            conn.execute("UPDATE calibrations SET model_id='AE-MODEL'")
            conn.execute("INSERT INTO engineers(id,username,formal_name,activation_date) VALUES(2,'admin.a','Admin A','2026-01-01')")
            conn.execute("INSERT INTO staff_roles VALUES(2,'Admin')")
            conn.executemany("INSERT INTO calibrations(cal_by,model_id,cal_year,cal_month,cal_day) VALUES(?,?,2026,11,3)",
                             [('external','EXT-MODEL'),('admin.a','ADMIN-MODEL')])
        response=self.client.get('/download_unmapped_models')
        sheet=openpyxl.load_workbook(io.BytesIO(response.data),read_only=True).active
        self.assertEqual([r[0] for r in list(sheet.values)[1:]],['AE-MODEL'])

    def test_known_profile_unknown_identity_and_explicit_history_selection(self):
        with self.connection() as conn:
            conn.execute("INSERT INTO engineers(id,formal_name,username,track_performance) VALUES (2,'Former AE','former.ae',0)")
            conn.execute("INSERT INTO staff_roles VALUES(2,'Admin')")
            conn.executemany("INSERT INTO calibrations(cal_by,cal_year,cal_month,cal_day) VALUES (?,2026,11,1)",
                             [(' FORMER.AE ',),('unregistered',)])
        health=self.client.get('/data-health?period=2026-11').text
        self.assertIn('Unknown technicians <b>1</b>',health)
        self.assertIn('Admin profile',health)
        self.assertNotIn('username=former.ae',health)
        self.assertIn('username=unregistered',health)
        self.client.post('/mute_technician?username=former.ae')
        with self.connection() as conn:
            self.assertFalse(conn.execute("SELECT 1 FROM ignored_technicians WHERE username='former.ae'").fetchone())
        html=self.client.get('/history?mode=engineer&target=2&show_resigned=1').text
        self.assertIn('History unavailable for Former AE',html)
        self.assertNotIn('Test Engineer',html)
        self.assertNotIn('careerLedgerTable',html)

    def test_closing_detects_incentive_only_change_and_discloses_open_items(self):
        from datetime import date
        with patch('monthly_review.date') as calendar_date:
            calendar_date.today.return_value=date(2027,1,2)
            url='/data-health?period=2026-11'
            html=self.client.get(url).text
            digest=re.search(r'name="digest" value="([0-9a-f]+)"',html).group(1)
            form=dict(period='2026-11',status='Open',digest=digest,note='Mapping review pending',
                      sources='yes',quality='yes',exceptions='yes',action='close')
            self.assertEqual(self.client.post('/data-health',data=form).status_code,302)
            self.assertIn('Closed with outstanding items',self.client.get(url).text)
            with self.connection() as conn:
                conn.execute("UPDATE staff_roles SET role='Admin' WHERE engineer_id=1")
            self.assertIn('Review again',self.client.get(url).text)

    def test_close_checks_live_records_and_detects_late_edits(self):
        from datetime import date
        with patch('monthly_review.date') as calendar_date:
            calendar_date.today.return_value=date(2027,1,2)
            url='/data-health?period=2026-11'
            html=self.client.get(url).text
            digest=re.search(r'name="digest" value="([0-9a-f]+)"',html).group(1)
            form=dict(period='2026-11',status='Open',digest=digest,note='Checked source files',
                      sources='yes',quality='yes',action='close')
            self.assertEqual(self.client.post('/data-health',data=form).status_code,400)
            form['exceptions']='yes'
            before=self.snapshot()
            self.assertEqual(self.client.post('/data-health',data=form).status_code,302)
            self.assertEqual(self.snapshot(),before)
            self.assertIn('Last closed by test.owner',self.client.get(url).text)
            self.assertIn('Checked source files',self.client.get('/activity?category=Closing').text)
            with self.connection() as c:
                c.execute('UPDATE calibrations SET mos=0 WHERE cal_month=10')
            self.assertIn('value="Closed"',self.client.get(url).text)
            with self.connection() as c:
                c.execute('UPDATE calibrations SET mos=0 WHERE cal_month=11')
            fresh=self.client.get(url).text
            self.assertIn('Review again',fresh)
            form.update(action='reopen',status='Closed')
            self.assertEqual(self.client.post('/data-health',data=form).status_code,409)
            form.update(status='Review again',digest=re.search(r'name="digest" value="([0-9a-f]+)"',fresh).group(1))
            self.assertEqual(self.client.post('/data-health',data=form).status_code,302)
            self.assertIn('value="Open"',self.client.get(url).text)

    def test_cross_report_conflict_disclosure_does_not_award_or_hide_rows(self):
        with self.connection() as c:
            c.execute("INSERT INTO ignored_technicians(username,reason) VALUES ('TEST.AE','FTE')")
        html=self.client.get('/incentives?year=2026').text
        self.assertIn('Muted technician with recorded attendance',html)
        self.assertIn('Review queue · 2',html)
        self.assertIn('Also on staff roster',self.client.get('/team?view=muted').text)
        self.assertIn('This staff username is muted',self.client.get('/history?mode=engineer&target=1').text)
        health = self.client.get('/data-health?period=2026-11').text
        self.assertIn('Check mute', health)
        self.assertIn('Pending reviews <b>0</b>', health)

    def test_reuse_and_invalidate_monthly_calculations(self):
        with patch.object(self.web,'_monthly_report',wraps=self.web._monthly_report) as compute:
            ctx=self.web.monthly_dashboard_context('2026-11')
            ctx['summary'].clear()
            self.assertEqual(len(self.web.monthly_dashboard_context('2026-11')['summary']),1)
            self.assertEqual(compute.call_count,1)
            with self.connection() as c:
                c.execute('DELETE FROM calibrations WHERE cal_month=11 AND mos=0')
            self.assertEqual(self.web.monthly_dashboard_context('2026-11')['dept_total_units'],3)
            self.assertEqual(compute.call_count,2)
        self.assertIn('Per available month',self.client.get('/analytics').text)
        self.assertIn('Quarter total ÷ 3',self.client.get('/analytics').text)

    def cell(self, kind='output', day=1, month=11, **extra):
        return dict(type=kind, engineer_id=1, year=2026, month=month, day=day, **extra)

    def preview(self, **kwargs):
        response = self.client.post('/api/corrections/preview', json=self.cell(**kwargs))
        self.assertEqual(response.status_code, 200, response.text)
        return response.json

    def save(self, state, **values):
        data = {k: state[k] for k in ('type','engineer_id','year','month','day','version')}
        data.update(reason='Checked original evidence')
        data.update(values)
        return self.client.post('/api/update_cell', json=data)

    def test_dashboard_checks_comparisons_and_drilldown(self):
        with self.connection() as conn:
            conn.execute("UPDATE calibrations SET model_id='MODEL-A'")
            conn.execute("DELETE FROM calibrations WHERE cal_month=10 AND mos=0")
        html = self.client.get('/?period=2026-11').text
        self.assertIn('Data readiness',html)
        self.assertIn('MODEL-A',html)
        self.assertIn('+1 unit',html)
        self.assertIn('+0.8',html)
        self.assertIn('vs Oct 2026',html)
        daily = self.client.get('/?period=2026-11&panel=daily').text
        self.assertEqual(html.count('focus=2026-11#month-2026-11'),2)
        self.assertEqual(daily.count('focus=2026-11#month-2026-11'),1)
        self.assertIn('id="tableDensity"',html)
        history = self.client.get('/history?mode=engineer&target=1&focus=2026-11').text
        self.assertIn('id="month-2026-11" class="focused-month"',history)
        # This AE was at another station in October.
        self.assertIn('No comparison for Oct 2026',self.client.get('/?station=PNA').text)
        with self.connection() as conn:
            conn.execute("INSERT INTO model_groups (model_id,group_name) VALUES ('MODEL-A','CSG')")
            conn.execute("DELETE FROM attendance WHERE month=11")
        html = self.client.get('/?period=2026-11').text
        self.assertIn('Missing Attendance Record: Test Engineer',html)
        self.assertNotIn('MODEL-A',html)

    def test_activity_includes_committed_changes_and_preserves_their_origins(self):
        from pi_targets import record_change,version
        self.save(self.preview(kind='quality'),value=1)
        with self.connection() as conn:
            conn.row_factory = self.web.sqlite3.Row
            record_change(conn,'station',self.station_b,'2026-11',4,'Revised goal','test.owner',
                          version(conn,'station',self.station_b))
        token = self.inspect_uploads()
        self.assertNotIn('cal.xlsx',self.client.get('/activity').text)
        self.client.post('/upload/confirm', data={'preview_token':token})
        html = self.client.get('/activity').text
        for label in ('Revised goal','test.owner','cal.xlsx','att.xlsx','rej.xlsx','November 2026','Checked original evidence'):
            self.assertIn(label,html)
        filtered = self.client.get('/activity?category=Imports&q=att.xlsx').text
        self.assertIn('att.xlsx',filtered)
        self.assertNotIn('cal.xlsx',filtered)
        self.assertNotIn('Revised goal',filtered)

    def test_shifted_output_exclusion_restore_and_stale_review(self):
        with self.connection() as conn:
            conn.execute("UPDATE calibrations SET cal_day=2,cal_date='2026-11-02' WHERE cal_month=11")
        original = self.snapshot()
        raw = self.cell(value=3, username='test.ae')
        self.assertIn(self.client.post('/api/update_cell', json=raw).status_code, (400,409))
        state = self.preview()
        self.assertEqual([u['cal_day'] for u in state['units']], [2]*4)
        self.assertEqual(self.preview(day=2)['units'], [])
        ids = [u['id'] for u in state['units']]
        self.assertEqual(self.save(state, included=ids[:3], reason=' ').status_code, 400)
        self.assertEqual(self.save(state, included=[99999]).status_code, 400)
        self.assertEqual(self.save(state, included=ids[:3]).status_code, 200)
        self.assertEqual(self.save(state, included=ids[:2]).status_code, 409)
        ae = self.web.monthly_dashboard_context('2026-11')['summary'][0]
        self.assertEqual((ae['total_units'],ae['daily_output'][0]['val'],ae['pi'],ae['overall_tat_val']), (3,'3',2.4,100))
        self.assertEqual(self.history_context(mode='engineer',target=1)['ledger'][0]['units'], 3)
        self.assertEqual(self.sheet('/export_incentives?period=2026-11').cell(2,5).value, 3)
        self.assertEqual(self.sheet('/export_excel?period=2026-11').cell(2,3).value, 3)
        detail = list(self.sheet('/export_station_calibrations/PNA').values)
        self.assertEqual(len(detail),5)
        self.assertEqual([row[detail[0].index('Output correction')] for row in detail[1:]].count('Excluded'),1)
        self.assertIn('>Corrected</a>',self.client.get('/?period=2026-11').text)
        self.assertEqual(self.save(self.preview(), included=ids).status_code, 200)
        self.assertNotIn('>Corrected</a>',self.client.get('/?period=2026-11').text)
        self.assertEqual(self.preview()['count'], 4)
        self.assertEqual(self.snapshot(), original)
        audit = self.client.get('/corrections?period=2026-11&eid=1').text
        for label in ['test.owner','Excluded','Restored','Checked original evidence','Day 2']:
            self.assertIn(label, audit)
        self.assertNotIn('Checked original evidence', self.client.get('/corrections?period=2026-10').text)

    def test_first_work_day_groups_earlier_output_and_rejects_changed_attendance(self):
        with self.connection() as conn:
            conn.execute("UPDATE attendance SET day=3 WHERE month=11")
        state = self.preview(day=3)
        self.assertEqual(state['count'],4)
        self.assertEqual(self.preview(day=1)['destination'],3)
        with self.connection() as conn:
            conn.execute("UPDATE attendance SET day=1 WHERE month=11")
        self.assertEqual(self.save(state,included=[]).status_code,409)

    def test_manual_quality_is_audited_and_reversible(self):
        before = self.snapshot()
        state = self.preview(kind='quality')
        for bad in [-1,5,1.9,None,0]:
            self.assertEqual(self.save(state, value=bad).status_code,400)
        self.assertEqual(self.save(state, value=1).status_code,200)
        self.assertEqual(self.web.monthly_dashboard_context('2026-11')['summary'][0]['quality_pct'],75)
        self.assertEqual(self.sheet('/export_incentives?period=2026-11').cell(2,6).value,1)
        self.assertEqual(self.sheet('/export_excel?period=2026-11').cell(2,5).value,'75.0%')
        self.assertIn('Source count 0', self.client.get('/corrections').text)
        self.assertEqual(self.save(self.preview(kind='quality'),value=0).status_code,200)
        self.assertEqual(self.snapshot(),before)
        self.assertEqual(self.preview(kind='quality')['count'],0)

    def test_replacing_sources_retires_overrides_but_retains_audit(self):
        self.save(self.preview(kind='quality'),value=2)
        self.save(self.preview(),included=[])
        token = self.inspect_uploads()
        self.client.post('/upload/confirm', data={'preview_token':token})
        self.assertEqual(self.preview(kind='quality')['count'],1)
        self.assertEqual(self.preview()['count'],1)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM output_exclusions').fetchone()[0],0)
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM report_corrections').fetchone()[0],2)

    def sheet(self, url):
        response = self.client.get(url)
        self.assertEqual(response.status_code,200)
        return openpyxl.load_workbook(io.BytesIO(response.data)).active

    def test_quality_is_unassessed_for_zero_output(self):
        with self.connection() as conn:
            conn.execute('DELETE FROM calibrations WHERE cal_month=11')
        self.assertIsNone(self.web.monthly_dashboard_context('2026-11')['summary'][0]['quality_pct'])
        self.assertIsNone(self.history_context(mode='engineer',target=1)['ledger'][0]['quality'])
        self.assertEqual(self.sheet('/export_excel?period=2026-11').cell(2,5).value,'N/A')
        for page in ['/?period=2026-11','/history?mode=engineer&target=1','/history?mode=station&target=PNA','/analytics']:
            response = self.client.get(page)
            self.assertEqual(response.status_code,200)
            self.assertNotIn('None%', response.text)

    def test_monthly_branding_and_configured_lab_reference(self):
        from monthly_layout import lab_pi_target
        with self.connection() as db:
            db.execute("DELETE FROM kpi_configs WHERE kpi_key='pi'")
            self.assertEqual(lab_pi_target(db), 3.1)
            db.execute("INSERT INTO kpi_configs(kpi_key,kpi_name,target_label,target_value,unit) "
                       "VALUES('pi','Productivity Index','Old heading',3.7,'units')")
        self.assertIn('const labTarget = 3.7;', self.client.get('/analytics').text)
        deck = Presentation(io.BytesIO(self.client.get('/export_pptx?period=2026-11').data))
        self.assertEqual(deck.slides[0].slide_layout.name, 'Monthly cover')
        self.assertTrue(all(any(s.name == 'Pentrac Itron' for s in slide.shapes) for slide in deck.slides))
        self.assertTrue(any(s.has_text_frame and s.text == 'EXECUTIVE SUMMARY' for s in deck.slides[1].shapes))
        charts = [s.chart for slide in deck.slides for s in slide.shapes if s.has_chart]
        self.assertFalse(any('PIE' in chart.chart_type.name for chart in charts))
        reference = next(series for chart in charts for series in chart.series if series.name == 'Lab P.I. target')
        self.assertEqual(tuple(map(float, reference._element.xpath('./c:xVal//c:pt/c:v/text()'))), (3.7, 3.7))
        cells = [c.text for slide in deck.slides for shape in slide.shapes if shape.has_table
                 for row in shape.table.rows for c in row.cells]
        self.assertIn('≥3.7', cells)
        self.assertNotIn('Old heading', cells)

    def test_quarterly_layout_acknowledgement(self):
        import json
        import slide_publish as drive

        quarter = "Q1 FY'25"
        with self.connection() as db:
            db.execute("INSERT INTO calibrations(cal_by,cal_day,cal_month,cal_year,category,mos) VALUES('test.ae',1,11,2024,'CRD_ETE',1)")
        legacy = io.BytesIO()
        stream, filename, label = self.web._quarterly_slides(quarter, legacy_preview=legacy)
        key = drive._report_key('root', filename, '', legacy.getvalue())
        current = drive._report_key('root', filename, '', stream.getvalue())
        self.assertNotEqual(key, current)
        state = dict(month=label, filename=filename, link='unchanged', archive=True, version=1,
                     published='30 December 2026 21:00 UTC')
        instance = self.tmp.name
        with patch.object(self.web.app, 'instance_path', instance), patch.object(drive, '_settings', return_value={'DRIVE_FOLDER_ID':'root', 'SLIDE_RECIPIENTS':''}), patch.object(drive, '_request', side_effect=AssertionError):
            with drive.store(instance) as db, db:
                db.execute('INSERT INTO reports VALUES (?,?,0)', (key, json.dumps(state)))
            self.assertIsNone(drive.archive_baseline(instance, "Q1 FY'27"))
            self.assertIsNone(drive.archive_baseline(instance, None))
            baseline = drive.archive_baseline(instance, quarter)
            self.assertEqual(drive.match_archive_layout(instance, baseline, 'edited', 'different'), 'edited')
            self.assertIsNone(drive.archive_baseline(instance, quarter)['layout_key'])
            preview = self.client.post('/api/publications/preview', data={'quarter':quarter}).json
            self.assertEqual(preview['key'], key)
            saved = drive.archive_baseline(instance, quarter)
            self.assertEqual(saved['layout_key'], current)
            self.assertEqual(drive.match_archive_layout(instance, saved, current, None), key)
            self.assertEqual(drive.match_archive_layout(instance, saved, 'new-data', None), 'new-data')
            self.assertEqual(drive.match_archive_layout(instance, baseline, 'later-change', key), 'later-change')
            with drive.store(instance) as db:
                self.assertEqual(json.loads(db.execute('SELECT state FROM reports WHERE key=?', (key,)).fetchone()[0]), state)

    def test_silent_quarterly_archive(self):
        import os
        import slide_publish as drive

        path = '/publications/archive/quarters'
        form = dict(period='2025-Q1', action='archive', recipient='viewer@example.test')
        env = {f'GOOGLE_{k}': 'mock' for k in ('CLIENT_ID', 'CLIENT_SECRET', 'REFRESH_TOKEN')}
        env.update(DRIVE_FOLDER_ID='root', SLIDE_RECIPIENTS=form['recipient'])
        file = dict(id='published', webViewLink='https://drive.google.com/file/d/published/view',
                    parents=['folder'], trashed=False, mimeType=drive.PPTX)
        calls = []

        def api(url, token=None, data=None, content_type=None):
            calls.append(url)
            if url.endswith('/token'):
                return {'access_token': 'fake'}
            if 'generateIds' in url:
                return {'ids': ['published']}
            if '/upload/' in url:
                return file
            if '/permissions?' in url:
                if data:
                    self.assertIn('sendNotificationEmail=false', url)
                    raise OSError('unconfirmed')
                return {'permissions': [] if '/published/' in url else [{'role': 'owner'}]}
            return {'files': [{'id': 'folder'}]}

        with patch.dict(os.environ, env), patch.object(self.web.app, 'instance_path', self.tmp.name), patch.object(drive, '_request', side_effect=api):
            self.assertEqual(self.client.get(path).text.count('data-period="20'), 8)
            for period in ('2024-Q4', '2027-Q1'):
                self.assertEqual(self.client.post(path, data=dict(form, period=period)).status_code, 400)
            self.assertEqual(self.client.post(path, data=form).json['status'], 'Missing inputs')
            self.assertFalse(calls)
            with self.connection() as db:
                for y, m in [(2024, 11), (2024, 12), (2025, 1)]:
                    db.execute("INSERT INTO attendance(formal_name,day,month,year,raw_status,capped_hours) VALUES('Test AE',1,?,?,'8',8)", (m,y))
                    db.execute("INSERT INTO calibrations(cal_by,cal_day,cal_month,cal_year,category,mos) VALUES('test.ae',1,?,?,'CRD_NEW',1)", (m,y))
            self.assertTrue(self.client.post(path, data=form).json['partial'])
            self.assertEqual(self.client.post(path, data=form).json['status'], 'Published')
            self.assertEqual(sum('/upload/' in url for url in calls), 1)
            self.assertEqual(sum('sendNotificationEmail=false' in url for url in calls), 1)
            html = self.client.get(path).text
            self.assertIn('Verified manually', html)
            self.assertIn('1 unconfirmed at upload', html)
            with self.connection() as db:
                db.execute("UPDATE access_users SET role='manager' WHERE username='test.owner'")
            self.assertEqual(self.client.post(path, data=form).status_code, 403)
            self.assertEqual(self.client.get(path).status_code, 403)

    def test_quarterly_publication(self):
        import os
        from urllib.parse import parse_qs, urlsplit
        import slide_publish as drive

        env = {f'GOOGLE_{k}': 'mock' for k in ('CLIENT_ID', 'CLIENT_SECRET', 'REFRESH_TOKEN')}
        env.update(DRIVE_FOLDER_ID='root', SLIDE_RECIPIENTS='viewer@example.test')
        folders, emails, uploads, grants = {}, [], [], []
        file = dict(id='file', webViewLink='https://drive.google.com/file/d/file/view',
                    parents=['level3'], trashed=False, mimeType=drive.PPTX)

        def api(url, token=None, data=None, content_type=None):
            if url.endswith('/token'):
                return {'access_token': 'fake'}
            if 'generateIds' in url:
                return {'ids': ['file']}
            if '/upload/' in url:
                self.assertIn(b'level3', data)
                self.assertIn(b'Quarterly_Report_Slides_Q1_FY_27.pptx', data)
                uploads.append(data)
                return file
            if '/permissions?' in url:
                if '/file/' not in url:
                    return {'permissions': [{'role': 'owner'}]}
                if data:
                    emails.append(parse_qs(urlsplit(url).query)['emailMessage'][0])
                    grants.append(data)
                    return {'id': 'grant'}
                return {'permissions': grants}
            if '/file?' in url:
                return file
            if data:
                folders[data['name']] = ('level' + str(len(folders)+1), data['parents'][0])
                return {'id': folders[data['name']][0]}
            q = parse_qs(urlsplit(url).query)['q'][0]
            return {'files': [{'id': fid} for name, (fid, parent) in folders.items()
                              if f"name='{name}'" in q and f"'{parent}' in parents" in q]}

        with patch.dict(os.environ, env), patch.object(self.web.app, 'instance_path', self.tmp.name), patch.object(drive, '_request', side_effect=api):
            form = dict(quarter="Q1 FY'27")
            self.assertIn('id="publishSlides"', self.client.get('/analytics', query_string=form).text)
            self.assertNotIn('id="publishSlides"', self.client.get('/analytics?quarter=FULL_FY_2027').text)
            for bad in ('FULL_FY_2027', "Q2 FY'99", ''):
                self.assertEqual(self.client.post('/api/publications/preview', data=dict(quarter=bad)).status_code, 400)
            preview = self.client.post('/api/publications/preview', data=form).json
            self.assertEqual(preview['destination'], 'Quarterly Reports / FY2027 / Q1')
            form.update(expected=preview['key'], recipient='viewer@example.test')
            for _ in range(2):
                response = self.client.post('/api/publish_slides', data=form)
                self.assertEqual(response.status_code, 200, response.text)
            self.assertEqual(list(folders), ['Quarterly Reports', 'FY2027', 'Q1'])
            self.assertEqual([v[1] for v in folders.values()], ['root', 'level1', 'level2'])
            self.assertEqual((len(uploads), len(emails)), (1, 1))
            self.assertIn('Reporting Quarter: Q1 FY27', emails[0])
            self.assertTrue(self.client.get('/api/publications').json['reports'][0]['quarterly'])
            self.assertIn('Organize 0 published files', self.client.get('/publications/archive').text)
            self.assertEqual(self.client.post('/api/publications/verify', data={'key': preview['key']}).status_code, 200)
            with self.connection() as db:
                db.execute("UPDATE access_users SET role='manager' WHERE username='test.owner'")
            for route in ('/api/publications/preview', '/api/publish_slides'):
                self.assertEqual(self.client.post(route, data=form).status_code, 403)

    def test_publish_slides_permissions_and_retry(self):
        import os
        from urllib.error import HTTPError
        import slide_publish as publisher

        from urllib.parse import parse_qs, urlsplit
        env = {f'GOOGLE_{key}': 'mock'
               for key in ('CLIENT_ID', 'CLIENT_SECRET', 'REFRESH_TOKEN')}
        env.update(DRIVE_FOLDER_ID='folder', SLIDE_RECIPIENTS='reader@example.test,second@example.test')
        file = dict(id='reserved', webViewLink='https://drive.google.com/file/d/reserved/view',
                    parents=['folder'], trashed=False, mimeType=publisher.PPTX)
        calls = []
        shared = []
        failures = ['upload', 'mail']

        def api(url, token=None, data=None, content_type=None):
            calls.append(url)
            if url.endswith('/token'):
                return {'access_token': 'fake'}
            if url.startswith(publisher.DRIVE + '?'):
                return {'files': [{'id': 'folder'}]}
            if '/folder/permissions?' in url:
                return {'permissions': [{'role': 'owner'}]}
            if '/permissions?' in url:
                if data:
                    query = parse_qs(urlsplit(url).query)
                    self.assertEqual(query['sendNotificationEmail'], ['true'])
                    message = query['emailMessage'][0]
                    self.assertIn('Cal Lab NKW Performance Review', message)
                    self.assertIn('November 2026', message)
                    self.assertIn(file['webViewLink'], message)
                    if data['emailAddress'] == 'second@example.test' and 'mail' in failures:
                        failures.remove('mail')
                        raise HTTPError(url, 403, 'sharing failed', {}, io.BytesIO(
                            b'{"error":{"errors":[{"reason":"invalidSharingRequest"}],"message":"A notification is required for second@example.test"}}'))
                    self.assertEqual(data['role'], 'reader')
                    shared.append(data)
                    return {'id': 'confirmed'}
                return {'permissions': shared}
            if 'generateIds' in url:
                return {'ids': ['reserved']}
            if '/upload/' in url:
                self.assertIn(b'PK', data)
                self.assertEqual(self.client.get('/api/publications/progress', query_string={'key': key}).json['stage'],
                                 'Google Drive upload')
                if 'upload' in failures:
                    failures.remove('upload')
                    raise HTTPError(url, 503, 'upload failed', {}, None)
                return file
            self.assertIn('/reserved?', url)
            if not shared:
                raise HTTPError(url, 404, 'not yet uploaded', {}, None)
            return file

        def publish():
            return self.client.post('/api/publish_slides', data={'period': '2026-11',
                'recipient': ['reader@example.test', 'second@example.test']})

        with patch.dict(os.environ, env), patch.object(self.web.app, 'instance_path', self.tmp.name), \
                patch.object(publisher, '_request', side_effect=api):
            self.assertIn('id="publishSlides"', self.client.get('/?period=2026-11').text)
            key = self.client.post('/api/publications/preview', data={'period': '2026-11'}).json['key']
            self.assertEqual(publish().status_code, 502)
            self.assertFalse(any('sendNotificationEmail' in url for url in calls))
            problem = publish().json
            self.assertTrue(problem['partial'])
            self.assertIn('requires an invitation', problem['message'])
            self.assertNotIn('second@example.test', problem['message'])
            report = self.client.get('/api/publications').json['reports'][0]
            self.assertEqual(report['version'], 1)
            self.assertEqual(report['publisher'], 'test.owner')
            self.assertEqual([e['status'] for e in report['recipients']], ['Shared', 'Failed'])
            with patch.object(self.web, 'generate_monthly_deck', side_effect=AssertionError):
                retry = self.client.post('/api/publications/share',
                                         data={'key': report['key'], 'recipient': 'second@example.test'})
                self.assertEqual(retry.json['link'], file['webViewLink'])
            report = self.client.get('/api/publications').json['reports'][0]
            self.assertEqual([e['status'] for e in report['recipients']], ['Shared', 'Shared'])
            self.assertIn('Failed', [e['status'] for e in report['events']])
            self.assertEqual(self.client.post('/api/publications/preview',
                             data={'period': '2026-11'}).json['key'], report['key'])
            self.assertEqual(self.client.post('/api/publications/share',
                data={'key': report['key'], 'recipient': 'other@example.test'}).status_code, 400)
            self.assertIn('Already published', publish().json['message'])
            self.assertEqual(sum('/upload/' in url for url in calls), 2)
            self.assertEqual(sum('sendNotificationEmail' in url for url in calls), 3)
            self.assertEqual([p['emailAddress'] for p in shared], ['reader@example.test', 'second@example.test'])
            shared.pop()
            result = self.client.post('/api/publications/verify', data={'key': report['key']})
            self.assertTrue(result.json['partial'])
            checked = self.client.get('/api/publications').json['reports'][0]
            self.assertEqual([r['status'] for r in checked['recipients']], ['Verified', 'No direct access'])
            self.assertEqual(sum('sendNotificationEmail' in url for url in calls), 3)
            with self.connection() as db:
                db.execute("UPDATE access_users SET role='manager' WHERE username='test.owner'")
            self.assertEqual(publish().status_code, 403)
            self.assertNotIn('id="publishSlides"', self.client.get('/?period=2026-11').text)
            self.assertNotIn('Export Slides', self.client.get('/?period=2026-11').text)
            self.assertNotIn('Export Slides', self.client.get('/analytics').text)
            for route in ('/export_pptx?period=2026-11', '/export_quarterly_pptx', '/access?view=publishing',
                          '/api/publications', '/api/publications/progress'):
                self.assertEqual(self.client.get(route).status_code, 403, route)
            self.assertTrue(self.client.get('/export_excel?period=2026-11').data.startswith(b'PK'))

    def test_recipient_admin_and_previous_report(self):
        import os
        import json
        import slide_publish as pub
        env = dict(GOOGLE_CLIENT_ID='a', GOOGLE_CLIENT_SECRET='b', GOOGLE_REFRESH_TOKEN='c',
                   DRIVE_FOLDER_ID='folder', SLIDE_RECIPIENTS='original@example.test')
        original = dict(id='old', link='https://drive.google.com/file/d/old/view',
                        published='30 December 2026 19:01 UTC')
        path = '/access?view=publishing'
        with patch.dict(os.environ, env), patch.object(self.web.app, 'instance_path', self.tmp.name):
            with pub.store(self.tmp.name) as db, db:
                db.execute('INSERT INTO reports VALUES(?,?,0)', ('previous', json.dumps(original)))
            self.assertIn('original@example.test', self.client.get(path).text)
            form = dict(action='add', email='ORIGINAL@example.test', name='Duplicate', enabled='on')
            self.assertIn('already on the list', self.client.post(path, data=form, follow_redirects=True).text)
            form.update(email='new@example.test', name='New viewer')
            self.assertEqual(self.client.post(path, data=form).status_code, 302)
            info = dict(id='old', webViewLink=original['link'], name='Cal_Lab_Output_Tracking_Nov_2026.pptx',
                        mimeType=pub.PPTX, parents=['folder'], trashed=False)
            with patch.object(pub, '_request', side_effect=[{'access_token':'mock'}, info, {'permissions':[
                    dict(type='user',role='owner',emailAddress='owner@example.test'),
                    dict(type='user',role='reader',emailAddress='original@example.test')]}]) as requests:
                result = self.client.get('/api/publications').json
                self.assertEqual(requests.call_count, 3)
                self.assertTrue(all('/upload/' not in str(call) and 'sendNotification' not in str(call)
                                    for call in requests.call_args_list))
            old = result['reports'][0]
            self.assertEqual(old['published'], '31 Dec 2026, 03:01 MYT')
            self.assertEqual(old['month'], 'November 2026')
            self.assertEqual(old['recipients'][0]['status'], 'Existing access')
            self.assertEqual(old['publisher'], 'Not recorded')
            new, first = result['recipients']
            self.assertEqual((new['selected'], first['selected']), (0, 1))
            form.update(action='edit', id=new['id'], name='Revised')
            del form['enabled']
            self.client.post(path, data=form)
            self.assertIn('Revised', self.client.get(path).text)
            self.assertEqual(self.client.post('/api/publications/share',
                data={'key':'previous','recipient':'new@example.test'}).status_code, 400)
            self.client.post(path, data={'action':'remove','id':first['id']})
            self.assertEqual(self.client.get('/api/publications').json['recipients'], [])
            self.assertEqual(self.client.get('/api/publications').json['reports'][0], old)
            with pub.store(self.tmp.name) as db, db:
                db.execute('INSERT INTO reports VALUES(?,?,0)', ('revised', json.dumps(dict(original,
                    filename=info['name'], month='November 2026', link='https://drive.google.com/file/d/new/view'))))
                versions = pub.history(db, env)
                self.assertEqual([v['version'] for v in versions], [2, 1])
                self.assertEqual(versions[1]['link'], original['link'])

    def test_archive_acknowledgement_is_scoped_and_once_only(self):
        import json
        import slide_publish as drive
        event = dict(email='viewer@example.test', status='Unconfirmed')
        state = dict(month='November 2024', archive=True, filename='report.pptx', link='unchanged', version=1,
                     published='30 December 2026 12:00 UTC', events=[event])
        with drive.store(self.tmp.name) as db, db:
            db.execute("DELETE FROM migrations WHERE name IN ('archive-owner-202610','archive-manual-access')")
            for key, changes in [('older', {}), ('batch', dict(version=2)), ('station', dict(station='SA')),
                                 ('outside', dict(month='November 2026')),
                                 ('manual', dict(month='October 2026', events=[dict(event, status='No direct access')])),
                                 ('extra', dict(month='December 2024', archive=False,
                                                events=[event, dict(event, email='second@example.test')]))]:
                db.execute('INSERT INTO reports VALUES (?, ?, 0)', (key, json.dumps(dict(state, **changes))))
        with drive.store(self.tmp.name) as db, db:
            rows = {r['key']: json.loads(r['state']) for r in db.execute('SELECT * FROM reports')}
            with patch.object(self.web.app, 'instance_path', self.tmp.name):
                self.assertIn('Verified manually', self.client.get('/publications/archive').text)
            self.assertEqual([e['status'] for e in rows['manual']['events']], ['No direct access', 'Verified manually'])
            self.assertEqual(rows['batch']['events'].pop()['status'], 'Verified manually')
            self.assertEqual(rows['batch'], dict(state, version=2))
            self.assertEqual([e['status'] for e in rows['extra']['events'][2:]], ['Verified manually'] * 2)
            for key in ('station', 'older', 'outside'):
                self.assertEqual(rows[key]['events'], [event])
            db.execute("UPDATE reports SET state=? WHERE key='batch'", (json.dumps(state),))
        with drive.store(self.tmp.name) as db:
            self.assertEqual(json.loads(db.execute("SELECT state FROM reports WHERE key='batch'").fetchone()[0]), state)

    def test_calendar_archive_silent_resume_and_move(self):
        import os
        from urllib.parse import parse_qs, urlsplit
        import slide_publish as drive
        env = dict(GOOGLE_CLIENT_ID='a', GOOGLE_CLIENT_SECRET='b', GOOGLE_REFRESH_TOKEN='c',
                   DRIVE_FOLDER_ID='root', SLIDE_RECIPIENTS='viewer@example.test')
        file = dict(id='report', name='Cal_Lab_Output_Tracking_Nov_2026.pptx', mimeType=drive.PPTX,
                    parents=['month'], trashed=False, webViewLink='https://drive.google.com/file/d/report/view',
                    md5Checksum='original', permissions=[dict(id='a', role='reader')])
        folders, grants, uploads, moves = {}, [], [], []

        def api(url, token=None, data=None, content_type=None, method=None):
            if url.endswith('/token'):
                return {'access_token':'fake'}
            if 'generateIds' in url:
                return {'ids':['report']}
            if url.startswith(drive.DRIVE + '?'):
                if data:
                    self.assertEqual(data['mimeType'], drive.FOLDER)
                    folder = dict(id='year' if data['name']=='2026' else 'month')
                    folders[data['name']] = folder
                    return folder
                query = parse_qs(urlsplit(url).query)['q'][0]
                return {'files':[v for k,v in folders.items() if k in query]}
            if '/permissions?' in url:
                if data:
                    grants.append(parse_qs(urlsplit(url).query))
                    self.assertEqual(data['role'], 'reader')
                    return {'id':'a'}
                return {'permissions':[dict(type='user',role='owner',emailAddress='owner@example.test')]}
            if '/upload/' in url:
                uploads.append(data)
                self.assertIn(b'"parents": ["month"]', data)
                return file
            if method == 'PATCH':
                moves.append(url)
                self.assertIn('removeParents=root',url)
                self.assertIn('addParents=month',url)
                file['parents'] = ['month']
            return dict(file)

        path = '/publications/archive'
        with patch.dict(os.environ, env), patch.object(self.web.app,'instance_path',self.tmp.name), \
                patch.object(drive,'_request',side_effect=api):
            html = self.client.get(path).text
            self.assertIn('November 2024', html)
            self.assertNotIn('October 2024', html)
            form = dict(action='archive',period='2026-11',recipient='viewer@example.test')
            self.assertEqual(self.client.post(path,data=dict(form,period='2024-10')).status_code,400)
            with patch('publication_archive._check',return_value='Review needed'):
                self.assertEqual(self.client.post(path,data=form).json['status'],'Review needed')
                self.assertFalse(uploads)
            with patch('publication_archive._check',return_value='Ready'):
                result = self.client.post(path,data=form).json
                self.assertEqual(result['status'],'Published')
                self.assertEqual(self.client.post(path,data=form).json['status'],'Published')
            self.assertEqual(list(folders), ['2026','11 - November'])
            self.assertEqual(len(uploads),1)
            self.assertEqual(len(grants),1)
            self.assertEqual(grants[0]['sendNotificationEmail'],['false'])
            self.assertNotIn('emailMessage',grants[0])
            file['parents'] = ['root']
            for _ in range(2):
                self.assertEqual(self.client.post(path,data={'action':'organize','key':result['key']}).json['status'],
                                 'Organized')
            self.assertEqual(len(moves),1)
            self.assertEqual(len(grants),1)
            self.assertEqual(self.client.post('/api/publications/verify',data={'key':result['key']}).status_code,200)
            with self.connection() as db:
                db.execute("UPDATE access_users SET role='manager' WHERE username='test.owner'")
            self.assertEqual(self.client.get(path).status_code,403)
            self.assertEqual(self.client.post(path,data=form).status_code,403)

    def test_daily_slide_formatting(self):
        import monthly_layout as layout
        from pptx.util import Pt
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        table = slide.shapes.add_table(6, 8, 0, 0, Pt(500), Pt(120)).table
        for c, raw in enumerate(('8.1', '8.5', '9.6', '0', '', 'PH'), 2):
            table.cell(0, c).text = 'SUN' if c == 7 else 'MON'
            table.cell(2, c).text = raw
            table.cell(3, c).text = '' if c == 4 else '0'
        layout._style_table(table, 'STATION DETAIL', lambda _: False, set())
        self.assertEqual([table.cell(2, c).text for c in range(2, 8)], ['8','9','10','0','','PH'])
        self.assertEqual(table.cell(0, 7).fill.fore_color.rgb, layout.PH_HEADER)
        for c in range(2, 8):
            font = table.cell(3, c).text_frame.paragraphs[0].font
            self.assertEqual(font.bold, c in (2, 3))
            self.assertEqual(font.color.rgb == layout.ZERO, c in (2, 3))
        for cell in table.rows[4].cells:
            self.assertEqual(cell._tc.xpath('./a:tcPr/a:lnT/@w'), [str(Pt(1.5))])

    def test_report_export_menus_and_search_shortcut(self):
        for path in ('/', '/analytics', '/history?mode=engineer&target=1', '/incentives'):
            html = self.client.get(path).text
            self.assertIn('dropdown report-export', html, path)
            self.assertIn('aria-keyshortcuts="Control+k Meta+k"', html, path)
            self.assertIn('id="backToTop"', html, path)

    def test_review_navigation_uses_applied_month_across_fiscal_year(self):
        self.client.get('/?period=2026-11&station=PNA')
        overview = self.client.get('/management?period=2026-10').text
        self.assertIn('href="/?period=2026-10&amp;station=">Dashboard</a>',overview)
        self.assertIn('Department output',self.client.get('/').text)
        health = self.client.get('/data-health?period=2026-10').text
        self.assertIn('quarter=Q4+FY&#39;26#report-coverage',health)
        self.assertIn('href="/publications?period=2026-10&amp;station="',health)
        self.assertIn('href="/?period=2026-11&amp;station=">Dashboard</a>',
                      self.client.get('/analytics?quarter=Q1+FY%2727').text)

    def test_scope_uses_historical_station_and_persists_to_other_reports(self):
        with self.connection() as conn:
            conn.execute("INSERT INTO engineers(id,formal_name,username,station_id,shift_hours,activation_date) VALUES(2,'Another AE','another',?,8,'2026-10-01')",(self.station_b,))
            conn.execute("INSERT INTO attendance(formal_name,day,month,year,raw_status,capped_hours) VALUES('Another AE',1,10,2026,'8',8)")
            conn.execute("INSERT INTO calibrations(cal_by,cal_day,cal_month,cal_year,category,mos) VALUES('another',1,10,2026,'CRD_NEW',1)")
        query = '?period=2026-10&station=Signal+Analyzer'
        html = self.client.get('/'+query).text
        self.assertIn('Station output',html)
        self.assertIn('1/1 AE (',html)
        self.assertNotIn('Another AE',html)
        self.assertIn('Export Slides',html)
        self.assertIn('Station output',self.client.get('/').text)
        self.assertIn('Signal Analyzer',self.client.get('/incentives').text)
        self.assertNotIn('Another AE',self.client.get('/incentives').text)
        self.assertIn('Signal Analyzer Station',self.client.get('/history').text)
        ws = self.sheet('/export_excel'+query)
        self.assertEqual((ws.max_row,ws.cell(2,1).value,ws.cell(2,3).value),(2,'Signal Analyzer',4))
        deck = Presentation(io.BytesIO(self.client.get('/export_pptx'+query).data))
        self.assertEqual(len(deck.slides),2)
        text = ' '.join(shape.text for slide in deck.slides for shape in slide.shapes if shape.has_text_frame)
        self.assertIn('SIGNAL ANALYZER',text)
        self.assertNotIn('PNA',text)
        self.assertIn('Another AE', self.client.get('/?station=').text)
        self.assertEqual(self.client.get('/export_excel?period=2026-11&station=NoSuchStation').status_code,404)

    def test_training_scope_does_not_change_assessed_totals(self):
        trainees = [dict(id=i, name=name, station=station, units=5, hours=20,
                         intervals=[], active_from=[], new_hire=True) for i,name,station in
                    [(2,'Learner A','Signal Analyzer'),(3,'Learner B','PNA')]]
        with patch.object(self.web,'dashboard_training',return_value=trainees):
            html = self.client.get('/?period=2026-11&station=PNA').text
            self.assertIn('Learner B',html)
            self.assertNotIn('Learner A',html)
            self.assertIn('1/1 AE (',html)
            html = self.client.get('/?station=Signal+Analyzer').text
            self.assertIn('Learner A',html)
            self.assertNotIn('Learner B',html)
            self.assertNotIn('/export_pptx?',html)

    def close_november(self):
        from datetime import date
        with patch('monthly_review.date') as today:
            today.today.return_value = date(2027, 1, 2)
            html = self.client.get('/data-health?period=2026-11').text
            form = dict(period='2026-11', status='Open', note='Reviewed by owner', action='close',
                        sources='yes', quality='yes', exceptions='yes',
                        digest=re.search(r'name="digest" value="([0-9a-f]+)"', html)[1])
            self.assertEqual(self.client.post('/data-health', data=form).status_code, 302)

    def history_preview(self, rejections=False):
        from datetime import date
        book = io.BytesIO()
        pd.DataFrame([
            dict(CalBy='test.ae', CalDate='2026-10-12', Category='CRD_NEW', MOS=0),
            dict(CalBy='test.ae', CalDate='2026-10-14', **{'Failed Date':'2026-11-02'},
                 Category='CRD_NEW', MOS=0)]).to_excel(book, index=False)
        data = {'calibration_file': (io.BytesIO(book.getvalue()), 'past.xlsx')}
        if rejections:
            errors = io.BytesIO()
            pd.DataFrame([{'CalBy':'test.ae', 'Approved/Reject Date':f'2026-{m}-02',
                           'Status':'Approved'} for m in (10,11)]).to_excel(errors, index=False)
            data['rejection_file'] = (io.BytesIO(errors.getvalue()), 'errors.xlsx')
        with patch.object(self.web, 'date', wraps=date) as today:
            today.today.return_value = date(2027, 1, 1)
            html = self.client.post('/upload/inspect', data=data).text
        self.assertIn('Update historical records silently', html)
        self.assertEqual(html.count('name="import_month" value='), 2)
        return dict(preview_token=re.search(r'name="preview_token" value="(\w+)"', html)[1],
                    choose_months='yes', import_month='2026-11', silent_history='yes')

    def historical_save(self, form, month=12):
        from datetime import date
        with patch.object(self.web, 'date', wraps=date) as today:
            today.today.return_value = date(2026, month, 15)
            return self.client.post('/upload/confirm', data=form)

    def test_history_silent_selection_backup_and_closure(self):
        import gzip
        import json
        self.close_november()
        form = self.history_preview(rejections=True)
        response = self.historical_save(form)
        self.assertEqual(response.location, '/')
        with self.connection() as c:
            self.assertEqual(c.execute('SELECT cal_month, COUNT(*) FROM calibrations GROUP BY cal_month').fetchall(),
                             [(10,4), (11,1)])
            self.assertEqual(c.execute('SELECT month, mistakes FROM quality_logs').fetchall(), [(10,1)])
            self.assertEqual(c.execute('SELECT COUNT(*) FROM import_receipts').fetchone()[0], 0)
            self.assertEqual(c.execute('SELECT period,note FROM month_closing').fetchall(),
                             [('2026-11','Reviewed by owner')])
            log = c.execute("SELECT period,detail FROM workspace_events WHERE subject='Silent historical update'").fetchone()
            self.assertEqual(log[0], '2026-11')
        backup, = Path(self.tmp.name, 'instance', 'import-backups').glob('*.gz')
        self.assertIn(backup.name, log[1])
        with gzip.open(backup, 'rt') as f:
            saved = [json.loads(line) for line in f]
        self.assertEqual([r['cal_month'] for r in saved if 'cal_month' in r], [11]*4)
        self.assertIn('value="Closed"', self.client.get('/data-health?period=2026-11').text)
        self.assertNotIn('Sources changed since closing', self.client.get('/?period=2026-11').text)
        with self.connection() as c:
            c.execute("UPDATE calibrations SET model_id='CHANGED' WHERE cal_month=11")
        self.assertIn('Review again', self.client.get('/data-health?period=2026-11').text)
        self.assertEqual(self.historical_save(dict(preview_token=self.inspect_cal(7), import_month='2026-11',
                                                   silent_history='yes')).location, '/')
        self.assertIn('Review again', self.client.get('/data-health?period=2026-11').text)

    def test_history_preserves_legacy_closure_and_leaves_open_month_open(self):
        self.close_november()
        ctx = self.web.monthly_dashboard_context('2026-11', daily=False)
        with self.connection() as c:
            digest = self.web.monthly_review._legacy_check(c, ctx, self.web.dashboard_checks(ctx, ''))[1]
            c.execute('UPDATE month_closing SET source_digest=?', (digest,))
        form = self.history_preview()
        form['import_month'] = ['2026-10', '2026-11']
        self.assertEqual(self.historical_save(form).location, '/')
        self.assertIn('value="Closed"', self.client.get('/data-health?period=2026-11').text)
        with self.connection() as c:
            self.assertEqual(c.execute('SELECT period FROM month_closing').fetchall(), [('2026-11',)])
            self.assertEqual(c.execute('SELECT COUNT(*) FROM calibrations').fetchone()[0], 2)

    def test_history_failures_are_atomic(self):
        self.close_november()
        before = self.snapshot()
        for changes in ({'import_month':[]}, {'import_month':'2024-09'}, {'mute_username':'foreign'}):
            self.assertEqual(self.historical_save(dict(self.history_preview(), **changes)).location, '/upload')
        self.assertEqual(self.historical_save(self.history_preview(), month=11).location, '/upload')
        with patch('import_previews.backup_sources', side_effect=OSError('no space')):
            self.assertEqual(self.historical_save(self.history_preview()).location, '/upload')
        events = self.web.activity_log.log_event
        def fail_after_update(conn, kind, subject, *args):
            if subject == 'Silent historical update':
                raise ValueError('unable to log completed verification')
            return events(conn, kind, subject, *args)

        with patch.object(self.web.activity_log, 'log_event', side_effect=fail_after_update) as log:
            self.assertEqual(self.historical_save(self.history_preview()).location, '/upload')
            self.assertEqual(log.call_args.args[2], 'Silent historical update')
        self.assertEqual(before, self.snapshot())
        with self.connection() as c:
            self.assertEqual(c.execute("SELECT COUNT(*) FROM workspace_events WHERE kind='Imports'").fetchone()[0], 0)
        self.assertIn('value="Closed"', self.client.get('/data-health?period=2026-11').text)

    def test_history_only_flags_models_during_assessed_service(self):
        with self.connection() as c:
            c.execute("UPDATE engineers SET joined_date='2026-11-02' WHERE id=1")
            c.execute("UPDATE calibrations SET model_id='BEFORE-JOIN'")
            c.execute("""INSERT INTO calibrations(cal_by,cal_year,cal_month,cal_day,model_id)
                         VALUES('test.ae',2026,11,3,'AFTER-JOIN')""")
        for path in ('/analytics?quarter=Q1+FY%2727', '/data-health?period=2026-11', '/?period=2026-11'):
            html = self.client.get(path).text
            self.assertIn('AFTER-JOIN', html, path)
            self.assertNotIn('BEFORE-JOIN', html, path)

    def test_history_regular_import_and_unrelated_rows(self):
        with self.connection() as c:
            c.execute("UPDATE calibrations SET model_id='TRACKED'")
            c.execute("INSERT OR REPLACE INTO model_groups(model_id,group_name) VALUES ('TRACKED','CSG')")
        self.close_november()
        with self.connection() as c:
            c.execute("INSERT INTO calibrations(cal_by,cal_year,cal_month,cal_day,model_id) VALUES('other',2026,11,2,'EXT')")
            c.execute("INSERT INTO attendance(formal_name,year,month,day) VALUES('Other',2026,11,2)")
            c.execute("INSERT OR REPLACE INTO model_groups(model_id,group_name) VALUES ('EXT','Outside')")
        html = self.client.get('/data-health?period=2026-11').text
        self.assertIn('value="Closed"', html)
        self.assertIn('Unmapped models <b>0</b>', html)
        self.assertNotIn('Segment report exclusions', self.client.get("/analytics?quarter=Q1+FY%2727").text)
        form = self.history_preview()
        del form['silent_history']
        self.assertEqual(self.historical_save(form).location, '/')
        self.assertIn('Review again', self.client.get('/data-health?period=2026-11').text)

    def inspect_cal(self, day):
        stream = io.BytesIO()
        pd.DataFrame([dict(CalBy='test.ae',CalDate=f'2026-11-{day:02d}',Category='CRD_NEW',MOS=0)]).to_excel(stream,index=False)
        stream.seek(0)
        response = self.client.post('/upload/inspect',data={'calibration_file':(stream,'cal.xlsx')})
        self.assertEqual(response.status_code,200)
        return re.search(r'name="preview_token" value="(\w+)"',response.text)[1]

    def test_preflight_compares_sources_and_detects_only_saved_duplicate(self):
        book=io.BytesIO()
        pd.DataFrame([dict(CalBy='test.ae',CalDate='2026-11-12',Category='CRD_NEW',MOS=1)]).to_excel(book,index=False)
        def inspect():
            return self.client.post('/upload/inspect',data={
                'calibration_file':(io.BytesIO(book.getvalue()),'new.xlsx')}).text
        first=inspect()
        self.assertIn('What will change',first)
        self.assertIn('<td>4</td><td>1</td><td>-3</td>',first)
        second=inspect()
        self.assertNotIn('Identical file imported',second)
        token=re.search(r'name="preview_token" value="(\w+)"',second)[1]
        result=self.client.post('/upload/confirm',data={'preview_token':token},follow_redirects=True)
        self.assertIn('Review imported months',result.text)
        self.assertIn('Identical file imported',inspect())

    def test_activity_date_range_uses_malaysian_local_day(self):
        with self.connection() as conn:
            conn.execute("""INSERT INTO workspace_events(kind,actor,subject,period,detail,created_at)
                VALUES ('Imports','owner','Overnight','2026-11','Imported','2026-11-30 18:01:00')""")
        self.assertNotIn('Overnight',self.client.get('/activity?until=2026-11-30').text)
        self.assertIn('Overnight',self.client.get('/activity?since=2026-12-01&until=2026-12-01').text)
        self.assertEqual(self.client.get('/activity?since=2026-12-01&until=2026-11-01').status_code,400)

    def test_stale_cancel_confirm_replay_and_tamper(self):
        before = self.snapshot()
        old = self.inspect_cal(5)
        new = self.inspect_cal(7)
        self.client.post('/upload/cancel?preview_token='+old)
        self.client.post('/upload/confirm', data={'preview_token':old})
        self.assertEqual(before,self.snapshot())
        response = self.client.post('/upload/confirm',data={'preview_token':new})
        self.assertEqual(response.location,'/')
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT cal_day FROM calibrations WHERE cal_month=11').fetchall(),[(7,)])
        self.assertEqual(self.client.post('/upload/confirm',data={'preview_token':new}).location,'/upload')
        before = self.snapshot()
        token = self.inspect_cal(9)
        Path(self.tmp.name,f'preview-{token}-cal.xlsx').write_bytes(b'changed')
        self.assertEqual(self.client.post('/upload/confirm',data={'preview_token':token}).location,'/upload')
        self.assertEqual(before,self.snapshot())

    def test_preview_discloses_all_months_even_with_no_rejections(self):
        stream = io.BytesIO()
        pd.DataFrame([{'Approved/Reject Date': f'2026-{month}-02', 'Status':'Approved', 'CalBy':'test.ae'}
                      for month in (10,11)]).to_excel(stream,index=False)
        stream.seek(0)
        response = self.client.post('/upload/inspect',data={'rejection_file':(stream,'rej.xlsx')})
        self.assertEqual(response.status_code,200)
        self.assertIn('October 2026, November 2026',response.text)

    def test_mutes_belong_to_the_reviewed_import_and_commit_with_it(self):
        book = io.BytesIO()
        pd.DataFrame([dict(CalBy='External.AE',CalDate='2026-11-02',Category='CRD_NEW',MOS=1)]).to_excel(book,index=False)
        def preview():
            html = self.client.post('/upload/inspect',data={
                'calibration_file':(io.BytesIO(book.getvalue()),'cal.xlsx')}).text
            self.assertIn('name="mute_username" value="external.ae"',html)
            return re.search(r'name="preview_token" value="(\w+)"',html)[1]

        before = self.snapshot()
        self.client.post('/upload/cancel?preview_token='+preview())
        self.client.post('/upload/confirm',data={'preview_token':preview(),'mute_username':'not.in.preview'})
        with patch.object(self.web,'ingest_calibrations',side_effect=ValueError('failed')):
            self.client.post('/upload/confirm',data={'preview_token':preview(),'mute_username':'external.ae'})
        self.assertEqual(self.snapshot(),before)
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT username FROM ignored_technicians').fetchall(),[])
        result = self.client.post('/upload/confirm',data={'preview_token':preview(),'mute_username':'external.ae'})
        self.assertEqual(result.location,'/')
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT username FROM ignored_technicians').fetchall(),[('external.ae',)])

    def test_preview_is_bound_to_session_and_expires(self):
        token = self.inspect_cal(6)
        before = self.snapshot()
        with self.connection() as conn:
            conn.execute("UPDATE import_previews SET owner='other'")
        self.assertEqual(self.client.post('/upload/confirm',data={'preview_token':token}).location,'/upload')
        with self.connection() as conn:
            self.assertEqual(conn.execute('SELECT COUNT(*) FROM import_previews').fetchone()[0],1)
        token = self.inspect_cal(9)
        with self.connection() as conn:
            conn.execute('UPDATE import_previews SET expires=0')
        self.assertEqual(self.client.post('/upload/confirm',data={'preview_token':token}).location,'/upload')
        self.assertEqual(before,self.snapshot())
