import io
import json
from datetime import date
from unittest.mock import patch
import openpyxl
from pptx import Presentation
import test_regressions
from reporting_policy import (PeriodRoster, record_flag_change, engineer_tracked, station_active, report_eligible)


class ReportingPolicyTests(test_regressions.RegressionTests):
    def test_batch_lookup_matches_individual_checks_after_transfers_and_flag_changes(self):
        with self.connection() as conn:
            record_flag_change(conn,'station',self.station_b,1,0,date(2026,10,31))
            record_flag_change(conn,'engineer',1,1,0,date(2026,12,31))
            roster=PeriodRoster(conn)
            for y,m in [(2026,9),(2026,10),(2026,11),(2026,12),(2027,1)]:
                self.assertEqual(roster.tracked(1,y,m),engineer_tracked(conn,1,y,m))
                self.assertEqual(roster.eligible(1,y,m),report_eligible(conn,1,y,m))
            self.assertEqual(roster.station(1,2026,10),self.station_a)
            self.assertEqual(roster.station(1,2026,11),self.station_b)

    def quarter(self):
        conn=self.web.get_db()
        try:
            return self.web.calculate_quarterly_engine(conn,"Q1 FY'27")
        finally:
            conn.close()

    def dashboard_context(self,period="2026-11"):
        with self.web.app.test_request_context("/",query_string={"period":period}):
            with patch.object(self.web,"render_template",side_effect=lambda _,**context:context):
                return self.web.dashboard()

    def seed_models(self):
        with self.connection() as conn:
            ids=[r[0] for r in conn.execute("SELECT id FROM calibrations WHERE cal_month=11 ORDER BY id")]
            for key,model in zip(ids,["KNOWN","UNMAPPED","","MECONLY"]):
                conn.execute("UPDATE calibrations SET model_id=? WHERE id=?",(model,key))
            conn.execute("INSERT INTO model_groups (model_id,group_name) VALUES ('KNOWN','CSG')")
            conn.execute("INSERT INTO model_groups (model_id,group_name) VALUES ('MECONLY','MEC Lab')")
            for model in ["UNMAPPED",""]:
                conn.execute("INSERT INTO rejection_logs (model_id,cal_by,reject_year,reject_month,reject_date) VALUES (?,'test.ae',2026,11,'2026-11-01')",(model,))

    def disable_tracking(self):
        with patch("reporting_policy.date") as clock:
            clock.today.return_value=date(2026,12,9)
            result=self.client.post("/team/edit_member",data={
                "eng_id":"1","formal_name":"Test Engineer","username":"test.ae",
                "shift_hours":"8","activation_date":"2026-10-01","station_id":str(self.station_b)
            })
        self.assertEqual(result.status_code,302)

    def disable_station(self):
        with self.connection() as conn:
            group = conn.execute("SELECT group_name FROM stations WHERE id=?", (self.station_b,)).fetchone()[0]
        with patch("reporting_policy.date") as clock:
            clock.today.return_value=date(2026,12,9)
            response=self.client.post("/team",data={
                "action":"update_stations","station_id":str(self.station_b),
                f"name_{self.station_b}":"PNA",f"group_{self.station_b}":group,
                f"order_{self.station_b}":"2",f"target_{self.station_b}":"2.5"
            })
        self.assertEqual(response.status_code,302)

    def test_fractional_days_and_fiscal_quarters_are_preserved(self):
        result=self.dashboard_context()["summary"][0]
        self.assertEqual(result["pi"],3.2)  # 4 / (10 / 8), not 4 / rounded days.
        from pptx_generator import quarter_months_for_key, get_keysight_fiscal_info
        for q, months in enumerate(((11,12,1), (2,3,4), (5,6,7), (8,9,10)), 1):
            key = f"Q{q} FY'26"
            dates = [(2025 if m >= 11 else 2026, m) for m in months]
            self.assertEqual(quarter_months_for_key(key), dates)
            for year, month in dates:
                for fiscal in (self.web.get_keysight_fiscal_info, get_keysight_fiscal_info):
                    self.assertEqual(fiscal(year, month), (f"Q{q}", 2026, key))

    def test_unmapped_blank_and_outside_groups_are_disclosed(self):
        self.seed_models()
        before=self.snapshot()
        groups,overall,cal_rows,labor,excluded,_=self.quarter()
        self.assertEqual(overall["volume"],1)
        self.assertEqual(overall["errors"],0)  # Unknown rejections no longer guessed into a station group.
        self.assertEqual(excluded["calibrations"],3)
        self.assertEqual(excluded["rejections"],2)
        self.assertEqual({r["model_id"] for r in excluded["rows"]},{"UNMAPPED","(blank Model ID)","MECONLY"})
        self.assertEqual(len(cal_rows),1)
        self.assertEqual(self.dashboard_context()["summary"][0]["total_units"],4)
        self.assertEqual(before,self.snapshot())
        html=self.client.get("/analytics?quarter=Q1%20FY%2727").get_data(as_text=True)
        self.assertIn("Segment report exclusions",html)
        self.assertIn("(blank Model ID)",html)

    def test_mapping_later_restores_units_without_reimport(self):
        self.seed_models()
        before=self.dashboard_context()["summary"][0]["total_units"]
        with self.connection() as conn:
            conn.execute("INSERT OR REPLACE INTO model_groups (model_id,group_name) VALUES ('UNMAPPED','CSG')")
        _,overall,_,_,excluded,_=self.quarter()
        self.assertEqual(overall["volume"],2)
        self.assertEqual(excluded["calibrations"],2)
        self.assertEqual(excluded["rejections"],1)
        self.assertEqual(self.dashboard_context()["summary"][0]["total_units"],before)

    def test_untracking_preserves_dashboard_and_history(self):
        before=self.dashboard_context()["summary"]
        self.disable_tracking()
        self.assertEqual(self.dashboard_context()["summary"],before)
        context=self.history_context(mode="engineer",target=1)
        self.assertEqual(len(context["ledger"]),2)
        with self.connection() as conn:
            self.assertTrue(engineer_tracked(conn,1,2026,10))
            self.assertTrue(engineer_tracked(conn,1,2026,12))
            self.assertFalse(engineer_tracked(conn,1,2027,1))
            self.assertEqual(conn.execute("SELECT track_performance FROM engineers WHERE id=1").fetchone()[0],0)

    def test_station_deactivation_preserves_prior_months(self):
        self.seed_models()
        before=self.dashboard_context()["summary"]
        grouped_before=self.quarter()
        self.disable_station()
        self.assertEqual(self.dashboard_context()["summary"],before)
        self.assertEqual(self.quarter(),grouped_before)
        ctx=self.history_context(mode="station",target="PNA")
        self.assertTrue(ctx["station_peers_ledger"])
        with self.connection() as conn:
            self.assertTrue(station_active(conn,self.station_b,2026,11))
            self.assertFalse(station_active(conn,self.station_b,2027,1))
            self.assertFalse(report_eligible(conn,1,2027,1))

    def test_past_exports_survive_both_flag_changes(self):
        self.seed_models()
        before=self.client.get("/export_excel?period=2026-11")
        old=openpyxl.load_workbook(io.BytesIO(before.data),data_only=True)
        ppt_before=Presentation(io.BytesIO(self.client.get("/export_pptx?period=2026-11").data))
        self.disable_tracking()
        self.disable_station()
        after=self.client.get("/export_excel?period=2026-11")
        new=openpyxl.load_workbook(io.BytesIO(after.data),data_only=True)
        for name in old.sheetnames:
            self.assertEqual(list(old[name].values),list(new[name].values))
        ppt_after=Presentation(io.BytesIO(self.client.get("/export_pptx?period=2026-11").data))
        def texts(prs):
            return [cell.text for slide in prs.slides for shape in slide.shapes if shape.has_table
                    for row in shape.table.rows for cell in row.cells]
        self.assertEqual(texts(ppt_before),texts(ppt_after))
        response=self.client.get("/export_quarterly_data?quarter=Q1%20FY%2727")
        book=openpyxl.load_workbook(io.BytesIO(response.data),data_only=True)
        rows=list(book["Excluded Model Records"].values)
        self.assertEqual(rows[-1],("TOTAL",3,2))
        self.assertEqual(self.client.get("/export_quarterly_pptx?quarter=Q1%20FY%2727").status_code,200)

    def test_monthly_excel_eligibility_uses_reporting_month_station(self):
        # This AE was at Signal Analyzer in October, then PNA in November.
        for old_active, current_active in ((1, 0), (0, 1)):
            with self.subTest(old_active=old_active, current_active=current_active):
                with self.connection() as conn:
                    conn.execute("UPDATE stations SET is_active=? WHERE id=?", (old_active, self.station_a))
                    conn.execute("UPDATE stations SET is_active=? WHERE id=?", (current_active, self.station_b))
                for month, expected in ((10, old_active), (11, current_active)):
                    response = self.client.get(f"/export_excel?period=2026-{month}")
                    self.assertEqual(response.status_code, 200)
                    book = openpyxl.load_workbook(io.BytesIO(response.data), data_only=True)
                    for name in ("P.I. & Quality Summary", "TAT Compliance"):
                        names = [row[1] for row in list(book[name].values)[1:]]
                        self.assertEqual("Test Engineer" in names, bool(expected))

    def test_repeated_toggles_and_year_boundary(self):
        with self.connection() as conn:
            record_flag_change(conn,"engineer",1,1,0,today=date(2026,12,31))
            conn.execute("UPDATE engineers SET track_performance=0 WHERE id=1")
            record_flag_change(conn,"engineer",1,0,1,today=date(2026,12,31))
            conn.execute("UPDATE engineers SET track_performance=1 WHERE id=1")
            self.assertTrue(engineer_tracked(conn,1,2026,12))
            self.assertTrue(engineer_tracked(conn,1,2027,1))
            self.assertEqual(conn.execute("SELECT COUNT(*) FROM reporting_flag_history").fetchone()[0],2)

    def test_new_month_uses_disabled_state_without_removing_old_months(self):
        self.disable_tracking()
        with self.connection() as conn:
            conn.execute("INSERT INTO attendance (formal_name,day,month,year,raw_status,actual_hours,capped_hours) VALUES ('Test Engineer',1,1,2027,'8',8,8)")
            conn.execute("INSERT INTO calibrations (cal_by,cal_day,cal_month,cal_year,cal_date,model_id,category,mos) VALUES ('test.ae',1,1,2027,'2027-01-01','KNOWN','CRD_ETE',1)")
        self.assertEqual(len(self.dashboard_context()["summary"]),1)
        self.assertEqual(self.dashboard_context("2027-01")["summary"],[])
