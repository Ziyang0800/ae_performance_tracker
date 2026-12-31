import ast
import io
import json
from pathlib import Path
import sqlite3
import zipfile
from html.parser import HTMLParser

import openpyxl
from pptx import Presentation
import test_regressions
from display_settings import show_working_hours


class Tables(HTMLParser):
    def __init__(self, html):
        super().__init__()
        self.tables = []
        self.current = None
        self.row = None
        self.cell = None
        self.feed(html)

    def handle_starttag(self, tag, attrs):
        if tag == "table":
            self.current = []
            self.tables.append((dict(attrs).get("id"), self.current))
        elif self.current is not None and tag == "tr":
            self.row = []
            self.current.append(self.row)
        elif self.current is not None and tag in ("th", "td"):
            self.cell = []
            if self.row is not None:
                self.row.append(self.cell)

    def handle_data(self, data):
        if self.cell is not None:
            self.cell.append(data)

    def handle_endtag(self, tag):
        if tag in ("th", "td"):
            self.cell = None
        elif tag == "table":
            self.current = self.row = self.cell = None

    def get(self, name):
        table = next(rows for key, rows in self.tables if key == name)
        return [[" ".join("".join(cell).split()) for cell in row] for row in table]


class DisplaySettingsTests(test_regressions.RegressionTests):
    def set_display(self, shown):
        response = self.client.post("/team", data={
            "action": "update_display_settings", "show_working_hours": str(int(shown))
        })
        self.assertEqual(response.status_code, 302)

    def excel(self, route):
        response = self.client.get(route)
        self.assertEqual(response.status_code, 200)
        return openpyxl.load_workbook(io.BytesIO(response.data), data_only=False)

    def pptx(self, route):
        response = self.client.get(route)
        self.assertEqual(response.status_code, 200)
        return response.data, Presentation(io.BytesIO(response.data))

    def presentation_text(self, presentation):
        text = []
        for slide in presentation.slides:
            for shape in slide.shapes:
                if shape.has_table:
                    text.extend(cell.text for row in shape.table.rows for cell in row.cells)
                elif shape.has_text_frame:
                    text.append(shape.text)
        return "\n".join(text)

    def test_default_visibility_and_persistent_setting(self):
        before = self.snapshot()
        with self.connection() as conn:
            self.assertTrue(show_working_hours(conn))
        self.set_display(False)
        with self.connection() as conn:
            self.assertFalse(show_working_hours(conn))
        other = self.web.app.test_client()
        other.set_cookie('ae_access', self.client.get_cookie('ae_access').value)
        self.assertIn(b'value="0" selected', other.get("/team").data)
        self.assertEqual(before, self.snapshot())
        self.set_display(True)
        with self.connection() as conn:
            self.assertTrue(show_working_hours(conn))
        self.assertEqual(before, self.snapshot())

    def test_invalid_setting_does_not_change_visibility(self):
        self.set_display(False)
        response = self.client.post("/team", data={"action": "update_display_settings", "show_working_hours": "invalid"})
        self.assertEqual(response.status_code, 302)
        with self.connection() as conn:
            self.assertFalse(show_working_hours(conn))

    def test_dashboard_columns_rows_sorting_and_kpis(self):
        shown_html = self.client.get("/?period=2026-11").get_data(as_text=True)
        self.assertNotIn('data-type="output"', shown_html)
        shown_html += self.client.get("/?period=2026-11&panel=daily").get_data(as_text=True)
        shown = Tables(shown_html).get("piSummaryTable")
        self.assertIn("Working Hours", shown[0][5])
        self.assertIn('data-type="hours"', shown_html)
        self.set_display(False)
        hidden_html = self.client.get("/?period=2026-11").get_data(as_text=True)
        self.assertNotIn('data-type="output"', hidden_html)
        hidden_html += self.client.get("/?period=2026-11&panel=daily").get_data(as_text=True)
        hidden = Tables(hidden_html).get("piSummaryTable")
        self.assertEqual(hidden[0], [label.replace(" ⬍", "") if i in (5, 7) else label
                                     for i, label in enumerate(shown[0])])
        self.assertEqual(hidden[1:], [["Hidden" if i in (5, 7) else value for i, value in enumerate(row)]
                                      for row in shown[1:]])
        self.assertNotIn('data-type="hours"', hidden_html)
        self.assertIn("sortTable('piSummaryTable', 9, true)", hidden_html)
        self.assertNotIn("sortTable('piSummaryTable', 7, true)", hidden_html)
        self.assertIn("Export Slides", hidden_html)
        self.assertNotIn("Includes hours", hidden_html)
        matrix = Tables(hidden_html).get(None)
        self.assertEqual(matrix[-2][1:], ["Hours", "Hidden"])
        self.assertIn('colspan="31"', hidden_html)
        self.assertEqual(matrix[-1], Tables(shown_html).get(None)[-1])
        self.set_display(True)
        self.assertEqual(shown, Tables(self.client.get("/?period=2026-11").get_data(as_text=True)).get("piSummaryTable"))

    def test_engineer_station_history_and_print_markup(self):
        shown = Tables(self.client.get("/history?mode=engineer&target=1").get_data(as_text=True)).get("careerLedgerTable")
        self.set_display(False)
        hidden = Tables(self.client.get("/history?mode=engineer&target=1").get_data(as_text=True)).get("careerLedgerTable")
        self.assertEqual([[v for i,v in enumerate(row) if i not in (3,4)] for row in shown], hidden)
        response = self.client.get("/history?mode=station&target=PNA")
        self.assertEqual(response.status_code, 200)
        tables = Tables(response.get_data(as_text=True))
        for _, rows in tables.tables:
            if rows:
                headings = " ".join("".join(c) for c in rows[0])
                self.assertNotIn("Working Hours", headings)
                self.assertNotIn("Equiv. Days", headings)

    def test_monthly_excel_removes_cells_and_preserves_other_values(self):
        shown=self.excel("/export_excel?period=2026-11")
        self.set_display(False)
        hidden=self.excel("/export_excel?period=2026-11")
        expected=[[v for i,v in enumerate(row) if i not in (5,7)] for row in shown.worksheets[0].values]
        self.assertEqual(expected,list(map(list,hidden.worksheets[0].values)))
        self.assertEqual(list(shown.worksheets[1].values),list(hidden.worksheets[1].values))
        self.assertNotIn("Total Hours",list(hidden.worksheets[0].values)[0])
        self.assertEqual(hidden.worksheets[0].max_column,8)

    def test_quarterly_and_full_year_excel_omit_labor_sheet(self):
        for quarter in ["Q1 FY'27","FULL_FY_2027"]:
            self.set_display(True)
            shown=self.excel("/export_quarterly_data?quarter="+quarter)
            self.assertIn("Labor & Working Days",shown.sheetnames)
            self.set_display(False)
            hidden=self.excel("/export_quarterly_data?quarter="+quarter)
            self.assertNotIn("Labor & Working Days",hidden.sheetnames)
            for name in hidden.sheetnames:
                self.assertEqual(list(shown[name].values),list(hidden[name].values))

    def test_solid_report_backgrounds_and_native_quarterly_charts(self):
        from pptx.enum.dml import MSO_FILL
        for route in ("/export_pptx?period=2026-11", "/export_quarterly_pptx?quarter=Q1%20FY%2727"):
            _, deck = self.pptx(route)
            charts = []
            for index, slide in enumerate(deck.slides):
                self.assertEqual(slide.background.fill.type, MSO_FILL.SOLID)
                for shape in slide.shapes:
                    if shape.has_text_frame:
                        cover = 'quarterly' in route and index == 0 and shape.text
                        self.assertEqual(shape.fill.type, MSO_FILL.BACKGROUND if cover else MSO_FILL.SOLID)
                    if shape.has_table:
                        for cell in shape.table.iter_cells():
                            self.assertEqual(cell.fill.type, MSO_FILL.SOLID)
                    if shape.has_chart:
                        chart = shape.chart
                        charts.append(chart)
                        for path in ('./c:spPr', './c:chart/c:plotArea/c:spPr'):
                            self.assertTrue(chart._element.xpath(path + '/a:solidFill/a:srgbClr'))
                            self.assertFalse(chart._element.xpath(path + '/a:noFill'))
                            self.assertFalse(chart._element.xpath(path + '//a:alpha'))
            self.assertTrue(charts)
            if 'quarterly' in route:
                self.assertEqual(len(charts), 3)
                for chart in charts:
                    self.assertEqual([len(plot.series) for plot in chart.plots], [3, 1])

    def test_monthly_and_quarterly_pptx_ignore_dashboard_visibility(self):
        with self.connection() as conn:
            conn.execute("UPDATE kpi_configs SET target_value=99 WHERE kpi_key='pi'")
            conn.execute("UPDATE engineers SET custom_target_pi=99 WHERE id=1")
        for route,label in [("/export_pptx?period=2026-11","Working Hrs"),("/export_quarterly_pptx?quarter=Q1%20FY%2727","EFF. DAYS")]:
            self.set_display(True)
            shown_bytes,shown=self.pptx(route)
            if route.startswith("/export_pptx?"):
                self.assertIn(label,self.presentation_text(shown),route)
            else:
                # The requested quarterly PI justification removal also removes
                # its equivalent-days column, regardless of the visibility setting.
                self.assertNotIn(label,self.presentation_text(shown),route)
            self.set_display(False)
            hidden_bytes,hidden=self.pptx(route)
            self.assertEqual(self.presentation_text(shown), self.presentation_text(hidden), route)
            if route.startswith("/export_pptx?"):
                hour_rows = [row for slide in hidden.slides for shape in slide.shapes if shape.has_table
                             for row in shape.table.rows if len(row.cells) > 2 and row.cells[1].text == "Working Hrs"]
                self.assertEqual(hour_rows[0].cells[2].text, "10")
            self.assertEqual(len(shown.slides),len(hidden.slides))
            with zipfile.ZipFile(io.BytesIO(shown_bytes)) as a, zipfile.ZipFile(io.BytesIO(hidden_bytes)) as b:
                charts=[n for n in a.namelist() if n.startswith("ppt/charts/chart") and n.endswith(".xml")]
                self.assertTrue(charts)
                for name in charts:
                    self.assertEqual(a.read(name),b.read(name),name)

    def test_baseline_fiscal_calendar_and_working_day_calculations(self):
        baseline=Path(__file__).parents[1]/"baseline.json"
        if not baseline.exists():
            self.skipTest("Baseline source available only in the packaged verification workspace")
        original=json.loads(baseline.read_text(encoding="utf-8"))["app.py"]
        current=(Path(__file__).parents[1]/"app.py").read_text(encoding="utf-8")
        def nodes(text):
            return {n.name:ast.dump(n,include_attributes=False) for n in ast.parse(text).body if isinstance(n,ast.FunctionDef)}
        a,b=nodes(original),nodes(current)
        # The output editor now reviews source units. The fiscal calendar stays fixed.
        for name in ("get_keysight_fiscal_info", "is_working_day_status"):
            self.assertEqual(a[name],b[name],name)
