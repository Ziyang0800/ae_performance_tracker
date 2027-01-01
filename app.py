from tat_adjustments import init_adjustments, register as register_tat_adjustments
from pi_targets import init_targets, station_target, individual_target, register as register_targets
from incentives import register as register_incentives
from access_control import init_access, register_access
from staff_visibility import dashboard_training
from team_workspace import workspace_data, register as register_team_workspace
from staff_lifecycle import init_lifecycle, reporting_views, QualityReviewRequired
from flask import g, Flask, render_template, request, redirect, url_for, flash, send_file, jsonify, session, abort
import secrets
import import_previews
import report_corrections
import monthly_insights
import report_cache
import monthly_review
from contextlib import closing
import activity_log
import sqlite3
from tat_exceptions import init_rules, with_tat_status, visible_rule, save_rule, annotate_export
from reporting_policy import (PeriodRoster, init_history, engineer_tracked, report_eligible, station_active, keep_engineers,
                              keep_stations, record_flag_change, filter_period_rows, model_exclusions, model_review_scope)

import pandas as pd
import re
import calendar
import json
import io
import os
import warnings
from collections import Counter
from datetime import date, datetime
from parser import ingest_attendance, ingest_calibrations, find_attendance_header_and_period, ingest_rejections
from monthly_layout import lab_pi_target
import slide_publish
import publication_archive
from pptx_generator import generate_monthly_deck, generate_quarterly_deck, quarter_months_for_key
from display_settings import show_working_hours
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

app = Flask(__name__)
# The access module loads a strong environment secret or a private persisted secret.
DB_PATH = os.path.join(BASE_DIR, "performance_tracker.db")

TEMP_UPLOAD_DIR = os.path.join(BASE_DIR, "temp_uploads")
os.makedirs(TEMP_UPLOAD_DIR, exist_ok=True)

CORE_GROUPS = [
    "CSG",
    "EiSG+Scope",
    "STDS LAB",
    "Legacy+Modular+PMPS (A)+MMA+ Others",
]
ALL_TARGET_GROUPS = CORE_GROUPS + ["MEC Lab"]


def get_db():
    conn = sqlite3.connect(DB_PATH, timeout=30)
    conn.row_factory = sqlite3.Row
    return conn


def get_reporting_db():
    conn = get_db()
    try:
        return reporting_views(conn)
    except Exception:
        conn.close()
        raise


@app.errorhandler(QualityReviewRequired)
def quality_review_required(exc):
    return render_template('quality_review_required.html', items=exc.items), 409


@app.context_processor
def inject_display_settings():
    if request.endpoint in ('access_login','access_reset','access_forgot'):
        return {}
    conn = get_db()
    try:
        return {"show_working_hours": show_working_hours(conn)}
    finally:
        conn.close()


def parse_iso_date(date_val):
    if pd.isna(date_val) or not date_val:
        return None
    try:
        value = str(date_val).strip()
        if re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", value) and '1678' <= value[:4] <= '2261':
            return date.fromisoformat(value)
        ts = pd.to_datetime(value, errors="coerce")
        return None if pd.isna(ts) else ts.date()
    except Exception:
        return None


def normalize_str(s):
    return re.sub(r'\s+', ' ', str(s or "").strip().replace('"', '')).lower()


def clean_username(u):
    return str(u or "").strip().lower()


def canonicalize_group_name(raw):
    if not raw:
        return None
    s = re.sub(r'\s+', ' ', str(raw).strip()).upper()
    if s == "CSG":
        return "CSG"
    if "EISG" in s or "SCOPE" in s:
        return "EiSG+Scope"
    if "STD" in s:
        return "STDS LAB"
    if "LEGACY" in s or "MODULAR" in s or "PMPS" in s or "MMA" in s:
        return "Legacy+Modular+PMPS (A)+MMA+ Others"
    if "MEC" in s:
        return "MEC Lab"
    return str(raw).strip()


def _resolve_col(cols, candidates, default=None):
    for c in candidates:
        if c in cols:
            return cols[c]
    return default


def is_working_day_status(raw_status):
    if not raw_status:
        return False
    s = str(raw_status).strip().upper()
    if s in ["NW", "AL", "MC", "PH", "PL", "CP", "UPL", "ABS", "RES", "-", ""]:
        return False
    if "|" in s:
        s = s.split("|")[0].strip()
    try:
        return float(s) > 0
    except ValueError:
        return False


def format_display_date(d_val):
    d = parse_iso_date(d_val)
    return d.strftime("%d %b %Y").lstrip("0") if d else "N/A"


def calculate_tenure(start_val, end_val=None):
    s = parse_iso_date(start_val)
    if not s:
        return None
    e = parse_iso_date(end_val) or date.today()
    days = (e - s).days
    if days < 0:
        return "0 mos"
    years = days // 365
    months = (days % 365) // 30
    if years > 0 and months > 0:
        return f"{years} yr{'s' if years > 1 else ''} {months} mo{'s' if months > 1 else ''}"
    elif years > 0:
        return f"{years} yr{'s' if years > 1 else ''}"
    return f"{max(1, months)} mo{'s' if months > 1 else ''}"


def get_keysight_fiscal_info(year, month):
    if month in [11, 12]:
        q, fy = "Q1", year + 1
    elif month == 1:
        q, fy = "Q1", year
    elif month in [2, 3, 4]:
        q, fy = "Q2", year
    elif month in [5, 6, 7]:
        q, fy = "Q3", year
    else:
        q, fy = "Q4", year
    return q, fy, f"{q} FY'{str(fy)[-2:]}"


@app.template_filter('report_quarter')
def report_quarter(period):
    return get_keysight_fiscal_info(*map(int, period.split('-')))[2] if period else None


def migrate_and_clean_database():
    conn = get_db()
    try:
        cur = conn.cursor()

        cur.execute("PRAGMA table_info(stations)")
        st_cols = [r["name"] for r in cur.fetchall()]
        if "sort_order" not in st_cols:
            cur.execute("ALTER TABLE stations ADD COLUMN sort_order INTEGER DEFAULT 99")
        if "target_pi" not in st_cols:
            cur.execute("ALTER TABLE stations ADD COLUMN target_pi REAL DEFAULT 3.0")
        if "is_active" not in st_cols:
            cur.execute("ALTER TABLE stations ADD COLUMN is_active BOOLEAN DEFAULT 1")
        if "group_name" not in st_cols:
            cur.execute("ALTER TABLE stations ADD COLUMN group_name TEXT")
            cur.execute(
                "UPDATE stations SET group_name = 'CSG' WHERE UPPER(TRIM(name)) LIKE '%SIGNAL%' OR UPPER(TRIM(name)) LIKE '%MXG%'")
            cur.execute("UPDATE stations SET group_name = 'EiSG+Scope' WHERE UPPER(TRIM(name)) LIKE '%PNA%'")
            cur.execute("UPDATE stations SET group_name = 'STDS LAB' WHERE UPPER(TRIM(name)) LIKE '%STDS%'")
            cur.execute(
                "UPDATE stations SET group_name = 'Legacy+Modular+PMPS (A)+MMA+ Others' WHERE UPPER(TRIM(name)) LIKE '%POWER%' OR UPPER(TRIM(name)) LIKE '%ZCAL%'")

        cur.execute("UPDATE stations SET name = 'Signal Analyzer' WHERE name = 'SA'")
        cur.execute("UPDATE stations SET is_active = 0 WHERE name LIKE '%MECH%'")

        cur.execute("""
        CREATE TABLE IF NOT EXISTS engineer_station_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            engineer_id INTEGER NOT NULL,
            station_id INTEGER NOT NULL,
            effective_year INTEGER NOT NULL,
            effective_month INTEGER NOT NULL,
            FOREIGN KEY (engineer_id) REFERENCES engineers (id),
            FOREIGN KEY (station_id) REFERENCES stations (id),
            UNIQUE(engineer_id, effective_year, effective_month)
        );
        """)

        cur.execute("""
        CREATE TABLE IF NOT EXISTS ignored_technicians (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            reason TEXT DEFAULT 'FTE / Untracked Tech'
        );
        """)

        cur.execute("""
        CREATE TABLE IF NOT EXISTS rejection_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            service_id TEXT, model_id TEXT, serial_no TEXT, cal_by TEXT,
            reject_date TEXT, reject_year INTEGER, reject_month INTEGER,
            failure_reason TEXT, remark TEXT
        );
        """)

        cur.execute("""
        CREATE TABLE IF NOT EXISTS model_groups (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            model_id TEXT UNIQUE NOT NULL,
            group_name TEXT NOT NULL
        );
        """)
        cur.execute("CREATE INDEX IF NOT EXISTS idx_model_groups_model ON model_groups(model_id);")

        cur.execute("PRAGMA table_info(engineers)")
        cols = [r["name"] for r in cur.fetchall()]
        if "joined_date" not in cols:
            cur.execute("ALTER TABLE engineers ADD COLUMN joined_date TEXT")
        if "activation_date" not in cols:
            cur.execute("ALTER TABLE engineers ADD COLUMN activation_date TEXT")
        if "resigned_date" not in cols:
            cur.execute("ALTER TABLE engineers ADD COLUMN resigned_date TEXT")
        if "custom_target_pi" not in cols:
            cur.execute("ALTER TABLE engineers ADD COLUMN custom_target_pi REAL")
        if "display_name" not in cols:
            cur.execute("ALTER TABLE engineers ADD COLUMN display_name TEXT")
        if "track_performance" not in cols:
            cur.execute("ALTER TABLE engineers ADD COLUMN track_performance BOOLEAN DEFAULT 1")

        cur.execute("UPDATE engineers SET track_performance = 1 WHERE track_performance IS NULL")

        cur.execute("PRAGMA table_info(calibrations)")
        cal_cols = [r["name"] for r in cur.fetchall()]
        if "sender_dept" not in cal_cols:
            cur.execute("ALTER TABLE calibrations ADD COLUMN sender_dept TEXT")
        if "crd_date" not in cal_cols:
            cur.execute("ALTER TABLE calibrations ADD COLUMN crd_date TEXT")
        if "actual_cal_date" not in cal_cols:
            cur.execute("ALTER TABLE calibrations ADD COLUMN actual_cal_date TEXT")
        if "failed_date" not in cal_cols:
            cur.execute("ALTER TABLE calibrations ADD COLUMN failed_date TEXT")

        cur.execute("""
        CREATE TABLE IF NOT EXISTS kpi_configs (
            kpi_key TEXT PRIMARY KEY,
            kpi_name TEXT NOT NULL,
            target_label TEXT DEFAULT 'Q2 FY''26 Target',
            target_value REAL NOT NULL,
            unit TEXT DEFAULT '%'
        );
        """)

        cur.execute("""
        CREATE TABLE IF NOT EXISTS system_settings (
            setting_key TEXT PRIMARY KEY,
            setting_val TEXT NOT NULL
        );
        """)
        cur.execute(
            "INSERT OR IGNORE INTO system_settings (setting_key, setting_val) VALUES ('target_headcount', '23')")
        cur.execute("UPDATE kpi_configs SET kpi_name = 'KGSO External CRD' WHERE kpi_key = 'kgso_ext'")

        default_kpis = [
            ("ete_priority", "ETE Priority Management System", "Q2 FY'26 Target", 90.0, "%"),
            ("ete_crd_tat", "Electrical ETE CRD TAT", "Q2 FY'26 Target", 85.0, "%"),
            ("trade_unit", "Trade Unit (CRD)", "Q2 FY'26 Target", 90.0, "%"),
            ("krs_unit", "KRS Unit (CRD)", "Q2 FY'26 Target", 92.0, "%"),
            ("kgso_ext", "KGSO External CRD", "Q2 FY'26 Target", 95.0, "%"),
            ("pi", "Productivity Index", "Q2 FY'26 Target", 3.1, "units")
        ]
        for k_key, k_name, k_label, k_val, k_unit in default_kpis:
            cur.execute("""
                INSERT OR IGNORE INTO kpi_configs (kpi_key, kpi_name, target_label, target_value, unit)
                VALUES (?, ?, ?, ?, ?)
            """, (k_key, k_name, k_label, k_val, k_unit))

        cur.execute("""
        CREATE TABLE IF NOT EXISTS quality_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            engineer_id INTEGER NOT NULL,
            year INTEGER NOT NULL,
            month INTEGER NOT NULL,
            mistakes INTEGER DEFAULT 0,
            FOREIGN KEY (engineer_id) REFERENCES engineers (id),
            UNIQUE(engineer_id, year, month)
        );
        """)

        cur.execute("CREATE INDEX IF NOT EXISTS idx_cal_period_user ON calibrations(cal_year, cal_month, cal_by);")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_att_period_name ON attendance(year, month, formal_name);")

        activity_log.init_activity(conn)
        import_previews.init_previews(conn)
        init_adjustments(conn)
        init_targets(conn)
        init_access(conn)
        init_lifecycle(conn)
        init_history(conn)
        init_rules(conn)
        report_cache.init_cache(conn)
        monthly_review.init_review(conn)
        conn.commit()
    finally:
        conn.close()


migrate_and_clean_database()

TAT_CATEGORIES = [
    {"key": "CRD_ETE", "label": "ETE", "weight": 15.0},
    {"key": "CRD_NEW", "label": "NEW", "weight": 35.0},
    {"key": "PSC_EXT", "label": "PSC_EXT", "weight": 35.0},
    {"key": "PSC_INT", "label": "PSC_INT", "weight": 15.0}
]


def resolve_engineer_station(conn, engineer_id, fallback_station_id, rep_year, rep_month):
    row = conn.execute("""
        SELECT h.station_id, s.name as station_name, s.sort_order, s.target_pi, s.is_active
        FROM engineer_station_history h
        JOIN stations s ON h.station_id = s.id
        WHERE h.engineer_id = ? 
          AND (h.effective_year < ? OR (h.effective_year = ? AND h.effective_month <= ?))
        ORDER BY h.effective_year DESC, h.effective_month DESC
        LIMIT 1
    """, (engineer_id, rep_year, rep_year, rep_month)).fetchone()

    if row:
        return row["station_id"], row["station_name"], row["sort_order"], station_target(conn, row["station_id"], rep_year, rep_month, row["target_pi"]), station_active(conn, row["station_id"], rep_year, rep_month)

    fb = conn.execute("""
        SELECT s.id as station_id, s.name as station_name, s.sort_order, s.target_pi, s.is_active
        FROM stations s WHERE s.id = ?
    """, (fallback_station_id,)).fetchone()

    if fb:
        return fb["station_id"], fb["station_name"], fb["sort_order"], station_target(conn, fb["station_id"], rep_year, rep_month, fb["target_pi"]), station_active(conn, fb["station_id"], rep_year, rep_month)
    return None, "Unassigned", 99, 3.0, 1


@app.route("/", strict_slashes=False)
def dashboard():
    period = request.args.get("period", session.get("report_period"))
    daily = request.args.get("panel") == "daily"
    context = monthly_dashboard_context(period, daily=daily)
    stations = list(context["station_metrics"])
    stations.extend(sorted({p["station"] for p in context["training_staff"]} - set(stations)))
    station = request.args.get("station", session.get("report_station", ""))
    if station and station not in stations:
        # Preserve a known station even in a month without assessed staff.
        conn = get_db()
        try:
            if conn.execute("SELECT 1 FROM stations WHERE name=?", (station,)).fetchone():
                stations.append(station)
            else:
                station = ""
        finally:
            conn.close()
    if not daily:
        session.update(report_period=context["selected_period"], report_station=station)
    if station:
        metric = context["station_metrics"].get(station, {})
        summary = [row for row in context["summary"] if row["station"] == station]
        context.update(summary=summary, empty=not summary, dept_total_units=metric.get("units", 0),
                       dept_avg_pi=metric.get("pi", 0),
                       training_staff=[p for p in context["training_staff"] if p["station"] == station],
                       warnings=[w for w in context["warnings"] if w.endswith(f"({station})")],
                       unmapped_techs=[])
    if daily:
        return render_template("dashboard_daily.html", **context)
    changes = monthly_insights.comparison(context, station, monthly_dashboard_context)
    checks = dashboard_checks(context, station)
    if not station and not checks['awaiting_import']:
        with closing(get_db()) as db:
            closed = db.execute('SELECT source_digest FROM month_closing WHERE period=?',
                                (context['selected_period'],)).fetchone()
            if closed:
                checks['closed'] = closed[0] == monthly_review.source_check(db,context,checks)[1]
    export_count = sum(bool(row['total_units'] or row['total_hours']) for row in context['summary'])
    return render_template("dashboard.html", **context, station_options=stations, selected_station=station,
                           export_count=export_count,
                           publication=published_link(context['report_period'], station),
                           changes=changes, checks=checks, import_links=session.pop('import_links',[]))


def dashboard_checks(context, station):
    with closing(get_reporting_db()) as conn:
        return _dashboard_checks(conn, context, station)


def _dashboard_checks(conn, context, station):
    groups = list(CORE_GROUPS)
    if any(station_active(conn, r[0], context["rep_year"], context["rep_month"])
           for r in conn.execute("SELECT id FROM stations WHERE UPPER(name) LIKE '%MEC%'")):
        groups.append("MEC Lab")
    return monthly_insights.readiness(conn, context, station, resolve_engineer_station,
                                        is_working_day_status, canonicalize_group_name, groups)


def quality_percent(units, mistakes):
    return max(0.0, round(((units - mistakes) / units) * 100.0, 1)) if units > 0 else None


@app.template_filter("quality_label")
def quality_label(value):
    return f"{value}%" if value is not None else "N/A"


def monthly_dashboard_context(period=None, *, totals_only=False, daily=True):
    with closing(get_db()) as reader:
        return report_cache.calculate(reader, ('month', period, totals_only, daily),
                                      lambda: _monthly_report(period, totals_only, daily))


def _monthly_report(period, totals_only, daily):
    with closing(get_reporting_db()) as conn:
        conn.execute("BEGIN")
        return _monthly_rows(conn, period, totals_only, daily)


def _monthly_rows(conn, period, totals_only, daily):
    query_periods = """
        SELECT DISTINCT cal_year as yr, cal_month as mo FROM main.calibrations WHERE cal_year IS NOT NULL
        UNION
        SELECT DISTINCT year as yr, month as mo FROM main.attendance WHERE year IS NOT NULL
        ORDER BY yr DESC, mo DESC
    """
    raw_periods = conn.execute(query_periods).fetchall()

    available_periods = []
    for r in raw_periods:
        if r["yr"] and r["mo"]:
            val_str = f"{r['yr']}-{int(r['mo']):02d}"
            label_str = f"{calendar.month_name[int(r['mo'])]} {r['yr']}"
            available_periods.append({"val": val_str, "label": label_str, "year": int(r["yr"]), "month": int(r["mo"])})

    # Offer the current staff month even before its first data import, while
    # preserving the existing default of the latest imported reporting month.
    imported_default = available_periods[0] if available_periods else None
    today = date.today()
    current_training = dashboard_training(conn, today.year, today.month, resolve_engineer_station)
    current_value = f'{today.year}-{today.month:02d}'
    if current_training and not any(p['val']==current_value for p in available_periods):
        available_periods.append(dict(val=current_value,label=f'{calendar.month_name[today.month]} {today.year}',year=today.year,month=today.month))
        available_periods.sort(key=lambda p:p['val'],reverse=True)

    req_period = period
    selected_period = next((p for p in available_periods if p["val"] == req_period), None)
    if not selected_period:
        selected_period = imported_default or (available_periods[0] if available_periods else {"val": "2026-08", "label": "August 2026",
                                                                          "year": 2026, "month": 8})

    rep_year = selected_period["year"]
    rep_month = selected_period["month"]

    _, num_days = calendar.monthrange(rep_year, rep_month)
    month_start, month_end = date(rep_year, rep_month, 1), date(rep_year, rep_month, num_days)
    days_list = list(range(1, num_days + 1))

    df_att_raw = pd.read_sql("SELECT day, raw_status FROM attendance WHERE month = ? AND year = ?", conn,
                             params=[rep_month, rep_year])
    ph_days = set(df_att_raw[df_att_raw["raw_status"].astype(str).str.strip().str.upper() == "PH"]["day"].astype(
        int).tolist()) if not df_att_raw.empty else set()

    days_info = []
    for d in days_list:
        cur_date = date(rep_year, rep_month, d)
        days_info.append({
            "day_num": d, "day_str": f"{d:02d}", "weekday": cur_date.strftime("%a"),
            "is_weekend": cur_date.weekday() >= 5, "is_ph": (d in ph_days)
        })

    training_staff = current_training if (rep_year,rep_month)==(today.year,today.month) else dashboard_training(conn, rep_year, rep_month, resolve_engineer_station)
    report_period = selected_period["label"]
    df_mistakes = pd.read_sql("SELECT engineer_id, mistakes FROM quality_logs WHERE year = ? AND month = ?", conn,
                              params=[rep_year, rep_month])
    mistakes_map = dict(zip(df_mistakes["engineer_id"], df_mistakes["mistakes"])) if not df_mistakes.empty else {}

    corrected_ids = {row[0] for row in conn.execute("""
        SELECT engineer_id FROM quality_overrides WHERE year=? AND month=?
        UNION SELECT e.id FROM output_exclusions x JOIN eligible_calibrations c ON c.id=x.calibration_id
        JOIN engineers e ON LOWER(TRIM(e.username))=LOWER(TRIM(c.cal_by))
        WHERE c.cal_year=? AND c.cal_month=?
    """, (rep_year, rep_month, rep_year, rep_month))}

    all_engineers = conn.execute("SELECT * FROM engineers ORDER BY formal_name").fetchall()
    roster_usernames = {clean_username(e["username"]) for e in all_engineers if clean_username(e["username"])}
    roster = PeriodRoster(conn)
    all_engineers = [e for e in all_engineers if roster.tracked(e['id'],rep_year,rep_month)]
    muted_usernames = {clean_username(m["username"]) for m in
                       conn.execute("SELECT username FROM ignored_technicians").fetchall()}

    df_cal_counts_all = pd.read_sql(
        "SELECT cal_by, COUNT(*) as units FROM calibrations WHERE cal_month = ? AND cal_year = ? GROUP BY cal_by", conn,
        params=[rep_month, rep_year])
    user_cal_totals = {}
    unmapped_techs = []
    if not df_cal_counts_all.empty:
        for _, row in df_cal_counts_all.iterrows():
            c_by, u_cnt = clean_username(row["cal_by"]), int(row["units"])
            user_cal_totals[c_by] = user_cal_totals.get(c_by, 0) + u_cnt
            if c_by and c_by not in roster_usernames and c_by not in muted_usernames:
                unmapped_techs.append({"username": str(row["cal_by"]).strip(), "units": u_cnt})

    eligible_staff = []
    for e in all_engineers:
        u_clean = clean_username(e["username"])
        if not u_clean or u_clean in muted_usernames:
            continue
        act_d, res_d = parse_iso_date(e["activation_date"]), parse_iso_date(e["resigned_date"])
        units_done = user_cal_totals.get(u_clean, 0)

        if not act_d or act_d > month_end:
            continue
        if res_d and res_d < month_start and units_done == 0:
            continue

        st_id, st_name, st_order, st_target, st_active = resolve_engineer_station(conn, e["id"], e["station_id"],
                                                                                  rep_year, rep_month)
        if not st_active:
            continue

        ind_target = individual_target(conn, e["id"], rep_year, rep_month, st_target, e["custom_target_pi"])
        e_dict = dict(e)
        e_dict.update({
            "username_clean": u_clean,
            "station_id": st_id, "station_name": st_name,
            "station_sort_order": st_order, "station_target_pi": st_target, "target_pi": ind_target
        })
        eligible_staff.append(e_dict)

    if not eligible_staff:
        return dict(empty=True, days_info=days_info, summary=[], station_metrics={},
                               warnings=[], report_period=report_period, tat_categories=TAT_CATEGORIES,
                               available_periods=available_periods, selected_period=selected_period["val"],
                               rep_year=rep_year, rep_month=rep_month, unmapped_techs=unmapped_techs,
                               dept_total_units=0, dept_avg_pi=0.0, training_staff=training_staff)

    eligible_staff.sort(key=lambda x: (x["station_sort_order"], x["station_name"], x["formal_name"]))
    clean_usernames = [s["username_clean"] for s in eligible_staff]

    q_cal_all = f"SELECT id, LOWER(TRIM(cal_by)) as cal_by_clean, cal_day, category, mos, model_id FROM calibrations WHERE LOWER(TRIM(cal_by)) IN ({','.join(['?'] * len(clean_usernames))}) AND cal_month = ? AND cal_year = ?"
    df_cal_all = pd.read_sql(q_cal_all, conn, params=clean_usernames + [rep_month, rep_year])
    if not totals_only:
        df_cal_all = with_tat_status(conn, df_cal_all, rep_year, rep_month)

    if not df_cal_all.empty:
        df_cal_counts = df_cal_all.groupby(["cal_by_clean", "cal_day"]).size().reset_index(name="units")
        pivot_cal = df_cal_counts.pivot(index="cal_by_clean", columns="cal_day", values="units").reindex(
            index=clean_usernames, columns=days_list).fillna(0).astype(int)
    else:
        pivot_cal = pd.DataFrame(0, index=clean_usernames, columns=days_list)

    df_att_all = pd.read_sql(
        "SELECT formal_name, day, raw_status, capped_hours FROM attendance WHERE month = ? AND year = ?", conn,
        params=[rep_month, rep_year])
    if not df_att_all.empty:
        df_att_all["norm_name"] = df_att_all["formal_name"].apply(normalize_str)

    individual_summary, warnings_list = [], []
    review_staff = model_review_scope(conn, roster)
    station_metrics = {}

    for s in eligible_staff:
        eng_id, u, u_clean = s["id"], s["username"], s["username_clean"]
        fn, dn = s["formal_name"], s["display_name"] or s["formal_name"].split()[0]
        fn_norm, st, st_order, ind_target, shift = normalize_str(fn), s["station_name"], s["station_sort_order"], s[
            "target_pi"], s["shift_hours"]
        res_d, act_d = parse_iso_date(s["resigned_date"]), parse_iso_date(s["activation_date"])

        lifecycle_badge = None
        if res_d and res_d <= month_end:
            lifecycle_badge = {"text": f"Resigned on {res_d.strftime('%d/%m/%Y')}", "class": "danger"}
        elif act_d and month_start <= act_d <= month_end:
            lifecycle_badge = {"text": f"Activated on {act_d.strftime('%d/%m/%Y')}", "class": "info text-dark"}

        units = int(pivot_cal.loc[u_clean].sum()) if u_clean in pivot_cal.index else 0
        mistakes = mistakes_map.get(eng_id, 0)
        quality_pct = quality_percent(units, mistakes)

        person_att = df_att_all[df_att_all["norm_name"] == fn_norm] if not df_att_all.empty else pd.DataFrame()
        has_attendance = not person_att.empty

        if has_attendance:
            att_map = dict(zip(person_att["day"], person_att["raw_status"]))
            hrs = float(person_att["capped_hours"].sum())
        else:
            att_map, hrs = {}, 0.0
            if (not lifecycle_badge or "Resigned" not in lifecycle_badge["text"]) and review_staff(
                    u_clean, rep_year, rep_month):
                warnings_list.append(f"Missing Attendance Record: {fn} ({st})")

        raw_eff_days = (hrs / shift) if shift > 0 else 0.0
        eff_days = int(round(raw_eff_days))
        pi = round(units / raw_eff_days, 1) if raw_eff_days > 0 else 0.0

        if st not in station_metrics:
            station_metrics[st] = {"units": 0, "eff_days": 0.0, "headcount": 0, "sort_order": st_order,
                                   "target_units_sum": 0.0, "individual_targets": []}
        station_metrics[st]["units"] += units
        station_metrics[st]["eff_days"] += raw_eff_days
        station_metrics[st]["headcount"] += 1
        station_metrics[st]["target_units_sum"] += (raw_eff_days * ind_target)
        station_metrics[st]["individual_targets"].append(ind_target)

        if totals_only:
            continue
        formatted_att_list, formatted_out_list = [], []
        if daily:
            raw_out_list = [int(pivot_cal.loc[u_clean].get(d, 0)) for d in
                            days_list] if u_clean in pivot_cal.index else [0] * num_days
            raw_att_list = [str(att_map.get(d, "-")) for d in days_list]
            working_flags = [is_working_day_status(raw_att_list[i]) for i in range(num_days)]

            adj_out_list = [0] * num_days
            for source, target in report_corrections.output_days(working_flags).items():
                adj_out_list[target - 1] += raw_out_list[source - 1]

            formatted_att_list = [
                "" if (raw_att_list[i] in ["NW", "-", "0", "0.0", "", "None"]) and not working_flags[i] else raw_att_list[i]
                for i in range(num_days)]
            formatted_out_list = []
            for i in range(num_days):
                out_val, is_work = adj_out_list[i], working_flags[i]
                formatted_out_list.append({
                    "val": ("" if out_val == 0 else str(out_val)) if not is_work else str(out_val),
                    "is_zero_work": (is_work and out_val == 0),
                    "has_val": out_val > 0
                })

        user_cals = df_cal_all[df_cal_all["cal_by_clean"] == u_clean] if not df_cal_all.empty else pd.DataFrame()
        tat_scores = {}
        weighted_num, active_weights = 0.0, 0.0

        for cat in TAT_CATEGORIES:
            cat_key, cat_label, weight = cat["key"], cat["label"], cat["weight"]
            cat_rows = user_cals[user_cals[
                                     "category"].str.strip().str.upper() == cat_key.upper()] if not user_cals.empty else pd.DataFrame()
            total_cat = len(cat_rows)

            if total_cat == 0:
                tat_scores[cat_label] = {"val": "N/A", "numeric": None, "total": 0, "met": 0}
            else:
                met_count = int((cat_rows["tat_mos"] == 1).sum())
                pct = int(round((met_count / total_cat) * 100.0))
                tat_scores[cat_label] = {"val": f"{pct}%", "numeric": pct, "total": total_cat, "met": met_count}
                weighted_num += pct * (weight / 100.0)
                active_weights += (weight / 100.0)

        overall_tat_val = int(round(weighted_num / active_weights)) if active_weights > 0 else None
        overall_tat_str = f"{overall_tat_val}%" if overall_tat_val is not None else "N/A"

        individual_summary.append({
            "engineer_id": eng_id, "username": u, "formal_name": fn, "display_name": dn, "station": st, "target_pi": ind_target,
            "shift_hours": shift, "total_units": units, "mistakes": mistakes, "quality_pct": quality_pct,
            "total_hours": round(hrs, 1), "total_hours_int": int(round(hrs)), "effective_days": eff_days,
            "pi": pi, "pi_met": pi >= ind_target, "has_attendance": has_attendance,
            "daily_output": formatted_out_list, "daily_attendance": formatted_att_list,
            "tat_scores": tat_scores, "overall_tat_val": overall_tat_val, "overall_tat_str": overall_tat_str,
            "corrected": eng_id in corrected_ids, "lifecycle_badge": lifecycle_badge
        })

    sorted_station_metrics = dict(sorted(station_metrics.items(), key=lambda item: (item[1]["sort_order"], item[0])))
    for st, m in sorted_station_metrics.items():
        m["pi"] = round(m["units"] / m["eff_days"], 1) if m["eff_days"] > 0 else 0.0
        m["target_pi"] = round(m["target_units_sum"] / m["eff_days"], 1) if m["eff_days"] > 0 else (
            round(sum(m["individual_targets"]) / len(m["individual_targets"]), 1) if m["individual_targets"] else 3.0)
        m["pi_met"] = m["pi"] >= m["target_pi"]

    dept_total_units = sum(m["units"] for m in sorted_station_metrics.values())
    num_stations = len(sorted_station_metrics)
    dept_avg_pi = round(sum(m["pi"] for m in sorted_station_metrics.values()) / num_stations,
                        1) if num_stations > 0 else 0.0

    return dict(
        empty=False, days_info=days_info, days_list=days_list, summary=individual_summary,
        station_metrics=sorted_station_metrics, warnings=warnings_list, report_period=report_period,
        tat_categories=TAT_CATEGORIES, available_periods=available_periods, selected_period=selected_period["val"],
        rep_year=rep_year, rep_month=rep_month, unmapped_techs=unmapped_techs,
        dept_total_units=dept_total_units, dept_avg_pi=dept_avg_pi, training_staff=training_staff
    )


@app.route("/api/update_cell", methods=["POST"])
def update_cell():
    data = request.get_json()
    if not isinstance(data, dict) or not data:
        return jsonify({"success": False, "error": "No data"}), 400
    if data.get("type") in ("output", "quality"):
        conn = get_reporting_db()
        try:
            with conn:
                conn.execute("BEGIN IMMEDIATE")
                report_corrections.save(conn, data, is_working_day_status)
            return jsonify(success=True)
        except report_corrections.ChangedReport as exc:
            return jsonify(success=False, error=str(exc)), 409
        except (TypeError, ValueError, KeyError, OverflowError) as exc:
            return jsonify(success=False, error=str(exc)), 400
        finally:
            conn.close()
    if data.get("type") != "hours":
        return jsonify(success=False, error="Unsupported correction type."), 400

    username, formal_name = data.get("username"), data.get("formal_name")
    try:
        day, year, month = int(data.get("day")), int(data.get("year")), int(data.get("month"))
        date(year, month, day)
    except (TypeError, ValueError, OverflowError):
        return jsonify({"success": False, "error": "Invalid date fields"}), 400
    val = str(data.get("value", "")).strip()

    conn = get_db()
    cur = conn.cursor()
    try:
        if not show_working_hours(conn):
            return jsonify(success=False, error="Hours are hidden in display preferences."), 403
        eng = cur.execute("SELECT shift_hours, formal_name FROM engineers WHERE LOWER(TRIM(username)) = LOWER(TRIM(?))",
                          (username,)).fetchone()
        if not eng or eng["formal_name"] != formal_name:
            return jsonify(success=False, error="Refresh the staff profile and try again."), 400
        shift = eng["shift_hours"]
        if val.upper() in ["NW", "AL", "MC", "PH", "PL", "CP", "UPL", "ABS", "RES"]:
            raw_st, act_h, cap_h = val.upper(), 0.0, 0.0
        else:
            try:
                h = max(0.0, float(val)) if val else 0.0
            except ValueError:
                return jsonify(
                    {"success": False, "error": "Enter numeric hours or leave code (AL, MC, PH, NW)."}), 400
            act_h = h
            cap_h = min(h, 10.0) if abs(shift - 8.0) < 0.01 else h
            raw_st = f"{cap_h:.1f}".rstrip('0').rstrip('.') if cap_h > 0 else ""

        row = cur.execute(
            "SELECT id FROM attendance WHERE LOWER(TRIM(formal_name)) = LOWER(TRIM(?)) AND day = ? AND month = ? AND year = ?",
            (formal_name, day, month, year)).fetchone()
        if row:
            cur.execute("UPDATE attendance SET raw_status = ?, actual_hours = ?, capped_hours = ? WHERE id = ?",
                        (raw_st, act_h, cap_h, row[0]))
        else:
            cur.execute(
                "INSERT INTO attendance (formal_name, day, month, year, raw_status, actual_hours, capped_hours) VALUES (?, ?, ?, ?, ?, ?, ?)",
                (formal_name, day, month, year, raw_st, act_h, cap_h))

        activity_log.log_event(conn, 'Corrections', formal_name, date(year, month, day).isoformat(),
                               'Attendance edited')
        conn.execute("UPDATE import_previews SET expires=0")
        conn.commit()
        return jsonify({"success": True})
    except sqlite3.Error:
        app.logger.exception("Attendance correction failed")
        return jsonify(success=False, error="Attendance was not saved. Refresh and try again."), 500
    finally:
        conn.close()


@app.route("/mute_technician", methods=["POST"])
def mute_technician():
    username = request.args.get("username", "").strip()
    period = request.args.get("period", "2026-08")
    redir = request.args.get("redirect", "dashboard")
    if username:
        conn = get_db()
        if conn.execute('SELECT 1 FROM engineers WHERE LOWER(TRIM(username))=?',(clean_username(username),)).fetchone():
            conn.close()
            flash('This username has a staff profile. Review its role and service dates before changing reporting eligibility.', 'warning')
            return redirect(url_for('team',view='staff'))
        conn.execute("INSERT OR IGNORE INTO ignored_technicians (username, reason) VALUES (?, 'FTE / Untracked Tech')",
                     (username,))
        conn.commit()
        conn.close()
        flash(f"Technician '{username}' muted.", "info")
    return redirect(url_for("upload") if redir == "preflight" else url_for("dashboard", period=period))


@app.route("/unmute_technician/<int:m_id>", methods=["POST"])
def unmute_technician(m_id):
    conn = get_db()
    conn.execute("DELETE FROM ignored_technicians WHERE id = ?", (m_id,))
    conn.commit()
    conn.close()
    flash("Technician unmuted successfully.", "success")
    return redirect(url_for("team"))


def station_suffix(station):
    return "_" + re.sub(r"[^\w-]+", "_", station) if station else ""


@app.route("/export_excel", strict_slashes=False)
def export_excel():
    context = monthly_dashboard_context(request.args.get("period"))
    if request.args.get("period") and request.args["period"] != context["selected_period"]:
        abort(404, "No data for this reporting month.")
    y, m = context["rep_year"], context["rep_month"]
    station = request.args.get("station", "")
    rows = [r for r in context["summary"] if not station or r["station"] == station]
    if station and not rows:
        abort(404, "No assessed rows for this station and month.")
    conn = get_db()
    try:
        show_hours = show_working_hours(conn)
    finally:
        conn.close()

    wb = openpyxl.Workbook()
    navy_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    emerald_fill = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
    white_font, reg_font = Font(name="Arial", size=10, bold=True, color="FFFFFF"), Font(name="Arial", size=9)
    red_font, green_font = Font(name="Arial", size=9, bold=True, color="DC3545"), Font(name="Arial", size=9, bold=True,
                                                                                       color="198754")
    center = Alignment(horizontal="center", vertical="center")
    thin_border = Border(left=Side(style='thin', color='B0C4DE'), right=Side(style='thin', color='B0C4DE'),
                         top=Side(style='thin', color='B0C4DE'), bottom=Side(style='thin', color='B0C4DE'))

    ws_pi = wb.active
    ws_pi.title = "P.I. & Quality Summary"
    ws_pi.append(
        ["Station", "Engineer Name", "Total Output", "Mistakes", "Quality %", "Total Hours", "Shift", "Equiv. Days",
         "Target P.I.", "Actual P.I."])
    for col_idx in range(1, 11):
        c = ws_pi.cell(row=1, column=col_idx)
        c.fill, c.font, c.alignment = navy_fill, white_font, center

    for row in rows:
        if not row["total_units"] and not row["total_hours"]:
            continue
        quality = row["quality_pct"]
        ws_pi.append([row["station"], row["formal_name"], row["total_units"], row["mistakes"],
                      quality_label(quality), f"{row['total_hours']} hrs", f"{row['shift_hours']}h",
                      row["effective_days"], row["target_pi"], row["pi"]])
        for c in ws_pi[ws_pi.max_row]:
            c.font, c.alignment, c.border = reg_font, center, thin_border
            if c.column == 5 and quality is not None:
                c.font = green_font if quality >= 98.0 else red_font
            elif c.column == 10:
                c.font = green_font if row["pi_met"] else red_font

    ws_tat = wb.create_sheet(title="TAT Compliance")
    ws_tat.append(
        ["Station", "Engineer Name", "Total Units", "ETE (15%)", "NEW (35%)", "PSC_EXT (35%)", "PSC_INT (15%)",
         "Overall TAT %"])
    for col_idx in range(1, 9):
        c = ws_tat.cell(row=1, column=col_idx)
        c.fill, c.font, c.alignment = emerald_fill, white_font, center

    for row in rows:
        if not row["total_units"]:
            continue
        scores = [row["tat_scores"][category["label"]]["val"] for category in TAT_CATEGORIES]
        ws_tat.append([row["station"], row["formal_name"], row["total_units"], *scores, row["overall_tat_str"]])
        for c in ws_tat[ws_tat.max_row]:
            c.font, c.alignment, c.border = reg_font, center, thin_border
            if c.column == 8 and row["overall_tat_val"] is not None:
                c.font = green_font if row["overall_tat_val"] >= 90 else red_font

    if not show_hours:
        # Remove the values, rather than merely hiding Excel columns.
        ws_pi.delete_cols(8)  # Equivalent days
        ws_pi.delete_cols(6)  # Working hours

    for sheet in [ws_pi, ws_tat]:
        for col in sheet.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            sheet.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max_len + 3, 12)

    excel_stream = io.BytesIO()
    wb.save(excel_stream)
    excel_stream.seek(0)
    return send_file(excel_stream, as_attachment=True,
                     download_name=f"Performance_Report_{calendar.month_abbr[m]}_{y}{station_suffix(station)}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def month_index(value):
    try:
        when = date.fromisoformat(value + '-01')
    except (TypeError, ValueError):
        abort(400, 'Choose a valid reporting month.')
    return when.year * 12 + when.month - 1


def month_key(index):
    return f'{index//12:04d}-{index%12+1:02d}'


def history_window(periods):
    available = {p['yr']*12+p['mo']-1:p for p in periods}
    latest = max(available, default=month_index(date.today().strftime('%Y-%m')))
    focus = request.args.get('focus') or request.args.get('anchor') or session.get('report_period')
    anchor = min(month_index(focus), latest) if focus else latest
    fy = (anchor+2)//12
    span = request.args.get('span', 'all')
    first, last = min(available, default=latest), latest
    if span in ('3','6','12'):
        first, last = anchor-int(span)+1, anchor
    elif span in ('fy','prev'):
        year = fy - (span=='prev')
        first, last = year*12-2, min(year*12+9,anchor)
    elif span == 'custom':
        first, last = (month_index(request.args.get(k,'')) for k in ('start','end'))
        if first > last:
            abort(400,'Start must be on or before end.')
    elif span != 'all':
        abort(400,'Invalid history range.')
    length = last-first+1
    current = [p for i,p in available.items() if first<=i<=last]
    previous = [p for i,p in available.items() if first-length<=i<first] if span!='all' else []
    def period_label(a, b):
        y, m = divmod(a, 12)
        year, month = divmod(b, 12)
        end = f"{calendar.month_abbr[month+1]} {year}"
        if a == b:
            return end
        return calendar.month_abbr[m+1] + (f" {y}" if y != year else "") + " – " + end

    return dict(label=period_label(first,last), prior_label=period_label(first-length,first-1),
                span=span, start=month_key(first), end=month_key(last), anchor=month_key(anchor),
                fy=fy, current=current, previous=previous, expected=length,
                prior_start=month_key(first-length), prior_end=month_key(first-1),
                comparable=len(current)==len(previous)==length,
                missing=[month_key(i) for i in range(first,last+1) if i not in available][:12])


def history_suffix():
    if 'start' not in request.args:
        return ''
    return ''.join('_' + month_key(month_index(request.args.get(k,''))) for k in ('start','end'))


def history_export(frame):
    if 'start' not in request.args and 'end' not in request.args:
        return frame
    start,end = (month_index(request.args.get(k,'')) for k in ('start','end'))
    if end < start:
        abort(400,'Invalid period.')
    index = frame['Year'].astype('Int64')*12 + frame['Month'].astype('Int64')-1
    return frame.loc[index.between(start,end)].copy()


@app.route("/export_engineer_calibrations/<int:eng_id>", strict_slashes=False)
def export_engineer_calibrations(eng_id):
    conn = get_db()
    eng = conn.execute("SELECT formal_name, username FROM engineers WHERE id = ?", (eng_id,)).fetchone()
    if not eng:
        conn.close()
        flash("Engineer not found.", "danger")
        return redirect(url_for("history"))

    u, fn = eng["username"], eng["formal_name"]

    cur = conn.cursor()
    cur.execute("PRAGMA table_info(calibrations)")
    cal_cols = [r["name"].lower() for r in cur.fetchall()]

    has_actual = "actual_cal_date" in cal_cols
    has_failed = "failed_date" in cal_cols
    crd_dt_expr = "crd_date" if "crd_date" in cal_cols else "NULL"

    # STRICT RULE:
    # If failed_date exists: Status='Failed', Failed Date=failed_date, Calibration Date=NULL
    # Otherwise: Status='Calibrated', Failed Date=NULL, Calibration Date=actual_cal_date/cal_date
    if has_failed:
        status_expr = "CASE WHEN failed_date IS NOT NULL AND TRIM(failed_date) != '' THEN 'Failed' ELSE 'Calibrated' END"
        fail_dt_expr = "CASE WHEN failed_date IS NOT NULL AND TRIM(failed_date) != '' THEN failed_date ELSE NULL END"
        cal_dt_expr = f"CASE WHEN failed_date IS NOT NULL AND TRIM(failed_date) != '' THEN NULL ELSE {'actual_cal_date' if has_actual else 'cal_date'} END"
    else:
        status_expr = "'Calibrated'"
        fail_dt_expr = "NULL"
        cal_dt_expr = "actual_cal_date" if has_actual else "cal_date"

    query = f"""
        SELECT 
            service_id as [Service ID], 
            model_id as [Model ID], 
            serial_no as [Serial No], 
            {status_expr} as [Status],
            {cal_dt_expr} as [Calibration Date], 
            {fail_dt_expr} as [Failed Date],
            {crd_dt_expr} as [CRD (SSDDATE)],
            printf('%04d-%02d-%02d',cal_year,cal_month,cal_day) as [Reporting Date],
            cal_month as [Month],
            cal_year as [Year],
            category as [Category], 
            CASE WHEN mos = 1 THEN 'Met' ELSE 'Late' END as [TAT Status (MOS)], 
            sender_dept as [Sender Dept], id as [Calibration ID]
        FROM calibrations 
        WHERE LOWER(TRIM(cal_by)) = LOWER(TRIM(?)) 
        ORDER BY cal_date DESC, id DESC
    """
    df_cals = history_export(pd.read_sql(query, conn, params=[u]))
    df_cals = annotate_export(conn, df_cals, u)
    conn.close()

    for d_col in ["Calibration Date", "Failed Date", "CRD (SSDDATE)"]:
        if d_col in df_cals.columns:
            df_cals[d_col] = df_cals[d_col].apply(
                lambda v: str(v)[:10] if pd.notna(v) and str(v).strip() not in ["None", "NaT", ""] else "-")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Unit History"
    navy_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    white_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    reg_font = Font(name="Arial", size=9)
    center = Alignment(horizontal="center", vertical="center")
    thin_border = Border(left=Side(style='thin', color='B0C4DE'), right=Side(style='thin', color='B0C4DE'),
                         top=Side(style='thin', color='B0C4DE'), bottom=Side(style='thin', color='B0C4DE'))

    ws.append(list(df_cals.columns))
    for c_i in range(1, len(df_cals.columns) + 1):
        cell = ws.cell(row=1, column=c_i)
        cell.fill, cell.font, cell.alignment = navy_fill, white_font, center

    for r_i, row in enumerate(df_cals.itertuples(index=False), start=2):
        ws.append(list(row))
        for c_i in range(1, len(df_cals.columns) + 1):
            cell = ws.cell(row=r_i, column=c_i)
            cell.font, cell.alignment, cell.border = reg_font, center, thin_border
            if c_i == 4:
                val = str(cell.value)
                if val == "Calibrated":
                    cell.font = Font(name="Arial", size=9, bold=True, color="198754")
                elif val == "Failed":
                    cell.font = Font(name="Arial", size=9, bold=True, color="DC3545")

    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        ws.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max_len + 3, 14)

    excel_stream = io.BytesIO()
    wb.save(excel_stream)
    excel_stream.seek(0)
    clean_fn = re.sub(r'[^a-zA-Z0-9_]', '_', fn)
    return send_file(excel_stream, as_attachment=True, download_name=f"Unit_History_{clean_fn}{history_suffix()}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/export_station_calibrations/<path:station_name>", strict_slashes=False)
def export_station_calibrations(station_name):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("PRAGMA table_info(calibrations)")
    cal_cols = [r["name"].lower() for r in cur.fetchall()]

    has_actual = "actual_cal_date" in cal_cols
    has_failed = "failed_date" in cal_cols
    crd_dt_expr = "crd_date" if "crd_date" in cal_cols else "NULL"

    st_row = conn.execute("SELECT id, name FROM stations WHERE UPPER(TRIM(name)) = UPPER(TRIM(?))",
                          (station_name,)).fetchone()
    if not st_row:
        conn.close()
        flash("Station not found.", "danger")
        return redirect(url_for("history", mode="station"))

    st_id = st_row["id"]
    if has_failed:
        status_expr = "CASE WHEN c.failed_date IS NOT NULL AND TRIM(c.failed_date) != '' THEN 'Failed' ELSE 'Calibrated' END"
        fail_dt_expr = "CASE WHEN c.failed_date IS NOT NULL AND TRIM(c.failed_date) != '' THEN c.failed_date ELSE NULL END"
        cal_dt_expr = f"CASE WHEN c.failed_date IS NOT NULL AND TRIM(c.failed_date) != '' THEN NULL ELSE {'c.actual_cal_date' if has_actual else 'c.cal_date'} END"
    else:
        status_expr = "'Calibrated'"
        fail_dt_expr = "NULL"
        cal_dt_expr = "c.actual_cal_date" if has_actual else "c.cal_date"

    query = f"""
        SELECT 
            c.service_id as [Service ID], 
            c.model_id as [Model ID], 
            c.serial_no as [Serial No], 
            {status_expr} as [Status],
            {cal_dt_expr} as [Calibration Date], 
            {fail_dt_expr} as [Failed Date],
            {crd_dt_expr} as [CRD (SSDDATE)],
            printf('%04d-%02d-%02d',c.cal_year,c.cal_month,c.cal_day) as [Reporting Date],
            c.cal_month as [Month],
            c.cal_year as [Year],
            c.cal_by as [Calibrated By],
            e.formal_name as [Engineer Name],
            c.category as [Category], 
            CASE WHEN c.mos = 1 THEN 'Met' ELSE 'Late' END as [TAT Status (MOS)], 
            c.sender_dept as [Sender Dept], c.id as [Calibration ID]
        FROM calibrations c
        LEFT JOIN engineers e ON LOWER(TRIM(c.cal_by)) = LOWER(TRIM(e.username))
        WHERE COALESCE((
            SELECT h.station_id FROM engineer_station_history h WHERE h.engineer_id=e.id
            AND h.effective_year*100+h.effective_month <= c.cal_year*100+c.cal_month
            ORDER BY h.effective_year DESC,h.effective_month DESC,h.id DESC LIMIT 1
        ), e.station_id) = ?
        ORDER BY c.cal_date DESC, c.id DESC
    """
    df_cals = history_export(pd.read_sql(query, conn, params=[st_id]))
    df_cals = annotate_export(conn, df_cals)
    conn.close()

    for d_col in ["Calibration Date", "Failed Date", "CRD (SSDDATE)"]:
        if d_col in df_cals.columns:
            df_cals[d_col] = df_cals[d_col].apply(
                lambda v: str(v)[:10] if pd.notna(v) and str(v).strip() not in ["None", "NaT", ""] else "-")

    wb = openpyxl.Workbook()
    ws = wb.active
    sheet_station = re.sub(r'[\\/*?:\[\]]', '-', station_name)
    ws.title = f"{sheet_station[:25]} Units"
    navy_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    white_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    reg_font = Font(name="Arial", size=9)
    center = Alignment(horizontal="center", vertical="center")
    thin_border = Border(left=Side(style='thin', color='B0C4DE'), right=Side(style='thin', color='B0C4DE'),
                         top=Side(style='thin', color='B0C4DE'), bottom=Side(style='thin', color='B0C4DE'))

    ws.append(list(df_cals.columns))
    for c_i in range(1, len(df_cals.columns) + 1):
        cell = ws.cell(row=1, column=c_i)
        cell.fill, cell.font, cell.alignment = navy_fill, white_font, center

    for r_i, row in enumerate(df_cals.itertuples(index=False), start=2):
        ws.append(list(row))
        for c_i in range(1, len(df_cals.columns) + 1):
            cell = ws.cell(row=r_i, column=c_i)
            cell.font, cell.alignment, cell.border = reg_font, center, thin_border
            if c_i == 4:
                val = str(cell.value)
                if val == "Calibrated":
                    cell.font = Font(name="Arial", size=9, bold=True, color="198754")
                elif val == "Failed":
                    cell.font = Font(name="Arial", size=9, bold=True, color="DC3545")

    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        ws.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max_len + 3, 14)

    excel_stream = io.BytesIO()
    wb.save(excel_stream)
    excel_stream.seek(0)
    clean_st = re.sub(r'[^a-zA-Z0-9_]', '_', station_name)
    return send_file(excel_stream, as_attachment=True, download_name=f"Station_Calibrations_{clean_st}{history_suffix()}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# =============================================================================
# UNIFIED QUARTERLY ENGINE (OPTION B: MODEL_GROUPS + PROPORTIONAL LABOR SHARE)
# =============================================================================
def calculate_quarterly_engine(conn, selected_quarter, *, comparison=None):
    periods_db = conn.execute(
        "SELECT DISTINCT cal_year as yr, cal_month as mo FROM main.calibrations WHERE cal_year IS NOT NULL AND cal_month IS NOT NULL ORDER BY yr ASC, mo ASC").fetchall()
    fiscal_quarters_map = {}
    for r in periods_db:
        cal_y, m = int(r["yr"]), int(r["mo"])
        q_label, fiscal_yr, _ = get_keysight_fiscal_info(cal_y, m)
        q_key = f"{q_label} FY'{str(fiscal_yr)[-2:]}"
        if q_key not in fiscal_quarters_map:
            fiscal_quarters_map[q_key] = {"key": q_key, "months": [], "fiscal_yr": fiscal_yr,
                                          "q_num": int(q_label.replace("Q", ""))}
        fiscal_quarters_map[q_key]["months"].append((cal_y, m))

    if not fiscal_quarters_map:
        return [], {}, [], [], [], []

    sorted_quarters = list(fiscal_quarters_map.values())
    sorted_quarters.sort(key=lambda x: (x["fiscal_yr"], x["q_num"]))

    if selected_quarter and selected_quarter.startswith("FULL_FY_"):
        target_fy = int(selected_quarter.replace("FULL_FY_", ""))
        q_key = selected_quarter
        quarter_months = []
        prev_quarter_months = []
        for r in periods_db:
            cal_y, m = int(r["yr"]), int(r["mo"])
            _, fy, _ = get_keysight_fiscal_info(cal_y, m)
            if fy == target_fy:
                quarter_months.append((cal_y, m))
            elif fy == target_fy - 1:
                prev_quarter_months.append((cal_y, m))
        num_months_in_period = max(len(quarter_months), 1)
    else:
        q_key = selected_quarter if selected_quarter in fiscal_quarters_map else sorted_quarters[-1]["key"]
        quarter_months = fiscal_quarters_map[q_key]["months"]
        current_idx = next((i for i, q in enumerate(sorted_quarters) if q["key"] == q_key), -1)
        prev_quarter_months = sorted_quarters[current_idx - 1]["months"] if current_idx > 0 else []
        num_months_in_period = 3.0

    if comparison is not None:
        # The same fiscal windows drive both the labels and the existing KPI engine.
        comparison.update(months=quarter_months, previous=prev_quarter_months,
                          expected=12 if q_key.startswith('FULL_FY_') else 3)

    mec_rows = conn.execute("SELECT id FROM stations WHERE UPPER(name) LIKE '%MEC%'").fetchall()
    mec_active = any(station_active(conn, st["id"], y, m) for st in mec_rows
                     for y, m in quarter_months + prev_quarter_months)
    report_groups = list(CORE_GROUPS)
    if mec_active:
        report_groups.append("MEC Lab")

    model_group_rows = conn.execute("SELECT model_id, group_name FROM model_groups").fetchall()
    model_group_map = {str(r["model_id"]).strip().upper(): canonicalize_group_name(r["group_name"]) for r in
                       model_group_rows if r["model_id"]}

    station_rows_all = conn.execute(
        "SELECT id, name, group_name, is_active, sort_order FROM stations ORDER BY sort_order ASC, name ASC").fetchall()
    station_group_map = {r["id"]: canonicalize_group_name(r["group_name"]) for r in station_rows_all}

    all_engineers = conn.execute("""
        SELECT e.id, e.formal_name, e.username, e.station_id, e.shift_hours, e.custom_target_pi,
               e.activation_date, e.resigned_date
        FROM engineers e

    """).fetchall()

    muted_users = {clean_username(m["username"]) for m in
                   conn.execute("SELECT username FROM ignored_technicians").fetchall()}
    roster_users = {clean_username(e["username"]) for e in all_engineers if clean_username(e["username"])}

    roster = PeriodRoster(conn)

    relevant = model_review_scope(conn, roster)

    def evaluate_quarter(months_list, collect_unmapped=False):
        if not months_list:
            return {}, 0, 0.0, 0.0, None, 0, [], [], [], {"calibrations": 0, "rejections": 0, "rows": []}

        df_c = pd.DataFrame()
        for (cy, cm) in months_list:
            df_m = pd.read_sql(
                "SELECT id, service_id, model_id, serial_no, cal_date, cal_day, cal_month, cal_year, cal_by, category, mos FROM calibrations WHERE cal_year = ? AND cal_month = ?",
                conn, params=[cy, cm])
            if not df_m.empty:
                df_c = pd.concat([df_c, df_m], ignore_index=True)

        if not df_c.empty:
            df_c["clean_by"] = df_c["cal_by"].astype(str).str.strip().str.lower()
            df_c = df_c[df_c["clean_by"].isin(roster_users) & (~df_c["clean_by"].isin(muted_users))].copy()
            df_c = filter_period_rows(conn, df_c, all_engineers, "clean_by", "cal_year", "cal_month", roster=roster)
            df_c = with_tat_status(conn, df_c)
            df_c["clean_model"] = df_c["model_id"].astype(str).str.strip().str.upper()
            df_c["seg_group"] = df_c["clean_model"].map(model_group_map)

        df_a = pd.DataFrame()
        for (cy, cm) in months_list:
            df_m = pd.read_sql(
                "SELECT formal_name, capped_hours, year, month FROM attendance WHERE year = ? AND month = ?", conn,
                params=[cy, cm])
            if not df_m.empty:
                df_a = pd.concat([df_a, df_m], ignore_index=True)
        if not df_a.empty:
            df_a["clean_name"] = df_a["formal_name"].apply(normalize_str)

        df_r = pd.DataFrame()
        for (cy, cm) in months_list:
            df_rej = pd.read_sql(
                "SELECT service_id, model_id, serial_no, cal_by, reject_date, reject_year, reject_month, failure_reason, remark FROM rejection_logs WHERE reject_year = ? AND reject_month = ?",
                conn, params=[cy, cm])
            if not df_rej.empty:
                df_r = pd.concat([df_r, df_rej], ignore_index=True)
        if not df_r.empty:
            df_r["clean_by"] = df_r["cal_by"].astype(str).str.strip().str.lower()
            df_r = df_r[df_r["clean_by"].isin(roster_users) & (~df_r["clean_by"].isin(muted_users))].copy()
            df_r = filter_period_rows(conn, df_r, all_engineers, "clean_by", "reject_year", "reject_month", roster=roster)
            df_r["clean_model"] = df_r["model_id"].astype(str).str.strip().str.upper()
            df_r["seg_group"] = df_r["clean_model"].map(model_group_map)

        # Limit notices only. The engine below still consumes the original frames.
        missing = []
        for frame, prefix in ((df_c, 'cal'), (df_r, 'reject')):
            if frame.empty:
                missing.append(frame)
                continue
            outside = frame.loc[~frame['seg_group'].isin(report_groups)]
            keep = [relevant(row.clean_by, getattr(row, prefix+'_year'), getattr(row, prefix+'_month'),
                             row.cal_day if prefix=='cal' else str(row.reject_date)[8:10])
                    for row in outside.itertuples()]
            missing.append(outside.loc[keep])
        exclusions = model_exclusions(*missing, report_groups)
        unmapped_counter = Counter()
        if collect_unmapped and not missing[0].empty:
            unmatched = missing[0].loc[missing[0]['seg_group'].isna(), 'clean_model']
            unmapped_counter.update(m for m in unmatched if m not in ('','NAN','NONE'))

        assessed_hours = {key: part['capped_hours'].sum() for key, part in
                          df_a.groupby(['clean_name','year','month'], sort=False)} if not df_a.empty else {}
        grp_days = {grp: 0.0 for grp in report_groups}
        grp_errors = {grp: 0 for grp in report_groups}
        ae_station_month_map = {}
        labor_rows = []

        for (cy, cm) in months_list:
            _, m_days = calendar.monthrange(cy, cm)
            m_start, m_end = date(cy, cm, 1), date(cy, cm, m_days)
            m_cals = df_c[(df_c["cal_year"] == cy) & (df_c["cal_month"] == cm)] if not df_c.empty else pd.DataFrame()

            for e in all_engineers:
                if not roster.eligible(e["id"], cy, cm):
                    continue
                u_clean = clean_username(e["username"])
                if not u_clean or u_clean in muted_users:
                    continue
                act_d, res_d = parse_iso_date(e["activation_date"]), parse_iso_date(e["resigned_date"])
                if not act_d or act_d > m_end:
                    continue

                ae_m_cals = m_cals[m_cals["clean_by"] == u_clean] if not m_cals.empty else pd.DataFrame()
                if res_d and res_d < m_start and len(ae_m_cals) == 0:
                    continue

                st_id = roster.station(e["id"],cy,cm)
                st_name = roster.names.get(st_id,"Unassigned")

                ae_station_month_map[(u_clean, cy, cm)] = (st_name, station_group_map.get(st_id))

                fn_norm = normalize_str(e["formal_name"])
                shift = e["shift_hours"] if e["shift_hours"] > 0 else 8.0
                hrs = assessed_hours.get((fn_norm,cy,cm),0.0)
                ae_days = hrs / shift

                if ae_days <= 0:
                    continue

                ae_mapped = ae_m_cals[
                    ae_m_cals["seg_group"].isin(report_groups)] if not ae_m_cals.empty else pd.DataFrame()
                tot_mapped = len(ae_mapped)

                if tot_mapped > 0:
                    grp_counts = ae_mapped["seg_group"].value_counts().to_dict()
                    for grp, cnt in grp_counts.items():
                        share = cnt / float(tot_mapped)
                        alloc_days = ae_days * share
                        grp_days[grp] += alloc_days
                        labor_rows.append([
                            e["formal_name"], e["username"], st_name, cy, cm,
                            round(hrs * share, 1), shift, round(alloc_days, 2), grp, f"{round(share * 100, 1)}%"
                        ])
                else:
                    fb_grp = station_group_map.get(st_id)
                    if fb_grp in grp_days:
                        grp_days[fb_grp] += ae_days
                        labor_rows.append([
                            e["formal_name"], e["username"], st_name, cy, cm,
                            round(hrs, 1), shift, round(ae_days, 2), fb_grp, "100.0% (Fallback)"
                        ])

        if not df_r.empty:
            for _, r in df_r.iterrows():
                r_grp = r["seg_group"]
                if r_grp not in report_groups:
                    continue
                if r_grp in grp_errors:
                    grp_errors[r_grp] += 1

        grp_res = {}
        cal_rows = []
        active_cals_all = df_c[df_c["seg_group"].isin(report_groups)] if not df_c.empty else pd.DataFrame()

        for grp in report_groups:
            grp_cals = active_cals_all[
                active_cals_all["seg_group"] == grp] if not active_cals_all.empty else pd.DataFrame()
            units = len(grp_cals)

            w_num, a_w = 0.0, 0.0
            for cat in TAT_CATEGORIES:
                k_key, weight = cat["key"], cat["weight"]
                c_sub = grp_cals[grp_cals[
                                     "category"].str.strip().str.upper() == k_key.upper()] if not grp_cals.empty else pd.DataFrame()
                if len(c_sub) > 0:
                    pct = int(round(((c_sub["tat_mos"] == 1).sum() / len(c_sub)) * 100.0))
                    w_num += pct * (weight / 100.0)
                    a_w += (weight / 100.0)
            weighted_tat = int(round(w_num / a_w)) if a_w > 0 else None

            d_val = grp_days[grp]
            pi = round(units / d_val, 1) if d_val > 0 else 0.0
            grp_res[grp] = {"units": units, "days": d_val, "pi": pi, "tat": weighted_tat, "errors": grp_errors[grp]}

            if collect_unmapped and comparison is None and not grp_cals.empty:
                for _, r in grp_cals.iterrows():
                    st_nm, _ = ae_station_month_map.get((r["clean_by"], int(r["cal_year"]), int(r["cal_month"])),
                                                        ("Unknown", None))
                    cal_rows.append([
                        r["service_id"], r["model_id"], r["serial_no"], r["cal_date"],
                        r["cal_month"], r["cal_year"], r["cal_by"], r["category"],
                        "Met" if r["mos"] == 1 else "Late", grp, st_nm,
                        r['id'], 'Yes' if r['tat_adjustment_applied'] else 'No',
                        ("'"+r['tat_adjustment_reason']) if r['tat_adjustment_reason'].startswith(('=','+','-','@')) else r['tat_adjustment_reason'],
                        "Met" if r["tat_mos"] == 1 else "Late", "Yes" if r["tat_exception"] else "No"
                    ])

        all_units = sum(g["units"] for g in grp_res.values())
        all_days = sum(g["days"] for g in grp_res.values())
        all_pi = round(all_units / all_days, 1) if all_days > 0 else 0.0
        all_errors = sum(g["errors"] for g in grp_res.values())

        tot_w_num, tot_a_w = 0.0, 0.0
        for cat in TAT_CATEGORIES:
            k_key, weight = cat["key"], cat["weight"]
            c_sub = active_cals_all[active_cals_all[
                                        "category"].str.strip().str.upper() == k_key.upper()] if not active_cals_all.empty else pd.DataFrame()
            if len(c_sub) > 0:
                pct = int(round(((c_sub["tat_mos"] == 1).sum() / len(c_sub)) * 100.0))
                tot_w_num += pct * (weight / 100.0)
                tot_a_w += (weight / 100.0)
        tot_tat = int(round(tot_w_num / tot_a_w)) if tot_a_w > 0 else None

        unmapped_list = [{"model_id": m_id, "count": cnt} for m_id, cnt in unmapped_counter.most_common()]
        return grp_res, all_units, all_days, all_pi, tot_tat, all_errors, cal_rows, labor_rows, unmapped_list, exclusions

    cur_grp, cur_tot_u, cur_tot_d, cur_tot_pi, cur_tot_tat, cur_tot_err, raw_calibrations_rows, raw_labor_rows, unmapped_models_in_quarter, excluded_models = evaluate_quarter(
        quarter_months, collect_unmapped=True)
    prev_grp, prev_tot_u, prev_tot_d, prev_tot_pi, prev_tot_tat, prev_tot_err, _, _, _, _ = evaluate_quarter(
        prev_quarter_months, collect_unmapped=False)

    if comparison is not None and prev_quarter_months:
        comparison['values'] = (prev_tot_u, prev_tot_pi, prev_tot_tat, quality_percent(prev_tot_u, prev_tot_err))
    quarterly_group_data = []
    for grp in report_groups:
        supporting_stations = [
            s["name"] for s in station_rows_all
            if any(station_active(conn, s["id"], y, m) for y, m in quarter_months)
            and canonicalize_group_name(s["group_name"]) == grp
        ]
        grp_m = cur_grp.get(grp, {"units": 0, "days": 0.0, "pi": 0.0, "tat": None, "errors": 0})
        prev_m = prev_grp.get(grp, {"pi": None, "tat": None, "errors": None})

        pi_diff = round(grp_m["pi"] - prev_m["pi"], 1) if (prev_m["pi"] is not None and prev_m["pi"] > 0) else None
        qoq_pi_str = "N/A" if pi_diff is None else f"+{pi_diff:.1f}" if (pi_diff and pi_diff > 0) else (
            f"{pi_diff:.1f}" if (pi_diff and pi_diff < 0) else "(-)")

        tat_diff = int(round(grp_m["tat"] - prev_m["tat"])) if grp_m["tat"] is not None and prev_m["tat"] is not None else None
        qoq_tat_str = "N/A" if tat_diff is None else f"+{tat_diff}%" if (tat_diff and tat_diff > 0) else (
            f"{tat_diff}%" if (tat_diff and tat_diff < 0) else "(-)")

        err_diff = int(grp_m["errors"] - prev_m["errors"]) if prev_m["errors"] is not None else None
        qoq_err_str = "N/A" if err_diff is None else f"+{err_diff}" if (err_diff and err_diff > 0) else (
            f"{err_diff}" if (err_diff and err_diff < 0) else "(-)")

        vol = grp_m["units"]
        avg_mo = int(round(vol / float(num_months_in_period)))
        errs = grp_m["errors"]
        qual = quality_percent(vol, errs)

        quarterly_group_data.append({
            "group_name": grp,
            "supporting_stations": ", ".join(supporting_stations) or "Model-Mapped",
            "volume": vol,
            "avg_monthly_output": avg_mo,
            "pi": grp_m["pi"],
            "qoq_pi_str": qoq_pi_str,
            "qoq_pi_val": pi_diff or 0.0,
            "tat": grp_m["tat"],
            "tat_met": grp_m["tat"] is not None and grp_m["tat"] >= 90,
            "qoq_tat_str": qoq_tat_str,
            "qoq_tat_val": tat_diff or 0,
            "errors": errs,
            "qoq_err_str": qoq_err_str,
            "qoq_err_val": err_diff or 0,
            "quality": qual,
            "quality_met": qual is not None and qual >= 98.0
        })

    tot_pi_diff = round(cur_tot_pi - prev_tot_pi, 1) if (prev_tot_pi and prev_tot_pi > 0) else None
    tot_tat_diff = int(round(cur_tot_tat - prev_tot_tat)) if cur_tot_tat is not None and prev_tot_tat is not None else None
    tot_err_diff = int(cur_tot_err - prev_tot_err) if prev_quarter_months and prev_tot_err is not None else None

    overall_row = {
        "group_name": "OVERALL",
        "supporting_stations": "All Active Stations",
        "volume": cur_tot_u,
        "avg_monthly_output": int(round(cur_tot_u / float(num_months_in_period))),
        "pi": cur_tot_pi,
        "qoq_pi_str": "N/A" if tot_pi_diff is None else f"+{tot_pi_diff:.1f}" if (tot_pi_diff and tot_pi_diff > 0) else (
            f"{tot_pi_diff:.1f}" if (tot_pi_diff and tot_pi_diff < 0) else "(-)"),
        "qoq_pi_val": tot_pi_diff or 0.0,
        "tat": cur_tot_tat,
        "tat_met": cur_tot_tat is not None and cur_tot_tat >= 90,
        "qoq_tat_str": "N/A" if tot_tat_diff is None else f"+{tot_tat_diff}%" if (tot_tat_diff and tot_tat_diff > 0) else (
            f"{tot_tat_diff}%" if (tot_tat_diff and tot_tat_diff < 0) else "(-)"),
        "qoq_tat_val": tot_tat_diff or 0,
        "errors": cur_tot_err,
        "qoq_err_str": "N/A" if tot_err_diff is None else f"+{tot_err_diff}" if (tot_err_diff and tot_err_diff > 0) else (
            f"{tot_err_diff}" if (tot_err_diff and tot_err_diff < 0) else "(-)"),
        "qoq_err_val": tot_err_diff or 0,
        "quality": quality_percent(cur_tot_u, cur_tot_err),
        "quality_met": (cur_tot_u - cur_tot_err) / cur_tot_u >= 0.98 if cur_tot_u > 0 else False
    }

    return quarterly_group_data, overall_row, raw_calibrations_rows, raw_labor_rows, excluded_models, unmapped_models_in_quarter


@app.route("/analytics", strict_slashes=False)
def analytics():
    conn = get_reporting_db()
    periods_db = conn.execute(
        "SELECT DISTINCT cal_year as yr, cal_month as mo FROM main.calibrations WHERE cal_year IS NOT NULL AND cal_month IS NOT NULL ORDER BY yr ASC, mo ASC").fetchall()
    if not periods_db:
        conn.close()
        return render_template("analytics.html", has_data=False)

    timeline, fiscal_quarters_map = [], {}
    for r in periods_db:
        cal_y, m = int(r["yr"]), int(r["mo"])
        q_label, fiscal_yr, q_key = get_keysight_fiscal_info(cal_y, m)
        if q_key not in fiscal_quarters_map:
            (sy, start), _, (ey, end) = quarter_months_for_key(q_key)
            span = f"{calendar.month_abbr[start]} {sy}\u2013{calendar.month_abbr[end]} {ey}"
            fiscal_quarters_map[q_key] = {"key": q_key, "label": q_key.replace("'", "") + "  " + span, "fiscal_yr": fiscal_yr,
                                          "q_num": int(q_label.replace("Q", ""))}

        timeline.append({
            "cal_year": cal_y, "fiscal_year": fiscal_yr, "month_num": m,
            "month_name": calendar.month_abbr[m], "label": f"{calendar.month_abbr[m]} '{str(cal_y)[-2:]}",
            "quarter": q_label, "fiscal_year_label": f"FY'{str(fiscal_yr)[-2:]}"
        })

    available_quarters = list(fiscal_quarters_map.values())
    available_quarters.sort(key=lambda x: (x["fiscal_yr"], x["q_num"]), reverse=True)

    distinct_fy = sorted(list(set(t["fiscal_year"] for t in timeline)), reverse=True)
    for fy in distinct_fy:
        available_quarters.append({
            "key": f"FULL_FY_{fy}",
            "label": f"FY{str(fy)[-2:]} · Full year",
            "fiscal_yr": fy,
            "q_num": 99
        })

    valid_keys = {q["key"] for q in available_quarters}
    req_quarter = request.args.get("quarter")
    if not req_quarter:
        req_quarter = report_quarter(session.get("report_period"))
    selected_quarter = req_quarter if (req_quarter and req_quarter in valid_keys) else available_quarters[0]["key"]

    try:
        pi_benchmark = lab_pi_target(conn)
        trends = report_cache.calculate(conn, ('trends',), lambda: _trend_data(conn, timeline))
        group_data, overall, excluded, unmapped, comparison = report_cache.calculate(
            conn, ('analytics', selected_quarter), lambda: _period_data(conn, selected_quarter))
    finally:
        conn.close()

    today = date.today()
    _, current_fy, current_quarter = get_keysight_fiscal_info(today.year, today.month)
    active_period = selected_quarter in (current_quarter, f"FULL_FY_{current_fy}")
    months = [f'{y:04d}-{m:02d}' for y, m in comparison['months']]
    # Keep an existing month within the fiscal selection when linking back to monthly reports.
    linked_month = session.get('report_period')
    if months and linked_month not in months:
        linked_month = max(months)
    return render_template(
        "analytics.html", has_data=True, active_period=active_period, lab_pi_target=pi_benchmark, comparison=comparison, timeline_json=json.dumps(timeline),
        linked_month=linked_month, unavailable_quarter=req_quarter if req_quarter not in valid_keys else None,
        publication=published_link(selected_quarter.replace("'", "")),
        available_quarters=available_quarters, selected_quarter=selected_quarter,
        quarterly_group_data=group_data, overall_row=overall, unmapped_models_in_quarter=unmapped,
        excluded_models=excluded, target_groups=ALL_TARGET_GROUPS, **trends)


def _period_data(conn, quarter):
    comparison = {}
    groups, overall, _, _, excluded, unmapped = calculate_quarterly_engine(conn, quarter, comparison=comparison)
    return groups, overall, excluded, unmapped, comparison


def _trend_data(conn, timeline):
    roster = PeriodRoster(conn)
    active_engineers = conn.execute(
        "SELECT e.id, e.formal_name, e.username, e.station_id, e.shift_hours, e.activation_date, e.resigned_date FROM engineers e ").fetchall()
    muted_users = {clean_username(m["username"]) for m in
                   conn.execute("SELECT username FROM ignored_technicians").fetchall()}
    roster_usernames = {clean_username(e["username"]) for e in active_engineers if
                        clean_username(e["username"]) and clean_username(e["username"]) not in muted_users}

    df_cals_all = pd.read_sql("SELECT id, category, mos, cal_by, cal_year, cal_month, model_id FROM calibrations", conn)
    df_cals_all = with_tat_status(conn, df_cals_all)
    if not df_cals_all.empty:
        df_cals_all["clean_by"] = df_cals_all["cal_by"].astype(str).str.strip().str.lower()
        df_cals_all = df_cals_all[df_cals_all["clean_by"].isin(roster_usernames)]
        df_cals_all = filter_period_rows(conn, df_cals_all, active_engineers, "clean_by", "cal_year", "cal_month", roster=roster)

    monthly_volumes = {}
    if not df_cals_all.empty:
        monthly_volumes = df_cals_all.groupby(['clean_by','cal_year','cal_month']).size().to_dict()
        df_cals_all['trend_category'] = df_cals_all["category"].astype(str).str.strip().str.upper()
    trend_counts = {}
    if not df_cals_all.empty:
        for key, rows in df_cals_all.groupby(['trend_category','cal_year','cal_month'], sort=False):
            trend_counts[key] = (len(rows), (rows['tat_mos'] == 1).sum())
    four_panel_data = {}
    for cat in TAT_CATEGORIES:
        k, lbl = cat["key"], cat["label"]
        vols, mos_pcts = [], []
        for item in timeline:
            cy, m = item["cal_year"], item["month_num"]
            tot_cnt, met = trend_counts.get((k, cy, m), (0, 0))
            vols.append(tot_cnt)
            mos_pcts.append(round((met / tot_cnt) * 100.0, 1) if tot_cnt > 0 else 0.0)

        valid_vols = [v for v in vols if v > 0]
        avg_vol = int(round(sum(valid_vols) / len(valid_vols))) if valid_vols else 0
        valid_mos = [p for p, v in zip(mos_pcts, vols) if v > 0]
        avg_mos = round(sum(valid_mos) / len(valid_mos), 1) if valid_mos else 0.0
        four_panel_data[k] = {"label": lbl, "volumes": vols, "mos_percentages": mos_pcts, "avg_volume": avg_vol,
                              "avg_mos": avg_mos}

    df_att_all = pd.read_sql("SELECT formal_name, capped_hours, year, month FROM attendance", conn)
    if not df_att_all.empty:
        df_att_all["clean_name"] = df_att_all["formal_name"].apply(normalize_str)
    df_rejs_all = pd.read_sql("SELECT cal_by, reject_year, reject_month FROM rejection_logs", conn)
    if not df_rejs_all.empty:
        df_rejs_all["clean_by"] = df_rejs_all["cal_by"].astype(str).str.strip().str.lower()
        df_rejs_all = df_rejs_all[df_rejs_all["clean_by"].isin(roster_usernames)]
        df_rejs_all = filter_period_rows(conn, df_rejs_all, active_engineers, "clean_by", "reject_year", "reject_month", roster=roster)

    monthly_labels, monthly_pi_vols, monthly_pis = [], [], []
    monthly_qualities, monthly_errors = [], []

    hours_by_month = {key: part["capped_hours"].sum() for key, part in
                      df_att_all.groupby(["clean_name","year","month"],sort=False)} if not df_att_all.empty else {}
    for item in timeline:
        cy, cm = item["cal_year"], item["month_num"]
        monthly_labels.append(item["label"])

        c_m = df_cals_all[(df_cals_all["cal_year"] == cy) & (
                    df_cals_all["cal_month"] == cm)] if not df_cals_all.empty else pd.DataFrame()
        u_cnt = len(c_m)
        monthly_pi_vols.append(u_cnt)

        _, m_days = calendar.monthrange(cy, cm)
        m_start, m_end = date(cy, cm, 1), date(cy, cm, m_days)
        tot_days = 0.0
        for e in active_engineers:
            if not roster.eligible(e["id"], cy, cm):
                continue
            u_clean = clean_username(e["username"])
            if not u_clean or u_clean in muted_users:
                continue
            act_d, res_d = parse_iso_date(e["activation_date"]), parse_iso_date(e["resigned_date"])
            if not act_d or act_d > m_end:
                continue
            u_m_cnt = monthly_volumes.get((u_clean,cy,cm),0)
            if res_d and res_d < m_start and u_m_cnt == 0:
                continue
            fn_norm = normalize_str(e["formal_name"])
            shift = e["shift_hours"] if e["shift_hours"] > 0 else 8.0
            hrs = hours_by_month.get((fn_norm, cy, cm), 0.0)
            tot_days += (hrs / shift)

        pi_val = round(u_cnt / tot_days, 1) if tot_days > 0 else 0.0
        monthly_pis.append(pi_val)

        r_cnt = len(df_rejs_all[(df_rejs_all["reject_year"] == cy) & (
                    df_rejs_all["reject_month"] == cm)]) if not df_rejs_all.empty else 0
        monthly_errors.append(r_cnt)
        q_pct = quality_percent(u_cnt, r_cnt)
        monthly_qualities.append(q_pct)

    return dict(four_panel_data=four_panel_data, monthly_labels=json.dumps(monthly_labels),
                monthly_pi_vols=json.dumps(monthly_pi_vols), monthly_pis=json.dumps(monthly_pis),
                monthly_qualities=json.dumps(monthly_qualities), monthly_errors=json.dumps(monthly_errors))


@app.route("/download_unmapped_models", strict_slashes=False)
def download_unmapped_models():
    with closing(get_reporting_db()) as conn:
        relevant = model_review_scope(conn)
        counts = Counter()
        for user,model,year,month,day in conn.execute("""
            SELECT LOWER(TRIM(cal_by)),UPPER(TRIM(model_id)),cal_year,cal_month,cal_day
            FROM calibrations WHERE UPPER(TRIM(model_id)) NOT IN
                (SELECT UPPER(TRIM(model_id)) FROM model_groups WHERE model_id IS NOT NULL)
        """):
            if model and model not in ('NAN','NONE') and relevant(user,year,month,day):
                counts[model] += 1
        rows = [dict(model_id=m,unit_count=n) for m,n in counts.most_common()]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Unmapped Models"

    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    white_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    center = Alignment(horizontal="center", vertical="center")

    headers = ["Model ID", "Unit Count", "Group Name (Required)"]
    ws.append(headers)
    for i in range(1, 4):
        c = ws.cell(row=1, column=i)
        c.fill, c.font, c.alignment = header_fill, white_font, center

    for r in rows:
        ws.append([r["model_id"], r["unit_count"], ""])

    ws_ref = wb.create_sheet(title="Allowed Groups")
    ws_ref.append(["Available Core Groups:"])
    ws_ref.cell(row=1, column=1).font = Font(bold=True)
    for grp in ALL_TARGET_GROUPS:
        ws_ref.append([grp])

    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        ws.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max_len + 3, 16)

    excel_stream = io.BytesIO()
    wb.save(excel_stream)
    excel_stream.seek(0)
    return send_file(
        excel_stream,
        as_attachment=True,
        download_name="Unmapped_Models_Template.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )


@app.route("/upload_model_groups_bulk", methods=["POST"], strict_slashes=False)
def upload_model_groups_bulk():
    f = request.files.get("model_file")
    if not f or f.filename == "":
        flash("Please select an Excel file containing mapped models.", "warning")
        return redirect(url_for("analytics"))

    try:
        df = pd.read_excel(f)
        cols = {str(c).strip().lower(): c for c in df.columns}
        m_col = _resolve_col(cols, ["model id", "modelid", "model_id", "model"], None)
        g_col = _resolve_col(cols, ["group name", "groupname", "group_name", "group"], None)

        if not m_col or not g_col:
            flash("Excel file must contain 'Model ID' and 'Group Name' columns.", "danger")
            return redirect(url_for("analytics"))

        df = df.dropna(subset=[m_col, g_col])
        conn = get_db()
        cur = conn.cursor()
        saved = 0
        for _, r in df.iterrows():
            m_val = str(r[m_col]).strip().upper()
            g_val = canonicalize_group_name(str(r[g_col]).strip())
            if m_val and g_val and m_val != "NAN":
                cur.execute("""
                    INSERT INTO model_groups (model_id, group_name) VALUES (?, ?)
                    ON CONFLICT(model_id) DO UPDATE SET group_name = excluded.group_name
                """, (m_val, g_val))
                saved += 1
        conn.commit()
        conn.close()
        flash(f"Successfully mapped {saved} model(s) from Excel file!", "success")
    except Exception as e:
        flash(f"Error processing model mapping file: {e}", "danger")

    return redirect(url_for("analytics"))


@app.route("/export_quarterly_data", strict_slashes=False)
def export_quarterly_data():
    conn = get_reporting_db()
    req_quarter = request.args.get("quarter")
    periods_db = conn.execute(
        "SELECT DISTINCT cal_year as yr, cal_month as mo FROM main.calibrations WHERE cal_year IS NOT NULL AND cal_month IS NOT NULL ORDER BY yr ASC, mo ASC").fetchall()
    if not periods_db:
        conn.close()
        flash("No calibration data available.", "warning")
        return redirect(url_for("analytics"))

    fiscal_quarters_map = {}
    for r in periods_db:
        cal_y, m = int(r["yr"]), int(r["mo"])
        q_label, fiscal_yr, _ = get_keysight_fiscal_info(cal_y, m)
        q_key = f"{q_label} FY'{str(fiscal_yr)[-2:]}"
        fiscal_quarters_map[q_key] = True
        fiscal_quarters_map[f"FULL_FY_{fiscal_yr}"] = True

    latest_quarter = get_keysight_fiscal_info(int(periods_db[-1]["yr"]), int(periods_db[-1]["mo"]))[2]
    selected_quarter = req_quarter if req_quarter in fiscal_quarters_map else latest_quarter
    quarterly_group_data, overall_row, raw_calibrations_rows, raw_labor_rows, excluded_models, _ = calculate_quarterly_engine(conn,
                                                                                                                selected_quarter)
    display_hours = show_working_hours(conn)
    conn.close()

    wb = openpyxl.Workbook()
    header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    sub_fill = PatternFill(start_color="334155", end_color="334155", fill_type="solid")
    overall_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    white_font, reg_font = Font(name="Arial", size=10, bold=True, color="FFFFFF"), Font(name="Arial", size=9)
    bold_dark = Font(name="Arial", size=9, bold=True, color="000000")
    center = Alignment(horizontal="center", vertical="center")
    thin_border = Border(left=Side(style='thin', color='B0C4DE'), right=Side(style='thin', color='B0C4DE'),
                         top=Side(style='thin', color='B0C4DE'), bottom=Side(style='thin', color='B0C4DE'))

    ws_sum = wb.active
    ws_sum.title = "Quarterly Summary"
    annual = selected_quarter.startswith('FULL_FY_')
    change_label = 'YoY' if annual else 'QoQ'
    ws_sum.append(
        ["Segment Group", "Assigned Stations", "Total Volume", "Avg Monthly Output", "Fiscal Year P.I." if annual else "Quarterly P.I.", f"{change_label} Δ P.I.",
         "Weighted TAT %", f"{change_label} Δ TAT", "Rejections", f"{change_label} Δ Rej", "Quality %"])
    for c_i in range(1, 12):
        c = ws_sum.cell(row=1, column=c_i)
        c.fill, c.font, c.alignment = header_fill, white_font, center

    r_idx = 2
    for g in quarterly_group_data:
        ws_sum.append([
            g["group_name"], g["supporting_stations"], g["volume"],
            g["avg_monthly_output"], g["pi"], g["qoq_pi_str"],
            f"{g['tat']}%" if g['tat'] is not None else 'N/A', g["qoq_tat_str"], g["errors"],
            g["qoq_err_str"], quality_label(g['quality'])
        ])
        for c_i in range(1, 12):
            cell = ws_sum.cell(row=r_idx, column=c_i)
            cell.font, cell.alignment, cell.border = reg_font, center, thin_border
        r_idx += 1

    ws_sum.append([
        overall_row["group_name"], overall_row["supporting_stations"], overall_row["volume"],
        overall_row["avg_monthly_output"], overall_row["pi"], overall_row["qoq_pi_str"],
        f"{overall_row['tat']}%" if overall_row['tat'] is not None else 'N/A', overall_row["qoq_tat_str"], overall_row["errors"],
        overall_row["qoq_err_str"], quality_label(overall_row['quality'])
    ])
    for c_i in range(1, 12):
        cell = ws_sum.cell(row=r_idx, column=c_i)
        cell.fill, cell.font, cell.alignment, cell.border = overall_fill, bold_dark, center, thin_border

    ws_cal = wb.create_sheet(title="Calibrations Breakdown")
    ws_cal.append(["Service ID", "Model ID", "Serial No", "Cal Date", "Month", "Year", "CalBy", "Category", "MOS",
                   "Assigned Group", "AE Station", "Calibration ID", "Unit TAT Adjustment Applied", "Unit TAT Adjustment Justification", "Effective TAT Status", "TAT Exception Applied"])
    for c_i in range(1, ws_cal.max_column + 1):
        c = ws_cal.cell(row=1, column=c_i)
        c.fill, c.font, c.alignment = sub_fill, white_font, center
    for r in raw_calibrations_rows:
        ws_cal.append(r)

    ws_excluded = wb.create_sheet(title="Excluded Model Records")
    ws_excluded.append(["Model ID", "Excluded Calibration Units", "Excluded Rejection Records"])
    for row in excluded_models.get("rows", []):
        ws_excluded.append([row["model_id"], row["calibrations"], row["rejections"]])
    ws_excluded.append(["TOTAL", excluded_models.get("calibrations", 0), excluded_models.get("rejections", 0)])
    export_sheets = [ws_sum, ws_cal, ws_excluded]
    if display_hours:
        ws_labor = wb.create_sheet(title="Labor & Working Days")
        ws_labor.append(
            ["Engineer Name", "Username", "Home Station", "Year", "Month", "Working Hours", "Shift", "Effective Days",
             "Assigned Group", "Labor Share"])
        for c_i in range(1, 11):
            c = ws_labor.cell(row=1, column=c_i)
            c.fill, c.font, c.alignment = sub_fill, white_font, center
        for r in raw_labor_rows:
            ws_labor.append(r)

        export_sheets.append(ws_labor)

    for sheet in export_sheets:
        for col in sheet.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            sheet.column_dimensions[openpyxl.utils.get_column_letter(col[0].column)].width = max(max_len + 3, 14)

    excel_stream = io.BytesIO()
    wb.save(excel_stream)
    excel_stream.seek(0)
    clean_q = re.sub(r'[^a-zA-Z0-9_]', '_', selected_quarter)
    return send_file(excel_stream, as_attachment=True, download_name=f"Quarterly_Calculation_Audit_{clean_q}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/export_quarterly_pptx", strict_slashes=False)
def export_quarterly_pptx():
    req_quarter = request.args.get("quarter")
    if req_quarter and req_quarter.startswith("FULL_FY_"):
        flash(
            "Quarterly PowerPoint slides are disabled for Full Fiscal Year views. Please select an individual quarter.",
            "info")
        return redirect(url_for("analytics", quarter=req_quarter))

    result = _quarterly_slides(req_quarter)
    if not result:
        flash("No calibration data available to export.", "warning")
        return redirect(url_for("analytics"))
    ppt_stream, filename, _ = result
    return send_file(
        ppt_stream,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation"
    )


def _quarterly_slides(quarter, *, publishing=False, legacy_preview=None):
    with closing(get_reporting_db()) as conn:
        rows = conn.execute("""SELECT DISTINCT cal_year, cal_month FROM main.calibrations
            WHERE cal_year IS NOT NULL AND cal_month IS NOT NULL ORDER BY cal_year, cal_month""")
        available = {get_keysight_fiscal_info(int(y), int(m))[2]: None for y, m in rows}
        if quarter not in available:
            if publishing:
                abort(400, "Choose an available fiscal quarter.")
            if not available:
                return None
            quarter = next(reversed(available))
        stream = generate_quarterly_deck(conn, quarter, calculate_quarterly_engine, legacy_preview=legacy_preview)
    clean_q = re.sub(r'[^a-zA-Z0-9_]', '_', quarter)
    return stream, f"Quarterly_Report_Slides_{clean_q}.pptx", quarter.replace("'", "")


def _publication_slides(period, station, quarter, *, legacy_preview=None):
    if quarter is not None:
        if station or period:
            abort(400, "Quarterly reports cover all stations.")
        return _quarterly_slides(quarter, publishing=True, legacy_preview=legacy_preview)
    stream, filename, when = _monthly_slides(period, station)
    return stream, filename, when.strftime('%B %Y')


def _monthly_slides(period, station):
    try:
        when = date.fromisoformat(period + "-01")
    except ValueError:
        abort(400, "Choose a valid reporting month.")
    conn = get_reporting_db()
    try:
        stream = generate_monthly_deck(conn, when.year, when.month, station=station)
        if stream is None:
            abort(404, "No assessed slides for this station and month.")
    finally:
        conn.close()
    filename = f"Cal_Lab_Output_Tracking_{calendar.month_abbr[when.month]}_{when.year}{station_suffix(station)}.pptx"
    return stream, filename, when


@app.route("/export_pptx", strict_slashes=False)
def export_pptx():
    period = request.args.get("period", session.get("report_period", "2026-08"))
    stream, filename, _ = _monthly_slides(period, request.args.get("station", ""))
    return send_file(stream, as_attachment=True, download_name=filename,
                     mimetype="application/vnd.openxmlformats-officedocument.presentationml.presentation")


@app.get('/publications')
def publication_centre():
    if g.access_user['role'] != 'owner':
        abort(403)
    period = request.args.get('period') or session.get('report_period')
    ctx = monthly_dashboard_context(period, daily=False)
    selected = ctx['selected_period']
    if period and period != selected:
        abort(400, 'This reporting month has no source records.')
    stations = list(ctx['station_metrics'])
    station = request.args.get('station', session.get('report_station', ''))
    reports = slide_publish.library(app.instance_path)
    for item in reports:
        if item['month'] == ctx['report_period'] and item['station'] and item['station'] not in stations:
            stations.append(item['station'])
    quarter = get_keysight_fiscal_info(ctx['rep_year'], ctx['rep_month'])[2]
    with closing(get_db()) as db:
        if station and station not in stations:
            if not db.execute('SELECT 1 FROM stations WHERE name=?', (station,)).fetchone():
                abort(400, 'Choose a valid station.')
            stations.append(station)
        months = {(y,m) for y,m in db.execute('SELECT DISTINCT cal_year,cal_month FROM calibrations')}
    coverage = sum(pair in months for pair in quarter_months_for_key(quarter))
    monthly = [r for r in reports if r['scope'] == (ctx['report_period'], station)]
    quarterly = [r for r in reports if r['scope'] == (quarter.replace("'", ""), '')]
    session.update(report_period=selected, report_station=station)
    return render_template('publication_centre.html', **ctx, selected_station=station, station_options=stations,
                           monthly=monthly, quarterly=quarterly, quarter=quarter, coverage=coverage,
                           has_month=station in ctx['station_metrics'] if station else not ctx['empty'])


@app.get('/reports/published')
def published_reports():
    quarterly = request.args.get('view') == 'quarterly'
    reports = [r for r in slide_publish.library(app.instance_path) if r['quarterly']==quarterly]
    years = sorted({r['fy'] for r in reports}, reverse=True)
    fy = request.args.get('fy',type=int)
    return render_template('published_reports.html', quarterly=quarterly, years=years, fy=fy,
                           reports=[r for r in reports if not fy or r['fy']==fy])


def published_link(month, station=''):
    if not g.get('access_user'):
        return None
    return next((r for r in slide_publish.library(app.instance_path)
                 if r['month']==month and r['station']==station), None)


@app.get("/api/publications")
def publications():
    if g.access_user['role'] != 'owner':
        abort(403)
    with slide_publish.store(app.instance_path) as db:
        try:
            settings = slide_publish._settings()
        except (OSError, ValueError, AttributeError):
            return jsonify(message='Check the private Drive settings on the server.'), 503
        return jsonify(reports=slide_publish.history(db, settings, migrate=True),
                       recipients=[r for r in slide_publish.contacts(db) if r['enabled']])


@app.post("/api/publications/preview")
def publication_preview():
    if g.access_user['role'] != 'owner':
        abort(403)
    station = request.form.get('station', '')
    period = request.form.get('period', '')
    quarter = request.form.get('quarter')
    folder = slide_publish._settings()['DRIVE_FOLDER_ID'].strip()

    def fingerprint():
        baseline = slide_publish.archive_baseline(app.instance_path, quarter)
        legacy = io.BytesIO() if baseline and not baseline['layout_key'] else None
        stream, filename, label = _publication_slides(period, station, quarter, legacy_preview=legacy)
        key = slide_publish._report_key(folder, filename, station, stream.getvalue())
        if baseline:
            previous = slide_publish._report_key(folder, filename, station, legacy.getvalue()) if legacy else None
            key = slide_publish.match_archive_layout(app.instance_path, baseline, key, previous)
        return dict(key=key, content_key=slide_publish.content_key(stream.getvalue()),
                    filename=filename, month=label, destination=' / '.join(slide_publish.folder_names(label)))

    with closing(get_db()) as reader:
        return jsonify(report_cache.calculate(reader, ('slides', period, station, folder, quarter), fingerprint))


@app.get("/api/publications/progress")
def publication_progress():
    if g.access_user['role'] != 'owner':
        abort(403)
    with slide_publish.store(app.instance_path) as db:
        row = db.execute('SELECT state FROM reports WHERE key=? AND busy_until>?',
                         (request.args.get('key', ''), datetime.now().timestamp())).fetchone()
        return jsonify(stage=json.loads(row['state']).get('stage') if row else None)


@app.post("/api/publications/verify")
def verify_publication():
    if g.access_user['role'] != 'owner':
        abort(403)
    return slide_publish.verify_access(app.instance_path, request.form.get('key', ''), g.access_user['username'])


@app.post("/api/publish_slides")
def publish_slides():
    if g.access_user['role'] != 'owner':
        abort(403)
    station = request.form.get('station', '')
    quarter = request.form.get('quarter')
    if quarter is not None and not request.form.get('expected'):
        abort(400, "Preview the quarter before publishing.")
    stream, filename, label = _publication_slides(request.form.get('period', ''), station, quarter)
    return slide_publish.publish(app.instance_path, actor=g.access_user['username'],
                                 emails=request.form.getlist('recipient'), expected=request.form.get('expected'),
                                 deck=stream.getvalue(), filename=filename, month=label, station=station)


@app.post("/api/publications/share")
def share_publication():
    if g.access_user['role'] != 'owner':
        abort(403)
    return slide_publish.publish(app.instance_path, actor=g.access_user['username'],
                                 emails=request.form.getlist('recipient'), key=request.form.get('key', ''))


@app.route("/history", strict_slashes=False)
def history():
    session.setdefault('tat_rule_token', secrets.token_urlsafe(32))
    conn = get_reporting_db()
    mode = request.args.get("mode", "station" if session.get("report_station") else "engineer")
    show_resigned = request.args.get("show_resigned") == "1"
    today = date.today()

    all_engineers = conn.execute(
        "SELECT e.id, e.formal_name, e.display_name, e.username, e.station_id, e.custom_target_pi, s.name as station_name, e.shift_hours, e.joined_date, e.activation_date, e.resigned_date FROM engineers e LEFT JOIN stations s ON e.station_id = s.id  ORDER BY e.formal_name").fetchall()
    all_engineers = keep_engineers(conn, all_engineers)
    filtered_engineers = []
    for e in all_engineers:
        res_d = parse_iso_date(e["resigned_date"])
        from staff_lifecycle import managed, state_at
        is_resigned = state_at(conn, e['id']) == 'departed' if managed(conn,e['id']) else res_d and res_d <= today
        e_dict = dict(e)
        e_dict["is_resigned"] = is_resigned
        if not is_resigned or show_resigned:
            filtered_engineers.append(e_dict)

    stations = conn.execute(
        "SELECT id, name, sort_order, target_pi FROM stations ORDER BY sort_order ASC, name ASC").fetchall()
    stations = keep_stations(conn, stations)
    valid_station_names = [s["name"] for s in stations]
    periods_raw = conn.execute("""
            SELECT DISTINCT CAST(cal_year AS INTEGER) as yr, CAST(cal_month AS INTEGER) as mo 
            FROM main.calibrations
            WHERE cal_year IS NOT NULL AND cal_month IS NOT NULL
            UNION 
            SELECT DISTINCT CAST(year AS INTEGER) as yr, CAST(month AS INTEGER) as mo 
            FROM main.attendance
            WHERE year IS NOT NULL AND month IS NOT NULL
            ORDER BY yr ASC, mo ASC
        """).fetchall()

    # Deduplicate strictly in Python as well
    seen_periods = set()
    periods = []
    for r in periods_raw:
        if r["yr"] and r["mo"]:
            pair = (int(r["yr"]), int(r["mo"]))
            if pair not in seen_periods:
                seen_periods.add(pair)
                periods.append({"yr": pair[0], "mo": pair[1]})

    sources = {}
    def history_sources(peers):
        # Both comparison windows use the same underlying records.
        key = tuple(e['id'] for e in peers)
        if key in sources:
            return sources[key]
        placeholders = ','.join('?' for _ in peers) or 'NULL'
        units = pd.read_sql(
            f"SELECT id, LOWER(TRIM(cal_by)) AS cal_by_clean, category, mos, cal_year, cal_month, model_id "
            f"FROM calibrations WHERE LOWER(TRIM(cal_by)) IN ({placeholders})", conn,
            params=[clean_username(e['username']) for e in peers])
        units = with_tat_status(conn, units)
        by_month = dict(tuple(units.groupby(['cal_by_clean','cal_year','cal_month'], sort=False)))
        hours = pd.read_sql(
            f"SELECT staff_name_key(formal_name) AS clean_name, year, month, capped_hours FROM attendance "
            f"WHERE staff_name_key(formal_name) IN ({placeholders})", conn,
            params=[normalize_str(e['formal_name']) for e in peers])
        sums = {key: part['capped_hours'].sum() for key, part in
                hours.groupby(['clean_name','year','month'], sort=False)}
        mistakes = pd.read_sql(
            f"SELECT engineer_id, year, month, mistakes FROM quality_logs WHERE engineer_id IN ({placeholders})",
            conn, params=[e['id'] for e in peers])
        sources[key] = by_month, sums, mistakes
        return sources[key]

    def collect(selected):
        return _history_report(conn, selected, mode, all_engineers, filtered_engineers, stations,
                               valid_station_names, history_sources)

    try:
        window = history_window(periods)
        current = collect(window['current'])
        if not isinstance(current, dict):
            return current
        prior = collect(window['previous']) if window['comparable'] else None
        tat_rule = visible_rule(conn, mode, current['selected_target'])
    finally:
        conn.close()
    return render_template("history.html", tat_rule=tat_rule, mode=mode, show_resigned=show_resigned,
                           window=window, prior=prior, **current)


def _history_report(conn, periods, mode, all_engineers, filtered_engineers, stations,
                    valid_station_names, history_sources):
    empty_cals = pd.DataFrame()
    if mode == "engineer":
        target_id = request.args.get("target")
        selected_eng = next((e for e in filtered_engineers if str(e["id"]) == str(target_id)),
                            None) if target_id else None
        if target_id and not selected_eng:
            person = conn.execute('SELECT id,formal_name FROM engineers WHERE id=?',(target_id,)).fetchone()
            return render_template('history_unavailable.html', person=person)
        if not selected_eng and filtered_engineers:
            selected_eng = filtered_engineers[0]

        selected_target = str(selected_eng["id"]) if selected_eng else ""
        shift_base = selected_eng["shift_hours"] if selected_eng else 8.0
        entity_list = filtered_engineers
        by_month, hours, df_mistakes_all = history_sources([selected_eng] if selected_eng else [])

        hist_records = conn.execute(
            "SELECT h.effective_year, h.effective_month, s.name as station_name FROM engineer_station_history h JOIN stations s ON h.station_id = s.id WHERE h.engineer_id = ? ORDER BY h.effective_year ASC, h.effective_month ASC",
            (selected_eng["id"],)).fetchall() if selected_eng else []
        transfer_timeline = []

        if hist_records:
            first_h = hist_records[0]
            first_mo = calendar.month_abbr[first_h['effective_month']]
            first_yr = str(first_h['effective_year'])[-2:]
            transfer_timeline.append(f"{first_h['station_name']} ({first_mo} '{first_yr})")
            last_station = first_h['station_name']
            for hr in hist_records[1:]:
                curr_station = hr['station_name']
                if curr_station != last_station:
                    mo_str = calendar.month_abbr[hr['effective_month']]
                    yr_str = str(hr['effective_year'])[-2:]
                    transfer_timeline.append(f"➔ {curr_station} ({mo_str} '{yr_str})")
                    last_station = curr_station
        elif selected_eng:
            transfer_timeline.append(f"{selected_eng['station_name'] or 'Unassigned'} (Initial)")

        ledger, chart_labels, chart_units, chart_pis, chart_qualities, chart_tats = [], [], [], [], [], []
        chart_ete, chart_new, chart_psc_ext, chart_psc_int = [], [], [], []
        tot_u, tot_m, pi_sum, tat_sum, valid_cnt, tat_cnt = 0, 0, 0.0, 0.0, 0, 0
        latest_station_name = selected_eng["station_name"] if selected_eng else "Unassigned"
        base_target_pi = 3.0

        if selected_eng:
            prev_st_name = None
            u_clean = clean_username(selected_eng["username"])
            for p in periods:
                yr, mo = int(p["yr"]), int(p["mo"])
                if not report_eligible(conn, selected_eng["id"], yr, mo):
                    continue
                p_label = f"{calendar.month_abbr[mo]} '{str(yr)[-2:]}"
                _, st_name, _, st_target, _ = resolve_engineer_station(conn, selected_eng["id"],
                                                                       selected_eng["station_id"], yr, mo)
                latest_station_name = st_name
                ind_target = individual_target(conn, selected_eng["id"], yr, mo, st_target, selected_eng["custom_target_pi"])
                base_target_pi = ind_target
                is_transfer_month = (prev_st_name is not None and prev_st_name != st_name)
                transfer_note = f"Transferred from {prev_st_name}" if is_transfer_month else None
                prev_st_name = st_name

                p_cals = by_month.get((u_clean, yr, mo), empty_cals)
                units = len(p_cals)
                hrs = hours.get((normalize_str(selected_eng["formal_name"]), yr, mo), 0.0)
                equiv_days = int(round(hrs / shift_base)) if shift_base > 0 else 0
                pi = round(units / (hrs / shift_base), 1) if hrs > 0 else 0.0

                m_rows = df_mistakes_all[
                    (df_mistakes_all["engineer_id"] == selected_eng["id"]) & (df_mistakes_all["year"] == yr) & (
                                df_mistakes_all["month"] == mo)]
                mistakes = int(m_rows["mistakes"].values[0]) if not m_rows.empty else 0
                quality = quality_percent(units, mistakes)

                cat_scores, cat_numeric = {}, {}
                w_num, act_w = 0.0, 0.0
                tot_met_units, tot_tat_units = 0, 0
                sim_cats = {}

                for cat in TAT_CATEGORIES:
                    k, w, lbl = cat["key"], cat["weight"], cat["label"].lower()
                    c_rows = p_cals[
                        p_cals["category"].str.strip().str.upper() == k] if not p_cals.empty else pd.DataFrame()
                    if len(c_rows) > 0:
                        m_cnt = int((c_rows["tat_mos"] == 1).sum())
                        t_cnt = len(c_rows)
                        pct = int(round((m_cnt / t_cnt) * 100.0))
                        cat_scores[lbl] = f"{m_cnt}/{t_cnt} ({pct}%)"
                        cat_numeric[lbl] = pct
                        w_num += pct * (w / 100.0)
                        act_w += (w / 100.0)
                        tot_met_units += m_cnt
                        tot_tat_units += t_cnt
                        sim_cats[lbl] = {
                            "met": int(m_cnt),
                            "total": int(t_cnt),
                            "weight": float(w),
                            "label": cat["label"]
                        }
                    else:
                        cat_scores[lbl], cat_numeric[lbl] = "N/A", None
                        sim_cats[lbl] = {
                            "met": 0,
                            "total": 0,
                            "weight": float(w),
                            "label": cat["label"]
                        }

                tat_val = int(round(w_num / act_w)) if act_w > 0 else None
                tat_str = f"{tot_met_units}/{tot_tat_units} ({tat_val}%)" if tat_val is not None else "N/A"

                if units > 0 or hrs > 0:
                    ledger.append({
                        "year": yr, "month_num": mo, "period_label": f"{calendar.month_name[mo]} {yr}",
                        "station": st_name, "transfer_note": transfer_note, "target_pi": ind_target,
                        "units": units, "hours": round(hrs, 1), "equiv_days": equiv_days,
                        "pi": pi, "pi_met": pi >= ind_target, "mistakes": mistakes, "quality": quality,
                        "ete": cat_scores.get("ete", "N/A"), "ete_num": cat_numeric.get("ete"),
                        "new": cat_scores.get("new", "N/A"), "new_num": cat_numeric.get("new"),
                        "psc_ext": cat_scores.get("psc_ext", "N/A"), "psc_ext_num": cat_numeric.get("psc_ext"),
                        "psc_int": cat_scores.get("psc_int", "N/A"), "psc_int_num": cat_numeric.get("psc_int"),
                        "tat": tat_str, "tat_num": tat_val, "met_units": tot_met_units, "tat_units": tot_tat_units,
                        "adjusted": bool(p_cals["tat_adjustment_applied"].any()) if not p_cals.empty else False,
                        "sim_cats": sim_cats
                    })
                    chart_labels.append(p_label);
                    chart_units.append(units);
                    chart_pis.append(pi);
                    chart_qualities.append(quality);
                    chart_tats.append(tat_val)
                    chart_ete.append(cat_numeric.get("ete"));
                    chart_new.append(cat_numeric.get("new"));
                    chart_psc_ext.append(cat_numeric.get("psc_ext"));
                    chart_psc_int.append(cat_numeric.get("psc_int"))
                    tot_u += units;
                    tot_m += mistakes;
                    pi_sum += pi
                    if tat_val is not None:
                        tat_sum += tat_val
                        tat_cnt += 1
                    valid_cnt += 1

            profile = {
                "id": selected_eng["id"], "title": selected_eng["formal_name"],
                "subtitle": f"{latest_station_name} Station",
                "timeline": " ".join(transfer_timeline) if len(transfer_timeline) > 1 else None,
                "shift": f"{selected_eng['shift_hours']}h", "joined": format_display_date(selected_eng["joined_date"]),
                "activated": format_display_date(selected_eng["activation_date"]),
                "resigned": format_display_date(selected_eng["resigned_date"]) if selected_eng[
                    "resigned_date"] else None,
                "tenure": calculate_tenure(selected_eng["joined_date"] or selected_eng["activation_date"],
                                           selected_eng["resigned_date"]),
                "base_target_pi": base_target_pi
            }
        else:
            profile = {"id": None, "title": "No Engineer Selected", "subtitle": "Unassigned", "timeline": None,
                       "shift": "8h", "joined": "N/A", "activated": "N/A", "resigned": None, "tenure": "N/A",
                       "base_target_pi": 3.0}

        distinct_years = sorted(list({r["year"] for r in ledger}), reverse=True)
        avg_pi = round(pi_sum / valid_cnt, 1) if valid_cnt > 0 else 0.0
        avg_quality = quality_percent(tot_u, tot_m)
        avg_tat = round(tat_sum / tat_cnt, 1) if tat_cnt > 0 else 0.0
        active_ledger = [r for r in ledger if r["units"] > 0 or r["hours"] > 0]
        pi_met_cnt = sum(1 for r in active_ledger if r["pi_met"])
        pi_hit_rate = round((pi_met_cnt / len(active_ledger)) * 100.0, 1) if active_ledger else 0.0

        cat_averages = {}
        for cat_k in ["ete_num", "new_num", "psc_ext_num", "psc_int_num"]:
            valid_sc = [r[cat_k] for r in active_ledger if r[cat_k] is not None]
            cat_averages[cat_k.replace("_num", "").upper()] = round(sum(valid_sc) / len(valid_sc),
                                                                    1) if valid_sc else 0.0

        top_cat = max(cat_averages.items(), key=lambda x: x[1]) if cat_averages else ("N/A", 0)
        low_cat = min(cat_averages.items(), key=lambda x: x[1]) if cat_averages else ("N/A", 0)

        appraisal_summary = {
            "pi_hit_rate": pi_hit_rate, "pi_met_cnt": pi_met_cnt, "total_months": len(active_ledger),
            "defect_rate": round((tot_m / tot_u * 100.0), 2) if tot_u > 0 else 0.0,
            "top_category": top_cat[0], "top_category_rate": top_cat[1], "low_category": low_cat[0],
            "low_category_rate": low_cat[1]
        }

        lifetime = {"total_units": tot_u, "total_mistakes": tot_m, "avg_pi": avg_pi, "avg_quality": avg_quality,
                    "avg_tat": avg_tat, "pi_diff": round(avg_pi - base_target_pi, 1),
                    "tat_diff": round(avg_tat - 90.0, 1)}
        station_peers_ledger, station_ae_output_datasets, station_ae_pi_datasets = [], [], []
        ledger = list(reversed(ledger))

        # Build clean simulation JSON directly from the final ledger
        sim_history = []
        for r in ledger:
            sim_history.append({
                "year": r["year"], "month": r["month_num"],
                "period_label": str(r["period_label"]),
                "tat": str(r["tat"]),
                "tat_num": r["tat_num"],
                "sim_cats": r.get("sim_cats", {})
            })
        sim_history_json = json.dumps(sim_history)

    else:
        target_name = request.args.get("target", session.get("report_station"))
        if request.args.get("target") and target_name not in valid_station_names:
            return render_template('history_unavailable.html', station=True)
        selected_st = target_name if (target_name and target_name in valid_station_names) else (
            valid_station_names[0] if valid_station_names else "Signal Analyzer")
        st_obj = next((s for s in stations if s["name"] == selected_st), None)
        st_target = station_target(conn,st_obj['id'],date.today().year,date.today().month,st_obj['target_pi']) if st_obj else 3.0
        selected_target, entity_list, distinct_years = selected_st, stations, []
        profile = {"id": None, "title": f"{selected_st} Station",
                   "subtitle": f"Station Default Target P.I.: {st_target} units/day", "timeline": None, "shift": None,
                   "joined": None, "activated": None, "resigned": None, "tenure": None, "base_target_pi": st_target}
        appraisal_summary = {}

        st_peers_all = [
            e for e in all_engineers
            if e["station_name"] == selected_st or conn.execute(
                "SELECT 1 FROM engineer_station_history WHERE engineer_id = ? AND station_id = (SELECT id FROM stations WHERE name = ?)",
                (e["id"], selected_st)
            ).fetchone()
        ]

        by_month, hours, df_mistakes_all = history_sources(
            all_engineers if selected_st == "Unassigned" else st_peers_all)
        st_colors = ['#0d6efd', '#20c997', '#fd7e14', '#6f42c1', '#d63384', '#0dcaf0', '#198754', '#6610f2', '#e83e8c',
                     '#fd7e14']
        chart_labels = [f"{calendar.month_abbr[int(p['mo'])]} '{str(p['yr'])[-2:]}" for p in periods]
        station_ae_output_datasets, station_ae_pi_datasets = [], []
        tot_u, tot_m, pi_sum, valid_cnt = 0, 0, 0.0, 0

        for idx, e in enumerate(st_peers_all):
            ae_legend_name = e["display_name"] or e["formal_name"].split()[0]
            ae_color = st_colors[idx % len(st_colors)]
            ae_units_series, ae_pi_series = [], []
            act_d, res_d = parse_iso_date(e["activation_date"]), parse_iso_date(e["resigned_date"])
            u_clean = clean_username(e["username"])

            for p in periods:
                yr, mo = int(p["yr"]), int(p["mo"])
                p_start, p_end = date(yr, mo, 1), date(yr, mo, calendar.monthrange(yr, mo)[1])
                _, st_name, _, monthly_station_target, _ = resolve_engineer_station(conn, e["id"], e["station_id"], yr, mo)

                p_cals = by_month.get((u_clean, yr, mo), empty_cals)
                units = len(p_cals)

                if st_name != selected_st or not report_eligible(conn, e["id"], yr, mo):
                    ae_units_series.append(None)
                    ae_pi_series.append(None)
                elif (act_d and act_d > p_end and units == 0) or (res_d and res_d < p_start and units == 0):
                    ae_units_series.append(None)
                    ae_pi_series.append(None)
                else:
                    hrs = hours.get((normalize_str(e["formal_name"]), yr, mo), 0.0)
                    shift = e["shift_hours"] if e["shift_hours"] > 0 else 8.0
                    pi = round(units / (hrs / shift), 1) if (hrs > 0 and shift > 0) else 0.0
                    ae_units_series.append(units)
                    ae_pi_series.append(pi if hrs > 0 else None)
                    tot_u += units
                    if pi > 0:
                        pi_sum += pi
                        valid_cnt += 1

            station_ae_output_datasets.append(
                {"label": ae_legend_name, "data": ae_units_series, "backgroundColor": ae_color, "borderRadius": 3})
            station_ae_pi_datasets.append(
                {"label": ae_legend_name, "data": ae_pi_series, "borderColor": ae_color, "backgroundColor": ae_color,
                 "borderWidth": 2, "pointRadius": 3, "tension": 0.2})

        targets = {(int(p['yr']), int(p['mo'])): station_target(conn, st_obj['id'], int(p['yr']), int(p['mo']), st_obj['target_pi'])
                   if st_obj else st_target for p in periods}
        station_ae_pi_datasets.append(
            {"label": "Station target by month", "data": list(targets.values()), "stepped": True, "borderColor": "#dc3545",
             "borderWidth": 2, "borderDash": [5, 5], "pointRadius": 0, "fill": False})

        station_peers_ledger = []
        tat_vals_all = []

        for p in reversed(periods):
            yr, mo = int(p["yr"]), int(p["mo"])
            p_start, p_end = date(yr, mo, 1), date(yr, mo, calendar.monthrange(yr, mo)[1])
            month_peers = []

            for e in all_engineers:
                if not report_eligible(conn, e["id"], yr, mo):
                    continue
                u_clean, fn, shift = clean_username(e["username"]), normalize_str(e["formal_name"]), (
                    e["shift_hours"] if e["shift_hours"] > 0 else 8.0)
                _, st_name, _, monthly_station_target, _ = resolve_engineer_station(conn, e["id"], e["station_id"], yr, mo)

                u_cals = by_month.get((u_clean, yr, mo), empty_cals)
                units = len(u_cals)

                if st_name != selected_st:
                    continue

                act_d, res_d = parse_iso_date(e["activation_date"]), parse_iso_date(e["resigned_date"])
                if act_d and act_d > p_end and units == 0:
                    continue
                if res_d and res_d < p_start and units == 0:
                    continue

                hrs = hours.get((fn, yr, mo), 0.0)
                equiv_days = int(round(hrs / shift)) if shift > 0 else 0
                raw_equiv_days = hrs / shift
                pi = round(units / (hrs / shift), 1) if hrs > 0 else 0.0

                ind_target = individual_target(conn, e["id"], yr, mo, monthly_station_target, e["custom_target_pi"])
                m_rows = df_mistakes_all[
                    (df_mistakes_all["engineer_id"] == e["id"]) & (df_mistakes_all["year"] == yr) & (
                                df_mistakes_all["month"] == mo)]
                mistakes = int(m_rows["mistakes"].values[0]) if not m_rows.empty else 0
                quality = quality_percent(units, mistakes)

                w_num, act_w = 0.0, 0.0
                p_met_units, p_tat_units = 0, 0
                for cat in TAT_CATEGORIES:
                    k, w = cat["key"], cat["weight"]
                    c_rows = u_cals[
                        u_cals["category"].str.strip().str.upper() == k] if not u_cals.empty else pd.DataFrame()
                    if len(c_rows) > 0:
                        m_cnt = int((c_rows["tat_mos"] == 1).sum())
                        t_cnt = len(c_rows)
                        pct = int(round((m_cnt / t_cnt) * 100.0))
                        w_num += pct * (w / 100.0)
                        act_w += (w / 100.0)
                        p_met_units += m_cnt
                        p_tat_units += t_cnt
                tat_val = int(round(w_num / act_w)) if act_w > 0 else None
                peer_tat_str = f"{p_met_units}/{p_tat_units} ({tat_val}%)" if tat_val is not None else "N/A"

                if tat_val is not None:
                    tat_vals_all.append(tat_val)

                if units > 0 or hrs > 0:
                    month_peers.append({
                        "name": e["formal_name"],
                        "units": units,
                        "hours": round(hrs, 1),
                        "equiv_days": equiv_days,
                        "raw_equiv_days": raw_equiv_days,
                        "target_pi": ind_target,
                        "pi": pi,
                        "pi_met": pi >= ind_target,
                        "mistakes": mistakes,
                        "quality": quality,
                        "adjusted": bool(units and u_cals["tat_adjustment_applied"].any()),
                        "tat": peer_tat_str, "tat_num": tat_val, "met_units": p_met_units, "tat_units": p_tat_units
                    })
                    tot_m += mistakes

            if month_peers:
                st_month_units = sum(p["units"] for p in month_peers)
                st_month_days = sum(p["raw_equiv_days"] for p in month_peers)
                st_month_pi = round(st_month_units / st_month_days, 1) if st_month_days > 0 else 0.0
                station_peers_ledger.append({
                    "period_label": f"{calendar.month_name[mo]} {yr}",
                    "station_units": st_month_units,
                    "station_pi": st_month_pi,
                    "station_target": targets[yr, mo], "station_pi_met": st_month_pi >= targets[yr, mo],
                    "peers": month_peers
                })

        st_avg_quality = quality_percent(tot_u, tot_m)
        st_avg_tat = round(sum(tat_vals_all) / len(tat_vals_all), 1) if tat_vals_all else 0.0
        lifetime = {
            "total_units": tot_u,
            "total_mistakes": tot_m,
            "avg_pi": round(pi_sum / valid_cnt, 1) if valid_cnt > 0 else 0.0,
            "avg_quality": st_avg_quality,
            "avg_tat": st_avg_tat,
            "pi_diff": 0.0,
            "tat_diff": 0.0
        }
        ledger, chart_units, chart_pis, chart_qualities, chart_tats = [], [], [], [], []
        chart_ete, chart_new, chart_psc_ext, chart_psc_int = [], [], [], []

        sim_history_json = json.dumps([])


    if mode == 'engineer' and selected_eng and profile:
        from staff_lifecycle import history_profile
        profile.update(history_profile(conn, selected_eng['id']))
        profile['muted'] = bool(conn.execute(
            'SELECT 1 FROM ignored_technicians WHERE LOWER(TRIM(username))=?',
            (clean_username(selected_eng['username']),)).fetchone())
    activity = ledger if mode == 'engineer' else [r for m in station_peers_ledger for r in m['peers']]
    assessed = dict(total_units=bool(activity), avg_quality=lifetime['avg_quality'] is not None,
                    avg_pi=bool(valid_cnt), avg_tat=any(r['tat_num'] is not None for r in activity))
    return dict(assessed=assessed,
        selected_target=selected_target, entity_list=entity_list, profile=profile, lifetime=lifetime, appraisal_summary=appraisal_summary,
        ledger=ledger, distinct_years=distinct_years, station_peers_ledger=station_peers_ledger,
        station_ae_output_datasets=json.dumps(station_ae_output_datasets),
        station_ae_pi_datasets=json.dumps(station_ae_pi_datasets),
        chart_labels=json.dumps(chart_labels), chart_units=json.dumps(chart_units), chart_pis=json.dumps(chart_pis),
        chart_qualities=json.dumps(chart_qualities), chart_tats=json.dumps(chart_tats),
        chart_ete=json.dumps(chart_ete), chart_new=json.dumps(chart_new), chart_psc_ext=json.dumps(chart_psc_ext),
        chart_psc_int=json.dumps(chart_psc_int),
        sim_history_json=sim_history_json
    )


@app.route('/history/tat-exception', methods=['POST'])
def update_tat_exception():
    token = session.get('tat_rule_token')
    if not token or not secrets.compare_digest(token, request.form.get('token', '')):
        abort(400)
    mode = request.form.get('mode', 'engineer')
    target = request.form.get('target', '')
    if mode not in ('engineer', 'station'):
        abort(400)
    conn = get_db()
    try:
        if not visible_rule(conn, mode, target):
            abort(400)
        try:
            save_rule(conn, request.form.get('enabled') == '1', request.form.get('models', ''))
            conn.commit()
            flash('Shared station TAT rule saved. Historical TAT and future reports use this rule. Other KPI inputs are unchanged.', 'success')
        except ValueError as exc:
            conn.rollback()
            flash(str(exc), 'danger')
    finally:
        conn.close()
    return redirect(url_for('history', mode=mode, target=target,
                            show_resigned=request.form.get('show_resigned', '0')))


def import_periods(dates):
    months = sorted({(d.year, d.month) for d in dates})
    return ", ".join(f"{calendar.month_name[m]} {y}" for y, m in months)


@app.route("/upload", strict_slashes=False)
def upload():
    return render_template("upload.html")


@app.route("/upload/inspect", methods=["POST"])
def upload_inspect():
    cal_file, att_file, rej_file = request.files.get("calibration_file"), request.files.get(
        "attendance_file"), request.files.get("rejection_file")
    has_cal, has_att, has_rej = cal_file and cal_file.filename != "", att_file and att_file.filename != "", rej_file and rej_file.filename != ""

    if not has_cal and not has_att and not has_rej:
        flash("Please select at least one file to inspect.", "warning")
        return redirect(url_for("upload"))

    token = secrets.token_hex(16)
    kinds = []
    counts = {}

    conn = get_db()
    try:
        cal_summary, att_summary, rej_summary, unmapped_models = None, None, None, []
        existing_groups = [r[0] for r in conn.execute(
            "SELECT DISTINCT group_name FROM model_groups ORDER BY group_name").fetchall()] or list(ALL_TARGET_GROUPS)

        all_engineers = conn.execute("SELECT * FROM engineers").fetchall()
        roster_usernames = {clean_username(e["username"]) for e in all_engineers if clean_username(e["username"])}
        roster_names = {normalize_str(e["formal_name"]) for e in all_engineers if e["is_active"]}
        muted_usernames = {clean_username(m["username"]) for m in
                           conn.execute("SELECT username FROM ignored_technicians").fetchall()}

        if has_cal:
            kinds.append("cal")
            cal_path = import_previews.path(TEMP_UPLOAD_DIR, token, "cal")
            cal_file.save(cal_path)
            df_cal = pd.read_excel(cal_path)
            cols = {str(c).strip().lower(): c for c in df_cal.columns}
            cal_date_col = _resolve_col(cols, ["caldate", "cal date", "cal_date"], "CalDate")
            fail_date_col = _resolve_col(cols, ["failed date", "fail date", "faileddate", "fail_date", "failed_date"],
                                         None)
            cal_by_col = _resolve_col(cols, ["calby", "cal by", "cal_by", "calibrated by"], "CalBy")
            model_col = _resolve_col(cols, ["modelid", "model id", "model_id"], "ModelID")

            if cal_by_col not in df_cal.columns:
                raise ValueError(f"Calibration file '{cal_file.filename}' is missing 'CalBy' column.")

            raw_c_s = pd.to_datetime(df_cal[cal_date_col],
                                     errors="coerce") if cal_date_col and cal_date_col in df_cal.columns else pd.Series(
                pd.NaT, index=df_cal.index)
            raw_f_s = pd.to_datetime(df_cal[fail_date_col],
                                     errors="coerce") if fail_date_col and fail_date_col in df_cal.columns else pd.Series(
                pd.NaT, index=df_cal.index)

            # Failed Date takes complete priority
            df_cal["_effective_date"] = raw_f_s.combine_first(raw_c_s)

            df_cal = df_cal.dropna(subset=[cal_by_col, "_effective_date"])
            if df_cal.empty:
                raise ValueError(
                    f"Calibration file '{cal_file.filename}' has no valid rows with Failed Date or CalDate.")

            period_label = import_periods(df_cal["_effective_date"])
            counts['cal'] = import_previews.period_counts(df_cal["_effective_date"])

            matched_units, muted_units, muted_count, unmapped_units = 0, 0, 0, 0
            matched_users, unmapped_techs = set(), []
            usernames = df_cal[cal_by_col].astype(str).str.strip().str.lower()
            for u_clean, cnt in usernames.value_counts().to_dict().items():
                if u_clean in muted_usernames:
                    muted_units += cnt
                    muted_count += 1
                elif u_clean in roster_usernames:
                    matched_units += cnt
                    matched_users.add(u_clean)
                else:
                    unmapped_units += cnt
                    unmapped_techs.append({"username": u_clean, "units": cnt})

            mapped_db_models = {r[0].upper() for r in
                                conn.execute("SELECT UPPER(model_id) FROM model_groups").fetchall()}
            if model_col in df_cal.columns:
                relevant = model_review_scope(conn)
                unmapped_models = sorted({model for user, when, model in zip(
                    df_cal[cal_by_col], df_cal["_effective_date"], df_cal[model_col].astype(str).str.strip().str.upper())
                    if model not in mapped_db_models and model not in ('','NAN','NONE')
                    and relevant(clean_username(user), when.year, when.month, when.day)})

            cal_summary = {
                "filename": cal_file.filename, "period_label": period_label, "total_rows": len(df_cal),
                "matched_units": matched_units, "matched_ae_count": len(matched_users), "muted_units": muted_units,
                "muted_count": muted_count, "unmapped_units": unmapped_units, "unmapped_techs": unmapped_techs,
                "unmapped_models_count": len(unmapped_models)
            }

        if has_att:
            kinds.append("att")
            att_path = import_previews.path(TEMP_UPLOAD_DIR, token, "att")
            att_file.save(att_path)
            with open(att_path, "rb") as f:
                header_idx, year, month = find_attendance_header_and_period(f)
            df_att = pd.read_excel(att_path, skiprows=header_idx)
            df_att.columns = [str(c).strip() for c in df_att.columns]
            att_cols = {str(c).strip().lower(): c for c in df_att.columns}
            name_col = _resolve_col(att_cols, ["name", "staff name", "employee name", "emp name"], "Name")
            if name_col not in df_att.columns:
                raise ValueError(f"Attendance file '{att_file.filename}' is missing a 'Name' column.")

            file_staff_names = {normalize_str(str(r.get(name_col, "")).strip().replace('"', '')) for _, r in
                                df_att.iterrows() if
                                str(r.get(name_col, "")).strip().lower() not in ["nan", "none", ""]}

            valid_names = ~df_att[name_col].astype(str).str.replace('"','').str.strip().str.lower().isin(['nan','none',''])
            days = sum(c.isdigit() and 1 <= int(c) <= 31 for c in df_att.columns)
            counts['att'] = {f'{year:04d}-{month:02d}':int(valid_names.sum()) * days}
            matched_roster = roster_names.intersection(file_staff_names)
            missing_roster_names = [e["formal_name"] for e in all_engineers if
                                    normalize_str(e["formal_name"]) in roster_names.difference(file_staff_names)]
            att_summary = {"filename": att_file.filename, "period_label": f"{calendar.month_name[month]} {year}",
                           "total_staff": len(file_staff_names), "matched_roster_count": len(matched_roster),
                           "active_roster_total": len(roster_names),
                           "unmatched_staff_count": len(file_staff_names) - len(matched_roster),
                           "missing_roster_names": missing_roster_names}

        if has_rej:
            kinds.append("rej")
            rej_path = import_previews.path(TEMP_UPLOAD_DIR, token, "rej")
            rej_file.save(rej_path)
            df_rej = pd.read_excel(rej_path)
            cols = {str(c).strip().lower(): c for c in df_rej.columns}
            date_col = _resolve_col(cols, ["approved/reject date", "approved/rejected date", "caldate", "cal date"],
                                    "Approved/Reject Date")
            cal_by_col = _resolve_col(cols, ["calby", "cal by", "cal_by", "calibrated by", "technician"], "CalBy")
            action_col = _resolve_col(cols, ["action", "action1"], None)
            status_col = _resolve_col(cols, ["approved/rejected", "status"], None)

            if cal_by_col not in df_rej.columns or date_col not in df_rej.columns:
                raise ValueError(
                    f"Rejection file '{rej_file.filename}' is missing 'CalBy' or 'Approved/Reject Date' columns.")

            df_rej = df_rej.dropna(subset=[cal_by_col, date_col])
            df_rej[date_col] = pd.to_datetime(df_rej[date_col], errors="coerce")
            df_rej = df_rej.dropna(subset=[date_col])

            # An approved-only month also replaces prior errors for that month.
            rejection_periods = import_periods(df_rej[date_col])
            counts['rej'] = dict.fromkeys(import_previews.period_counts(df_rej[date_col]),0)
            if not rejection_periods:
                raise ValueError("No valid rejection report dates found.")
            if status_col and status_col in df_rej.columns:
                df_rej = df_rej[df_rej[status_col].astype(str).str.strip().str.lower() == "rejected"]
            if action_col and action_col in df_rej.columns:
                df_rej = df_rej[~df_rej[action_col].astype(str).str.lower().str.contains("wrong reject")]

            counts['rej'].update(import_previews.period_counts(df_rej[date_col]))
            rej_summary = {
                "filename": rej_file.filename, "period_label": rejection_periods,
                "total_errors": len(df_rej),
                "affected_users": df_rej[cal_by_col].astype(
                    str).str.strip().str.lower().nunique() if not df_rej.empty else 0
            }

        impacts = import_previews.impact(conn, TEMP_UPLOAD_DIR, token, counts)
        closed = {r[0] for r in conn.execute('SELECT period FROM month_closing')}
        published = set()
        if os.path.isfile(os.path.join(app.instance_path, 'slide-publish.db')):
            published = {r['month'] for r in slide_publish.library(app.instance_path)}
        for row in impacts:
            period = row['period']
            year, month = map(int, period.split('-'))
            quarter = get_keysight_fiscal_info(year, month)[2].replace("'", "")
            labels = [f"{calendar.month_name[month]} {year}", quarter]
            row['flags'] = (['Closed month'] if period in closed else []) + [
                f"Published: {label}" for label in labels if label in published]
        page = render_template(
            "preflight.html", preview_token=token, impacts=impacts,
            current_month=date.today().strftime('%Y-%m'),
            cal_summary=cal_summary, att_summary=att_summary,
            rej_summary=rej_summary, unmapped_models=unmapped_models, existing_groups=existing_groups
        )
        summaries = {'cal':cal_summary, 'att':att_summary, 'rej':rej_summary}
        metadata = {kind: {k:summaries[kind][k] for k in ('filename','period_label')} for kind in kinds}
        for kind in kinds:
            metadata[kind]['periods'] = sorted(counts[kind])
        if cal_summary:
            metadata['cal']['unknown_users'] = [row['username'] for row in cal_summary['unmapped_techs']]
        import_previews.remember(conn, TEMP_UPLOAD_DIR, token, kinds, unmapped_models, metadata)
        return page
    except Exception as e:
        import_previews.cleanup(TEMP_UPLOAD_DIR, token)
        flash(f"❌ Upload inspection failed: {e}", "danger")
        return redirect(url_for("upload"))
    finally:
        conn.close()


def _prepare_closures(conn, periods, silent):
    # The preview claim holds the writer lock. Readers see the last committed report.
    preserved = []
    for period in periods:
        row = conn.execute('SELECT source_digest FROM month_closing WHERE period=?', (period,)).fetchone()
        if not row or (not silent and len(row[0]) != 64):
            continue
        ctx = monthly_dashboard_context(period, daily=False)
        if ctx['selected_period'] != period:
            continue
        checks = dashboard_checks(ctx, '')
        if monthly_review.source_check(conn, ctx, checks)[1] != row[0]:
            continue
        if silent:
            preserved.append(period)
        else:
            digest = monthly_review.assessed_digest(conn, ctx, checks)
            conn.execute('UPDATE month_closing SET source_digest=? WHERE period=?', (digest, period))
    return preserved


@app.route("/upload/confirm", methods=["POST"])
def upload_confirm():
    conn = get_db()
    token = request.form.get("preview_token", "")
    manifest = None
    committed_items = []
    try:
        # Mutes, model mappings and selected files commit together.
        manifest = import_previews.claim(conn, token)
        streams = import_previews.verified_files(TEMP_UPLOAD_DIR, token, manifest)
        selected, silent = import_previews.selected_sources(
            manifest, request.form, date.today().strftime('%Y-%m'))
        periods = sorted(set().union(*selected.values()))
        preserved = _prepare_closures(conn, periods, silent)
        if silent:
            backup = import_previews.backup_sources(conn, selected)
        selected_mutes = set(request.form.getlist('mute_username'))
        if selected_mutes:
            allowed = manifest.get('metadata', {}).get('cal', {}).get('unknown_users', [])
            if not selected_mutes.issubset(allowed) or '' in selected_mutes:
                raise ValueError('Technician selection does not match this preview.')
            roster = {clean_username(row[0]) for row in conn.execute('SELECT username FROM engineers')}
            if selected_mutes & roster:
                raise ValueError('A selected technician now has a staff profile. Check the roster before importing.')
            muted = {clean_username(row[0]) for row in conn.execute('SELECT username FROM ignored_technicians')}
            conn.executemany('INSERT INTO ignored_technicians (username) VALUES (?)',
                             [(user,) for user in sorted(selected_mutes - muted)])
            committed_items.append(f'Technicians muted across all months · {len(selected_mutes)}')
        assigned_models = request.form.getlist("new_model_id")
        if not set(assigned_models).issubset(manifest["models"]):
            raise ValueError("Model selection does not match this preview.")
        for m in assigned_models:
            group_val = request.form.get(f"group_for_{m}", "").strip()
            custom_group = request.form.get(f"custom_group_for_{m}", "").strip()
            final_group = custom_group if group_val == "__NEW__" and custom_group else group_val
            if m and final_group:
                conn.execute(
                    "INSERT INTO model_groups (model_id, group_name) VALUES (?, ?) ON CONFLICT(model_id) DO UPDATE SET group_name = excluded.group_name",
                    (m.strip().upper(), final_group.strip()))

        imports = [
            ("cal", ingest_calibrations, "Calibrations"),
            ("att", ingest_attendance, "Attendance"),
            ("rej", ingest_rejections, "Outgoing Inspection Errors"),
        ]
        for kind, importer, label in imports:
            if kind in selected:
                file = manifest['metadata'][kind]
                partial = selected[kind] != set(file['periods'])
                options = {'periods': selected[kind]} if partial else {}
                count = importer(streams[kind], conn=conn, **options)
                period_label = ', '.join(sorted(selected[kind])) if partial else file['period_label']
                activity_log.log_event(conn, 'Imports', label, period_label,
                                       f"{count} records · {file.get('filename', label)}")
                if not partial:
                    conn.execute("INSERT OR REPLACE INTO import_receipts(kind,file_hash) VALUES (?,?)",
                                 (kind,manifest['files'][kind]))
                committed_items.append(f"{label} · {count:,} records")
        if silent:
            if preserved:
                reporting_views(conn)
                for period in preserved:
                    ctx = _monthly_rows(conn, period, False, False)
                    if ctx['selected_period'] != period or ctx['empty']:
                        raise ValueError(f'Cannot verify the closed report for {period}.')
                    checks = _dashboard_checks(conn, ctx, '')
                    digest = monthly_review.assessed_digest(conn, ctx, checks)
                    conn.execute('UPDATE month_closing SET source_digest=? WHERE period=?', (digest, period))
            activity_log.log_event(conn, 'Imports', 'Silent historical update', ', '.join(periods),
                                   f"Backup {backup} · Kept closed: {', '.join(preserved) or 'none'}")
            committed_items.append(f"Silent update · {len(preserved)} kept closed · Backup saved")
        # Other sessions must inspect again after a replacement.
        conn.execute("UPDATE import_previews SET expires=0")
        conn.commit()
    except Exception as e:
        conn.rollback()
        if manifest is not None:
            with conn:
                conn.execute("DELETE FROM import_previews WHERE token=?", (token,))
        flash(f"Import failed; no changes were saved: {e}. Please upload your files again.", "danger")
        return redirect(url_for("upload"))
    finally:
        conn.close()
        if manifest is not None:
            import_previews.cleanup(TEMP_UPLOAD_DIR, token)

    if periods:
        session.update(report_period=periods[-1],report_station='',import_links=periods[-12:])
    flash("Imported " + " · ".join(committed_items), "success")
    return redirect(url_for("dashboard"))


@app.route("/upload/cancel", methods=["POST"], strict_slashes=False)
def upload_cancel():
    token = request.args.get("preview_token", "")
    conn = get_db()
    try:
        with conn:
            import_previews.claim(conn, token)
        import_previews.cleanup(TEMP_UPLOAD_DIR, token)
        flash("Upload inspection cancelled.", "info")
    except ValueError as exc:
        flash(str(exc), "warning")
    finally:
        conn.close()
    return redirect(url_for("upload"))


@app.route("/map_model_group", methods=["POST"])
def map_model_group():
    conn = get_db()
    cur = conn.cursor()
    quarter = request.form.get("quarter", "")
    models = request.form.getlist("model_id")
    groups = request.form.getlist("group_name")

    saved_count = 0
    for m, g in zip(models, groups):
        clean_m, clean_g = m.strip().upper(), g.strip()
        if clean_m and clean_g:
            cur.execute(
                "INSERT INTO model_groups (model_id, group_name) VALUES (?, ?) ON CONFLICT(model_id) DO UPDATE SET group_name = excluded.group_name",
                (clean_m, clean_g))
            saved_count += 1

    conn.commit()
    conn.close()
    flash(f"Successfully mapped {saved_count} model(s) permanently!", "success")
    return redirect(url_for("analytics", quarter=quarter))


@app.route("/team/edit_member", methods=["POST"], strict_slashes=False)
def edit_team_member():
    conn = get_db()
    try:
        eng_id = request.form.get("eng_id")
        formal_name = request.form.get("formal_name", "").strip()
        display_name = request.form.get("display_name", "").strip() or None
        username = request.form.get("username", "").strip()
        try:
            shift_hours = float(request.form.get("shift_hours", 8.0))
        except ValueError:
            flash("Invalid shift hours value.", "danger")
            return redirect(url_for("team"))

        custom_target = request.form.get("custom_target_pi", "").strip()
        original_target = conn.execute('SELECT custom_target_pi FROM engineers WHERE id=?',(eng_id,)).fetchone()
        try:
            custom_target_pi = original_target[0] if original_target else None
            if 'custom_target_pi' in request.form and (float(custom_target) if custom_target else None) != custom_target_pi:
                flash('Use P.I. target history to record an effective reporting month and reason.', 'danger')
                return redirect(url_for('target_profile',kind='engineer',eid=eng_id))
        except ValueError:
            flash("Invalid Custom Target P.I. value.", "danger")
            return redirect(url_for("team"))

        track_perf = 1 if request.form.get("track_performance") else 0
        joined_date = request.form.get("joined_date", "").strip() or None
        activation_date = request.form.get("activation_date", "").strip() or None
        resigned_date = request.form.get("resigned_date", "").strip() or None

        if not username:
            clean_name = re.sub(r'[^a-z0-9]', '.', formal_name.lower()).strip('.')
            username = f"admin.{clean_name}"

        from staff_lifecycle import managed
        if 'staff_role' in request.form:
            flash('Use Record change → Change role to specify an effective date.', 'danger')
            return redirect(url_for('team',selected=eng_id))
        if managed(conn, eng_id):
            original = conn.execute("SELECT joined_date,activation_date,resigned_date FROM engineers WHERE id=?", (eng_id,)).fetchone()
            joined_date, activation_date, resigned_date = original
        cur_row = conn.execute("SELECT station_id, track_performance FROM engineers WHERE id = ?", (eng_id,)).fetchone()
        new_station_raw = request.form.get("station_id", "").strip()
        station_id_to_save = cur_row["station_id"] if cur_row else None
        if cur_row and cur_row["station_id"] is None and new_station_raw.isdigit():
            station_id_to_save = int(new_station_raw)

        try:
            if cur_row:
                record_flag_change(conn, "engineer", eng_id, cur_row["track_performance"], track_perf)
            conn.execute("""
                UPDATE engineers 
                SET formal_name = ?, display_name = ?, username = ?, station_id = ?, shift_hours = ?, 
                    custom_target_pi = ?, track_performance = ?, joined_date = ?, 
                    activation_date = ?, resigned_date = ?
                WHERE id = ?
            """, (formal_name, display_name, username, station_id_to_save, shift_hours, custom_target_pi, track_perf,
                  joined_date, activation_date, resigned_date, eng_id))
            conn.commit()
            flash(f"Profile for '{formal_name}' updated successfully!", "success")
        except sqlite3.IntegrityError:
            flash(f"Username '{username}' is already assigned to another staff member.", "danger")
    finally:
        conn.close()
    return redirect(url_for("team"))


@app.route("/team/transfer_member", methods=["POST"], strict_slashes=False)
def transfer_team_member():
    flash('Use Record change → Transfer station to review the effective reporting month.', 'info')
    return redirect(url_for('team', selected=request.form.get('eng_id', '')))


@app.route("/team", methods=["GET", "POST"], strict_slashes=False)
def team():
    conn = get_db()
    if request.method == "POST":
        action = request.form.get("action")

        if action == "update_display_settings":
            display_value = request.form.get("show_working_hours")
            if display_value not in ("0", "1"):
                conn.close()
                flash("Choose whether working hours and equivalent days are shown or hidden.", "danger")
                return redirect(url_for("team"))
            conn.execute(
                "INSERT INTO system_settings (setting_key, setting_val) VALUES (?, ?) "
                "ON CONFLICT(setting_key) DO UPDATE SET setting_val = excluded.setting_val",
                ("show_working_hours", display_value),
            )
            conn.commit()
            flash("Display settings saved. KPI calculations and attendance records are unchanged.", "success")

        elif action == "update_kpis":
            target_label = request.form.get("target_label", "Q2 FY'26 Target").strip()
            target_hc = request.form.get("target_headcount", "23").strip()
            conn.execute(
                "INSERT OR REPLACE INTO system_settings (setting_key, setting_val) VALUES ('target_headcount', ?)",
                (target_hc,))
            for k_key in request.form.getlist("kpi_key"):
                val = float(request.form.get(f"val_{k_key}", 0.0))
                conn.execute("UPDATE kpi_configs SET target_label = ?, target_value = ? WHERE kpi_key = ?",
                             (target_label, val, k_key))
            conn.commit()
            flash("KPI Targets and Target Headcount updated successfully!", "success")

        elif action == "update_stations":
            for st_id in request.form.getlist("station_id"):
                st_name = request.form.get(f"name_{st_id}", "").strip().upper()
                grp_name = request.form.get(f"group_{st_id}", "").strip()
                sort_val = int(request.form.get(f"order_{st_id}", 99))
                is_act = 1 if request.form.get(f"active_{st_id}") else 0
                previous = conn.execute("SELECT is_active,target_pi FROM stations WHERE id=?", (st_id,)).fetchone()
                if previous and f'target_{st_id}' in request.form and float(request.form[f'target_{st_id}']) != previous['target_pi']:
                    conn.rollback()
                    conn.close()
                    flash('Use station target history to record an effective reporting month and reason.', 'danger')
                    return redirect(url_for('target_profile',kind='station',eid=st_id))
                if previous:
                    record_flag_change(conn, "station", int(st_id), previous[0], is_act)
                if st_name:
                    conn.execute(
                        "UPDATE stations SET name = ?, group_name = ?, sort_order = ?, is_active = ? WHERE id = ?",
                        (st_name, grp_name, sort_val, is_act, st_id))
            conn.commit()
            flash("Station settings and names updated successfully!", "success")

        elif action == "add_station":
            s_name = request.form.get("station_name", "").strip().upper()
            s_order = int(request.form.get("station_order", 99))
            s_target = float(request.form.get("station_target", 3.0))
            if s_name:
                conn.execute(
                    "INSERT OR IGNORE INTO stations (name, sort_order, target_pi, is_active) VALUES (?, ?, ?, 1)",
                    (s_name, s_order, s_target))
                conn.commit()
                flash(f"Station '{s_name}' added!", "success")

        elif action == "add_engineer":
            flash('Use Add staff member to record the joining date and initial training status.', 'info')

        conn.close()
        return redirect(url_for("team"))

    session.setdefault('team_token', secrets.token_urlsafe(32))
    workspace = workspace_data(conn)
    if g.access_user['role'] != 'owner':
        workspace['pending_quality'] = []
    timeline = workspace['timeline']
    upcoming = [(event['date'],person['id'],person['name'],event)
                for person in timeline['staff'] for event in person['events']
                if event['date'] > timeline['today']]
    workspace['upcoming'] = sorted(upcoming,key=lambda item:item[0])
    stations = [dict(r) for r in conn.execute("SELECT * FROM stations ORDER BY sort_order ASC, name ASC")]
    target_today = date.today()
    for station in stations:
        station['target_pi'] = station_target(conn,station['id'],target_today.year,target_today.month,station['target_pi'])
    all_engineers = conn.execute(
        "SELECT e.*, s.name as station_name, s.target_pi as default_station_target FROM engineers e LEFT JOIN stations s ON e.station_id = s.id ORDER BY s.sort_order ASC, s.name ASC, e.formal_name ASC").fetchall()
    muted_techs = conn.execute('''SELECT m.*, (SELECT e.id FROM engineers e
        WHERE lower(trim(e.username))=lower(trim(m.username)) LIMIT 1) AS roster_id
        FROM ignored_technicians m ORDER BY m.username''').fetchall()
    kpi_configs = conn.execute("SELECT * FROM kpi_configs ORDER BY rowid").fetchall()
    target_hc_row = conn.execute(
        "SELECT setting_val FROM system_settings WHERE setting_key = 'target_headcount'").fetchone()
    target_headcount = int(target_hc_row[0]) if target_hc_row else 23

    today = date.today()
    active_engineers, resigned_engineers = [], []

    for e in all_engineers:
        act_d, res_d = parse_iso_date(e["activation_date"]), parse_iso_date(e["resigned_date"])
        d = dict(e)
        if res_d and res_d <= today:
            d["status"], d["status_class"] = "Resigned", "danger"
            resigned_engineers.append(d)
        elif not e["track_performance"]:
            d["status"], d["status_class"] = "Admin", "info text-dark"
            active_engineers.append(d)
        elif not act_d or act_d > today:
            d["status"], d["status_class"] = "Pending Activation", "warning text-dark"
            active_engineers.append(d)
        else:
            d["status"], d["status_class"] = "Active", "success"
            active_engineers.append(d)

    conn.close()
    return render_template("team.html", **workspace, stations=stations, active_engineers=active_engineers,
                           resigned_engineers=resigned_engineers, muted_techs=muted_techs, kpi_configs=kpi_configs,
                           target_headcount=target_headcount)


@app.route("/team/reactivate/<int:eng_id>", methods=["POST"])
def reactivate_engineer(eng_id):
    flash('Use Record change → Rejoin to retain earlier service and confirm the rejoining date.', 'info')
    return redirect(url_for('team', selected=eng_id))


@app.route("/api/github-deploy", methods=["POST"], strict_slashes=False)
def github_deploy():
    import hashlib
    import hmac
    import subprocess

    from pathlib import Path

    secret = os.environ.get("GITHUB_WEBHOOK_SECRET")
    if secret is None:
        try:
            secret = (Path.home() / '.ae-deploy-secret').read_text(encoding='ascii').strip()
        except (OSError, UnicodeError):
            secret = None
    if not secret:
        return "Deployment webhook is not configured", 403
    if secret:
        sig_header = request.headers.get("X-Hub-Signature-256", "")
        expected = "sha256=" + hmac.new(secret.encode(), request.get_data(), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(sig_header, expected):
            return "Invalid signature", 403

    if request.headers.get('X-GitHub-Event') != 'push' or (request.get_json(silent=True) or {}).get('ref') != 'refs/heads/main':
        return '', 204
    repo_dir = os.path.dirname(os.path.abspath(__file__))
    try:
        subprocess.run(["git", "-C", repo_dir, "pull", "--ff-only", "origin", "main"],
                       check=True, timeout=45, capture_output=True, text=True,
                       env={**os.environ, "GIT_TERMINAL_PROMPT": "0"})
    except subprocess.CalledProcessError as exc:
        # Keep remote URLs and credentials out of the GitHub delivery response.
        problem = (exc.stderr or "").lower()
        for label, hints in (
            ("Local edits", ("would be overwritten", "unstaged changes")),
            ("Remote authentication", ("authentication failed", "could not read username", "repository not found")),
            ("Network access", ("resolve host", "proxy", "unable to access", "connection timed out")),
            ("Storage", ("no space", "quota exceeded")),
            ("Git lock", ("cannot lock", "index.lock")),
            ("Diverged checkout", ("not possible to fast-forward",)),
            ("Checkout permissions", ("permission denied", "dubious ownership")),
        ):
            if any(hint in problem for hint in hints):
                return f"Git fast-forward failed. {label}.", 500
        return f"Git fast-forward failed with exit {exc.returncode}.", 500
    except subprocess.TimeoutExpired:
        return "Git pull timed out. Check the deployed revision before retrying.", 500
    except (OSError, subprocess.SubprocessError):
        return "Git fast-forward failed. Check the server checkout.", 500

    if os.path.exists("/var/www/"):
        for f in os.listdir("/var/www/"):
            if f.endswith("_wsgi.py"):
                os.utime(os.path.join("/var/www/", f), None)
                break

    return "Code pulled and web app reloaded successfully!", 200


publication_archive.register(app, get_db, monthly_dashboard_context, dashboard_checks, _monthly_slides,
                             _quarterly_slides, quarter_months_for_key)
monthly_review.register(app, get_db, monthly_dashboard_context, dashboard_checks,
                        resolve_engineer_station, is_working_day_status, get_keysight_fiscal_info)
activity_log.register(app, get_db)
report_corrections.register(app, get_db, get_reporting_db, is_working_day_status)
register_team_workspace(app, get_db)
register_targets(app, get_db)
register_incentives(app, get_db, monthly_dashboard_context, resolve_engineer_station, is_working_day_status)
register_access(app, get_db)
register_tat_adjustments(app, get_reporting_db, TAT_CATEGORIES, get_db)


if __name__ == "__main__":
    app.run(debug=True, port=5000)
