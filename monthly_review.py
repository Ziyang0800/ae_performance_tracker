"""Management and owner review of live monthly reports. No payment or KPI snapshots."""
from contextlib import closing
from datetime import date, timedelta
import slide_publish
from hashlib import sha256
import json

from flask import abort, flash, g, jsonify, redirect, render_template, request, session, url_for

import activity_log
from access_control import malaysia_time
import incentives
from monthly_insights import comparison
from report_cache import calculate, revision
from reporting_policy import keep_engineers, keep_stations, model_review_scope


def init_review(conn):
    conn.execute("""CREATE TABLE IF NOT EXISTS month_closing (
        period TEXT PRIMARY KEY, checked_by TEXT NOT NULL, checked_at TEXT DEFAULT CURRENT_TIMESTAMP,
        source_digest TEXT NOT NULL, note TEXT NOT NULL)""")


def source_check(conn, ctx, checks):
    """Preserve earlier closures until the next reviewed import or close."""
    closed = conn.execute('SELECT source_digest FROM month_closing WHERE period=?',
                          (ctx['selected_period'],)).fetchone()
    if closed and len(closed[0]) == 64:
        counts, previous = _legacy_check(conn, ctx, checks)
        if previous == closed[0]:
            return counts, previous
    counts = {}
    return counts, assessed_digest(conn, ctx, checks, counts)


def assessed_digest(conn, ctx, checks, counts=None):
    """Hash assessed sources independently of generated row IDs and workbook order."""
    y, m = ctx['rep_year'], ctx['rep_month']
    relevant = model_review_scope(conn)
    people = {r['engineer_id']: r['username'].strip().lower() for r in ctx['summary']}
    users = set(people.values())

    def name_key(value):
        return ' '.join(str(value or '').replace('"', '').lower().split())

    names = {name_key(r['formal_name']): people[r['engineer_id']] for r in ctx['summary']}
    models = set()
    digest = sha256()

    def feed(data):
        digest.update(json.dumps(data, default=str, sort_keys=True, separators=(',', ':')).encode())
        digest.update(b'\n')

    for table, prefix in [('calibrations', 'cal_'), ('attendance', ''),
                          ('rejection_logs', 'reject_'), ('quality_logs', '')]:
        feed(table)
        rows = conn.execute(f'SELECT * FROM main.{table} WHERE {prefix}year=? AND {prefix}month=?', (y, m))
        records = []
        total = 0
        for row in rows:
            total += 1
            if table == 'attendance':
                user, day = names.get(name_key(row['formal_name'])), row['day']
            elif table == 'quality_logs':
                user, day = people.get(row['engineer_id']), None
            else:
                user = str(row['cal_by'] or '').strip().lower()
                day = row['cal_day'] if prefix == 'cal_' else str(row['reject_date'])[8:10]
            if user not in users or not relevant(user, y, m, day):
                continue
            if prefix:
                models.add(str(row['model_id'] or '').strip().upper())
            records.append(json.dumps([row[k] for k in row.keys() if k != 'id'], default=str))
        if counts is not None:
            counts[table] = total
        feed(sorted(records))

    for model, group in conn.execute('SELECT UPPER(TRIM(model_id)), group_name FROM model_groups ORDER BY 1,2'):
        if model in models:
            feed((model, group))
    assessed = {eid for eid, user in people.items() if relevant(user, y, m)}
    for batch, eid in conn.execute('SELECT id, engineer_id FROM tat_adjustment_batches WHERE period=? ORDER BY id',
                                   (ctx['selected_period'],)):
        if eid in assessed:
            feed(batch)
    feed([r for r in ctx['summary'] if r['engineer_id'] in assessed])
    feed(sorted(checks['models']))
    for key in ('stale', 'pending'):
        feed([r['engineer_id'] for r in checks[key]])
    # MECH LAB can earn a fixed award outside the standard KPI roster.
    feed([r for r in checks['awards'] if r['engineer_id'] in assessed or r['total']])
    return '02' + digest.hexdigest()


def _legacy_check(conn, ctx, checks):
    """Detect changed source rows even where rounded KPI results stay the same."""
    y, m = ctx['rep_year'], ctx['rep_month']
    digest = sha256()

    def feed(data):
        digest.update(json.dumps(data, default=str, ensure_ascii=True, separators=(',', ':')).encode())
        digest.update(b'\n')

    counts = {}
    for table, year, month in [('calibrations', 'cal_year', 'cal_month'), ('attendance', 'year', 'month'),
                               ('rejection_logs', 'reject_year', 'reject_month'), ('quality_logs', 'year', 'month')]:
        counts[table] = 0
        feed(table)
        for row in conn.execute(f'SELECT * FROM main.{table} WHERE {year}=? AND {month}=? ORDER BY rowid', (y, m)):
            counts[table] += 1
            feed(tuple(row))
    for row in conn.execute('''SELECT DISTINCT UPPER(TRIM(c.model_id)), g.group_name
        FROM (SELECT model_id FROM main.calibrations WHERE cal_year=? AND cal_month=?
              UNION SELECT model_id FROM main.rejection_logs WHERE reject_year=? AND reject_month=?) c
        LEFT JOIN model_groups g ON UPPER(TRIM(g.model_id))=UPPER(TRIM(c.model_id)) ORDER BY 1,2''', (y, m, y, m)):
        feed(tuple(row))
    for row in conn.execute('SELECT id FROM tat_adjustment_batches WHERE period=? ORDER BY id',
                            (ctx['selected_period'],)):
        feed(tuple(row))
    for key in ('summary', 'training_staff', 'station_metrics', 'warnings', 'unmapped_techs'):
        feed(ctx.get(key))
    feed(checks['models'])
    feed([r['engineer_id'] for r in checks['stale']])
    feed([r['engineer_id'] for r in checks['awards'] if r['pending']])
    # A dated eligibility change can affect awards without changing a rounded KPI.
    feed(checks['awards'])
    return counts, digest.hexdigest()


def register(app, get_db, monthly_context, readiness, resolve_station, working_day, fiscal_info):
    def context(period):
        if period:
            incentives.month(period)
        ctx = monthly_context(period, daily=False)
        if period and period != ctx['selected_period']:
            abort(400, 'This reporting month has no source records.')
        return ctx

    @app.get('/management')
    def management():
        ctx = context(request.args.get('period') or session.get('report_period'))
        period = ctx['selected_period']
        session.update(report_period=period, report_station='')
        with closing(get_db()) as conn:
            awards = calculate(conn, ('awards', period), lambda: [
                dict(row, period=period) for row in incentives.report(
                    conn, ctx['rep_year'], ctx['rep_month'], ctx['summary'], resolve_station, working_day)])
        day = date(ctx['rep_year'],ctx['rep_month'],1)
        quarter = fiscal_info(day.year,day.month)[2].replace("'", "")
        labels = (ctx['report_period'], quarter)
        library = slide_publish.library(app.instance_path)
        links = [next((r for r in library if r['month']==label and not r['station']),None) for label in labels]
        available = {p['val'] for p in ctx['available_periods']}
        trend = []
        for _ in range(6):
            key = day.strftime('%Y-%m')
            data = ctx if key==period else monthly_context(key,totals_only=True) if key in available else None
            trend.append((day.strftime('%b %y'),data if data and not data['empty'] and data['selected_period']==key else None))
            day = (day-timedelta(days=1)).replace(day=1)
        points = [row for _, row in trend if row]
        return render_template('monthly_review.html', **ctx, health=False,
                               max_output=max((r['dept_total_units'] for r in points), default=0),
                               max_pi=max((r['dept_avg_pi'] for r in points), default=0),
                               trend=trend[::-1], links=links,
                               eligible=sum(not r['reason'].startswith('Not eligible') for r in awards),
                               changes=comparison(ctx, '', monthly_context),
                               confirmed=sum(r['total'] for r in awards),
                               pending=sum(r['pending'] for r in awards))

    @app.route('/data-health', methods=['GET', 'POST'])
    def data_health():
        if g.access_user['role'] != 'owner':
            abort(403)
        saving = request.method == 'POST'
        requested = request.form.get('period') if saving else request.args.get('period', session.get('report_period'))
        if saving and not requested:
            abort(400)
        with closing(get_db()) as conn:
            version = revision(conn)
            ctx = context(requested)
            period = ctx['selected_period']
            checks = readiness(ctx, '')
            counts, fingerprint = source_check(conn, ctx, checks)
            closed = conn.execute('SELECT * FROM month_closing WHERE period=?', (period,)).fetchone()
            conflicts = conn.execute("""SELECT e.formal_name, e.id, m.username, e.resigned_date
                FROM ignored_technicians m JOIN engineers e ON LOWER(TRIM(e.username))=LOWER(TRIM(m.username))
                ORDER BY e.formal_name""").fetchall()
            can_close = bool(counts['calibrations'] and counts['attendance'] and not ctx['empty']
                             and period < date.today().strftime('%Y-%m'))
            status = 'Open' if not closed else 'Closed' if closed['source_digest']==fingerprint else 'Review again'
            outstanding = bool(ctx['warnings'] or checks['models']
                               or checks['pending'] or checks['stale'])
            if saving:
                action = request.form.get('action')
                note = request.form.get('note','').strip()
                if not note or len(note)>500 or action not in ('close','reopen'):
                    abort(400, 'Enter a review note of up to 500 characters.')
                if action=='close' and (not can_close or status=='Closed' or
                                        not all(request.form.get(k)=='yes' for k in ('sources','quality','exceptions'))):
                    abort(400, 'Complete the month checks before closing.')
                if action=='reopen' and not closed:
                    abort(400)
                with conn:
                    conn.execute('BEGIN IMMEDIATE')
                    current = conn.execute('SELECT * FROM month_closing WHERE period=?', (period,)).fetchone()
                    if (version != revision(conn) or current != closed or request.form.get('digest')!=fingerprint
                            or request.form.get('status')!=status):
                        abort(409, 'The report changed during review. Reload and review the latest results.')
                    if action=='close':
                        conn.execute('''INSERT OR REPLACE INTO month_closing
                            (period,checked_by,source_digest,note) VALUES (?,?,?,?)''',
                            (period, g.access_user['username'], fingerprint, note))
                    else:
                        conn.execute('DELETE FROM month_closing WHERE period=?', (period,))
                    label = 'Closed with outstanding items' if outstanding else 'Month closed'
                    activity_log.log_event(conn, 'Closing', label if action=='close' else 'Month reopened',
                                           period, note)
                flash(label+'.' if action=='close' else 'Month reopened.', 'success')
                return redirect(url_for('data_health', period=period))
            session.update(report_period=period, report_station='')
            publication = next((r for r in slide_publish.library(app.instance_path)
                                if r['scope'] == (ctx['report_period'], '')), None)
            return render_template('monthly_review.html', health=True, **ctx, checks=checks, outstanding=outstanding,
                                   publication=publication,
                                   counts=counts, conflicts=conflicts, can_close=can_close,
                                   status=status, closed=closed, digest=fingerprint,
                                   checked_at=malaysia_time(closed['checked_at']) if closed else None)

    @app.get('/quick-find')
    def quick_find():
        with closing(get_db()) as conn:
            staff = keep_engineers(conn, conn.execute('SELECT * FROM engineers ORDER BY formal_name'))
            stations = keep_stations(conn, conn.execute('SELECT * FROM stations ORDER BY sort_order,name'))
            return jsonify([dict(kind='AE', name=e['formal_name'], alias=e['display_name'] or '',
                                 url=url_for('history',mode='engineer',target=e['id'],show_resigned=1))
                            for e in staff] +
                           [dict(kind='Station', name=s['name'], alias='',
                                 url=url_for('history',mode='station',target=s['name'])) for s in stations])
