"""Owner-reviewed changes to assessed counts. Keep the underlying imports intact."""
import calendar
import hashlib
import json
import re
from datetime import date
from contextlib import closing

from flask import g, jsonify, render_template, request

from reporting_policy import report_eligible


def init_corrections(conn):
    conn.executescript('''
        CREATE TABLE IF NOT EXISTS report_corrections (
            id INTEGER PRIMARY KEY AUTOINCREMENT, engineer_id INTEGER NOT NULL,
            year INTEGER NOT NULL, month INTEGER NOT NULL, day INTEGER,
            kind TEXT NOT NULL, previous_count INTEGER, new_count INTEGER NOT NULL,
            reason TEXT NOT NULL, actor TEXT NOT NULL, details TEXT NOT NULL,
            created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP);
        CREATE TABLE IF NOT EXISTS output_exclusions (
            calibration_id INTEGER PRIMARY KEY, correction_id INTEGER NOT NULL);
        CREATE TABLE IF NOT EXISTS quality_overrides (
            engineer_id INTEGER NOT NULL, year INTEGER NOT NULL, month INTEGER NOT NULL,
            correction_id INTEGER NOT NULL, PRIMARY KEY(engineer_id,year,month));
        CREATE TRIGGER IF NOT EXISTS retire_output_exclusion AFTER DELETE ON calibrations
        BEGIN DELETE FROM output_exclusions WHERE calibration_id=OLD.id; END;
    ''')


def output_days(working):
    """One-based source date to displayed date, shared by the report and editor."""
    target = next((day for day, flag in enumerate(working, 1) if flag), None)
    days = {}
    for day, flag in enumerate(working, 1):
        if flag:
            target = day
        days[day] = target or day
    return days


def record(conn, eid, year, month, day, kind, previous, new, reason, details):
    return conn.execute('''INSERT INTO report_corrections
        (engineer_id,year,month,day,kind,previous_count,new_count,reason,actor,details)
        VALUES (?,?,?,?,?,?,?,?,?,?)''',
        (eid, year, month, day, kind, previous, new, reason, g.access_user['username'],
         json.dumps(details, ensure_ascii=False))).lastrowid


class ChangedReport(ValueError):
    pass


def preview(conn, data, working_day):
    eid, year, month = (int(data[k]) for k in ('engineer_id', 'year', 'month'))
    day = int(data['day']) if data['type'] == 'output' else None
    date(year, month, day if day is not None else 1)
    person = conn.execute('SELECT * FROM engineers WHERE id=?', (eid,)).fetchone()
    if not person or not report_eligible(conn, eid, year, month):
        raise ValueError('Select an assessed AE and month.')
    key = (eid, year, month)
    user = (person['username'], year, month)
    args = dict(engineer_id=eid, year=year, month=month, day=day, type=data['type'])
    if data['type'] == 'output':
        rows = conn.execute('''SELECT day,raw_status FROM attendance WHERE
            staff_name_key(formal_name)=staff_name_key(?) AND year=? AND month=?''',
            (person['formal_name'], year, month))
        attendance = dict(rows)
        days = output_days([working_day(attendance.get(d)) for d in range(1, calendar.monthrange(year, month)[1]+1)])
        units = conn.execute('''SELECT c.id,c.cal_day,c.model_id,c.serial_no,c.service_id,c.category,c.mos,
            x.calibration_id IS NULL AS included FROM eligible_calibrations c
            LEFT JOIN output_exclusions x ON c.id=x.calibration_id
            WHERE LOWER(TRIM(c.cal_by))=LOWER(TRIM(?)) AND c.cal_year=? AND c.cal_month=?
            ORDER BY c.cal_day,c.id''', user)
        sources = [dict(row) for row in units if days.get(row['cal_day']) == day]
        args.update(units=sources, count=sum(r['included'] for r in sources), destination=days[day])
    elif data['type'] == 'quality':
        source = conn.execute('SELECT mistakes FROM assessed_quality WHERE engineer_id=? AND year=? AND month=?', key).fetchone()
        result = conn.execute('SELECT mistakes FROM quality_logs WHERE engineer_id=? AND year=? AND month=?', key).fetchone()
        output = conn.execute('''SELECT COUNT(*) FROM calibrations WHERE LOWER(TRIM(cal_by))=LOWER(TRIM(?))
            AND cal_year=? AND cal_month=?''', user).fetchone()[0]
        args.update(source=source[0] if source else 0, count=result[0] if result else 0, output=output)
    else:
        raise ValueError('Unsupported correction type.')
    last_change = conn.execute('SELECT MAX(id) FROM report_corrections WHERE engineer_id=? AND year=? AND month=?', key).fetchone()[0]
    args['version'] = hashlib.sha256(json.dumps([args, last_change], sort_keys=True).encode()).hexdigest()
    return args


def save(conn, data, working_day):
    state = preview(conn, data, working_day)
    if state['version'] != data.get('version'):
        raise ChangedReport('These records changed. Refresh the dashboard and review them again.')
    reason = data.get('reason', '')
    if not isinstance(reason, str) or not 1 <= len(reason.strip()) <= 1000:
        raise ValueError('Enter a reason of up to 1,000 characters.')
    key = (state['engineer_id'], state['year'], state['month'])
    if state['type'] == 'output':
        ids = data.get('included')
        if not isinstance(ids, list) or any(type(i) is not int for i in ids):
            raise ValueError('Review the source units first.')
        included = set(ids)
        units = state['units']
        if len(included) != len(ids) or not included.issubset({u['id'] for u in units}):
            raise ValueError('Choose only units shown in this review.')
        changes = [u for u in units if bool(u['included']) != (u['id'] in included)]
        if not changes:
            raise ValueError('Select a unit to exclude or restore.')
        cid = record(conn, *key, state['day'], 'Output', state['count'], len(ids), reason.strip(), changes)
        for unit in changes:
            if unit['included']:
                conn.execute('INSERT INTO output_exclusions VALUES (?,?)', (unit['id'], cid))
            else:
                conn.execute('DELETE FROM output_exclusions WHERE calibration_id=?', (unit['id'],))
    else:
        raw = str(data.get('value', '')).strip()
        if not re.fullmatch(r'[0-9]{1,9}', raw):
            raise ValueError('Enter a whole number of assessed mistakes.')
        count = int(raw)
        if count == state['count']:
            raise ValueError('Change the mistake count before saving.')
        if count > state['output'] and count != state['source']:
            raise ValueError('Mistakes cannot exceed assessed output.')
        cid = record(conn, *key, None, 'Quality', state['count'], count, reason.strip(),
                     dict(assessed_source=state['source'], output=state['output']))
        conn.execute('DELETE FROM quality_overrides WHERE engineer_id=? AND year=? AND month=?', key)
        if count != state['source']:
            conn.execute('INSERT INTO quality_overrides VALUES (?,?,?,?)', (*key, cid))
    conn.execute('UPDATE import_previews SET expires=0')


def register(app, get_db, get_reporting_db, working_day):
    @app.post('/api/corrections/preview')
    def correction_preview():
        try:
            with closing(get_reporting_db()) as conn:
                return jsonify(preview(conn, request.get_json(), working_day))
        except (KeyError, ValueError, TypeError, OverflowError) as exc:
            return jsonify(error=str(exc)), 400

    @app.get('/corrections')
    def correction_history():
        period = request.args.get('period', '')
        eid = request.args.get('eid', type=int)
        with closing(get_db()) as conn:
            rows = conn.execute('''SELECT c.*,e.formal_name,printf('%04d-%02d',year,month) AS period
                FROM report_corrections c LEFT JOIN engineers e ON c.engineer_id=e.id
                WHERE (?='' OR period=?) AND (? IS NULL OR engineer_id=?) ORDER BY c.id DESC''',
                (period, period, eid, eid)).fetchall()
            people = conn.execute('''SELECT DISTINCT e.id,e.formal_name FROM engineers e
                JOIN report_corrections c ON c.engineer_id=e.id ORDER BY e.formal_name''').fetchall()
        return render_template('corrections.html', period=period, eid=eid, people=people,
                               rows=[dict(row, changes=json.loads(row['details'])) for row in rows])
