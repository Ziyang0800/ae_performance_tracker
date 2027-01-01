"""Dated service periods. Original staff fields and imported records are never rewritten."""
import calendar
from report_corrections import init_corrections
import hashlib
import json
import re
from datetime import date, timedelta


def init_lifecycle(conn):
    init_corrections(conn)
    conn.executescript('''
    CREATE TABLE IF NOT EXISTS staff_roles(engineer_id INTEGER PRIMARY KEY,role TEXT NOT NULL CHECK(role IN ('AE','Admin')));
    INSERT OR IGNORE INTO staff_roles SELECT id,CASE WHEN track_performance=0 THEN 'Admin' ELSE 'AE' END FROM engineers;
    CREATE TABLE IF NOT EXISTS staff_lifecycle_profiles (
        engineer_id INTEGER PRIMARY KEY REFERENCES engineers(id),
        role TEXT NOT NULL CHECK(role IN ('AE','Admin')), legacy_json TEXT NOT NULL);
    CREATE TABLE IF NOT EXISTS staff_lifecycle_events (
        id INTEGER PRIMARY KEY AUTOINCREMENT, engineer_id INTEGER NOT NULL REFERENCES engineers(id),
        action TEXT NOT NULL, effective_date TEXT NOT NULL, details TEXT NOT NULL DEFAULT '{}',
        note TEXT NOT NULL DEFAULT '', created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
        void_reason TEXT, voided_at TEXT);
    CREATE INDEX IF NOT EXISTS idx_lifecycle_events ON staff_lifecycle_events(engineer_id,effective_date,id);
    CREATE TABLE IF NOT EXISTS staff_lifecycle_segments (
        engineer_id INTEGER NOT NULL, start_date TEXT NOT NULL, end_date TEXT NOT NULL,
        status TEXT NOT NULL CHECK(status IN ('active','training')),
        PRIMARY KEY(engineer_id,start_date));
    CREATE TABLE IF NOT EXISTS staff_admin_segments (
        engineer_id INTEGER NOT NULL REFERENCES engineers(id),
        start_date TEXT NOT NULL, end_date TEXT NOT NULL,
        PRIMARY KEY(engineer_id,start_date));
    CREATE VIEW IF NOT EXISTS staff_service_segments AS
        SELECT engineer_id,start_date,end_date,status FROM staff_lifecycle_segments
        UNION ALL SELECT engineer_id,start_date,end_date,'support' FROM staff_admin_segments;
    CREATE TABLE IF NOT EXISTS staff_quality_reviews (
        engineer_id INTEGER NOT NULL, year INTEGER NOT NULL, month INTEGER NOT NULL,
        assessed_mistakes INTEGER NOT NULL CHECK(assessed_mistakes>=0),
        source_hash TEXT NOT NULL, note TEXT NOT NULL, reviewed_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
        PRIMARY KEY(engineer_id,year,month));
    CREATE TABLE IF NOT EXISTS staff_quality_review_audit (
        id INTEGER PRIMARY KEY AUTOINCREMENT, engineer_id INTEGER NOT NULL,
        year INTEGER NOT NULL, month INTEGER NOT NULL, assessed_mistakes INTEGER NOT NULL,
        source_hash TEXT NOT NULL,note TEXT NOT NULL,reviewed_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP);
    ''')


def iso(value):
    try:
        return date.fromisoformat(str(value))
    except (ValueError, TypeError):
        raise ValueError('Enter a valid date in YYYY-MM-DD format.')


def managed(conn, eid):
    return conn.execute('SELECT 1 FROM staff_lifecycle_profiles WHERE engineer_id=?', (eid,)).fetchone() is not None


def begin_management(conn, eid):
    if managed(conn, eid):
        return
    cur = conn.execute('SELECT * FROM engineers WHERE id=?', (eid,))
    row = cur.fetchone()
    if row is None:
        raise ValueError('Staff member unavailable.')
    person = dict(zip([d[0] for d in cur.description], row))
    start = person['joined_date'] or person['activation_date']
    if not start:
        raise ValueError('Confirm the original joining date in Edit profile before recording changes.')
    iso(start)
    role = conn.execute('SELECT role FROM staff_roles WHERE engineer_id=?',(eid,)).fetchone()
    conn.execute('INSERT INTO staff_lifecycle_profiles VALUES (?,?,?)',
                 (eid, role[0] if role else 'AE' if person['track_performance'] else 'Admin', json.dumps(person)))
    active = person['activation_date']
    add_event(conn, eid, 'join', start, {'status': 'active' if active and active <= start else 'training'}, 'Original profile baseline')
    if active and active > start:
        add_event(conn, eid, 'activate', active, {}, 'Original activation baseline')
    if person['resigned_date']:
        add_event(conn, eid, 'depart', person['resigned_date'], {}, 'Original departure baseline')


def add_event(conn, eid, action, when, details, note):
    conn.execute('INSERT INTO staff_lifecycle_events(engineer_id,action,effective_date,details,note) VALUES (?,?,?,?,?)',
                 (eid, action, str(iso(when)), json.dumps(details), note.strip()))


def role_at(conn, eid, when=None):
    """Use the explicitly confirmed starting role, even for a backfilled transfer."""
    when = str(when or date.today())
    role = None
    for day, raw in conn.execute("""SELECT effective_date,details FROM staff_lifecycle_events
            WHERE engineer_id=? AND action='role' AND voided_at IS NULL ORDER BY effective_date,id""", (eid,)):
        details = json.loads(raw)
        if role is None:
            role = details['from_role']
        if day > when:
            break
        role = details['to_role']
    if role:
        return role
    row = conn.execute("""SELECT COALESCE(r.role,p.role,CASE WHEN e.track_performance=0 THEN 'Admin' ELSE 'AE' END)
        FROM engineers e LEFT JOIN staff_roles r ON r.engineer_id=e.id
        LEFT JOIN staff_lifecycle_profiles p ON p.engineer_id=e.id WHERE e.id=?""", (eid,)).fetchone()
    return row[0] if row else None


def split_roles(segments, changes):
    """Intersect service and role dates. Only AE intervals enter existing KPI views."""
    if not changes:
        return segments, []
    role = changes[0][1]['from_role']
    previous = None
    for day, change in changes:
        if day == previous or role != change['from_role']:
            raise ValueError('Role changes must alternate on distinct dates. Correct the conflicting entry first.')
        if not any(start <= day <= end for _,start,end,_ in segments):
            raise ValueError('The role change must fall within a service period.')
        previous, role = day, change['to_role']
    assessed, support = [], []
    for eid, start, end, status in segments:
        role = changes[0][1]['from_role']
        def append_interval(a, b, current):
            if current == 'Admin':
                support.append((eid,a,b))
            else:
                assessed.append((eid,a,b,status))
        for day, change in changes:
            if day > end:
                break
            if day > start:
                append_interval(start, str(iso(day)-timedelta(days=1)), role)
                start = day
            role = change['to_role']
        append_interval(start, end, role)
    return assessed, support


def rebuild(conn, eid):
    rows = conn.execute('SELECT action,effective_date,details FROM staff_lifecycle_events '
                        'WHERE engineer_id=? AND voided_at IS NULL ORDER BY effective_date,id', (eid,)).fetchall()
    segments, start, status, employed, last_exit = [], None, None, False, None
    for action, when, raw in rows:
        when, details = iso(when), json.loads(raw)
        if action in ('transfer','assignment_corrected','role'):
            continue
        if action in ('join', 'rejoin'):
            if employed or (action == 'join' and segments):
                raise ValueError('Service periods must not overlap. Record departure before rejoining.')
            if last_exit and when <= last_exit:
                raise ValueError('Rejoining must be after the last working day.')
            if action == 'rejoin' and last_exit is None:
                raise ValueError('A rejoining record requires an earlier departure.')
            employed, start, status = True, when, details.get('status', 'training')
            if status not in ('active', 'training'):
                raise ValueError('Choose Under Training or KPI Active.')
        elif action in ('train', 'activate', 'depart'):
            if not employed:
                raise ValueError('Training, activation and departure must fall within a service period.')
            end = when if action == 'depart' else when-timedelta(days=1)
            if end >= start:
                segments.append((eid, start.isoformat(), end.isoformat(), status))
            if action == 'depart':
                employed, start, status, last_exit = False, None, None, when
            else:
                next_status = 'active' if action == 'activate' else 'training'
                if status == next_status:
                    raise ValueError('This staff member already has that status on the effective date.')
                start, status = when, next_status
        else:
            raise ValueError('Unsupported lifecycle action.')
    if employed:
        segments.append((eid, start.isoformat(), '9999-12-31', status))
    for action, when, _ in rows:
        if action == 'transfer':
            start_month = when[:7]+'-01'
            end_month = when[:7]+f'-{calendar.monthrange(int(when[:4]),int(when[5:7]))[1]:02d}'
            if not any(a <= end_month and b >= start_month for _,a,b,_ in segments):
                raise ValueError('Correct the station transfer first; its month no longer overlaps a service period.')
    changes = [(day,json.loads(raw)) for action,day,raw in rows if action=='role']
    segments, support = split_roles(segments, changes)
    overrides = conn.execute('SELECT year,month FROM quality_overrides WHERE engineer_id=?', (eid,)).fetchall()
    if overrides:
        previous = conn.execute('SELECT * FROM staff_service_segments WHERE engineer_id=?', (eid,)).fetchall()
        for year, month in overrides:
            first = f'{year}-{month:02d}-01'
            last = f'{year}-{month:02d}-{calendar.monthrange(year,month)[1]:02d}'
            def ranges(entries):
                return sorted((max(a, first), min(b, last)) for _,a,b,status in entries
                              if status == 'active' and a <= last and b >= first)
            if ranges(segments) != (ranges(previous) if previous else [(first, last)]):
                conn.execute('DELETE FROM quality_overrides WHERE engineer_id=? AND year=? AND month=?', (eid,year,month))
    conn.execute('DELETE FROM staff_lifecycle_segments WHERE engineer_id=?', (eid,))
    conn.executemany('INSERT INTO staff_lifecycle_segments VALUES (?,?,?,?)', segments)
    conn.execute('DELETE FROM staff_admin_segments WHERE engineer_id=?', (eid,))
    conn.executemany('INSERT INTO staff_admin_segments VALUES (?,?,?)', support)


def version(conn, eid):
    return conn.execute('SELECT COUNT(*)+COUNT(voided_at) FROM staff_lifecycle_events WHERE engineer_id=?', (eid,)).fetchone()[0]


def state_at(conn, eid, when=None):
    when = str(when or date.today())
    if not managed(conn, eid):
        r = conn.execute('SELECT joined_date,activation_date,resigned_date,track_performance FROM engineers WHERE id=?', (eid,)).fetchone()
        if r[2] and r[2] <= when:
            return 'departed'
        if r[0] and r[0] > when:
            return 'scheduled'
        role=conn.execute('SELECT role FROM staff_roles WHERE engineer_id=?',(eid,)).fetchone()
        admin=role[0]=='Admin' if role else not r[3]
        return 'support' if admin else 'active' if r[1] and r[1] <= when else 'training'
    segment = conn.execute('SELECT status FROM staff_service_segments WHERE engineer_id=? AND start_date<=? AND end_date>=?', (eid,when,when)).fetchone()
    if not segment:
        earlier = conn.execute('SELECT 1 FROM staff_service_segments WHERE engineer_id=? AND end_date<?',(eid,when)).fetchone()
        return 'scheduled' if not earlier and conn.execute('SELECT 1 FROM staff_service_segments WHERE engineer_id=? AND start_date>?', (eid,when)).fetchone() else 'departed'
    role = role_at(conn,eid,when)
    return 'support' if role == 'Admin' and segment[0]=='active' else segment[0]


def assessed_in_month(conn, eid, year, month):
    if not managed(conn, eid):
        return True
    start = f'{int(year):04d}-{int(month):02d}-01'
    end = f'{int(year):04d}-{int(month):02d}-{calendar.monthrange(int(year),int(month))[1]:02d}'
    return conn.execute("SELECT 1 FROM staff_lifecycle_segments WHERE engineer_id=? AND status='active' AND start_date<=? AND end_date>=?", (eid,end,start)).fetchone() is not None


def quality_reviews_needed(conn):
    result = []
    rows = conn.execute('''SELECT q.engineer_id,q.year,q.month,q.mistakes,e.username,e.formal_name
        FROM main.quality_logs q JOIN main.engineers e ON e.id=q.engineer_id
        JOIN staff_lifecycle_profiles p ON p.engineer_id=e.id''').fetchall()
    for eid, year, month, total, username, name in rows:
        ranges = conn.execute("SELECT start_date,end_date FROM staff_lifecycle_segments WHERE engineer_id=? AND status='active'", (eid,)).fetchall()
        first = f'{year:04d}-{month:02d}-01'
        last = f'{year:04d}-{month:02d}-{calendar.monthrange(year,month)[1]:02d}'
        ranges = sorted((max(a,first),min(b,last)) for a,b in ranges if a <= last and b >= first)
        if any(a <= first and b >= last for a,b in ranges) or not any(a <= last and b >= first for a,b in ranges):
            continue
        dated = conn.execute('SELECT id,reject_date FROM main.rejection_logs WHERE LOWER(TRIM(cal_by))=LOWER(TRIM(?)) AND reject_year=? AND reject_month=? ORDER BY id', (username,year,month)).fetchall()
        if total == len(dated) and all(str(d[1] or '')[:10] >= first and str(d[1] or '')[:10] <= last for d in dated):
            continue
        fingerprint = hashlib.sha256(json.dumps([total,[list(r) for r in dated], [list(r) for r in ranges]], sort_keys=True).encode()).hexdigest()
        reviewed = conn.execute('SELECT source_hash FROM staff_quality_reviews WHERE engineer_id=? AND year=? AND month=?', (eid,year,month)).fetchone()
        if not reviewed or reviewed[0] != fingerprint:
            result.append(dict(engineer_id=eid, year=year, month=month, source_total=total,
                               dated_count=len(dated), source_hash=fingerprint, name=name))
    return result


class QualityReviewRequired(Exception):
    def __init__(self, items):
        self.items = items


def reporting_views(conn):
    """Read-only TEMP projections for reporting; writers always use the raw connection."""
    if conn.execute("SELECT 1 FROM sqlite_temp_master WHERE type='view' AND name='calibrations'").fetchone():
        return conn
    pending = quality_reviews_needed(conn)
    if pending:
        raise QualityReviewRequired(pending)
    conn.create_function('staff_name_key',1,lambda value:re.sub(r'\s+',' ',str(value or '').strip().replace('"','')).lower(),deterministic=True)
    # executescript commits a pending import before creating the report views.
    views = '''
    CREATE TEMP VIEW engineers AS SELECT e.id,e.station_id,e.username,e.formal_name,e.display_name,e.shift_hours,
        e.is_active,e.track_performance,e.joined_date,
        CASE WHEN p.engineer_id IS NULL THEN e.activation_date ELSE
          COALESCE((SELECT MIN(start_date) FROM staff_lifecycle_segments s WHERE s.engineer_id=e.id AND s.status='active'),'9999-12-31') END AS activation_date,
        CASE WHEN p.engineer_id IS NULL THEN e.resigned_date ELSE NULL END AS resigned_date,e.custom_target_pi
        FROM main.engineers e LEFT JOIN staff_lifecycle_profiles p ON p.engineer_id=e.id;
    CREATE TEMP VIEW eligible_calibrations AS SELECT c.* FROM main.calibrations c WHERE
        c.cal_by IS NULL OR LOWER(TRIM(c.cal_by)) NOT IN (
            SELECT LOWER(TRIM(e.username)) FROM staff_lifecycle_profiles p JOIN main.engineers e ON e.id=p.engineer_id WHERE e.username IS NOT NULL) OR
        EXISTS (SELECT 1 FROM staff_lifecycle_segments s JOIN main.engineers e ON e.id=s.engineer_id WHERE LOWER(TRIM(e.username))=LOWER(TRIM(c.cal_by)) AND s.status='active' AND printf('%04d-%02d-%02d',c.cal_year,c.cal_month,c.cal_day) BETWEEN s.start_date AND s.end_date);
    CREATE TEMP VIEW calibrations AS SELECT c.* FROM eligible_calibrations c
        WHERE NOT EXISTS (SELECT 1 FROM output_exclusions x WHERE x.calibration_id=c.id);
    CREATE TEMP VIEW attendance AS SELECT a.* FROM main.attendance a WHERE
        staff_name_key(a.formal_name) NOT IN (
            SELECT staff_name_key(e.formal_name) FROM staff_lifecycle_profiles p JOIN main.engineers e ON e.id=p.engineer_id) OR
        EXISTS (SELECT 1 FROM staff_lifecycle_segments s JOIN main.engineers e ON e.id=s.engineer_id WHERE staff_name_key(e.formal_name)=staff_name_key(a.formal_name) AND s.status='active' AND printf('%04d-%02d-%02d',a.year,a.month,a.day) BETWEEN s.start_date AND s.end_date);
    CREATE TEMP VIEW rejection_logs AS SELECT r.* FROM main.rejection_logs r WHERE
        r.cal_by IS NULL OR LOWER(TRIM(r.cal_by)) NOT IN (
            SELECT LOWER(TRIM(e.username)) FROM staff_lifecycle_profiles p JOIN main.engineers e ON e.id=p.engineer_id WHERE e.username IS NOT NULL) OR
        EXISTS (SELECT 1 FROM staff_lifecycle_segments s JOIN main.engineers e ON e.id=s.engineer_id WHERE LOWER(TRIM(e.username))=LOWER(TRIM(r.cal_by)) AND s.status='active' AND substr(r.reject_date,1,10) BETWEEN s.start_date AND s.end_date);
    CREATE TEMP VIEW assessed_quality AS SELECT q.id,q.engineer_id,q.year,q.month,
        CASE WHEN p.engineer_id IS NULL THEN q.mistakes
          WHEN EXISTS(SELECT 1 FROM staff_lifecycle_segments s WHERE s.engineer_id=q.engineer_id AND s.status='active' AND s.start_date<=printf('%04d-%02d-01',q.year,q.month) AND s.end_date>=date(printf('%04d-%02d-01',q.year,q.month),'+1 month','-1 day')) THEN q.mistakes
          WHEN NOT EXISTS(SELECT 1 FROM staff_lifecycle_segments s WHERE s.engineer_id=q.engineer_id AND s.status='active' AND s.start_date<=date(printf('%04d-%02d-01',q.year,q.month),'+1 month','-1 day') AND s.end_date>=printf('%04d-%02d-01',q.year,q.month)) THEN 0
          ELSE COALESCE(v.assessed_mistakes,(SELECT COUNT(*) FROM rejection_logs r JOIN main.engineers e ON e.id=q.engineer_id WHERE LOWER(TRIM(r.cal_by))=LOWER(TRIM(e.username)) AND r.reject_year=q.year AND r.reject_month=q.month)) END AS mistakes
        FROM main.quality_logs q LEFT JOIN staff_lifecycle_profiles p ON p.engineer_id=q.engineer_id LEFT JOIN staff_quality_reviews v ON v.engineer_id=q.engineer_id AND v.year=q.year AND v.month=q.month;
    CREATE TEMP VIEW quality_logs AS SELECT q.* FROM assessed_quality q
        WHERE NOT EXISTS (SELECT 1 FROM quality_overrides x WHERE x.engineer_id=q.engineer_id AND x.year=q.year AND x.month=q.month)
        UNION ALL SELECT NULL,x.engineer_id,x.year,x.month,c.new_count FROM quality_overrides x
        JOIN report_corrections c ON c.id=x.correction_id;
    '''
    for statement in views.split(';'):
        if statement.strip():
            conn.execute(statement)
    return conn


def annotate_activity(conn, frame, username=None):
    """Explain exclusions in raw unit downloads without hiding or rewriting units."""
    statuses=[]
    for _, row in frame.iterrows():
        user=row.get('Calibrated By', username)
        eid=conn.execute('SELECT id FROM main.engineers WHERE LOWER(TRIM(username))=LOWER(TRIM(?))',(user,)).fetchone()
        if not eid or not managed(conn,eid[0]):
            statuses.append('Original eligibility')
            continue
        try:
            when=str(iso(str(row.get('Reporting Date',row.get('Calibration Date')))[:10]))
        except ValueError:
            statuses.append('Date needs review')
            continue
        segment=conn.execute('SELECT status FROM staff_service_segments WHERE engineer_id=? AND start_date<=? AND end_date>=?',(eid[0],when,when)).fetchone()
        statuses.append({'active':'KPI active','training':'Under training','support':'Admin'}.get(segment[0]) if segment else 'Outside service')
    result=frame.copy()
    result['Lifecycle status']=statuses
    if 'Calibration ID' in result:
        excluded = {r[0] for r in conn.execute('SELECT calibration_id FROM output_exclusions')}
        result['Output correction'] = result['Calibration ID'].map(lambda i: 'Excluded' if i in excluded else '')
    return result


def employment_in_month(conn,eid,year,month):
    first=f'{year:04d}-{month:02d}-01'
    last=f'{year:04d}-{month:02d}-{calendar.monthrange(year,month)[1]:02d}'
    if not managed(conn,eid):
        return None
    employed=conn.execute('SELECT 1 FROM staff_service_segments WHERE engineer_id=? AND start_date<=? AND end_date>=?',(eid,last,first)).fetchone() is not None
    joins=conn.execute("SELECT 1 FROM staff_lifecycle_events WHERE engineer_id=? AND action IN ('join','rejoin') AND voided_at IS NULL AND effective_date BETWEEN ? AND ?",(eid,first,last)).fetchone() is not None
    exits=conn.execute("SELECT 1 FROM staff_lifecycle_events WHERE engineer_id=? AND action='depart' AND voided_at IS NULL AND effective_date BETWEEN ? AND ?",(eid,first,last)).fetchone() is not None
    return employed, joins, exits


def history_profile(conn,eid):
    if not managed(conn,eid):
        return {}
    today=date.today()
    ranges=conn.execute('SELECT start_date,end_date FROM staff_service_segments WHERE engineer_id=? ORDER BY start_date',(eid,)).fetchall()
    employed_days=sum(max(0,(min(iso(b),today)-iso(a)).days+1) for a,b in ranges if iso(a)<=today)
    joins=conn.execute("SELECT COUNT(*) FROM staff_lifecycle_events WHERE engineer_id=? AND action IN ('join','rejoin') AND voided_at IS NULL AND effective_date<=?",(eid,str(today))).fetchone()[0]
    departure=conn.execute("SELECT effective_date FROM staff_lifecycle_events WHERE engineer_id=? AND action='depart' AND voided_at IS NULL AND effective_date<=? ORDER BY effective_date DESC LIMIT 1",(eid,str(today))).fetchone()
    return dict(tenure=f'{employed_days} employed days / {joins} service period'+('s' if joins!=1 else ''),
                resigned=departure[0] if departure and state_at(conn,eid)=='departed' else None)
