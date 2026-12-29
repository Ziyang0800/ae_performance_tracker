"""Team workspace data and transactional preview/commit workflows."""
import json
import math
import secrets
from datetime import date
from flask import request, session, jsonify, g
import staff_lifecycle as life
from report_corrections import record
from pi_targets import value_at, station_target
from staff_visibility import employment_timeline

LABELS = {'active':'KPI active', 'training':'Under training', 'departed':'Departed',
          'support':'Support', 'scheduled':'Scheduled'}


def workspace_data(conn):
    today = date.today().isoformat()
    people = []
    for row in conn.execute('SELECT e.*,s.name AS station_name,s.target_pi AS default_station_target FROM engineers e LEFT JOIN stations s ON s.id=e.station_id ORDER BY e.formal_name'):
        p = dict(row)
        target_today = date.today()
        p['custom_target_pi'] = value_at(conn,'engineer',p['id'],target_today.year,target_today.month,p['custom_target_pi'])
        p['state'] = life.state_at(conn, p['id'], today)
        p['status'] = LABELS[p['state']]
        profile = conn.execute('SELECT role FROM staff_lifecycle_profiles WHERE engineer_id=?', (p['id'],)).fetchone()
        p['role'] = life.role_at(conn, p['id'], today)
        if p['role']=='Admin' and p['state']=='active':
            p['state'],p['status']='support',LABELS['support']
        p['managed'] = profile is not None
        p['version'] = life.version(conn, p['id'])
        st = conn.execute('SELECT h.station_id,s.name FROM engineer_station_history h JOIN stations s ON s.id=h.station_id WHERE h.engineer_id=? AND h.effective_year*100+h.effective_month<=? ORDER BY h.effective_year DESC,h.effective_month DESC LIMIT 1', (p['id'],date.today().year*100+date.today().month)).fetchone()
        if st:
            p['current_station_id'], p['current_station'] = st
        else:
            p['current_station_id'], p['current_station'] = p['station_id'], p['station_name'] or 'Unassigned'
        assigned = conn.execute('SELECT target_pi FROM stations WHERE id=?',(p['current_station_id'],)).fetchone()
        p['default_station_target'] = station_target(conn,p['current_station_id'],target_today.year,target_today.month,assigned[0] if assigned else 3.0)
        p['events'] = [dict(r) for r in conn.execute('SELECT * FROM staff_lifecycle_events WHERE engineer_id=? ORDER BY effective_date DESC,id DESC', (p['id'],))]
        recorded_assignments={(e['effective_date'][:7],json.loads(e['details']).get('station_id')) for e in p['events'] if not e['voided_at'] and e['action'] in ('transfer','rejoin')}
        for h in conn.execute('SELECT id,station_id,effective_year,effective_month FROM engineer_station_history WHERE engineer_id=?',(p['id'],)):
            period=f'{h[2]:04d}-{h[3]:02d}'
            if (period,h[1]) not in recorded_assignments:
                p['events'].append(dict(id=-h[0],engineer_id=p['id'],action='legacy_transfer',effective_date=period+'-01',details=json.dumps({'station_id':h[1]}),note='Original station assignment',created_at=None,voided_at=None,void_reason=None))
        p['events'].sort(key=lambda e:(e['effective_date'],e['id']),reverse=True)
        p['current_start'] = p['joined_date'] or p['activation_date']
        p['kpi_start'] = p['activation_date']
        if p['managed']:
            start = conn.execute("SELECT effective_date FROM staff_lifecycle_events WHERE engineer_id=? AND action IN ('join','rejoin') AND voided_at IS NULL AND effective_date<=? ORDER BY effective_date DESC,id DESC LIMIT 1", (p['id'],today)).fetchone()
            p['current_start'] = start[0] if start else None
            segment = conn.execute("SELECT start_date FROM staff_lifecycle_segments WHERE engineer_id=? AND status='active' AND start_date<=? AND end_date>=?", (p['id'],today,today)).fetchone()
            p['kpi_start'] = segment[0] if segment else None
        # Raw input records during training / gaps remain available for review.
        p['activity'] = []
        if p['managed']:
            for status,label in (('training','Training units'),('active','Assessed units'),('support','Admin units')):
                count = conn.execute("SELECT COUNT(*) FROM main.calibrations c JOIN main.engineers e ON LOWER(TRIM(e.username))=LOWER(TRIM(c.cal_by)) WHERE e.id=? AND EXISTS(SELECT 1 FROM staff_service_segments g WHERE g.engineer_id=e.id AND g.status=? AND printf('%04d-%02d-%02d',c.cal_year,c.cal_month,c.cal_day) BETWEEN g.start_date AND g.end_date)", (p['id'],status)).fetchone()[0]
                if count or status!='support':
                    p['activity'].append({'label':label, 'count':count})
            total = conn.execute('SELECT COUNT(*) FROM main.calibrations WHERE LOWER(TRIM(cal_by))=LOWER(TRIM(?))', (p['username'],)).fetchone()[0]
            p['activity'].append({'label':'Outside service / needs review', 'count':total-sum(x['count'] for x in p['activity'])})
        people.append(p)
    return dict(people=people, pending_quality=life.quality_reviews_needed(conn), timeline=employment_timeline(conn, people))


def station_id(conn, raw, optional=False):
    if optional and raw in ('', None):
        return None
    try:
        sid = int(raw)
    except (ValueError, TypeError):
        raise ValueError('Choose a valid station.')
    if not conn.execute('SELECT 1 FROM stations WHERE id=?', (sid,)).fetchone():
        raise ValueError('Choose an existing station.')
    return sid


def transfer(conn, eid, data):
    period = str(data.get('effective_date', ''))
    if len(period) != 7:
        raise ValueError('Choose an effective reporting month.')
    when = life.iso(period+'-01')
    sid = station_id(conn, data.get('station_id'))
    # Employment on any day of the month is sufficient for a monthly transfer.
    end = date(when.year, when.month, __import__('calendar').monthrange(when.year,when.month)[1])
    if not conn.execute('SELECT 1 FROM staff_service_segments WHERE engineer_id=? AND start_date<=? AND end_date>=?', (eid,str(end),str(when))).fetchone():
        raise ValueError('Transfer month must overlap an employment period.')
    existing = conn.execute('SELECT station_id FROM engineer_station_history WHERE engineer_id=? AND effective_year=? AND effective_month=?', (eid,when.year,when.month)).fetchone()
    if existing:
        raise ValueError('An assignment already exists for this month. Correct that timeline entry instead of overwriting it.')
    base = conn.execute('SELECT station_id,joined_date,activation_date FROM engineers WHERE id=?', (eid,)).fetchone()
    start = life.iso(base[1] or base[2])
    # Preserve station fallback before the first transfer, including a same-month rejoin.
    if base[0] and (start.year,start.month)!=(when.year,when.month):
        conn.execute('INSERT OR IGNORE INTO engineer_station_history(engineer_id,station_id,effective_year,effective_month) VALUES (?,?,?,?)', (eid,base[0],start.year,start.month))
    conn.execute('INSERT INTO engineer_station_history(engineer_id,station_id,effective_year,effective_month) VALUES (?,?,?,?)', (eid,sid,when.year,when.month))
    life.add_event(conn,eid,'transfer',str(when),{'station_id':sid,'period':period,'actor':g.access_user['username']},data.get('note',''))


def change_role(conn, eid, data):
    when = life.iso(data.get('effective_date'))
    target = data.get('to_role')
    note = str(data.get('note') or '').strip()
    if target not in ('AE','Admin') or not note:
        raise ValueError('Choose a role change and enter a reason.')
    source = 'Admin' if target=='AE' else 'AE'
    latest = conn.execute("""SELECT effective_date,details FROM staff_lifecycle_events
        WHERE engineer_id=? AND action='role' AND voided_at IS NULL ORDER BY effective_date DESC LIMIT 1""",
        (eid,)).fetchone()
    if latest:
        if str(when) <= latest[0] or json.loads(latest[1])['to_role'] != source:
            raise ValueError('Continue from the most recent role. Correct later changes first if replacing a date.')
    elif when > date.today() and life.role_at(conn,eid) != source:
        raise ValueError('A future change must start from the current role.')
    # Original Admin profiles can predate reporting history. Restore assessment of
    # their confirmed AE intervals only. Explicit reporting decisions take priority.
    tracked = conn.execute('SELECT track_performance FROM engineers WHERE id=?',(eid,)).fetchone()[0]
    flags = conn.execute("SELECT 1 FROM reporting_flag_history WHERE entity_type='engineer' AND entity_id=?", (eid,)).fetchone()
    restore = not latest and not flags and tracked==0 and life.role_at(conn,eid)=='Admin'
    if restore:
        conn.execute('UPDATE engineers SET track_performance=1 WHERE id=?', (eid,))
    life.add_event(conn,eid,'role',str(when),dict(from_role=source,to_role=target,
                   enabled_ae_reporting=restore,actor=g.access_user['username']),note)


def apply_change(conn, data):
    action = data.get('action')
    if len(str(data.get('note',''))) > 2000:
        raise ValueError('Keep the supporting note within 2,000 characters.')
    if action == 'hire':
        name = str(data.get('formal_name','')).strip()
        username = str(data.get('username','')).strip()
        role = data.get('role','AE')
        if not name or not username or role not in ('AE','Admin'):
            raise ValueError('Enter a name, unique username and role.')
        when = str(life.iso(data.get('effective_date')))
        sid = station_id(conn,data.get('station_id'),optional=role=='Admin')
        shift = float(data.get('shift_hours',8))
        if not math.isfinite(shift) or shift <= 0 or shift > 24:
            raise ValueError('Shift hours must be greater than zero and at most 24.')
        if conn.execute('SELECT 1 FROM engineers WHERE LOWER(TRIM(username))=LOWER(TRIM(?))',(username,)).fetchone():
            raise ValueError('That username already belongs to a staff member. Use Rejoin for an existing person.')
        cur = conn.execute('INSERT INTO engineers(formal_name,username,station_id,shift_hours,joined_date,track_performance,is_active) VALUES (?,?,?,?,?,?,1)', (name,username,sid,shift,when,int(role=='AE')))
        eid = cur.lastrowid
        person = dict(conn.execute('SELECT * FROM engineers WHERE id=?',(eid,)).fetchone())
        conn.execute('INSERT INTO staff_lifecycle_profiles VALUES (?,?,?)',(eid,role,json.dumps(person)))
        conn.execute('INSERT INTO staff_roles VALUES (?,?)',(eid,role))
        life.add_event(conn,eid,'join',when,{'status':data.get('initial_status','training')},data.get('note',''))
        if sid:
            dt=life.iso(when)
            conn.execute('INSERT INTO engineer_station_history(engineer_id,station_id,effective_year,effective_month) VALUES (?,?,?,?)',(eid,sid,dt.year,dt.month))
    elif action == 'review_quality':
        eid = int(data.get('engineer_id',0))
        if int(data.get('version',-1)) != life.version(conn,eid):
            raise ValueError('This profile changed. Refresh before reviewing counts.')
    else:
        eid = int(data.get('engineer_id',0))
        if int(data.get('version',-1)) != life.version(conn,eid):
            raise ValueError('This profile changed in another tab. Refresh before saving.')
        life.begin_management(conn,eid)
        if action == 'void':
            note = str(data.get('note','')).strip()
            if not note:
                raise ValueError('A correction reason is required.')
            event_id=int(data.get('event_id',0))
            if event_id<0:
                assignment=conn.execute('SELECT * FROM engineer_station_history WHERE id=? AND engineer_id=?',(-event_id,eid)).fetchone()
                if not assignment:
                    raise ValueError('That original assignment changed. Refresh before correcting it.')
                dt=f"{assignment['effective_year']:04d}-{assignment['effective_month']:02d}-01"
                # Reject stale menus if a subsequently recorded lifecycle event owns this row.
                for prior in conn.execute("SELECT details FROM staff_lifecycle_events WHERE engineer_id=? AND action IN ('transfer','rejoin') AND voided_at IS NULL AND substr(effective_date,1,7)=?",(eid,dt[:7])):
                    if json.loads(prior[0]).get('station_id')==assignment['station_id']:
                        raise ValueError('This assignment now has a recorded timeline entry. Refresh before correcting it.')
                life.add_event(conn,eid,'assignment_corrected',dt,dict(station_id=assignment['station_id'],original_assignment=dict(assignment),actor=g.access_user['username']),note)
                conn.execute('DELETE FROM engineer_station_history WHERE id=?',(-event_id,))
                event=None
            else:
                event = conn.execute('SELECT * FROM staff_lifecycle_events WHERE id=? AND engineer_id=? AND voided_at IS NULL',(event_id,eid)).fetchone()
            if event_id>=0 and (not event or (event['action']!='role' and event['note'].endswith('baseline')) or event['action']=='assignment_corrected'):
                raise ValueError('Choose a recorded change to correct. Original baseline entries are retained.')
            if event and (event['action']=='transfer' or (event['action']=='rejoin' and json.loads(event['details']).get('created_assignment'))):
                details=json.loads(event['details']);dt=life.iso(event['effective_date'])
                conn.execute('DELETE FROM engineer_station_history WHERE engineer_id=? AND effective_year=? AND effective_month=? AND station_id=?',(eid,dt.year,dt.month,details['station_id']))
            if event:
                info = json.loads(event['details'])
                if event['action']=='role':
                    if conn.execute("""SELECT 1 FROM staff_lifecycle_events WHERE engineer_id=? AND action='role'
                            AND voided_at IS NULL AND effective_date>?""",(eid,event['effective_date'])).fetchone():
                        raise ValueError('Correct the latest role change first.')
                    if info.get('enabled_ae_reporting'):
                        conn.execute("""UPDATE engineers SET track_performance=0 WHERE id=?
                            AND NOT EXISTS (SELECT 1 FROM reporting_flag_history WHERE entity_type='engineer' AND entity_id=?)""",(eid,eid))
                info['void_actor'] = g.access_user['username']
                conn.execute('UPDATE staff_lifecycle_events SET void_reason=?,voided_at=CURRENT_TIMESTAMP,details=? WHERE id=?',
                             (note,json.dumps(info),event['id']))
        elif action == 'role':
            change_role(conn,eid,data)
        elif action == 'transfer':
            life.rebuild(conn,eid)
            transfer(conn,eid,data)
        elif action in ('rejoin','depart','train','activate'):
            when = str(life.iso(data.get('effective_date')))
            if action=='rejoin':
                sid=station_id(conn,data.get('station_id'))
                dt=life.iso(when)
                existing=conn.execute('SELECT station_id FROM engineer_station_history WHERE engineer_id=? AND effective_year=? AND effective_month=?',(eid,dt.year,dt.month)).fetchone()
                details={'status':data.get('initial_status','training'),'station_id':sid,'created_assignment':existing is None}
            else:
                details={}
            if action == 'rejoin':
                details['actor'] = g.access_user['username']
            life.add_event(conn,eid,action,when,details,data.get('note',''))
            if action=='rejoin':
                # Station applicability remains monthly. Require an explicit transfer if this
                # month already has a different assignment; never overwrite an earlier record.
                dt=life.iso(when)
                existing=conn.execute('SELECT station_id FROM engineer_station_history WHERE engineer_id=? AND effective_year=? AND effective_month=?',(eid,dt.year,dt.month)).fetchone()
                if existing and existing[0]!=sid:
                    raise ValueError('A different station is already assigned in this month. Correct that assignment first.')
                conn.execute('INSERT OR IGNORE INTO engineer_station_history(engineer_id,station_id,effective_year,effective_month) VALUES (?,?,?,?)',(eid,sid,dt.year,dt.month))
        else:
            raise ValueError('Choose a supported change type.')
    if action != 'review_quality':
        life.rebuild(conn,eid)
    reviews = life.quality_reviews_needed(conn)
    provided = data.get('quality_reviews',{})
    for r in reviews:
        key=f"{r['engineer_id']}-{r['year']}-{r['month']}"
        if key not in provided:
            continue
        entry=provided[key]
        raw_count=entry['count']
        count=int(raw_count)
        if isinstance(raw_count,bool) or str(raw_count).strip() not in (str(count),str(count)+'.0'):
            raise ValueError('Enter a whole number of assessed mistakes.')
        if count<0 or count>r['source_total'] or not str(entry.get('note','')).strip():
            raise ValueError('Reviewed mistakes must be between zero and the source total; include a review reason.')
        key = (r['engineer_id'], r['year'], r['month'])
        previous = conn.execute('SELECT assessed_mistakes FROM staff_quality_reviews WHERE engineer_id=? AND year=? AND month=?', key).fetchone()
        conn.execute('DELETE FROM quality_overrides WHERE engineer_id=? AND year=? AND month=?', key)
        record(conn, *key, None, 'Quality review', previous[0] if previous else None, count,
               entry['note'], dict(source_total=r['source_total'], dated_count=r['dated_count']))
        conn.execute('INSERT INTO staff_quality_reviews(engineer_id,year,month,assessed_mistakes,source_hash,note) VALUES (?,?,?,?,?,?) ON CONFLICT(engineer_id,year,month) DO UPDATE SET assessed_mistakes=excluded.assessed_mistakes,source_hash=excluded.source_hash,note=excluded.note,reviewed_at=CURRENT_TIMESTAMP',(r['engineer_id'],r['year'],r['month'],count,r['source_hash'],entry['note']))
        conn.execute('INSERT INTO staff_quality_review_audit(engineer_id,year,month,assessed_mistakes,source_hash,note) VALUES (?,?,?,?,?,?)', (r['engineer_id'],r['year'],r['month'],count,r['source_hash'],entry['note']))
    return eid, life.quality_reviews_needed(conn)


def register(app, get_db):
    @app.post('/team/change')
    def staff_change():
        data=request.get_json(silent=True) or {}
        token=session.get('team_token')
        if not token or not secrets.compare_digest(token,str(data.get('token',''))):
            return jsonify(error='Refresh Team & settings before recording a change.'),400
        conn=get_db()
        try:
            conn.execute('BEGIN IMMEDIATE')
            eid,reviews=apply_change(conn,data)
            if data.get('commit') is True:
                if reviews:
                    raise ValueError('Complete the assessed mistake reviews before saving this change.')
                conn.commit()
                return jsonify(saved=True,engineer_id=eid)
            person=conn.execute('SELECT formal_name FROM engineers WHERE id=?',(eid,)).fetchone()[0]
            state=life.state_at(conn,eid)
            impact='Dated employment and training eligibility will recalculate reports. Original imports, fiscal periods, rounding and other KPI inputs remain stored. Station assignments apply by reporting month.'
            if data.get('action')=='role':
                details = json.loads(conn.execute("""SELECT details FROM staff_lifecycle_events
                    WHERE engineer_id=? AND action='role' ORDER BY id DESC LIMIT 1""",(eid,)).fetchone()[0])
                impact = f"{details['from_role']} → {details['to_role']} on {data['effective_date']}. "
                if details['enabled_ae_reporting']:
                    impact += 'Performance reporting will be enabled for active AE dates, including earlier service. '
                counts = conn.execute("""SELECT s.status,COUNT(*) FROM staff_service_segments s
                    JOIN engineers e ON e.id=s.engineer_id JOIN calibrations c ON LOWER(TRIM(c.cal_by))=LOWER(TRIM(e.username))
                    WHERE s.engineer_id=? AND printf('%04d-%02d-%02d',c.cal_year,c.cal_month,c.cal_day)
                    BETWEEN s.start_date AND s.end_date GROUP BY s.status""",(eid,))
                totals = dict(counts)
                impact += (f"All imported units within service dates, before reporting exclusions: {totals.get('active',0)} active AE, "
                           f"{totals.get('training',0)} training, {totals.get('support',0)} Admin. "
                           "Existing training dates, station assignments and dated reporting flags still apply.")
            conn.rollback()
            return jsonify(engineer_id=eid,name=person,status=LABELS[state],quality_reviews=reviews,
                           impact=impact)
        except (ValueError,TypeError,KeyError,OverflowError) as exc:
            conn.rollback()
            return jsonify(error=str(exc)),400
        except __import__('sqlite3').IntegrityError:
            conn.rollback()
            return jsonify(error='The change conflicts with an existing staff or timeline record.'),400
        finally:
            conn.close()
