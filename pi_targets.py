"""Month-effective P.I. targets. Baselines preserve existing historical results."""
import hashlib
import json
import math
import re
from datetime import date
from contextlib import closing
from flask import abort, g, redirect, render_template, request, url_for


def init_targets(conn):
    conn.executescript('''
    CREATE TABLE IF NOT EXISTS pi_target_baselines (
        entity_type TEXT NOT NULL, entity_id INTEGER NOT NULL, value REAL,
        recorded_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
        PRIMARY KEY(entity_type,entity_id));
    CREATE TABLE IF NOT EXISTS pi_target_events (
        id INTEGER PRIMARY KEY AUTOINCREMENT, entity_type TEXT NOT NULL,
        entity_id INTEGER NOT NULL, effective_period INTEGER NOT NULL,
        value REAL, note TEXT NOT NULL, actor TEXT NOT NULL,
        created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP);
    CREATE INDEX IF NOT EXISTS idx_pi_target_period ON pi_target_events(entity_type,entity_id,effective_period,id);
    ''')


def value_at(conn, kind, eid, year, month, fallback):
    # Also supports export callers using older, unmigrated standalone databases.
    if not conn.execute("SELECT 1 FROM sqlite_master WHERE name='pi_target_events'").fetchone():
        return fallback
    row = conn.execute('SELECT value FROM pi_target_events WHERE entity_type=? AND entity_id=? AND effective_period<=? ORDER BY effective_period DESC,id DESC LIMIT 1', (kind,eid,year*100+month)).fetchone()
    if row is not None:
        return row[0]
    row = conn.execute('SELECT value FROM pi_target_baselines WHERE entity_type=? AND entity_id=?',(kind,eid)).fetchone()
    return row[0] if row is not None else fallback


def station_target(conn, eid, year, month, fallback=3.0):
    return value_at(conn,'station',eid,year,month,fallback)


def individual_target(conn, eid, year, month, station_value, fallback=None):
    value = value_at(conn,'engineer',eid,year,month,fallback)
    return station_value if value is None else value


def entity(conn, kind, eid):
    if kind not in ('station','engineer'):
        raise ValueError('Choose a station or staff target.')
    table, name, column = ('stations','name','target_pi') if kind=='station' else ('engineers','formal_name','custom_target_pi')
    row = conn.execute(f'SELECT id,{name} AS name,{column} AS value FROM {table} WHERE id=?',(eid,)).fetchone()
    if row is None:
        raise ValueError('Target profile not found.')
    return dict(row)


def events(conn, kind, eid):
    rows=[dict(r) for r in conn.execute('SELECT * FROM pi_target_events WHERE entity_type=? AND entity_id=? ORDER BY effective_period,id',(kind,eid))]
    baseline=conn.execute('SELECT value FROM pi_target_baselines WHERE entity_type=? AND entity_id=?',(kind,eid)).fetchone()
    previous=baseline[0] if baseline else entity(conn,kind,eid)['value']
    for row in rows:
        row['previous']=previous
        previous=row['value']
    return list(reversed(rows))


def version(conn, kind, eid):
    data=[entity(conn,kind,eid),events(conn,kind,eid)]
    return hashlib.sha256(json.dumps(data,sort_keys=True).encode()).hexdigest()


def record_change(conn, kind, eid, period, value, note, actor, expected_version):
    original=entity(conn,kind,eid)
    if expected_version != version(conn,kind,eid):
        raise ValueError('This target changed in another tab. Refresh before saving.')
    if not re.fullmatch(r'\d{4}-\d{2}',str(period)):
        raise ValueError('Choose an effective reporting month.')
    when=date.fromisoformat(period+'-01')
    if value is None or str(value).strip()=='':
        if kind=='station':
            raise ValueError('A station target is required.')
        value=None
    else:
        value=float(value)
        if not math.isfinite(value) or value<=0 or value>10000:
            raise ValueError('Target must be greater than zero and no more than 10,000.')
    note=str(note).strip()
    if not note or len(note)>2000:
        raise ValueError('Enter a reason of 1–2,000 characters.')
    conn.execute('INSERT OR IGNORE INTO pi_target_baselines(entity_type,entity_id,value) VALUES (?,?,?)',(kind,eid,original['value']))
    conn.execute('INSERT INTO pi_target_events(entity_type,entity_id,effective_period,value,note,actor) VALUES (?,?,?,?,?,?)',(kind,eid,when.year*100+when.month,value,note,actor))
    return value


def register(app, get_db):
    @app.route('/team/targets/<kind>/<int:eid>',methods=['GET','POST'])
    def target_profile(kind,eid):
        with closing(get_db()) as conn:
            try:
                person=entity(conn,kind,eid)
            except ValueError:
                abort(404)
            error=None
            preview=None
            if request.method=='POST':
                try:
                    conn.execute('BEGIN IMMEDIATE')
                    period=request.form.get('period','')
                    proposed=record_change(conn,kind,eid,period,request.form.get('value'),request.form.get('note',''),g.access_user['username'],request.form.get('version'))
                    if request.form.get('action')=='confirm':
                        conn.commit()
                        return redirect(url_for('target_profile',kind=kind,eid=eid))
                    preview=dict(period=period,value=proposed,note=request.form['note'])
                    conn.rollback()
                except (ValueError,OverflowError) as exc:
                    conn.rollback()
                    error=str(exc)
            today=date.today()
            current=value_at(conn,kind,eid,today.year,today.month,person['value'])
            baseline=conn.execute('SELECT * FROM pi_target_baselines WHERE entity_type=? AND entity_id=?',(kind,eid)).fetchone()
            assigned=[]
            if kind=='station':
                from staff_lifecycle import state_at
                for r in conn.execute("""SELECT e.id,e.formal_name,e.custom_target_pi FROM engineers e
                    WHERE COALESCE((SELECT station_id FROM engineer_station_history h WHERE h.engineer_id=e.id
                    AND h.effective_year*100+h.effective_month<=? ORDER BY effective_year DESC,effective_month DESC LIMIT 1),
                    e.station_id)=? ORDER BY e.formal_name""",(today.year*100+today.month,eid)):
                    status=state_at(conn,r['id'],today.isoformat())
                    if status in ('active','training'):
                        assigned.append(dict(id=r['id'],name=r['formal_name'],status=status,
                            override=value_at(conn,'engineer',r['id'],today.year,today.month,r['custom_target_pi'])))
            return render_template('target_profile.html',assigned=assigned,person=person,kind=kind,current=current,baseline=dict(baseline) if baseline else None,events=events(conn,kind,eid),version=version(conn,kind,eid),preview=preview,error=error,current_period=today.strftime('%Y-%m'),today_period=today.year*100+today.month)
