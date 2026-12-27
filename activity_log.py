"""Owner activity history. Use the authoritative correction, staff and target records."""
import json
from contextlib import closing

from flask import abort, g, render_template, request, url_for


def init_activity(conn):
    conn.execute('''CREATE TABLE IF NOT EXISTS workspace_events (
        id INTEGER PRIMARY KEY AUTOINCREMENT, kind TEXT NOT NULL, actor TEXT NOT NULL,
        subject TEXT NOT NULL, period TEXT NOT NULL, detail TEXT NOT NULL,
        created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP)''')


def log_event(conn, kind, subject, period, detail):
    conn.execute('''INSERT INTO workspace_events (kind, actor, subject, period, detail)
        VALUES (?,?,?,?,?)''', (kind, g.access_user['username'], subject, period, detail))


def activity(conn):
    people = dict(conn.execute('SELECT id,formal_name FROM engineers'))
    stations = dict(conn.execute('SELECT id,name FROM stations'))
    events = []

    def add(at, kind, actor, subject, period, detail, link=None):
        events.append(dict(at=at, kind=kind, actor=actor or 'Not recorded', subject=subject,
                           period=period, detail=detail, link=link))

    for row in conn.execute('SELECT * FROM workspace_events ORDER BY id DESC'):
        add(row['created_at'], row['kind'], row['actor'], row['subject'], row['period'], row['detail'])

    for r in conn.execute('SELECT * FROM report_corrections ORDER BY id DESC'):
        eid = r['engineer_id']
        period = f"{r['year']}-{r['month']:02d}"
        when = period + (f"-{r['day']:02d}" if r['day'] else '')
        previous = r['previous_count'] if r['previous_count'] is not None else 'Pending'
        add(r['created_at'], 'Corrections', r['actor'], people.get(eid,'Former AE'), when,
            f"{r['kind']} · {previous} → {r['new_count']} · {r['reason']}",
            url_for('correction_history', eid=eid, period=period))

    for r in conn.execute('SELECT * FROM tat_adjustment_batches ORDER BY id DESC'):
        eid = r['engineer_id']
        before, after = [f'{v}%' if v is not None else 'N/A' for v in (r['before_tat'],r['after_tat'])]
        add(r['created_at'], 'TAT', r['actor'], people.get(eid,'Former AE'), r['period'],
            f"{before} → {after} · {r['justification']}",
            url_for('tat_adjustment_history', eid=eid, period=r['period']) if eid in people else None)

    for r in conn.execute('SELECT * FROM pi_target_events ORDER BY id DESC'):
        eid, kind = r['entity_id'], r['entity_type']
        entities = stations if kind == 'station' else people
        period = str(r['effective_period'])
        value = r['value'] if r['value'] is not None else 'Station default'
        add(r['created_at'], 'P.I. targets', r['actor'], entities.get(eid,'Former profile'),
            period[:4]+'-'+period[4:], f"{kind.title()} P.I. · {value} · {r['note']}",
            url_for('target_profile',kind=kind,eid=eid) if eid in entities else None)

    recorded = set()
    for r in conn.execute("""SELECT * FROM staff_lifecycle_events
            WHERE action IN ('transfer','rejoin','assignment_corrected') ORDER BY id DESC"""):
        info = json.loads(r['details'])
        sid, eid = info.get('station_id'), r['engineer_id']
        if not sid:
            continue
        period = r['effective_date'][:7]
        if not r['voided_at'] and r['action']!='assignment_corrected':
            recorded.add((eid,sid,period))
        action = {'rejoin':'Rejoined', 'transfer':'Transferred', 'assignment_corrected':'Assignment removed'}[r['action']]
        detail = f"{action} · {stations.get(sid,'Former station')}"
        subject = people.get(eid,'Former AE')
        link = url_for('team',selected=eid)
        add(r['created_at'], 'Transfers', info.get('actor'), subject, period,
            detail + (' · '+r['note'] if r['note'] else ''), link)
        if r['voided_at']:
            add(r['voided_at'], 'Transfers', info.get('void_actor'), subject, period,
                f"Voided · {detail} · {r['void_reason']}", link)

    for eid,sid,y,m in conn.execute('''SELECT engineer_id,station_id,effective_year,effective_month
            FROM engineer_station_history ORDER BY effective_year DESC,effective_month DESC'''):
        period = f'{y:04d}-{m:02d}'
        if (eid,sid,period) not in recorded:
            add(None, 'Transfers', None, people.get(eid,'Former AE'), period,
                'Original assignment · '+stations.get(sid,'Former station'), url_for('team',selected=eid))
    return sorted(events, key=lambda r:r['at'] or '', reverse=True)


def register(app, get_db):
    @app.get('/activity')
    def activity_history():
        if g.access_user['role'] != 'owner':
            abort(403)
        categories = ('Imports','Corrections','TAT','Transfers','P.I. targets')
        category = request.args.get('category','')
        query = request.args.get('q','').strip()[:100]
        with closing(get_db()) as conn:
            events = activity(conn)
        if category in categories:
            events = [r for r in events if r['kind'] == category]
        if query:
            events = [r for r in events if query.casefold() in ' '.join(
                r[k] or '' for k in ('actor','subject','detail','period','at')).casefold()]
        page = max(1, request.args.get('page',1,type=int))
        start = (page-1)*50
        return render_template('activity.html', rows=events[start:start+50], page=page,
                               category=category, categories=categories, query=query, total=len(events))
