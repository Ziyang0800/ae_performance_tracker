"""Owner activity history. Use the authoritative correction, staff and target records."""
import json
from contextlib import closing
from datetime import date
from access_control import malaysia_time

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
        prior = conn.execute("""SELECT value FROM pi_target_events WHERE entity_type=? AND entity_id=?
            AND effective_period<=? AND id<? ORDER BY effective_period DESC,id DESC LIMIT 1""",
            (kind,eid,r['effective_period'],r['id'])).fetchone()
        if prior is None:
            prior = conn.execute('SELECT value FROM pi_target_baselines WHERE entity_type=? AND entity_id=?',
                                 (kind,eid)).fetchone()
        before = ('Station default' if prior[0] is None else prior[0]) if prior else 'Not recorded'
        value = r['value'] if r['value'] is not None else 'Station default'
        add(r['created_at'], 'P.I. targets', r['actor'], entities.get(eid,'Former profile'),
            period[:4]+'-'+period[4:], f"{kind.title()} P.I. · {before} → {value} · {r['note']}",
            url_for('target_profile',kind=kind,eid=eid) if eid in entities else None)

    recorded = set()
    for r in conn.execute("""SELECT * FROM staff_lifecycle_events
            WHERE action IN ('transfer','rejoin','assignment_corrected','role') ORDER BY id DESC"""):
        info = json.loads(r['details'])
        sid, eid = info.get('station_id'), r['engineer_id']
        if r['action']=='role':
            subject, link = people.get(eid,'Former AE'), url_for('team',selected=eid)
            detail = f"Role change · {info['from_role']} → {info['to_role']}"
            add(r['created_at'], 'Transfers', info.get('actor'), subject, r['effective_date'],
                f"{detail} · {r['note']}", link)
            if r['voided_at']:
                add(r['voided_at'], 'Transfers', info.get('void_actor'), subject, r['effective_date'],
                    f"Voided · {detail} · {r['void_reason']}", link)
            continue
        if not sid:
            continue
        period = r['effective_date'][:7]
        if not r['voided_at'] and r['action']!='assignment_corrected':
            recorded.add((eid,sid,period))
        action = {'rejoin':'Rejoined', 'transfer':'Transferred', 'assignment_corrected':'Assignment removed'}[r['action']]
        prior = conn.execute("""SELECT station_id FROM engineer_station_history WHERE engineer_id=?
            AND effective_year*100+effective_month < ? ORDER BY effective_year DESC,effective_month DESC LIMIT 1""",
            (eid,int(period.replace('-','')))).fetchone()
        origin = (stations.get(prior[0],'Former station')+' → ') if prior and action=='Transferred' else ''
        detail = f"{action} · {origin}{stations.get(sid,'Former station')}"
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
        categories = ('Imports','Corrections','TAT','Transfers','P.I. targets','Closing')
        category = request.args.get('category','')
        query = request.args.get('q','').strip()[:100]
        with closing(get_db()) as conn:
            events = activity(conn)
        since, until = (request.args.get(k,'') for k in ('since','until'))
        try:
            first = date.fromisoformat(since) if since else date.min
            last = date.fromisoformat(until) if until else date.max
        except ValueError:
            abort(400, 'Choose valid activity dates.')
        if first > last:
            abort(400, 'Choose a start date on or before the end date.')
        if since or until:
            events = [r for r in events if r['at'] and first <= malaysia_time(r['at']).date() <= last]
        if category in categories:
            events = [r for r in events if r['kind'] == category]
        if query:
            events = [r for r in events if query.casefold() in ' '.join(
                r[k] or '' for k in ('actor','subject','detail','period','at')).casefold()]
        page = max(1, request.args.get('page',1,type=int))
        start = (page-1)*50
        return render_template('activity.html', rows=events[start:start+50], page=page,
                               since=since, until=until, category=category, categories=categories, query=query, total=len(events))
