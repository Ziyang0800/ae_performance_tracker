"""Read-only staff views. Imported activity and assessed reporting stay separate."""
import calendar
import json
from datetime import date, timedelta
import staff_lifecycle as life


def valid_date(value):
    try:
        return date.fromisoformat(str(value)).isoformat()
    except (ValueError, TypeError):
        return None


def original_segments(person):
    start = valid_date(person['joined_date'])
    active = valid_date(person['activation_date'])
    end = valid_date(person['resigned_date']) or '9999-12-31'
    if not start:
        # An activation date establishes a known active interval, not a joining date.
        return [dict(start_date=active, end_date=end, status='active')] if active and active <= end else []
    if start > end:
        return []
    if active and active <= start:
        return [dict(start_date=start, end_date=end, status='active')]
    segments = [dict(start_date=start, end_date=min(end, (date.fromisoformat(active)-timedelta(days=1)).isoformat()) if active else end, status='training')]
    if active and active <= end:
        segments.append(dict(start_date=active, end_date=end, status='active'))
    return segments


def service_segments(conn, person):
    if life.managed(conn, person['id']):
        return [dict(row) for row in conn.execute(
            'SELECT start_date,end_date,status FROM staff_service_segments WHERE engineer_id=? ORDER BY start_date',
            (person['id'],))]
    return original_segments(person)


def employment_timeline(conn, people, today=None):
    today = str(today or date.today())
    stations = {row['id']: row['name'] for row in conn.execute('SELECT id,name FROM stations')}
    staff, dates = [], [today]
    for person in people:
        events = []
        for event in person['events']:
            if event.get('voided_at') or event['action'] == 'assignment_corrected':
                continue
            details = json.loads(event['details'] or '{}')
            note = event['note']
            if event['action']=='role':
                note = f"{details['from_role']} → {details['to_role']} · {note}"
            events.append(dict(action=event['action'], date=event['effective_date'], order=event['id'], note=note,
                               to_role=details.get('to_role'),
                               station=stations.get(details.get('station_id'), ''),
                               precision='month' if event['action'] in ('transfer', 'legacy_transfer') else 'day'))
        if not person['managed']:
            for action, field in [('join', 'joined_date'), ('activate', 'activation_date'), ('depart', 'resigned_date')]:
                if valid_date(person[field]):
                    events.append(dict(action=action, date=person[field], note='Original profile date', station='', precision='day'))
        events.sort(key=lambda event: (event['date'],event.get('order',0)))
        segments = service_segments(conn, person)
        has_roles = any(e['action']=='role' for e in events)
        for segment in segments:
            if not has_roles and person['role'] == 'Admin' and (segment['status'] == 'active' or not person['managed']):
                segment['status'] = 'support'
        dates += [event['date'] for event in events if event['date'] <= today]
        dates += [segment['start_date'] for segment in segments if segment['start_date'] <= today]
        baseline = any('baseline' in event.get('note', '').lower() for event in events)
        staff.append(dict(id=person['id'], name=person['formal_name'], username=person['username'],
                          role=person['role'], state=person['state'], station_id=person['current_station_id'],
                          station=person['current_station'], events=events, segments=segments,
                          history_incomplete=not person['managed'] or baseline or not any(e['action']=='join' for e in events)))
    return dict(today=today, start=min(dates), staff=staff)


def dashboard_training(conn, year, month, resolve_station):
    """Raw activity only on confirmed training dates; never used in KPI aggregates."""
    first = f'{year:04d}-{month:02d}-01'
    last = f'{year:04d}-{month:02d}-{calendar.monthrange(year, month)[1]:02d}'
    rows = []
    managed = {eid:[] for eid, in conn.execute('SELECT engineer_id FROM staff_lifecycle_profiles')}
    for row in conn.execute('SELECT * FROM staff_service_segments ORDER BY start_date'):
        managed[row['engineer_id']].append(dict(row))
    for person in conn.execute('''SELECT e.*,r.role FROM main.engineers e LEFT JOIN staff_roles r
            ON r.engineer_id=e.id ORDER BY e.formal_name'''):
        original = person['id'] not in managed
        segments = original_segments(person) if original else managed[person['id']]
        ranges = [segment for segment in segments
                  if segment['status'] == 'training' and segment['start_date'] <= last and segment['end_date'] >= first]
        admin = person['role']=='Admin' if person['role'] else not person['track_performance']
        unknown_dates = (original and not valid_date(person['joined_date'])
                         and (year,month)==(date.today().year,date.today().month) and not admin
                         and life.state_at(conn,person['id'])=='training')
        if not ranges and not unknown_dates:
            continue
        if admin and original:
            continue
        sid, station, _, _, _ = resolve_station(conn, person['id'], person['station_id'], year, month)
        intervals = [(max(first, segment['start_date']), min(last, segment['end_date'])) for segment in ranges]
        def during_training(day):
            try:
                when = date(year, month, int(day)).isoformat()
            except (ValueError, TypeError):
                return False
            return any(start <= when <= end for start, end in intervals)
        units = sum(during_training(row[0]) for row in conn.execute(
            'SELECT cal_day FROM main.calibrations WHERE LOWER(TRIM(cal_by))=LOWER(TRIM(?)) AND cal_year=? AND cal_month=?',
            (person['username'], year, month)))
        name_key = ' '.join(person['formal_name'].lower().split())
        hours = sum(float(row['capped_hours'] or 0) for row in conn.execute(
            'SELECT formal_name,day,capped_hours FROM main.attendance WHERE year=? AND month=?', (year, month))
                    if ' '.join(str(row['formal_name'] or '').lower().split()) == name_key and during_training(row['day']))
        joins = [row[0] for row in conn.execute("SELECT effective_date FROM staff_lifecycle_events WHERE engineer_id=? AND action IN ('join','rejoin') AND voided_at IS NULL ORDER BY effective_date", (person['id'],))]
        first_join = joins[0] if joins else valid_date(person['joined_date'])
        rows.append(dict(id=person['id'], name=person['formal_name'], station=station, station_id=sid,
                         units=None if unknown_dates else units, hours=None if unknown_dates else round(hours, 1), intervals=intervals, unknown_dates=unknown_dates,
                         new_hire=bool(first_join and first <= first_join <= last),
                         active_from=[segment['start_date'] for segment in segments
                                      if segment['status']=='active' and first <= segment['start_date'] <= last]))
    return rows
