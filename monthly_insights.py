"""Display-only dashboard checks. Use the selected month and the same assessed rows as the KPIs."""
import calendar
from collections import Counter
from datetime import date, timedelta

from reporting_policy import model_review_scope
from incentives import report
from tat_adjustments import adjustment_state, fingerprint


def comparison(context, station, monthly_context):
    day = date(context['rep_year'], context['rep_month'], 1) - timedelta(days=1)
    previous = day.strftime('%Y-%m')
    result = dict(period=previous, label=f'{calendar.month_abbr[day.month]} {day.year}', available=False)
    if context['empty'] or previous not in {p['val'] for p in context['available_periods']}:
        return result
    prior = monthly_context(previous, totals_only=True)
    if prior['selected_period'] != previous or prior['empty']:
        return result
    if station:
        metric = prior['station_metrics'].get(station)
        if not metric:
            return result
        output, pi = metric['units'], metric['pi']
    else:
        output, pi = prior['dept_total_units'], prior['dept_avg_pi']
    result.update(available=True, output=context['dept_total_units']-output,
                  pi=round(context['dept_avg_pi']-pi, 1))
    return result


def excluded_staff(conn, year, month, people):
    """Explain out-of-scope activity independently of the unknown-identity check."""
    rows = conn.execute("""SELECT e.id,e.username,r.role,s.status,COUNT(*) FROM main.calibrations c
        JOIN main.engineers e ON LOWER(TRIM(c.cal_by))=LOWER(TRIM(e.username))
        LEFT JOIN staff_roles r ON r.engineer_id=e.id
        LEFT JOIN staff_service_segments s ON s.engineer_id=e.id AND
            printf('%04d-%02d-%02d',c.cal_year,c.cal_month,c.cal_day) BETWEEN s.start_date AND s.end_date
        WHERE c.cal_year=? AND c.cal_month=? AND NOT EXISTS
            (SELECT 1 FROM ignored_technicians i WHERE LOWER(TRIM(i.username))=LOWER(TRIM(e.username)))
        GROUP BY e.id,s.status ORDER BY e.username""", (year,month))
    dated = {row[0] for row in conn.execute("SELECT engineer_id FROM staff_lifecycle_events WHERE action='role' AND voided_at IS NULL")}
    result = []
    for eid,user,role,status,count in rows:
        if status=='support':
            reason = 'Admin service'
        elif status=='training':
            reason = 'Under training'
        elif eid in people and status=='active':
            continue
        elif eid not in dated and role=='Admin' and eid not in people:
            reason = 'Admin profile · no dated role change'
        elif eid not in people or eid in dated:
            reason = 'Outside assessment period or reporting scope'
        else:
            continue
        result.append(dict(engineer_id=eid,username=user,reason=reason,units=count))
    return result


def readiness(conn, context, station, resolve_station, working_day, canonical_group, groups):
    year, month = context['rep_year'], context['rep_month']
    summary = context['summary']
    people = {row['engineer_id']:row for row in summary}
    relevant = model_review_scope(conn)
    assessed = {eid for eid, row in people.items() if relevant(row['username'].strip().lower(), year, month)}
    usernames = {people[eid]['username'].strip().lower() for eid in assessed}
    mapped = {str(model).strip().upper() for model, group in conn.execute('SELECT model_id,group_name FROM model_groups')
              if model and canonical_group(group) in groups}
    missing_models = Counter()
    records = conn.execute("""SELECT LOWER(TRIM(cal_by)),UPPER(TRIM(model_id)),cal_day FROM calibrations
        WHERE cal_year=? AND cal_month=?
        UNION ALL SELECT LOWER(TRIM(cal_by)),UPPER(TRIM(model_id)),substr(reject_date,9,2) FROM rejection_logs
        WHERE reject_year=? AND reject_month=?""", (year,month,year,month))
    for user, model, day in records:
        if user in usernames and model not in mapped and relevant(user,year,month,day):
            missing_models[model or '(blank Model ID)'] += 1
    # Reuse the incentives policy, including MECH LAB and no-attendance exceptions.
    awards = report(conn, year, month, summary, resolve_station, working_day)
    pending = [r for r in awards if r['pending'] and r['engineer_id'] in assessed and (not station or r['station']==station)]
    stale = set()
    latest, sources = adjustment_state(conn)
    for eid, cid in conn.execute('''SELECT b.engineer_id,u.calibration_id FROM tat_adjustment_units u
            JOIN tat_adjustment_batches b ON b.id=u.batch_id WHERE b.period=?''', (context['selected_period'],)):
        change = latest.get(cid)
        if eid in assessed and change and change['new_mos'] is not None:
            if cid not in sources or fingerprint(sources[cid]) != change['source_hash']:
                stale.add(eid)
    imported = conn.execute("""SELECT EXISTS(SELECT 1 FROM main.calibrations WHERE cal_year=?1 AND cal_month=?2)
        OR EXISTS(SELECT 1 FROM main.attendance WHERE year=?1 AND month=?2)
        OR EXISTS(SELECT 1 FROM main.rejection_logs WHERE reject_year=?1 AND reject_month=?2)
        OR EXISTS(SELECT 1 FROM main.quality_logs WHERE year=?1 AND month=?2)""", (year,month)).fetchone()[0]
    return dict(models=missing_models.most_common(), pending=pending, awards=awards,
                awaiting_import=not imported, excluded=excluded_staff(conn,year,month,people) if imported and not station else [],
                stale=[person for eid,person in people.items() if eid in stale])
