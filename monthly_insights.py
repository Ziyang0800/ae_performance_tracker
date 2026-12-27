"""Display-only dashboard checks. Use the selected month and the same assessed rows as the KPIs."""
import calendar
from collections import Counter
from datetime import date, timedelta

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


def readiness(conn, context, station, resolve_station, working_day, canonical_group, groups):
    year, month = context['rep_year'], context['rep_month']
    summary = context['summary']
    people = {row['engineer_id']:row for row in summary}
    usernames = {row['username'].strip().lower() for row in summary}
    mapped = {str(model).strip().upper() for model, group in conn.execute('SELECT model_id,group_name FROM model_groups')
              if model and canonical_group(group) in groups}
    missing_models = Counter()
    records = conn.execute('''SELECT LOWER(TRIM(cal_by)),UPPER(TRIM(model_id)),COUNT(*) FROM calibrations
        WHERE cal_year=? AND cal_month=? GROUP BY 1,2
        UNION ALL SELECT LOWER(TRIM(cal_by)),UPPER(TRIM(model_id)),COUNT(*) FROM rejection_logs
        WHERE reject_year=? AND reject_month=? GROUP BY 1,2''', (year,month,year,month))
    for user, model, count in records:
        if user in usernames and model not in mapped:
            missing_models[model or '(blank Model ID)'] += count
    # Reuse the incentives policy, including MECH LAB and no-attendance exceptions.
    awards = report(conn, year, month, summary, resolve_station, working_day)
    pending = [r for r in awards if r['pending'] and (not station or r['station']==station)]
    stale = set()
    latest, sources = adjustment_state(conn)
    for eid, cid in conn.execute('''SELECT b.engineer_id,u.calibration_id FROM tat_adjustment_units u
            JOIN tat_adjustment_batches b ON b.id=u.batch_id WHERE b.period=?''', (context['selected_period'],)):
        change = latest.get(cid)
        if eid in people and change and change['new_mos'] is not None:
            if cid not in sources or fingerprint(sources[cid]) != change['source_hash']:
                stale.add(eid)
    return dict(models=missing_models.most_common(), pending=pending,
                stale=[person for eid,person in people.items() if eid in stale])
