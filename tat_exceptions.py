"""Shared station TAT policy; imported MOS and other KPI inputs stay intact."""
import json
import re
import pandas as pd
from tat_adjustments import apply_unit_adjustments

STATION = 'MXG/VXG/XSG'
DEFAULT_MODELS = ['SMA100A', 'SMBV100A', 'SMIQ03B', 'SMU200A']


def init_rules(conn):
    conn.execute('''CREATE TABLE IF NOT EXISTS station_tat_rules (
        station_id INTEGER PRIMARY KEY REFERENCES stations(id),
        enabled INTEGER NOT NULL CHECK(enabled IN (0,1)),
        models TEXT NOT NULL)''')
    conn.execute('''INSERT OR IGNORE INTO station_tat_rules(station_id,enabled,models)
        SELECT id,1,? FROM stations WHERE UPPER(TRIM(name))=?''',
        (json.dumps(DEFAULT_MODELS), STATION))


def get_rule(conn):
    row = conn.execute('''SELECT r.station_id,r.enabled,r.models,s.name
        FROM station_tat_rules r JOIN stations s ON s.id=r.station_id
        ORDER BY r.station_id LIMIT 1''').fetchone()
    if row is None:
        return None
    return dict(station_id=row[0], enabled=bool(row[1]), models=json.loads(row[2]), name=row[3])


def save_rule(conn, enabled, text):
    models = sorted(set(x.strip().upper() for x in re.split(r'[\s,;]+', text) if x.strip()))
    if any(not re.fullmatch(r'[A-Z0-9][A-Z0-9._-]{0,79}', x) for x in models):
        raise ValueError('Enter exact model IDs without wildcards, one per line.')
    if enabled and not models:
        raise ValueError('Add at least one model before enabling the rule.')
    rule = get_rule(conn)
    if rule is None:
        raise ValueError('The MXG/VXG/XSG station is unavailable.')
    conn.execute('UPDATE station_tat_rules SET enabled=?,models=? WHERE station_id=?',
                 (int(enabled), json.dumps(models), rule['station_id']))


def visible_rule(conn, mode, target):
    rule = get_rule(conn)
    if rule is None:
        return None
    if mode == 'station':
        return rule if target == rule['name'] else None
    row = conn.execute('''SELECT 1 FROM engineers e WHERE e.id=? AND
        (e.station_id=? OR EXISTS(SELECT 1 FROM engineer_station_history h
         WHERE h.engineer_id=e.id AND h.station_id=?))''',
        (target, rule['station_id'], rule['station_id'])).fetchone()
    return rule if row else None


def with_tat_status(conn, frame, year=None, month=None):
    """Add effective TAT in a copy. Resolve each AE's station for each month."""
    result = frame.copy()
    result['tat_mos'] = result['mos']
    result['tat_exception'] = False
    result = apply_unit_adjustments(conn, result)
    rule = get_rule(conn)
    if result.empty or not rule or not rule['enabled']:
        return result
    user_col = next((c for c in ('cal_by_clean', 'cal_by', 'clean_by') if c in result), None)
    if user_col is None or 'model_id' not in result:
        return result
    engineers = {str(r[1]).strip().lower(): (r[0], r[2]) for r in conn.execute(
        'SELECT id,username,station_id FROM engineers') if r[1]}
    histories = {}
    for eid, sid, yr, mo in conn.execute('''SELECT engineer_id,station_id,effective_year,effective_month
            FROM engineer_station_history ORDER BY effective_year,effective_month,id'''):
        histories.setdefault(eid, []).append((int(yr)*100+int(mo), sid))
    models = set(rule['models'])
    cache = {}
    # Resolve station history only for models covered by the shared rule.
    candidates = result['model_id'].astype(str).str.strip().str.upper().isin(models)
    matching = result.loc[candidates]
    flags = []
    for user, cy, cm in zip(matching[user_col], matching.get('cal_year', [year]*len(matching)),
                            matching.get('cal_month', [month]*len(matching))):
        engineer = engineers.get(str(user).strip().lower())
        try:
            period = int(cy)*100 + int(cm)
        except (ValueError, TypeError, OverflowError):
            period = None
        if not engineer or period is None or period % 100 not in range(1, 13):
            flags.append(False)
            continue
        eid, fallback = engineer
        key = (eid, period)
        if key not in cache:
            sid = fallback
            for effective, historical_sid in histories.get(eid, []):
                if effective > period:
                    break
                sid = historical_sid
            cache[key] = sid == rule['station_id']
        flags.append(cache[key])
    if flags:
        result.loc[candidates, 'tat_exception'] = flags
    result.loc[result['tat_exception'], 'tat_mos'] = 1
    return result


def annotate_export(conn, frame, username=None):
    inputs = pd.DataFrame({
        'mos': (frame['TAT Status (MOS)'] == 'Met').astype(int),
        'model_id': frame['Model ID'], 'cal_year': frame['Year'], 'cal_month': frame['Month'],
        'cal_by': frame['Calibrated By'] if 'Calibrated By' in frame else username})
    if 'Calibration ID' in frame:
        inputs['id'] = frame['Calibration ID']
    effective = with_tat_status(conn, inputs)
    frame = frame.copy()
    frame['Effective TAT Status'] = effective['tat_mos'].map({1: 'Met', 0: 'Late'})
    frame['TAT Exception Applied'] = effective['tat_exception'].map({True: 'Yes', False: 'No'})
    frame['Unit TAT Adjustment Applied'] = effective['tat_adjustment_applied'].map({True: 'Yes', False: 'No'})
    frame['Unit TAT Adjustment Justification'] = effective['tat_adjustment_reason'].map(lambda value: "'"+value if value.startswith(('=', '+', '-', '@')) else value)
    frame['Unit TAT Adjustment Needs Review'] = effective['tat_adjustment_stale'].map({True: 'Yes', False: 'No'})
    from staff_lifecycle import annotate_activity
    return annotate_activity(conn, frame, username)
