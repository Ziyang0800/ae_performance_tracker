"""One expiring, session-bound import preview per sign-in."""
import gzip
import hashlib
import tempfile
import io
import json
import logging
from pathlib import Path
import re
import time

from flask import session


def selected_sources(manifest, form, current_month):
    available = {kind: set(info['periods']) for kind, info in manifest['metadata'].items()}
    months = set().union(*available.values())
    silent = form.get('silent_history') == 'yes'
    selected = set(form.getlist('import_month'))
    if not selected and 'choose_months' not in form and not silent:
        selected = months  # Earlier previews imported the entire batch.
    if not selected or not selected <= months:
        raise ValueError('Select at least one month from this preview.')
    if silent and max(selected) >= current_month:
        raise ValueError('Silent updates are available only for past months.')
    if silent or selected != months:
        if form.getlist('mute_username') or any(
                form.get(f'group_for_{model}') for model in manifest['models']):
            raise ValueError('Global technician and model changes require a normal full import.')
    return {kind: dates & selected for kind, dates in available.items() if dates & selected}, silent


def backup_sources(conn, selected):
    """Keep credentials and sessions out of the private source backup."""
    database = conn.execute('PRAGMA database_list').fetchone()[2]
    folder = Path(database).resolve().parent / 'instance' / 'import-backups'
    folder.mkdir(mode=0o700, parents=True, exist_ok=True)
    sources = {'cal': [('calibrations', 'cal_')], 'att': [('attendance', '')],
               'rej': [('rejection_logs', 'reject_'), ('quality_logs', ''),
                       ('quality_overrides', ''), ('staff_quality_reviews', '')]}
    with tempfile.NamedTemporaryFile(dir=folder, prefix='history-', suffix='.jsonl.gz',
                                     delete=False) as output:
        with gzip.open(output, 'wt', encoding='utf8') as archive:
            for kind, periods in selected.items():
                for period in sorted(periods):
                    for table, prefix in sources[kind]:
                        rows = conn.execute(f'SELECT * FROM main.{table} WHERE {prefix}year=? AND {prefix}month=?',
                                            tuple(map(int, period.split('-'))))
                        archive.write(json.dumps(dict(source=table, period=period)) + '\n')
                        for row in rows:
                            archive.write(json.dumps(dict(row)) + '\n')
            for period in sorted(set().union(*selected.values())):
                row = conn.execute('SELECT * FROM month_closing WHERE period=?', (period,)).fetchone()
                archive.write(json.dumps(dict(source='month_closing', period=period)) + '\n')
                if row:
                    archive.write(json.dumps(dict(row)) + '\n')
    return Path(output.name).name


def init_previews(conn):
    conn.execute("""CREATE TABLE IF NOT EXISTS import_receipts (
        kind TEXT NOT NULL, file_hash TEXT NOT NULL, recorded_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
        PRIMARY KEY(kind,file_hash))""")
    conn.execute('''CREATE TABLE IF NOT EXISTS import_previews (
        token TEXT PRIMARY KEY, owner TEXT UNIQUE NOT NULL,
        expires INTEGER NOT NULL, manifest TEXT NOT NULL)''')


def owner_key():
    return hashlib.sha256(session['access_sid'].encode()).hexdigest()


def path(folder, token, kind):
    if not re.fullmatch('[0-9a-f]{32}', token) or kind not in ('cal', 'att', 'rej'):
        raise ValueError('Invalid import preview.')
    return Path(folder) / f'preview-{token}-{kind}.xlsx'


def cleanup(folder, token):
    for kind in ('cal', 'att', 'rej'):
        try:
            path(folder, token, kind).unlink(missing_ok=True)
        except OSError:
            logging.exception('Could not remove a temporary import file')


def period_counts(dates):
    return {str(period): int(count) for period,count in dates.dt.strftime('%Y-%m').value_counts().items()}


def impact(conn, folder, token, counts):
    """Inspect source counts before applying exclusions and reporting policy."""
    source = {'att': ('Attendance','attendance','year','month'),
              'cal': ('Calibrations','calibrations','cal_year','cal_month'),
              'rej': ('Rejections','rejection_logs','reject_year','reject_month')}
    rows = []
    for kind, periods in counts.items():
        label, table, year_col, month_col = source[kind]
        digest = hashlib.sha256(path(folder,token,kind).read_bytes()).hexdigest()
        prior = conn.execute("SELECT recorded_at FROM import_receipts WHERE kind=? AND file_hash=?",
                             (kind,digest)).fetchone()
        for period,incoming in sorted(periods.items()):
            key = tuple(map(int,period.split('-')))
            existing = conn.execute(f"SELECT COUNT(*) FROM {table} WHERE {year_col}=? AND {month_col}=?",key).fetchone()[0]
            warnings = []
            if kind=='cal':
                changes = conn.execute("""SELECT DISTINCT correction_id FROM output_exclusions x
                    JOIN calibrations c ON x.calibration_id=c.id WHERE c.cal_year=? AND c.cal_month=?""",key)
                warnings.extend(f"Output correction #{r[0]}" for r in changes)
                batches = conn.execute("""SELECT DISTINCT u.batch_id FROM tat_adjustment_units u
                    JOIN calibrations c ON c.id=u.calibration_id WHERE c.cal_year=? AND c.cal_month=?
                    AND u.new_mos IS NOT NULL AND u.id IN
                    (SELECT MAX(id) FROM tat_adjustment_units GROUP BY calibration_id)""",key)
                warnings.extend(f"TAT batch #{r[0]} needs revalidation" for r in batches)
            elif kind=='rej':
                warnings.extend(f"Quality correction #{r[0]}" for r in conn.execute(
                    "SELECT correction_id FROM quality_overrides WHERE year=? AND month=?",key))
                warnings.extend(f"Assessed mistakes · {r[0]}" for r in conn.execute(
                    """SELECT e.formal_name FROM staff_quality_reviews q JOIN engineers e ON q.engineer_id=e.id
                    WHERE q.year=? AND q.month=?""",key))
            else:
                warnings.extend(f"{name} · {day} (recorded edit)" for name,day in conn.execute(
                    """SELECT DISTINCT subject,period FROM workspace_events WHERE kind='Corrections'
                    AND period LIKE ?""",(period+'-%',)))
            rows.append(dict(label=label,period=period,incoming=incoming,existing=existing,
                             warnings=warnings,prior=prior[0] if prior else None))
    return rows


def remember(conn, folder, token, kinds, models, metadata):
    files = {kind: hashlib.sha256(path(folder, token, kind).read_bytes()).hexdigest() for kind in kinds}
    now = int(time.time())
    owner = owner_key()
    with conn:
        conn.execute('BEGIN IMMEDIATE')
        old = conn.execute('SELECT token FROM import_previews WHERE expires<=? OR owner=?', (now, owner)).fetchall()
        conn.executemany('DELETE FROM import_previews WHERE token=?', old)
        conn.execute('INSERT INTO import_previews VALUES (?,?,?,?)',
                     (token, owner, now + 3600, json.dumps(dict(files=files, models=models, metadata=metadata))))
    for row in old:
        cleanup(folder, row[0])


def claim(conn, token):
    # A write lock also serialises two simultaneous confirmations.
    conn.execute('BEGIN IMMEDIATE')
    row = conn.execute('SELECT manifest FROM import_previews WHERE token=? AND owner=? AND expires>?',
                       (token, owner_key(), int(time.time()))).fetchone()
    if not row:
        raise ValueError('This preview expired or was replaced. Inspect the files again.')
    conn.execute('DELETE FROM import_previews WHERE token=?', (token,))
    return json.loads(row[0])


def verified_files(folder, token, manifest):
    streams = {}
    for kind, digest in manifest['files'].items():
        source = path(folder, token, kind)
        if not source.is_file():
            raise ValueError('A preview file is missing. Inspect the files again.')
        data = source.read_bytes()
        if hashlib.sha256(data).hexdigest() != digest:
            raise ValueError('A preview file changed. Inspect the files again.')
        streams[kind] = io.BytesIO(data)
    return streams
