"""Compare two trusted checkouts using isolated copies of one SQLite backup.

Run from the project root with: python tests/check_kpi_parity.py OLD_COMMIT BACKUP.db
Only the names of changed reporting periods are printed.
"""
from contextlib import closing
import hashlib
from io import BytesIO
import json
from pathlib import Path
import secrets
import shutil
import sqlite3
import subprocess
import sys
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import os


def calculate():
    import app
    import incentives

    results = {}

    def record(label, data):
        payload = json.dumps(data, default=str, sort_keys=True, separators=(',', ':'))
        results[label] = hashlib.sha256(payload.encode()).hexdigest()

    with closing(app.get_reporting_db()) as conn:
        periods = conn.execute("""SELECT cal_year,cal_month FROM main.calibrations
            WHERE cal_year IS NOT NULL AND cal_month IS NOT NULL
            UNION SELECT year,month FROM main.attendance WHERE year IS NOT NULL AND month IS NOT NULL
            ORDER BY 1,2""").fetchall()
        if not periods:
            raise ValueError('No imported reporting months in the backup.')
        timeline = []
        quarters = set()
        for y,m in periods:
            period = f'{y:04d}-{m:02d}'
            ctx = app.monthly_dashboard_context(period, daily=False)
            record(period, [ctx[k] for k in ('summary','station_metrics','dept_total_units','dept_avg_pi','training_staff')])
            record(period+' incentives', incentives.report(conn,y,m,ctx['summary'],
                   app.resolve_engineer_station,app.is_working_day_status))
            quarters.add(app.get_keysight_fiscal_info(y,m)[2])
            timeline.append(dict(cal_year=y,month_num=m,label=period))
        for quarter in sorted(quarters):
            record(quarter,app.calculate_quarterly_engine(conn,quarter)[:2])
        record('Monthly trends',app._trend_data(conn,timeline))
    Path('results.json').write_text(json.dumps(results))


def compare(base, backup):
    with TemporaryDirectory() as tmp:
        root = Path(tmp)
        with closing(sqlite3.connect(backup.resolve().as_uri()+'?mode=ro',uri=True)) as src, \
                closing(sqlite3.connect(root/'source.db')) as copy:
            src.backup(copy)
        for label in ('before','after'):
            folder = root/label
            folder.mkdir()
            if label=='before':
                archive = subprocess.check_output(['git','archive','--format=zip',base,'--','*.py'])
                with ZipFile(BytesIO(archive)) as files:
                    for name in files.namelist():
                        if Path(name).name==name and name.endswith('.py'):
                            (folder/name).write_bytes(files.read(name))
            else:
                for file in Path.cwd().glob('*.py'):
                    shutil.copyfile(file,folder/file.name)
            shutil.copyfile(root/'source.db',folder/'performance_tracker.db')
            shutil.copyfile(__file__,folder/'compare.py')
            subprocess.run([sys.executable,'-B','compare.py','--copy'],cwd=folder,check=True,
                           env=dict(os.environ,FLASK_SECRET_KEY=secrets.token_urlsafe(32)))
        before,after = [json.loads((root/label/'results.json').read_text()) for label in ('before','after')]
        changed = [k for k in sorted(before.keys()|after.keys()) if before.get(k)!=after.get(k)]
        print(f'{len(before)} report comparisons, {len(changed)} changed', *changed)
        return bool(changed)


if __name__=='__main__':
    if sys.argv[1:]==['--copy'] and Path(__file__).name=='compare.py':
        calculate()
    elif len(sys.argv)==3:
        sys.exit(compare(sys.argv[1],Path(sys.argv[2])))
    else:
        sys.exit(__doc__)
