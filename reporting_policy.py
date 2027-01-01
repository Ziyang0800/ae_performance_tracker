"""Reporting eligibility history and explicit model-exclusion diagnostics."""
from collections import Counter, defaultdict
from datetime import date


def init_history(conn):
    conn.execute("""
        CREATE TABLE IF NOT EXISTS reporting_flag_history (
            entity_type TEXT NOT NULL CHECK(entity_type IN ('engineer', 'station')),
            entity_id INTEGER NOT NULL,
            effective_period INTEGER NOT NULL,
            flag_value INTEGER NOT NULL CHECK(flag_value IN (0, 1)),
            PRIMARY KEY(entity_type, entity_id, effective_period)
        )
    """)


class PeriodRoster:
    """Read-only lookup for a single report. Never reused across writes or requests."""
    def __init__(self, conn):
        self.flags = {}
        self.stations = {}
        self.names = {}
        for eid, flag, sid in conn.execute("SELECT id,track_performance,station_id FROM engineers"):
            self.flags['engineer',eid] = flag is None or bool(flag)
            self.stations[eid] = sid
        for sid, flag, name in conn.execute("SELECT id,is_active,name FROM stations"):
            self.flags['station',sid] = flag is None or bool(flag)
            self.names[sid] = name
        self.changes = defaultdict(list)
        for kind,eid,period,value in conn.execute("""SELECT entity_type,entity_id,effective_period,flag_value
                FROM reporting_flag_history ORDER BY effective_period DESC"""):
            self.changes[kind,eid].append((period,bool(value)))
        self.transfers = defaultdict(list)
        for eid,sid,period in conn.execute("""SELECT engineer_id,station_id,effective_year*100+effective_month
                FROM engineer_station_history ORDER BY effective_year DESC,effective_month DESC"""):
            self.transfers[eid].append((period,sid))
        self.active = {eid:[] for eid, in conn.execute('SELECT engineer_id FROM staff_lifecycle_profiles')}
        for eid,start,end in conn.execute("SELECT engineer_id,start_date,end_date FROM staff_lifecycle_segments WHERE status='active'"):
            self.active[eid].append((start[:7],end[:7]))

    def flag(self, kind, eid, period):
        key = kind,eid
        return next((value for since,value in self.changes.get(key,()) if since<=period),self.flags.get(key,False))

    def station(self, eid, year, month):
        period = year*100+month
        return next((sid for since,sid in self.transfers.get(eid,()) if since<=period),self.stations.get(eid))

    def tracked(self, eid, year, month):
        if not self.flag('engineer',eid,year*100+month):
            return False
        period = f'{year:04d}-{month:02d}'
        return eid not in self.active or any(a<=period<=b for a,b in self.active[eid])

    def eligible(self, eid, year, month):
        if not self.tracked(eid,year,month):
            return False
        sid = self.station(eid,year,month)
        return sid is None or self.flag('station',sid,year*100+month)


def flag_at(conn, kind, entity_id, year, month):
    row = conn.execute(
        "SELECT flag_value FROM reporting_flag_history WHERE entity_type=? AND entity_id=? "
        "AND effective_period<=? ORDER BY effective_period DESC LIMIT 1",
        (kind, entity_id, int(year)*100+int(month)),
    ).fetchone()
    if row is not None:
        return bool(row[0])
    table, column = ("engineers", "track_performance") if kind == "engineer" else ("stations", "is_active")
    row = conn.execute(f"SELECT {column} FROM {table} WHERE id=?", (entity_id,)).fetchone()
    return bool(row is not None and (row[0] is None or row[0]))


def ever_enabled(conn, kind, entity_id):
    table, column = ("engineers", "track_performance") if kind == "engineer" else ("stations", "is_active")
    row = conn.execute(f"SELECT {column} FROM {table} WHERE id=?", (entity_id,)).fetchone()
    if row is not None and (row[0] is None or row[0]):
        return True
    return conn.execute(
        "SELECT 1 FROM reporting_flag_history WHERE entity_type=? AND entity_id=? AND flag_value=1",
        (kind, entity_id),
    ).fetchone() is not None


def engineer_tracked(conn, entity_id, year, month):
    from staff_lifecycle import assessed_in_month
    return flag_at(conn, "engineer", entity_id, year, month) and assessed_in_month(conn, entity_id, year, month)


def station_active(conn, entity_id, year, month):
    return flag_at(conn, "station", entity_id, year, month)


def report_eligible(conn, entity_id, year, month):
    if not engineer_tracked(conn, entity_id, year, month):
        return False
    row = conn.execute(
        "SELECT station_id FROM engineer_station_history WHERE engineer_id=? "
        "AND (effective_year*100+effective_month)<=? "
        "ORDER BY effective_year DESC, effective_month DESC LIMIT 1",
        (entity_id, int(year)*100+int(month)),
    ).fetchone()
    if row is None:
        row = conn.execute("SELECT station_id FROM engineers WHERE id=?", (entity_id,)).fetchone()
    return row is None or row[0] is None or station_active(conn, row[0], year, month)


def keep_engineers(conn, rows, year=None, month=None):
    return [row for row in rows if (
        engineer_tracked(conn, row["id"], year, month) if year is not None
        else ever_enabled(conn, "engineer", row["id"])
    )]


def keep_stations(conn, rows, year=None, month=None):
    return [row for row in rows if (
        station_active(conn, row["id"], year, month) if year is not None
        else ever_enabled(conn, "station", row["id"])
    )]


def record_flag_change(conn, kind, entity_id, old_flag, new_flag, today=None):
    """The caller owns the transaction. Past and current months retain the old flag."""
    old_flag, new_flag = int(bool(old_flag)), int(bool(new_flag))
    if old_flag == new_flag:
        return
    today = today or date.today()
    next_year, next_month = (today.year+1, 1) if today.month == 12 else (today.year, today.month+1)
    conn.execute(
        "INSERT OR IGNORE INTO reporting_flag_history VALUES (?, ?, 0, ?)",
        (kind, entity_id, old_flag),
    )
    conn.execute(
        "INSERT INTO reporting_flag_history VALUES (?, ?, ?, ?) "
        "ON CONFLICT(entity_type, entity_id, effective_period) DO UPDATE SET flag_value=excluded.flag_value",
        (kind, entity_id, next_year*100+next_month, new_flag),
    )


def filter_period_rows(conn, frame, engineers, user_column, year_column, month_column, *, roster=None):
    """Filter source populations by tracking history without altering their KPI math."""
    if frame.empty:
        return frame
    by_user = {str(e["username"] or "").strip().lower(): e["id"] for e in engineers}
    states, mask = {}, []
    for username, year, month in zip(frame[user_column], frame[year_column], frame[month_column]):
        entity_id = by_user.get(str(username).strip().lower())
        key = (entity_id, int(year), int(month))
        if key not in states:
            states[key] = entity_id is not None and (roster.eligible(*key) if roster else report_eligible(conn, *key))
        mask.append(states[key])
    return frame.loc[mask].copy()


def model_review_scope(conn, roster=None):
    """Scope model notices and closing checks to assessed service dates. Source records and KPI populations are unchanged."""
    roster = roster or PeriodRoster(conn)
    muted = {r[0] for r in conn.execute("SELECT LOWER(TRIM(username)) FROM ignored_technicians")}
    users = {name:(eid, start, end) for eid,name,start,end in conn.execute("""
        SELECT e.id, LOWER(TRIM(e.username)),
               CASE WHEN e.joined_date > e.activation_date THEN e.joined_date ELSE e.activation_date END,
               e.resigned_date
        FROM main.engineers e LEFT JOIN staff_roles r ON r.engineer_id=e.id
        WHERE COALESCE(r.role,'AE')='AE' OR EXISTS (
          SELECT 1 FROM staff_lifecycle_events v WHERE v.engineer_id=e.id
          AND v.action='role' AND v.voided_at IS NULL)""") if name and name not in muted}
    active = {}
    for eid, start, end in conn.execute("SELECT engineer_id,start_date,end_date FROM staff_lifecycle_segments WHERE status='active'"):
        active.setdefault(eid, []).append((start,end))

    def relevant(user, year, month, day=None):
        if user not in users or not year or not month:
            return False
        eid, start, end = users[user]
        if not roster.eligible(eid, int(year), int(month)):
            return False
        prefix = f'{int(year):04d}-{int(month):02d}'
        first, last = prefix+'-01', prefix+'-31'
        if day and str(day).split('.')[0].isdigit() and 1<=int(float(day))<=31:
            first = last = f'{prefix}-{int(float(day)):02d}'
        if eid in roster.active:
            return any(a<=last and b>=first for a,b in active.get(eid, ()))
        return bool(start and start<=last and (not end or first<end))
    return relevant


def model_exclusions(calibrations, rejections, groups):
    counts = Counter()
    for kind, frame in (("calibration", calibrations), ("rejection", rejections)):
        if frame.empty:
            continue
        missing = frame.loc[~frame["seg_group"].isin(groups)]
        for value in missing.get("clean_model", [""] * len(missing)):
            model = str(value or "").strip().upper()
            if model in ("", "NAN", "NONE"):
                model = "(blank Model ID)"
            counts[(model, kind)] += 1
    models = sorted({key[0] for key in counts})
    rows = [{"model_id": model, "calibrations": counts[(model, "calibration")],
             "rejections": counts[(model, "rejection")]} for model in models]
    return {"calibrations": sum(r["calibrations"] for r in rows),
            "rejections": sum(r["rejections"] for r in rows), "rows": rows}
