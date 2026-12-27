"""Reporting eligibility history and explicit model-exclusion diagnostics."""
from collections import Counter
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


def filter_period_rows(conn, frame, engineers, user_column, year_column, month_column):
    """Filter source populations by tracking history without altering their KPI math."""
    if frame.empty:
        return frame
    by_user = {str(e["username"] or "").strip().lower(): e["id"] for e in engineers}
    states, mask = {}, []
    for username, year, month in zip(frame[user_column], frame[year_column], frame[month_column]):
        entity_id = by_user.get(str(username).strip().lower())
        key = (entity_id, int(year), int(month))
        if key not in states:
            states[key] = entity_id is not None and report_eligible(conn, *key)
        mask.append(states[key])
    return frame.loc[mask].copy()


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
