"""Small, process-local caches of calculated data. Never cache user sessions or HTML."""
from collections import OrderedDict
from copy import deepcopy
from datetime import date
from threading import Lock

# Revisions travel with the database transaction, including imports and direct SQL.
# Session, audit and checklist writes do not affect KPI calculations.
SOURCES = """
    engineers stations staff_roles staff_lifecycle_profiles staff_lifecycle_events
    staff_lifecycle_segments staff_admin_segments staff_quality_reviews engineer_station_history
    reporting_flag_history ignored_technicians attendance calibrations quality_logs
    rejection_logs output_exclusions quality_overrides report_corrections
    model_groups station_tat_rules tat_adjustment_units tat_adjustment_batches
    pi_target_events pi_target_baselines system_settings kpi_configs
""".split()
_entries = OrderedDict()
_lock = Lock()


def init_cache(conn):
    conn.execute("""CREATE TABLE IF NOT EXISTS report_revision (
        id INTEGER PRIMARY KEY CHECK (id=1), identity TEXT NOT NULL, version INTEGER NOT NULL)""")
    conn.execute("INSERT OR IGNORE INTO report_revision VALUES(1,hex(randomblob(16)),0)")
    for table in SOURCES:
        for action in ('INSERT', 'UPDATE', 'DELETE'):
            conn.execute(f"""CREATE TRIGGER IF NOT EXISTS refresh_{table}_{action}
                AFTER {action} ON {table} BEGIN
                    UPDATE report_revision SET version=version+1 WHERE id=1;
                END""")


def revision(conn):
    return tuple(conn.execute('SELECT identity,version FROM report_revision WHERE id=1').fetchone())


def calculate(conn, key, compute):
    """Use the caller's read version. Never share mutable context between requests."""
    if conn.in_transaction:
        return compute()
    tag = (conn.execute('PRAGMA database_list').fetchone()[2], revision(conn), date.today(), key)
    with _lock:
        if tag in _entries:
            _entries.move_to_end(tag)
            return deepcopy(_entries[tag])
    # Group the many small historical eligibility reads into one read transaction.
    with conn:
        conn.execute('BEGIN')
        result = compute()
    if revision(conn) == tag[1]:
        with _lock:
            _entries[tag] = deepcopy(result)
            while len(_entries) > 64:
                _entries.popitem(last=False)
    return result
