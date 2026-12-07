"""Shared presentation preferences; no KPI calculations belong here."""

import sqlite3


def show_working_hours(conn):
    """Keep existing displays visible until an administrator chooses to hide them."""
    try:
        row = conn.execute(
            "SELECT setting_val FROM system_settings WHERE setting_key = ?",
            ("show_working_hours",),
        ).fetchone()
    except sqlite3.OperationalError as exc:
        if "no such table" not in str(exc).lower():
            raise
        return True
    return row is None or str(row[0]) != "0"
