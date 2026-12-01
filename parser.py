import os
import re
import sqlite3
from datetime import date
import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "performance_tracker.db")


def get_connection():
    return sqlite3.connect(DB_PATH, timeout=30)


def _resolve_col(cols, candidates, default=None):
    for c in candidates:
        if c in cols:
            return cols[c]
    return default


def _safe_int(val, default=0):
    if pd.isna(val):
        return default
    try:
        return int(float(val))
    except (ValueError, TypeError):
        return default


def clean_attendance_cell(val):
    if pd.isna(val):
        return "-", 0.0
    val_str = str(val).strip()
    if "|" in val_str:
        parts = val_str.split("|")
        try:
            return val_str, float(parts[0].strip())
        except ValueError:
            return val_str, 0.0
    try:
        return val_str, float(val_str)
    except ValueError:
        return val_str, 0.0


def find_attendance_header_and_period(file_stream):
    file_stream.seek(0)
    df_raw = pd.read_excel(file_stream, header=None, nrows=25)
    header_idx = None
    year, month = None, None

    for idx, row in df_raw.iterrows():
        row_str = " ".join([str(x) for x in row.values])
        if year is None or month is None:
            match = re.search(r'(\d{4})-(\d{2})-\d{2}', row_str)
            if match:
                year, month = int(match.group(1)), int(match.group(2))

        if "emp code" in row_str.lower() and "name" in row_str.lower():
            header_idx = idx

    if year is None or month is None:
        raise ValueError("Could not detect attendance period (YYYY-MM-DD) in the uploaded file.")
    if header_idx is None:
        header_idx = 13

    return header_idx, year, month


def ingest_attendance(file_stream):
    header_idx, year, month = find_attendance_header_and_period(file_stream)
    file_stream.seek(0)
    df = pd.read_excel(file_stream, skiprows=header_idx)
    df.columns = [str(c).strip() for c in df.columns]

    cols = {str(c).strip().lower(): c for c in df.columns}
    name_col = _resolve_col(cols, ["name", "staff name", "employee name", "emp name"], "Name")
    if name_col not in df.columns:
        raise ValueError("Attendance sheet is missing a 'Name' column.")

    conn = get_connection()
    try:
        cur = conn.cursor()

        shifts = {
            " ".join(str(name).lower().split()): hrs
            for name, hrs in cur.execute("SELECT formal_name, shift_hours FROM engineers").fetchall()
            if name
        }

        day_cols = [c for c in df.columns if str(c).strip().isdigit() and 1 <= int(str(c).strip()) <= 31]
        records = []

        for _, row in df.iterrows():
            raw_name = str(row.get(name_col, "")).strip().replace('"', '')
            if not raw_name or raw_name.lower() in ["nan", "none", ""]:
                continue

            std_name = " ".join(raw_name.lower().split())
            shift_base = shifts.get(std_name, 8.0)

            for d_col in day_cols:
                day_num = int(str(d_col).strip())
                raw_str, actual_hrs = clean_attendance_cell(row[d_col])

                try:
                    cur_date = date(year, month, day_num)
                    is_weekend = cur_date.weekday() >= 5
                except ValueError:
                    is_weekend = False

                if actual_hrs > 0:
                    capped_hrs = min(actual_hrs, 10.0) if abs(shift_base - 8.0) < 0.01 else actual_hrs
                    final_status = f"{capped_hrs:.1f}".rstrip('0').rstrip('.')
                else:
                    capped_hrs = 0.0
                    if is_weekend and raw_str in ["0", "-", "0.0", "ABS", "", "None"]:
                        final_status = "NW"
                    else:
                        final_status = raw_str

                records.append((raw_name, day_num, month, year, final_status, actual_hrs, capped_hrs))

        cur.execute("DELETE FROM attendance WHERE month = ? AND year = ?", (month, year))
        cur.executemany("""
                        INSERT INTO attendance (formal_name, day, month, year, raw_status, actual_hours, capped_hours)
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                        """, records)

        conn.commit()
        print(f"--> [Attendance] Loaded {len(records)} daily logs for period: {year}-{month:02d}")
        return len(records)
    finally:
        conn.close()


def ingest_calibrations(file_stream):
    file_stream.seek(0)
    df = pd.read_excel(file_stream)

    cols = {str(c).strip().lower(): c for c in df.columns}
    cal_date_col = _resolve_col(cols, ["caldate", "cal date", "cal_date"], None)
    failed_date_col = _resolve_col(cols, ["failed date", "fail date", "faileddate", "fail_date", "failed_date"], None)
    cal_by_col = _resolve_col(cols, ["calby", "cal by", "cal_by", "calibrated by"], "CalBy")
    service_id_col = _resolve_col(cols, ["serviceid", "service id", "service_id"], "ServiceID")
    model_id_col = _resolve_col(cols, ["modelid", "model id", "model_id"], "ModelID")
    serial_no_col = _resolve_col(cols, ["serialno", "serial no", "serial_no"], "SerialNo")
    cat_col = _resolve_col(cols, ["category", "cat"], "Category")
    mos_col = _resolve_col(cols, ["mos"], "MOS")
    sender_col = _resolve_col(cols, ["senderdept", "sender dept", "sender_dept", "department", "sender"], None)
    
    # Resolves SSDDATE as first priority for CRD
    crd_col = _resolve_col(cols, ["ssddate", "ssd date", "ssd_date", "crd", "crd date", "crd_date", "customer required date", "cust req date"], None)

    if cal_by_col not in df.columns:
        raise ValueError("Calibration file must contain 'CalBy' column.")

    # Determine effective date: CalDate first, fallback to Failed Date
        # Determine effective date: Failed Date TAKES PRIORITY over CalDate
        raw_cal_series = pd.to_datetime(df[cal_date_col],
                                        errors="coerce") if cal_date_col and cal_date_col in df.columns else pd.Series(
            pd.NaT, index=df.index)
        raw_fail_series = pd.to_datetime(df[failed_date_col],
                                         errors="coerce") if failed_date_col and failed_date_col in df.columns else pd.Series(
            pd.NaT, index=df.index)

        # Failed date first, fallback to CalDate
        df["_eff_date"] = raw_fail_series.combine_first(raw_cal_series)
    df = df.dropna(subset=[cal_by_col, "_eff_date"])

    if df.empty:
        raise ValueError("No valid rows found with CalBy and either CalDate or Failed Date.")

    conn = get_connection()
    try:
        cur = conn.cursor()

        # Ensure crd_date, actual_cal_date, and failed_date columns exist in SQLite
        cur.execute("PRAGMA table_info(calibrations)")
        cal_cols_db = [r[1].lower() for r in cur.fetchall()]
        if "crd_date" not in cal_cols_db:
            cur.execute("ALTER TABLE calibrations ADD COLUMN crd_date TEXT")
        if "actual_cal_date" not in cal_cols_db:
            cur.execute("ALTER TABLE calibrations ADD COLUMN actual_cal_date TEXT")
        if "failed_date" not in cal_cols_db:
            cur.execute("ALTER TABLE calibrations ADD COLUMN failed_date TEXT")

        distinct_periods = df[["_eff_date"]].copy()
        distinct_periods["y"] = distinct_periods["_eff_date"].dt.year
        distinct_periods["m"] = distinct_periods["_eff_date"].dt.month
        unique_months = distinct_periods[["y", "m"]].drop_duplicates().values.tolist()

        for y, m in unique_months:
            cur.execute("DELETE FROM calibrations WHERE cal_year = ? AND cal_month = ?", (int(y), int(m)))

        records = []
        for _, r in df.iterrows():
            eff_dt = r["_eff_date"]

            raw_c = pd.to_datetime(r[cal_date_col],
                                   errors="coerce") if cal_date_col and cal_date_col in df.columns else pd.NaT
            raw_f = pd.to_datetime(r[failed_date_col],
                                   errors="coerce") if failed_date_col and failed_date_col in df.columns else pd.NaT

            # If Failed Date is available, that is the final status & value:
            # - Failed Date is populated
            # - Calibration Date is blank (None)
            if pd.notna(raw_f):
                actual_cal_str = None
                failed_str = raw_f.strftime("%Y-%m-%d")
            else:
                actual_cal_str = raw_c.strftime("%Y-%m-%d") if pd.notna(raw_c) else None
                failed_str = None

            sender_val = str(r[sender_col]).strip() if sender_col and sender_col in df.columns and pd.notna(
                r[sender_col]) else ""
            model_val = str(r[model_id_col]).strip().upper() if model_id_col in df.columns and pd.notna(
                r[model_id_col]) else ""
            serial_val = str(r[serial_no_col]).strip() if serial_no_col in df.columns and pd.notna(
                r[serial_no_col]) else ""
            cat_val = str(r[cat_col]).strip() if cat_col in df.columns and pd.notna(r[cat_col]) else ""
            svc_val = _safe_int(r[service_id_col], 0) if service_id_col in df.columns else 0
            mos_val = _safe_int(r[mos_col], 0) if mos_col in df.columns else 0

            crd_val = None
            if crd_col and crd_col in df.columns and pd.notna(r[crd_col]):
                try:
                    crd_ts = pd.to_datetime(r[crd_col], errors="coerce")
                    if pd.notna(crd_ts):
                        crd_val = crd_ts.strftime("%Y-%m-%d")
                except Exception:
                    crd_val = None

            records.append((
                svc_val,
                model_val,
                serial_val,
                eff_dt.strftime("%Y-%m-%d"),
                actual_cal_str,
                failed_str,
                crd_val,
                int(eff_dt.day),
                int(eff_dt.month),
                int(eff_dt.year),
                str(r[cal_by_col]).strip(),
                cat_val,
                mos_val,
                sender_val
            ))

            sender_val = str(r[sender_col]).strip() if sender_col and sender_col in df.columns and pd.notna(r[sender_col]) else ""
            model_val = str(r[model_id_col]).strip().upper() if model_id_col in df.columns and pd.notna(r[model_id_col]) else ""
            serial_val = str(r[serial_no_col]).strip() if serial_no_col in df.columns and pd.notna(r[serial_no_col]) else ""
            cat_val = str(r[cat_col]).strip() if cat_col in df.columns and pd.notna(r[cat_col]) else ""
            svc_val = _safe_int(r[service_id_col], 0) if service_id_col in df.columns else 0
            mos_val = _safe_int(r[mos_col], 0) if mos_col in df.columns else 0

            crd_val = None
            if crd_col and crd_col in df.columns and pd.notna(r[crd_col]):
                try:
                    crd_ts = pd.to_datetime(r[crd_col], errors="coerce")
                    if pd.notna(crd_ts):
                        crd_val = crd_ts.strftime("%Y-%m-%d")
                except Exception:
                    crd_val = None

            records.append((
                svc_val,
                model_val,
                serial_val,
                eff_dt.strftime("%Y-%m-%d"),
                actual_cal_str,
                failed_str,
                crd_val,
                int(eff_dt.day),
                int(eff_dt.month),
                int(eff_dt.year),
                str(r[cal_by_col]).strip(),
                cat_val,
                mos_val,
                sender_val
            ))

        cur.executemany("""
            INSERT INTO calibrations (service_id, model_id, serial_no, cal_date, actual_cal_date, failed_date,
                                      crd_date, cal_day, cal_month, cal_year, cal_by, category, mos, sender_dept)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, records)

        conn.commit()
        print(f"--> [Calibrations] Successfully stored {len(records)} units (including failed units) for {len(unique_months)} month(s).")
        return len(records)
    finally:
        conn.close()


def ingest_rejections(file_stream):
    file_stream.seek(0)
    df = pd.read_excel(file_stream)
    cols = {str(c).strip().lower(): c for c in df.columns}

    cal_by_col = _resolve_col(cols, ["calby", "cal by", "cal_by", "calibrated by", "technician"], "CalBy")
    model_col = _resolve_col(cols, ["model_id", "modelid", "model id"], "model_id")
    serial_col = _resolve_col(cols, ["serial no", "serialno", "serial_no"], "Serial No")
    date_col = _resolve_col(
        cols,
        ["approved/reject date", "approved/rejected date", "caldate", "cal date"],
        "Approved/Reject Date",
    )
    reason_col = _resolve_col(cols, ["failure reason", "reason"], "Failure Reason")
    remark_col = _resolve_col(cols, ["remark", "remarks by inspector", "remarks"], "remark")
    service_col = _resolve_col(cols, ["service id", "serviceid", "service_id"], "Service ID")
    action_col = _resolve_col(cols, ["action", "action1"], None)
    status_col = _resolve_col(cols, ["approved/rejected", "status"], None)

    if cal_by_col not in df.columns or date_col not in df.columns:
        raise ValueError("Rejection file must contain 'CalBy' and 'Approved/Reject Date' columns.")

    df = df.dropna(subset=[cal_by_col, date_col])
    df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
    df = df.dropna(subset=[date_col])

    # Capture periods BEFORE filtering out "wrong reject" / non-rejected rows
    # so a corrected re-upload with 0 valid errors properly clears stale mistakes.
    df["y"] = df[date_col].dt.year
    df["m"] = df[date_col].dt.month
    unique_periods = df[["y", "m"]].drop_duplicates().values.tolist()

    # 1. FILTER OUT NON-REJECTIONS & "WRONG REJECT" ENTRIES
    if status_col and status_col in df.columns:
        df = df[df[status_col].astype(str).str.strip().str.lower() == "rejected"]

    if action_col and action_col in df.columns:
        df = df[~df[action_col].astype(str).str.lower().str.contains("wrong reject")]

    conn = get_connection()
    try:
        cur = conn.cursor()

        # 2. PROPERLY DELETE FROM BOTH TABLES TO PREVENT GHOST MISTAKES
        for y, m in unique_periods:
            cur.execute("DELETE FROM rejection_logs WHERE reject_year = ? AND reject_month = ?", (int(y), int(m)))
            cur.execute("DELETE FROM quality_logs WHERE year = ? AND month = ?", (int(y), int(m)))

        muted_users = {r[0].strip().lower() for r in cur.execute("SELECT username FROM ignored_technicians").fetchall()}

        records = []
        for _, r in df.iterrows():
            model_val = str(r.get(model_col, "")).strip().upper() if pd.notna(r.get(model_col, "")) else ""
            records.append((
                str(r.get(service_col, "")),
                model_val,
                str(r.get(serial_col, "")),
                str(r[cal_by_col]).strip(),
                r[date_col].strftime("%Y-%m-%d"),
                int(r["y"]),
                int(r["m"]),
                str(r.get(reason_col, "Other")),
                str(r.get(remark_col, ""))
            ))

        if records:
            cur.executemany("""
                INSERT INTO rejection_logs (service_id, model_id, serial_no, cal_by, reject_date, reject_year,
                                            reject_month, failure_reason, remark)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, records)

        # 3. SYNC TO QUALITY_LOGS (ONLY FOR TRACKED ROSTER MEMBERS)
        for y, m in unique_periods:
            month_df = df[(df["y"] == y) & (df["m"] == m)]
            if month_df.empty:
                continue
            counts = month_df[cal_by_col].astype(str).str.strip().value_counts().to_dict()

            for u, cnt in counts.items():
                if u.lower() in muted_users:
                    continue
                eng = cur.execute("SELECT id FROM engineers WHERE LOWER(TRIM(username)) = LOWER(TRIM(?))", (u,)).fetchone()
                if eng:
                    eng_id = eng[0]
                    cur.execute("""
                        INSERT INTO quality_logs (engineer_id, year, month, mistakes)
                        VALUES (?, ?, ?, ?)
                        ON CONFLICT(engineer_id, year, month)
                        DO UPDATE SET mistakes = excluded.mistakes
                    """, (eng_id, int(y), int(m), int(cnt)))

        conn.commit()
        print(f"--> [Rejections] Ingested {len(records)} clean outgoing inspection errors.")
        return len(records)
    finally:
        conn.close()