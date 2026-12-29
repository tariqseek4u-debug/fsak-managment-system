"""
FSAK Operations Software — Core 2-Section Edition
--------------------------------------------------
Clean, modular Python/Streamlit app built around your two main source files:

  Section 1: 🚚 Fleet Compliance     (source: Worksheet.xlsx — BGCS-1 / BGCS-3 / RELEASED)
             • Import Excel once (with 2015–2030 date typo auto-fix)
             • Daily Entry (add new vehicle/driver)
             • Edit / Renew / Release existing records
             • Live Compliance Alerts, Charts & Data Audit
             • Export clean 7-tab Master Excel

  Section 2: 🗓️ Attendance Summary   (source: Attendance Summary-NOV-2026- GCP-3 .xlsx)
             • Import existing Attendance Summary Excel (45+ employees, 2 rows each)
             • AI PDF Extractor (Google Gemini API — upload raw PDF timesheet)
             • Manual / Paste Entry (supports CSV pasted from Google AI Plus / M365 Copilot)
             • Edit Normal & Overtime Hours per day (1–30/31)
             • Export EXACT 2-row-per-employee Excel with live =SUM & =COUNTIF formulas

More sections (Finance, Contracts, Documents, QHSE, etc.) can be added later cleanly.

Run locally:
  pip install -r requirements.txt
  streamlit run fleet_compliance_app.py
"""

from __future__ import annotations

import datetime as dt
import io
import json
import os
import re
import sqlite3
import sys
from pathlib import Path
from typing import Any, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

# ---------------------------------------------------------------------------
# 1. CONFIGURATION & HELPERS
# ---------------------------------------------------------------------------

DB_PATH = Path("fsak_operations.db")

STANDARD_MANUFACTURERS = {
    "ISSUZU": "ISUZU",
    "ISUZU": "ISUZU",
    "TOYOTA": "TOYOTA",
    "MITSUBISHI": "MITSUBISHI",
    "CHANGAN": "CHANGAN",
    "GREAT WALL": "GREAT WALL",
    "KINGLONG": "KINGLONG",
    "YOUTONG": "YUTONG",
    "YUTONG": "YUTONG",
    "ASHOK LETYLAND": "ASHOK LEYLAND",
    "ASHOK LEYLAND": "ASHOK LEYLAND",
    "ASHOK": "ASHOK LEYLAND",
}

EXPIRY_COLUMNS = [
    "Insurance Expiry",
    "Fahas Expiry",
    "Iqama Expiry",
    "Driving License Expiry",
    "Aramco Sticker Expiry",
    "Aramco ID Expiry Date",
]

SECTION_LABELS = {"mini bus", "large bus", "pick-up", "pickup"}


def clean_text(value: Any) -> str | None:
    if value is None:
        return None
    if isinstance(value, float) and pd.isna(value):
        return None
    s = str(value)
    s = re.sub(r"[\u200b-\u200f\u202a-\u202e\ufeff]", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s if s else None


def normalize_manufacturer(value: Any) -> str | None:
    text = clean_text(value)
    return STANDARD_MANUFACTURERS.get(text.upper(), text.upper()) if text else None


def _apply_century_fix(
    ts: pd.Timestamp,
    auto_fix_typos: bool,
    fix_year_min: int,
    fix_year_max: int,
) -> Tuple[pd.Timestamp, str | None, bool]:
    if ts.year < 2005:
        candidate = ts.year + 100
        if auto_fix_typos and fix_year_min <= candidate <= fix_year_max:
            try:
                fixed = ts.replace(year=candidate)
            except ValueError:
                fixed = ts.replace(year=candidate, day=28)
            return fixed, f"Auto-fixed: {ts.year} -> {candidate}", True
        return ts, f"Suspicious year ({ts.year})", False
    return ts, None, False


def parse_date_cell(
    value: Any,
    auto_fix_typos: bool = True,
    fix_year_min: int = 2015,
    fix_year_max: int = 2030,
) -> Tuple[pd.Timestamp | None, str | None, bool]:
    if value is None:
        return None, None, False
    if isinstance(value, (dt.datetime, dt.date, pd.Timestamp)):
        return _apply_century_fix(pd.Timestamp(value), auto_fix_typos, fix_year_min, fix_year_max)
    if isinstance(value, (int, float)):
        ival = int(value)
        if 1990 <= ival <= 2040:
            return pd.Timestamp(year=ival, month=12, day=31), f"Year-only ({ival})", False
        return None, f"Unrecognized numeric date ({value})", False
    text = clean_text(value)
    if not text:
        return None, None, False
    if re.fullmatch(r"\d{4}", text):
        ival = int(text)
        return pd.Timestamp(year=ival, month=12, day=31), f"Year-only ({ival})", False
    ts = pd.to_datetime(text, errors="coerce")
    if pd.isna(ts):
        return None, f"Unparseable date ({text})", False
    return _apply_century_fix(ts, auto_fix_typos, fix_year_min, fix_year_max)


def to_iso_date(val: Any) -> str | None:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    if isinstance(val, (pd.Timestamp, dt.datetime, dt.date)):
        return val.strftime("%Y-%m-%d")
    return clean_text(val)


def from_iso_date(val: Any) -> dt.date | None:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    ts = pd.to_datetime(val, errors="coerce")
    return None if pd.isna(ts) else ts.date()


def clean_phone(value: Any) -> Tuple[str | None, str | None]:
    if value is None:
        return None, None
    if isinstance(value, (dt.datetime, dt.date, pd.Timestamp)):
        return None, f"Date entered in Phone column ({pd.Timestamp(value).date()})"
    text = clean_text(value)
    if not text:
        return None, None
    digits = re.sub(r"\D", "", text)
    return (digits, None) if digits else (None, f"Invalid phone ({text})")


def clean_iqama(value: Any) -> Tuple[str | None, str | None]:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None, None
    text = clean_text(value)
    if not text:
        return None, None
    digits = re.sub(r"\D", "", text.split(".")[0])
    if len(digits) != 10:
        return digits, f"Iqama length is {len(digits)} (expected 10)"
    return digits, None


def to_float_or_none(value: Any) -> float | None:
    if value is None:
        return None
    if isinstance(value, (int, float)):
        if isinstance(value, float) and pd.isna(value):
            return None
        return float(value)
    text = clean_text(value)
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None


# ---------------------------------------------------------------------------
# 2. SQLITE DATABASE (FLEET + ATTENDANCE SUMMARY)
# ---------------------------------------------------------------------------

def get_conn(db_path: Path = DB_PATH) -> sqlite3.Connection:
    conn = sqlite3.connect(str(db_path), check_same_thread=False)
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS active_fleet (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            site TEXT, working_station TEXT, vehicle_type TEXT, plate_number TEXT,
            manufacturer TEXT, driver_name TEXT, iqama_number TEXT, phone_number TEXT,
            joining_date TEXT, insurance_expiry TEXT, fahas_expiry TEXT, iqama_expiry TEXT,
            driving_license_expiry TEXT, aramco_sticker_expiry TEXT, aramco_id TEXT,
            aramco_id_expiry TEXT, agreement_chamber TEXT, tar_documents TEXT,
            replaced_date TEXT, replaced_remarks TEXT, updated_at TEXT
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS released_fleet (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            site TEXT, vehicle_type TEXT, plate_number TEXT, driver_name TEXT,
            iqama_number TEXT, joining_date TEXT, released_date TEXT, remarks TEXT
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS attendance_meta (
            key TEXT PRIMARY KEY,
            value TEXT
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS attendance_employees (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            period_label TEXT,
            sn INTEGER,
            name TEXT,
            iqama TEXT,
            position TEXT,
            normal_days_json TEXT,
            ot_days_json TEXT,
            updated_at TEXT
        )
        """
    )
    conn.commit()
    return conn


# ---------------------------------------------------------------------------
# 3. SECTION 1 — FLEET COMPLIANCE LOGIC
# ---------------------------------------------------------------------------

def db_has_fleet(db_path: Path = DB_PATH) -> bool:
    conn = get_conn(db_path)
    total = (
        conn.execute("SELECT COUNT(*) FROM active_fleet").fetchone()[0]
        + conn.execute("SELECT COUNT(*) FROM released_fleet").fetchone()[0]
    )
    conn.close()
    return total > 0


def parse_fleet_excel(
    file_source: str | Path | io.BytesIO,
    auto_fix_typos: bool = True,
    fix_year_min: int = 2015,
    fix_year_max: int = 2030,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    wb = openpyxl.load_workbook(file_source, data_only=True)
    active_rows: list[dict[str, Any]] = []
    released_rows: list[dict[str, Any]] = []

    for sheet_name in wb.sheetnames:
        if sheet_name.strip().upper() == "RELEASED":
            continue
        ws = wb[sheet_name]
        current_category = "Pick-Up"
        for row_idx in range(4, ws.max_row + 1):
            row = [ws.cell(row_idx, c).value for c in range(1, 22)]
            if not any(v is not None and clean_text(v) is not None for v in row):
                continue
            col0_text = clean_text(row[0])
            if col0_text and col0_text.lower() in SECTION_LABELS:
                current_category = col0_text
                continue
            iqama, _ = clean_iqama(row[11])
            phone, _ = clean_phone(row[13])
            active_rows.append({
                "Site": clean_text(row[1]) or sheet_name,
                "Working Station": clean_text(row[2]),
                "Vehicle Type": clean_text(row[4]) or current_category,
                "Plate Number": clean_text(row[5]),
                "Manufacturer": normalize_manufacturer(row[6]),
                "Driver Name": clean_text(row[10]),
                "Iqama Number": iqama,
                "Phone Number": phone,
                "Joining Date": to_iso_date(parse_date_cell(row[9], auto_fix_typos, fix_year_min, fix_year_max)[0]),
                "Insurance Expiry": to_iso_date(parse_date_cell(row[7], auto_fix_typos, fix_year_min, fix_year_max)[0]),
                "Fahas Expiry": to_iso_date(parse_date_cell(row[8], auto_fix_typos, fix_year_min, fix_year_max)[0]),
                "Iqama Expiry": to_iso_date(parse_date_cell(row[12], auto_fix_typos, fix_year_min, fix_year_max)[0]),
                "Driving License Expiry": to_iso_date(parse_date_cell(row[14], auto_fix_typos, fix_year_min, fix_year_max)[0]),
                "Aramco Sticker Expiry": to_iso_date(parse_date_cell(row[3], auto_fix_typos, fix_year_min, fix_year_max)[0]),
                "Aramco ID": clean_text(row[17]),
                "Aramco ID Expiry Date": to_iso_date(parse_date_cell(row[18], auto_fix_typos, fix_year_min, fix_year_max)[0]),
                "Agreement/Chamber": clean_text(row[15]),
                "TAR Documents": clean_text(row[16]),
                "Replaced Date": to_iso_date(parse_date_cell(row[19], auto_fix_typos, fix_year_min, fix_year_max)[0]),
                "Replaced Remarks": clean_text(row[20]),
            })

    if "RELEASED" in wb.sheetnames:
        ws = wb["RELEASED"]
        for row_idx in range(3, ws.max_row + 1):
            row = [ws.cell(row_idx, c).value for c in range(1, 22)]
            if not any(v is not None and clean_text(v) is not None for v in row):
                continue
            col2 = clean_text(row[2])
            if col2 and col2.lower() == "released":
                released_rows.append({
                    "Site": clean_text(row[1]), "Vehicle Type": clean_text(row[4]),
                    "Plate Number": clean_text(row[5]), "Driver Name": clean_text(row[10]),
                    "Iqama Number": clean_iqama(row[11])[0],
                    "Joining Date": to_iso_date(parse_date_cell(row[9], auto_fix_typos, fix_year_min, fix_year_max)[0]),
                    "Released Date": None, "Remarks": "Imported from 21-col pasted row",
                })
            else:
                released_rows.append({
                    "Site": clean_text(row[0]), "Vehicle Type": clean_text(row[1]),
                    "Plate Number": clean_text(row[2]), "Driver Name": clean_text(row[3]),
                    "Iqama Number": clean_iqama(row[4])[0],
                    "Joining Date": to_iso_date(parse_date_cell(row[5], auto_fix_typos, fix_year_min, fix_year_max)[0]),
                    "Released Date": to_iso_date(parse_date_cell(row[6], auto_fix_typos, fix_year_min, fix_year_max)[0]),
                    "Remarks": None,
                })

    return pd.DataFrame(active_rows), pd.DataFrame(released_rows)


def save_fleet_to_db(active_df: pd.DataFrame, released_df: pd.DataFrame, db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    conn.execute("DELETE FROM active_fleet")
    conn.execute("DELETE FROM released_fleet")
    for _, row in active_df.iterrows():
        conn.execute(
            """
            INSERT INTO active_fleet (
                site, working_station, vehicle_type, plate_number, manufacturer,
                driver_name, iqama_number, phone_number, joining_date,
                insurance_expiry, fahas_expiry, iqama_expiry, driving_license_expiry,
                aramco_sticker_expiry, aramco_id, aramco_id_expiry,
                agreement_chamber, tar_documents, replaced_date, replaced_remarks, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                clean_text(row.get("Site")), clean_text(row.get("Working Station")),
                clean_text(row.get("Vehicle Type")), clean_text(row.get("Plate Number")),
                normalize_manufacturer(row.get("Manufacturer")), clean_text(row.get("Driver Name")),
                clean_text(row.get("Iqama Number")), clean_text(row.get("Phone Number")),
                to_iso_date(row.get("Joining Date")), to_iso_date(row.get("Insurance Expiry")),
                to_iso_date(row.get("Fahas Expiry")), to_iso_date(row.get("Iqama Expiry")),
                to_iso_date(row.get("Driving License Expiry")), to_iso_date(row.get("Aramco Sticker Expiry")),
                clean_text(row.get("Aramco ID")), to_iso_date(row.get("Aramco ID Expiry Date")),
                clean_text(row.get("Agreement/Chamber")), clean_text(row.get("TAR Documents")),
                to_iso_date(row.get("Replaced Date")), clean_text(row.get("Replaced Remarks")), now_str,
            ),
        )
    for _, row in released_df.iterrows():
        conn.execute(
            """
            INSERT INTO released_fleet (
                site, vehicle_type, plate_number, driver_name,
                iqama_number, joining_date, released_date, remarks
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                clean_text(row.get("Site")), clean_text(row.get("Vehicle Type")),
                clean_text(row.get("Plate Number")), clean_text(row.get("Driver Name")),
                clean_text(row.get("Iqama Number")), to_iso_date(row.get("Joining Date")),
                to_iso_date(row.get("Released Date")), clean_text(row.get("Remarks")),
            ),
        )
    conn.commit()
    conn.close()


def load_fleet_from_db(db_path: Path = DB_PATH) -> Tuple[pd.DataFrame, pd.DataFrame]:
    conn = get_conn(db_path)
    act = pd.read_sql_query("SELECT * FROM active_fleet ORDER BY site, vehicle_type, id", conn)
    rel = pd.read_sql_query("SELECT * FROM released_fleet ORDER BY id DESC", conn)
    conn.close()
    act_map = {
        "id": "ID", "site": "Site", "working_station": "Working Station",
        "vehicle_type": "Vehicle Type", "plate_number": "Plate Number",
        "manufacturer": "Manufacturer", "driver_name": "Driver Name",
        "iqama_number": "Iqama Number", "phone_number": "Phone Number",
        "joining_date": "Joining Date", "insurance_expiry": "Insurance Expiry",
        "fahas_expiry": "Fahas Expiry", "iqama_expiry": "Iqama Expiry",
        "driving_license_expiry": "Driving License Expiry",
        "aramco_sticker_expiry": "Aramco Sticker Expiry", "aramco_id": "Aramco ID",
        "aramco_id_expiry": "Aramco ID Expiry Date",
        "agreement_chamber": "Agreement/Chamber", "tar_documents": "TAR Documents",
        "replaced_date": "Replaced Date", "replaced_remarks": "Replaced Remarks",
        "updated_at": "Updated At",
    }
    rel_map = {
        "id": "ID", "site": "Site", "vehicle_type": "Vehicle Type",
        "plate_number": "Plate Number", "driver_name": "Driver Name",
        "iqama_number": "Iqama Number", "joining_date": "Joining Date",
        "released_date": "Released Date", "remarks": "Remarks",
    }
    return act.rename(columns=act_map), rel.rename(columns=rel_map)


def insert_active_record(record: dict[str, Any], db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    conn.execute(
        """
        INSERT INTO active_fleet (
            site, working_station, vehicle_type, plate_number, manufacturer,
            driver_name, iqama_number, phone_number, joining_date,
            insurance_expiry, fahas_expiry, iqama_expiry, driving_license_expiry,
            aramco_sticker_expiry, aramco_id, aramco_id_expiry,
            agreement_chamber, tar_documents, replaced_date, replaced_remarks, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            clean_text(record.get("Site")), clean_text(record.get("Working Station")),
            clean_text(record.get("Vehicle Type")), clean_text(record.get("Plate Number")),
            normalize_manufacturer(record.get("Manufacturer")), clean_text(record.get("Driver Name")),
            clean_text(record.get("Iqama Number")), clean_text(record.get("Phone Number")),
            to_iso_date(record.get("Joining Date")), to_iso_date(record.get("Insurance Expiry")),
            to_iso_date(record.get("Fahas Expiry")), to_iso_date(record.get("Iqama Expiry")),
            to_iso_date(record.get("Driving License Expiry")), to_iso_date(record.get("Aramco Sticker Expiry")),
            clean_text(record.get("Aramco ID")), to_iso_date(record.get("Aramco ID Expiry Date")),
            clean_text(record.get("Agreement/Chamber")), clean_text(record.get("TAR Documents")),
            to_iso_date(record.get("Replaced Date")), clean_text(record.get("Replaced Remarks")),
            dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
        ),
    )
    conn.commit()
    conn.close()


def update_active_record(record_id: int, record: dict[str, Any], db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    conn.execute(
        """
        UPDATE active_fleet SET
            site = ?, working_station = ?, vehicle_type = ?, plate_number = ?,
            manufacturer = ?, driver_name = ?, iqama_number = ?, phone_number = ?,
            joining_date = ?, insurance_expiry = ?, fahas_expiry = ?, iqama_expiry = ?,
            driving_license_expiry = ?, aramco_sticker_expiry = ?, aramco_id = ?,
            aramco_id_expiry = ?, agreement_chamber = ?, tar_documents = ?,
            replaced_date = ?, replaced_remarks = ?, updated_at = ?
        WHERE id = ?
        """,
        (
            clean_text(record.get("Site")), clean_text(record.get("Working Station")),
            clean_text(record.get("Vehicle Type")), clean_text(record.get("Plate Number")),
            normalize_manufacturer(record.get("Manufacturer")), clean_text(record.get("Driver Name")),
            clean_text(record.get("Iqama Number")), clean_text(record.get("Phone Number")),
            to_iso_date(record.get("Joining Date")), to_iso_date(record.get("Insurance Expiry")),
            to_iso_date(record.get("Fahas Expiry")), to_iso_date(record.get("Iqama Expiry")),
            to_iso_date(record.get("Driving License Expiry")), to_iso_date(record.get("Aramco Sticker Expiry")),
            clean_text(record.get("Aramco ID")), to_iso_date(record.get("Aramco ID Expiry Date")),
            clean_text(record.get("Agreement/Chamber")), clean_text(record.get("TAR Documents")),
            to_iso_date(record.get("Replaced Date")), clean_text(record.get("Replaced Remarks")),
            dt.datetime.now().strftime("%Y-%m-%d %H:%M"), int(record_id),
        ),
    )
    conn.commit()
    conn.close()


def release_active_record(record_id: int, released_date: dt.date, remarks: str = "", db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    row = conn.execute(
        "SELECT site, vehicle_type, plate_number, driver_name, iqama_number, joining_date FROM active_fleet WHERE id = ?",
        (int(record_id),),
    ).fetchone()
    if row:
        conn.execute(
            """
            INSERT INTO released_fleet (
                site, vehicle_type, plate_number, driver_name,
                iqama_number, joining_date, released_date, remarks
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (row[0], row[1], row[2], row[3], row[4], row[5], released_date.strftime("%Y-%m-%d"), clean_text(remarks)),
        )
        conn.execute("DELETE FROM active_fleet WHERE id = ?", (int(record_id),))
        conn.commit()
    conn.close()


def build_alerts_and_audit(
    active_df: pd.DataFrame,
    reference_date: dt.date | None = None,
    warn_days: int = 30,
) -> Tuple[pd.DataFrame, pd.DataFrame]:
    if reference_date is None:
        reference_date = dt.date.today()
    ref_ts = pd.Timestamp(reference_date)
    alert_rows, issue_rows = [], []
    if active_df.empty:
        return pd.DataFrame(), pd.DataFrame()

    plate_norm = active_df["Plate Number"].fillna("").str.upper().str.replace(r"\s+", " ", regex=True).str.strip()
    for _, r in active_df[(plate_norm != "") & plate_norm.duplicated(keep=False)].iterrows():
        issue_rows.append({
            "Site": r.get("Site"), "Plate Number": r.get("Plate Number"), "Driver Name": r.get("Driver Name"),
            "Severity": "High", "Issue Type": "Duplicate Active Plate",
            "Details": f"Plate '{r.get('Plate Number')}' appears more than once.",
        })

    for _, r in active_df.iterrows():
        if not clean_text(r.get("Driver Name")):
            issue_rows.append({
                "Site": r.get("Site"), "Plate Number": r.get("Plate Number"), "Driver Name": None,
                "Severity": "High", "Issue Type": "Missing Driver Name", "Details": "No driver name entered.",
            })
        iq = clean_text(r.get("Iqama Number"))
        if iq:
            iq_digits = re.sub(r"\D", "", iq)
            if len(iq_digits) != 10:
                issue_rows.append({
                    "Site": r.get("Site"), "Plate Number": r.get("Plate Number"), "Driver Name": r.get("Driver Name"),
                    "Severity": "High", "Issue Type": "Invalid Iqama Length",
                    "Details": f"Iqama '{iq}' has {len(iq_digits)} digits (expected 10).",
                })
        for col in EXPIRY_COLUMNS:
            val = r.get(col)
            if val is None or (isinstance(val, float) and pd.isna(val)):
                continue
            ts = pd.to_datetime(val, errors="coerce")
            if pd.isna(ts):
                continue
            if ts.year < 2005:
                status, days_left = "Check Date Typo", None
                issue_rows.append({
                    "Site": r.get("Site"), "Plate Number": r.get("Plate Number"), "Driver Name": r.get("Driver Name"),
                    "Severity": "High", "Issue Type": f"Suspicious Date ({col})",
                    "Details": f"Date year is {ts.year} ({ts.date()}).",
                })
            else:
                days_left = int((ts - ref_ts).days)
                if days_left < 0:
                    status = "EXPIRED"
                elif days_left <= warn_days:
                    status = f"Expiring Soon (≤{warn_days}d)"
                else:
                    status = "Valid"
            if status != "Valid":
                alert_rows.append({
                    "Site": r.get("Site"), "Vehicle Type": r.get("Vehicle Type"),
                    "Plate Number": r.get("Plate Number"), "Driver Name": r.get("Driver Name"),
                    "Phone Number": r.get("Phone Number"), "Document": col,
                    "Expiry Date": ts.date(), "Days Left": days_left, "Status": status,
                })

    alerts_df = pd.DataFrame(alert_rows)
    if not alerts_df.empty:
        alerts_df = alerts_df.sort_values(by=["Status", "Days Left", "Site"], ascending=[True, True, True], na_position="last").reset_index(drop=True)
    return alerts_df, pd.DataFrame(issue_rows)


def _write_bgcs_master_sheet(ws: Any, site_label: str, df: pd.DataFrame) -> None:
    """Writes a BGCS-1 or BGCS-3 tab matching the exact original Worksheet.xlsx layout."""
    thin = Side(style="thin", color="888888")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    title_fill = PatternFill("solid", fgColor="1F4E78")
    title_font = Font(color="FFFFFF", bold=True, size=14)
    hdr_font = Font(color="FFFFFF", bold=True, size=10)
    sub_font = Font(bold=True, size=9)
    div_fill = PatternFill("solid", fgColor="D9E1F2")
    div_font = Font(bold=True, size=10, color="1F4E78")

    # Row 1: Master Title
    ws.merge_cells("A1:U1")
    c_title = ws.cell(1, 1, f"{site_label} MASTER WORKSHEET")
    c_title.fill = title_fill
    c_title.font = title_font
    c_title.alignment = center
    ws.row_dimensions[1].height = 28

    # Row 2: Grouped Section Banners
    groups = [
        (1, 4, "Site Details", "2F5597"),
        (5, 9, "Vehicle Details", "548235"),
        (10, 15, "Drivers Details", "BF8F00"),
        (16, 19, "Aramco ID Documents Details", "7030A0"),
        (20, 21, "Replaced Details", "C00000"),
    ]
    for c_start, c_end, label, color in groups:
        ws.merge_cells(start_row=2, start_column=c_start, end_row=2, end_column=c_end)
        cell = ws.cell(2, c_start, label)
        cell.fill = PatternFill("solid", fgColor=color)
        cell.font = hdr_font
        cell.alignment = center
        for col in range(c_start, c_end + 1):
            ws.cell(2, col).border = border
    ws.row_dimensions[2].height = 22

    # Row 3: Exact 21 Column Headers
    site_col_name = "Mobilization Site" if site_label == "BGCS-1" else "Registered station"
    driver_col_name = "Driver Name" if site_label == "BGCS-1" else "NAME"
    headers = [
        "Serial No", site_col_name, "Working Station", "Aramco Sticker Expiry",
        "Vehicle Type", "Plate Number", "Manufacturer", "Insurance Expiry", "Fahas Expiry",
        "Joining Date", driver_col_name, "Iqama Number", "Iqama Expiry", "Phone Number", "Driving License Expiry",
        "Agreement/Chamber", "TAR Documents", "Aramco ID", "Aramco ID Expiry Date",
        "Replaced Date", "Replaced Remarks",
    ]
    for idx, h in enumerate(headers, start=1):
        cell = ws.cell(3, idx, h)
        cell.fill = PatternFill("solid", fgColor="EDEDED")
        cell.font = sub_font
        cell.alignment = center
        cell.border = border
    ws.row_dimensions[3].height = 30

    if df.empty:
        return

    def _fmt_date(val: Any) -> Any:
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return None
        ts = pd.to_datetime(val, errors="coerce")
        if pd.isna(ts):
            return val
        return ts.date()

    # Order groups just like original Worksheet.xlsx: Pick-Up, Mini Bus, Large Bus
    vt_lower = df["Vehicle Type"].fillna("").str.lower()
    sections = [
        (None, df[~vt_lower.str.contains("bus|coast")]),
        ("Mini Bus", df[vt_lower.str.contains("coast|mini")]),
        ("Large Bus", df[vt_lower.str.contains("large")]),
    ]

    cur_row = 4
    for div_title, sub_df in sections:
        if sub_df.empty:
            continue
        if div_title:
            ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=21)
            dcell = ws.cell(cur_row, 1, div_title)
            dcell.fill = div_fill
            dcell.font = div_font
            dcell.alignment = left
            for c in range(1, 22):
                ws.cell(cur_row, c).border = border
                ws.cell(cur_row, c).fill = div_fill
            cur_row += 1

        for sn, (_, r) in enumerate(sub_df.iterrows(), start=1):
            vals = [
                sn,
                r.get("Site"),
                r.get("Working Station"),
                _fmt_date(r.get("Aramco Sticker Expiry")),
                r.get("Vehicle Type"),
                r.get("Plate Number"),
                r.get("Manufacturer"),
                _fmt_date(r.get("Insurance Expiry")),
                _fmt_date(r.get("Fahas Expiry")),
                _fmt_date(r.get("Joining Date")),
                r.get("Driver Name"),
                r.get("Iqama Number"),
                _fmt_date(r.get("Iqama Expiry")),
                r.get("Phone Number"),
                _fmt_date(r.get("Driving License Expiry")),
                r.get("Agreement/Chamber"),
                r.get("TAR Documents"),
                r.get("Aramco ID"),
                _fmt_date(r.get("Aramco ID Expiry Date")),
                _fmt_date(r.get("Replaced Date")),
                r.get("Replaced Remarks"),
            ]
            for c, val in enumerate(vals, start=1):
                cell = ws.cell(cur_row, c, val)
                cell.border = border
                cell.alignment = left if c in (11, 21) else center
                if isinstance(val, dt.date):
                    cell.number_format = "yyyy-mm-dd"
            cur_row += 1

    widths = [9, 14, 15, 16, 15, 13, 15, 14, 14, 13, 24, 14, 14, 14, 16, 16, 14, 12, 16, 14, 24]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A4"


def export_fleet_excel(
    active_df: pd.DataFrame,
    released_df: pd.DataFrame,
    alerts_df: pd.DataFrame,
    issues_df: pd.DataFrame,
    output: str | Path | io.BytesIO,
) -> None:
    """Exports exact original BGCS-1 / BGCS-3 / RELEASED layout + Summary, Alerts & Audit tabs."""
    wb = openpyxl.Workbook()
    # Sheet 1: BGCS-1
    ws1 = wb.active
    ws1.title = "BGCS-1"
    bgcs1_df = active_df[active_df["Site"] == "BGCS-1"] if not active_df.empty else pd.DataFrame()
    _write_bgcs_master_sheet(ws1, "BGCS-1", bgcs1_df)

    # Sheet 2: BGCS-3
    ws3 = wb.create_sheet("BGCS-3")
    bgcs3_df = active_df[active_df["Site"] == "BGCS-3"] if not active_df.empty else pd.DataFrame()
    _write_bgcs_master_sheet(ws3, "BGCS-3", bgcs3_df)

    # Sheet 3: RELEASED (exact clean format)
    ws_rel = wb.create_sheet("RELEASED")
    thin = Side(style="thin", color="888888")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws_rel.merge_cells("A1:H1")
    rt = ws_rel.cell(1, 1, "BGCS - 1&3 RELEASED DATA")
    rt.fill = PatternFill("solid", fgColor="1F4E78")
    rt.font = Font(color="FFFFFF", bold=True, size=14)
    rt.alignment = center
    rel_headers = ["Site", "Vehicle Type", "Plate Number", "Driver Name", "Iqama Number", "Joining Date", "Released Date", "Remarks"]
    for idx, h in enumerate(rel_headers, start=1):
        c = ws_rel.cell(2, idx, h)
        c.fill = PatternFill("solid", fgColor="EDEDED")
        c.font = Font(bold=True, size=10)
        c.alignment = center
        c.border = border
    if not released_df.empty:
        for r_idx, (_, r) in enumerate(released_df.iterrows(), start=3):
            vals = [
                r.get("Site"), r.get("Vehicle Type"), r.get("Plate Number"), r.get("Driver Name"),
                r.get("Iqama Number"),
                pd.to_datetime(r.get("Joining Date"), errors="coerce").date() if r.get("Joining Date") and not pd.isna(pd.to_datetime(r.get("Joining Date"), errors="coerce")) else None,
                pd.to_datetime(r.get("Released Date"), errors="coerce").date() if r.get("Released Date") and not pd.isna(pd.to_datetime(r.get("Released Date"), errors="coerce")) else None,
                r.get("Remarks"),
            ]
            for c_idx, val in enumerate(vals, start=1):
                cell = ws_rel.cell(r_idx, c_idx, val)
                cell.border = border
                cell.alignment = center
                if isinstance(val, dt.date):
                    cell.number_format = "yyyy-mm-dd"
    for i, w in enumerate([12, 16, 14, 24, 15, 14, 14, 26], start=1):
        ws_rel.column_dimensions[get_column_letter(i)].width = w
    ws_rel.freeze_panes = "A3"

    # Bonus Tabs: Summary, Compliance Alerts, Data Quality Audit
    def _add_df_sheet(title: str, df_tab: pd.DataFrame) -> None:
        ws = wb.create_sheet(title)
        if df_tab.empty:
            ws.cell(1, 1, "No records")
            return
        for c_idx, col_name in enumerate(df_tab.columns, start=1):
            hc = ws.cell(1, c_idx, col_name)
            hc.fill = PatternFill("solid", fgColor="1F4E78")
            hc.font = Font(color="FFFFFF", bold=True, size=10)
            hc.alignment = center
            hc.border = border
        for r_idx, (_, r) in enumerate(df_tab.iterrows(), start=2):
            for c_idx, col_name in enumerate(df_tab.columns, start=1):
                v = r[col_name]
                if isinstance(v, float) and pd.isna(v):
                    v = None
                cell = ws.cell(r_idx, c_idx, v)
                cell.border = border
                cell.alignment = center
        ws.freeze_panes = "A2"

    summary_df = pd.DataFrame([
        {"Metric": "Total Active Vehicles", "Value": len(active_df)},
        {"Metric": "Active Vehicles — BGCS-1", "Value": int((active_df["Site"] == "BGCS-1").sum()) if not active_df.empty else 0},
        {"Metric": "Active Vehicles — BGCS-3", "Value": int((active_df["Site"] == "BGCS-3").sum()) if not active_df.empty else 0},
        {"Metric": "Total Released Vehicles", "Value": len(released_df)},
        {"Metric": "Expired Documents", "Value": int((alerts_df["Status"] == "EXPIRED").sum()) if not alerts_df.empty else 0},
        {"Metric": "Expiring Soon Documents", "Value": int(alerts_df["Status"].str.startswith("Expiring Soon").sum()) if not alerts_df.empty else 0},
        {"Metric": "Suspicious Date Typos", "Value": int((alerts_df["Status"] == "Check Date Typo").sum()) if not alerts_df.empty else 0},
        {"Metric": "Data Quality Issues", "Value": len(issues_df)},
    ])
    _add_df_sheet("Summary", summary_df)
    _add_df_sheet("Compliance Alerts", alerts_df)
    _add_df_sheet("Data Quality Audit", issues_df)

    wb.save(output)


# ---------------------------------------------------------------------------
# 4. SECTION 2 — ATTENDANCE SUMMARY LOGIC (EXACT 2-ROW FORMAT)
# ---------------------------------------------------------------------------

def get_attendance_meta(db_path: Path = DB_PATH) -> dict[str, str]:
    defaults = {
        "title": "2026 - 11 - November- Attendance Summary",
        "contractor": "Al fainaq international contracting Est.",
        "contract_no": "SA02-HR-2025-030",
        "site": "GCP-3",
        "days_in_month": "30",
    }
    conn = get_conn(db_path)
    rows = conn.execute("SELECT key, value FROM attendance_meta").fetchall()
    conn.close()
    for k, v in rows:
        if v is not None:
            defaults[k] = v
    return defaults


def set_attendance_meta(meta: dict[str, str], db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    for k, v in meta.items():
        conn.execute(
            "INSERT INTO attendance_meta (key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
            (k, str(v)),
        )
    conn.commit()
    conn.close()


def parse_attendance_summary_excel(file_source: str | Path | io.BytesIO) -> Tuple[dict[str, str], list[dict[str, Any]]]:
    wb = openpyxl.load_workbook(file_source, data_only=True)
    sheet_name = "Attendance Summary" if "Attendance Summary" in wb.sheetnames else wb.sheetnames[-1]
    ws = wb[sheet_name]

    title = clean_text(ws.cell(1, 1).value) or "Attendance Summary"
    contractor_raw = clean_text(ws.cell(2, 1).value) or ""
    contractor = re.sub(r"^Contractor Name\s*[:：]\s*", "", contractor_raw, flags=re.I)
    contract_raw = clean_text(ws.cell(3, 1).value) or ""
    contract_no = re.sub(r"^Contract No\.?\s*[:：]\s*", "", contract_raw, flags=re.I)

    site = "GCP-3"
    for c in range(1, ws.max_column + 1):
        v = clean_text(ws.cell(3, c).value)
        if v and "site" in v.lower():
            site = re.sub(r"^Site\s*[:：]\s*", "", v, flags=re.I)
            break

    # Detect number of day columns (usually 30 or 31 starting at col 8 / H)
    day_cols: list[int] = []
    for c in range(8, ws.max_column + 1):
        h = ws.cell(4, c).value
        if isinstance(h, (int, float)) and 1 <= int(h) <= 31:
            day_cols.append(int(h))
    days_in_month = max(day_cols) if day_cols else 30

    employees: list[dict[str, Any]] = []
    for r in range(5, ws.max_row + 1, 2):
        name = clean_text(ws.cell(r, 2).value)
        if not name:
            continue
        sn_val = ws.cell(r, 1).value
        sn = int(sn_val) if isinstance(sn_val, (int, float)) else len(employees) + 1
        iqama_raw = ws.cell(r, 3).value
        iqama = clean_text(str(int(iqama_raw)) if isinstance(iqama_raw, float) and iqama_raw.is_integer() else iqama_raw) or ""
        position = clean_text(ws.cell(r, 4).value) or ""

        normal_days: dict[str, float] = {}
        ot_days: dict[str, float] = {}
        for d in range(1, days_in_month + 1):
            col = 7 + d
            nv = to_float_or_none(ws.cell(r, col).value)
            ov = to_float_or_none(ws.cell(r + 1, col).value) if r + 1 <= ws.max_row else None
            if nv is not None and nv != 0:
                normal_days[str(d)] = nv
            if ov is not None and ov != 0:
                ot_days[str(d)] = ov

        employees.append({
            "sn": sn,
            "name": name,
            "iqama": iqama,
            "position": position,
            "normal_days": normal_days,
            "ot_days": ot_days,
        })

    meta = {
        "title": title,
        "contractor": contractor,
        "contract_no": contract_no,
        "site": site,
        "days_in_month": str(days_in_month),
    }
    return meta, employees


def save_attendance_to_db(meta: dict[str, str], employees: list[dict[str, Any]], replace: bool = True, db_path: Path = DB_PATH) -> None:
    set_attendance_meta(meta, db_path)
    conn = get_conn(db_path)
    now_str = dt.datetime.now().strftime("%Y-%m-%d %H:%M")
    period = meta.get("title", "")
    if replace:
        conn.execute("DELETE FROM attendance_employees")
        next_sn = 1
    else:
        max_sn = conn.execute("SELECT COALESCE(MAX(sn), 0) FROM attendance_employees").fetchone()[0]
        next_sn = int(max_sn) + 1

    for emp in employees:
        sn = int(emp.get("sn") or next_sn) if replace else next_sn
        next_sn += 1
        conn.execute(
            """
            INSERT INTO attendance_employees (
                period_label, sn, name, iqama, position,
                normal_days_json, ot_days_json, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                period,
                sn,
                clean_text(emp.get("name")) or "",
                clean_text(emp.get("iqama")) or "",
                clean_text(emp.get("position")) or "",
                json.dumps(emp.get("normal_days") or {}),
                json.dumps(emp.get("ot_days") or {}),
                now_str,
            ),
        )
    conn.commit()
    conn.close()


def load_attendance_employees(db_path: Path = DB_PATH) -> list[dict[str, Any]]:
    conn = get_conn(db_path)
    rows = conn.execute(
        "SELECT id, sn, name, iqama, position, normal_days_json, ot_days_json FROM attendance_employees ORDER BY sn, id"
    ).fetchall()
    conn.close()
    result = []
    for r in rows:
        normal_days = json.loads(r[5]) if r[5] else {}
        ot_days = json.loads(r[6]) if r[6] else {}
        norm_sum = sum(float(v) for v in normal_days.values())
        ot_sum = sum(float(v) for v in ot_days.values())
        att_days = sum(1 for v in normal_days.values() if float(v) > 0)
        result.append({
            "id": r[0],
            "sn": r[1],
            "name": r[2],
            "iqama": r[3],
            "position": r[4],
            "normal_days": normal_days,
            "ot_days": ot_days,
            "normal_hours": round(norm_sum, 2),
            "ot_hours": round(ot_sum, 2),
            "total_hours": round(norm_sum + ot_sum, 2),
            "attendance_days": att_days,
        })
    return result


def update_attendance_employee(
    emp_id: int, name: str, iqama: str, position: str,
    normal_days: dict[str, float], ot_days: dict[str, float],
    db_path: Path = DB_PATH,
) -> None:
    conn = get_conn(db_path)
    conn.execute(
        """
        UPDATE attendance_employees
        SET name = ?, iqama = ?, position = ?, normal_days_json = ?, ot_days_json = ?, updated_at = ?
        WHERE id = ?
        """,
        (
            clean_text(name) or "",
            clean_text(iqama) or "",
            clean_text(position) or "",
            json.dumps(normal_days),
            json.dumps(ot_days),
            dt.datetime.now().strftime("%Y-%m-%d %H:%M"),
            int(emp_id),
        ),
    )
    conn.commit()
    conn.close()


def delete_attendance_employee(emp_id: int, db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    conn.execute("DELETE FROM attendance_employees WHERE id = ?", (int(emp_id),))
    conn.commit()
    conn.close()


def export_attendance_summary_excel(
    meta: dict[str, str],
    employees: list[dict[str, Any]],
    output: str | Path | io.BytesIO,
) -> None:
    """
    Exports EXACTLY your Attendance Summary template:
      Row 1: Title
      Row 2: Contractor Name
      Row 3: Contract No. | Site
      Row 4: Headers (SN, Name, IQAMA, Position, Total, Normal, OT, 1..N, Attendence Days)
      Rows 5+: 2 rows per employee with live =SUM and =COUNTIF formulas
    """
    days_n = int(meta.get("days_in_month") or 30)
    last_day_col = 7 + days_n
    last_day_letter = get_column_letter(last_day_col)
    att_days_col = last_day_col + 1

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Attendance Summary"

    thin = Side(style="thin", color="888888")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    title_font = Font(bold=True, size=14)
    ot_fill = PatternFill("solid", fgColor="F2F5F9")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # Row 1: Title
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=att_days_col)
    ws.cell(1, 1, meta.get("title", "Attendance Summary")).font = title_font
    ws.cell(1, 1).alignment = center

    # Row 2: Contractor
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=att_days_col)
    ws.cell(2, 1, f"Contractor Name：{meta.get('contractor', '')}").font = Font(bold=True, size=11)
    ws.cell(2, 1).alignment = left

    # Row 3: Contract No + Site
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=max(1, att_days_col - 4))
    ws.cell(3, 1, f"Contract No.：{meta.get('contract_no', '')}").font = Font(bold=True, size=10)
    ws.merge_cells(start_row=3, start_column=att_days_col - 3, end_row=3, end_column=att_days_col)
    ws.cell(3, att_days_col - 3, f"Site : {meta.get('site', '')}").font = Font(bold=True, size=10)
    ws.cell(3, att_days_col - 3).alignment = center

    # Row 4: Column headers
    headers = [
        "SN", "Name", "IQAMA/Passport\nNumber", "Position",
        "Total Attendance Hours", "Normal Working Hours", "Overtime\nHours",
    ] + [str(d) for d in range(1, days_n + 1)] + ["Attendence Days"]

    for idx, h in enumerate(headers, start=1):
        cell = ws.cell(4, idx, h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = center
        cell.border = border

    # Employee rows (2 rows per employee)
    cur_row = 5
    for idx, emp in enumerate(employees, start=1):
        r_norm = cur_row
        r_ot = cur_row + 1

        # Merge identifier & summary columns vertically across the 2 rows
        for col in (1, 2, 3, 4, 5, att_days_col):
            ws.merge_cells(start_row=r_norm, start_column=col, end_row=r_ot, end_column=col)

        ws.cell(r_norm, 1, idx)
        ws.cell(r_norm, 2, emp.get("name", ""))
        ws.cell(r_norm, 3, emp.get("iqama", ""))
        ws.cell(r_norm, 4, emp.get("position", ""))
        # Live formulas matching your exact template
        ws.cell(r_norm, 5, f"=SUM(F{r_norm}:G{r_ot})")
        ws.cell(r_norm, 6, f"=SUM(H{r_norm}:{last_day_letter}{r_norm})")
        ws.cell(r_norm, 7, f"=SUM(H{r_ot}:{last_day_letter}{r_ot})")
        ws.cell(r_norm, att_days_col, f'=COUNTIF(H{r_norm}:{last_day_letter}{r_norm},"<>")')

        norm_days = emp.get("normal_days") or {}
        ot_days = emp.get("ot_days") or {}
        for d in range(1, days_n + 1):
            col = 7 + d
            nv = norm_days.get(str(d))
            ov = ot_days.get(str(d))
            if nv is not None and float(nv) != 0:
                ws.cell(r_norm, col, float(nv))
            if ov is not None and float(ov) != 0:
                ws.cell(r_ot, col, float(ov))

        # Apply borders & alignment
        for c in range(1, att_days_col + 1):
            cn = ws.cell(r_norm, c)
            co = ws.cell(r_ot, c)
            cn.border = border
            co.border = border
            cn.alignment = left if c == 2 else center
            co.alignment = center
            if c >= 6 and c <= last_day_col:
                co.fill = ot_fill

        cur_row += 2

    # Column widths
    ws.column_dimensions["A"].width = 5
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 12
    ws.column_dimensions["F"].width = 12
    ws.column_dimensions["G"].width = 10
    for d in range(1, days_n + 1):
        ws.column_dimensions[get_column_letter(7 + d)].width = 5
    ws.column_dimensions[get_column_letter(att_days_col)].width = 12

    ws.freeze_panes = "H5"
    wb.save(output)


def extract_timesheet_from_pdf_with_gemini(
    file_bytes: bytes,
    api_key: str,
    days_in_month: int = 30,
    mime_type: str = "application/pdf",
) -> list[dict[str, Any]]:
    """
    Uses Google Gemini API (google-genai SDK) to extract employee attendance rows
    from any digital PDF, scanned PDF, or handwritten timesheet photo (JPG/PNG)
    into structured JSON.
    """
    from google import genai
    from google.genai import types

    client = genai.Client(api_key=api_key)
    prompt = f"""
Extract every employee's attendance data from this timesheet (PDF or photo, printed or handwritten).
Return ONLY valid JSON (no markdown fences, no commentary) as a JSON array of objects with this exact schema:
[
  {{
    "name": "Full Name",
    "iqama": "Iqama or Passport number as string",
    "position": "Job title",
    "normal_days": {{"1": 8, "2": 8}},
    "ot_days": {{"1": 2, "2": 3}}
  }}
]
Rules:
- Use day keys from "1" to "{days_in_month}" as strings.
- Omit days that are blank, absent, or 0.
- Numbers must be numeric (e.g. 8, 2.5, 11).
- If the timesheet lists only one row per employee with total hours per day, put up to 8 hours in normal_days and anything above 8 in ot_days.
- Read handwritten digits carefully; leave blank if truly illegible rather than guessing.
"""
    response = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=[
            types.Part.from_bytes(data=file_bytes, mime_type=mime_type),
            prompt,
        ],
    )
    raw = (response.text or "").strip()
    raw = re.sub(r"^```(?:json)?\s*|\s*```$", "", raw, flags=re.I | re.S).strip()
    data = json.loads(raw)
    cleaned: list[dict[str, Any]] = []
    for i, item in enumerate(data, start=1):
        cleaned.append({
            "sn": i,
            "name": clean_text(item.get("name")) or f"Employee {i}",
            "iqama": clean_text(item.get("iqama")) or "",
            "position": clean_text(item.get("position")) or "",
            "normal_days": {str(k): float(v) for k, v in (item.get("normal_days") or {}).items() if v is not None and float(v) != 0},
            "ot_days": {str(k): float(v) for k, v in (item.get("ot_days") or {}).items() if v is not None and float(v) != 0},
        })
    return cleaned


def parse_attendance_csv_text(csv_text: str) -> list[dict[str, Any]]:
    """
    Parses simple CSV rows pasted from Google AI Plus / Gemini or Microsoft 365 Copilot:
    Columns: Name, IQAMA, Position, Type (Normal or OT), 1, 2, 3, ..., 30/31
    """
    df = pd.read_csv(io.StringIO(csv_text.strip()))
    by_emp: dict[str, dict[str, Any]] = {}
    for _, row in df.iterrows():
        name = clean_text(row.iloc[0])
        if not name:
            continue
        iqama = clean_text(row.iloc[1]) if len(row) > 1 else ""
        pos = clean_text(row.iloc[2]) if len(row) > 2 else ""
        rtype = (clean_text(row.iloc[3]) or "normal").lower() if len(row) > 3 else "normal"
        key = f"{name}|{iqama}"
        if key not in by_emp:
            by_emp[key] = {"name": name, "iqama": iqama or "", "position": pos or "", "normal_days": {}, "ot_days": {}}
        target = by_emp[key]["ot_days"] if "ot" in rtype or "over" in rtype else by_emp[key]["normal_days"]
        for col in df.columns[4:]:
            m = re.search(r"\d+", str(col))
            if not m:
                continue
            val = to_float_or_none(row[col])
            if val is not None and val != 0:
                target[str(int(m.group()))] = val
    return list(by_emp.values())


# ---------------------------------------------------------------------------
# 4c. PROFESSIONAL UI THEME & COMPONENTS
# ---------------------------------------------------------------------------

def apply_professional_theme(st: Any) -> None:
    st.markdown(
        """
        <style>
        /* Global app canvas */
        .stApp {
            background-color: #F4F6FA;
            color: #0F172A;
        }
        .block-container {
            padding-top: 1.4rem;
            padding-bottom: 2.5rem;
            max-width: 1440px;
        }
        /* Hide default Streamlit footer and reduce top bar clutter */
        footer { visibility: hidden; }
        header[data-testid="stHeader"] {
            background: rgba(244, 246, 250, 0.85);
            backdrop-filter: blur(8px);
        }

        /* Executive dark navy sidebar */
        section[data-testid="stSidebar"] {
            background: linear-gradient(180deg, #0F172A 0%, #1E293B 100%);
            border-right: 1px solid rgba(255, 255, 255, 0.08);
        }
        section[data-testid="stSidebar"] * {
            color: #E2E8F0 !important;
        }
        section[data-testid="stSidebar"] hr {
            border-color: rgba(148, 163, 184, 0.22) !important;
        }
        section[data-testid="stSidebar"] input,
        section[data-testid="stSidebar"] select,
        section[data-testid="stSidebar"] [data-baseweb="input"] input {
            color: #0F172A !important;
            background-color: #F8FAFC !important;
        }
        section[data-testid="stSidebar"] [data-testid="stFileUploader"] section {
            background-color: rgba(255, 255, 255, 0.06) !important;
            border: 1px dashed rgba(148, 163, 184, 0.5) !important;
            border-radius: 10px !important;
        }
        section[data-testid="stSidebar"] [data-testid="stFileUploader"] button {
            background-color: #1E3A8A !important;
            color: #FFFFFF !important;
            border: 1px solid rgba(255, 255, 255, 0.2) !important;
            border-radius: 8px !important;
        }
        section[data-testid="stSidebar"] [data-testid="stDownloadButton"] button {
            background: linear-gradient(90deg, #0EA5E9 0%, #2563EB 100%) !important;
            color: #FFFFFF !important;
            border: none !important;
            border-radius: 10px !important;
            font-weight: 600 !important;
            box-shadow: 0 2px 8px rgba(37, 99, 235, 0.35);
        }
        section[data-testid="stSidebar"] [data-testid="stButton"] button {
            border-radius: 10px !important;
            font-weight: 600 !important;
        }
        section[data-testid="stSidebar"] [data-testid="stRadio"] > div {
            gap: 0.45rem;
        }
        section[data-testid="stSidebar"] [data-testid="stRadio"] label {
            background: rgba(255, 255, 255, 0.05);
            border: 1px solid rgba(148, 163, 184, 0.18);
            border-radius: 10px;
            padding: 0.55rem 0.75rem;
            width: 100%;
            transition: all 0.15s ease;
        }
        section[data-testid="stSidebar"] [data-testid="stRadio"] label:hover {
            background: rgba(59, 130, 246, 0.22);
            border-color: rgba(96, 165, 250, 0.5);
        }

        /* Brand card inside sidebar */
        .fsak-brand {
            padding: 0.9rem 0.95rem;
            border-radius: 14px;
            background: rgba(255, 255, 255, 0.06);
            border: 1px solid rgba(148, 163, 184, 0.18);
            margin-bottom: 1rem;
        }
        .fsak-brand-title {
            font-size: 1.15rem;
            font-weight: 700;
            letter-spacing: -0.02em;
            color: #FFFFFF !important;
            margin: 0;
        }
        .fsak-brand-sub {
            font-size: 0.76rem;
            color: #94A3B8 !important;
            margin: 0.2rem 0 0 0;
            text-transform: uppercase;
            letter-spacing: 0.08em;
        }

        /* Hero banner */
        .fsak-hero {
            background: linear-gradient(135deg, #0F172A 0%, #1E3A8A 62%, #2563EB 100%);
            border-radius: 16px;
            padding: 1.35rem 1.7rem;
            color: #FFFFFF;
            box-shadow: 0 10px 28px rgba(15, 23, 42, 0.14);
            margin-bottom: 1.15rem;
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
            gap: 1rem;
        }
        .fsak-hero-title {
            font-size: 1.6rem;
            font-weight: 700;
            letter-spacing: -0.025em;
            margin: 0;
            color: #FFFFFF;
        }
        .fsak-hero-sub {
            font-size: 0.9rem;
            color: #DBEAFE;
            margin: 0.3rem 0 0 0;
        }
        .fsak-badge-group {
            display: flex;
            gap: 0.5rem;
            flex-wrap: wrap;
        }
        .fsak-badge {
            background: rgba(255, 255, 255, 0.14);
            border: 1px solid rgba(255, 255, 255, 0.24);
            color: #F8FAFC;
            border-radius: 999px;
            padding: 0.32rem 0.85rem;
            font-size: 0.78rem;
            font-weight: 600;
        }

        /* Smart KPI Cards */
        .kpi-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(175px, 1fr));
            gap: 0.85rem;
            margin-bottom: 1.15rem;
        }
        .kpi-card {
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 14px;
            padding: 1rem 1.15rem;
            box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
            transition: transform 0.15s ease, box-shadow 0.15s ease;
        }
        .kpi-card:hover {
            transform: translateY(-2px);
            box-shadow: 0 8px 20px rgba(15, 23, 42, 0.08);
        }
        .kpi-blue { border-left: 4px solid #2563EB; }
        .kpi-red { border-left: 4px solid #DC2626; }
        .kpi-amber { border-left: 4px solid #D97706; }
        .kpi-purple { border-left: 4px solid #7C3AED; }
        .kpi-green { border-left: 4px solid #059669; }
        .kpi-slate { border-left: 4px solid #475569; }
        .kpi-label {
            font-size: 0.74rem;
            font-weight: 600;
            text-transform: uppercase;
            letter-spacing: 0.06em;
            color: #64748B;
            margin-bottom: 0.25rem;
        }
        .kpi-value {
            font-size: 1.7rem;
            font-weight: 700;
            color: #0F172A;
            line-height: 1.15;
            font-variant-numeric: tabular-nums;
        }
        .kpi-hint {
            font-size: 0.76rem;
            color: #94A3B8;
            margin-top: 0.25rem;
        }

        /* Modern segmented tabs */
        .stTabs [data-baseweb="tab-list"] {
            gap: 0.45rem;
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            padding: 0.4rem;
            border-radius: 12px;
            box-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
            flex-wrap: wrap;
        }
        .stTabs [data-baseweb="tab"] {
            height: 2.3rem;
            border-radius: 8px;
            padding: 0 0.95rem;
            font-weight: 600;
            font-size: 0.86rem;
            color: #475569;
            background: transparent;
            border: none;
        }
        .stTabs [aria-selected="true"] {
            background: #EFF6FF !important;
            color: #1D4ED8 !important;
            box-shadow: inset 0 0 0 1px #BFDBFE;
        }
        .stTabs [data-baseweb="tab-highlight"] {
            display: none;
        }

        /* Clean white card wrappers for forms and charts */
        div[data-testid="stForm"] {
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 14px;
            padding: 1.25rem 1.35rem;
            box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
        }
        div[data-testid="stDataFrame"] {
            background: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-radius: 12px;
            overflow: hidden;
        }
        button[kind="primary"] {
            border-radius: 10px !important;
            font-weight: 600 !important;
        }
        .section-card-title {
            font-size: 1rem;
            font-weight: 700;
            color: #0F172A;
            margin: 0.25rem 0 0.65rem 0;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_hero_banner(st: Any, title: str, subtitle: str, badges: list[str]) -> None:
    badge_html = "".join(f'<span class="fsak-badge">{b}</span>' for b in badges)
    st.markdown(
        f"""
        <div class="fsak-hero">
          <div>
            <p class="fsak-hero-title">{title}</p>
            <p class="fsak-hero-sub">{subtitle}</p>
          </div>
          <div class="fsak-badge-group">{badge_html}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_kpi_cards(st: Any, cards: list[tuple[str, str | int, str, str]]) -> None:
    """cards: list of (label, value, hint, color_class)"""
    html = ['<div class="kpi-grid">']
    for label, value, hint, color in cards:
        html.append(
            f'<div class="kpi-card {color}">'
            f'<div class="kpi-label">{label}</div>'
            f'<div class="kpi-value">{value}</div>'
            f'<div class="kpi-hint">{hint}</div>'
            f'</div>'
        )
    html.append("</div>")
    st.markdown("".join(html), unsafe_allow_html=True)


def _style_alert_status(val: Any) -> str:
    s = str(val or "")
    if s == "EXPIRED":
        return "background-color: #FEE2E2; color: #991B1B; font-weight: 600;"
    if s.startswith("Expiring Soon"):
        return "background-color: #FEF3C7; color: #92400E; font-weight: 600;"
    if "Typo" in s:
        return "background-color: #EDE9FE; color: #5B21B6; font-weight: 600;"
    return ""


# ---------------------------------------------------------------------------
# 5. UI — SECTION 1 (FLEET COMPLIANCE)
# ---------------------------------------------------------------------------

def render_fleet_section(st: Any, px: Any) -> None:
    with st.sidebar:
        st.divider()
        st.markdown("**📥 Fleet Excel Import**")
        uploaded = st.file_uploader("Upload Worksheet.xlsx", type=["xlsx"], key="fleet_xlsx")
        auto_fix = st.toggle("Auto-fix 19xx typos (1930 → 2030)", value=True)
        cy1, cy2 = st.columns(2)
        fix_min = cy1.number_input("From Year", 2005, 2040, 2015, 1, disabled=not auto_fix)
        fix_max = cy2.number_input("To Year", 2005, 2040, 2030, 1, disabled=not auto_fix)
        if fix_min > fix_max:
            fix_min, fix_max = fix_max, fix_min
        if uploaded is not None and st.button("Load / Replace Fleet Data", type="primary", use_container_width=True):
            act_imp, rel_imp = parse_fleet_excel(io.BytesIO(uploaded.getvalue()), auto_fix, int(fix_min), int(fix_max))
            save_fleet_to_db(act_imp, rel_imp)
            st.success(f"Loaded {len(act_imp)} active & {len(rel_imp)} released records!")
            st.rerun()
        ref_date = st.date_input("Reference Date", value=dt.date.today())
        warn_days = st.slider("Alert Window (Days)", 7, 90, 30, 1)

    if not db_has_fleet() and Path("Worksheet.xlsx").exists():
        a0, r0 = parse_fleet_excel("Worksheet.xlsx", auto_fix, int(fix_min), int(fix_max))
        save_fleet_to_db(a0, r0)

    active_df, released_df = load_fleet_from_db()
    alerts_df, issues_df = build_alerts_and_audit(active_df, ref_date, warn_days)

    with st.sidebar:
        buf = io.BytesIO()
        export_fleet_excel(active_df, released_df, alerts_df, issues_df, buf)
        st.download_button(
            "📥 Export Fleet Master Excel",
            buf.getvalue(),
            file_name=f"BGCS_Fleet_Master_{ref_date}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    bgcs1_cnt = int((active_df["Site"] == "BGCS-1").sum()) if not active_df.empty else 0
    bgcs3_cnt = int((active_df["Site"] == "BGCS-3").sum()) if not active_df.empty else 0
    exp_cnt = int((alerts_df["Status"] == "EXPIRED").sum()) if not alerts_df.empty else 0
    soon_cnt = int(alerts_df["Status"].str.startswith("Expiring Soon").sum()) if not alerts_df.empty else 0
    typo_cnt = int((alerts_df["Status"] == "Check Date Typo").sum()) if not alerts_df.empty else 0

    render_hero_banner(
        st,
        "🚚 Fleet Compliance Hub",
        "BGCS-1 & BGCS-3 master vehicle registry, document expiry tracking, and exact Worksheet.xlsx export.",
        [f"📅 {ref_date.strftime('%d %b %Y')}", f"BGCS-1: {bgcs1_cnt}", f"BGCS-3: {bgcs3_cnt}", f"Window: {warn_days}d"],
    )

    render_kpi_cards(
        st,
        [
            ("Active Vehicles", len(active_df), f"{bgcs1_cnt} BGCS-1 · {bgcs3_cnt} BGCS-3", "kpi-blue"),
            ("Expired Docs", exp_cnt, "Needs immediate renewal", "kpi-red"),
            (f"Expiring ≤ {warn_days}d", soon_cnt, "Upcoming renewals", "kpi-amber"),
            ("Check Date Typo", typo_cnt, "Verify century/year", "kpi-purple"),
            ("Released Vehicles", len(released_df), f"{len(issues_df)} audit notes", "kpi-green"),
        ],
    )

    t1, t2, t3, t4, t5, t6, t7 = st.tabs([
        "🚨 Alerts", "📋 Active Fleet", "📊 Analytics", "➕ Daily Entry", "✏️ Edit / Release", "📦 Released", "🛠️ Data Audit",
    ])

    with t1:
        if alerts_df.empty:
            st.info("No active alerts yet. Upload `Worksheet.xlsx` in the left sidebar to check compliance status.")
        else:
            fa1, fa2, fa3 = st.columns([1.2, 1, 1.2])
            status_opts = ["All"] + sorted(alerts_df["Status"].dropna().unique().tolist())
            site_opts = ["All"] + sorted(alerts_df["Site"].dropna().unique().tolist())
            doc_opts = ["All"] + sorted(alerts_df["Document"].dropna().unique().tolist())
            f_status = fa1.selectbox("Filter by Status", status_opts, key="al_status")
            f_site = fa2.selectbox("Filter by Site", site_opts, key="al_site")
            f_doc = fa3.selectbox("Filter by Document", doc_opts, key="al_doc")
            filtered_alerts = alerts_df.copy()
            if f_status != "All":
                filtered_alerts = filtered_alerts[filtered_alerts["Status"] == f_status]
            if f_site != "All":
                filtered_alerts = filtered_alerts[filtered_alerts["Site"] == f_site]
            if f_doc != "All":
                filtered_alerts = filtered_alerts[filtered_alerts["Document"] == f_doc]
            st.caption(f"Showing **{len(filtered_alerts)}** of **{len(alerts_df)}** compliance alerts.")
            try:
                styled = filtered_alerts.style.map(_style_alert_status, subset=["Status"])
                st.dataframe(styled, use_container_width=True, hide_index=True, height=460)
            except Exception:
                st.dataframe(filtered_alerts, use_container_width=True, hide_index=True, height=460)

    with t2:
        if active_df.empty:
            st.info("Upload `Worksheet.xlsx` in the left sidebar or add a vehicle in **➕ Daily Entry**.")
        else:
            s1, s2, s3 = st.columns([2, 1, 1.2])
            q = s1.text_input("Search Plate, Driver, or Iqama", placeholder="e.g. 1409 DGB, SHOAIB, 2500...")
            af_site = s2.selectbox("Site", ["All", "BGCS-1", "BGCS-3"], key="af_site")
            af_type = s3.selectbox("Vehicle Type", ["All"] + sorted(active_df["Vehicle Type"].dropna().unique().tolist()), key="af_type")
            v = active_df.copy()
            if af_site != "All":
                v = v[v["Site"] == af_site]
            if af_type != "All":
                v = v[v["Vehicle Type"] == af_type]
            if q:
                v = v[
                    v["Plate Number"].fillna("").str.contains(q, case=False)
                    | v["Driver Name"].fillna("").str.contains(q, case=False)
                    | v["Iqama Number"].fillna("").str.contains(q, case=False)
                ]
            st.caption(f"Showing **{len(v)}** of **{len(active_df)}** active vehicles.")
            st.dataframe(v.drop(columns=["ID"], errors="ignore"), use_container_width=True, hide_index=True, height=480)

    with t3:
        if active_df.empty:
            st.info("Upload `Worksheet.xlsx` to view fleet charts and compliance analytics.")
        else:
            palette = ["#1D4ED8", "#0EA5E9", "#059669", "#D97706", "#7C3AED"]
            ca, cb = st.columns(2)
            fig1 = px.histogram(
                active_df, x="Site", color="Vehicle Type", barmode="group",
                title="Fleet Distribution by Site & Vehicle Type",
                color_discrete_sequence=palette,
            )
            fig1.update_layout(paper_bgcolor="white", plot_bgcolor="white", margin=dict(t=48, l=20, r=20, b=20))
            ca.plotly_chart(fig1, use_container_width=True)

            if not alerts_df.empty:
                st_counts = alerts_df["Status"].value_counts().reset_index()
                st_counts.columns = ["Status", "Count"]
                fig2 = px.pie(
                    st_counts, names="Status", values="Count", hole=0.52,
                    title="Compliance Alert Breakdown",
                    color="Status",
                    color_discrete_map={
                        "EXPIRED": "#DC2626",
                        "Check Date Typo": "#7C3AED",
                    },
                    color_discrete_sequence=["#D97706", "#2563EB", "#059669"],
                )
                fig2.update_layout(paper_bgcolor="white", margin=dict(t=48, l=20, r=20, b=20))
                cb.plotly_chart(fig2, use_container_width=True)

            mfg = active_df["Manufacturer"].fillna("Unknown").value_counts().reset_index()
            mfg.columns = ["Manufacturer", "Count"]
            fig3 = px.bar(
                mfg, x="Manufacturer", y="Count", text="Count",
                title="Active Vehicles by Manufacturer",
                color_discrete_sequence=["#1E3A8A"],
            )
            fig3.update_traces(textposition="outside")
            fig3.update_layout(paper_bgcolor="white", plot_bgcolor="white", margin=dict(t=48, l=20, r=20, b=20))
            st.plotly_chart(fig3, use_container_width=True)

    with t4:
        st.markdown('<p class="section-card-title">Add New Vehicle & Driver Record</p>', unsafe_allow_html=True)
        with st.form("add_vehicle", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            with c1:
                site = st.selectbox("Site *", ["BGCS-1", "BGCS-3"])
                working_station = st.text_input("Working Station")
                vehicle_type = st.selectbox("Vehicle Type *", ["Pick-Up", "Coastor minibus", "Large Bus"])
                plate_number = st.text_input("Plate Number *")
                manufacturer = st.selectbox("Manufacturer", ["TOYOTA", "ISUZU", "MITSUBISHI", "CHANGAN", "GREAT WALL", "KINGLONG", "YUTONG", "ASHOK LEYLAND", "OTHER"])
                aramco_sticker = st.date_input("Aramco Sticker Expiry", value=None)
            with c2:
                driver_name = st.text_input("Driver Name *")
                iqama_number = st.text_input("Iqama Number (10 digits)")
                phone_number = st.text_input("Phone Number")
                joining_date = st.date_input("Joining Date", value=dt.date.today())
                aramco_id = st.text_input("Aramco ID")
                aramco_id_exp = st.date_input("Aramco ID Expiry Date", value=None)
            with c3:
                ins_exp = st.date_input("Insurance Expiry", value=None)
                fahas_exp = st.date_input("Fahas Expiry", value=None)
                iqama_exp = st.date_input("Iqama Expiry", value=None)
                lic_exp = st.date_input("Driving License Expiry", value=None)
                agreement = st.text_input("Agreement / Chamber")
                tar_docs = st.text_input("TAR Documents")
            if st.form_submit_button("💾 Save New Entry", type="primary"):
                if not clean_text(plate_number) or not clean_text(driver_name):
                    st.error("Plate Number and Driver Name are required.")
                else:
                    insert_active_record({
                        "Site": site, "Working Station": working_station, "Vehicle Type": vehicle_type,
                        "Plate Number": plate_number.upper(), "Manufacturer": manufacturer,
                        "Driver Name": driver_name.upper(), "Iqama Number": iqama_number,
                        "Phone Number": phone_number, "Joining Date": joining_date,
                        "Insurance Expiry": ins_exp, "Fahas Expiry": fahas_exp,
                        "Iqama Expiry": iqama_exp, "Driving License Expiry": lic_exp,
                        "Aramco Sticker Expiry": aramco_sticker, "Aramco ID": aramco_id,
                        "Aramco ID Expiry Date": aramco_id_exp, "Agreement/Chamber": agreement,
                        "TAR Documents": tar_docs,
                    })
                    st.success(f"Saved {plate_number.upper()} — {driver_name.upper()}!")
                    st.rerun()

    with t5:
        if active_df.empty:
            st.info("Upload `Worksheet.xlsx` in the left sidebar or add a vehicle in **➕ Daily Entry**.")
        else:
            opts = {f"[{r['ID']}] {r['Site']} | {r['Plate Number']} | {r['Driver Name'] or 'NO DRIVER'}": int(r["ID"]) for _, r in active_df.iterrows()}
            sel_id = opts[st.selectbox("Select Vehicle / Driver", list(opts.keys()))]
            rec = active_df[active_df["ID"] == sel_id].iloc[0]
            with st.form("edit_vehicle"):
                c1, c2, c3 = st.columns(3)
                with c1:
                    s_opts = ["BGCS-1", "BGCS-3"]
                    e_site = st.selectbox("Site", s_opts, index=s_opts.index(rec["Site"]) if rec["Site"] in s_opts else 0)
                    e_station = st.text_input("Working Station", value=rec["Working Station"] or "")
                    v_opts = ["Pick-Up", "Coastor minibus", "Large Bus"]
                    e_vtype = st.selectbox("Vehicle Type", v_opts, index=v_opts.index(rec["Vehicle Type"]) if rec["Vehicle Type"] in v_opts else 0)
                    e_plate = st.text_input("Plate Number", value=rec["Plate Number"] or "")
                    e_mfg = st.text_input("Manufacturer", value=rec["Manufacturer"] or "")
                    e_sticker = st.date_input("Aramco Sticker Expiry", value=from_iso_date(rec["Aramco Sticker Expiry"]))
                with c2:
                    e_driver = st.text_input("Driver Name", value=rec["Driver Name"] or "")
                    e_iqama = st.text_input("Iqama Number", value=rec["Iqama Number"] or "")
                    e_phone = st.text_input("Phone Number", value=rec["Phone Number"] or "")
                    e_join = st.date_input("Joining Date", value=from_iso_date(rec["Joining Date"]))
                    e_aramco_id = st.text_input("Aramco ID", value=rec["Aramco ID"] or "")
                    e_aramco_exp = st.date_input("Aramco ID Expiry Date", value=from_iso_date(rec["Aramco ID Expiry Date"]))
                with c3:
                    e_ins = st.date_input("Insurance Expiry", value=from_iso_date(rec["Insurance Expiry"]))
                    e_fahas = st.date_input("Fahas Expiry", value=from_iso_date(rec["Fahas Expiry"]))
                    e_iqama_exp = st.date_input("Iqama Expiry", value=from_iso_date(rec["Iqama Expiry"]))
                    e_lic_exp = st.date_input("Driving License Expiry", value=from_iso_date(rec["Driving License Expiry"]))
                    e_rep_date = st.date_input("Replaced Date", value=from_iso_date(rec["Replaced Date"]))
                    e_rep_rem = st.text_input("Replaced Remarks", value=rec["Replaced Remarks"] or "")
                if st.form_submit_button("💾 Save Changes", type="primary"):
                    update_active_record(sel_id, {
                        "Site": e_site, "Working Station": e_station, "Vehicle Type": e_vtype,
                        "Plate Number": e_plate.upper(), "Manufacturer": e_mfg,
                        "Driver Name": e_driver.upper(), "Iqama Number": e_iqama,
                        "Phone Number": e_phone, "Joining Date": e_join,
                        "Insurance Expiry": e_ins, "Fahas Expiry": e_fahas,
                        "Iqama Expiry": e_iqama_exp, "Driving License Expiry": e_lic_exp,
                        "Aramco Sticker Expiry": e_sticker, "Aramco ID": e_aramco_id,
                        "Aramco ID Expiry Date": e_aramco_exp, "Agreement/Chamber": rec["Agreement/Chamber"],
                        "TAR Documents": rec["TAR Documents"], "Replaced Date": e_rep_date,
                        "Replaced Remarks": e_rep_rem,
                    })
                    st.success(f"Updated {e_plate.upper()}!")
                    st.rerun()
            st.divider()
            r1, r2 = st.columns([1, 2])
            rel_d = r1.date_input("Release Date", value=dt.date.today())
            rel_r = r2.text_input("Release Remarks")
            if st.button("📦 Move to Released"):
                release_active_record(sel_id, rel_d, rel_r)
                st.success(f"Moved {rec['Plate Number']} to RELEASED.")
                st.rerun()

    with t6:
        st.caption(f"Total released vehicles: **{len(released_df)}**")
        st.dataframe(released_df.drop(columns=["ID"], errors="ignore"), use_container_width=True, hide_index=True, height=440)

    with t7:
        st.caption(f"Automated data quality checks found **{len(issues_df)}** item(s) to review.")
        st.dataframe(issues_df, use_container_width=True, hide_index=True, height=440)


# ---------------------------------------------------------------------------
# 6. UI — SECTION 2 (ATTENDANCE SUMMARY + AI PDF/PHOTO EXTRACTOR)
# ---------------------------------------------------------------------------

def render_attendance_section(st: Any) -> None:
    meta = get_attendance_meta()
    employees = load_attendance_employees()

    with st.sidebar:
        st.divider()
        st.markdown("**📥 Attendance Excel Import**")
        att_xlsx = st.file_uploader("Upload Attendance Summary (.xlsx)", type=["xlsx"], key="att_xlsx")
        if att_xlsx is not None and st.button("Load Attendance Excel", type="primary", use_container_width=True):
            imp_meta, imp_emps = parse_attendance_summary_excel(io.BytesIO(att_xlsx.getvalue()))
            save_attendance_to_db(imp_meta, imp_emps, replace=True)
            st.success(f"Loaded {len(imp_emps)} employees!")
            st.rerun()

        st.divider()
        exp_buf = io.BytesIO()
        export_attendance_summary_excel(meta, employees, exp_buf)
        st.download_button(
            "📥 Export Attendance Summary (.xlsx)",
            exp_buf.getvalue(),
            file_name=f"Attendance_Summary_{meta.get('site', 'GCP-3')}_{dt.date.today()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    total_norm = sum(e["normal_hours"] for e in employees)
    total_ot = sum(e["ot_hours"] for e in employees)
    total_hrs = total_norm + total_ot

    render_hero_banner(
        st,
        "🗓️ Attendance Summary Studio",
        "Exact 2-row-per-employee format (Normal + OT Hours) with live Excel =SUM / =COUNTIF formulas and AI timesheet capture.",
        [f"Site: {meta.get('site', 'GCP-3')}", f"Contract: {meta.get('contract_no', 'N/A')}", f"Days: {meta.get('days_in_month', '30')}"],
    )

    render_kpi_cards(
        st,
        [
            ("Employees", len(employees), "Active on timesheet", "kpi-blue"),
            ("Normal Hours", f"{total_norm:,.1f}", "Regular working hours", "kpi-green"),
            ("Overtime Hours", f"{total_ot:,.1f}", "Extra hours recorded", "kpi-purple"),
            ("Total Hours", f"{total_hrs:,.1f}", "Normal + Overtime", "kpi-slate"),
        ],
    )

    t_summary, t_ai, t_paste, t_add, t_meta = st.tabs([
        "📋 Attendance Grid",
        "🤖 AI Extractor (PDF / Photo)",
        "📎 Paste CSV",
        "➕ Add / Edit Employee",
        "⚙️ Sheet Settings",
    ])

    with t_summary:
        if not employees:
            st.info("Upload `Attendance Summary-NOV-2026- GCP-3 .xlsx` in the left sidebar, or extract from a PDF / photo using **🤖 AI Extractor**.")
        else:
            eq = st.text_input("Search Employee Name, IQAMA, or Position", placeholder="e.g. Ali, Safety officer, 2500...")
            rows = [
                {
                    "SN": e["sn"],
                    "Name": e["name"],
                    "IQAMA/Passport": e["iqama"],
                    "Position": e["position"],
                    "Total Hours": e["total_hours"],
                    "Normal Hours": e["normal_hours"],
                    "OT Hours": e["ot_hours"],
                    "Attendance Days": e["attendance_days"],
                }
                for e in employees
            ]
            att_df = pd.DataFrame(rows)
            if eq:
                att_df = att_df[
                    att_df["Name"].fillna("").str.contains(eq, case=False)
                    | att_df["IQAMA/Passport"].fillna("").str.contains(eq, case=False)
                    | att_df["Position"].fillna("").str.contains(eq, case=False)
                ]
            st.caption(f"Showing **{len(att_df)}** of **{len(employees)}** employees.")
            st.dataframe(att_df, use_container_width=True, hide_index=True, height=460)

    with t_ai:
        st.markdown('<p class="section-card-title">Extract Raw Timesheet PDF or Handwritten Photo with Gemini AI</p>', unsafe_allow_html=True)
        st.caption("Supports **PDF, JPG, JPEG, and PNG** (digital or handwritten). Uses a free-tier key from **Google AI Studio** (`aistudio.google.com/apikey`). Never share or commit your API key to GitHub.")

        default_key = os.getenv("GEMINI_API_KEY", "")
        try:
            default_key = st.secrets.get("GEMINI_API_KEY", default_key)
        except Exception:
            pass
        api_key = st.text_input("Gemini API Key", value=default_key, type="password", help="Get a free key at aistudio.google.com")
        raw_file = st.file_uploader(
            "Upload Raw Timesheet (PDF, JPG, JPEG, or PNG)",
            type=["pdf", "jpg", "jpeg", "png"],
            key="att_raw_file",
        )
        days_n = int(meta.get("days_in_month") or 30)

        if raw_file is not None:
            ext = Path(raw_file.name).suffix.lower()
            if ext in (".jpg", ".jpeg", ".png"):
                mime_type = "image/png" if ext == ".png" else "image/jpeg"
                with st.expander("Preview uploaded timesheet photo", expanded=True):
                    st.image(raw_file.getvalue(), use_container_width=True)
            else:
                mime_type = "application/pdf"

            if st.button("✨ Extract Data with AI", type="primary"):
                if not api_key:
                    st.error("Please enter your Gemini API Key first (or use the **Paste CSV** tab with Google AI Plus / Microsoft 365).")
                else:
                    with st.spinner("Reading timesheet with Gemini AI..."):
                        try:
                            extracted = extract_timesheet_from_pdf_with_gemini(raw_file.getvalue(), api_key, days_n, mime_type=mime_type)
                            st.session_state["pdf_preview"] = extracted
                            st.success(f"Extracted {len(extracted)} employee(s)! Double-check handwritten numbers below, then click Save.")
                        except Exception as e:
                            st.error(f"Extraction failed: {e}")

        if "pdf_preview" in st.session_state and st.session_state["pdf_preview"]:
            preview_list = st.session_state["pdf_preview"]
            preview_rows = [
                {
                    "Name": p["name"], "IQAMA": p["iqama"], "Position": p["position"],
                    "Normal Hours": sum(p["normal_days"].values()),
                    "OT Hours": sum(p["ot_days"].values()),
                    "Days Recorded": len(p["normal_days"]),
                }
                for p in preview_list
            ]
            st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True)
            mode = st.radio("Save Mode", ["Append to existing employees", "Replace entire sheet"], horizontal=True)
            if st.button("💾 Save Extracted Data to Attendance Summary", type="primary"):
                save_attendance_to_db(meta, preview_list, replace=(mode == "Replace entire sheet"))
                del st.session_state["pdf_preview"]
                st.success("Saved to Attendance Summary database!")
                st.rerun()

    with t_paste:
        st.markdown('<p class="section-card-title">No API Key? Paste CSV from Google AI Plus or Microsoft 365 Copilot</p>', unsafe_allow_html=True)
        st.caption("Upload your PDF/JPG into Gemini (Google AI Plus) or M365 Copilot and ask it to output CSV with columns: `Name,IQAMA,Position,Type,1,2,3,...,30` (where Type is `Normal` or `OT`).")
        sample = "Name,IQAMA,Position,Type,1,2,3\nAli Khan,2500000001,Safety officer,Normal,8,8,8\nAli Khan,2500000001,Safety officer,OT,2,3,2"
        csv_input = st.text_area("Paste CSV rows here", height=160, placeholder=sample)
        paste_mode = st.radio("Import Mode", ["Append to existing employees", "Replace entire sheet"], horizontal=True, key="paste_mode")
        if st.button("💾 Import Pasted CSV", type="primary"):
            if not csv_input.strip():
                st.error("Please paste CSV rows first.")
            else:
                try:
                    parsed = parse_attendance_csv_text(csv_input)
                    save_attendance_to_db(meta, parsed, replace=(paste_mode == "Replace entire sheet"))
                    st.success(f"Imported {len(parsed)} employee(s)!")
                    st.rerun()
                except Exception as e:
                    st.error(f"Could not parse CSV: {e}")

    with t_add:
        st.markdown('<p class="section-card-title">Add New Employee Manually</p>', unsafe_allow_html=True)
        days_n = int(meta.get("days_in_month") or 30)
        with st.form("add_emp_form", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            e_name = c1.text_input("Employee Name *")
            e_iqama = c2.text_input("IQAMA / Passport Number")
            e_pos = c3.text_input("Position (e.g. Safety officer, WPR)")
            default_n = c1.number_input("Default Normal Hours/Day", 0.0, 12.0, 8.0, 0.5)
            default_ot = c2.number_input("Default OT Hours/Day", 0.0, 16.0, 2.0, 0.5)
            fill_days = c3.number_input("Apply to Days 1 through:", 1, days_n, days_n, 1)
            if st.form_submit_button("💾 Add Employee", type="primary"):
                if not clean_text(e_name):
                    st.error("Employee Name is required.")
                else:
                    nd = {str(d): default_n for d in range(1, int(fill_days) + 1) if default_n > 0}
                    od = {str(d): default_ot for d in range(1, int(fill_days) + 1) if default_ot > 0}
                    save_attendance_to_db(meta, [{"name": e_name, "iqama": e_iqama, "position": e_pos, "normal_days": nd, "ot_days": od}], replace=False)
                    st.success(f"Added {e_name}!")
                    st.rerun()

        if employees:
            st.divider()
            st.markdown('<p class="section-card-title">Edit / Delete Employee Daily Hours</p>', unsafe_allow_html=True)
            opts = {f"#{e['sn']} — {e['name']} ({e['iqama']})": e for e in employees}
            chosen = opts[st.selectbox("Choose Employee", list(opts.keys()))]
            grid_df = pd.DataFrame([
                {"Type": "Normal", **{str(d): chosen["normal_days"].get(str(d), 0.0) for d in range(1, days_n + 1)}},
                {"Type": "OT", **{str(d): chosen["ot_days"].get(str(d), 0.0) for d in range(1, days_n + 1)}},
            ])
            edited = st.data_editor(grid_df, hide_index=True, use_container_width=True, key=f"ed_{chosen['id']}")
            b1, b2 = st.columns([1, 4])
            if b1.button("💾 Save Hours", type="primary"):
                new_n = {str(d): float(edited.iloc[0][str(d)]) for d in range(1, days_n + 1) if float(edited.iloc[0][str(d)] or 0) != 0}
                new_o = {str(d): float(edited.iloc[1][str(d)]) for d in range(1, days_n + 1) if float(edited.iloc[1][str(d)] or 0) != 0}
                update_attendance_employee(chosen["id"], chosen["name"], chosen["iqama"], chosen["position"], new_n, new_o)
                st.success(f"Updated hours for {chosen['name']}!")
                st.rerun()
            if b2.button("🗑️ Delete Employee"):
                delete_attendance_employee(chosen["id"])
                st.success(f"Deleted {chosen['name']}.")
                st.rerun()

    with t_meta:
        st.markdown('<p class="section-card-title">Attendance Summary Sheet Header Settings</p>', unsafe_allow_html=True)
        with st.form("meta_form"):
            m_title = st.text_input("Row 1 Title", value=meta.get("title", ""))
            m_cont = st.text_input("Contractor Name", value=meta.get("contractor", ""))
            c1, c2, c3 = st.columns(3)
            m_no = c1.text_input("Contract No.", value=meta.get("contract_no", ""))
            m_site = c2.text_input("Site", value=meta.get("site", "GCP-3"))
            m_days = c3.selectbox("Days in Month", ["28", "29", "30", "31"], index=["28", "29", "30", "31"].index(str(meta.get("days_in_month", "30"))))
            if st.form_submit_button("💾 Save Header Settings", type="primary"):
                set_attendance_meta({"title": m_title, "contractor": m_cont, "contract_no": m_no, "site": m_site, "days_in_month": m_days})
                st.success("Header settings updated!")
                st.rerun()


# ---------------------------------------------------------------------------
# 7. MAIN ROUTER
# ---------------------------------------------------------------------------

def run_streamlit_app() -> None:
    import plotly.express as px
    import streamlit as st

    st.set_page_config(page_title="FSAK Operations Software", page_icon="🏢", layout="wide")
    apply_professional_theme(st)

    with st.sidebar:
        st.markdown(
            """
            <div class="fsak-brand">
              <p class="fsak-brand-title">🏢 FSAK Operations</p>
              <p class="fsak-brand-sub">Management Suite</p>
            </div>
            """,
            unsafe_allow_html=True,
        )
        section = st.radio(
            "Workspace",
            [
                "🚚 1. Fleet Compliance",
                "🗓️ 2. Attendance Summary",
            ],
            label_visibility="collapsed",
        )

    if section == "🚚 1. Fleet Compliance":
        render_fleet_section(st, px)
    else:
        render_attendance_section(st)

    with st.sidebar:
        st.divider()
        if DB_PATH.exists():
            st.download_button(
                "💾 Backup Database (.db)",
                DB_PATH.read_bytes(),
                file_name=f"fsak_backup_{dt.date.today()}.db",
                mime="application/octet-stream",
                use_container_width=True,
            )


def is_running_in_streamlit() -> bool:
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        return get_script_run_ctx() is not None
    except Exception:
        return False


if __name__ == "__main__":
    if is_running_in_streamlit():
        run_streamlit_app()
    else:
        input_file = sys.argv[1] if len(sys.argv) > 1 else "Worksheet.xlsx"
        output_file = sys.argv[2] if len(sys.argv) > 2 else "Fleet_Compliance_Report.xlsx"
        a_df, r_df = parse_fleet_excel(input_file, True, 2015, 2030)
        al_df, is_df = build_alerts_and_audit(a_df, dt.date.today(), 30)
        export_fleet_excel(a_df, r_df, al_df, is_df, output_file)
        print(f"Done! Report saved to: {output_file}")
