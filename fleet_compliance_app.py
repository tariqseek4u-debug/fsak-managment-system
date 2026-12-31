"""
FSAK Operations Software — Core 5-Section Edition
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

  Section 3: 🏛️ Government Documents (Private Excel import — Saudi Gov certificates & renewals)

  Section 4: 📜 ISO, QHSE & Contracts (Private Excel import — certs, audits, contracts, POs & PDF preview)
  Section 5: 👷 Manpower & Executive P&L (Full cross-linked roster, payroll, Partner BL/M, ID expiry & formula-exact export)

Run locally:
  pip install -r requirements.txt
  streamlit run fleet_compliance_app.py
"""

from __future__ import annotations

import base64
import datetime as dt
import html as html_lib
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
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS gov_documents (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            doc_category TEXT,
            document_name TEXT,
            issuing_authority TEXT,
            document_number TEXT,
            secondary_ref TEXT,
            issue_date TEXT,
            expiry_date TEXT,
            expiry_type TEXT,
            drive_file_name TEXT,
            drive_folder_link TEXT,
            notes TEXT,
            updated_at TEXT
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS iso_qhse_docs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            standard_code TEXT,
            certificate_name TEXT,
            certifying_body TEXT,
            cert_number TEXT,
            issue_date TEXT,
            expiry_date TEXT,
            next_audit_date TEXT,
            drive_file_name TEXT,
            drive_folder_link TEXT,
            local_file_path TEXT,
            notes TEXT,
            updated_at TEXT
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS contracts_pos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            contract_type TEXT,
            reference_no TEXT,
            client_name TEXT,
            project_site TEXT,
            scope_summary TEXT,
            contract_value_sar REAL,
            start_date TEXT,
            expiry_date TEXT,
            status_override TEXT,
            drive_file_name TEXT,
            drive_folder_link TEXT,
            local_file_path TEXT,
            notes TEXT,
            updated_at TEXT
        )
        """
    )
    # Safe auto-migration for existing DBs
    gov_cols = {r[1] for r in conn.execute("PRAGMA table_info(gov_documents)").fetchall()}
    if "local_file_path" not in gov_cols:
        conn.execute("ALTER TABLE gov_documents ADD COLUMN local_file_path TEXT")
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS mp_workers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sno INTEGER,
            worker_name TEXT,
            station TEXT,
            designation TEXT,
            owner TEXT,
            badge_id TEXT,
            iqama_no TEXT,
            join_date TEXT,
            old_rate REAL,
            new_rate REAL,
            hist_hrs REAL,
            hist_pay REAL,
            aug_hrs REAL,
            sep_hrs REAL,
            oct_hrs REAL,
            nov_hrs REAL,
            updated_at TEXT
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS mp_pnl_inputs (
            month_name TEXT PRIMARY KEY,
            bgcs1_gross REAL,
            bgcs3_gross REAL,
            partner_az REAL,
            orig_payroll_check REAL
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS mp_partner_bl (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sno INTEGER,
            worker_name TEXT,
            po_rate REAL,
            worker_rate REAL,
            may_hrs REAL,
            jun_hrs REAL,
            jul_hrs REAL,
            aug_hrs REAL,
            sep_hrs REAL,
            oct_hrs REAL,
            nov_hrs REAL
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS mp_partner_m (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sno INTEGER,
            worker_name TEXT,
            po_rate REAL,
            worker_rate REAL,
            may_hrs REAL,
            jun_hrs REAL,
            jul_hrs REAL,
            aug_hrs REAL,
            sep_hrs REAL,
            oct_hrs REAL,
            nov_hrs REAL
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS mp_id_expiry (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sno INTEGER,
            station TEXT,
            worker_name TEXT,
            badge_id TEXT,
            expiry_date TEXT
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS mp_meta (
            key TEXT PRIMARY KEY,
            value TEXT
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS soa_invoices (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            site TEXT NOT NULL,
            seq_no INTEGER,
            period_label TEXT,
            invoice_no TEXT,
            amount_excl_vat REAL DEFAULT 0.0,
            vat_amount REAL DEFAULT 0.0,
            total_incl_vat REAL DEFAULT 0.0,
            status TEXT DEFAULT 'Open',
            status_note TEXT,
            remaining_excl_vat REAL DEFAULT 0.0,
            remarks TEXT,
            updated_at TEXT
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS soa_debits (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            site TEXT NOT NULL,
            seq_no INTEGER,
            debit_date TEXT,
            debit_excl_vat REAL DEFAULT 0.0,
            vat_amount REAL DEFAULT 0.0,
            total_incl_vat REAL DEFAULT 0.0,
            reference TEXT,
            remarks TEXT,
            updated_at TEXT
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS emp_compliance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            emp_id TEXT,
            full_name TEXT NOT NULL,
            category TEXT,
            designation TEXT,
            status TEXT DEFAULT 'Active',
            site TEXT,
            iqama_no TEXT,
            iqama_expiry TEXT,
            aramco_id TEXT,
            aramco_expiry TEXT,
            license_expiry TEXT,
            vehicle_no TEXT,
            vehicle_type TEXT,
            phone TEXT,
            email TEXT,
            nationality TEXT,
            join_date TEXT,
            release_date TEXT,
            rate TEXT,
            source_flag TEXT,
            updated_at TEXT
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS pms_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tab_ref TEXT,
            plate_no TEXT,
            driver_name TEXT,
            vehicle_type TEXT,
            site TEXT,
            maint_date TEXT,
            km_record INTEGER,
            km_raw TEXT,
            mechanic_name TEXT,
            sign_date TEXT,
            items_done INTEGER DEFAULT 0,
            checklist_json TEXT,
            data_flag TEXT,
            remarks TEXT,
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



# ---------------------------------------------------------------------------
# 4B. SECTION 3 — SAUDI GOVERNMENT DOCUMENTS LOGIC
# ---------------------------------------------------------------------------

GOV_DOC_CATEGORIES = [
    "Company Registration & Governance",
    "Tax & Zakat",
    "Chamber & National Address",
    "Labor, Saudization & Social Insurance",
    "Transport & Fleet Permits",
    "Municipal & Civil Safety",
    "Contractor Classification & Investment",
    "Other Government Permit",
]

GOV_EXPIRY_TYPES = [
    "Fixed Expiry Date",
    "Permanent / Active (Annual Confirmation)",
    "Snapshot / Report",
    "Missing / To Upload",
]

GOV_DOC_COLUMNS = [
    "Category",
    "Document Name",
    "Issuing Authority",
    "Document / Cert No.",
    "Secondary Ref / ID",
    "Issue Date",
    "Expiry Date",
    "Expiry Type",
    "Drive File Name",
    "Drive Folder / Link",
    "Notes",
]


def compute_gov_doc_status(
    expiry_iso: str | None,
    expiry_type: str | None,
    as_of_date: dt.date,
    warn_days: int = 90,
) -> Tuple[str, int | None]:
    etype = (clean_text(expiry_type) or "Fixed Expiry Date").strip()
    if etype == "Missing / To Upload":
        return "MISSING / TO UPLOAD", None
    if etype == "Permanent / Active (Annual Confirmation)":
        return "ACTIVE / NO EXPIRY", None
    if etype == "Snapshot / Report":
        return "SNAPSHOT / REPORT", None

    exp_dt = from_iso_date(expiry_iso)
    if exp_dt is None:
        return "NO DATE SET", None
    days_left = (exp_dt - as_of_date).days
    if days_left < 0:
        return "EXPIRED", days_left
    if days_left <= warn_days:
        return f"Expiring Soon ({days_left}d)", days_left
    return "VALID", days_left


def _map_gov_doc_col(col_name: str) -> str | None:
    low = re.sub(r"[^a-z0-9]+", " ", str(col_name).strip().lower()).strip()
    if "category" in low:
        return "doc_category"
    if low in ("document name", "document", "title", "certificate name", "name"):
        return "document_name"
    if "authority" in low or "ministry" in low or "agency" in low:
        return "issuing_authority"
    if "document" in low and "no" in low or "cert" in low and "no" in low or low in ("doc no", "number", "certificate number", "license no"):
        return "document_number"
    if "secondary" in low or "unified" in low or "tin" in low or "ref" in low:
        return "secondary_ref"
    if "issue" in low and "date" in low:
        return "issue_date"
    if "expiry" in low and "type" in low or "validity type" in low:
        return "expiry_type"
    if "expiry" in low or "expire" in low or "valid until" in low:
        return "expiry_date"
    if "drive file" in low or "file name" in low or "filename" in low:
        return "drive_file_name"
    if "folder" in low or "link" in low or "url" in low:
        return "drive_folder_link"
    if "note" in low or "remark" in low or "comment" in low or "duplicate" in low:
        return "notes"
    return None


def parse_gov_docs_excel(file_source: str | Path | io.BytesIO) -> list[dict[str, Any]]:
    wb = openpyxl.load_workbook(file_source, data_only=True)
    target_sheet = None
    for sname in wb.sheetnames:
        if "government" in sname.lower() or "document" in sname.lower():
            target_sheet = wb[sname]
            break
    if target_sheet is None:
        target_sheet = wb[wb.sheetnames[0]]

    rows = list(target_sheet.iter_rows(values_only=True))
    if not rows:
        return []

    header_idx = 0
    col_map: dict[int, str] = {}
    for idx, row in enumerate(rows[:10]):
        candidate: dict[int, str] = {}
        for c_idx, val in enumerate(row):
            if val is None:
                continue
            mapped = _map_gov_doc_col(str(val))
            if mapped:
                candidate[c_idx] = mapped
        if "document_name" in candidate.values() and len(candidate) >= 3:
            header_idx = idx
            col_map = candidate
            break

    if not col_map:
        return []

    records: list[dict[str, Any]] = []
    for row in rows[header_idx + 1:]:
        rec: dict[str, Any] = {
            "doc_category": None,
            "document_name": None,
            "issuing_authority": None,
            "document_number": None,
            "secondary_ref": None,
            "issue_date": None,
            "expiry_date": None,
            "expiry_type": "Fixed Expiry Date",
            "drive_file_name": None,
            "drive_folder_link": None,
            "notes": None,
        }
        for c_idx, field in col_map.items():
            if c_idx >= len(row):
                continue
            raw_val = row[c_idx]
            if field in ("issue_date", "expiry_date"):
                parsed_dt, _, _ = parse_date_cell(raw_val, False, 2000, 2040)
                rec[field] = to_iso_date(parsed_dt)
            else:
                txt = clean_text(raw_val)
                if field == "expiry_type" and not txt:
                    continue
                rec[field] = txt
        if not rec["document_name"]:
            continue
        if not rec["doc_category"]:
            rec["doc_category"] = "Other Government Permit"
        records.append(rec)
    return records


def save_gov_docs_to_db(
    records: list[dict[str, Any]],
    replace: bool = True,
    db_path: Path = DB_PATH,
) -> int:
    conn = get_conn(db_path)
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    if replace:
        conn.execute("DELETE FROM gov_documents")
    for r in records:
        conn.execute(
            """
            INSERT INTO gov_documents (
                doc_category, document_name, issuing_authority, document_number,
                secondary_ref, issue_date, expiry_date, expiry_type,
                drive_file_name, drive_folder_link, notes, updated_at
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
            """,
            (
                clean_text(r.get("doc_category")),
                clean_text(r.get("document_name")),
                clean_text(r.get("issuing_authority")),
                clean_text(r.get("document_number")),
                clean_text(r.get("secondary_ref")),
                to_iso_date(r.get("issue_date")),
                to_iso_date(r.get("expiry_date")),
                clean_text(r.get("expiry_type")) or "Fixed Expiry Date",
                clean_text(r.get("drive_file_name")),
                clean_text(r.get("drive_folder_link")),
                clean_text(r.get("notes")),
                now_iso,
            ),
        )
    conn.commit()
    return len(records)


def load_gov_docs_df(
    as_of_date: dt.date | None = None,
    warn_days: int = 90,
    db_path: Path = DB_PATH,
) -> pd.DataFrame:
    if as_of_date is None:
        as_of_date = dt.date.today()
    conn = get_conn(db_path)
    df = pd.read_sql_query("SELECT * FROM gov_documents ORDER BY id ASC", conn)
    if df.empty:
        return pd.DataFrame(
            columns=[
                "id", "Category", "Document Name", "Issuing Authority",
                "Document / Cert No.", "Secondary Ref / ID", "Issue Date",
                "Expiry Date", "Expiry Type", "Status", "Days Left",
                "Drive File Name", "Drive Folder / Link", "local_file_path", "Notes", "updated_at",
            ]
        )

    statuses: list[str] = []
    days_list: list[int | None] = []
    for _, row in df.iterrows():
        st_lbl, d_left = compute_gov_doc_status(
            row.get("expiry_date"),
            row.get("expiry_type"),
            as_of_date,
            warn_days=warn_days,
        )
        statuses.append(st_lbl)
        days_list.append(d_left)

    out = pd.DataFrame(
        {
            "id": df["id"],
            "Category": df["doc_category"].fillna(""),
            "Document Name": df["document_name"].fillna(""),
            "Issuing Authority": df["issuing_authority"].fillna(""),
            "Document / Cert No.": df["document_number"].fillna(""),
            "Secondary Ref / ID": df["secondary_ref"].fillna(""),
            "Issue Date": df["issue_date"].fillna(""),
            "Expiry Date": df["expiry_date"].fillna(""),
            "Expiry Type": df["expiry_type"].fillna("Fixed Expiry Date"),
            "Status": statuses,
            "Days Left": days_list,
            "Drive File Name": df["drive_file_name"].fillna(""),
            "Drive Folder / Link": df["drive_folder_link"].fillna(""),
            "local_file_path": df["local_file_path"].fillna("") if "local_file_path" in df.columns else "",
            "Notes": df["notes"].fillna(""),
            "updated_at": df["updated_at"].fillna(""),
        }
    )
    return out


def insert_gov_doc(record: dict[str, Any], db_path: Path = DB_PATH) -> None:
    save_gov_docs_to_db([record], replace=False, db_path=db_path)


def update_gov_doc(doc_id: int, record: dict[str, Any], db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    conn.execute(
        """
        UPDATE gov_documents
        SET doc_category=?, document_name=?, issuing_authority=?, document_number=?,
            secondary_ref=?, issue_date=?, expiry_date=?, expiry_type=?,
            drive_file_name=?, drive_folder_link=?, notes=?, updated_at=?
        WHERE id=?
        """,
        (
            clean_text(record.get("doc_category")),
            clean_text(record.get("document_name")),
            clean_text(record.get("issuing_authority")),
            clean_text(record.get("document_number")),
            clean_text(record.get("secondary_ref")),
            to_iso_date(record.get("issue_date")),
            to_iso_date(record.get("expiry_date")),
            clean_text(record.get("expiry_type")) or "Fixed Expiry Date",
            clean_text(record.get("drive_file_name")),
            clean_text(record.get("drive_folder_link")),
            clean_text(record.get("notes")),
            now_iso,
            int(doc_id),
        ),
    )
    conn.commit()


def delete_gov_doc(doc_id: int, db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    conn.execute("DELETE FROM gov_documents WHERE id=?", (int(doc_id),))
    conn.commit()


def _style_gov_status(val: Any) -> str:
    s = str(val or "")
    if s == "EXPIRED":
        return "background-color: #FEE2E2; color: #991B1B; font-weight: 700;"
    if s.startswith("Expiring Soon"):
        return "background-color: #FEF3C7; color: #92400E; font-weight: 700;"
    if s == "VALID":
        return "background-color: #DCFCE7; color: #166534; font-weight: 700;"
    if s == "ACTIVE / NO EXPIRY":
        return "background-color: #DBEAFE; color: #1E40AF; font-weight: 600;"
    if s == "SNAPSHOT / REPORT":
        return "background-color: #EDE9FE; color: #5B21B6; font-weight: 600;"
    if s == "MISSING / TO UPLOAD":
        return "background-color: #F1F5F9; color: #475569; font-weight: 600;"
    return ""


def export_gov_docs_excel(
    df: pd.DataFrame,
    output_path: str | Path | io.BytesIO | None = None,
    as_of_date: dt.date | None = None,
    template_only: bool = False,
) -> bytes | None:
    if as_of_date is None:
        as_of_date = dt.date.today()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Government Documents"
    ws.views.sheetView[0].showGridLines = True

    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="0F172A")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    title_fill = PatternFill("solid", fgColor="1E3A5F")
    title_font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="0F172A")

    export_cols = [
        "Category",
        "Document Name",
        "Issuing Authority",
        "Document / Cert No.",
        "Secondary Ref / ID",
        "Issue Date",
        "Expiry Date",
        "Expiry Type",
        "Status",
        "Days Left",
        "Drive File Name",
        "Drive Folder / Link",
        "Notes",
    ]

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(export_cols))
    tcell = ws.cell(row=1, column=1, value=f"SAUDI GOVERNMENT DOCUMENTS REGISTER  |  As of {as_of_date.isoformat()}")
    tcell.fill = title_fill
    tcell.font = title_font
    tcell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    for c_idx, col_name in enumerate(export_cols, 1):
        cell = ws.cell(row=2, column=c_idx, value=col_name)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[2].height = 24
    ws.freeze_panes = "C3"

    status_fills = {
        "EXPIRED": PatternFill("solid", fgColor="FEE2E2"),
        "VALID": PatternFill("solid", fgColor="DCFCE7"),
        "ACTIVE / NO EXPIRY": PatternFill("solid", fgColor="DBEAFE"),
        "SNAPSHOT / REPORT": PatternFill("solid", fgColor="EDE9FE"),
        "MISSING / TO UPLOAD": PatternFill("solid", fgColor="F1F5F9"),
    }

    if not template_only and not df.empty:
        for r_idx, (_, row) in enumerate(df.iterrows(), start=3):
            for c_idx, col_name in enumerate(export_cols, 1):
                val = row.get(col_name, "")
                if pd.isna(val):
                    val = ""
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.font = body_font
                cell.border = border
                if col_name in ("Issue Date", "Expiry Date", "Days Left", "Status"):
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                if col_name == "Status":
                    st_str = str(val)
                    if st_str.startswith("Expiring Soon"):
                        cell.fill = PatternFill("solid", fgColor="FEF3C7")
                        cell.font = Font(name="Calibri", size=10, bold=True, color="92400E")
                    elif st_str in status_fills:
                        cell.fill = status_fills[st_str]
                        cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            ws.row_dimensions[r_idx].height = 22
    elif template_only:
        sample_row = [
            "Company Registration & Governance",
            "Sample Certificate Name",
            "Ministry Name",
            "0000000000",
            "",
            "2026-01-01",
            "2027-01-01",
            "Fixed Expiry Date",
            "VALID",
            365,
            "sample_certificate.pdf",
            "",
            "Replace this sample row with your real certificate details.",
        ]
        for c_idx, val in enumerate(sample_row, 1):
            cell = ws.cell(row=3, column=c_idx, value=val)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    widths = [26, 36, 28, 20, 20, 13, 13, 28, 20, 10, 34, 34, 40]
    for c_idx, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c_idx)].width = w

    ws2 = wb.create_sheet("Renewal Summary")
    ws2.views.sheetView[0].showGridLines = True
    ws2.merge_cells("A1:D1")
    s_title = ws2.cell(row=1, column=1, value=f"GOVERNMENT DOCUMENTS COMPLIANCE SUMMARY ({as_of_date.isoformat()})")
    s_title.fill = title_fill
    s_title.font = title_font
    s_title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws2.row_dimensions[1].height = 26

    if not template_only and not df.empty:
        total_n = len(df)
        expired_n = int((df["Status"] == "EXPIRED").sum())
        soon_n = int(df["Status"].astype(str).str.startswith("Expiring Soon").sum())
        valid_n = int(df["Status"].isin(["VALID", "ACTIVE / NO EXPIRY", "SNAPSHOT / REPORT"]).sum())
        missing_n = int((df["Status"] == "MISSING / TO UPLOAD").sum())
        summary_rows = [
            ("Total Tracked Items", total_n),
            ("Valid / Active / Snapshot", valid_n),
            ("Expiring Soon (≤90 days)", soon_n),
            ("EXPIRED (Urgent Renewal)", expired_n),
            ("Missing / To Upload", missing_n),
        ]
        ws2.cell(row=3, column=1, value="Metric").font = hdr_font
        ws2.cell(row=3, column=1).fill = hdr_fill
        ws2.cell(row=3, column=2, value="Count").font = hdr_font
        ws2.cell(row=3, column=2).fill = hdr_fill
        for idx, (lbl, cnt) in enumerate(summary_rows, start=4):
            ws2.cell(row=idx, column=1, value=lbl).border = border
            ws2.cell(row=idx, column=2, value=cnt).border = border
    ws2.column_dimensions["A"].width = 34
    ws2.column_dimensions["B"].width = 16
    ws2.column_dimensions["C"].width = 24
    ws2.column_dimensions["D"].width = 24

    if output_path is None:
        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue()
    if isinstance(output_path, io.BytesIO):
        wb.save(output_path)
        return output_path.getvalue()
    wb.save(str(output_path))
    return None




# ---------------------------------------------------------------------------
# 4C. DOCUMENT PREVIEW & PRINTABLE EXPIRY REPORT HELPERS
# ---------------------------------------------------------------------------

DOCS_UPLOAD_DIR = Path("uploaded_company_docs")


def save_uploaded_doc_file(uploaded_file: Any, prefix: str, record_id: int) -> str:
    DOCS_UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    raw_name = getattr(uploaded_file, "name", "document.pdf")
    safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", raw_name).strip("_") or "document.pdf"
    target = DOCS_UPLOAD_DIR / f"{prefix}_{record_id}_{safe_name}"
    target.write_bytes(uploaded_file.getvalue())
    return str(target)


def update_local_file_path(table_name: str, record_id: int, file_path: str | None, db_path: Path = DB_PATH) -> None:
    if table_name not in ("gov_documents", "iso_qhse_docs", "contracts_pos"):
        raise ValueError(f"Unsupported table: {table_name}")
    conn = get_conn(db_path)
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    conn.execute(
        f"UPDATE {table_name} SET local_file_path=?, updated_at=? WHERE id=?",
        (file_path, now_iso, int(record_id)),
    )
    conn.commit()


def render_doc_preview_widget(st: Any, file_path_str: str | None, title: str = "Document Preview") -> None:
    if not file_path_str:
        st.info("No PDF or image attached yet. Upload one below to preview it right inside the app.")
        return
    p = Path(file_path_str)
    if not p.exists():
        st.warning(f"Attached file `{p.name}` was not found on disk (it may have been cleared on restart). Re-upload it below.")
        return

    data = p.read_bytes()
    ext = p.suffix.lower()
    st.download_button(
        f"⬇️ Download {p.name}",
        data=data,
        file_name=p.name,
        mime="application/pdf" if ext == ".pdf" else "application/octet-stream",
        key=f"dl_{title}_{p.name}_{len(data)}",
    )
    if ext == ".pdf":
        b64 = base64.b64encode(data).decode("ascii")
        st.markdown(
            f"""
            <iframe
                src="data:application/pdf;base64,{b64}"
                width="100%"
                height="620"
                style="border: 1px solid #CBD5E1; border-radius: 10px; background: #F8FAFC;"
                type="application/pdf">
            </iframe>
            <p style="font-size:12px;color:#64748B;margin-top:4px;">
              Tip: If your browser blocks inline PDF preview, use the Download button above to open it directly.
            </p>
            """,
            unsafe_allow_html=True,
        )
    elif ext in (".png", ".jpg", ".jpeg", ".webp"):
        st.image(data, caption=p.name, use_container_width=True)
    else:
        st.info(f"Preview is supported for PDF and image files. Use the Download button above to open `{p.name}`.")






def _norm_tok(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(text or "").lower()).strip()


def match_file_to_record(
    filename: str,
    df: pd.DataFrame,
    name_col: str,
    ref_col: str,
) -> Tuple[int | None, str, str]:
    if df is None or df.empty:
        return None, "", "No records available"
    fn_low = filename.strip().lower()
    fn_stem = Path(filename).stem.lower()
    fn_norm = _norm_tok(fn_stem)
    fn_tokens = {t for t in fn_norm.split() if len(t) >= 3 and t not in {"pdf", "jpg", "jpeg", "png", "copy", "the", "and", "for", "new", "final", "valid", "cert", "certificate", "doc", "file"}}

    best_id: int | None = None
    best_name = ""
    best_score = 0
    best_reason = ""

    for _, r in df.iterrows():
        rec_id = int(r["id"])
        rec_name = str(r.get(name_col, "") or "")
        drive_fn = str(r.get("Drive File Name", "") or "").strip().lower()
        ref_val = str(r.get(ref_col, "") or "").strip().lower()

        score = 0
        reason = ""

        # 1. Exact Drive File Name match
        if drive_fn and fn_low == drive_fn:
            score = 100
            reason = "Exact filename match"
        elif drive_fn and (Path(drive_fn).stem in fn_stem or fn_stem in Path(drive_fn).stem) and len(fn_stem) >= 6:
            score = 88
            reason = "Drive filename match"

        # 2. Document / Cert / PO number match
        if score < 80 and ref_val:
            ref_clean = re.sub(r"[^a-z0-9]+", "", ref_val)
            fn_clean = re.sub(r"[^a-z0-9]+", "", fn_stem)
            if len(ref_clean) >= 5 and ref_clean in fn_clean:
                score = 82
                reason = "Cert/Ref number match"

        # 3. Keyword token overlap
        if score < 70:
            rec_text = _norm_tok(f"{rec_name} {drive_fn}")
            rec_tokens = {t for t in rec_text.split() if len(t) >= 3 and t not in {"pdf", "jpg", "jpeg", "png", "copy", "the", "and", "for", "valid", "cert", "certificate"}}
            overlap = fn_tokens & rec_tokens
            if overlap:
                kw_score = min(68, len(overlap) * 20)
                if kw_score > score:
                    score = kw_score
                    reason = f"Keyword match ({', '.join(sorted(overlap)[:3])})"

        if score > best_score:
            best_score = score
            best_id = rec_id
            best_name = rec_name
            best_reason = reason

    if best_score >= 20 and best_id is not None:
        return best_id, best_name, best_reason
    return None, "", "No confident match"


def render_bulk_upload_widget(
    st: Any,
    df: pd.DataFrame,
    table_name: str,
    prefix: str,
    name_col: str,
    ref_col: str,
    key_prefix: str,
) -> None:
    with st.expander("🚀 One-Shot Bulk Upload (Auto-Match Multiple PDFs / Images)", expanded=False):
        st.caption(
            "Select multiple certificate PDFs or images from your computer at once. "
            "The app automatically matches each filename to the right row and attaches it privately."
        )
        files = st.file_uploader(
            "Select all certificates to upload together",
            type=["pdf", "png", "jpg", "jpeg"],
            accept_multiple_files=True,
            key=f"{key_prefix}_bulk_files",
        )
        if not files:
            return
        if df is None or df.empty:
            st.warning("Import your Excel register first so there are rows to match against.")
            return

        preview_rows = []
        matches: list[Tuple[Any, int | None, str, str]] = []
        for f in files:
            mid, mname, mreason = match_file_to_record(f.name, df, name_col, ref_col)
            matches.append((f, mid, mname, mreason))
            preview_rows.append(
                {
                    "Uploaded File": f.name,
                    "Matched Record": mname if mid is not None else "— (Unmatched)",
                    "Match Reason": mreason,
                }
            )
        st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True)

        matched_count = sum(1 for _, mid, _, _ in matches if mid is not None)
        if matched_count > 0:
            if st.button(
                f"⚡ Auto-Attach {matched_count} Matched File(s)",
                type="primary",
                key=f"{key_prefix}_bulk_apply",
            ):
                attached = 0
                for f, mid, _, _ in matches:
                    if mid is None:
                        continue
                    saved_p = save_uploaded_doc_file(f, prefix, mid)
                    update_local_file_path(table_name, mid, saved_p)
                    attached += 1
                st.success(f"Attached **{attached}** file(s) automatically!")
                st.rerun()
        else:
            st.info("No automatic matches found. Try renaming files to include the cert name/number, or attach them individually below.")


def render_quick_download_vault(
    st: Any,
    df: pd.DataFrame,
    name_col: str,
    ref_col: str,
    key_prefix: str,
    heading: str = "⬇️ Download Original Certificates",
) -> None:
    if df is None or df.empty:
        return
    with st.expander(heading, expanded=False):
        st.caption(
            "Click **Download** for the uploaded PDF/image copy, or **Open Drive Backup** "
            "for permanent access in Google Drive (recommended backup if Streamlit Cloud restarts)."
        )
        for _, r in df.iterrows():
            rec_id = int(r["id"])
            title = str(r.get(name_col, "") or f"Record #{rec_id}")
            ref_val = str(r.get(ref_col, "") or "").strip()
            status_val = str(r.get("Status", "") or "")
            local_p = str(r.get("local_file_path", "") or "").strip()
            drive_url = str(r.get("Drive Folder / Link", "") or "").strip()

            c_info, c_dl, c_drive = st.columns([3.2, 1.5, 1.5])
            with c_info:
                ref_part = f" · `{ref_val}`" if ref_val else ""
                st.markdown(
                    f"**{title}**{ref_part}  \n<span style='font-size:12px;color:#64748B;'>Status: {status_val}</span>",
                    unsafe_allow_html=True,
                )

            has_local = bool(local_p and Path(local_p).exists())
            with c_dl:
                if has_local:
                    p = Path(local_p)
                    mime = "application/pdf" if p.suffix.lower() == ".pdf" else "application/octet-stream"
                    st.download_button(
                        "⬇️ Download Original",
                        data=p.read_bytes(),
                        file_name=p.name,
                        mime=mime,
                        key=f"{key_prefix}_qdl_{rec_id}",
                        use_container_width=True,
                    )
                else:
                    st.button(
                        "No Local File",
                        disabled=True,
                        key=f"{key_prefix}_noloc_{rec_id}",
                        use_container_width=True,
                    )

            with c_drive:
                if drive_url.startswith("http"):
                    st.link_button(
                        "☁️ Open Drive Backup",
                        url=drive_url,
                        use_container_width=True,
                    )
                else:
                    st.button(
                        "No Drive Link",
                        disabled=True,
                        key=f"{key_prefix}_nodrv_{rec_id}",
                        use_container_width=True,
                    )


def build_expiry_summary_html(
    gov_df: pd.DataFrame,
    iso_df: pd.DataFrame,
    contracts_df: pd.DataFrame,
    as_of_date: dt.date,
) -> bytes:
    def _rows_html(df: pd.DataFrame, name_col: str, ref_col: str, exp_col: str, section_label: str) -> str:
        if df is None or df.empty:
            return ""
        urgent = df[
            df["Status"].isin(["EXPIRED", "MISSING / TO UPLOAD"])
            | df["Status"].astype(str).str.startswith("Expiring Soon")
        ]
        if urgent.empty:
            return ""
        out = []
        for _, r in urgent.iterrows():
            st_val = str(r.get("Status", ""))
            badge_bg = "#FEE2E2" if st_val == "EXPIRED" else ("#FEF3C7" if st_val.startswith("Expiring Soon") else "#E2E8F0")
            badge_fg = "#991B1B" if st_val == "EXPIRED" else ("#92400E" if st_val.startswith("Expiring Soon") else "#334155")
            out.append(
                f"<tr>"
                f"<td>{html_lib.escape(section_label)}</td>"
                f"<td><strong>{html_lib.escape(str(r.get(name_col, '')))}</strong></td>"
                f"<td>{html_lib.escape(str(r.get(ref_col, '')))}</td>"
                f"<td style='text-align:center;'>{html_lib.escape(str(r.get(exp_col, '')) or '—')}</td>"
                f"<td style='text-align:center;'><span style='background:{badge_bg};color:{badge_fg};padding:3px 8px;border-radius:999px;font-weight:700;font-size:11px;'>{html_lib.escape(st_val)}</span></td>"
                f"</tr>"
            )
        return "\n".join(out)

    all_rows = (
        _rows_html(gov_df, "Document Name", "Document / Cert No.", "Expiry Date", "Government Docs")
        + _rows_html(iso_df, "Certificate Name", "Cert No.", "Expiry Date", "ISO & QHSE")
        + _rows_html(contracts_df, "Client Name", "Ref / PO No.", "Expiry Date", "Contracts & POs")
    )
    if not all_rows.strip():
        all_rows = "<tr><td colspan='5' style='text-align:center;padding:18px;color:#166534;'><strong>No expired, expiring-soon, or missing items as of this date.</strong></td></tr>"

    html_doc = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8" />
<title>FSAK Compliance & Expiry Summary — {as_of_date.isoformat()}</title>
<style>
  body {{ font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; color: #0F172A; margin: 28px; background: #FFFFFF; }}
  .header {{ background: #0F172A; color: #FFFFFF; padding: 18px 22px; border-radius: 10px; margin-bottom: 20px; }}
  .header h1 {{ margin: 0 0 4px 0; font-size: 20px; }}
  .header p {{ margin: 0; font-size: 13px; color: #CBD5E1; }}
  table {{ width: 100%; border-collapse: collapse; margin-top: 12px; font-size: 13px; }}
  th {{ background: #1E3A5F; color: #FFFFFF; padding: 9px 10px; text-align: left; }}
  td {{ border-bottom: 1px solid #E2E8F0; padding: 9px 10px; vertical-align: middle; }}
  tr:nth-child(even) td {{ background: #F8FAFC; }}
  .note {{ margin-top: 18px; font-size: 12px; color: #475569; }}
  @media print {{ body {{ margin: 12px; }} .no-print {{ display: none; }} }}
</style>
</head>
<body>
  <div class="header">
    <h1>FSAK Operations — Compliance &amp; Expiry Action Report</h1>
    <p>Generated on {as_of_date.isoformat()} · Covers Government Documents, ISO &amp; QHSE, and Contracts &amp; POs</p>
  </div>
  <p class="no-print" style="margin-bottom:14px;">
    <button onclick="window.print()" style="background:#1E3A5F;color:#fff;border:none;padding:8px 14px;border-radius:6px;cursor:pointer;font-weight:600;">
      Print / Save as PDF
    </button>
  </p>
  <table>
    <thead>
      <tr>
        <th style="width:16%;">Section</th>
        <th style="width:30%;">Document / Client</th>
        <th style="width:20%;">Ref / Cert / PO No.</th>
        <th style="width:14%;text-align:center;">Expiry Date</th>
        <th style="width:20%;text-align:center;">Status</th>
      </tr>
    </thead>
    <tbody>
      {all_rows}
    </tbody>
  </table>
  <p class="note">Private internal report. Open in a browser and press <strong>Print → Save as PDF</strong> to create a PDF copy.</p>
</body>
</html>
"""
    return html_doc.encode("utf-8")


# ---------------------------------------------------------------------------
# 4D. SECTION 4 — ISO, QHSE & CONTRACTS / POs LOGIC
# ---------------------------------------------------------------------------

CONTRACT_TYPES = ["Master Contract", "Purchase Order (PO)", "Service Agreement", "Subcontract", "NDA / Framework"]
CONTRACT_STATUS_OVERRIDES = ["Auto (by Expiry Date)", "ACTIVE", "CLOSED", "ON HOLD"]


def _compute_dated_status(expiry_iso: str | None, as_of_date: dt.date, warn_days: int = 90, override: str | None = None) -> Tuple[str, int | None]:
    ov = clean_text(override)
    if ov and ov != "Auto (by Expiry Date)":
        return ov, None
    exp_dt = from_iso_date(expiry_iso)
    if exp_dt is None:
        return "NO DATE SET", None
    dl = (exp_dt - as_of_date).days
    if dl < 0:
        return "EXPIRED", dl
    if dl <= warn_days:
        return f"Expiring Soon ({dl}d)", dl
    return "VALID", dl


def load_iso_qhse_df(as_of_date: dt.date | None = None, warn_days: int = 90, db_path: Path = DB_PATH) -> pd.DataFrame:
    if as_of_date is None:
        as_of_date = dt.date.today()
    conn = get_conn(db_path)
    df = pd.read_sql_query("SELECT * FROM iso_qhse_docs ORDER BY id ASC", conn)
    if df.empty:
        return pd.DataFrame(
            columns=[
                "id", "Standard / Code", "Certificate Name", "Certifying Body",
                "Cert No.", "Issue Date", "Expiry Date", "Next Audit Date",
                "Status", "Days Left", "Drive File Name", "Drive Folder / Link",
                "local_file_path", "Notes", "updated_at",
            ]
        )
    statuses, days_list = [], []
    for _, row in df.iterrows():
        st_lbl, dl = _compute_dated_status(row.get("expiry_date"), as_of_date, warn_days)
        statuses.append(st_lbl)
        days_list.append(dl)
    return pd.DataFrame(
        {
            "id": df["id"],
            "Standard / Code": df["standard_code"].fillna(""),
            "Certificate Name": df["certificate_name"].fillna(""),
            "Certifying Body": df["certifying_body"].fillna(""),
            "Cert No.": df["cert_number"].fillna(""),
            "Issue Date": df["issue_date"].fillna(""),
            "Expiry Date": df["expiry_date"].fillna(""),
            "Next Audit Date": df["next_audit_date"].fillna(""),
            "Status": statuses,
            "Days Left": days_list,
            "Drive File Name": df["drive_file_name"].fillna(""),
            "Drive Folder / Link": df["drive_folder_link"].fillna(""),
            "local_file_path": df["local_file_path"].fillna(""),
            "Notes": df["notes"].fillna(""),
            "updated_at": df["updated_at"].fillna(""),
        }
    )


def save_iso_qhse_to_db(records: list[dict[str, Any]], replace: bool = False, db_path: Path = DB_PATH) -> int:
    conn = get_conn(db_path)
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    if replace:
        conn.execute("DELETE FROM iso_qhse_docs")
    for r in records:
        conn.execute(
            """
            INSERT INTO iso_qhse_docs (
                standard_code, certificate_name, certifying_body, cert_number,
                issue_date, expiry_date, next_audit_date,
                drive_file_name, drive_folder_link, local_file_path, notes, updated_at
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
            """,
            (
                clean_text(r.get("standard_code")),
                clean_text(r.get("certificate_name")),
                clean_text(r.get("certifying_body")),
                clean_text(r.get("cert_number")),
                to_iso_date(r.get("issue_date")),
                to_iso_date(r.get("expiry_date")),
                to_iso_date(r.get("next_audit_date")),
                clean_text(r.get("drive_file_name")),
                clean_text(r.get("drive_folder_link")),
                clean_text(r.get("local_file_path")),
                clean_text(r.get("notes")),
                now_iso,
            ),
        )
    conn.commit()
    return len(records)


def update_iso_qhse(doc_id: int, r: dict[str, Any], db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    conn.execute(
        """
        UPDATE iso_qhse_docs
        SET standard_code=?, certificate_name=?, certifying_body=?, cert_number=?,
            issue_date=?, expiry_date=?, next_audit_date=?,
            drive_file_name=?, drive_folder_link=?, notes=?, updated_at=?
        WHERE id=?
        """,
        (
            clean_text(r.get("standard_code")),
            clean_text(r.get("certificate_name")),
            clean_text(r.get("certifying_body")),
            clean_text(r.get("cert_number")),
            to_iso_date(r.get("issue_date")),
            to_iso_date(r.get("expiry_date")),
            to_iso_date(r.get("next_audit_date")),
            clean_text(r.get("drive_file_name")),
            clean_text(r.get("drive_folder_link")),
            clean_text(r.get("notes")),
            now_iso,
            int(doc_id),
        ),
    )
    conn.commit()


def delete_iso_qhse(doc_id: int, db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    conn.execute("DELETE FROM iso_qhse_docs WHERE id=?", (int(doc_id),))
    conn.commit()


def load_contracts_df(as_of_date: dt.date | None = None, warn_days: int = 90, db_path: Path = DB_PATH) -> pd.DataFrame:
    if as_of_date is None:
        as_of_date = dt.date.today()
    conn = get_conn(db_path)
    df = pd.read_sql_query("SELECT * FROM contracts_pos ORDER BY id ASC", conn)
    if df.empty:
        return pd.DataFrame(
            columns=[
                "id", "Type", "Ref / PO No.", "Client Name", "Project / Site",
                "Scope Summary", "Value (SAR)", "Start Date", "Expiry Date",
                "Status Override", "Status", "Days Left", "Drive File Name",
                "Drive Folder / Link", "local_file_path", "Notes", "updated_at",
            ]
        )
    statuses, days_list = [], []
    for _, row in df.iterrows():
        st_lbl, dl = _compute_dated_status(row.get("expiry_date"), as_of_date, warn_days, row.get("status_override"))
        statuses.append(st_lbl)
        days_list.append(dl)
    return pd.DataFrame(
        {
            "id": df["id"],
            "Type": df["contract_type"].fillna(""),
            "Ref / PO No.": df["reference_no"].fillna(""),
            "Client Name": df["client_name"].fillna(""),
            "Project / Site": df["project_site"].fillna(""),
            "Scope Summary": df["scope_summary"].fillna(""),
            "Value (SAR)": pd.to_numeric(df["contract_value_sar"], errors="coerce").fillna(0.0),
            "Start Date": df["start_date"].fillna(""),
            "Expiry Date": df["expiry_date"].fillna(""),
            "Status Override": df["status_override"].fillna("Auto (by Expiry Date)"),
            "Status": statuses,
            "Days Left": days_list,
            "Drive File Name": df["drive_file_name"].fillna(""),
            "Drive Folder / Link": df["drive_folder_link"].fillna(""),
            "local_file_path": df["local_file_path"].fillna(""),
            "Notes": df["notes"].fillna(""),
            "updated_at": df["updated_at"].fillna(""),
        }
    )


def save_contracts_to_db(records: list[dict[str, Any]], replace: bool = False, db_path: Path = DB_PATH) -> int:
    conn = get_conn(db_path)
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    if replace:
        conn.execute("DELETE FROM contracts_pos")
    for r in records:
        conn.execute(
            """
            INSERT INTO contracts_pos (
                contract_type, reference_no, client_name, project_site,
                scope_summary, contract_value_sar, start_date, expiry_date,
                status_override, drive_file_name, drive_folder_link, local_file_path, notes, updated_at
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """,
            (
                clean_text(r.get("contract_type")) or "Purchase Order (PO)",
                clean_text(r.get("reference_no")),
                clean_text(r.get("client_name")),
                clean_text(r.get("project_site")),
                clean_text(r.get("scope_summary")),
                to_float_or_none(r.get("contract_value_sar")),
                to_iso_date(r.get("start_date")),
                to_iso_date(r.get("expiry_date")),
                clean_text(r.get("status_override")) or "Auto (by Expiry Date)",
                clean_text(r.get("drive_file_name")),
                clean_text(r.get("drive_folder_link")),
                clean_text(r.get("local_file_path")),
                clean_text(r.get("notes")),
                now_iso,
            ),
        )
    conn.commit()
    return len(records)


def update_contract(doc_id: int, r: dict[str, Any], db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    conn.execute(
        """
        UPDATE contracts_pos
        SET contract_type=?, reference_no=?, client_name=?, project_site=?,
            scope_summary=?, contract_value_sar=?, start_date=?, expiry_date=?,
            status_override=?, drive_file_name=?, drive_folder_link=?, notes=?, updated_at=?
        WHERE id=?
        """,
        (
            clean_text(r.get("contract_type")) or "Purchase Order (PO)",
            clean_text(r.get("reference_no")),
            clean_text(r.get("client_name")),
            clean_text(r.get("project_site")),
            clean_text(r.get("scope_summary")),
            to_float_or_none(r.get("contract_value_sar")),
            to_iso_date(r.get("start_date")),
            to_iso_date(r.get("expiry_date")),
            clean_text(r.get("status_override")) or "Auto (by Expiry Date)",
            clean_text(r.get("drive_file_name")),
            clean_text(r.get("drive_folder_link")),
            clean_text(r.get("notes")),
            now_iso,
            int(doc_id),
        ),
    )
    conn.commit()


def delete_contract(doc_id: int, db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    conn.execute("DELETE FROM contracts_pos WHERE id=?", (int(doc_id),))
    conn.commit()


def parse_sec4_excel(file_source: str | Path | io.BytesIO) -> Tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    wb = openpyxl.load_workbook(file_source, data_only=True)
    iso_recs: list[dict[str, Any]] = []
    contract_recs: list[dict[str, Any]] = []

    for sname in wb.sheetnames:
        low_s = sname.lower()
        rows = list(wb[sname].iter_rows(values_only=True))
        if len(rows) < 2:
            continue
        hdr_idx = 0
        for i, row in enumerate(rows[:6]):
            non_empty = [str(c).strip().lower() for c in row if c is not None]
            if len(non_empty) >= 3 and any(k in " ".join(non_empty) for k in ("standard", "certificate", "client", "po no", "ref")):
                hdr_idx = i
                break
        headers = [str(c).strip().lower() if c is not None else "" for c in rows[hdr_idx]]

        if "iso" in low_s or "qhse" in low_s:
            for row in rows[hdr_idx + 1:]:
                def _g(*keys: str) -> Any:
                    for idx, h in enumerate(headers):
                        if any(k in h for k in keys) and idx < len(row):
                            return row[idx]
                    return None
                cname = clean_text(_g("certificate name", "certificate", "title"))
                if not cname:
                    continue
                idt, _, _ = parse_date_cell(_g("issue date"), False, 2000, 2040)
                edt, _, _ = parse_date_cell(_g("expiry date", "expire"), False, 2000, 2040)
                adt, _, _ = parse_date_cell(_g("audit date", "next audit"), False, 2000, 2040)
                iso_recs.append(
                    {
                        "standard_code": clean_text(_g("standard", "code")),
                        "certificate_name": cname,
                        "certifying_body": clean_text(_g("body", "issuer", "agency")),
                        "cert_number": clean_text(_g("cert no", "number")),
                        "issue_date": to_iso_date(idt),
                        "expiry_date": to_iso_date(edt),
                        "next_audit_date": to_iso_date(adt),
                        "drive_file_name": clean_text(_g("file name", "drive file")),
                        "drive_folder_link": clean_text(_g("folder", "link", "url")),
                        "notes": clean_text(_g("note", "remark")),
                    }
                )
        elif "contract" in low_s or "po" in low_s:
            for row in rows[hdr_idx + 1:]:
                def _g2(*keys: str) -> Any:
                    for idx, h in enumerate(headers):
                        if any(k in h for k in keys) and idx < len(row):
                            return row[idx]
                    return None
                client = clean_text(_g2("client"))
                if not client:
                    continue
                sdt, _, _ = parse_date_cell(_g2("start date"), False, 2000, 2040)
                edt, _, _ = parse_date_cell(_g2("expiry", "end date"), False, 2000, 2040)
                contract_recs.append(
                    {
                        "contract_type": clean_text(_g2("type")) or "Purchase Order (PO)",
                        "reference_no": clean_text(_g2("ref", "po no", "contract no")),
                        "client_name": client,
                        "project_site": clean_text(_g2("project", "site")),
                        "scope_summary": clean_text(_g2("scope")),
                        "contract_value_sar": to_float_or_none(_g2("value", "amount", "sar")),
                        "start_date": to_iso_date(sdt),
                        "expiry_date": to_iso_date(edt),
                        "status_override": clean_text(_g2("status override", "status")) or "Auto (by Expiry Date)",
                        "drive_file_name": clean_text(_g2("file name", "drive file")),
                        "drive_folder_link": clean_text(_g2("folder", "link", "url")),
                        "notes": clean_text(_g2("note", "remark")),
                    }
                )
    return iso_recs, contract_recs


def export_sec4_excel(
    iso_df: pd.DataFrame,
    contracts_df: pd.DataFrame,
    as_of_date: dt.date | None = None,
) -> bytes:
    if as_of_date is None:
        as_of_date = dt.date.today()
    wb = openpyxl.Workbook()
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="0F172A")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    title_fill = PatternFill("solid", fgColor="1E3A5F")
    title_font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")

    ws1 = wb.active
    ws1.title = "ISO & QHSE"
    iso_cols = [
        "Standard / Code", "Certificate Name", "Certifying Body", "Cert No.",
        "Issue Date", "Expiry Date", "Next Audit Date", "Status", "Days Left",
        "Drive File Name", "Drive Folder / Link", "Notes",
    ]
    ws1.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(iso_cols))
    t1 = ws1.cell(row=1, column=1, value=f"ISO & QHSE CERTIFICATIONS REGISTER  |  As of {as_of_date.isoformat()}")
    t1.fill = title_fill
    t1.font = title_font
    for i, h in enumerate(iso_cols, 1):
        c = ws1.cell(row=2, column=i, value=h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if not iso_df.empty:
        for r_idx, (_, r) in enumerate(iso_df.iterrows(), 3):
            for c_idx, col in enumerate(iso_cols, 1):
                v = r.get(col, "")
                cell = ws1.cell(row=r_idx, column=c_idx, value="" if pd.isna(v) else v)
                cell.border = border
    for c_idx in range(1, len(iso_cols) + 1):
        ws1.column_dimensions[get_column_letter(c_idx)].width = 22

    ws2 = wb.create_sheet("Contracts & POs")
    c_cols = [
        "Type", "Ref / PO No.", "Client Name", "Project / Site", "Scope Summary",
        "Value (SAR)", "Start Date", "Expiry Date", "Status", "Days Left",
        "Drive File Name", "Drive Folder / Link", "Notes",
    ]
    ws2.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(c_cols))
    t2 = ws2.cell(row=1, column=1, value=f"CONTRACTS & PURCHASE ORDERS REGISTER  |  As of {as_of_date.isoformat()}")
    t2.fill = title_fill
    t2.font = title_font
    for i, h in enumerate(c_cols, 1):
        c = ws2.cell(row=2, column=i, value=h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = border
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if not contracts_df.empty:
        for r_idx, (_, r) in enumerate(contracts_df.iterrows(), 3):
            for c_idx, col in enumerate(c_cols, 1):
                v = r.get(col, "")
                cell = ws2.cell(row=r_idx, column=c_idx, value="" if pd.isna(v) else v)
                cell.border = border
    for c_idx in range(1, len(c_cols) + 1):
        ws2.column_dimensions[get_column_letter(c_idx)].width = 22

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()




# ---------------------------------------------------------------------------
# 4E. SECTION 5 — MANPOWER, PAYROLL, PARTNERS & EXECUTIVE P&L LOGIC
# ---------------------------------------------------------------------------

MP_MONTHS = ["August", "September", "October", "November"]
MP_ALL_PARTNER_MONTHS = ["May", "June", "July", "August", "September", "October", "November"]
MP_STATIONS = ["BGCS 1", "BGCS 3", "Unassigned"]
MP_OWNERS = ["Direct", "BL", "M", "AZ"]
MP_DESIGNATIONS = ["HSE", "WPR", "RIGGER 3", "Helper", "Store Keeper", "Driver", "HR", "DC"]


def _fnum(val: Any) -> float:
    n = to_float_or_none(val)
    return float(n) if n is not None else 0.0


def parse_manpower_pro_excel(file_source: str | Path | io.BytesIO) -> dict[str, Any]:
    """Parse all linked sheets from Manpower_Management_System_Pro.xlsx."""
    wb = openpyxl.load_workbook(file_source, data_only=True)
    result: dict[str, Any] = {
        "workers": [],
        "pnl_inputs": [],
        "partner_bl": [],
        "partner_m": [],
        "id_expiry": [],
        "meta": {},
    }

    # 1. Manpower Master (rows 5..92, stop before GRAND TOTAL)
    if "Manpower Master" in wb.sheetnames:
        ws = wb["Manpower Master"]
        for r in range(5, ws.max_row + 1):
            wname = clean_text(ws.cell(r, 2).value)
            if not wname or "grand total" in wname.lower():
                continue
            jdt, _, _ = parse_date_cell(ws.cell(r, 8).value, False, 2000, 2040)
            result["workers"].append(
                {
                    "sno": int(_fnum(ws.cell(r, 1).value) or (len(result["workers"]) + 1)),
                    "worker_name": wname,
                    "station": clean_text(ws.cell(r, 3).value) or "Unassigned",
                    "designation": clean_text(ws.cell(r, 4).value) or "Helper",
                    "owner": clean_text(ws.cell(r, 5).value) or "Direct",
                    "badge_id": clean_text(ws.cell(r, 6).value) or "",
                    "iqama_no": clean_text(ws.cell(r, 7).value) or "",
                    "join_date": to_iso_date(jdt),
                    "old_rate": _fnum(ws.cell(r, 9).value),
                    "new_rate": _fnum(ws.cell(r, 10).value),
                    "hist_hrs": _fnum(ws.cell(r, 13).value),
                    "hist_pay": _fnum(ws.cell(r, 14).value),
                    "aug_hrs": _fnum(ws.cell(r, 15).value),
                    "sep_hrs": _fnum(ws.cell(r, 17).value),
                    "oct_hrs": _fnum(ws.cell(r, 19).value),
                    "nov_hrs": _fnum(ws.cell(r, 21).value),
                }
            )

    # 2. Executive P&L inputs (BGCS-1, BGCS-3 gross, Partner AZ, Original Payroll Check)
    if "Executive P&L" in wb.sheetnames:
        ws = wb["Executive P&L"]
        for idx, mname in enumerate(MP_MONTHS, start=2):
            result["pnl_inputs"].append(
                {
                    "month_name": mname,
                    "bgcs1_gross": _fnum(ws.cell(6, idx).value),
                    "bgcs3_gross": _fnum(ws.cell(7, idx).value),
                    "partner_az": _fnum(ws.cell(19, idx).value),
                    "orig_payroll_check": _fnum(ws.cell(27, idx).value),
                }
            )
    else:
        for mname in MP_MONTHS:
            result["pnl_inputs"].append(
                {"month_name": mname, "bgcs1_gross": 0.0, "bgcs3_gross": 0.0, "partner_az": 0.0, "orig_payroll_check": 0.0}
            )

    # 3. Partner BL (rows 5..17, cols E,J,O,T,Y,AD,AI are hours)
    if "Partner BL" in wb.sheetnames:
        ws = wb["Partner BL"]
        hrs_cols = [5, 10, 15, 20, 25, 30, 35]
        for r in range(5, ws.max_row + 1):
            wname = clean_text(ws.cell(r, 2).value)
            if not wname:
                continue
            low = wname.lower()
            if "total" in low or "share" in low or "expense" in low or "bl contractor" in low:
                break
            vals = [_fnum(ws.cell(r, c).value) for c in hrs_cols]
            result["partner_bl"].append(
                {
                    "sno": int(_fnum(ws.cell(r, 1).value) or (len(result["partner_bl"]) + 1)),
                    "worker_name": wname,
                    "po_rate": _fnum(ws.cell(r, 3).value),
                    "worker_rate": _fnum(ws.cell(r, 4).value),
                    "may_hrs": vals[0], "jun_hrs": vals[1], "jul_hrs": vals[2],
                    "aug_hrs": vals[3], "sep_hrs": vals[4], "oct_hrs": vals[5], "nov_hrs": vals[6],
                }
            )
        # Try reading BL expenses sum if present in C29
        result["meta"]["bl_expenses_total"] = str(_fnum(ws.cell(29, 3).value))

    # 4. Partner M (rows 5..9)
    if "Partner M" in wb.sheetnames:
        ws = wb["Partner M"]
        for r in range(5, ws.max_row + 1):
            wname = clean_text(ws.cell(r, 2).value)
            if not wname:
                continue
            if "total" in wname.lower():
                break
            result["partner_m"].append(
                {
                    "sno": int(_fnum(ws.cell(r, 1).value) or (len(result["partner_m"]) + 1)),
                    "worker_name": wname,
                    "po_rate": _fnum(ws.cell(r, 3).value),
                    "worker_rate": _fnum(ws.cell(r, 4).value),
                    "may_hrs": _fnum(ws.cell(r, 5).value),
                    "jun_hrs": _fnum(ws.cell(r, 6).value),
                    "jul_hrs": _fnum(ws.cell(r, 7).value),
                    "aug_hrs": _fnum(ws.cell(r, 8).value),
                    "sep_hrs": _fnum(ws.cell(r, 9).value),
                    "oct_hrs": _fnum(ws.cell(r, 10).value),
                    "nov_hrs": _fnum(ws.cell(r, 11).value),
                }
            )
        result["meta"]["partner_m_paid"] = str(_fnum(ws.cell(17, 3).value))

    # 5. ID Expiry Tracker (rows 8..max)
    if "ID Expiry Tracker" in wb.sheetnames:
        ws = wb["ID Expiry Tracker"]
        ref_dt, _, _ = parse_date_cell(ws.cell(3, 2).value, False, 2000, 2040)
        if ref_dt is not None:
            result["meta"]["id_ref_date"] = to_iso_date(ref_dt) or dt.date.today().isoformat()
        for r in range(8, ws.max_row + 1):
            wname = clean_text(ws.cell(r, 3).value)
            if not wname:
                continue
            edt, _, _ = parse_date_cell(ws.cell(r, 5).value, False, 2000, 2040)
            result["id_expiry"].append(
                {
                    "sno": int(_fnum(ws.cell(r, 1).value) or (len(result["id_expiry"]) + 1)),
                    "station": clean_text(ws.cell(r, 2).value) or "",
                    "worker_name": wname,
                    "badge_id": clean_text(ws.cell(r, 4).value) or "",
                    "expiry_date": to_iso_date(edt),
                }
            )

    return result


def save_manpower_bundle_to_db(bundle: dict[str, Any], replace: bool = True, db_path: Path = DB_PATH) -> dict[str, int]:
    conn = get_conn(db_path)
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    if replace:
        for tbl in ("mp_workers", "mp_pnl_inputs", "mp_partner_bl", "mp_partner_m", "mp_id_expiry"):
            conn.execute(f"DELETE FROM {tbl}")

    for w in bundle.get("workers", []):
        conn.execute(
            """
            INSERT INTO mp_workers (
                sno, worker_name, station, designation, owner, badge_id, iqama_no, join_date,
                old_rate, new_rate, hist_hrs, hist_pay, aug_hrs, sep_hrs, oct_hrs, nov_hrs, updated_at
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """,
            (
                int(w.get("sno", 1)), clean_text(w.get("worker_name")),
                clean_text(w.get("station")) or "Unassigned",
                clean_text(w.get("designation")) or "Helper",
                clean_text(w.get("owner")) or "Direct",
                clean_text(w.get("badge_id")) or "",
                clean_text(w.get("iqama_no")) or "",
                to_iso_date(w.get("join_date")),
                _fnum(w.get("old_rate")), _fnum(w.get("new_rate")),
                _fnum(w.get("hist_hrs")), _fnum(w.get("hist_pay")),
                _fnum(w.get("aug_hrs")), _fnum(w.get("sep_hrs")),
                _fnum(w.get("oct_hrs")), _fnum(w.get("nov_hrs")),
                now_iso,
            ),
        )

    for p in bundle.get("pnl_inputs", []):
        conn.execute(
            """
            INSERT OR REPLACE INTO mp_pnl_inputs (month_name, bgcs1_gross, bgcs3_gross, partner_az, orig_payroll_check)
            VALUES (?,?,?,?,?)
            """,
            (
                p["month_name"], _fnum(p.get("bgcs1_gross")), _fnum(p.get("bgcs3_gross")),
                _fnum(p.get("partner_az")), _fnum(p.get("orig_payroll_check")),
            ),
        )

    for b in bundle.get("partner_bl", []):
        conn.execute(
            """
            INSERT INTO mp_partner_bl (
                sno, worker_name, po_rate, worker_rate,
                may_hrs, jun_hrs, jul_hrs, aug_hrs, sep_hrs, oct_hrs, nov_hrs
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?)
            """,
            (
                int(b.get("sno", 1)), clean_text(b.get("worker_name")),
                _fnum(b.get("po_rate")), _fnum(b.get("worker_rate")),
                _fnum(b.get("may_hrs")), _fnum(b.get("jun_hrs")), _fnum(b.get("jul_hrs")),
                _fnum(b.get("aug_hrs")), _fnum(b.get("sep_hrs")), _fnum(b.get("oct_hrs")), _fnum(b.get("nov_hrs")),
            ),
        )

    for m in bundle.get("partner_m", []):
        conn.execute(
            """
            INSERT INTO mp_partner_m (
                sno, worker_name, po_rate, worker_rate,
                may_hrs, jun_hrs, jul_hrs, aug_hrs, sep_hrs, oct_hrs, nov_hrs
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?)
            """,
            (
                int(m.get("sno", 1)), clean_text(m.get("worker_name")),
                _fnum(m.get("po_rate")), _fnum(m.get("worker_rate")),
                _fnum(m.get("may_hrs")), _fnum(m.get("jun_hrs")), _fnum(m.get("jul_hrs")),
                _fnum(m.get("aug_hrs")), _fnum(m.get("sep_hrs")), _fnum(m.get("oct_hrs")), _fnum(m.get("nov_hrs")),
            ),
        )

    for e in bundle.get("id_expiry", []):
        conn.execute(
            """
            INSERT INTO mp_id_expiry (sno, station, worker_name, badge_id, expiry_date)
            VALUES (?,?,?,?,?)
            """,
            (
                int(e.get("sno", 1)), clean_text(e.get("station")) or "",
                clean_text(e.get("worker_name")), clean_text(e.get("badge_id")) or "",
                to_iso_date(e.get("expiry_date")),
            ),
        )

    for k, v in bundle.get("meta", {}).items():
        conn.execute("INSERT OR REPLACE INTO mp_meta (key, value) VALUES (?,?)", (str(k), str(v)))

    conn.commit()
    return {
        "workers": len(bundle.get("workers", [])),
        "partner_bl": len(bundle.get("partner_bl", [])),
        "partner_m": len(bundle.get("partner_m", [])),
        "id_expiry": len(bundle.get("id_expiry", [])),
    }


def compute_manpower_views(
    ref_date: dt.date | None = None,
    warn_days: int = 60,
    db_path: Path = DB_PATH,
) -> dict[str, Any]:
    """Replicate EVERY Excel formula live from SQLite tables."""
    conn = get_conn(db_path)
    meta = dict(conn.execute("SELECT key, value FROM mp_meta").fetchall())
    if ref_date is None:
        ref_date = from_iso_date(meta.get("id_ref_date")) or dt.date.today()

    w_raw = pd.read_sql_query("SELECT * FROM mp_workers ORDER BY sno ASC, id ASC", conn)
    if w_raw.empty:
        workers_df = pd.DataFrame(
            columns=[
                "id", "S.No", "Worker Name", "Station", "Designation", "Owner", "Badge ID", "Iqama No.",
                "Join Date", "Old Rate", "New Rate", "Eff. Rate", "Rate Chg?",
                "Hist. Hours", "Hist. Pay", "Aug Hrs", "Aug Pay", "Sep Hrs", "Sep Pay",
                "Oct Hrs", "Oct Pay", "Nov Hrs", "Nov Pay", "Total Hrs", "Total Pay",
            ]
        )
    else:
        eff_rate = w_raw.apply(lambda r: _fnum(r["new_rate"]) if _fnum(r["new_rate"]) > 0 else _fnum(r["old_rate"]), axis=1)
        rate_chg = w_raw.apply(lambda r: "Yes" if (_fnum(r["new_rate"]) > 0 and _fnum(r["new_rate"]) != _fnum(r["old_rate"])) else "No", axis=1)
        aug_pay = (w_raw["aug_hrs"].fillna(0.0) * w_raw["old_rate"].fillna(0.0)).round(2)
        sep_pay = (w_raw["sep_hrs"].fillna(0.0) * eff_rate).round(2)
        oct_pay = (w_raw["oct_hrs"].fillna(0.0) * eff_rate).round(2)
        nov_pay = (w_raw["nov_hrs"].fillna(0.0) * eff_rate).round(2)
        tot_hrs = w_raw["aug_hrs"].fillna(0.0) + w_raw["sep_hrs"].fillna(0.0) + w_raw["oct_hrs"].fillna(0.0) + w_raw["nov_hrs"].fillna(0.0)
        tot_pay = (aug_pay + sep_pay + oct_pay + nov_pay).round(2)
        workers_df = pd.DataFrame(
            {
                "id": w_raw["id"], "S.No": w_raw["sno"], "Worker Name": w_raw["worker_name"].fillna(""),
                "Station": w_raw["station"].fillna("Unassigned"), "Designation": w_raw["designation"].fillna(""),
                "Owner": w_raw["owner"].fillna("Direct"), "Badge ID": w_raw["badge_id"].fillna(""),
                "Iqama No.": w_raw["iqama_no"].fillna(""), "Join Date": w_raw["join_date"].fillna(""),
                "Old Rate": w_raw["old_rate"].fillna(0.0), "New Rate": w_raw["new_rate"].fillna(0.0),
                "Eff. Rate": eff_rate, "Rate Chg?": rate_chg,
                "Hist. Hours": w_raw["hist_hrs"].fillna(0.0), "Hist. Pay": w_raw["hist_pay"].fillna(0.0),
                "Aug Hrs": w_raw["aug_hrs"].fillna(0.0), "Aug Pay": aug_pay,
                "Sep Hrs": w_raw["sep_hrs"].fillna(0.0), "Sep Pay": sep_pay,
                "Oct Hrs": w_raw["oct_hrs"].fillna(0.0), "Oct Pay": oct_pay,
                "Nov Hrs": w_raw["nov_hrs"].fillna(0.0), "Nov Pay": nov_pay,
                "Total Hrs": tot_hrs, "Total Pay": tot_pay,
            }
        )

    # Partner BL live calculations (50% profit after 5% tax)
    bl_raw = pd.read_sql_query("SELECT * FROM mp_partner_bl ORDER BY sno ASC, id ASC", conn)
    bl_monthly_50: dict[str, float] = {m: 0.0 for m in MP_ALL_PARTNER_MONTHS}
    bl_summary_rows = []
    if not bl_raw.empty:
        col_map = {
            "May": "may_hrs", "June": "jun_hrs", "July": "jul_hrs",
            "August": "aug_hrs", "September": "sep_hrs", "October": "oct_hrs", "November": "nov_hrs",
        }
        for mname, col in col_map.items():
            inv = (bl_raw[col].fillna(0.0) * bl_raw["po_rate"].fillna(0.0)).sum()
            pay = (bl_raw[col].fillna(0.0) * bl_raw["worker_rate"].fillna(0.0)).sum()
            tax = inv * 0.05
            prof = inv - pay - tax
            share50 = prof * 0.5
            bl_monthly_50[mname] = float(share50)
            bl_summary_rows.append(
                {
                    "Month": mname,
                    "Hours": float(bl_raw[col].fillna(0.0).sum()),
                    "Invoice": round(float(inv), 2),
                    "Payment": round(float(pay), 2),
                    "Tax 5%": round(float(tax), 2),
                    "Full Profit": round(float(prof), 2),
                    "50% BL Share": round(float(share50), 2),
                }
            )
    bl_summary_df = pd.DataFrame(bl_summary_rows)

    # Partner M live calculations (1/hr commission + live Nov Master check)
    m_raw = pd.read_sql_query("SELECT * FROM mp_partner_m ORDER BY sno ASC, id ASC", conn)
    m_monthly_comm: dict[str, float] = {m: 0.0 for m in MP_MONTHS}
    m_rows = []
    master_nov_lookup: dict[str, float] = {}
    if not workers_df.empty:
        for _, wr in workers_df.iterrows():
            nm = str(wr["Worker Name"]).strip().lower()
            master_nov_lookup[nm] = master_nov_lookup.get(nm, 0.0) + _fnum(wr["Nov Hrs"])
    if not m_raw.empty:
        for _, mr in m_raw.iterrows():
            wname = str(mr["worker_name"] or "")
            jun_nov = sum(_fnum(mr[c]) for c in ("jun_hrs", "jul_hrs", "aug_hrs", "sep_hrs", "oct_hrs", "nov_hrs"))
            m_nov = master_nov_lookup.get(wname.strip().lower(), 0.0)
            chk = "Match" if abs(_fnum(mr["nov_hrs"]) - m_nov) < 0.01 else "Check"
            m_rows.append(
                {
                    "id": mr["id"], "S.No": mr["sno"], "Worker Name": wname,
                    "PO Rate": _fnum(mr["po_rate"]), "Worker Rate": _fnum(mr["worker_rate"]),
                    "May": _fnum(mr["may_hrs"]), "June": _fnum(mr["jun_hrs"]), "July": _fnum(mr["jul_hrs"]),
                    "August": _fnum(mr["aug_hrs"]), "September": _fnum(mr["sep_hrs"]),
                    "October": _fnum(mr["oct_hrs"]), "November": _fnum(mr["nov_hrs"]),
                    "Total (Jun-Nov)": jun_nov, "Master Nov Hrs": m_nov, "Nov Check": chk,
                }
            )
        m_monthly_comm["August"] = float(m_raw["aug_hrs"].fillna(0.0).sum())
        m_monthly_comm["September"] = float(m_raw["sep_hrs"].fillna(0.0).sum())
        m_monthly_comm["October"] = float(m_raw["oct_hrs"].fillna(0.0).sum())
        m_monthly_comm["November"] = float(m_raw["nov_hrs"].fillna(0.0).sum())
    partner_m_df = pd.DataFrame(m_rows)

    # Executive P&L (100% cross-sheet linked)
    pnl_raw = pd.read_sql_query("SELECT * FROM mp_pnl_inputs", conn)
    pnl_map = {str(r["month_name"]): r for _, r in pnl_raw.iterrows()} if not pnl_raw.empty else {}
    pay_col_map = {"August": "Aug Pay", "September": "Sep Pay", "October": "Oct Pay", "November": "Nov Pay"}
    hrs_col_map = {"August": "Aug Hrs", "September": "Sep Hrs", "October": "Oct Hrs", "November": "Nov Hrs"}

    pnl_rows = []
    for mname in MP_MONTHS:
        pr = pnl_map.get(mname, {})
        b1 = _fnum(pr.get("bgcs1_gross") if isinstance(pr, dict) else pr["bgcs1_gross"])
        b3 = _fnum(pr.get("bgcs3_gross") if isinstance(pr, dict) else pr["bgcs3_gross"])
        az = _fnum(pr.get("partner_az") if isinstance(pr, dict) else pr["partner_az"])
        orig_chk = _fnum(pr.get("orig_payroll_check") if isinstance(pr, dict) else pr["orig_payroll_check"])
        gross = b1 + b3
        tax5 = gross * 0.05
        net_inv = gross - tax5
        payroll = float(workers_df[pay_col_map[mname]].sum()) if not workers_df.empty else 0.0
        hrs = float(workers_df[hrs_col_map[mname]].sum()) if not workers_df.empty else 0.0
        bl_s = bl_monthly_50.get(mname, 0.0)
        m_s = m_monthly_comm.get(mname, 0.0)
        tot_cost = payroll + bl_s + m_s + az
        net_prof = net_inv - tot_cost
        margin = (net_prof / net_inv * 100.0) if net_inv else 0.0
        pnl_rows.append(
            {
                "Month": mname, "Hours": round(hrs, 2),
                "BGCS 1 Gross": round(b1, 2), "BGCS 3 Gross": round(b3, 2),
                "Gross Subtotal": round(gross, 2), "Tax 5%": round(tax5, 2),
                "Net Invoice": round(net_inv, 2), "Payroll": round(payroll, 2),
                "Partner BL (50%)": round(bl_s, 2), "Partner M (1/hr)": round(m_s, 2),
                "Partner AZ": round(az, 2), "Total Cost": round(tot_cost, 2),
                "Net Profit": round(net_prof, 2), "Margin %": round(margin, 2),
                "Orig. Payroll Check": round(orig_chk, 2),
                "Variance": round(payroll - orig_chk, 2),
            }
        )
    pnl_df = pd.DataFrame(pnl_rows)

    # Audit Reconciliation (September rate upgrade impact)
    audit_rows = []
    if not workers_df.empty:
        for _, wr in workers_df.iterrows():
            old_r = _fnum(wr["Old Rate"])
            eff_r = _fnum(wr["Eff. Rate"])
            sh = _fnum(wr["Sep Hrs"])
            at_old = round(old_r * sh, 2)
            at_eff = round(eff_r * sh, 2)
            impact = round(at_eff - at_old, 2)
            status = "No Hours Logged" if sh == 0 else ("Approved Rate Increase" if old_r != eff_r else "Verified Correct")
            audit_rows.append(
                {
                    "Worker Name": wr["Worker Name"], "Designation": wr["Designation"],
                    "Old Rate": old_r, "Eff. Rate": eff_r, "Sep Hours": sh,
                    "At Old Rate": at_old, "At Eff. Rate": at_eff,
                    "Upgrade Impact": impact, "Audit Status": status,
                }
            )
    audit_df = pd.DataFrame(audit_rows)

    # ID Expiry Tracker
    id_raw = pd.read_sql_query("SELECT * FROM mp_id_expiry ORDER BY sno ASC, id ASC", conn)
    id_rows = []
    for _, er in id_raw.iterrows():
        edt = from_iso_date(er.get("expiry_date"))
        if edt is None:
            dl, st_lbl = None, "Missing Date"
        else:
            dl = (edt - ref_date).days
            st_lbl = "Expired" if dl < 0 else ("Expiring Soon" if dl <= warn_days else "Valid")
        id_rows.append(
            {
                "id": er["id"], "S.No": er["sno"], "Station": er["station"] or "",
                "Worker Name": er["worker_name"] or "", "Badge ID": er["badge_id"] or "",
                "Expiry Date": er["expiry_date"] or "", "Days Left": dl, "Status": st_lbl,
            }
        )
    id_df = pd.DataFrame(id_rows)

    return {
        "workers_df": workers_df,
        "pnl_df": pnl_df,
        "bl_raw": bl_raw,
        "bl_summary_df": bl_summary_df,
        "partner_m_df": partner_m_df,
        "audit_df": audit_df,
        "id_df": id_df,
        "meta": meta,
        "ref_date": ref_date,
    }


def export_manpower_pro_excel(views: dict[str, Any]) -> bytes:
    """Export Manpower Pro workbook preserving EXACT same format & LIVE cross-sheet formulas."""
    wb = openpyxl.Workbook()
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill("solid", fgColor="0F172A")
    sub_fill = PatternFill("solid", fgColor="1E3A5F")
    tot_fill = PatternFill("solid", fgColor="E2E8F0")
    yellow_fill = PatternFill("solid", fgColor="FEF9C3")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    title_font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    bold_font = Font(name="Calibri", size=10, bold=True, color="0F172A")

    workers_df: pd.DataFrame = views["workers_df"]
    pnl_df: pd.DataFrame = views["pnl_df"]
    bl_raw: pd.DataFrame = views["bl_raw"]
    pm_df: pd.DataFrame = views["partner_m_df"]
    id_df: pd.DataFrame = views["id_df"]
    ref_date: dt.date = views["ref_date"]

    # Pad Manpower Master to row 92 so formulas match standard layout (or grow if > 88 workers)
    w_count = max(88, len(workers_df))
    w_last_row = 4 + w_count
    w_tot_row = w_last_row + 1

    # 1. Dashboard (created first)
    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_dash.merge_cells("A1:H1")
    ws_dash["A1"] = "MANPOWER OPERATIONS & FINANCIAL DASHBOARD [LIVE FORMULAS]"
    ws_dash["A1"].fill = sub_fill
    ws_dash["A1"].font = title_font
    ws_dash["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[1].height = 28

    for c1, c2, lbl in [(1, 2, "ACTIVE ROSTER"), (3, 4, "AUG-NOV PAYROLL"), (5, 6, "AUG-NOV NET PROFIT"), (7, 8, "ID ALERTS")]:
        ws_dash.merge_cells(start_row=4, start_column=c1, end_row=4, end_column=c2)
        ws_dash.cell(4, c1, lbl).fill = hdr_fill
        ws_dash.cell(4, c1).font = hdr_font
        ws_dash.cell(4, c1).alignment = Alignment(horizontal="center")
        ws_dash.merge_cells(start_row=5, start_column=c1, end_row=5, end_column=c2)
        ws_dash.cell(5, c1).font = Font(name="Calibri", size=14, bold=True, color="0F172A")
        ws_dash.cell(5, c1).alignment = Alignment(horizontal="center")

    id_last_row = 7 + max(1, len(id_df))
    ws_dash["A5"] = f"=COUNTA('Manpower Master'!B5:B{w_last_row})"
    ws_dash["C5"] = "='Executive P&L'!F16"
    ws_dash["E5"] = "='Executive P&L'!F21"
    ws_dash["G5"] = f'=COUNTIF(\'ID Expiry Tracker\'!G8:G{id_last_row},"Expired")+COUNTIF(\'ID Expiry Tracker\'!G8:G{id_last_row},"Expiring Soon")'

    dash_hdrs = ["Month", "Hours", "Net Invoice", "Payroll", "Partner Shares", "Total Cost", "Net Profit", "Margin %"]
    for i, h in enumerate(dash_hdrs, 1):
        c = ws_dash.cell(10, i, h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = border
        c.alignment = Alignment(horizontal="center")
    mm_hrs_cols = ["O", "Q", "S", "U"]
    pnl_cols = ["B", "C", "D", "E"]
    for idx, mname in enumerate(MP_MONTHS):
        rr = 11 + idx
        mc = mm_hrs_cols[idx]
        pc = pnl_cols[idx]
        ws_dash.cell(rr, 1, mname).border = border
        ws_dash.cell(rr, 2, f"='Manpower Master'!{mc}{w_tot_row}").border = border
        ws_dash.cell(rr, 3, f"='Executive P&L'!{pc}15").border = border
        ws_dash.cell(rr, 4, f"='Executive P&L'!{pc}16").border = border
        ws_dash.cell(rr, 5, f"=SUM('Executive P&L'!{pc}17:{pc}19)").border = border
        ws_dash.cell(rr, 6, f"=D{rr}+E{rr}").border = border
        ws_dash.cell(rr, 7, f"=C{rr}-F{rr}").border = border
        ws_dash.cell(rr, 8, f"=IF(C{rr}=0,0,G{rr}/C{rr})").border = border
        ws_dash.cell(rr, 8).number_format = "0.0%"
    ws_dash.cell(15, 1, "4-Month Total").font = bold_font
    for col_i in range(2, 8):
        cl = get_column_letter(col_i)
        c = ws_dash.cell(15, col_i, f"=SUM({cl}11:{cl}14)")
        c.font = bold_font
        c.fill = tot_fill
        c.border = border
    ws_dash.cell(15, 8, "=IF(C15=0,0,G15/C15)").number_format = "0.0%"
    for col_i in range(1, 9):
        ws_dash.column_dimensions[get_column_letter(col_i)].width = 17

    # 2. Manpower Master
    ws_mm = wb.create_sheet("Manpower Master")
    ws_mm.merge_cells("A1:X1")
    ws_mm["A1"] = "MANPOWER MASTER ROSTER & PAYROLL LEDGER"
    ws_mm["A1"].fill = sub_fill
    ws_mm["A1"].font = title_font
    mm_headers = [
        "S.No", "Worker Name", "Station", "Designation", "Owner", "Badge ID", "Iqama No.", "Join Date",
        "Old Rate", "New Rate", "Eff. Rate [Auto]", "Rate Chg?", "Hist. Hours", "Hist. Pay",
        "Aug Hrs", "Aug Pay [Auto]", "Sep Hrs", "Sep Pay [Auto]", "Oct Hrs", "Oct Pay [Auto]",
        "Nov Hrs", "Nov Pay [Auto]", "Total Hrs [Auto]", "Total Pay [Auto]",
    ]
    for i, h in enumerate(mm_headers, 1):
        c = ws_mm.cell(4, i, h)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = border
        c.alignment = Alignment(horizontal="center", wrap_text=True)
    ws_mm.freeze_panes = "C5"

    for i in range(w_count):
        rr = 5 + i
        if i < len(workers_df):
            r = workers_df.iloc[i]
            ws_mm.cell(rr, 1, int(r["S.No"]))
            ws_mm.cell(rr, 2, r["Worker Name"])
            ws_mm.cell(rr, 3, r["Station"])
            ws_mm.cell(rr, 4, r["Designation"])
            ws_mm.cell(rr, 5, r["Owner"])
            ws_mm.cell(rr, 6, r["Badge ID"])
            ws_mm.cell(rr, 7, r["Iqama No."])
            ws_mm.cell(rr, 8, r["Join Date"] or None)
            ws_mm.cell(rr, 9, _fnum(r["Old Rate"]))
            ws_mm.cell(rr, 10, _fnum(r["New Rate"]))
            ws_mm.cell(rr, 13, _fnum(r["Hist. Hours"]))
            ws_mm.cell(rr, 14, _fnum(r["Hist. Pay"]))
            ws_mm.cell(rr, 15, _fnum(r["Aug Hrs"]))
            ws_mm.cell(rr, 17, _fnum(r["Sep Hrs"]))
            ws_mm.cell(rr, 19, _fnum(r["Oct Hrs"]))
            ws_mm.cell(rr, 21, _fnum(r["Nov Hrs"]))
        else:
            ws_mm.cell(rr, 1, i + 1)
        ws_mm.cell(rr, 11, f'=IF($B{rr}="","",IF(ISNUMBER(J{rr}),IF(J{rr}>0,J{rr},I{rr}),I{rr}))')
        ws_mm.cell(rr, 12, f'=IF($B{rr}="","",IF(AND(ISNUMBER(J{rr}),J{rr}>0,J{rr}<>I{rr}),"Yes","No"))')
        ws_mm.cell(rr, 16, f'=IF($B{rr}="","",ROUND(O{rr}*$I{rr},2))')
        ws_mm.cell(rr, 18, f'=IF($B{rr}="","",ROUND(Q{rr}*$K{rr},2))')
        ws_mm.cell(rr, 20, f'=IF($B{rr}="","",ROUND(S{rr}*$K{rr},2))')
        ws_mm.cell(rr, 22, f'=IF($B{rr}="","",ROUND(U{rr}*$K{rr},2))')
        ws_mm.cell(rr, 23, f'=IF($B{rr}="","",O{rr}+Q{rr}+S{rr}+U{rr})')
        ws_mm.cell(rr, 24, f'=IF($B{rr}="","",P{rr}+R{rr}+T{rr}+V{rr})')
        for c_i in (9, 10, 15, 17, 19, 21):
            ws_mm.cell(rr, c_i).fill = yellow_fill

    ws_mm.cell(w_tot_row, 2, "GRAND TOTAL (Active & New Rows)").font = bold_font
    ws_mm.cell(w_tot_row, 12, f'=COUNTIF(L5:L{w_last_row},"Yes")').font = bold_font
    for col_i in range(13, 25):
        cl = get_column_letter(col_i)
        c = ws_mm.cell(w_tot_row, col_i, f"=SUM({cl}5:{cl}{w_last_row})")
        c.font = bold_font
        c.fill = tot_fill
        c.border = border

    # 3. Partner BL
    ws_bl = wb.create_sheet("Partner BL")
    ws_bl.merge_cells("A1:AM1")
    ws_bl["A1"] = "PARTNER BL — INVOICE, TAX (5%) & 50% PROFIT SHARE [LIVE FORMULAS]"
    ws_bl["A1"].fill = sub_fill
    ws_bl["A1"].font = title_font
    bl_base = ["S.No", "Worker Name", "PO Rate", "Worker Rate"]
    for i, h in enumerate(bl_base, 1):
        ws_bl.cell(4, i, h).fill = hdr_fill
        ws_bl.cell(4, i).font = hdr_font
    m_start_cols = [5, 10, 15, 20, 25, 30, 35]
    m_db_cols = ["may_hrs", "jun_hrs", "jul_hrs", "aug_hrs", "sep_hrs", "oct_hrs", "nov_hrs"]
    for mname, sc in zip(MP_ALL_PARTNER_MONTHS, m_start_cols):
        ws_bl.merge_cells(start_row=3, start_column=sc, end_row=3, end_column=sc + 4)
        ws_bl.cell(3, sc, mname.upper()).fill = sub_fill
        ws_bl.cell(3, sc).font = hdr_font
        for off, subh in enumerate(["Hours", "Invoice", "Payment", "Tax 5%", "Profit"]):
            ws_bl.cell(4, sc + off, subh).fill = hdr_fill
            ws_bl.cell(4, sc + off).font = hdr_font

    bl_data_last = 17
    for idx in range(13):
        rr = 5 + idx
        if idx < len(bl_raw):
            br = bl_raw.iloc[idx]
            ws_bl.cell(rr, 1, int(br["sno"]))
            ws_bl.cell(rr, 2, br["worker_name"])
            ws_bl.cell(rr, 3, _fnum(br["po_rate"]))
            ws_bl.cell(rr, 4, _fnum(br["worker_rate"]))
            for sc, dcol in zip(m_start_cols, m_db_cols):
                ws_bl.cell(rr, sc, _fnum(br[dcol]))
        for sc in m_start_cols:
            hc = get_column_letter(sc)
            ic = get_column_letter(sc + 1)
            pc = get_column_letter(sc + 2)
            tc = get_column_letter(sc + 3)
            ws_bl.cell(rr, sc + 1, f"=IF(ISNUMBER({hc}{rr}),{hc}{rr}*$C{rr},0)")
            ws_bl.cell(rr, sc + 2, f"=IF(ISNUMBER({hc}{rr}),{hc}{rr}*$D{rr},0)")
            ws_bl.cell(rr, sc + 3, f"={ic}{rr}*0.05")
            ws_bl.cell(rr, sc + 4, f"={ic}{rr}-{pc}{rr}-{tc}{rr}")

    ws_bl.cell(18, 2, "TOTAL").font = bold_font
    ws_bl.cell(19, 2, "50% BL SHARE").font = bold_font
    for sc in m_start_cols:
        for off in range(5):
            cl = get_column_letter(sc + off)
            ws_bl.cell(18, sc + off, f"=SUM({cl}5:{cl}{bl_data_last})").font = bold_font
        pl = get_column_letter(sc + 4)
        ws_bl.cell(19, sc + 4, f"={pl}18*0.5").font = bold_font

    # 4. Partner M
    ws_pm = wb.create_sheet("Partner M")
    ws_pm.merge_cells("A1:N1")
    ws_pm["A1"] = "PARTNER M — COMMISSION TRACKER (1 / HOUR)"
    ws_pm["A1"].fill = sub_fill
    ws_pm["A1"].font = title_font
    pm_headers = ["S.No", "Worker Name", "PO Rate", "Worker Rate", "May", "June", "July", "August", "September", "October", "November", "Total (Jun-Nov)", "Master Nov Hrs", "Nov Check"]
    for i, h in enumerate(pm_headers, 1):
        ws_pm.cell(4, i, h).fill = hdr_fill
        ws_pm.cell(4, i).font = hdr_font
    pm_last = max(9, 4 + len(pm_df))
    for i in range(pm_last - 4):
        rr = 5 + i
        if i < len(pm_df):
            pr = pm_df.iloc[i]
            ws_pm.cell(rr, 1, int(pr["S.No"]))
            ws_pm.cell(rr, 2, pr["Worker Name"])
            ws_pm.cell(rr, 3, _fnum(pr["PO Rate"]))
            ws_pm.cell(rr, 4, _fnum(pr["Worker Rate"]))
            for off, mn in enumerate(MP_ALL_PARTNER_MONTHS):
                ws_pm.cell(rr, 5 + off, _fnum(pr[mn]))
        ws_pm.cell(rr, 12, f"=SUM(F{rr}:K{rr})")
        ws_pm.cell(rr, 13, f"=SUMIFS('Manpower Master'!$U$5:$U${w_last_row},'Manpower Master'!$B$5:$B${w_last_row},B{rr})")
        ws_pm.cell(rr, 14, f'=IF(ABS(K{rr}-M{rr})<0.01,"Match","Check")')
    pm_tot_row = pm_last + 1
    ws_pm.cell(pm_tot_row, 2, "TOTAL COMMISSION").font = bold_font
    for col_i in range(5, 13):
        cl = get_column_letter(col_i)
        ws_pm.cell(pm_tot_row, col_i, f"=SUM({cl}5:{cl}{pm_last})").font = bold_font

    # 5. Executive P&L
    ws_pnl = wb.create_sheet("Executive P&L")
    ws_pnl.merge_cells("A1:F1")
    ws_pnl["A1"] = "EXECUTIVE P&L — INVOICING, PAYROLL, PARTNER SHARES & NET PROFIT"
    ws_pnl["A1"].fill = sub_fill
    ws_pnl["A1"].font = title_font
    for i, h in enumerate(["Line Item", "August", "September", "October", "November", "4-Month Total"], 1):
        ws_pnl.cell(5, i, h).fill = hdr_fill
        ws_pnl.cell(5, i).font = hdr_font
        ws_pnl.cell(14, i, h).fill = hdr_fill
        ws_pnl.cell(14, i).font = hdr_font
    ws_pnl.cell(6, 1, "Station 1 (BGCS 1) Gross Invoice")
    ws_pnl.cell(7, 1, "Station 3 (BGCS 3) Gross Invoice")
    ws_pnl.cell(8, 1, "Gross Invoice Subtotal").font = bold_font
    ws_pnl.cell(9, 1, "Less: 5% Tax / VAT")
    ws_pnl.cell(10, 1, "Net Invoice After 5% Tax").font = bold_font
    ws_pnl.cell(15, 1, "Net Invoice Revenue").font = bold_font
    ws_pnl.cell(16, 1, "Payroll — Manpower Master [Auto]")
    ws_pnl.cell(17, 1, "Partner Share — BL (50% Profit) [Auto]")
    ws_pnl.cell(18, 1, "Partner Share — M (1/hr) [Auto]")
    ws_pnl.cell(19, 1, "Partner Share — AZ")
    ws_pnl.cell(20, 1, "Total Payable Costs").font = bold_font
    ws_pnl.cell(21, 1, "Net Operating Profit").font = bold_font
    ws_pnl.cell(22, 1, "Net Profit Margin (%)").font = bold_font
    ws_pnl.cell(27, 1, "Original Hardcoded Payroll Check")
    ws_pnl.cell(28, 1, "Variance (Master - Original)")

    bl_share_cells = ["X19", "AC19", "AH19", "AM19"]
    mm_pay_cells = [f"P{w_tot_row}", f"R{w_tot_row}", f"T{w_tot_row}", f"V{w_tot_row}"]
    pm_comm_cells = [f"H{pm_tot_row}", f"I{pm_tot_row}", f"J{pm_tot_row}", f"K{pm_tot_row}"]

    for idx, mname in enumerate(MP_MONTHS):
        c_i = 2 + idx
        cl = get_column_letter(c_i)
        prow = pnl_df[pnl_df["Month"] == mname]
        b1 = float(prow.iloc[0]["BGCS 1 Gross"]) if not prow.empty else 0.0
        b3 = float(prow.iloc[0]["BGCS 3 Gross"]) if not prow.empty else 0.0
        az = float(prow.iloc[0]["Partner AZ"]) if not prow.empty else 0.0
        oc = float(prow.iloc[0]["Orig. Payroll Check"]) if not prow.empty else 0.0
        ws_pnl.cell(6, c_i, b1).fill = yellow_fill
        ws_pnl.cell(7, c_i, b3).fill = yellow_fill
        ws_pnl.cell(8, c_i, f"={cl}6+{cl}7")
        ws_pnl.cell(9, c_i, f"={cl}8*0.05")
        ws_pnl.cell(10, c_i, f"={cl}8-{cl}9")
        ws_pnl.cell(15, c_i, f"={cl}10")
        ws_pnl.cell(16, c_i, f"='Manpower Master'!{mm_pay_cells[idx]}")
        ws_pnl.cell(17, c_i, f"='Partner BL'!{bl_share_cells[idx]}")
        ws_pnl.cell(18, c_i, f"='Partner M'!{pm_comm_cells[idx]}")
        ws_pnl.cell(19, c_i, az).fill = yellow_fill
        ws_pnl.cell(20, c_i, f"=SUM({cl}16:{cl}19)")
        ws_pnl.cell(21, c_i, f"={cl}15-{cl}20")
        ws_pnl.cell(22, c_i, f"=IF({cl}15=0,0,{cl}21/{cl}15)").number_format = "0.0%"
        ws_pnl.cell(27, c_i, oc)
        ws_pnl.cell(28, c_i, f"={cl}16-{cl}27")

    for rr in (6, 7, 8, 9, 10, 15, 16, 17, 18, 19, 20, 21, 27, 28):
        ws_pnl.cell(rr, 6, f"=SUM(B{rr}:E{rr})").font = bold_font
    ws_pnl.cell(22, 6, "=IF(F15=0,0,F21/F15)").number_format = "0.0%"
    ws_pnl.column_dimensions["A"].width = 36
    for cl in ("B", "C", "D", "E", "F"):
        ws_pnl.column_dimensions[cl].width = 16

    # 6. Audit Reconciliation
    ws_au = wb.create_sheet("Audit Reconciliation")
    ws_au.merge_cells("A1:I1")
    ws_au["A1"] = "SEPTEMBER PAYROLL AUDIT RECONCILIATION [LIVE FORMULAS]"
    ws_au["A1"].fill = sub_fill
    ws_au["A1"].font = title_font
    for i, h in enumerate(["Worker Name", "Designation", "Old Rate", "Eff. Rate", "Sep Hours", "At Old Rate", "At Eff. Rate", "Upgrade Impact", "Audit Status"], 1):
        ws_au.cell(7, i, h).fill = hdr_fill
        ws_au.cell(7, i).font = hdr_font
    for i in range(w_count):
        rr = 8 + i
        mr = 5 + i
        ws_au.cell(rr, 1, f"='Manpower Master'!B{mr}")
        ws_au.cell(rr, 2, f"='Manpower Master'!D{mr}")
        ws_au.cell(rr, 3, f"='Manpower Master'!I{mr}")
        ws_au.cell(rr, 4, f"='Manpower Master'!K{mr}")
        ws_au.cell(rr, 5, f"='Manpower Master'!Q{mr}")
        ws_au.cell(rr, 6, f"=ROUND(C{rr}*E{rr},2)")
        ws_au.cell(rr, 7, f"=ROUND(D{rr}*E{rr},2)")
        ws_au.cell(rr, 8, f"=G{rr}-F{rr}")
        ws_au.cell(rr, 9, f'=IF(E{rr}=0,"No Hours Logged",IF(C{rr}<>D{rr},"Approved Rate Increase","Verified Correct"))')

    # 7. ID Expiry Tracker
    ws_id = wb.create_sheet("ID Expiry Tracker")
    ws_id.merge_cells("A1:G1")
    ws_id["A1"] = "BADGE & ID EXPIRY COMPLIANCE TRACKER"
    ws_id["A1"].fill = sub_fill
    ws_id["A1"].font = title_font
    ws_id.cell(3, 1, "Reference Date:").font = bold_font
    ws_id.cell(3, 2, ref_date).number_format = "yyyy-mm-dd"
    for i, h in enumerate(["S.No", "Station", "Worker Name", "Badge ID", "Expiry Date", "Days Left", "Status"], 1):
        ws_id.cell(7, i, h).fill = hdr_fill
        ws_id.cell(7, i).font = hdr_font
    for i, (_, er) in enumerate(id_df.iterrows()):
        rr = 8 + i
        ws_id.cell(rr, 1, int(er["S.No"]))
        ws_id.cell(rr, 2, er["Station"])
        ws_id.cell(rr, 3, er["Worker Name"])
        ws_id.cell(rr, 4, er["Badge ID"])
        edt = from_iso_date(er["Expiry Date"])
        if edt:
            ws_id.cell(rr, 5, edt).number_format = "yyyy-mm-dd"
        ws_id.cell(rr, 6, f'=IF(ISNUMBER(E{rr}),E{rr}-$B$3,"")')
        ws_id.cell(rr, 7, f'=IF(NOT(ISNUMBER(E{rr})),"Missing Date",IF(F{rr}<0,"Expired",IF(F{rr}<=60,"Expiring Soon","Valid")))')

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()




# ---------------------------------------------------------------------------
# 6B. SECTION 6 — STATEMENT OF ACCOUNT (SOA) LOGIC
# ---------------------------------------------------------------------------

def _soa_normalize_site_label(text: str) -> str | None:
    t = re.sub(r"\s+", " ", str(text or "")).upper().strip()
    if re.search(r"BGCS\s*[-–]?\s*1\b", t):
        return "BGCS-1"
    if re.search(r"BGCS\s*[-–]?\s*3\b", t):
        return "BGCS-3"
    return None


def _soa_parse_status(raw_status: Any, amt_excl: float) -> tuple[str, str, float]:
    """Return (normalized_status, raw_note, remaining_excl_vat)."""
    if raw_status is None or str(raw_status).strip() == "":
        return ("Open", "", 0.0 if amt_excl == 0 else amt_excl)

    # Numeric value stored directly in Status cell = partial remaining amount
    if isinstance(raw_status, (int, float)):
        rem = max(0.0, float(raw_status))
        return ("Partial", f"{rem:,.2f}", rem)

    s = str(raw_status).strip()
    sl = s.lower()
    if sl == "paid":
        return ("Paid", s, 0.0)
    if sl in ("unpaid", "un-paid", "pending", "due"):
        return ("UnPaid", s, max(0.0, amt_excl))

    # Pattern like "Partial/<amount>" or plain numeric remaining amount string
    nums = re.findall(r"\d+(?:,\d{3})*(?:\.\d+)?", s)
    if nums and ("part" in sl or re.fullmatch(r"[\d,]+(?:\.\d+)?", s.replace(" ", ""))):
        rem = max(0.0, float(nums[-1].replace(",", "")))
        return ("Partial", s, rem)
    if "part" in sl:
        return ("Partial", s, max(0.0, amt_excl))

    return ("Open", s, max(0.0, amt_excl))


def parse_soa_excel(file_source: str | Path | io.BytesIO) -> dict[str, Any]:
    """Parse a Statement of Account workbook with BGCS-1 / BGCS-3 blocks."""
    wb = openpyxl.load_workbook(file_source, data_only=True)
    ws = wb["Statement of Account"] if "Statement of Account" in wb.sheetnames else wb[wb.sheetnames[0]]

    invoices: list[dict[str, Any]] = []
    debits: list[dict[str, Any]] = []
    current_site: str | None = None
    in_table = False

    def _is_header_row(row_vals: list[Any]) -> bool:
        joined = " ".join(str(x or "").lower() for x in row_vals[:7])
        return ("s#" in joined or "date" in joined) and ("invoice" in joined or "amount" in joined)

    def _format_period(val: Any) -> str:
        if val is None:
            return ""
        if isinstance(val, (dt.datetime, dt.date)):
            return val.strftime("%b-%y")
        return str(val).strip()

    for r in range(1, ws.max_row + 1):
        row_vals = [ws.cell(r, c).value for c in range(1, 13)]
        c1 = str(row_vals[0] or "").strip()

        # Detect site section header (e.g. "BGCS- 1  ...", "BGCS- 3  ...")
        site_hit = _soa_normalize_site_label(c1) if c1 and len(c1) <= 80 else None
        if site_hit and not isinstance(row_vals[0], (int, float)):
            current_site = site_hit
            in_table = False
            continue

        if current_site and _is_header_row(row_vals):
            in_table = True
            continue

        if not current_site or not in_table:
            continue

        seq_raw = row_vals[0]
        # Blank seq_raw means either subtotal row or end of block
        if seq_raw is None or str(seq_raw).strip() == "":
            # End of this site block if we hit totals or summary text
            if any(row_vals[i] is not None for i in (3, 4, 5, 8, 9, 10)):
                in_table = False
            continue

        try:
            seq_no = int(float(seq_raw))
        except Exception:
            in_table = False
            continue

        period_lbl = _format_period(row_vals[1])
        inv_raw = row_vals[2]
        inv_no = "" if inv_raw is None else (str(int(inv_raw)) if isinstance(inv_raw, float) and inv_raw.is_integer() else str(inv_raw).strip())

        amt_excl = _fnum(row_vals[3])
        vat_amt = _fnum(row_vals[4])
        tot_incl = _fnum(row_vals[5])
        if tot_incl == 0.0 and (amt_excl != 0.0 or vat_amt != 0.0):
            tot_incl = round(amt_excl + vat_amt, 2)

        status_norm, status_note, rem_excl = _soa_parse_status(row_vals[6], amt_excl)

        invoices.append(
            {
                "site": current_site,
                "seq_no": seq_no,
                "period_label": period_lbl,
                "invoice_no": inv_no,
                "amount_excl_vat": round(amt_excl, 2),
                "vat_amount": round(vat_amt, 2),
                "total_incl_vat": round(tot_incl, 2),
                "status": status_norm,
                "status_note": status_note,
                "remaining_excl_vat": round(rem_excl, 2),
                "remarks": "",
            }
        )

        # Right-hand Debit / Payment block (columns H..K = index 7..10)
        deb_date = _format_period(row_vals[7])
        deb_excl = _fnum(row_vals[8])
        deb_vat = _fnum(row_vals[9])
        deb_tot = _fnum(row_vals[10])
        if deb_excl != 0.0 or deb_tot != 0.0:
            if deb_tot == 0.0:
                deb_tot = round(deb_excl + deb_vat, 2)
            debits.append(
                {
                    "site": current_site,
                    "seq_no": len([d for d in debits if d["site"] == current_site]) + 1,
                    "debit_date": deb_date,
                    "debit_excl_vat": round(deb_excl, 2),
                    "vat_amount": round(deb_vat, 2),
                    "total_incl_vat": round(deb_tot, 2),
                    "reference": "",
                    "remarks": "",
                }
            )

    return {"invoices": invoices, "debits": debits}


def save_soa_bundle_to_db(bundle: dict[str, Any], replace: bool = True, db_path: Path = DB_PATH) -> dict[str, int]:
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    conn = get_conn(db_path)
    if replace:
        conn.execute("DELETE FROM soa_invoices")
        conn.execute("DELETE FROM soa_debits")

    invs = bundle.get("invoices", [])
    debs = bundle.get("debits", [])
    for row in invs:
        conn.execute(
            """
            INSERT INTO soa_invoices (
                site, seq_no, period_label, invoice_no, amount_excl_vat,
                vat_amount, total_incl_vat, status, status_note, remaining_excl_vat, remarks, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                row["site"], row.get("seq_no"), row.get("period_label", ""), row.get("invoice_no", ""),
                float(row.get("amount_excl_vat", 0.0)), float(row.get("vat_amount", 0.0)),
                float(row.get("total_incl_vat", 0.0)), row.get("status", "Open"),
                row.get("status_note", ""), float(row.get("remaining_excl_vat", 0.0)),
                row.get("remarks", ""), now_iso,
            ),
        )
    for row in debs:
        conn.execute(
            """
            INSERT INTO soa_debits (
                site, seq_no, debit_date, debit_excl_vat, vat_amount,
                total_incl_vat, reference, remarks, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                row["site"], row.get("seq_no"), row.get("debit_date", ""),
                float(row.get("debit_excl_vat", 0.0)), float(row.get("vat_amount", 0.0)),
                float(row.get("total_incl_vat", 0.0)), row.get("reference", ""),
                row.get("remarks", ""), now_iso,
            ),
        )
    conn.commit()
    conn.close()
    return {"invoices": len(invs), "debits": len(debs)}


def insert_soa_invoice(record: dict[str, Any], db_path: Path = DB_PATH) -> None:
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    conn = get_conn(db_path)
    next_seq = conn.execute(
        "SELECT COALESCE(MAX(seq_no), 0) + 1 FROM soa_invoices WHERE site = ?",
        (record["site"],),
    ).fetchone()[0]
    conn.execute(
        """
        INSERT INTO soa_invoices (
            site, seq_no, period_label, invoice_no, amount_excl_vat,
            vat_amount, total_incl_vat, status, status_note, remaining_excl_vat, remarks, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            record["site"], int(record.get("seq_no") or next_seq),
            record.get("period_label", ""), record.get("invoice_no", ""),
            float(record.get("amount_excl_vat", 0.0)), float(record.get("vat_amount", 0.0)),
            float(record.get("total_incl_vat", 0.0)), record.get("status", "UnPaid"),
            record.get("status_note", ""), float(record.get("remaining_excl_vat", 0.0)),
            record.get("remarks", ""), now_iso,
        ),
    )
    conn.commit()
    conn.close()


def update_soa_invoice(inv_id: int, record: dict[str, Any], db_path: Path = DB_PATH) -> None:
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    conn = get_conn(db_path)
    conn.execute(
        """
        UPDATE soa_invoices SET
            site=?, seq_no=?, period_label=?, invoice_no=?, amount_excl_vat=?,
            vat_amount=?, total_incl_vat=?, status=?, status_note=?, remaining_excl_vat=?,
            remarks=?, updated_at=?
        WHERE id=?
        """,
        (
            record["site"], int(record.get("seq_no") or 1),
            record.get("period_label", ""), record.get("invoice_no", ""),
            float(record.get("amount_excl_vat", 0.0)), float(record.get("vat_amount", 0.0)),
            float(record.get("total_incl_vat", 0.0)), record.get("status", "Open"),
            record.get("status_note", ""), float(record.get("remaining_excl_vat", 0.0)),
            record.get("remarks", ""), now_iso, int(inv_id),
        ),
    )
    conn.commit()
    conn.close()


def delete_soa_invoice(inv_id: int, db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    conn.execute("DELETE FROM soa_invoices WHERE id=?", (int(inv_id),))
    conn.commit()
    conn.close()


def insert_soa_debit(record: dict[str, Any], db_path: Path = DB_PATH) -> None:
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    conn = get_conn(db_path)
    next_seq = conn.execute(
        "SELECT COALESCE(MAX(seq_no), 0) + 1 FROM soa_debits WHERE site = ?",
        (record["site"],),
    ).fetchone()[0]
    conn.execute(
        """
        INSERT INTO soa_debits (
            site, seq_no, debit_date, debit_excl_vat, vat_amount,
            total_incl_vat, reference, remarks, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            record["site"], int(record.get("seq_no") or next_seq),
            record.get("debit_date", ""), float(record.get("debit_excl_vat", 0.0)),
            float(record.get("vat_amount", 0.0)), float(record.get("total_incl_vat", 0.0)),
            record.get("reference", ""), record.get("remarks", ""), now_iso,
        ),
    )
    conn.commit()
    conn.close()


def update_soa_debit(deb_id: int, record: dict[str, Any], db_path: Path = DB_PATH) -> None:
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    conn = get_conn(db_path)
    conn.execute(
        """
        UPDATE soa_debits SET
            site=?, seq_no=?, debit_date=?, debit_excl_vat=?, vat_amount=?,
            total_incl_vat=?, reference=?, remarks=?, updated_at=?
        WHERE id=?
        """,
        (
            record["site"], int(record.get("seq_no") or 1),
            record.get("debit_date", ""), float(record.get("debit_excl_vat", 0.0)),
            float(record.get("vat_amount", 0.0)), float(record.get("total_incl_vat", 0.0)),
            record.get("reference", ""), record.get("remarks", ""), now_iso, int(deb_id),
        ),
    )
    conn.commit()
    conn.close()


def delete_soa_debit(deb_id: int, db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    conn.execute("DELETE FROM soa_debits WHERE id=?", (int(deb_id),))
    conn.commit()
    conn.close()


def load_soa_views(vat_rate: float = 0.15, db_path: Path = DB_PATH) -> dict[str, Any]:
    conn = get_conn(db_path)
    inv_df = pd.read_sql_query("SELECT * FROM soa_invoices ORDER BY site, seq_no, id", conn)
    deb_df = pd.read_sql_query("SELECT * FROM soa_debits ORDER BY site, seq_no, id", conn)
    conn.close()

    sites = ["BGCS-1", "BGCS-3"]
    if not inv_df.empty:
        extra_sites = [s for s in inv_df["site"].dropna().unique().tolist() if s not in sites]
        sites.extend(sorted(extra_sites))

    site_summaries: list[dict[str, Any]] = []
    for st_name in sites:
        sub_i = inv_df[inv_df["site"] == st_name] if not inv_df.empty else pd.DataFrame()
        sub_d = deb_df[deb_df["site"] == st_name] if not deb_df.empty else pd.DataFrame()
        inv_ex = float(sub_i["amount_excl_vat"].sum()) if not sub_i.empty else 0.0
        inv_vat = float(sub_i["vat_amount"].sum()) if not sub_i.empty else 0.0
        inv_tot = float(sub_i["total_incl_vat"].sum()) if not sub_i.empty else 0.0
        deb_ex = float(sub_d["debit_excl_vat"].sum()) if not sub_d.empty else 0.0
        deb_vat = float(sub_d["vat_amount"].sum()) if not sub_d.empty else 0.0
        deb_tot = float(sub_d["total_incl_vat"].sum()) if not sub_d.empty else 0.0
        bal_ex = round(inv_ex - deb_ex, 2)
        bal_tot = round(bal_ex * (1.0 + vat_rate), 2)
        status_rem_ex = float(sub_i["remaining_excl_vat"].sum()) if not sub_i.empty else 0.0
        unpaid_cnt = int((sub_i["status"] == "UnPaid").sum()) if not sub_i.empty else 0
        partial_cnt = int((sub_i["status"] == "Partial").sum()) if not sub_i.empty else 0
        paid_cnt = int((sub_i["status"] == "Paid").sum()) if not sub_i.empty else 0
        coll_pct = (deb_tot / inv_tot * 100.0) if inv_tot > 0 else 0.0
        variance_ex = round(bal_ex - status_rem_ex, 2)
        site_summaries.append(
            {
                "site": st_name,
                "invoiced_excl": round(inv_ex, 2),
                "invoiced_vat": round(inv_vat, 2),
                "invoiced_incl": round(inv_tot, 2),
                "debit_excl": round(deb_ex, 2),
                "debit_vat": round(deb_vat, 2),
                "debit_incl": round(deb_tot, 2),
                "balance_excl": bal_ex,
                "balance_incl": bal_tot,
                "status_rem_excl": round(status_rem_ex, 2),
                "variance_excl": variance_ex,
                "paid_count": paid_cnt,
                "partial_count": partial_cnt,
                "unpaid_count": unpaid_cnt,
                "collection_pct": round(coll_pct, 1),
            }
        )

    tot_inv_ex = round(sum(s["invoiced_excl"] for s in site_summaries), 2)
    tot_inv_vat = round(sum(s["invoiced_vat"] for s in site_summaries), 2)
    tot_inv_tot = round(sum(s["invoiced_incl"] for s in site_summaries), 2)
    tot_deb_ex = round(sum(s["debit_excl"] for s in site_summaries), 2)
    tot_deb_vat = round(sum(s["debit_vat"] for s in site_summaries), 2)
    tot_deb_tot = round(sum(s["debit_incl"] for s in site_summaries), 2)
    tot_bal_ex = round(tot_inv_ex - tot_deb_ex, 2)
    tot_bal_tot = round(tot_bal_ex * (1.0 + vat_rate), 2)
    tot_coll_pct = round((tot_deb_tot / tot_inv_tot * 100.0), 1) if tot_inv_tot > 0 else 0.0
    tot_unpaid_cnt = sum(s["unpaid_count"] for s in site_summaries)
    tot_partial_cnt = sum(s["partial_count"] for s in site_summaries)
    tot_var_ex = round(sum(s["variance_excl"] for s in site_summaries), 2)

    return {
        "invoices": inv_df,
        "debits": deb_df,
        "site_summaries": site_summaries,
        "totals": {
            "invoiced_excl": tot_inv_ex,
            "invoiced_vat": tot_inv_vat,
            "invoiced_incl": tot_inv_tot,
            "debit_excl": tot_deb_ex,
            "debit_vat": tot_deb_vat,
            "debit_incl": tot_deb_tot,
            "balance_excl": tot_bal_ex,
            "balance_incl": tot_bal_tot,
            "collection_pct": tot_coll_pct,
            "unpaid_count": tot_unpaid_cnt,
            "partial_count": tot_partial_cnt,
            "variance_excl": tot_var_ex,
        },
    }


def export_soa_excel(views: dict[str, Any], vat_rate: float = 0.15) -> bytes:
    """Export Statement of Account with live Excel formulas matching original layout."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Statement of Account"
    ws.views.sheetView[0].showGridLines = True

    navy_fill = PatternFill("solid", fgColor="1E3A5F")
    sub_fill = PatternFill("solid", fgColor="EFF4FA")
    tot_fill = PatternFill("solid", fgColor="DCE6F2")
    banner_fill = PatternFill("solid", fgColor="FEF3C7")
    thin = Side(border_style="thin", color="CBD5E1")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.merge_cells("A1:L1")
    ws["A1"] = "STATEMENT OF ACCOUNT"
    ws["A1"].font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    ws["A1"].fill = navy_fill
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:L2")
    ws["A2"] = f"Generated: {dt.date.today().strftime('%d-%b-%Y')} | Currency: SAR | VAT Rate: {int(vat_rate*100)}%"
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="334155")
    ws["A2"].fill = sub_fill
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")

    inv_df = views["invoices"]
    deb_df = views["debits"]
    sites = [s["site"] for s in views["site_summaries"]] or ["BGCS-1", "BGCS-3"]

    col_widths = [6, 11, 12, 16, 15, 17, 18, 12, 15, 14, 17, 17]
    for idx, w in enumerate(col_widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = w

    headers = [
        "S#", "Date", "Invoice#", "TOTAL AMOUNT\n(SAR)", f"VAT {int(vat_rate*100)}%\n(SAR)",
        "Total Amount\nWith VAT (SAR)", "Status / Rem", "Debit Date",
        "Debit\n(SAR)", f"VAT {int(vat_rate*100)}%\n(SAR)", "Total Debit\nWith VAT (SAR)", "BALANCE (SAR)"
    ]

    cur_row = 4
    total_rows_by_site: list[tuple[str, int]] = []

    for site_name in sites:
        ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=12)
        c = ws.cell(cur_row, 1, f"{site_name} — STATEMENT OF ACCOUNT")
        c.font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[cur_row].height = 24
        cur_row += 1

        for ci, h in enumerate(headers, 1):
            hc = ws.cell(cur_row, ci, h)
            hc.font = Font(name="Calibri", size=9.5, bold=True, color="1E293B")
            hc.fill = sub_fill
            hc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            hc.border = bdr
        ws.row_dimensions[cur_row].height = 30
        cur_row += 1

        sub_i = inv_df[inv_df["site"] == site_name].reset_index(drop=True) if not inv_df.empty else pd.DataFrame()
        sub_d = deb_df[deb_df["site"] == site_name].reset_index(drop=True) if not deb_df.empty else pd.DataFrame()
        n_rows = max(len(sub_i), len(sub_d), 1)
        data_start = cur_row

        for i in range(n_rows):
            r_idx = cur_row + i
            if i < len(sub_i):
                ir = sub_i.iloc[i]
                ws.cell(r_idx, 1, int(ir["seq_no"] or i + 1)).alignment = Alignment(horizontal="center")
                ws.cell(r_idx, 2, ir["period_label"] or "").alignment = Alignment(horizontal="center")
                ws.cell(r_idx, 3, ir["invoice_no"] or "").alignment = Alignment(horizontal="center")
                amt = float(ir["amount_excl_vat"] or 0.0)
                if amt != 0.0:
                    ws.cell(r_idx, 4, amt).number_format = "#,##0.00"
                    ws.cell(r_idx, 5, f"=ROUND(D{r_idx}*{vat_rate},2)").number_format = "#,##0.00"
                    ws.cell(r_idx, 6, f"=IFERROR(ROUND(D{r_idx}+E{r_idx},2),\"\")").number_format = "#,##0.00"
                ws.cell(r_idx, 7, ir["status_note"] or ir["status"] or "").alignment = Alignment(horizontal="center")

            if i < len(sub_d):
                dr = sub_d.iloc[i]
                ws.cell(r_idx, 8, dr["debit_date"] or "").alignment = Alignment(horizontal="center")
                damt = float(dr["debit_excl_vat"] or 0.0)
                if damt != 0.0:
                    ws.cell(r_idx, 9, damt).number_format = "#,##0.00"
                    ws.cell(r_idx, 10, f"=ROUND(I{r_idx}*{vat_rate},2)").number_format = "#,##0.00"
                    ws.cell(r_idx, 11, f"=IFERROR(ROUND(I{r_idx}+J{r_idx},2),\"\")").number_format = "#,##0.00"

            for ci in range(1, 13):
                ws.cell(r_idx, ci).border = bdr
                ws.cell(r_idx, ci).font = Font(name="Calibri", size=10)

        data_end = cur_row + n_rows - 1
        tot_r = data_end + 1
        ws.cell(tot_r, 1, "TOTAL").font = Font(name="Calibri", size=10, bold=True)
        ws.cell(tot_r, 4, f"=ROUND(SUM(D{data_start}:D{data_end}),2)").number_format = "#,##0.00"
        ws.cell(tot_r, 5, f"=ROUND(SUM(E{data_start}:E{data_end}),2)").number_format = "#,##0.00"
        ws.cell(tot_r, 6, f"=ROUND(SUM(F{data_start}:F{data_end}),2)").number_format = "#,##0.00"
        ws.cell(tot_r, 9, f"=ROUND(SUM(I{data_start}:I{data_end}),2)").number_format = "#,##0.00"
        ws.cell(tot_r, 10, f"=ROUND(SUM(J{data_start}:J{data_end}),2)").number_format = "#,##0.00"
        ws.cell(tot_r, 11, f"=ROUND(SUM(K{data_start}:K{data_end}),2)").number_format = "#,##0.00"
        ws.cell(tot_r, 12, f"=ROUND(F{tot_r}-K{tot_r},2)").number_format = "#,##0.00"

        # Put site remaining excl & incl VAT in top two rows of Balance col
        ws.cell(data_start, 12, f"=ROUND(D{tot_r}-I{tot_r},2)").number_format = "#,##0.00"
        ws.cell(data_start, 12).font = Font(name="Calibri", size=10, bold=True, color="991B1B")
        if n_rows >= 2:
            ws.cell(data_start + 1, 12, f"=ROUND(F{tot_r}-K{tot_r},2)").number_format = "#,##0.00"
            ws.cell(data_start + 1, 12).font = Font(name="Calibri", size=10, bold=True, color="1E3A5F")

        for ci in range(1, 13):
            tc = ws.cell(tot_r, ci)
            tc.fill = tot_fill
            tc.border = bdr
            tc.font = Font(name="Calibri", size=10, bold=True)

        total_rows_by_site.append((site_name, tot_r))
        cur_row = tot_r + 2

    # Combined Summary Banner
    if total_rows_by_site:
        excl_expr = "+".join(f"(D{r}-I{r})" for _, r in total_rows_by_site)
        incl_expr = "+".join(f"(F{r}-K{r})" for _, r in total_rows_by_site)
        ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=9)
        ws.cell(cur_row, 1, "COMBINED REMAINING BALANCE (EXCL. VAT)").font = Font(name="Calibri", size=11, bold=True)
        ws.cell(cur_row, 1).fill = banner_fill
        ws.merge_cells(start_row=cur_row, start_column=10, end_row=cur_row, end_column=12)
        ws.cell(cur_row, 10, f"=ROUND({excl_expr},2)").number_format = "#,##0.00"
        ws.cell(cur_row, 10).font = Font(name="Calibri", size=11, bold=True)
        ws.cell(cur_row, 10).fill = banner_fill
        cur_row += 1
        ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=9)
        ws.cell(cur_row, 1, f"COMBINED REMAINING BALANCE (WITH {int(vat_rate*100)}% VAT)").font = Font(name="Calibri", size=11, bold=True, color="991B1B")
        ws.cell(cur_row, 1).fill = banner_fill
        ws.merge_cells(start_row=cur_row, start_column=10, end_row=cur_row, end_column=12)
        ws.cell(cur_row, 10, f"=ROUND({incl_expr},2)").number_format = "#,##0.00"
        ws.cell(cur_row, 10).font = Font(name="Calibri", size=11, bold=True, color="991B1B")
        ws.cell(cur_row, 10).fill = banner_fill

    # Sheet 2: Executive Summary
    ws2 = wb.create_sheet("Summary")
    ws2.append(["Site", "Invoiced (Excl. VAT)", "VAT", "Invoiced (Incl. VAT)", "Debits (Incl. VAT)", "Balance (Excl. VAT)", "Balance (Incl. VAT)", "Collection %", "Unpaid Months"])
    for c in range(1, 10):
        ws2.cell(1, c).font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        ws2.cell(1, c).fill = navy_fill
    for s in views["site_summaries"]:
        ws2.append([
            s["site"], s["invoiced_excl"], s["invoiced_vat"], s["invoiced_incl"],
            s["debit_incl"], s["balance_excl"], s["balance_incl"], s["collection_pct"], s["unpaid_count"]
        ])
    for r in range(2, ws2.max_row + 1):
        for c in range(2, 8):
            ws2.cell(r, c).number_format = "#,##0.00"
    for col_i, w in enumerate([14, 20, 14, 20, 19, 19, 19, 13, 14], 1):
        ws2.column_dimensions[openpyxl.utils.get_column_letter(col_i)].width = w

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_soa_printable_html(views: dict[str, Any], vat_rate: float = 0.15) -> str:
    """Create a clean print-to-PDF HTML Statement of Account."""
    import html as _html
    t = views["totals"]
    inv_df = views["invoices"]
    deb_df = views["debits"]

    site_blocks = []
    for s in views["site_summaries"]:
        sn = _html.escape(s["site"])
        sub_i = inv_df[inv_df["site"] == s["site"]] if not inv_df.empty else pd.DataFrame()
        sub_d = deb_df[deb_df["site"] == s["site"]] if not deb_df.empty else pd.DataFrame()
        rows_html = ""
        for _, r in sub_i.iterrows():
            if float(r["amount_excl_vat"] or 0) == 0 and not str(r["invoice_no"] or "").strip():
                continue
            st_txt = _html.escape(str(r["status_note"] or r["status"] or ""))
            color = "#15803d" if r["status"] == "Paid" else ("#b45309" if r["status"] == "Partial" else "#b91c1c")
            rows_html += (
                f"<tr><td>{int(r['seq_no'] or 0)}</td><td>{_html.escape(str(r['period_label'] or ''))}</td>"
                f"<td>{_html.escape(str(r['invoice_no'] or '—'))}</td>"
                f"<td style='text-align:right'>{float(r['amount_excl_vat']):,.2f}</td>"
                f"<td style='text-align:right'>{float(r['vat_amount']):,.2f}</td>"
                f"<td style='text-align:right'><strong>{float(r['total_incl_vat']):,.2f}</strong></td>"
                f"<td style='color:{color};font-weight:600'>{st_txt}</td></tr>"
            )
        deb_html = ""
        for _, d in sub_d.iterrows():
            deb_html += (
                f"<tr><td>{int(d['seq_no'] or 0)}</td><td>{_html.escape(str(d['debit_date'] or '—'))}</td>"
                f"<td style='text-align:right'>{float(d['debit_excl_vat']):,.2f}</td>"
                f"<td style='text-align:right'>{float(d['vat_amount']):,.2f}</td>"
                f"<td style='text-align:right'><strong>{float(d['total_incl_vat']):,.2f}</strong></td></tr>"
            )
        site_blocks.append(f"""
        <div class='card'>
          <h2>{sn} — Account Ledger</h2>
          <div class='subgrid'>
            <div>Invoiced (incl. VAT): <b>SAR {s['invoiced_incl']:,.2f}</b></div>
            <div>Received (incl. VAT): <b>SAR {s['debit_incl']:,.2f}</b></div>
            <div>Balance (excl. VAT): <b>SAR {s['balance_excl']:,.2f}</b></div>
            <div>Balance (incl. VAT): <b style='color:#b91c1c'>SAR {s['balance_incl']:,.2f}</b></div>
          </div>
          <table>
            <thead><tr><th>#</th><th>Period</th><th>Invoice #</th><th style='text-align:right'>Amount (SAR)</th><th style='text-align:right'>VAT {int(vat_rate*100)}%</th><th style='text-align:right'>Total w/ VAT</th><th>Status</th></tr></thead>
            <tbody>{rows_html or "<tr><td colspan='7'>No invoices recorded.</td></tr>"}</tbody>
          </table>
          <h3>Payments / Debits ({sn})</h3>
          <table>
            <thead><tr><th>#</th><th>Date</th><th style='text-align:right'>Debit (SAR)</th><th style='text-align:right'>VAT {int(vat_rate*100)}%</th><th style='text-align:right'>Total w/ VAT</th></tr></thead>
            <tbody>{deb_html or "<tr><td colspan='5'>No payments recorded.</td></tr>"}</tbody>
          </table>
        </div>
        """)

    return f"""<!DOCTYPE html>
<html lang='en'>
<head>
<meta charset='utf-8'>
<title>Statement of Account — {dt.date.today()}</title>
<style>
  body {{ font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Arial, sans-serif; color:#1e293b; margin:24px; background:#f8fafc; }}
  .header {{ background:#1e3a5f; color:#fff; padding:20px 24px; border-radius:10px; margin-bottom:18px; }}
  .header h1 {{ margin:0; font-size:22px; }}
  .header p {{ margin:6px 0 0; opacity:.88; font-size:13px; }}
  .kpis {{ display:grid; grid-template-columns:repeat(4,1fr); gap:12px; margin-bottom:18px; }}
  .kpi {{ background:#fff; border:1px solid #cbd5e1; border-left:4px solid #1e3a5f; padding:12px 14px; border-radius:8px; }}
  .kpi.red {{ border-left-color:#b91c1c; }}
  .kpi .lbl {{ font-size:11px; text-transform:uppercase; color:#64748b; }}
  .kpi .val {{ font-size:18px; font-weight:700; margin-top:4px; }}
  .card {{ background:#fff; border:1px solid #cbd5e1; border-radius:10px; padding:16px 18px; margin-bottom:18px; }}
  .subgrid {{ display:grid; grid-template-columns:repeat(4,1fr); gap:8px; font-size:12.5px; background:#f1f5f9; padding:8px 12px; border-radius:6px; margin-bottom:10px; }}
  table {{ width:100%; border-collapse:collapse; font-size:12px; margin-top:6px; }}
  th, td {{ border:1px solid #e2e8f0; padding:6px 8px; text-align:left; }}
  th {{ background:#f1f5f9; }}
  h2 {{ margin:0 0 8px; font-size:16px; color:#1e3a5f; }}
  h3 {{ margin:14px 0 4px; font-size:13px; color:#334155; }}
  @media print {{ body {{ background:#fff; margin:8mm; }} .card {{ break-inside:avoid; }} }}
</style>
</head>
<body>
  <div class='header'>
    <h1>Statement of Account</h1>
    <p>Generated: {dt.date.today().strftime('%d %b %Y')} • Currency: SAR • VAT Rate: {int(vat_rate*100)}% • Press Ctrl+P → Save as PDF</p>
  </div>
  <div class='kpis'>
    <div class='kpi'><div class='lbl'>Total Invoiced (w/ VAT)</div><div class='val'>SAR {t['invoiced_incl']:,.2f}</div></div>
    <div class='kpi'><div class='lbl'>Payments Received (w/ VAT)</div><div class='val'>SAR {t['debit_incl']:,.2f}</div></div>
    <div class='kpi red'><div class='lbl'>Balance (excl. VAT)</div><div class='val'>SAR {t['balance_excl']:,.2f}</div></div>
    <div class='kpi red'><div class='lbl'>Balance (w/ VAT)</div><div class='val'>SAR {t['balance_incl']:,.2f}</div></div>
  </div>
  {''.join(site_blocks)}
</body>
</html>"""





# ---------------------------------------------------------------------------
# 6C. SECTION 7 — EMPLOYEE & DRIVER COMPLIANCE LOGIC
# ---------------------------------------------------------------------------

def _clean_id_str(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    s = str(val).strip()
    if s.lower() in ("nan", "none", "nat"):
        return ""
    if s.endswith(".0") and s[:-2].isdigit():
        return s[:-2]
    return s


def _norm_emp_site(val: Any) -> str:
    s = _clean_id_str(val)
    su = s.upper().replace("  ", " ")
    if su in ("BGCS 1", "BGCS-1", "BGCS1"):
        return "BGCS-1"
    if su in ("BGCS 3", "BGCS-3", "BGCS3"):
        return "BGCS-3"
    return s


def _safe_iso_dt(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    if isinstance(val, dt.datetime):
        return val.date().isoformat()
    if isinstance(val, dt.date):
        return val.isoformat()
    s = str(val).strip()
    if not s or s.lower() in ("nan", "none", "nat", "released"):
        return ""
    ts = pd.to_datetime(s, errors='coerce')
    return ts.date().isoformat() if pd.notna(ts) else ""


def parse_emp_compliance_excel(file_source: str | Path | io.BytesIO) -> list[dict[str, Any]]:
    xl = pd.ExcelFile(file_source)
    sheet_name = "Master Employee Directory" if "Master Employee Directory" in xl.sheet_names else xl.sheet_names[0]
    df = pd.read_excel(xl, sheet_name=sheet_name)
    col_map = {str(c).strip().lower(): c for c in df.columns}

    def _get(row: Any, *keys: str) -> Any:
        for k in keys:
            if k in col_map:
                return row[col_map[k]]
        return None

    records: list[dict[str, Any]] = []
    for _, row in df.iterrows():
        name = _clean_id_str(_get(row, "full name", "name", "employee name"))
        if not name:
            continue
        records.append({
            "emp_id": _clean_id_str(_get(row, "employee id", "emp id", "id")),
            "full_name": name,
            "category": _clean_id_str(_get(row, "category")) or "Unassigned",
            "designation": _clean_id_str(_get(row, "designation", "role", "trade")),
            "status": _clean_id_str(_get(row, "status")) or "Active",
            "site": _norm_emp_site(_get(row, "site / station", "site", "station")),
            "iqama_no": _clean_id_str(_get(row, "iqama no", "iqama", "iqama number")),
            "iqama_expiry": _safe_iso_dt(_get(row, "iqama expiry")),
            "aramco_id": _clean_id_str(_get(row, "aramco id")),
            "aramco_expiry": _safe_iso_dt(_get(row, "aramco id expiry", "aramco expiry")),
            "license_expiry": _safe_iso_dt(_get(row, "license expiry", "licence expiry")),
            "vehicle_no": _clean_id_str(_get(row, "assigned vehicle no", "vehicle no", "plate no")),
            "vehicle_type": _clean_id_str(_get(row, "vehicle type")),
            "phone": _clean_id_str(_get(row, "phone", "mobile")),
            "email": _clean_id_str(_get(row, "email")),
            "nationality": _clean_id_str(_get(row, "nationality")),
            "join_date": _safe_iso_dt(_get(row, "join date")),
            "release_date": _safe_iso_dt(_get(row, "release date")),
            "rate": _clean_id_str(_get(row, "rate")),
            "source_flag": _clean_id_str(_get(row, "compliance flag", "flag")),
        })
    return records


def save_emp_compliance_to_db(records: list[dict[str, Any]], replace: bool = True, db_path: Path = DB_PATH) -> int:
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    conn = get_conn(db_path)
    if replace:
        conn.execute("DELETE FROM emp_compliance")
    for r in records:
        conn.execute(
            """
            INSERT INTO emp_compliance (
                emp_id, full_name, category, designation, status, site,
                iqama_no, iqama_expiry, aramco_id, aramco_expiry, license_expiry,
                vehicle_no, vehicle_type, phone, email, nationality,
                join_date, release_date, rate, source_flag, updated_at
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """,
            (
                r.get("emp_id", ""), r["full_name"], r.get("category", ""), r.get("designation", ""),
                r.get("status", "Active"), r.get("site", ""), r.get("iqama_no", ""),
                r.get("iqama_expiry", ""), r.get("aramco_id", ""), r.get("aramco_expiry", ""),
                r.get("license_expiry", ""), r.get("vehicle_no", ""), r.get("vehicle_type", ""),
                r.get("phone", ""), r.get("email", ""), r.get("nationality", ""),
                r.get("join_date", ""), r.get("release_date", ""), r.get("rate", ""),
                r.get("source_flag", ""), now_iso,
            ),
        )
    conn.commit()
    conn.close()
    return len(records)


def insert_emp_record(r: dict[str, Any], db_path: Path = DB_PATH) -> None:
    save_emp_compliance_to_db([r], replace=False, db_path=db_path)


def update_emp_record(rec_id: int, r: dict[str, Any], db_path: Path = DB_PATH) -> None:
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    conn = get_conn(db_path)
    conn.execute(
        """
        UPDATE emp_compliance SET
            emp_id=?, full_name=?, category=?, designation=?, status=?, site=?,
            iqama_no=?, iqama_expiry=?, aramco_id=?, aramco_expiry=?, license_expiry=?,
            vehicle_no=?, vehicle_type=?, phone=?, email=?, nationality=?,
            join_date=?, release_date=?, rate=?, updated_at=?
        WHERE id=?
        """,
        (
            r.get("emp_id", ""), r["full_name"], r.get("category", ""), r.get("designation", ""),
            r.get("status", "Active"), r.get("site", ""), r.get("iqama_no", ""),
            r.get("iqama_expiry", ""), r.get("aramco_id", ""), r.get("aramco_expiry", ""),
            r.get("license_expiry", ""), r.get("vehicle_no", ""), r.get("vehicle_type", ""),
            r.get("phone", ""), r.get("email", ""), r.get("nationality", ""),
            r.get("join_date", ""), r.get("release_date", ""), r.get("rate", ""),
            now_iso, int(rec_id),
        ),
    )
    conn.commit()
    conn.close()


def delete_emp_record(rec_id: int, db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    conn.execute("DELETE FROM emp_compliance WHERE id=?", (int(rec_id),))
    conn.commit()
    conn.close()


def compute_emp_compliance_views(
    as_of_date: dt.date | None = None,
    warn_days: int = 60,
    db_path: Path = DB_PATH,
) -> dict[str, Any]:
    ref_date = as_of_date or dt.date.today()
    conn = get_conn(db_path)
    df = pd.read_sql_query("SELECT * FROM emp_compliance ORDER BY emp_id, id", conn)
    conn.close()

    if df.empty:
        return {
            "df": df,
            "alerts_df": pd.DataFrame(),
            "kpis": {
                "total": 0, "active": 0, "compliant": 0,
                "expiring_soon": 0, "expired": 0, "missing_iqama": 0, "action_items": 0,
            },
        }

    def _eval_row(row: Any) -> tuple[str, str, int | None]:
        flags: list[str] = []
        severity = 0  # 0 OK, 1 missing, 2 expiring, 3 expired
        min_days: int | None = None

        iq = str(row.get("iqama_no") or "").strip()
        if not iq:
            flags.append("Missing Iqama")
            severity = max(severity, 1)

        for lbl, col in [("Iqama", "iqama_expiry"), ("Aramco ID", "aramco_expiry"), ("License", "license_expiry")]:
            iso = str(row.get(col) or "").strip()
            if not iso:
                continue
            d = from_iso_date(iso)
            if not d:
                continue
            diff = (d - ref_date).days
            if min_days is None or diff < min_days:
                min_days = diff
            if diff < 0:
                flags.append(f"{lbl} EXPIRED ({iso})")
                severity = max(severity, 3)
            elif diff <= warn_days:
                flags.append(f"{lbl} Expiring in {diff}d ({iso})")
                severity = max(severity, 2)

        if severity == 3:
            bucket = "Expired"
        elif severity == 2:
            bucket = "Expiring Soon"
        elif severity == 1:
            bucket = "Missing Iqama"
        else:
            bucket = "Compliant"

        detail = "; ".join(flags) if flags else "Compliant / OK"
        return bucket, detail, min_days

    buckets, details, days_list = [], [], []
    for _, row in df.iterrows():
        b, det, md = _eval_row(row)
        buckets.append(b)
        details.append(det)
        days_list.append(md)

    df["compliance_bucket"] = buckets
    df["live_flag"] = details
    df["nearest_expiry_days"] = days_list

    alerts_df = df[df["compliance_bucket"] != "Compliant"].copy()
    pri_map = {"Expired": 1, "Expiring Soon": 2, "Missing Iqama": 3}
    if not alerts_df.empty:
        alerts_df["priority_rank"] = alerts_df["compliance_bucket"].map(pri_map).fillna(9)
        alerts_df = alerts_df.sort_values(["priority_rank", "nearest_expiry_days"], na_position="last").reset_index(drop=True)

    kpis = {
        "total": len(df),
        "active": int((df["status"].astype(str).str.lower() == "active").sum()),
        "compliant": int((df["compliance_bucket"] == "Compliant").sum()),
        "expiring_soon": int((df["compliance_bucket"] == "Expiring Soon").sum()),
        "expired": int((df["compliance_bucket"] == "Expired").sum()),
        "missing_iqama": int((df["iqama_no"].astype(str).str.strip() == "").sum()),
        "action_items": len(alerts_df),
    }
    return {"df": df, "alerts_df": alerts_df, "kpis": kpis}


def export_emp_compliance_excel(views: dict[str, Any], as_of_date: dt.date, warn_days: int) -> bytes:
    from openpyxl.styles import Font, PatternFill

    df = views["df"]
    alerts_df = views["alerts_df"]
    k = views["kpis"]
    wb = openpyxl.Workbook()
    navy = PatternFill("solid", fgColor="1E3A5F")

    ws1 = wb.active
    ws1.title = "Executive Summary"
    ws1.append(["Metric", "Value"])
    ws1["A1"].font = ws1["B1"].font = Font(bold=True, color="FFFFFF")
    ws1["A1"].fill = ws1["B1"].fill = navy
    for label, val in [
        ("Audit As-Of Date", str(as_of_date)),
        ("Expiry Warning Window (Days)", warn_days),
        ("Total Workforce", k["total"]),
        ("Active Headcount", k["active"]),
        ("Compliant / OK", k["compliant"]),
        ("Expiring Soon", k["expiring_soon"]),
        ("Expired Documents", k["expired"]),
        ("Missing Iqama", k["missing_iqama"]),
        ("Total Action Items", k["action_items"]),
    ]:
        ws1.append([label, val])
    ws1.column_dimensions["A"].width = 32
    ws1.column_dimensions["B"].width = 18

    ws2 = wb.create_sheet("Master Directory")
    cols = [
        "emp_id", "full_name", "category", "designation", "status", "site",
        "iqama_no", "iqama_expiry", "aramco_id", "aramco_expiry", "license_expiry",
        "vehicle_no", "vehicle_type", "phone", "nationality", "compliance_bucket", "live_flag",
    ]
    headers = [c.replace("_", " ").title() for c in cols]
    ws2.append(headers)
    for ci in range(1, len(headers) + 1):
        ws2.cell(1, ci).font = Font(bold=True, color="FFFFFF")
        ws2.cell(1, ci).fill = navy
    if not df.empty:
        for _, r in df.iterrows():
            ws2.append([r.get(c, "") for c in cols])

    ws3 = wb.create_sheet("Expiry Action Roster")
    ws3.append(headers)
    for ci in range(1, len(headers) + 1):
        ws3.cell(1, ci).font = Font(bold=True, color="FFFFFF")
        ws3.cell(1, ci).fill = navy
    if not alerts_df.empty:
        for _, r in alerts_df.iterrows():
            ws3.append([r.get(c, "") for c in cols])

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_emp_compliance_html(views: dict[str, Any], as_of_date: dt.date, warn_days: int) -> str:
    import html as _html
    k = views["kpis"]
    adf = views["alerts_df"]
    rows = ""
    if not adf.empty:
        for _, r in adf.iterrows():
            b = str(r.get("compliance_bucket", ""))
            col = "#b91c1c" if b == "Expired" else ("#b45309" if b == "Expiring Soon" else "#6d28d9")
            rows += (
                f"<tr><td>{_html.escape(str(r.get('emp_id','')))}</td>"
                f"<td><strong>{_html.escape(str(r.get('full_name','')))}</strong></td>"
                f"<td>{_html.escape(str(r.get('category','')))}</td>"
                f"<td>{_html.escape(str(r.get('site','')))}</td>"
                f"<td>{_html.escape(str(r.get('vehicle_no','')))}</td>"
                f"<td style='color:{col};font-weight:700'>{_html.escape(b)}</td>"
                f"<td>{_html.escape(str(r.get('live_flag','')))}</td></tr>"
            )
    return f"""<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'>
<title>HR Compliance Action Report — {as_of_date}</title>
<style>
body{{font-family:-apple-system,Segoe UI,Arial,sans-serif;margin:22px;color:#1e293b;background:#f8fafc}}
.hdr{{background:#1e3a5f;color:#fff;padding:18px 22px;border-radius:10px;margin-bottom:16px}}
.hdr h1{{margin:0;font-size:21px}} .hdr p{{margin:5px 0 0;font-size:12.5px;opacity:.9}}
.kpis{{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-bottom:16px}}
.kpi{{background:#fff;border:1px solid #cbd5e1;border-left:4px solid #1e3a5f;padding:10px 12px;border-radius:8px}}
.kpi.r{{border-left-color:#b91c1c}} .kpi.a{{border-left-color:#b45309}} .kpi.p{{border-left-color:#6d28d9}}
.lbl{{font-size:11px;color:#64748b;text-transform:uppercase}} .val{{font-size:20px;font-weight:700;margin-top:3px}}
table{{width:100%;border-collapse:collapse;background:#fff;font-size:11.5px}}
th,td{{border:1px solid #e2e8f0;padding:6px 8px;text-align:left}} th{{background:#f1f5f9}}
@media print{{body{{background:#fff;margin:8mm}}}}
</style></head><body>
<div class='hdr'><h1>Employee & Driver Compliance Action Report</h1>
<p>As-Of Date: {as_of_date} • Renewal Window: {warn_days} days • Press Ctrl+P → Save as PDF</p></div>
<div class='kpis'>
  <div class='kpi'><div class='lbl'>Total Workforce</div><div class='val'>{k['total']}</div></div>
  <div class='kpi r'><div class='lbl'>Expired</div><div class='val'>{k['expired']}</div></div>
  <div class='kpi a'><div class='lbl'>Expiring ≤{warn_days}d</div><div class='val'>{k['expiring_soon']}</div></div>
  <div class='kpi p'><div class='lbl'>Missing Iqama</div><div class='val'>{k['missing_iqama']}</div></div>
</div>
<table><thead><tr><th>ID</th><th>Name</th><th>Category</th><th>Site</th><th>Vehicle</th><th>Priority</th><th>Action Details</th></tr></thead>
<tbody>{rows or "<tr><td colspan='7'>All employees are compliant!</td></tr>"}</tbody></table>
</body></html>"""





# ---------------------------------------------------------------------------
# 6D. SECTION 8 — MAINTENANCE & PMS LOGS LOGIC
# ---------------------------------------------------------------------------

PMS_CHECKLIST_ITEMS = [
    "Engine Oil Changed",
    "Oil Filter Replaced",
    "Fuel Filter Replaced",
    "Air Filter Cleaned / Replaced",
    "Brake System & Pads Inspection",
    "Tire Pressure, Tread & Wheel Alignment",
    "Battery Condition & Terminals",
    "Radiator & Coolant Level Check",
    "Transmission / Gear Oil Check",
    "Lights, Horn & Safety Equipment Inspection",
]


def _pms_looks_like_plate(text: str) -> bool:
    t = str(text or "").strip().upper()
    return bool(re.match(r"^\d{3,4}\s*[A-Z]{2,3}$", t))


def _pms_parse_km(val: Any) -> tuple[int | None, str]:
    if val is None:
        return None, ""
    raw = str(val).strip()
    digits = re.sub(r"[^\d]", "", raw)
    if digits:
        return int(digits), raw
    return None, raw


def _pms_flag_record(plate: str, driver: str, km: int | None, maint_date: str) -> str:
    flags: list[str] = []
    p = str(plate or "").strip()
    d = str(driver or "").strip()
    if not p:
        flags.append("Missing Plate No")
    elif not any(ch.isdigit() for ch in p) and _pms_looks_like_plate(d):
        flags.append("Swapped Plate/Driver")
    if not maint_date:
        flags.append("Missing Date")
    if km is None:
        flags.append("Missing KM")
    elif km >= 1_000_000:
        flags.append("High Mileage (1M+ km)")
    return "; ".join(flags) if flags else "OK"


def parse_pms_excel(file_source: str | Path | io.BytesIO) -> list[dict[str, Any]]:
    """Parse multi-tab PMS workbook matching the 10-point Preventive Maintenance form."""
    import json as _json

    wb = openpyxl.load_workbook(file_source, data_only=True)
    records: list[dict[str, Any]] = []

    for sn in wb.sheetnames:
        ws = wb[sn]
        # Skip blank template sheet named "PMS"
        if sn.strip().upper() == "PMS":
            continue

        plate = str(ws["C6"].value or "").strip()
        maint_date = _safe_iso_dt(ws["H6"].value)
        driver = str(ws["C7"].value or "").strip()
        veh_type = str(ws["H7"].value or "").strip()
        km_val, km_raw = _pms_parse_km(ws["C8"].value)
        site = _norm_emp_site(ws["H8"].value)
        mechanic = str(ws["C20"].value or "").strip()
        sign_date = _safe_iso_dt(ws["C22"].value)

        checklist: list[dict[str, Any]] = []
        items_done = 0
        for idx in range(10):
            rr = 10 + idx
            desc = str(ws.cell(rr, 2).value or PMS_CHECKLIST_ITEMS[idx]).strip()
            svc = str(ws.cell(rr, 4).value or "").strip()
            chk_raw = ws.cell(rr, 7).value
            checked = bool(chk_raw is True or str(chk_raw).strip().lower() in ("true", "yes", "✓", "done", "1"))
            rem = str(ws.cell(rr, 8).value or "").strip()
            done = bool(checked or svc)
            if done:
                items_done += 1
            checklist.append({
                "no": idx + 1,
                "description": desc,
                "service": svc,
                "checked": checked,
                "remarks": rem,
            })

        # Skip totally empty tabs
        if not any([plate, driver, maint_date, mechanic, items_done]):
            continue

        data_flag = _pms_flag_record(plate, driver, km_val, maint_date)
        records.append({
            "tab_ref": sn.strip(),
            "plate_no": plate,
            "driver_name": driver,
            "vehicle_type": veh_type,
            "site": site,
            "maint_date": maint_date or sign_date,
            "km_record": km_val,
            "km_raw": km_raw,
            "mechanic_name": mechanic,
            "sign_date": sign_date,
            "items_done": items_done,
            "checklist_json": _json.dumps(checklist, ensure_ascii=False),
            "data_flag": data_flag,
            "remarks": "",
        })
    return records


def save_pms_logs_to_db(records: list[dict[str, Any]], replace: bool = True, db_path: Path = DB_PATH) -> int:
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    conn = get_conn(db_path)
    if replace:
        conn.execute("DELETE FROM pms_logs")
    for r in records:
        conn.execute(
            """
            INSERT INTO pms_logs (
                tab_ref, plate_no, driver_name, vehicle_type, site, maint_date,
                km_record, km_raw, mechanic_name, sign_date, items_done,
                checklist_json, data_flag, remarks, updated_at
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """,
            (
                r.get("tab_ref", ""), r.get("plate_no", ""), r.get("driver_name", ""),
                r.get("vehicle_type", ""), r.get("site", ""), r.get("maint_date", ""),
                r.get("km_record"), r.get("km_raw", ""), r.get("mechanic_name", ""),
                r.get("sign_date", ""), int(r.get("items_done", 0)),
                r.get("checklist_json", "[]"), r.get("data_flag", "OK"),
                r.get("remarks", ""), now_iso,
            ),
        )
    conn.commit()
    conn.close()
    return len(records)


def load_pms_df(db_path: Path = DB_PATH) -> pd.DataFrame:
    conn = get_conn(db_path)
    df = pd.read_sql_query("SELECT * FROM pms_logs ORDER BY maint_date DESC, plate_no, id", conn)
    conn.close()
    return df


def update_pms_log(log_id: int, r: dict[str, Any], db_path: Path = DB_PATH) -> None:
    now_iso = dt.datetime.now().isoformat(timespec="seconds")
    conn = get_conn(db_path)
    conn.execute(
        """
        UPDATE pms_logs SET
            tab_ref=?, plate_no=?, driver_name=?, vehicle_type=?, site=?, maint_date=?,
            km_record=?, km_raw=?, mechanic_name=?, sign_date=?, items_done=?,
            checklist_json=?, data_flag=?, remarks=?, updated_at=?
        WHERE id=?
        """,
        (
            r.get("tab_ref", ""), r.get("plate_no", ""), r.get("driver_name", ""),
            r.get("vehicle_type", ""), r.get("site", ""), r.get("maint_date", ""),
            r.get("km_record"), r.get("km_raw", ""), r.get("mechanic_name", ""),
            r.get("sign_date", ""), int(r.get("items_done", 0)),
            r.get("checklist_json", "[]"), r.get("data_flag", "OK"),
            r.get("remarks", ""), now_iso, int(log_id),
        ),
    )
    conn.commit()
    conn.close()


def delete_pms_log(log_id: int, db_path: Path = DB_PATH) -> None:
    conn = get_conn(db_path)
    conn.execute("DELETE FROM pms_logs WHERE id=?", (int(log_id),))
    conn.commit()
    conn.close()


def export_pms_excel(df: pd.DataFrame) -> bytes:
    import json as _json
    from openpyxl.styles import Font, PatternFill

    wb = openpyxl.Workbook()
    navy = PatternFill("solid", fgColor="1E3A5F")
    ws1 = wb.active
    ws1.title = "PMS Summary"
    cols1 = ["tab_ref", "plate_no", "driver_name", "vehicle_type", "site", "maint_date", "km_record", "items_done", "mechanic_name", "data_flag", "remarks"]
    hdr1 = ["Tab", "Plate No", "Driver Name", "Vehicle Type", "Site", "Maint. Date", "KM Reading", "Items Done (/10)", "Mechanic", "Data Check", "Remarks"]
    ws1.append(hdr1)
    for ci in range(1, len(hdr1) + 1):
        ws1.cell(1, ci).font = Font(bold=True, color="FFFFFF")
        ws1.cell(1, ci).fill = navy
    if not df.empty:
        for _, r in df.iterrows():
            ws1.append([r.get(c, "") for c in cols1])

    ws2 = wb.create_sheet("10-Point Checklist")
    hdr2 = ["Plate No", "Maint. Date", "Item #", "Description", "Service Action", "Checked", "Remarks"]
    ws2.append(hdr2)
    for ci in range(1, len(hdr2) + 1):
        ws2.cell(1, ci).font = Font(bold=True, color="FFFFFF")
        ws2.cell(1, ci).fill = navy
    if not df.empty:
        for _, r in df.iterrows():
            try:
                items = _json.loads(r.get("checklist_json") or "[]")
            except Exception:
                items = []
            for it in items:
                ws2.append([
                    r.get("plate_no", ""), r.get("maint_date", ""), it.get("no", ""),
                    it.get("description", ""), it.get("service", ""),
                    "Yes" if it.get("checked") else "No", it.get("remarks", ""),
                ])

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def build_pms_printable_html(df: pd.DataFrame) -> str:
    import html as _html
    rows = ""
    if not df.empty:
        for _, r in df.iterrows():
            fl = str(r.get("data_flag") or "OK")
            col = "#15803d" if fl == "OK" else ("#b45309" if "High" in fl else "#b91c1c")
            km_txt = f"{int(r['km_record']):,}" if pd.notna(r.get("km_record")) else "—"
            rows += (
                f"<tr><td>{_html.escape(str(r.get('tab_ref') or ''))}</td>"
                f"<td><strong>{_html.escape(str(r.get('plate_no') or 'MISSING'))}</strong></td>"
                f"<td>{_html.escape(str(r.get('driver_name') or '—'))}</td>"
                f"<td>{_html.escape(str(r.get('vehicle_type') or '—'))}</td>"
                f"<td>{_html.escape(str(r.get('site') or '—'))}</td>"
                f"<td>{_html.escape(str(r.get('maint_date') or '—'))}</td>"
                f"<td style='text-align:right'>{km_txt}</td>"
                f"<td style='text-align:center'>{int(r.get('items_done') or 0)}/10</td>"
                f"<td>{_html.escape(str(r.get('mechanic_name') or '—'))}</td>"
                f"<td style='color:{col};font-weight:600'>{_html.escape(fl)}</td></tr>"
            )
    total_cnt = len(df)
    ok_cnt = int((df["data_flag"] == "OK").sum()) if not df.empty else 0
    flagged_cnt = total_cnt - ok_cnt
    return f"""<!DOCTYPE html><html lang='en'><head><meta charset='utf-8'>
<title>Preventive Maintenance Report — {dt.date.today()}</title>
<style>
body{{font-family:-apple-system,Segoe UI,Arial,sans-serif;margin:22px;color:#1e293b;background:#f8fafc}}
.hdr{{background:#1e3a5f;color:#fff;padding:18px 22px;border-radius:10px;margin-bottom:14px}}
.hdr h1{{margin:0;font-size:21px}} .hdr p{{margin:5px 0 0;font-size:12.5px;opacity:.9}}
.kpis{{display:grid;grid-template-columns:repeat(3,1fr);gap:10px;margin-bottom:14px}}
.kpi{{background:#fff;border:1px solid #cbd5e1;border-left:4px solid #1e3a5f;padding:10px 12px;border-radius:8px}}
.kpi.g{{border-left-color:#15803d}} .kpi.r{{border-left-color:#b91c1c}}
.lbl{{font-size:11px;color:#64748b;text-transform:uppercase}} .val{{font-size:20px;font-weight:700;margin-top:3px}}
table{{width:100%;border-collapse:collapse;background:#fff;font-size:11.5px}}
th,td{{border:1px solid #e2e8f0;padding:6px 8px;text-align:left}} th{{background:#f1f5f9}}
@media print{{body{{background:#fff;margin:8mm}}}}
</style></head><body>
<div class='hdr'><h1>Preventive Maintenance (PMS) Fleet Report</h1>
<p>Generated: {dt.date.today()} • 10-Point Service Checklist • Press Ctrl+P → Save as PDF</p></div>
<div class='kpis'>
  <div class='kpi'><div class='lbl'>Total PMS Logs</div><div class='val'>{total_cnt}</div></div>
  <div class='kpi g'><div class='lbl'>Clean Records</div><div class='val'>{ok_cnt}</div></div>
  <div class='kpi r'><div class='lbl'>Flagged / Review</div><div class='val'>{flagged_cnt}</div></div>
</div>
<table><thead><tr><th>Tab</th><th>Plate No</th><th>Driver</th><th>Type</th><th>Site</th><th>Date</th><th style='text-align:right'>KM</th><th>Done</th><th>Mechanic</th><th>Check</th></tr></thead>
<tbody>{rows or "<tr><td colspan='10'>No PMS logs recorded.</td></tr>"}</tbody></table>
</body></html>"""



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



    st.markdown(
        """
        <style>
        /* FSAK POLISH PASS */
        .block-container {
            padding-top: 1.4rem !important;
            padding-bottom: 2.2rem !important;
        }
        /* Single balanced row on desktop + clean hover lift (no clashing top border) */
        .kpi-grid {
            grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)) !important;
            gap: 12px !important;
        }
        .kpi-card {
            border-top: 1px solid #E2E8F0 !important;
            transition: transform 0.16s ease, box-shadow 0.16s ease !important;
        }
        .kpi-card:hover {
            transform: translateY(-2px);
            box-shadow: 0 10px 24px rgba(15, 23, 42, 0.08) !important;
        }
        .kpi-card.info, .kpi-card.blue { border-left: 4px solid #2563EB !important; }
        .kpi-card.ok, .kpi-card.green { border-left: 4px solid #16A34A !important; }
        .kpi-card.warn, .kpi-card.amber { border-left: 4px solid #D97706 !important; }
        .kpi-card.danger, .kpi-card.red { border-left: 4px solid #DC2626 !important; }
        .kpi-card.purple { border-left: 4px solid #7C3AED !important; }

        /* Sleek sidebar navigation pills (hide native radio circle dots) */
        section[data-testid="stSidebar"] div[role="radiogroup"] > label > div:first-child {
            display: none !important;
        }
        section[data-testid="stSidebar"] div[role="radiogroup"] > label {
            border-radius: 10px !important;
            padding: 9px 13px !important;
            margin-bottom: 5px !important;
            border: 1px solid rgba(148, 163, 184, 0.16) !important;
            background: rgba(255, 255, 255, 0.04) !important;
            transition: background 0.15s ease, border-color 0.15s ease !important;
        }
        section[data-testid="stSidebar"] div[role="radiogroup"] > label:hover {
            background: rgba(59, 130, 246, 0.16) !important;
            border-color: rgba(96, 165, 250, 0.45) !important;
        }
        section[data-testid="stSidebar"] div[role="radiogroup"] > label:has(input:checked) {
            background: linear-gradient(135deg, #2563EB, #1D4ED8) !important;
            border-color: #60A5FA !important;
            box-shadow: 0 4px 12px rgba(37, 99, 235, 0.35) !important;
        }
        section[data-testid="stSidebar"] div[role="radiogroup"] > label:has(input:checked) p {
            color: #FFFFFF !important;
            font-weight: 700 !important;
        }

        /* Clean inline alert chip list */
        .fsak-alert-box {
            background: #FEF2F2;
            border: 1px solid #FECACA;
            border-left: 5px solid #DC2626;
            border-radius: 10px;
            padding: 12px 16px;
            margin: 8px 0 16px 0;
        }
        .fsak-alert-title {
            color: #991B1B;
            font-weight: 700;
            font-size: 14px;
            margin-bottom: 8px;
        }
        .fsak-alert-chips {
            display: flex;
            flex-wrap: wrap;
            gap: 8px;
        }
        .fsak-alert-chip {
            background: #FFFFFF;
            border: 1px solid #FCA5A5;
            color: #991B1B;
            font-size: 12px;
            font-weight: 600;
            padding: 4px 10px;
            border-radius: 999px;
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
            q = s1.text_input("Search Plate, Driver, or Iqama", placeholder="e.g. 1234 ABC, Driver Name, 2500...")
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



# ---------------------------------------------------------------------------
# 6B. UI — SECTION 3 (SAUDI GOVERNMENT DOCUMENTS)
# ---------------------------------------------------------------------------

def render_gov_documents_section(st: Any, px: Any) -> None:
    with st.sidebar:
        st.divider()
        st.markdown("**🏛️ Gov. Docs Controls**")
        warn_days = st.slider("Expiry warning window (days)", 30, 180, 90, step=15, key="gov_warn_days")
        as_of_date = st.date_input("As-of date", value=dt.date.today(), key="gov_as_of_date")

    render_hero_banner(
        st,
        "🏛️ Saudi Government Documents",
        "Central register for company certificates, licenses, tax clearances, and regulatory renewals.",
        ["Private SQLite DB", f"Warning: ≤{warn_days}d", f"As of {as_of_date.isoformat()}"],
    )

    df_all = load_gov_docs_df(as_of_date=as_of_date, warn_days=warn_days)

    total_n = len(df_all)
    expired_n = int((df_all["Status"] == "EXPIRED").sum()) if not df_all.empty else 0
    soon_n = int(df_all["Status"].astype(str).str.startswith("Expiring Soon").sum()) if not df_all.empty else 0
    valid_active_n = (
        int(df_all["Status"].isin(["VALID", "ACTIVE / NO EXPIRY", "SNAPSHOT / REPORT"]).sum())
        if not df_all.empty
        else 0
    )
    missing_n = int((df_all["Status"] == "MISSING / TO UPLOAD").sum()) if not df_all.empty else 0

    render_kpi_cards(
        st,
        [
            ("Total Tracked", total_n, "All certificates & checklist items", "info"),
            ("Valid / Active", valid_active_n, "Valid, permanent, or current snapshot", "ok"),
            (f"Expiring Soon (≤{warn_days}d)", soon_n, "Plan renewal ahead of deadline", "warn"),
            ("Expired / Missing", expired_n + missing_n, f"{expired_n} expired · {missing_n} missing", "danger"),
        ],
    )

    if expired_n > 0:
        exp_list = df_all.loc[df_all["Status"] == "EXPIRED", "Document Name"].head(6).tolist()
        chips_html = "".join(f'<span class="fsak-alert-chip">{html_lib.escape(str(nm))}</span>' for nm in exp_list)
        st.markdown(
            f'<div class="fsak-alert-box">'
            f'<div class="fsak-alert-title">⚠️ Urgent Renewal Needed ({expired_n} Expired)</div>'
            f'<div class="fsak-alert-chips">{chips_html}</div>'
            f'</div>',
            unsafe_allow_html=True,
        )

    tab_reg, tab_prev_gov, tab_crud, tab_io, tab_missing = st.tabs(
        [
            "📋 Register & Alerts",
            "👁️ Preview & Attach PDF",
            "➕ Add / Edit Document",
            "📥 Import / Export Excel",
            f"📑 Missing Checklist ({missing_n})",
        ]
    )

    with tab_prev_gov:
        st.markdown("#### Attach & Preview Saudi Government Certificate PDF / Image")
        render_bulk_upload_widget(st, df_all, "gov_documents", "gov", "Document Name", "Document / Cert No.", "gov_bulk")
        if df_all.empty:
            st.info("Import your government documents register first under **📥 Import / Export Excel**.")
        else:
            p_opts = {
                int(r["id"]): f"#{int(r['id'])} — {r['Document Name']} [{r['Status']}]"
                for _, r in df_all.iterrows()
            }
            p_id = st.selectbox("Select Government Document", list(p_opts.keys()), format_func=lambda k: p_opts[k], key="gov_prev_sel")
            p_row = df_all[df_all["id"] == p_id].iloc[0]
            st.caption(
                f"**Authority:** {p_row['Issuing Authority']}  |  **Ref:** {p_row['Document / Cert No.'] or '—'}  |  "
                f"**Expiry:** {p_row['Expiry Date'] or p_row['Expiry Type']}  |  **Status:** {p_row['Status']}"
            )
            if p_row["Drive Folder / Link"]:
                st.markdown(f"[Open Google Drive Folder]({p_row['Drive Folder / Link']})")
            up_gov = st.file_uploader(
                "Upload PDF / JPG / PNG copy (stored privately on app disk — never sent to GitHub)",
                type=["pdf", "png", "jpg", "jpeg"],
                key=f"gov_file_up_{p_id}",
            )
            if up_gov is not None and st.button("💾 Save Attachment to Record", type="primary", key=f"gov_file_save_{p_id}"):
                saved_p = save_uploaded_doc_file(up_gov, "gov", p_id)
                update_local_file_path("gov_documents", p_id, saved_p)
                st.success(f"Attached `{up_gov.name}` to **{p_row['Document Name']}**!")
                st.rerun()
            render_doc_preview_widget(st, p_row.get("local_file_path"), title=f"gov_{p_id}")

    with tab_reg:
        if df_all.empty:
            st.info(
                "No government documents are loaded yet. Open **📥 Import / Export Excel** to import your private "
                "`FSAK_Government_Documents_Register.xlsx` file, or add records manually under **➕ Add / Edit Document**."
            )
        else:
            c1, c2, c3 = st.columns([2, 1.5, 1.5])
            with c1:
                search_q = st.text_input("Search document, authority, or cert no.", placeholder="e.g. ZATCA, GOSI, TGA, CR...")
            with c2:
                auth_options = ["All Authorities"] + sorted(a for a in df_all["Issuing Authority"].unique() if a)
                sel_auth = st.selectbox("Issuing Authority", auth_options)
            with c3:
                status_options = ["All Statuses"] + sorted(df_all["Status"].unique().tolist())
                sel_status = st.selectbox("Status Filter", status_options)

            filtered = df_all.copy()
            if search_q:
                ql = search_q.strip().lower()
                mask = (
                    filtered["Document Name"].str.lower().str.contains(ql, na=False)
                    | filtered["Issuing Authority"].str.lower().str.contains(ql, na=False)
                    | filtered["Document / Cert No."].str.lower().str.contains(ql, na=False)
                    | filtered["Secondary Ref / ID"].str.lower().str.contains(ql, na=False)
                    | filtered["Notes"].str.lower().str.contains(ql, na=False)
                )
                filtered = filtered[mask]
            if sel_auth != "All Authorities":
                filtered = filtered[filtered["Issuing Authority"] == sel_auth]
            if sel_status != "All Statuses":
                filtered = filtered[filtered["Status"] == sel_status]

            display_cols = [
                "Document Name",
                "Issuing Authority",
                "Document / Cert No.",
                "Issue Date",
                "Expiry Date",
                "Status",
                "Days Left",
                "Drive File Name",
                "Notes",
            ]
            styled = filtered[display_cols].style.map(_style_gov_status, subset=["Status"])
            st.dataframe(styled, use_container_width=True, hide_index=True, height=420)

            render_quick_download_vault(
                st, filtered, "Document Name", "Document / Cert No.",
                key_prefix="gov_vault",
                heading="⬇️ Download Original Certificates (Uploaded Copy + Drive Backup)",
            )

            chart_left, chart_right = st.columns([1.2, 1])
            with chart_left:
                bucket_counts = (
                    df_all["Status"]
                    .apply(lambda s: "Expiring Soon" if str(s).startswith("Expiring Soon") else str(s))
                    .value_counts()
                    .reset_index()
                )
                bucket_counts.columns = ["Status", "Count"]
                color_map = {
                    "VALID": "#16A34A",
                    "ACTIVE / NO EXPIRY": "#2563EB",
                    "SNAPSHOT / REPORT": "#7C3AED",
                    "Expiring Soon": "#D97706",
                    "EXPIRED": "#DC2626",
                    "MISSING / TO UPLOAD": "#64748B",
                    "NO DATE SET": "#94A3B8",
                }
                fig = px.pie(
                    bucket_counts,
                    names="Status",
                    values="Count",
                    hole=0.52,
                    title="Government Document Status Breakdown",
                    color="Status",
                    color_discrete_map=color_map,
                )
                fig.update_layout(margin=dict(t=40, b=10, l=10, r=10), height=300)
                st.plotly_chart(fig, use_container_width=True)

            with chart_right:
                st.markdown("#### Quick Status Legend")
                st.markdown(
                    """
- **EXPIRED** — Past expiry date; renew immediately.
- **Expiring Soon** — Within your warning window.
- **VALID** — Fixed expiry date with plenty of time left.
- **ACTIVE / NO EXPIRY** — Permanent or annual-confirmation document.
- **SNAPSHOT / REPORT** — Point-in-time government extract.
- **MISSING / TO UPLOAD** — Not yet found in Drive / pending upload.
                    """
                )

    with tab_crud:
        mode = st.radio("Action", ["Add New Document", "Edit / Delete Existing"], horizontal=True, key="gov_crud_mode")

        if mode == "Add New Document":
            with st.form("gov_add_form", clear_on_submit=True):
                c1, c2 = st.columns(2)
                with c1:
                    doc_name = st.text_input("Document Name *", placeholder="e.g. Municipal License (Baladiya)")
                    authority = st.text_input("Issuing Authority *", placeholder="e.g. Ministry of Municipalities (Balady)")
                    category = st.selectbox("Category", GOV_DOC_CATEGORIES)
                    doc_no = st.text_input("Document / Certificate No.")
                    sec_ref = st.text_input("Secondary Ref / ID (optional)")
                with c2:
                    exp_type = st.selectbox("Validity Type", GOV_EXPIRY_TYPES)
                    has_issue = st.checkbox("Has Issue Date", value=True)
                    issue_dt = st.date_input("Issue Date", value=dt.date.today()) if has_issue else None
                    has_expiry = st.checkbox("Has Fixed Expiry Date", value=(exp_type == "Fixed Expiry Date"))
                    expiry_dt = st.date_input("Expiry Date", value=dt.date.today() + dt.timedelta(days=365)) if has_expiry else None
                    drive_fname = st.text_input("Drive File Name (optional)")
                    drive_link = st.text_input("Drive Folder / Link (optional)")
                notes = st.text_area("Notes / Renewal Remarks (optional)")
                submitted = st.form_submit_button("💾 Save Government Document", type="primary")
                if submitted:
                    if not doc_name.strip() or not authority.strip():
                        st.error("Document Name and Issuing Authority are required.")
                    else:
                        insert_gov_doc(
                            {
                                "doc_category": category,
                                "document_name": doc_name,
                                "issuing_authority": authority,
                                "document_number": doc_no,
                                "secondary_ref": sec_ref,
                                "issue_date": issue_dt.isoformat() if issue_dt else None,
                                "expiry_date": expiry_dt.isoformat() if expiry_dt else None,
                                "expiry_type": exp_type,
                                "drive_file_name": drive_fname,
                                "drive_folder_link": drive_link,
                                "notes": notes,
                            }
                        )
                        st.success(f"Saved **{doc_name}**!")
                        st.rerun()
        else:
            if df_all.empty:
                st.info("No records available to edit yet.")
            else:
                options = {
                    int(r["id"]): f"#{int(r['id'])} — {r['Document Name']} ({r['Issuing Authority']})"
                    for _, r in df_all.iterrows()
                }
                sel_id = st.selectbox("Select Document", list(options.keys()), format_func=lambda k: options[k])
                row = df_all[df_all["id"] == sel_id].iloc[0]

                with st.form("gov_edit_form"):
                    c1, c2 = st.columns(2)
                    with c1:
                        doc_name = st.text_input("Document Name *", value=str(row["Document Name"]))
                        authority = st.text_input("Issuing Authority *", value=str(row["Issuing Authority"]))
                        cat_idx = GOV_DOC_CATEGORIES.index(row["Category"]) if row["Category"] in GOV_DOC_CATEGORIES else 0
                        category = st.selectbox("Category", GOV_DOC_CATEGORIES, index=cat_idx)
                        doc_no = st.text_input("Document / Certificate No.", value=str(row["Document / Cert No."]))
                        sec_ref = st.text_input("Secondary Ref / ID", value=str(row["Secondary Ref / ID"]))
                    with c2:
                        et_idx = GOV_EXPIRY_TYPES.index(row["Expiry Type"]) if row["Expiry Type"] in GOV_EXPIRY_TYPES else 0
                        exp_type = st.selectbox("Validity Type", GOV_EXPIRY_TYPES, index=et_idx)
                        cur_issue = from_iso_date(row["Issue Date"])
                        has_issue = st.checkbox("Has Issue Date", value=cur_issue is not None, key=f"hi_{sel_id}")
                        issue_dt = st.date_input("Issue Date", value=cur_issue or dt.date.today(), key=f"id_{sel_id}") if has_issue else None
                        cur_exp = from_iso_date(row["Expiry Date"])
                        has_exp = st.checkbox("Has Fixed Expiry Date", value=cur_exp is not None, key=f"he_{sel_id}")
                        expiry_dt = st.date_input("Expiry Date", value=cur_exp or dt.date.today(), key=f"ed_{sel_id}") if has_exp else None
                        drive_fname = st.text_input("Drive File Name", value=str(row["Drive File Name"]))
                        drive_link = st.text_input("Drive Folder / Link", value=str(row["Drive Folder / Link"]))
                    notes = st.text_area("Notes / Renewal Remarks", value=str(row["Notes"]))
                    col_save, col_del = st.columns(2)
                    with col_save:
                        do_update = st.form_submit_button("✅ Update Document", type="primary")
                    with col_del:
                        do_delete = st.form_submit_button("🗑️ Delete Document")

                    if do_update:
                        update_gov_doc(
                            sel_id,
                            {
                                "doc_category": category,
                                "document_name": doc_name,
                                "issuing_authority": authority,
                                "document_number": doc_no,
                                "secondary_ref": sec_ref,
                                "issue_date": issue_dt.isoformat() if issue_dt else None,
                                "expiry_date": expiry_dt.isoformat() if expiry_dt else None,
                                "expiry_type": exp_type,
                                "drive_file_name": drive_fname,
                                "drive_folder_link": drive_link,
                                "notes": notes,
                            },
                        )
                        st.success(f"Updated **{doc_name}**!")
                        st.rerun()
                    if do_delete:
                        delete_gov_doc(sel_id)
                        st.warning(f"Deleted **{doc_name}**.")
                        st.rerun()

    with tab_io:
        st.markdown("#### 1. Import Private Government Documents Excel")
        st.caption(
            "Upload `FSAK_Government_Documents_Register.xlsx` directly here. "
            "Your file stays private inside this app and is **never** uploaded to GitHub."
        )
        uploaded = st.file_uploader("Upload Excel Register (.xlsx)", type=["xlsx"], key="gov_excel_upload")
        replace_mode = st.checkbox("Replace existing records when importing", value=True, key="gov_replace_mode")
        if uploaded is not None:
            if st.button("📥 Import into App Database", type="primary", key="gov_import_btn"):
                recs = parse_gov_docs_excel(io.BytesIO(uploaded.getvalue()))
                if not recs:
                    st.error("Could not find valid document rows in that Excel file.")
                else:
                    count = save_gov_docs_to_db(recs, replace=replace_mode)
                    st.success(f"Imported **{count}** government documents into the database!")
                    st.rerun()

        st.divider()
        st.markdown("#### 2. Export Report or Blank Template")
        e1, e2 = st.columns(2)
        with e1:
            report_bytes = export_gov_docs_excel(df_all, output_path=None, as_of_date=as_of_date, template_only=False)
            st.download_button(
                "📊 Download Current Register (.xlsx)",
                data=report_bytes or b"",
                file_name=f"Government_Documents_Report_{as_of_date.isoformat()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                disabled=df_all.empty,
            )
        with e2:
            tpl_bytes = export_gov_docs_excel(df_all, output_path=None, as_of_date=as_of_date, template_only=True)
            st.download_button(
                "📄 Download Blank Excel Template (.xlsx)",
                data=tpl_bytes or b"",
                file_name="Government_Documents_Template.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        st.divider()
        iso_tmp = load_iso_qhse_df(as_of_date=as_of_date, warn_days=warn_days)
        con_tmp = load_contracts_df(as_of_date=as_of_date, warn_days=warn_days)
        st.download_button(
            "🖨️ Download Printable Expiry Action Report (HTML → Save as PDF)",
            data=build_expiry_summary_html(df_all, iso_tmp, con_tmp, as_of_date),
            file_name=f"FSAK_Expiry_Action_Report_{as_of_date.isoformat()}.html",
            mime="text/html",
            use_container_width=True,
        )

    with tab_missing:
        missing_df = df_all[df_all["Status"] == "MISSING / TO UPLOAD"] if not df_all.empty else pd.DataFrame()
        if missing_df.empty:
            st.success("All tracked government documents are present in the register!")
        else:
            st.warning(
                f"**{len(missing_df)}** standard Saudi company permits were not found in Drive. "
                "Add details under **➕ Add / Edit Document** once obtained or located."
            )
            st.dataframe(
                missing_df[["Document Name", "Issuing Authority", "Category", "Notes"]],
                use_container_width=True,
                hide_index=True,
            )




# ---------------------------------------------------------------------------
# 6C. UI — SECTION 4 (ISO, QHSE & CONTRACTS / POs)
# ---------------------------------------------------------------------------

def render_iso_contracts_section(st: Any, px: Any) -> None:
    with st.sidebar:
        st.divider()
        st.markdown("**📜 ISO / Contracts Controls**")
        warn_days = st.slider("Expiry warning window (days)", 30, 180, 90, step=15, key="s4_warn_days")
        as_of_date = st.date_input("As-of date", value=dt.date.today(), key="s4_as_of_date")

    render_hero_banner(
        st,
        "📜 ISO, QHSE & Contracts",
        "Track quality/safety certifications, surveillance audits, client contracts, and Purchase Orders with inline PDF preview.",
        ["Private SQLite DB", f"Warning: ≤{warn_days}d", f"As of {as_of_date.isoformat()}"],
    )

    iso_df = load_iso_qhse_df(as_of_date=as_of_date, warn_days=warn_days)
    contracts_df = load_contracts_df(as_of_date=as_of_date, warn_days=warn_days)

    iso_total = len(iso_df)
    c_total = len(contracts_df)
    expired_n = (
        (int((iso_df["Status"] == "EXPIRED").sum()) if not iso_df.empty else 0)
        + (int((contracts_df["Status"] == "EXPIRED").sum()) if not contracts_df.empty else 0)
    )
    soon_n = (
        (int(iso_df["Status"].astype(str).str.startswith("Expiring Soon").sum()) if not iso_df.empty else 0)
        + (int(contracts_df["Status"].astype(str).str.startswith("Expiring Soon").sum()) if not contracts_df.empty else 0)
    )
    active_val = float(
        contracts_df.loc[
            contracts_df["Status"].isin(["VALID", "ACTIVE"]) | contracts_df["Status"].astype(str).str.startswith("Expiring Soon"),
            "Value (SAR)",
        ].sum()
    ) if not contracts_df.empty else 0.0

    render_kpi_cards(
        st,
        [
            ("ISO / QHSE Certs", iso_total, "Standards, audits & client quals", "info"),
            ("Contracts & POs", c_total, f"Active value: SAR {active_val:,.0f}", "ok"),
            (f"Expiring Soon (≤{warn_days}d)", soon_n, "Upcoming renewals / end dates", "warn"),
            ("Expired / Overdue", expired_n, "Requires renewal or closeout", "danger"),
        ],
    )

    tab_iso, tab_contracts, tab_preview, tab_io = st.tabs(
        [
            "🛡️ ISO & QHSE",
            "📄 Contracts & POs",
            "👁️ Preview & Attach PDF",
            "📥 Import / Export Excel",
        ]
    )

    with tab_iso:
        if iso_df.empty:
            st.info("No ISO/QHSE certificates loaded yet. Import `FSAK_ISO_QHSE_and_Contracts_Register.xlsx` in **📥 Import / Export Excel** or add one below.")
        else:
            disp_cols = [
                "Standard / Code", "Certificate Name", "Certifying Body", "Cert No.",
                "Issue Date", "Expiry Date", "Next Audit Date", "Status", "Days Left", "Notes",
            ]
            st.dataframe(iso_df[disp_cols].style.map(_style_gov_status, subset=["Status"]), use_container_width=True, hide_index=True)

            render_quick_download_vault(
                st, iso_df, "Certificate Name", "Cert No.",
                key_prefix="iso_vault",
                heading="⬇️ Download Original ISO / QHSE Certificates (Uploaded Copy + Drive Backup)",
            )

        with st.expander("➕ Add / Edit ISO or QHSE Certificate", expanded=iso_df.empty):
            imode = st.radio("Mode", ["Add New", "Edit / Delete"], horizontal=True, key="iso_mode")
            if imode == "Add New":
                with st.form("iso_add_form", clear_on_submit=True):
                    c1, c2 = st.columns(2)
                    with c1:
                        std_code = st.text_input("Standard / Code", placeholder="e.g. ISO 9001:2015")
                        cname = st.text_input("Certificate Name *", placeholder="e.g. Quality Management System")
                        body = st.text_input("Certifying Body", placeholder="e.g. TUV / BV / SGS")
                        cno = st.text_input("Certificate No.")
                    with c2:
                        has_i = st.checkbox("Has Issue Date", value=True, key="iso_hi")
                        idt = st.date_input("Issue Date", value=dt.date.today(), key="iso_id") if has_i else None
                        has_e = st.checkbox("Has Expiry Date", value=True, key="iso_he")
                        edt = st.date_input("Expiry Date", value=dt.date.today() + dt.timedelta(days=365), key="iso_ed") if has_e else None
                        has_a = st.checkbox("Has Next Audit Date", value=False, key="iso_ha")
                        adt = st.date_input("Next Audit Date", value=dt.date.today() + dt.timedelta(days=180), key="iso_ad") if has_a else None
                        fname = st.text_input("Drive File Name (optional)", key="iso_fn")
                    notes = st.text_area("Notes", key="iso_notes")
                    if st.form_submit_button("💾 Save Certificate", type="primary"):
                        if not cname.strip():
                            st.error("Certificate Name is required.")
                        else:
                            save_iso_qhse_to_db(
                                [{
                                    "standard_code": std_code, "certificate_name": cname,
                                    "certifying_body": body, "cert_number": cno,
                                    "issue_date": idt.isoformat() if idt else None,
                                    "expiry_date": edt.isoformat() if edt else None,
                                    "next_audit_date": adt.isoformat() if adt else None,
                                    "drive_file_name": fname, "notes": notes,
                                }],
                                replace=False,
                            )
                            st.success(f"Saved **{cname}**!")
                            st.rerun()
            elif not iso_df.empty:
                opts = {int(r["id"]): f"#{int(r['id'])} — {r['Certificate Name']}" for _, r in iso_df.iterrows()}
                sel = st.selectbox("Select Certificate", list(opts.keys()), format_func=lambda k: opts[k], key="iso_sel")
                row = iso_df[iso_df["id"] == sel].iloc[0]
                with st.form("iso_edit_form"):
                    c1, c2 = st.columns(2)
                    with c1:
                        std_code = st.text_input("Standard / Code", value=str(row["Standard / Code"]))
                        cname = st.text_input("Certificate Name *", value=str(row["Certificate Name"]))
                        body = st.text_input("Certifying Body", value=str(row["Certifying Body"]))
                        cno = st.text_input("Certificate No.", value=str(row["Cert No."]))
                    with c2:
                        ci = from_iso_date(row["Issue Date"])
                        idt = st.date_input("Issue Date", value=ci or dt.date.today(), key=f"iso_eid_{sel}") if st.checkbox("Has Issue Date", value=ci is not None, key=f"iso_ehi_{sel}") else None
                        ce = from_iso_date(row["Expiry Date"])
                        edt = st.date_input("Expiry Date", value=ce or dt.date.today(), key=f"iso_eed_{sel}") if st.checkbox("Has Expiry Date", value=ce is not None, key=f"iso_ehe_{sel}") else None
                        ca = from_iso_date(row["Next Audit Date"])
                        adt = st.date_input("Next Audit Date", value=ca or dt.date.today(), key=f"iso_ead_{sel}") if st.checkbox("Has Next Audit Date", value=ca is not None, key=f"iso_eha_{sel}") else None
                        fname = st.text_input("Drive File Name", value=str(row["Drive File Name"]))
                    notes = st.text_area("Notes", value=str(row["Notes"]))
                    b1, b2 = st.columns(2)
                    if b1.form_submit_button("✅ Update", type="primary"):
                        update_iso_qhse(sel, {
                            "standard_code": std_code, "certificate_name": cname,
                            "certifying_body": body, "cert_number": cno,
                            "issue_date": idt.isoformat() if idt else None,
                            "expiry_date": edt.isoformat() if edt else None,
                            "next_audit_date": adt.isoformat() if adt else None,
                            "drive_file_name": fname, "notes": notes,
                        })
                        st.success("Updated!")
                        st.rerun()
                    if b2.form_submit_button("🗑️ Delete"):
                        delete_iso_qhse(sel)
                        st.warning("Deleted.")
                        st.rerun()

    with tab_contracts:
        if contracts_df.empty:
            st.info("No Contracts or POs loaded yet. Import `FSAK_ISO_QHSE_and_Contracts_Register.xlsx` in **📥 Import / Export Excel** or add one below.")
        else:
            disp_c = [
                "Type", "Ref / PO No.", "Client Name", "Project / Site",
                "Value (SAR)", "Start Date", "Expiry Date", "Status", "Days Left", "Notes",
            ]
            st.dataframe(contracts_df[disp_c].style.map(_style_gov_status, subset=["Status"]), use_container_width=True, hide_index=True)

            render_quick_download_vault(
                st, contracts_df, "Client Name", "Ref / PO No.",
                key_prefix="con_vault",
                heading="⬇️ Download Original Contracts & POs (Uploaded Copy + Drive Backup)",
            )

        with st.expander("➕ Add / Edit Contract or PO", expanded=contracts_df.empty):
            cmode = st.radio("Mode", ["Add New", "Edit / Delete"], horizontal=True, key="con_mode")
            if cmode == "Add New":
                with st.form("con_add_form", clear_on_submit=True):
                    c1, c2 = st.columns(2)
                    with c1:
                        ctype = st.selectbox("Type", CONTRACT_TYPES)
                        ref_no = st.text_input("Contract / PO No.", placeholder="e.g. PO-2026-001")
                        client = st.text_input("Client Name *", placeholder="e.g. Client Company Name")
                        site = st.text_input("Project / Site")
                        val_sar = st.number_input("Value (SAR)", min_value=0.0, step=1000.0, value=0.0)
                    with c2:
                        scope = st.text_input("Scope Summary")
                        has_s = st.checkbox("Has Start Date", value=True, key="con_hs")
                        sdt = st.date_input("Start Date", value=dt.date.today(), key="con_sd") if has_s else None
                        has_e = st.checkbox("Has Expiry / End Date", value=True, key="con_he")
                        edt = st.date_input("Expiry / End Date", value=dt.date.today() + dt.timedelta(days=365), key="con_ed") if has_e else None
                        st_ov = st.selectbox("Status Override", CONTRACT_STATUS_OVERRIDES)
                        fname = st.text_input("Drive File Name (optional)", key="con_fn")
                    notes = st.text_area("Notes", key="con_notes")
                    if st.form_submit_button("💾 Save Contract / PO", type="primary"):
                        if not client.strip():
                            st.error("Client Name is required.")
                        else:
                            save_contracts_to_db(
                                [{
                                    "contract_type": ctype, "reference_no": ref_no,
                                    "client_name": client, "project_site": site,
                                    "scope_summary": scope, "contract_value_sar": val_sar,
                                    "start_date": sdt.isoformat() if sdt else None,
                                    "expiry_date": edt.isoformat() if edt else None,
                                    "status_override": st_ov, "drive_file_name": fname, "notes": notes,
                                }],
                                replace=False,
                            )
                            st.success(f"Saved **{client}**!")
                            st.rerun()
            elif not contracts_df.empty:
                opts = {int(r["id"]): f"#{int(r['id'])} — {r['Client Name']} ({r['Ref / PO No.'] or r['Type']})" for _, r in contracts_df.iterrows()}
                sel = st.selectbox("Select Contract / PO", list(opts.keys()), format_func=lambda k: opts[k], key="con_sel")
                row = contracts_df[contracts_df["id"] == sel].iloc[0]
                with st.form("con_edit_form"):
                    c1, c2 = st.columns(2)
                    with c1:
                        ct_idx = CONTRACT_TYPES.index(row["Type"]) if row["Type"] in CONTRACT_TYPES else 0
                        ctype = st.selectbox("Type", CONTRACT_TYPES, index=ct_idx)
                        ref_no = st.text_input("Contract / PO No.", value=str(row["Ref / PO No."]))
                        client = st.text_input("Client Name *", value=str(row["Client Name"]))
                        site = st.text_input("Project / Site", value=str(row["Project / Site"]))
                        val_sar = st.number_input("Value (SAR)", min_value=0.0, step=1000.0, value=float(row["Value (SAR)"] or 0.0))
                    with c2:
                        scope = st.text_input("Scope Summary", value=str(row["Scope Summary"]))
                        cs = from_iso_date(row["Start Date"])
                        sdt = st.date_input("Start Date", value=cs or dt.date.today(), key=f"con_esd_{sel}") if st.checkbox("Has Start Date", value=cs is not None, key=f"con_ehs_{sel}") else None
                        ce = from_iso_date(row["Expiry Date"])
                        edt = st.date_input("Expiry / End Date", value=ce or dt.date.today(), key=f"con_eed_{sel}") if st.checkbox("Has Expiry Date", value=ce is not None, key=f"con_ehe_{sel}") else None
                        ov_idx = CONTRACT_STATUS_OVERRIDES.index(row["Status Override"]) if row["Status Override"] in CONTRACT_STATUS_OVERRIDES else 0
                        st_ov = st.selectbox("Status Override", CONTRACT_STATUS_OVERRIDES, index=ov_idx)
                        fname = st.text_input("Drive File Name", value=str(row["Drive File Name"]))
                    notes = st.text_area("Notes", value=str(row["Notes"]))
                    b1, b2 = st.columns(2)
                    if b1.form_submit_button("✅ Update", type="primary"):
                        update_contract(sel, {
                            "contract_type": ctype, "reference_no": ref_no,
                            "client_name": client, "project_site": site,
                            "scope_summary": scope, "contract_value_sar": val_sar,
                            "start_date": sdt.isoformat() if sdt else None,
                            "expiry_date": edt.isoformat() if edt else None,
                            "status_override": st_ov, "drive_file_name": fname, "notes": notes,
                        })
                        st.success("Updated!")
                        st.rerun()
                    if b2.form_submit_button("🗑️ Delete"):
                        delete_contract(sel)
                        st.warning("Deleted.")
                        st.rerun()

    with tab_preview:
        st.markdown("#### Attach & Preview Certificate or Contract PDF / Image")
        src_choice = st.radio("Document Group", ["ISO & QHSE", "Contracts & POs"], horizontal=True, key="s4_prev_grp")
        if src_choice == "ISO & QHSE":
            if iso_df.empty:
                st.info("Add or import an ISO/QHSE record first.")
            else:
                render_bulk_upload_widget(st, iso_df, "iso_qhse_docs", "iso", "Certificate Name", "Cert No.", "iso_bulk")
                opts = {int(r["id"]): f"#{int(r['id'])} — {r['Certificate Name']} [{r['Status']}]" for _, r in iso_df.iterrows()}
                pid = st.selectbox("Select ISO / QHSE Record", list(opts.keys()), format_func=lambda k: opts[k], key="s4_iso_pid")
                prow = iso_df[iso_df["id"] == pid].iloc[0]
                up = st.file_uploader("Upload PDF / JPG / PNG to attach privately", type=["pdf", "png", "jpg", "jpeg"], key=f"up_iso_{pid}")
                if up is not None and st.button("💾 Save Attachment", key=f"save_iso_{pid}"):
                    saved_p = save_uploaded_doc_file(up, "iso", pid)
                    update_local_file_path("iso_qhse_docs", pid, saved_p)
                    st.success("Attached!")
                    st.rerun()
                render_doc_preview_widget(st, prow.get("local_file_path"), title=f"iso_{pid}")
        else:
            if contracts_df.empty:
                st.info("Add or import a Contract / PO record first.")
            else:
                render_bulk_upload_widget(st, contracts_df, "contracts_pos", "contract", "Client Name", "Ref / PO No.", "con_bulk")
                opts = {int(r["id"]): f"#{int(r['id'])} — {r['Client Name']} ({r['Ref / PO No.'] or r['Type']}) [{r['Status']}]" for _, r in contracts_df.iterrows()}
                pid = st.selectbox("Select Contract / PO", list(opts.keys()), format_func=lambda k: opts[k], key="s4_con_pid")
                prow = contracts_df[contracts_df["id"] == pid].iloc[0]
                up = st.file_uploader("Upload PDF / JPG / PNG to attach privately", type=["pdf", "png", "jpg", "jpeg"], key=f"up_con_{pid}")
                if up is not None and st.button("💾 Save Attachment", key=f"save_con_{pid}"):
                    saved_p = save_uploaded_doc_file(up, "contract", pid)
                    update_local_file_path("contracts_pos", pid, saved_p)
                    st.success("Attached!")
                    st.rerun()
                render_doc_preview_widget(st, prow.get("local_file_path"), title=f"con_{pid}")

    with tab_io:
        st.markdown("#### 1. Import Private ISO, QHSE & Contracts Excel")
        up_s4 = st.file_uploader("Upload Excel Register (.xlsx)", type=["xlsx"], key="s4_excel_up")
        rep_s4 = st.checkbox("Replace existing ISO & Contracts records", value=True, key="s4_rep")
        if up_s4 is not None and st.button("📥 Import into Database", type="primary", key="s4_imp_btn"):
            irecs, crecs = parse_sec4_excel(io.BytesIO(up_s4.getvalue()))
            ni = save_iso_qhse_to_db(irecs, replace=rep_s4) if irecs else 0
            nc = save_contracts_to_db(crecs, replace=rep_s4) if crecs else 0
            st.success(f"Imported **{ni}** ISO/QHSE certificates and **{nc}** Contracts/POs!")
            st.rerun()

        st.divider()
        e1, e2 = st.columns(2)
        with e1:
            st.download_button(
                "📊 Export ISO & Contracts Register (.xlsx)",
                data=export_sec4_excel(iso_df, contracts_df, as_of_date=as_of_date),
                file_name=f"ISO_QHSE_and_Contracts_Report_{as_of_date.isoformat()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        with e2:
            gov_df_for_rep = load_gov_docs_df(as_of_date=as_of_date, warn_days=warn_days)
            st.download_button(
                "🖨️ Printable Expiry Report (HTML → Save as PDF)",
                data=build_expiry_summary_html(gov_df_for_rep, iso_df, contracts_df, as_of_date),
                file_name=f"FSAK_Expiry_Action_Report_{as_of_date.isoformat()}.html",
                mime="text/html",
                use_container_width=True,
            )






# ---------------------------------------------------------------------------
# 6D. UI — SECTION 5 (MANPOWER, PAYROLL, PARTNERS & EXECUTIVE P&L)
# ---------------------------------------------------------------------------

def render_manpower_section(st: Any, px: Any) -> None:
    with st.sidebar:
        st.divider()
        st.markdown("**👷 Manpower Controls**")
        mp_warn_days = st.slider("ID Expiry warning (days)", 30, 120, 60, step=15, key="mp_warn_days")
        mp_ref_date = st.date_input("ID Reference Date", value=dt.date.today(), key="mp_ref_date")

    views = compute_manpower_views(ref_date=mp_ref_date, warn_days=mp_warn_days)
    w_df = views["workers_df"]
    pnl_df = views["pnl_df"]
    bl_sum = views["bl_summary_df"]
    pm_df = views["partner_m_df"]
    audit_df = views["audit_df"]
    id_df = views["id_df"]

    active_roster = len(w_df)
    tot_payroll = float(pnl_df["Payroll"].sum()) if not pnl_df.empty else 0.0
    tot_profit = float(pnl_df["Net Profit"].sum()) if not pnl_df.empty else 0.0
    id_alerts = (
        int(id_df["Status"].isin(["Expired", "Expiring Soon"]).sum())
        if not id_df.empty
        else 0
    )

    render_hero_banner(
        st,
        "👷 Manpower & Executive P&L",
        "100% live cross-linked roster, monthly payroll, Partner BL/M shares, ID expiry tracker, and formula-exact Excel export.",
        ["Live Formulas", f"Roster: {active_roster}", f"Ref: {mp_ref_date.isoformat()}"],
    )

    render_kpi_cards(
        st,
        [
            ("Active Roster", active_roster, "BGCS 1, BGCS 3 & Unassigned", "blue"),
            ("Aug–Nov Payroll", f"{tot_payroll:,.0f}", "Auto-summed from Master", "amber"),
            ("Aug–Nov Net Profit", f"{tot_profit:,.0f}", "After 5% tax & partner shares", "green"),
            ("ID Alerts (≤60d)", id_alerts, "Expired or expiring soon", "red"),
        ],
    )

    tab_dash, tab_master, tab_partners, tab_id_audit, tab_io = st.tabs(
        [
            "📊 Dashboard & P&L",
            "👷 Manpower Master",
            "🤝 Partners (BL & M)",
            "🪪 ID Expiry & Audit",
            "📥 Import / Export Excel",
        ]
    )

    with tab_dash:
        if w_df.empty and pnl_df["Gross Subtotal"].sum() == 0:
            st.info(
                "No manpower data loaded yet. Open **📥 Import / Export Excel** and upload "
                "`Manpower_Management_System_Pro (1).xlsx` to load everything in one click."
            )
        else:
            st.markdown("#### Live Monthly Executive P&L (Linked to Master, BL & M)")
            st.dataframe(
                pnl_df[[
                    "Month", "Hours", "Gross Subtotal", "Tax 5%", "Net Invoice",
                    "Payroll", "Partner BL (50%)", "Partner M (1/hr)", "Partner AZ",
                    "Total Cost", "Net Profit", "Margin %",
                ]],
                use_container_width=True,
                hide_index=True,
            )

            c1, c2 = st.columns(2)
            with c1:
                if not w_df.empty:
                    st_grp = w_df.groupby("Station", as_index=False).agg(Count=("id", "count"), NovPay=("Nov Pay", "sum"))
                    fig_st = px.bar(st_grp, x="Station", y="Count", text="Count", title="Workforce by Station", color="Station")
                    fig_st.update_layout(height=280, margin=dict(t=40, b=10, l=10, r=10), showlegend=False)
                    st.plotly_chart(fig_st, use_container_width=True)
            with c2:
                fig_pl = px.bar(
                    pnl_df.melt(id_vars="Month", value_vars=["Net Invoice", "Payroll", "Net Profit"], var_name="Metric", value_name="Amount"),
                    x="Month", y="Amount", color="Metric", barmode="group", title="Monthly Invoice vs Payroll vs Profit",
                )
                fig_pl.update_layout(height=280, margin=dict(t=40, b=10, l=10, r=10))
                st.plotly_chart(fig_pl, use_container_width=True)

            with st.expander("✏️ Edit Monthly Client Gross Invoices & Partner AZ Share"):
                sel_m = st.selectbox("Select Month", MP_MONTHS, key="pnl_edit_month")
                prow = pnl_df[pnl_df["Month"] == sel_m].iloc[0]
                with st.form("pnl_edit_form"):
                    ec1, ec2, ec3 = st.columns(3)
                    nb1 = ec1.number_input("BGCS 1 Gross Invoice", value=float(prow["BGCS 1 Gross"]), step=1000.0)
                    nb3 = ec2.number_input("BGCS 3 Gross Invoice", value=float(prow["BGCS 3 Gross"]), step=1000.0)
                    naz = ec3.number_input("Partner AZ Share", value=float(prow["Partner AZ"]), step=100.0)
                    if st.form_submit_button("💾 Save & Recalculate P&L", type="primary"):
                        conn = get_conn()
                        conn.execute(
                            "INSERT OR REPLACE INTO mp_pnl_inputs (month_name, bgcs1_gross, bgcs3_gross, partner_az, orig_payroll_check) VALUES (?,?,?,?,?)",
                            (sel_m, nb1, nb3, naz, float(prow["Orig. Payroll Check"])),
                        )
                        conn.commit()
                        st.success(f"Updated **{sel_m}** — Dashboard & P&L recalculated!")
                        st.rerun()

    with tab_master:
        if not w_df.empty:
            fc1, fc2, fc3 = st.columns([2, 1.2, 1.2])
            wq = fc1.text_input("Search worker, badge, or Iqama", placeholder="e.g. HSE, BGCS 3...", key="mp_search")
            fst = fc2.selectbox("Station", ["All"] + sorted(w_df["Station"].unique().tolist()), key="mp_fst")
            fow = fc3.selectbox("Owner", ["All"] + sorted(w_df["Owner"].unique().tolist()), key="mp_fow")
            wf = w_df.copy()
            if wq:
                ql = wq.strip().lower()
                wf = wf[
                    wf["Worker Name"].str.lower().str.contains(ql, na=False)
                    | wf["Designation"].str.lower().str.contains(ql, na=False)
                    | wf["Badge ID"].str.lower().str.contains(ql, na=False)
                    | wf["Iqama No."].str.lower().str.contains(ql, na=False)
                ]
            if fst != "All":
                wf = wf[wf["Station"] == fst]
            if fow != "All":
                wf = wf[wf["Owner"] == fow]
            disp_w = [
                "S.No", "Worker Name", "Station", "Designation", "Owner", "Old Rate", "New Rate",
                "Eff. Rate", "Rate Chg?", "Aug Hrs", "Aug Pay", "Sep Hrs", "Sep Pay",
                "Oct Hrs", "Oct Pay", "Nov Hrs", "Nov Pay", "Total Hrs", "Total Pay",
            ]
            st.dataframe(wf[disp_w], use_container_width=True, hide_index=True, height=400)

        with st.expander("➕ Add / Edit Worker & Monthly Hours (Auto-Updates P&L)", expanded=w_df.empty):
            wmode = st.radio("Action", ["Add New Worker", "Edit / Delete Worker"], horizontal=True, key="mp_wmode")
            if wmode == "Add New Worker":
                with st.form("mp_add_w", clear_on_submit=True):
                    c1, c2, c3 = st.columns(3)
                    wname = c1.text_input("Worker Name *")
                    wstat = c1.selectbox("Station", MP_STATIONS)
                    wdes = c1.selectbox("Designation", MP_DESIGNATIONS)
                    wown = c2.selectbox("Owner", MP_OWNERS)
                    wbadge = c2.text_input("Badge ID")
                    wiqama = c2.text_input("Iqama No.")
                    wold = c3.number_input("Old Rate", min_value=0.0, value=30.0, step=1.0)
                    wnew = c3.number_input("New Rate (0 = same as Old)", min_value=0.0, value=0.0, step=1.0)
                    h1, h2, h3, h4 = st.columns(4)
                    ah = h1.number_input("Aug Hrs", min_value=0.0, value=0.0, step=0.5)
                    sh = h2.number_input("Sep Hrs", min_value=0.0, value=0.0, step=0.5)
                    oh = h3.number_input("Oct Hrs", min_value=0.0, value=0.0, step=0.5)
                    nh = h4.number_input("Nov Hrs", min_value=0.0, value=0.0, step=0.5)
                    if st.form_submit_button("💾 Add Worker & Recalculate", type="primary"):
                        if not wname.strip():
                            st.error("Worker Name is required.")
                        else:
                            conn = get_conn()
                            next_sno = (conn.execute("SELECT COALESCE(MAX(sno),0) FROM mp_workers").fetchone()[0] or 0) + 1
                            conn.execute(
                                """INSERT INTO mp_workers (sno, worker_name, station, designation, owner, badge_id, iqama_no, old_rate, new_rate, hist_hrs, hist_pay, aug_hrs, sep_hrs, oct_hrs, nov_hrs, updated_at)
                                   VALUES (?,?,?,?,?,?,?,?,?,0,0,?,?,?,?,?)""",
                                (next_sno, wname.strip(), wstat, wdes, wown, wbadge.strip(), wiqama.strip(), wold, wnew, ah, sh, oh, nh, dt.datetime.now().isoformat(timespec="seconds")),
                            )
                            conn.commit()
                            st.success(f"Added **{wname}** — Payroll, P&L & Dashboard updated!")
                            st.rerun()
            elif not w_df.empty:
                wopts = {int(r["id"]): f"#{int(r['S.No'])} — {r['Worker Name']} ({r['Station']})" for _, r in w_df.iterrows()}
                wid = st.selectbox("Select Worker", list(wopts.keys()), format_func=lambda k: wopts[k], key="mp_wsel")
                wr = w_df[w_df["id"] == wid].iloc[0]
                with st.form("mp_edit_w"):
                    c1, c2, c3 = st.columns(3)
                    wname = c1.text_input("Worker Name *", value=str(wr["Worker Name"]))
                    wstat = c1.selectbox("Station", MP_STATIONS, index=MP_STATIONS.index(wr["Station"]) if wr["Station"] in MP_STATIONS else 2)
                    wdes = c2.text_input("Designation", value=str(wr["Designation"]))
                    wown = c2.selectbox("Owner", MP_OWNERS, index=MP_OWNERS.index(wr["Owner"]) if wr["Owner"] in MP_OWNERS else 0)
                    wold = c3.number_input("Old Rate", min_value=0.0, value=float(wr["Old Rate"]), step=1.0)
                    wnew = c3.number_input("New Rate", min_value=0.0, value=float(wr["New Rate"]), step=1.0)
                    h1, h2, h3, h4 = st.columns(4)
                    ah = h1.number_input("Aug Hrs", min_value=0.0, value=float(wr["Aug Hrs"]), step=0.5)
                    sh = h2.number_input("Sep Hrs", min_value=0.0, value=float(wr["Sep Hrs"]), step=0.5)
                    oh = h3.number_input("Oct Hrs", min_value=0.0, value=float(wr["Oct Hrs"]), step=0.5)
                    nh = h4.number_input("Nov Hrs", min_value=0.0, value=float(wr["Nov Hrs"]), step=0.5)
                    b1, b2 = st.columns(2)
                    if b1.form_submit_button("✅ Update & Recalculate", type="primary"):
                        conn = get_conn()
                        conn.execute(
                            """UPDATE mp_workers SET worker_name=?, station=?, designation=?, owner=?, old_rate=?, new_rate=?, aug_hrs=?, sep_hrs=?, oct_hrs=?, nov_hrs=?, updated_at=? WHERE id=?""",
                            (wname.strip(), wstat, wdes.strip(), wown, wold, wnew, ah, sh, oh, nh, dt.datetime.now().isoformat(timespec="seconds"), wid),
                        )
                        conn.commit()
                        st.success("Updated — Payroll & P&L recalculated!")
                        st.rerun()
                    if b2.form_submit_button("🗑️ Delete Worker"):
                        conn = get_conn()
                        conn.execute("DELETE FROM mp_workers WHERE id=?", (wid,))
                        conn.commit()
                        st.warning("Deleted worker.")
                        st.rerun()

    with tab_partners:
        st.markdown("#### Partner BL — Monthly 50% Profit Share (After 5% Tax)")
        if bl_sum.empty:
            st.info("No Partner BL rows loaded yet.")
        else:
            st.dataframe(bl_sum, use_container_width=True, hide_index=True)

        st.divider()
        st.markdown("#### Partner M — Commission (1 / Hour) & Live Master Nov Check")
        if pm_df.empty:
            st.info("No Partner M rows loaded yet.")
        else:
            st.dataframe(pm_df.drop(columns=["id"], errors="ignore"), use_container_width=True, hide_index=True)

    with tab_id_audit:
        st.markdown("#### Badge & ID Expiry Compliance Tracker")
        if id_df.empty:
            st.info("No ID Expiry rows loaded yet.")
        else:
            def _id_sty(val: Any) -> str:
                s = str(val or "")
                if s == "Expired":
                    return "background-color: #FEE2E2; color: #991B1B; font-weight: 700;"
                if s == "Expiring Soon":
                    return "background-color: #FEF3C7; color: #92400E; font-weight: 700;"
                if s == "Valid":
                    return "background-color: #DCFCE7; color: #166534; font-weight: 700;"
                return "background-color: #F1F5F9; color: #475569;"
            st.dataframe(id_df.drop(columns=["id"], errors="ignore").style.map(_id_sty, subset=["Status"]), use_container_width=True, hide_index=True, height=320)

        st.divider()
        st.markdown("#### September Payroll Audit Reconciliation (Rate-Upgrade Impact)")
        if audit_df.empty:
            st.info("Load Manpower Master to run live September audit reconciliation.")
        else:
            st.dataframe(audit_df, use_container_width=True, hide_index=True, height=300)

    with tab_io:
        st.markdown("#### 1. Import `Manpower_Management_System_Pro (1).xlsx`")
        st.caption("All 7 linked tables (Roster, P&L inputs, Partner BL, Partner M, ID Expiry & Audit) import in one click and stay strictly private inside the app.")
        mp_up = st.file_uploader("Upload Manpower Excel (.xlsx)", type=["xlsx"], key="mp_excel_up")
        mp_rep = st.checkbox("Replace existing Manpower data", value=True, key="mp_rep")
        if mp_up is not None and st.button("📥 Import All Manpower Sheets", type="primary", key="mp_imp_btn"):
            bundle = parse_manpower_pro_excel(io.BytesIO(mp_up.getvalue()))
            counts = save_manpower_bundle_to_db(bundle, replace=mp_rep)
            st.success(
                f"Imported **{counts['workers']}** workers, **{counts['partner_bl']}** BL rows, "
                f"**{counts['partner_m']}** M rows, and **{counts['id_expiry']}** ID expiry rows!"
            )
            st.rerun()

        st.divider()
        st.markdown("#### 2. Export Exact Same-Format Excel (with Live Cross-Sheet Formulas)")
        mp_bytes = export_manpower_pro_excel(views)
        st.download_button(
            "📊 Export Manpower Management System Pro (.xlsx — Live Formulas)",
            data=mp_bytes,
            file_name=f"Manpower_Management_System_Pro_{mp_ref_date.isoformat()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )




def _style_soa_status(val: Any) -> str:
    s = str(val or "").strip().lower()
    if s == "paid":
        return "background-color: #dcfce7; color: #166534; font-weight: 600;"
    if "part" in s:
        return "background-color: #fef3c7; color: #92400e; font-weight: 600;"
    if "unpaid" in s:
        return "background-color: #fee2e2; color: #991b1b; font-weight: 600;"
    return ""


def render_statement_of_account_section(st: Any, px: Any) -> None:
    render_hero_banner(
        st,
        "💰 6. Statement of Account",
        "Private client invoice ledger, 15% VAT tracking, payments/debits & printable account statements.",
        ["BGCS-1 & BGCS-3", "15% VAT Auto-Calc", "Live Excel Export", "Print to PDF"],
    )

    with st.sidebar:
        st.divider()
        st.markdown("**💰 SOA Controls**")
        vat_pct = st.number_input("VAT Rate (%)", min_value=0.0, max_value=30.0, value=15.0, step=0.5, key="soa_vat_pct")
        vat_rate = vat_pct / 100.0
        site_filter = st.selectbox("Filter Site", ["All Sites", "BGCS-1", "BGCS-3"], key="soa_site_filter")

    views = load_soa_views(vat_rate=vat_rate, db_path=DB_PATH)
    inv_df = views["invoices"]
    deb_df = views["debits"]
    t = views["totals"]

    if site_filter != "All Sites":
        s_match = [s for s in views["site_summaries"] if s["site"] == site_filter]
        sm = s_match[0] if s_match else t
        kpi_cards = [
            (f"{site_filter} INVOICED (W/ VAT)", f"{sm['invoiced_incl']:,.0f}", f"Excl. VAT: {sm['invoiced_excl']:,.0f} SAR", "blue"),
            (f"{site_filter} RECEIVED (W/ VAT)", f"{sm['debit_incl']:,.0f}", f"Collection: {sm['collection_pct']:.1f}%", "green"),
            (f"{site_filter} BALANCE (EXCL. VAT)", f"{sm['balance_excl']:,.0f}", "Net unpaid receivable", "amber"),
            (f"{site_filter} BALANCE (W/ VAT)", f"{sm['balance_incl']:,.0f}", f"{sm['unpaid_count']} unpaid / {sm['partial_count']} partial", "red"),
        ]
    else:
        kpi_cards = [
            ("TOTAL INVOICED (W/ VAT)", f"{t['invoiced_incl']:,.0f}", f"Excl. VAT: {t['invoiced_excl']:,.0f} SAR", "blue"),
            ("PAYMENTS RECEIVED (W/ VAT)", f"{t['debit_incl']:,.0f}", f"Collection rate: {t['collection_pct']:.1f}%", "green"),
            ("BALANCE (EXCL. VAT)", f"{t['balance_excl']:,.0f}", "Combined BGCS-1 & BGCS-3", "amber"),
            ("BALANCE (W/ VAT)", f"{t['balance_incl']:,.0f}", f"{t['unpaid_count']} unpaid / {t['partial_count']} partial", "red"),
        ]

    render_kpi_cards(st, kpi_cards)

    tab_dash, tab_inv, tab_deb, tab_io = st.tabs([
        "📊 Dashboard & Balances",
        "🧾 Invoice Ledger",
        "💵 Payments & Debits",
        "📥 Import / Export & Print",
    ])

    with tab_dash:
        if inv_df.empty:
            st.info("No Statement of Account data imported yet. Open the **📥 Import / Export & Print** tab to upload your private Excel file.")
        else:
            # Site breakdown table
            st.subheader("Site Summary (SAR)")
            sum_rows = []
            for s in views["site_summaries"]:
                sum_rows.append({
                    "Site": s["site"],
                    "Invoiced (Excl. VAT)": s["invoiced_excl"],
                    "VAT": s["invoiced_vat"],
                    "Invoiced (w/ VAT)": s["invoiced_incl"],
                    "Payments (w/ VAT)": s["debit_incl"],
                    "Balance (Excl. VAT)": s["balance_excl"],
                    "Balance (w/ VAT)": s["balance_incl"],
                    "Collection %": s["collection_pct"],
                    "Unpaid": s["unpaid_count"],
                    "Partial": s["partial_count"],
                    "Audit Variance (Excl.)": s["variance_excl"],
                })
            sum_df = pd.DataFrame(sum_rows)
            st.dataframe(
                sum_df.style.format({
                    "Invoiced (Excl. VAT)": "{:,.2f}",
                    "VAT": "{:,.2f}",
                    "Invoiced (w/ VAT)": "{:,.2f}",
                    "Payments (w/ VAT)": "{:,.2f}",
                    "Balance (Excl. VAT)": "{:,.2f}",
                    "Balance (w/ VAT)": "{:,.2f}",
                    "Collection %": "{:.1f}%",
                    "Audit Variance (Excl.)": "{:,.2f}",
                }),
                use_container_width=True,
                hide_index=True,
            )

            if abs(t["variance_excl"]) > 0.01:
                st.warning(
                    f"Reconciliation Check: `Total − Debits` differs from `Unpaid + Partial` status notes by "
                    f"**SAR {t['variance_excl']:,.2f}** (excl. VAT). Review Partial rows in the Invoice Ledger tab."
                )
            else:
                st.success("Reconciliation Check Passed: `Total − Debits` matches `Unpaid + Partial` balances exactly.")

            # Monthly Billing Chart
            ch_df = inv_df.copy()
            if site_filter != "All Sites":
                ch_df = ch_df[ch_df["site"] == site_filter]
            ch_df = ch_df[ch_df["amount_excl_vat"] > 0]
            if not ch_df.empty:
                st.subheader("Monthly Billing Trend (Incl. VAT, SAR)")
                fig = px.bar(
                    ch_df,
                    x="period_label",
                    y="total_incl_vat",
                    color="status",
                    barmode="group",
                    facet_row="site" if site_filter == "All Sites" else None,
                    color_discrete_map={"Paid": "#16a34a", "Partial": "#d97706", "UnPaid": "#dc2626", "Open": "#64748b"},
                    labels={"period_label": "Month", "total_incl_vat": "Total w/ VAT (SAR)", "status": "Status"},
                )
                fig.update_layout(height=420 if site_filter == "All Sites" else 340, margin=dict(l=10, r=10, t=30, b=10))
                st.plotly_chart(fig, use_container_width=True)

    with tab_inv:
        if not inv_df.empty:
            f_col1, f_col2 = st.columns(2)
            with f_col1:
                st_opts = ["All", "Paid", "Partial", "UnPaid", "Open"]
                sel_status = st.selectbox("Status Filter", st_opts, key="soa_inv_status_f")
            with f_col2:
                q_inv = st.text_input("Search Month or Invoice #", key="soa_inv_search")

            show_df = inv_df.copy()
            if site_filter != "All Sites":
                show_df = show_df[show_df["site"] == site_filter]
            if sel_status != "All":
                show_df = show_df[show_df["status"] == sel_status]
            if q_inv.strip():
                ql = q_inv.strip().lower()
                show_df = show_df[
                    show_df["period_label"].astype(str).str.lower().str.contains(ql)
                    | show_df["invoice_no"].astype(str).str.lower().str.contains(ql)
                ]

            disp = show_df[[
                "id", "site", "seq_no", "period_label", "invoice_no",
                "amount_excl_vat", "vat_amount", "total_incl_vat", "status", "status_note", "remaining_excl_vat"
            ]].rename(columns={
                "id": "DB ID", "site": "Site", "seq_no": "S#", "period_label": "Period",
                "invoice_no": "Invoice #", "amount_excl_vat": "Amount (Excl. VAT)",
                "vat_amount": "VAT", "total_incl_vat": "Total w/ VAT",
                "status": "Status", "status_note": "Note", "remaining_excl_vat": "Rem. (Excl. VAT)",
            })
            st.dataframe(
                disp.style.map(_style_soa_status, subset=["Status"]).format({
                    "Amount (Excl. VAT)": "{:,.2f}", "VAT": "{:,.2f}",
                    "Total w/ VAT": "{:,.2f}", "Rem. (Excl. VAT)": "{:,.2f}",
                }),
                use_container_width=True,
                hide_index=True,
            )

        with st.expander("➕ Add / Edit / Delete Invoice", expanded=inv_df.empty):
            imode = st.radio("Action", ["Add New Invoice", "Edit / Delete Existing"], horizontal=True, key="soa_inv_crud_mode")
            if imode == "Add New Invoice":
                with st.form("soa_add_inv_form"):
                    c1, c2, c3, c4 = st.columns(4)
                    f_site = c1.selectbox("Site", ["BGCS-1", "BGCS-3"])
                    f_period = c2.text_input("Period (e.g. Nov-26)")
                    f_invno = c3.text_input("Invoice #")
                    f_status = c4.selectbox("Status", ["UnPaid", "Paid", "Partial", "Open"])
                    c5, c6, c7 = st.columns(3)
                    f_amt = c5.number_input("Amount Excl. VAT (SAR)", min_value=0.0, value=0.0, step=100.0)
                    f_rem = c6.number_input("Remaining Excl. VAT (if Partial)", min_value=0.0, value=0.0, step=100.0)
                    f_note = c7.text_input("Status Note (optional)")
                    if st.form_submit_button("💾 Save Invoice", type="primary"):
                        vat_v = round(f_amt * vat_rate, 2)
                        tot_v = round(f_amt + vat_v, 2)
                        rem_v = 0.0 if f_status == "Paid" else (f_rem if f_status == "Partial" else f_amt)
                        insert_soa_invoice({
                            "site": f_site, "period_label": f_period, "invoice_no": f_invno,
                            "amount_excl_vat": f_amt, "vat_amount": vat_v, "total_incl_vat": tot_v,
                            "status": f_status, "status_note": f_note or f_status, "remaining_excl_vat": rem_v,
                        }, DB_PATH)
                        st.success("Invoice saved!")
                        st.rerun()
            else:
                if inv_df.empty:
                    st.info("No invoices to edit yet.")
                else:
                    opts = {
                        f"#{r['id']} | {r['site']} | {r['period_label']} | SAR {float(r['total_incl_vat']):,.2f} ({r['status']})": int(r["id"])
                        for _, r in inv_df.iterrows()
                    }
                    sel_lbl = st.selectbox("Select Invoice", list(opts.keys()), key="soa_edit_inv_sel")
                    sel_id = opts[sel_lbl]
                    row = inv_df[inv_df["id"] == sel_id].iloc[0]
                    with st.form("soa_edit_inv_form"):
                        c1, c2, c3, c4 = st.columns(4)
                        e_site = c1.selectbox("Site", ["BGCS-1", "BGCS-3"], index=0 if row["site"] == "BGCS-1" else 1)
                        e_period = c2.text_input("Period", value=str(row["period_label"] or ""))
                        e_invno = c3.text_input("Invoice #", value=str(row["invoice_no"] or ""))
                        st_list = ["UnPaid", "Paid", "Partial", "Open"]
                        e_status = c4.selectbox("Status", st_list, index=st_list.index(row["status"]) if row["status"] in st_list else 0)
                        c5, c6, c7 = st.columns(3)
                        e_amt = c5.number_input("Amount Excl. VAT (SAR)", min_value=0.0, value=float(row["amount_excl_vat"] or 0.0), step=100.0)
                        e_rem = c6.number_input("Remaining Excl. VAT", min_value=0.0, value=float(row["remaining_excl_vat"] or 0.0), step=100.0)
                        e_note = c7.text_input("Status Note", value=str(row["status_note"] or ""))
                        b1, b2 = st.columns(2)
                        save_btn = b1.form_submit_button("✅ Update Invoice", type="primary")
                        del_btn = b2.form_submit_button("🗑️ Delete Invoice")
                        if save_btn:
                            vat_v = round(e_amt * vat_rate, 2)
                            tot_v = round(e_amt + vat_v, 2)
                            rem_v = 0.0 if e_status == "Paid" else (e_rem if e_status == "Partial" else e_amt)
                            update_soa_invoice(sel_id, {
                                "site": e_site, "seq_no": int(row["seq_no"] or 1),
                                "period_label": e_period, "invoice_no": e_invno,
                                "amount_excl_vat": e_amt, "vat_amount": vat_v, "total_incl_vat": tot_v,
                                "status": e_status, "status_note": e_note or e_status, "remaining_excl_vat": rem_v,
                            }, DB_PATH)
                            st.success("Invoice updated!")
                            st.rerun()
                        if del_btn:
                            delete_soa_invoice(sel_id, DB_PATH)
                            st.success("Invoice deleted!")
                            st.rerun()

    with tab_deb:
        if not deb_df.empty:
            show_d = deb_df.copy()
            if site_filter != "All Sites":
                show_d = show_d[show_d["site"] == site_filter]
            st.dataframe(
                show_d[["id", "site", "seq_no", "debit_date", "debit_excl_vat", "vat_amount", "total_incl_vat", "reference", "remarks"]].rename(columns={
                    "id": "DB ID", "site": "Site", "seq_no": "S#", "debit_date": "Date",
                    "debit_excl_vat": "Debit (Excl. VAT)", "vat_amount": "VAT",
                    "total_incl_vat": "Total w/ VAT", "reference": "Ref", "remarks": "Remarks",
                }).style.format({
                    "Debit (Excl. VAT)": "{:,.2f}", "VAT": "{:,.2f}", "Total w/ VAT": "{:,.2f}",
                }),
                use_container_width=True,
                hide_index=True,
            )

        with st.expander("➕ Record New Payment / Debit", expanded=deb_df.empty):
            with st.form("soa_add_deb_form"):
                c1, c2, c3, c4 = st.columns(4)
                d_site = c1.selectbox("Site", ["BGCS-1", "BGCS-3"], key="soa_deb_site")
                d_date = c2.text_input("Payment Date (e.g. Dec-26)")
                d_amt = c3.number_input("Debit Excl. VAT (SAR)", min_value=0.0, value=0.0, step=100.0)
                d_ref = c4.text_input("Reference / Transfer #")
                d_rem = st.text_input("Remarks")
                if st.form_submit_button("💾 Record Payment", type="primary"):
                    dv = round(d_amt * vat_rate, 2)
                    dtot = round(d_amt + dv, 2)
                    insert_soa_debit({
                        "site": d_site, "debit_date": d_date, "debit_excl_vat": d_amt,
                        "vat_amount": dv, "total_incl_vat": dtot, "reference": d_ref, "remarks": d_rem,
                    }, DB_PATH)
                    st.success("Payment recorded! Balance updated.")
                    st.rerun()

        if not deb_df.empty:
            with st.expander("🗑️ Delete a Payment Record", expanded=False):
                d_opts = {
                    f"#{r['id']} | {r['site']} | {r['debit_date']} | SAR {float(r['total_incl_vat']):,.2f}": int(r["id"])
                    for _, r in deb_df.iterrows()
                }
                d_sel = st.selectbox("Select Payment", list(d_opts.keys()), key="soa_del_deb_sel")
                if st.button("Delete Selected Payment", key="soa_del_deb_btn"):
                    delete_soa_debit(d_opts[d_sel], DB_PATH)
                    st.success("Payment deleted!")
                    st.rerun()

    with tab_io:
        st.subheader("1. Import Statement of Account (.xlsx)")
        st.caption("Upload your private `FSAK_Statement_of_Account_Live.xlsx` exported from Google Sheets. Data stays strictly inside this private app.")
        up = st.file_uploader("Upload Statement of Account Excel (.xlsx)", type=["xlsx"], key="soa_excel_up")
        rep = st.checkbox("Replace existing Statement of Account data", value=True, key="soa_replace_chk")
        if up is not None:
            if st.button("📥 Import Statement of Account", type="primary", key="soa_import_btn"):
                try:
                    bundle = parse_soa_excel(io.BytesIO(up.getvalue()))
                    counts = save_soa_bundle_to_db(bundle, replace=rep, db_path=DB_PATH)
                    st.success(f"Imported **{counts['invoices']}** invoice rows and **{counts['debits']}** payment/debit rows!")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Could not import Excel file: {exc}")

        st.divider()
        st.subheader("2. Export & Printable Client Statement")
        ec1, ec2 = st.columns(2)
        with ec1:
            xlsx_bytes = export_soa_excel(views, vat_rate=vat_rate)
            st.download_button(
                "📊 Download Live-Formula Excel (.xlsx)",
                xlsx_bytes,
                file_name=f"Statement_of_Account_{dt.date.today()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                disabled=inv_df.empty,
            )
        with ec2:
            html_report = build_soa_printable_html(views, vat_rate=vat_rate)
            st.download_button(
                "🖨️ Download Printable Statement (HTML → PDF)",
                html_report.encode("utf-8"),
                file_name=f"Printable_Statement_of_Account_{dt.date.today()}.html",
                mime="text/html",
                use_container_width=True,
                disabled=inv_df.empty,
            )




def _style_emp_bucket(val: Any) -> str:
    s = str(val or "").strip()
    if s == "Compliant":
        return "background-color: #dcfce7; color: #166534; font-weight: 600;"
    if s == "Expiring Soon":
        return "background-color: #fef3c7; color: #92400e; font-weight: 600;"
    if s == "Expired":
        return "background-color: #fee2e2; color: #991b1b; font-weight: 600;"
    if s == "Missing Iqama":
        return "background-color: #f3e8ff; color: #6b21a8; font-weight: 600;"
    return ""


def render_emp_compliance_section(st: Any, px: Any) -> None:
    render_hero_banner(
        st,
        "🪪 7. Employee & Driver Compliance",
        "Full workforce directory, live Iqama / Aramco ID / License expiry radar & prioritized HR action queue.",
        ["300+ Workforce", "Iqama & Aramco ID", "License Radar", "Print Action PDF"],
    )

    with st.sidebar:
        st.divider()
        st.markdown("**🪪 HR Compliance Controls**")
        emp_as_of = st.date_input("Audit As-Of Date", value=dt.date.today(), key="emp_as_of_date")
        emp_warn_days = st.slider("Expiry warning (days)", min_value=15, max_value=180, value=60, step=15, key="emp_warn_days")

    views = compute_emp_compliance_views(as_of_date=emp_as_of, warn_days=emp_warn_days, db_path=DB_PATH)
    df = views["df"]
    alerts_df = views["alerts_df"]
    k = views["kpis"]

    render_kpi_cards(
        st,
        [
            ("TOTAL WORKFORCE", k["total"], f"{k['active']} Active • {k['compliant']} Compliant", "blue"),
            ("EXPIRED DOCUMENTS", k["expired"], "Immediate renewal / stop work", "red"),
            (f"EXPIRING ≤{emp_warn_days}D", k["expiring_soon"], "Submit renewal to Jawazat / Aramco", "amber"),
            ("MISSING IQAMA", k["missing_iqama"], f"{k['action_items']} total action items", "purple"),
        ],
    )

    tab_dash, tab_act, tab_dir, tab_io = st.tabs([
        "📊 Dashboard",
        "🚨 Action Queue",
        "👥 Master Directory",
        "📥 Import / Export",
    ])

    with tab_dash:
        if df.empty:
            st.info("No Employee Compliance records imported yet. Open **📥 Import / Export** to upload your private Excel file.")
        else:
            c1, c2 = st.columns(2)
            with c1:
                st.subheader("By Compliance Status")
                b_cnt = df["compliance_bucket"].value_counts().reset_index()
                b_cnt.columns = ["Status", "Count"]
                fig1 = px.bar(
                    b_cnt, x="Status", y="Count", color="Status", text="Count",
                    color_discrete_map={
                        "Compliant": "#16a34a", "Expiring Soon": "#d97706",
                        "Expired": "#dc2626", "Missing Iqama": "#7c3aed",
                    },
                )
                fig1.update_layout(showlegend=False, height=310, margin=dict(l=10, r=10, t=20, b=10))
                st.plotly_chart(fig1, use_container_width=True)
            with c2:
                st.subheader("By Category")
                cat_cnt = df["category"].value_counts().reset_index()
                cat_cnt.columns = ["Category", "Count"]
                fig2 = px.pie(cat_cnt, names="Category", values="Count", hole=0.45)
                fig2.update_layout(height=310, margin=dict(l=10, r=10, t=20, b=10))
                st.plotly_chart(fig2, use_container_width=True)

            st.subheader("Site / Station Breakdown")
            st_tbl = df.assign(Site=df["site"].replace("", "Unassigned")).groupby("Site").agg(
                Total=("id", "count"),
                Active=("status", lambda s: (s.astype(str).str.lower() == "active").sum()),
                Compliant=("compliance_bucket", lambda s: (s == "Compliant").sum()),
                Expired=("compliance_bucket", lambda s: (s == "Expired").sum()),
                Expiring=("compliance_bucket", lambda s: (s == "Expiring Soon").sum()),
                Missing_Iqama=("iqama_no", lambda s: (s.astype(str).str.strip() == "").sum()),
            ).reset_index().sort_values("Total", ascending=False)
            st.dataframe(st_tbl, use_container_width=True, hide_index=True)

    with tab_act:
        if alerts_df.empty:
            st.success("No expired, expiring, or missing-Iqama records found!" if not df.empty else "Import your employee file first.")
        else:
            p_filter = st.multiselect(
                "Filter Priority",
                ["Expired", "Expiring Soon", "Missing Iqama"],
                default=["Expired", "Expiring Soon", "Missing Iqama"],
                key="emp_act_filter",
            )
            af = alerts_df[alerts_df["compliance_bucket"].isin(p_filter)]
            disp_a = af[[
                "emp_id", "full_name", "category", "site", "vehicle_no", "phone", "compliance_bucket", "live_flag"
            ]].rename(columns={
                "emp_id": "ID", "full_name": "Full Name", "category": "Category", "site": "Site",
                "vehicle_no": "Vehicle", "phone": "Phone", "compliance_bucket": "Priority", "live_flag": "Issue Details",
            })
            st.dataframe(
                disp_a.style.map(_style_emp_bucket, subset=["Priority"]),
                use_container_width=True,
                hide_index=True,
            )

    with tab_dir:
        if not df.empty:
            fc1, fc2, fc3 = st.columns(3)
            q_emp = fc1.text_input("Search Name, ID, Iqama, Vehicle, Phone", key="emp_search")
            cats = ["All"] + sorted(df["category"].dropna().unique().tolist())
            sel_cat = fc2.selectbox("Category", cats, key="emp_cat_f")
            sites = ["All"] + sorted(df["site"].replace("", "Unassigned").unique().tolist())
            sel_site = fc3.selectbox("Site / Station", sites, key="emp_site_f")

            fdf = df.copy()
            if sel_cat != "All":
                fdf = fdf[fdf["category"] == sel_cat]
            if sel_site != "All":
                fdf = fdf[fdf["site"].replace("", "Unassigned") == sel_site]
            if q_emp.strip():
                ql = q_emp.strip().lower()
                fdf = fdf[
                    fdf["full_name"].astype(str).str.lower().str.contains(ql)
                    | fdf["emp_id"].astype(str).str.lower().str.contains(ql)
                    | fdf["iqama_no"].astype(str).str.lower().str.contains(ql)
                    | fdf["vehicle_no"].astype(str).str.lower().str.contains(ql)
                    | fdf["phone"].astype(str).str.lower().str.contains(ql)
                ]

            disp_d = fdf[[
                "emp_id", "full_name", "category", "designation", "status", "site",
                "iqama_no", "iqama_expiry", "aramco_expiry", "license_expiry", "vehicle_no", "compliance_bucket"
            ]].rename(columns={
                "emp_id": "ID", "full_name": "Name", "category": "Category", "designation": "Designation",
                "status": "Status", "site": "Site", "iqama_no": "Iqama #", "iqama_expiry": "Iqama Exp",
                "aramco_expiry": "Aramco Exp", "license_expiry": "License Exp", "vehicle_no": "Vehicle", "compliance_bucket": "Compliance",
            })
            st.caption(f"Showing **{len(disp_d)}** of **{len(df)}** employees")
            st.dataframe(
                disp_d.style.map(_style_emp_bucket, subset=["Compliance"]),
                use_container_width=True,
                hide_index=True,
            )

        with st.expander("➕ Add / Edit / Delete Employee", expanded=df.empty):
            emode = st.radio("Action", ["Add New Employee", "Edit / Delete Existing"], horizontal=True, key="emp_crud_mode")
            if emode == "Add New Employee":
                with st.form("emp_add_form"):
                    c1, c2, c3, c4 = st.columns(4)
                    a_id = c1.text_input("Employee ID")
                    a_name = c2.text_input("Full Name *")
                    a_cat = c3.selectbox("Category", ["Fleet Driver", "Site Manpower", "Management & Corporate"])
                    a_site = c4.text_input("Site / Station")
                    c5, c6, c7, c8 = st.columns(4)
                    a_iq = c5.text_input("Iqama No")
                    a_iqe = c6.text_input("Iqama Expiry (YYYY-MM-DD)")
                    a_are = c7.text_input("Aramco ID Expiry (YYYY-MM-DD)")
                    a_lice = c8.text_input("License Expiry (YYYY-MM-DD)")
                    c9, c10, c11 = st.columns(3)
                    a_veh = c9.text_input("Assigned Vehicle No")
                    a_ph = c10.text_input("Phone")
                    a_st = c11.selectbox("Status", ["Active", "Released"])
                    if st.form_submit_button("💾 Save Employee", type="primary"):
                        if not a_name.strip():
                            st.error("Full Name is required.")
                        else:
                            insert_emp_record({
                                "emp_id": a_id.strip(), "full_name": a_name.strip(), "category": a_cat,
                                "site": _norm_emp_site(a_site), "iqama_no": a_iq.strip(),
                                "iqama_expiry": _safe_iso_dt(a_iqe), "aramco_expiry": _safe_iso_dt(a_are),
                                "license_expiry": _safe_iso_dt(a_lice), "vehicle_no": a_veh.strip(),
                                "phone": a_ph.strip(), "status": a_st,
                            }, DB_PATH)
                            st.success("Employee saved!")
                            st.rerun()
            else:
                if df.empty:
                    st.info("No employees to edit yet.")
                else:
                    opts = {f"{r['emp_id'] or r['id']} — {r['full_name']} ({r['site'] or 'Unassigned'})": int(r["id"]) for _, r in df.iterrows()}
                    sel_k = st.selectbox("Select Employee", list(opts.keys()), key="emp_edit_sel")
                    rid = opts[sel_k]
                    er = df[df["id"] == rid].iloc[0]
                    with st.form("emp_edit_form"):
                        c1, c2, c3, c4 = st.columns(4)
                        e_id = c1.text_input("Employee ID", value=str(er["emp_id"] or ""))
                        e_name = c2.text_input("Full Name *", value=str(er["full_name"] or ""))
                        e_cat = c3.text_input("Category", value=str(er["category"] or ""))
                        e_site = c4.text_input("Site / Station", value=str(er["site"] or ""))
                        c5, c6, c7, c8 = st.columns(4)
                        e_iq = c5.text_input("Iqama No", value=str(er["iqama_no"] or ""))
                        e_iqe = c6.text_input("Iqama Expiry (YYYY-MM-DD)", value=str(er["iqama_expiry"] or ""))
                        e_are = c7.text_input("Aramco ID Expiry (YYYY-MM-DD)", value=str(er["aramco_expiry"] or ""))
                        e_lice = c8.text_input("License Expiry (YYYY-MM-DD)", value=str(er["license_expiry"] or ""))
                        c9, c10, c11 = st.columns(3)
                        e_veh = c9.text_input("Vehicle No", value=str(er["vehicle_no"] or ""))
                        e_ph = c10.text_input("Phone", value=str(er["phone"] or ""))
                        e_st = c11.selectbox("Status", ["Active", "Released"], index=0 if str(er["status"]).lower() == "active" else 1)
                        b1, b2 = st.columns(2)
                        upd = b1.form_submit_button("✅ Update Employee", type="primary")
                        dl = b2.form_submit_button("🗑️ Delete Employee")
                        if upd:
                            update_emp_record(rid, {
                                "emp_id": e_id.strip(), "full_name": e_name.strip(), "category": e_cat.strip(),
                                "designation": str(er["designation"] or ""), "status": e_st, "site": _norm_emp_site(e_site),
                                "iqama_no": e_iq.strip(), "iqama_expiry": _safe_iso_dt(e_iqe),
                                "aramco_id": str(er["aramco_id"] or ""), "aramco_expiry": _safe_iso_dt(e_are),
                                "license_expiry": _safe_iso_dt(e_lice), "vehicle_no": e_veh.strip(),
                                "vehicle_type": str(er["vehicle_type"] or ""), "phone": e_ph.strip(),
                                "email": str(er["email"] or ""), "nationality": str(er["nationality"] or ""),
                                "join_date": str(er["join_date"] or ""), "release_date": str(er["release_date"] or ""),
                                "rate": str(er["rate"] or ""),
                            }, DB_PATH)
                            st.success("Employee updated!")
                            st.rerun()
                        if dl:
                            delete_emp_record(rid, DB_PATH)
                            st.success("Employee deleted!")
                            st.rerun()

    with tab_io:
        st.subheader("1. Import Master Employee Compliance (.xlsx)")
        st.caption("Upload your private `FSAK_Master_Employee_Compliance_Live.xlsx`. All employee data stays strictly inside this private app.")
        up = st.file_uploader("Upload Employee Compliance Excel (.xlsx)", type=["xlsx"], key="emp_xlsx_up")
        rep = st.checkbox("Replace existing Employee Compliance directory", value=True, key="emp_replace_chk")
        if up is not None and st.button("📥 Import All Employees", type="primary", key="emp_import_btn"):
            try:
                recs = parse_emp_compliance_excel(io.BytesIO(up.getvalue()))
                cnt = save_emp_compliance_to_db(recs, replace=rep, db_path=DB_PATH)
                st.success(f"Imported **{cnt}** employee records successfully!")
                st.rerun()
            except Exception as exc:
                st.error(f"Could not import Excel file: {exc}")

        st.divider()
        st.subheader("2. Export Excel & Printable HR Action Report")
        ec1, ec2 = st.columns(2)
        with ec1:
            xbytes = export_emp_compliance_excel(views, emp_as_of, emp_warn_days)
            st.download_button(
                "📊 Download 3-Sheet Excel (.xlsx)",
                xbytes,
                file_name=f"Employee_Compliance_{emp_as_of}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                disabled=df.empty,
            )
        with ec2:
            hbytes = build_emp_compliance_html(views, emp_as_of, emp_warn_days).encode("utf-8")
            st.download_button(
                "🖨️ Download HR Action Report (HTML → PDF)",
                hbytes,
                file_name=f"HR_Compliance_Action_Report_{emp_as_of}.html",
                mime="text/html",
                use_container_width=True,
                disabled=df.empty,
            )




def _style_pms_flag(val: Any) -> str:
    s = str(val or "").strip()
    if s == "OK":
        return "background-color: #dcfce7; color: #166534; font-weight: 600;"
    if "Swapped" in s or "Missing" in s:
        return "background-color: #fee2e2; color: #991b1b; font-weight: 600;"
    if "High" in s:
        return "background-color: #fef3c7; color: #92400e; font-weight: 600;"
    return ""


def render_pms_section(st: Any, px: Any) -> None:
    import json as _json

    render_hero_banner(
        st,
        "🔧 8. Maintenance & PMS Logs",
        "10-point Preventive Maintenance Service checklists, KM mileage tracking & automatic data-error checks.",
        ["10-Point PMS", "KM Tracker", "Swapped-Field Check", "Print Report"],
    )

    df = load_pms_df(DB_PATH)
    tot_logs = len(df)
    uniq_plates = int(df["plate_no"].replace("", pd.NA).dropna().nunique()) if not df.empty else 0
    flagged_cnt = int((df["data_flag"] != "OK").sum()) if not df.empty else 0
    avg_items = float(df["items_done"].mean()) if not df.empty else 0.0

    render_kpi_cards(
        st,
        [
            ("TOTAL PMS LOGS", tot_logs, f"{uniq_plates} vehicles recorded", "blue"),
            ("AVG ITEMS DONE", f"{avg_items:.1f}/10", "Per maintenance sheet", "green"),
            ("DATA QUALITY ALERTS", flagged_cnt, "Swapped/missing/1M+ km", "amber" if flagged_cnt > 0 else "green"),
            ("SITES COVERED", int(df["site"].replace("", pd.NA).dropna().nunique()) if not df.empty else 0, "Active workshop sites", "purple"),
        ],
    )

    tab_dash, tab_logs, tab_form, tab_io = st.tabs([
        "📊 Dashboard",
        "🧾 Service Logs",
        "➕ Add / Edit PMS Check",
        "📥 Import / Export & Print",
    ])

    with tab_dash:
        if df.empty:
            st.info("No Maintenance / PMS logs imported yet. Open **📥 Import / Export & Print** to upload your private PMS Excel workbook.")
        else:
            flagged_df = df[df["data_flag"] != "OK"]
            if not flagged_df.empty:
                st.warning(f"**{len(flagged_df)} PMS record(s)** need review (swapped plate/driver, missing plate, or 1M+ km reading):")
                st.dataframe(
                    flagged_df[["tab_ref", "plate_no", "driver_name", "km_record", "maint_date", "data_flag"]].rename(
                        columns={"tab_ref": "Tab", "plate_no": "Plate No", "driver_name": "Driver", "km_record": "KM", "maint_date": "Date", "data_flag": "Alert"}
                    ).style.map(_style_pms_flag, subset=["Alert"]),
                    use_container_width=True,
                    hide_index=True,
                )

            c1, c2 = st.columns(2)
            with c1:
                st.subheader("Top Mileage Vehicles (KM)")
                km_df = df.dropna(subset=["km_record"]).sort_values("km_record", ascending=False).head(12)
                if not km_df.empty:
                    fig1 = px.bar(km_df, x="plate_no", y="km_record", color="site", text_auto=".2s", labels={"plate_no": "Plate", "km_record": "KM"})
                    fig1.update_layout(height=320, margin=dict(l=10, r=10, t=20, b=10))
                    st.plotly_chart(fig1, use_container_width=True)
            with c2:
                st.subheader("Checklist Completion (/10)")
                fig2 = px.histogram(df, x="items_done", nbins=10, labels={"items_done": "Checklist Items Done"})
                fig2.update_layout(height=320, margin=dict(l=10, r=10, t=20, b=10))
                st.plotly_chart(fig2, use_container_width=True)

    with tab_logs:
        if df.empty:
            st.info("No PMS logs yet.")
        else:
            q = st.text_input("Search Plate, Driver, Mechanic, or Tab", key="pms_search")
            show_df = df.copy()
            if q.strip():
                ql = q.strip().lower()
                show_df = show_df[
                    show_df["plate_no"].astype(str).str.lower().str.contains(ql)
                    | show_df["driver_name"].astype(str).str.lower().str.contains(ql)
                    | show_df["mechanic_name"].astype(str).str.lower().str.contains(ql)
                    | show_df["tab_ref"].astype(str).str.lower().str.contains(ql)
                ]
            disp = show_df[[
                "id", "tab_ref", "plate_no", "driver_name", "vehicle_type", "site", "maint_date", "km_record", "items_done", "mechanic_name", "data_flag"
            ]].rename(columns={
                "id": "DB ID", "tab_ref": "Tab", "plate_no": "Plate No", "driver_name": "Driver",
                "vehicle_type": "Type", "site": "Site", "maint_date": "Date",
                "km_record": "KM", "items_done": "Done (/10)", "mechanic_name": "Mechanic", "data_flag": "Data Check",
            })
            st.dataframe(
                disp.style.map(_style_pms_flag, subset=["Data Check"]),
                use_container_width=True,
                hide_index=True,
            )

    with tab_form:
        pmode = st.radio("Action", ["Add New PMS Check", "Edit / Fix / Delete Existing"], horizontal=True, key="pms_crud_mode")
        if pmode == "Add New PMS Check":
            with st.form("pms_add_form"):
                c1, c2, c3 = st.columns(3)
                a_plate = c1.text_input("Vehicle Plate No *")
                a_driver = c2.text_input("Driver Name")
                a_type = c3.text_input("Vehicle Type", value="Large Bus")
                c4, c5, c6 = st.columns(3)
                a_site = c4.text_input("Site", value="BGCS-3")
                a_date = c5.date_input("Maintenance Date", value=dt.date.today())
                a_km = c6.number_input("KM Reading", min_value=0, value=0, step=1000)
                a_mech = st.text_input("Mechanic Name")
                st.markdown("**10-Point Service Checklist**")
                chk_vals = []
                for idx, label in enumerate(PMS_CHECKLIST_ITEMS):
                    cc1, cc2, cc3 = st.columns([3, 1.5, 2])
                    done = cc1.checkbox(f"{idx+1}. {label}", key=f"pms_new_c_{idx}")
                    svc = cc2.text_input("Status", key=f"pms_new_s_{idx}", placeholder="Changed / OK", label_visibility="collapsed")
                    rem = cc3.text_input("Remarks", key=f"pms_new_r_{idx}", placeholder="Remarks", label_visibility="collapsed")
                    chk_vals.append({"no": idx + 1, "description": label, "service": svc, "checked": done, "remarks": rem})
                a_rem = st.text_area("General Remarks")
                if st.form_submit_button("💾 Save PMS Log", type="primary"):
                    done_cnt = sum(1 for x in chk_vals if x["checked"] or x["service"].strip())
                    km_i = int(a_km) if a_km > 0 else None
                    rec = {
                        "tab_ref": a_plate.strip()[:4] or "NEW",
                        "plate_no": a_plate.strip(), "driver_name": a_driver.strip(),
                        "vehicle_type": a_type.strip(), "site": _norm_emp_site(a_site),
                        "maint_date": a_date.isoformat(), "km_record": km_i, "km_raw": f"{km_i}km" if km_i else "",
                        "mechanic_name": a_mech.strip(), "sign_date": a_date.isoformat(),
                        "items_done": done_cnt, "checklist_json": _json.dumps(chk_vals, ensure_ascii=False),
                        "data_flag": _pms_flag_record(a_plate.strip(), a_driver.strip(), km_i, a_date.isoformat()),
                        "remarks": a_rem.strip(),
                    }
                    save_pms_logs_to_db([rec], replace=False, db_path=DB_PATH)
                    st.success("PMS service check saved!")
                    st.rerun()
        else:
            if df.empty:
                st.info("No PMS records to edit yet.")
            else:
                opts = {
                    f"#{r['id']} | Tab {r['tab_ref']} | {r['plate_no'] or 'MISSING'} | {r['driver_name']} ({r['data_flag']})": int(r["id"])
                    for _, r in df.iterrows()
                }
                sel_k = st.selectbox("Select PMS Record", list(opts.keys()), key="pms_edit_sel")
                lid = opts[sel_k]
                er = df[df["id"] == lid].iloc[0]
                with st.form("pms_edit_form"):
                    c1, c2, c3 = st.columns(3)
                    e_plate = c1.text_input("Plate No", value=str(er["plate_no"] or ""))
                    e_driver = c2.text_input("Driver Name", value=str(er["driver_name"] or ""))
                    e_type = c3.text_input("Vehicle Type", value=str(er["vehicle_type"] or ""))
                    c4, c5, c6 = st.columns(3)
                    e_site = c4.text_input("Site", value=str(er["site"] or ""))
                    e_date = c5.text_input("Maintenance Date (YYYY-MM-DD)", value=str(er["maint_date"] or ""))
                    e_km = c6.number_input("KM Reading", min_value=0, value=int(er["km_record"]) if pd.notna(er["km_record"]) else 0, step=1000)
                    e_mech = st.text_input("Mechanic Name", value=str(er["mechanic_name"] or ""))
                    e_rem = st.text_area("Remarks", value=str(er["remarks"] or ""))
                    b1, b2 = st.columns(2)
                    upd = b1.form_submit_button("✅ Update PMS Record", type="primary")
                    dl = b2.form_submit_button("🗑️ Delete Record")
                    if upd:
                        km_i = int(e_km) if e_km > 0 else None
                        md_iso = _safe_iso_dt(e_date)
                        update_pms_log(lid, {
                            "tab_ref": str(er["tab_ref"] or ""),
                            "plate_no": e_plate.strip(), "driver_name": e_driver.strip(),
                            "vehicle_type": e_type.strip(), "site": _norm_emp_site(e_site),
                            "maint_date": md_iso, "km_record": km_i, "km_raw": f"{km_i}km" if km_i else "",
                            "mechanic_name": e_mech.strip(), "sign_date": str(er["sign_date"] or ""),
                            "items_done": int(er["items_done"] or 0),
                            "checklist_json": str(er["checklist_json"] or "[]"),
                            "data_flag": _pms_flag_record(e_plate.strip(), e_driver.strip(), km_i, md_iso),
                            "remarks": e_rem.strip(),
                        }, DB_PATH)
                        st.success("PMS record updated!")
                        st.rerun()
                    if dl:
                        delete_pms_log(lid, DB_PATH)
                        st.success("PMS record deleted!")
                        st.rerun()

    with tab_io:
        st.subheader("1. Import PMS Workbook (.xlsx)")
        st.caption("Upload your private `FSAK_PMS_Preventive_Maintenance_Report.xlsx`. All vehicle tabs import automatically (blank template tab skipped).")
        up = st.file_uploader("Upload PMS Excel (.xlsx)", type=["xlsx"], key="pms_xlsx_up")
        rep = st.checkbox("Replace existing PMS logs", value=True, key="pms_replace_chk")
        if up is not None and st.button("📥 Import All PMS Tabs", type="primary", key="pms_import_btn"):
            try:
                recs = parse_pms_excel(io.BytesIO(up.getvalue()))
                cnt = save_pms_logs_to_db(recs, replace=rep, db_path=DB_PATH)
                st.success(f"Imported **{cnt}** vehicle PMS maintenance logs!")
                st.rerun()
            except Exception as exc:
                st.error(f"Could not import PMS Excel: {exc}")

        st.divider()
        st.subheader("2. Export Excel & Printable Fleet Report")
        ec1, ec2 = st.columns(2)
        with ec1:
            st.download_button(
                "📊 Download PMS Summary Excel (.xlsx)",
                export_pms_excel(df),
                file_name=f"PMS_Maintenance_Report_{dt.date.today()}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                disabled=df.empty,
            )
        with ec2:
            st.download_button(
                "🖨️ Download Printable PMS Report (HTML → PDF)",
                build_pms_printable_html(df).encode("utf-8"),
                file_name=f"Printable_PMS_Report_{dt.date.today()}.html",
                mime="text/html",
                use_container_width=True,
                disabled=df.empty,
            )


def validate_and_restore_db(raw_bytes: bytes, target_path: Path = DB_PATH) -> Tuple[bool, str]:
    """Validate uploaded bytes are a healthy SQLite DB and safely restore."""
    if not raw_bytes or len(raw_bytes) < 100 or not raw_bytes.startswith(b"SQLite format 3\x00"):
        return False, "This file is not a valid SQLite (.db) backup file."
    tmp_path = target_path.with_suffix(".restore_tmp.db")
    backup_path = target_path.with_suffix(".pre_restore.db")
    try:
        tmp_path.write_bytes(raw_bytes)
        check_conn = sqlite3.connect(str(tmp_path))
        try:
            integrity = check_conn.execute("PRAGMA integrity_check").fetchone()[0]
            tables = {
                r[0]
                for r in check_conn.execute(
                    "SELECT name FROM sqlite_master WHERE type='table'"
                ).fetchall()
            }
        finally:
            check_conn.close()
        if str(integrity).lower() != "ok":
            return False, f"Backup integrity check failed: {integrity}"
        known = {"active_fleet", "released_fleet", "attendance_employees", "gov_documents", "iso_qhse_docs", "contracts_pos"}
        if not (tables & known):
            return False, "Valid SQLite file, but no FSAK app tables were found inside."
        if target_path.exists():
            backup_path.write_bytes(target_path.read_bytes())
        target_path.write_bytes(raw_bytes)
        # Ensure any newly added tables/columns exist after restore
        get_conn(target_path).close()
        return True, f"Restored successfully! Found {len(tables & known)} app table(s)."
    except Exception as exc:
        return False, f"Restore failed: {exc}"
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except Exception:
                pass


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
                "🏛️ 3. Government Documents",
                "📜 4. ISO, QHSE & Contracts",
                "👷 5. Manpower & P&L",
                "💰 6. Statement of Account",
                "🪪 7. Employee Compliance",
                "🔧 8. Maintenance & PMS",
            ],
            label_visibility="collapsed",
        )

    if section == "🚚 1. Fleet Compliance":
        render_fleet_section(st, px)
    elif section == "🗓️ 2. Attendance Summary":
        render_attendance_section(st)
    elif section == "🏛️ 3. Government Documents":
        render_gov_documents_section(st, px)
    elif section == "📜 4. ISO, QHSE & Contracts":
        render_iso_contracts_section(st, px)
    elif section == "👷 5. Manpower & P&L":
        render_manpower_section(st, px)
    elif section == "💰 6. Statement of Account":
        render_statement_of_account_section(st, px)
    elif section == "🪪 7. Employee Compliance":
        render_emp_compliance_section(st, px)
    else:
        render_pms_section(st, px)

    with st.sidebar:
        st.divider()
        st.markdown("**🗄️ Data Backup & Restore**")
        if DB_PATH.exists():
            db_kb = DB_PATH.stat().st_size / 1024.0
            st.caption(f"Live DB: `{db_kb:.1f} KB`")
            st.download_button(
                "💾 Backup Database (.db)",
                DB_PATH.read_bytes(),
                file_name=f"fsak_backup_{dt.date.today()}.db",
                mime="application/octet-stream",
                use_container_width=True,
            )
        else:
            st.caption("No database file created yet.")

        with st.expander("🔄 Restore from Backup (.db)", expanded=False):
            st.caption("Upload a previously saved `fsak_backup_YYYY-MM-DD.db` file to restore all sections.")
            restore_up = st.file_uploader("Choose .db backup file", type=["db"], key="sidebar_db_restore")
            if restore_up is not None:
                if st.button("⚡ Restore Database Now", type="primary", use_container_width=True, key="sidebar_db_restore_btn"):
                    ok, msg = validate_and_restore_db(restore_up.getvalue(), DB_PATH)
                    if ok:
                        st.success(msg)
                        st.rerun()
                    else:
                        st.error(msg)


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
