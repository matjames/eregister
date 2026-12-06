"""StatGate: Python/PostgreSQL dashboard for eRegister Excel reports."""
from __future__ import annotations

import gzip
import calendar
import hashlib
import json
import math
import os
import re
import secrets
import hmac
import sqlite3
import sys
import zipfile
from datetime import datetime, timedelta
from email import policy
from email.parser import BytesParser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from urllib.parse import parse_qs, urlencode, urlparse
import xml.etree.ElementTree as ET
from xml.sax.saxutils import escape as xml_escape

from admin_boundaries import (
    BOUNDARY_CAVEAT,
    BOUNDARY_DOWNLOAD_URL,
    BOUNDARY_LICENSE,
    BOUNDARY_LICENSE_URL,
    BOUNDARY_PUBLISHER,
    BOUNDARY_REVIEWED,
    BOUNDARY_SOURCE_NAME,
    BOUNDARY_SOURCE_URL,
    BOUNDARY_VINTAGE,
    UGANDA_BOUNDARY_CAVEAT,
    UGANDA_BOUNDARY_LICENSE,
    UGANDA_BOUNDARY_LICENSE_URL,
    UGANDA_BOUNDARY_PUBLISHER,
    UGANDA_BOUNDARY_REVIEWED,
    UGANDA_BOUNDARY_SOURCE_NAME,
    UGANDA_BOUNDARY_SOURCE_URL,
    UGANDA_BOUNDARY_VINTAGE,
    decode_feature,
    encode_feature,
    parse_boundary_archive,
    parse_uganda_census_boundary_archive,
    scope_boundary_layers,
)
from debrief import make_debrief, summary as debrief_summary
from choropleth import (
    MAP_TARGET,
    build_choropleth_payload,
    choropleth_csv,
    choropleth_facilities_csv,
    choropleth_html,
    choropleth_png,
    rate_as_fraction,
)
from facility_map import (
    MASTER_FACILITY_FILE,
    build_facility_map,
    build_facility_map_png,
    load_master_facilities,
    match_eregister_facilities,
    normalize_facility_key,
    unresolved_facilities_csv,
)
from preview import preview_html

ROOT = Path(__file__).resolve().parents[1]
REPORT_DIR = ROOT / "data" / "reports"
PORT = int(sys.argv[1]) if len(sys.argv) > 1 else 8000
NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main", "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
MONTHS = {m.lower(): i for i, m in enumerate(("January February March April May June July August September October November December").split(), 1)}

if (ROOT / ".env").exists():
    for line in (ROOT / ".env").read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            key, value = line.split("=", 1)
            os.environ.setdefault(key.strip(), value.strip().strip("\"'"))
DATABASE_URL = os.environ.get("DATABASE_URL", "")
PREVIEW_DB = ROOT / "data" / "statgate-preview.db"
PG_SCHEMAS = (
    "statgate_reports",
    "statgate_identity",
    "statgate_operations",
    "statgate_reference",
    "statgate_audit",
)
MASTER_FACILITY_COLUMNS = (
    "nhfr_identifier", "dhis2_id", "facility_name", "short_name", "level", "ownership",
    "authority", "operational_status", "reporting_status", "region", "district", "subcounty",
    "parish", "village", "landmark", "bed_capacity", "latitude", "longitude", "opening_date",
    "created_at", "last_updated",
)
try:
    import psycopg
    from psycopg.rows import dict_row
except ImportError:
    psycopg = None
    dict_row = None


def db():
    if DATABASE_URL:
        if psycopg is None:
            raise RuntimeError("PostgreSQL driver missing. Install with: python -m pip install -r backend/requirements.txt")
        con = psycopg.connect(DATABASE_URL, row_factory=dict_row)
        set_pg_search_path(con)
        return con

    class ClosingConnection(sqlite3.Connection):
        def __exit__(self, exc_type, exc_value, traceback):
            try:
                return super().__exit__(exc_type, exc_value, traceback)
            finally:
                self.close()

    con = sqlite3.connect(PREVIEW_DB, factory=ClosingConnection)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys=ON")
    return con


def set_pg_search_path(con, first_schema="statgate_reports"):
    if not DATABASE_URL:
        return
    schemas = [first_schema] + [schema for schema in PG_SCHEMAS if schema != first_schema]
    con.execute("SET search_path TO " + ", ".join(schemas))


PG_TABLE_SCHEMAS = {
    "statgate_reports": "statgate_reports",
    "statgate_facilities": "statgate_reports",
    "statgate_facility_rows": "statgate_reports",
    "statgate_report_files": "statgate_reports",
    "statgate_report_permissions": "statgate_reports",
    "statgate_report_sources": "statgate_reports",
    "statgate_report_source_rows": "statgate_reports",
    "statgate_targets": "statgate_operations",
    "statgate_followup_actions": "statgate_operations",
    "statgate_dropoff_causes": "statgate_operations",
    "statgate_secondary_client_reports": "statgate_operations",
    "statgate_weekly_sms_districts": "statgate_operations",
    "statgate_tablet_inventory": "statgate_operations",
    "statgate_clinical_outputs": "statgate_operations",
    "statgate_users": "statgate_identity",
    "statgate_roles": "statgate_identity",
    "statgate_user_roles": "statgate_identity",
    "statgate_user_groups": "statgate_identity",
    "statgate_user_group_members": "statgate_identity",
    "statgate_org_units": "statgate_identity",
    "statgate_user_org_unit_scopes": "statgate_identity",
    "statgate_user_dimension_restrictions": "statgate_identity",
    "statgate_sessions": "statgate_identity",
    "statgate_audit_log": "statgate_audit",
    "statgate_master_facilities": "statgate_reference",
    "statgate_reference_files": "statgate_reference",
    "statgate_boundary_sources": "statgate_reference",
    "statgate_administrative_boundaries": "statgate_reference",
}


def prepare_postgres_schemas(con):
    if not DATABASE_URL:
        return
    for schema in PG_SCHEMAS:
        con.execute(f"CREATE SCHEMA IF NOT EXISTS {schema}")
        con.execute(f"REVOKE ALL ON SCHEMA {schema} FROM PUBLIC")
        con.execute(f"REVOKE ALL ON ALL TABLES IN SCHEMA {schema} FROM PUBLIC")
        con.execute(f"ALTER DEFAULT PRIVILEGES IN SCHEMA {schema} REVOKE ALL ON TABLES FROM PUBLIC")

    public_tables = {
        row["table_name"]
        for row in con.execute(
            "SELECT table_name FROM information_schema.tables "
            "WHERE table_schema='public' AND table_type='BASE TABLE'"
        )
    }
    for table, schema in PG_TABLE_SCHEMAS.items():
        if table not in public_tables:
            continue
        already_moved = con.execute(
            "SELECT 1 FROM information_schema.tables WHERE table_schema=%s AND table_name=%s",
            (schema, table),
        ).fetchone()
        if already_moved:
            raise RuntimeError(
                f"Both public.{table} and {schema}.{table} exist; resolve this duplicate before migration."
            )
        con.execute(f"ALTER TABLE public.{table} SET SCHEMA {schema}")

    remaining = sorted(
        table for table in public_tables
        if table.startswith("statgate_") and table not in PG_TABLE_SCHEMAS
    )
    if remaining:
        raise RuntimeError("Unmapped StatGate tables remain in public: " + ", ".join(remaining))
    for schema in PG_SCHEMAS:
        con.execute(f"REVOKE ALL ON ALL TABLES IN SCHEMA {schema} FROM PUBLIC")
    set_pg_search_path(con)


def init_db():
    with db() as con:
        prepare_postgres_schemas(con)
        set_pg_search_path(con, "statgate_reports")
        id_type = "BIGSERIAL PRIMARY KEY" if DATABASE_URL else "INTEGER PRIMARY KEY AUTOINCREMENT"
        report_id_type = "BIGINT" if DATABASE_URL else "INTEGER"
        source_id_type = "BIGINT" if DATABASE_URL else "INTEGER"
        marker = "%s" if DATABASE_URL else "?"
        file_type = "BYTEA" if DATABASE_URL else "BLOB"
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_reports (
          id {id_type}, name TEXT NOT NULL, "window" TEXT NOT NULL,
          window_end TEXT NOT NULL, uploaded_at TEXT NOT NULL,
          facilities INTEGER NOT NULL DEFAULT 0, active INTEGER NOT NULL DEFAULT 0,
          recording INTEGER NOT NULL DEFAULT 0, flagged INTEGER NOT NULL DEFAULT 0, coverage REAL NOT NULL DEFAULT 0,
          source_sha256 TEXT,
          UNIQUE(window_end))""")
        ensure_report_columns(con)
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_facilities (
          report_id {report_id_type} NOT NULL REFERENCES statgate_reports(id) ON DELETE CASCADE,
          facility TEXT NOT NULL, region TEXT NOT NULL, district TEXT NOT NULL,
          ownership TEXT, rate REAL, weekday_rate REAL, status TEXT NOT NULL,
          last_status TEXT, movement TEXT, rate_change REAL, days_recorded REAL,
          longest_silence REAL, days_since_last REAL, clients REAL,
          PRIMARY KEY(report_id, facility, district))""")
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_facility_rows (
          report_id {report_id_type} NOT NULL REFERENCES statgate_reports(id) ON DELETE CASCADE,
          source_row INTEGER NOT NULL, history_matchable INTEGER NOT NULL DEFAULT 1,
          analysis_excluded INTEGER NOT NULL DEFAULT 0, exclusion_reason TEXT NOT NULL DEFAULT '',
          facility TEXT NOT NULL, region TEXT NOT NULL, district TEXT NOT NULL,
          ownership TEXT, facility_level TEXT, rate REAL, weekday_rate REAL, status TEXT NOT NULL,
          raw_status TEXT, last_status TEXT, movement TEXT, rate_change REAL,
          days_recorded REAL, longest_silence REAL, days_since_last REAL, days_since_first REAL,
          days_silent_before_restart REAL, clients REAL, clients_per_recorded_day REAL,
          clients_per_calendar_day REAL, services_recorded REAL, baseline_clients REAL,
          first_record TEXT, last_record TEXT, baseline_last_record TEXT, facility_history TEXT,
          PRIMARY KEY(report_id, source_row))""")
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_report_sources (
          id {id_type}, report_id {report_id_type} REFERENCES statgate_reports(id) ON DELETE SET NULL,
          name TEXT NOT NULL, window_start TEXT, window_end TEXT, uploaded_at TEXT NOT NULL,
          period_source TEXT NOT NULL DEFAULT 'Unknown', source_sha256 TEXT NOT NULL,
          content_type TEXT NOT NULL DEFAULT 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          source_bytes {file_type} NOT NULL, source_rows INTEGER NOT NULL DEFAULT 0,
          is_selected INTEGER NOT NULL DEFAULT 0, import_status TEXT NOT NULL DEFAULT 'imported',
          import_error TEXT NOT NULL DEFAULT '', quality_json TEXT NOT NULL DEFAULT '{{}}',
          UNIQUE(name, source_sha256))""")
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_report_source_rows (
          source_id {source_id_type} NOT NULL REFERENCES statgate_report_sources(id) ON DELETE CASCADE,
          source_row INTEGER NOT NULL, row_json TEXT NOT NULL,
          PRIMARY KEY(source_id, source_row))""")
        con.execute("CREATE INDEX IF NOT EXISTS statgate_report_sources_window_idx ON statgate_report_sources(window_end)")
        con.execute("CREATE INDEX IF NOT EXISTS statgate_report_sources_report_idx ON statgate_report_sources(report_id)")
        con.execute("CREATE INDEX IF NOT EXISTS statgate_facility_rows_region_idx ON statgate_facility_rows(report_id, region)")
        con.execute("CREATE INDEX IF NOT EXISTS statgate_facility_rows_district_idx ON statgate_facility_rows(report_id, district)")
        quality_columns_added = ensure_facility_row_columns(con)
        set_pg_search_path(con, "statgate_operations")
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_targets (
          key TEXT NOT NULL, value REAL NOT NULL, updated_at TEXT NOT NULL,
          PRIMARY KEY(key))""")
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_followup_actions (
          identity_key TEXT PRIMARY KEY, facility TEXT NOT NULL, region TEXT NOT NULL, district TEXT NOT NULL,
          assigned_to TEXT NOT NULL DEFAULT '', due_date TEXT, barrier TEXT NOT NULL DEFAULT '', note TEXT NOT NULL DEFAULT '',
          state TEXT NOT NULL DEFAULT 'Open', updated_at TEXT NOT NULL)""")
        con.execute("""CREATE TABLE IF NOT EXISTS statgate_dropoff_causes (
          facility TEXT NOT NULL, region TEXT NOT NULL, district TEXT NOT NULL,
          cause TEXT NOT NULL, updated_by TEXT NOT NULL, updated_at TEXT NOT NULL,
          PRIMARY KEY(facility, region, district))""")
        con.execute("""CREATE TABLE IF NOT EXISTS statgate_secondary_client_reports (
          source_system TEXT NOT NULL CHECK(source_system IN ('dhis2_hmis105')),
          facility_uid TEXT NOT NULL, reporting_window_end TEXT NOT NULL,
          reported_clients NUMERIC NOT NULL CHECK(reported_clients >= 0),
          imported_at TEXT NOT NULL, source_reference TEXT NOT NULL DEFAULT '',
          PRIMARY KEY(source_system, facility_uid, reporting_window_end))""")
        con.execute("""CREATE TABLE IF NOT EXISTS statgate_weekly_sms_districts (
          region TEXT NOT NULL, district TEXT NOT NULL, reporting_window_end TEXT NOT NULL,
          reported_clients NUMERIC NOT NULL CHECK(reported_clients >= 0),
          imported_at TEXT NOT NULL, source_reference TEXT NOT NULL DEFAULT '',
          PRIMARY KEY(region, district, reporting_window_end))""")
        con.execute("""CREATE TABLE IF NOT EXISTS statgate_tablet_inventory (
          facility_uid TEXT NOT NULL, reporting_window_end TEXT NOT NULL,
          tablets_issued NUMERIC CHECK(tablets_issued >= 0),
          active_syncing NUMERIC CHECK(active_syncing >= 0),
          returned_in_store NUMERIC CHECK(returned_in_store >= 0),
          damaged_or_lost NUMERIC CHECK(damaged_or_lost >= 0),
          imported_at TEXT NOT NULL, source_reference TEXT NOT NULL DEFAULT '',
          PRIMARY KEY(facility_uid, reporting_window_end))""")
        con.execute("""CREATE TABLE IF NOT EXISTS statgate_clinical_outputs (
          facility_uid TEXT NOT NULL, reporting_window_end TEXT NOT NULL,
          opd_attendance NUMERIC CHECK(opd_attendance >= 0),
          malaria_rdt_tests NUMERIC CHECK(malaria_rdt_tests >= 0),
          malaria_rdt_positive NUMERIC CHECK(malaria_rdt_positive >= 0),
          anc_first_visits NUMERIC CHECK(anc_first_visits >= 0),
          imported_at TEXT NOT NULL, source_reference TEXT NOT NULL DEFAULT '',
          PRIMARY KEY(facility_uid, reporting_window_end))""")
        con.execute("CREATE INDEX IF NOT EXISTS statgate_secondary_client_window_idx ON statgate_secondary_client_reports(reporting_window_end)")
        con.execute("CREATE INDEX IF NOT EXISTS statgate_weekly_sms_window_idx ON statgate_weekly_sms_districts(reporting_window_end)")
        con.execute("CREATE INDEX IF NOT EXISTS statgate_tablet_inventory_window_idx ON statgate_tablet_inventory(reporting_window_end)")
        con.execute("CREATE INDEX IF NOT EXISTS statgate_clinical_outputs_window_idx ON statgate_clinical_outputs(reporting_window_end)")
        ensure_followup_action_columns(con)
        set_pg_search_path(con, "statgate_audit")
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_audit_log (
          id {id_type}, event_type TEXT NOT NULL, entity TEXT NOT NULL,
          occurred_at TEXT NOT NULL, detail_json TEXT NOT NULL DEFAULT '{{}}')""")
        con.execute("CREATE INDEX IF NOT EXISTS statgate_audit_log_time_idx ON statgate_audit_log(occurred_at)")
        init_access_schema(con, id_type, report_id_type)
        set_pg_search_path(con, "statgate_reference")
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_reference_files (
          name TEXT PRIMARY KEY, source_sha256 TEXT NOT NULL, source_bytes {file_type} NOT NULL,
          updated_at TEXT NOT NULL)""")
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_master_facilities (
          source_row INTEGER PRIMARY KEY, {', '.join(f'{column} TEXT' for column in MASTER_FACILITY_COLUMNS)})""")
        con.execute("CREATE INDEX IF NOT EXISTS statgate_master_facilities_name_idx ON statgate_master_facilities(facility_name)")
        con.execute("CREATE INDEX IF NOT EXISTS statgate_master_facilities_location_idx ON statgate_master_facilities(region, district)")
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_boundary_sources (
          source_sha256 TEXT PRIMARY KEY, source_name TEXT NOT NULL, source_url TEXT NOT NULL,
          publisher TEXT NOT NULL, boundary_vintage TEXT NOT NULL, reviewed_at TEXT NOT NULL,
          license TEXT NOT NULL, license_url TEXT NOT NULL, caveat TEXT NOT NULL,
          layer_counts_json TEXT NOT NULL, source_bytes {file_type} NOT NULL,
          imported_at TEXT NOT NULL)""")
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_administrative_boundaries (
          source_sha256 TEXT NOT NULL REFERENCES statgate_boundary_sources(source_sha256) ON DELETE CASCADE,
          admin_level INTEGER NOT NULL, feature_id TEXT NOT NULL,
          feature_gzip {file_type} NOT NULL,
          PRIMARY KEY(source_sha256, admin_level, feature_id))""")
        con.execute("CREATE INDEX IF NOT EXISTS statgate_admin_boundaries_level_idx ON statgate_administrative_boundaries(source_sha256, admin_level)")
        set_pg_search_path(con)
        existing_target = con.execute("SELECT 1 FROM statgate_targets WHERE key='daily_recording_rate_target'").fetchone()
        if not existing_target:
            con.execute(f"INSERT INTO statgate_targets (key, value, updated_at) VALUES ({marker}, {marker}, {marker})",
                        ("daily_recording_rate_target", 0.8, datetime.now().astimezone().isoformat(timespec="seconds")))
        legacy_rows_migrated = migrate_legacy_facility_rows(con)
        if quality_columns_added or legacy_rows_migrated:
            classify_existing_rows(con)


ROLE_NAMES = ("Superuser", "Regional Team Lead", "Partner", "Report Uploader", "Debrief Viewer")


def init_access_schema(con, id_type, report_id_type):
    set_pg_search_path(con, "statgate_identity")
    marker = "%s" if DATABASE_URL else "?"
    con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_users (
      id {id_type}, username TEXT NOT NULL UNIQUE, email TEXT NOT NULL DEFAULT '',
      first_name TEXT NOT NULL, last_name TEXT NOT NULL, password_hash TEXT NOT NULL,
      disabled INTEGER NOT NULL DEFAULT 0, expires_at TEXT, language TEXT NOT NULL DEFAULT 'en',
      database_language TEXT NOT NULL DEFAULT 'en', mobile TEXT NOT NULL DEFAULT '',
      whatsapp TEXT NOT NULL DEFAULT '', telegram TEXT NOT NULL DEFAULT '',
      oidc_identifier TEXT NOT NULL DEFAULT '', ldap_identifier TEXT NOT NULL DEFAULT '',
      external_auth_only INTEGER NOT NULL DEFAULT 0, created_at TEXT NOT NULL,
      updated_at TEXT NOT NULL)""")
    user_cols = {r["column_name"] for r in con.execute("SELECT column_name FROM information_schema.columns WHERE table_name='statgate_users'")} if DATABASE_URL else {r["name"] for r in con.execute("PRAGMA table_info(statgate_users)")}
    if "max_org_unit_level" not in user_cols:
        con.execute("ALTER TABLE statgate_users ADD COLUMN max_org_unit_level INTEGER NOT NULL DEFAULT 3")
    con.execute("CREATE TABLE IF NOT EXISTS statgate_roles (id TEXT PRIMARY KEY, name TEXT NOT NULL UNIQUE)")
    con.execute("CREATE TABLE IF NOT EXISTS statgate_user_roles (user_id BIGINT NOT NULL, role_id TEXT NOT NULL, PRIMARY KEY(user_id,role_id), FOREIGN KEY(user_id) REFERENCES statgate_users(id) ON DELETE CASCADE, FOREIGN KEY(role_id) REFERENCES statgate_roles(id) ON DELETE CASCADE)")
    con.execute("CREATE TABLE IF NOT EXISTS statgate_user_groups (id TEXT PRIMARY KEY, name TEXT NOT NULL UNIQUE, description TEXT NOT NULL DEFAULT '')")
    con.execute("CREATE TABLE IF NOT EXISTS statgate_user_group_members (user_id BIGINT NOT NULL, group_id TEXT NOT NULL, PRIMARY KEY(user_id,group_id), FOREIGN KEY(user_id) REFERENCES statgate_users(id) ON DELETE CASCADE, FOREIGN KEY(group_id) REFERENCES statgate_user_groups(id) ON DELETE CASCADE)")
    con.execute("CREATE TABLE IF NOT EXISTS statgate_org_units (id TEXT PRIMARY KEY, unit_type TEXT NOT NULL, name TEXT NOT NULL, region TEXT NOT NULL DEFAULT '', district TEXT NOT NULL DEFAULT '', facility TEXT NOT NULL DEFAULT '', parent_id TEXT REFERENCES statgate_org_units(id) ON DELETE CASCADE, unit_level INTEGER NOT NULL)")
    con.execute("CREATE INDEX IF NOT EXISTS statgate_org_units_parent_idx ON statgate_org_units(parent_id)")
    con.execute("CREATE TABLE IF NOT EXISTS statgate_user_org_unit_scopes (user_id BIGINT NOT NULL, unit_id TEXT NOT NULL, scope_type TEXT NOT NULL, PRIMARY KEY(user_id,unit_id,scope_type), FOREIGN KEY(user_id) REFERENCES statgate_users(id) ON DELETE CASCADE, FOREIGN KEY(unit_id) REFERENCES statgate_org_units(id) ON DELETE CASCADE)")
    con.execute("CREATE TABLE IF NOT EXISTS statgate_user_dimension_restrictions (user_id BIGINT NOT NULL, dimension TEXT NOT NULL, PRIMARY KEY(user_id,dimension), FOREIGN KEY(user_id) REFERENCES statgate_users(id) ON DELETE CASCADE)")
    con.execute("CREATE TABLE IF NOT EXISTS statgate_sessions (token_hash TEXT PRIMARY KEY, user_id BIGINT NOT NULL, expires_at TEXT NOT NULL, created_at TEXT NOT NULL, FOREIGN KEY(user_id) REFERENCES statgate_users(id) ON DELETE CASCADE)")
    con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_subscriptions (
      id {id_type}, user_id BIGINT NOT NULL, plan_code TEXT NOT NULL,
      status TEXT NOT NULL DEFAULT 'active', amount_usd REAL NOT NULL, amount_ugx BIGINT NOT NULL,
      fx_rate REAL NOT NULL, started_at TEXT NOT NULL, ends_at TEXT NOT NULL,
      payment_id BIGINT, created_at TEXT NOT NULL,
      FOREIGN KEY(user_id) REFERENCES statgate_users(id) ON DELETE CASCADE)""")
    con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_payment_requests (
      id {id_type}, user_id BIGINT NOT NULL, plan_code TEXT NOT NULL,
      amount_usd REAL NOT NULL, amount_ugx BIGINT NOT NULL, fx_rate REAL NOT NULL,
      payment_method TEXT NOT NULL, payment_reference TEXT NOT NULL,
      status TEXT NOT NULL DEFAULT 'pending', created_at TEXT NOT NULL,
      reviewed_at TEXT, reviewed_by BIGINT,
      FOREIGN KEY(user_id) REFERENCES statgate_users(id) ON DELETE CASCADE)""")
    con.execute("CREATE INDEX IF NOT EXISTS statgate_subscriptions_user_idx ON statgate_subscriptions(user_id, ends_at)")
    con.execute("CREATE INDEX IF NOT EXISTS statgate_payment_requests_status_idx ON statgate_payment_requests(status, created_at)")
    con.execute("CREATE TABLE IF NOT EXISTS statgate_billing_settings (setting_key TEXT PRIMARY KEY, setting_value TEXT NOT NULL DEFAULT '')")
    for setting_key in ("mtn_collection_number", "airtel_collection_number"):
        con.execute(f"INSERT INTO statgate_billing_settings(setting_key,setting_value) VALUES({marker},{marker}) ON CONFLICT(setting_key) DO NOTHING", (setting_key, ""))
    for name in ROLE_NAMES:
        con.execute(f"INSERT INTO statgate_roles(id,name) VALUES({marker},{marker}) ON CONFLICT(id) DO NOTHING", (name.casefold().replace(" ", "_"), name))
    set_pg_search_path(con, "statgate_reports")
    file_type = "BYTEA" if DATABASE_URL else "BLOB"
    con.execute("CREATE TABLE IF NOT EXISTS statgate_report_permissions (report_id BIGINT NOT NULL, permission_type TEXT NOT NULL, permission_value TEXT NOT NULL, PRIMARY KEY(report_id,permission_type,permission_value), FOREIGN KEY(report_id) REFERENCES statgate_reports(id) ON DELETE CASCADE)")
    con.execute(f"CREATE TABLE IF NOT EXISTS statgate_report_files (report_id BIGINT PRIMARY KEY, name TEXT NOT NULL, content_type TEXT NOT NULL DEFAULT 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', source_bytes {file_type} NOT NULL, source_sha256 TEXT, FOREIGN KEY(report_id) REFERENCES statgate_reports(id) ON DELETE CASCADE)")
    set_pg_search_path(con)


def password_hash(password):
    if not isinstance(password, str) or not 8 <= len(password) <= 72:
        raise ValueError("Password must be 8 to 72 characters.")
    if not (re.search(r"[A-Z]", password) and re.search(r"[a-z]", password)
            and re.search(r"\d", password) and re.search(r"[^A-Za-z0-9]", password)):
        raise ValueError("Password must include uppercase, lowercase, number, and special character.")
    salt = secrets.token_bytes(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode(), salt, 310_000)
    return "pbkdf2_sha256$310000$" + salt.hex() + "$" + digest.hex()


def check_password(password, encoded):
    try:
        algorithm, rounds, salt, expected = encoded.split("$")
        if algorithm != "pbkdf2_sha256":
            return False
        actual = hashlib.pbkdf2_hmac("sha256", password.encode(), bytes.fromhex(salt), int(rounds)).hex()
        return hmac.compare_digest(actual, expected)
    except (ValueError, TypeError, AttributeError):
        return False


def sync_org_units():
    """Keep the searchable Uganda org-unit tree synchronized with uploaded rows."""
    try:
        rows = [row for bundle in debrief_bundles(include_overlaps=True) for row in bundle["rows"]]
    except Exception:
        return
    marker = "%s" if DATABASE_URL else "?"
    now_units = {}
    def key(level, *parts):
        raw = "|".join((level, *parts)).casefold()
        return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:32]
    national = key("national", "Uganda")
    now_units[national] = ("national", "Uganda", "", "", "", None, 0)
    for row in rows:
        region = str(row.get("region") or "Unknown").strip()
        district = str(row.get("district") or "Unknown").strip()
        facility = str(row.get("facility") or "Unknown").strip()
        r_id, d_id, f_id = key("region", region), key("district", region, district), key("facility", region, district, facility)
        now_units[r_id] = ("region", region, region, "", "", national, 1)
        now_units[d_id] = ("district", district, region, district, "", r_id, 2)
        now_units[f_id] = ("facility", facility, region, district, facility, d_id, 3)
    with db() as con:
        for uid, values in now_units.items():
            unit_type, name, region, district, facility, parent, level = values
            exists = con.execute(f"SELECT 1 FROM statgate_org_units WHERE id={marker}", (uid,)).fetchone()
            if exists:
                con.execute(f"UPDATE statgate_org_units SET unit_type={marker},name={marker},region={marker},district={marker},facility={marker},parent_id={marker},unit_level={marker} WHERE id={marker}", (unit_type, name, region, district, facility, parent, level, uid))
            else:
                con.execute(f"INSERT INTO statgate_org_units(id,unit_type,name,region,district,facility,parent_id,unit_level) VALUES({','.join([marker]*8)})", (uid, unit_type, name, region, district, facility, parent, level))


def sync_report_files():
    """Backfill stored source workbooks only when their saved fingerprint matches."""
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        reports = [dict(r) for r in con.execute("SELECT id,name,source_sha256 FROM statgate_reports")]
        stored = {r["report_id"] for r in con.execute("SELECT report_id FROM statgate_report_files")}
        by_name = {r["name"].casefold(): r for r in reports}
        for file in REPORT_DIR.glob("*.xlsx"):
            report = by_name.get(file.name.casefold())
            if not report or report["id"] in stored or not report.get("source_sha256"):
                continue
            content = file.read_bytes()
            fingerprint = hashlib.sha256(content).hexdigest()
            if fingerprint != report["source_sha256"]:
                continue
            con.execute(f"INSERT INTO statgate_report_files(report_id,name,content_type,source_bytes,source_sha256) VALUES({','.join([marker]*5)}) ON CONFLICT(report_id) DO NOTHING",
                        (report["id"], file.name, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", content, fingerprint))


def sync_report_sources():
    """Archive every source workbook, including alternate files for the same period."""
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        reports = {
            str(row["window_end"]): dict(row)
            for row in con.execute("SELECT id, name, window_end, source_sha256 FROM statgate_reports")
        }
        stored_sources = {
            (str(row["name"]).casefold(), str(row["source_sha256"])): dict(row)
            for row in con.execute("SELECT name,source_sha256,window_end,report_id,import_status FROM statgate_report_sources")
        }
        for file in sorted(REPORT_DIR.glob("*.xlsx")):
            content = file.read_bytes()
            fingerprint = hashlib.sha256(content).hexdigest()
            stored = stored_sources.get((file.name.casefold(), fingerprint))
            if stored:
                existing_report = reports.get(str(stored.get("window_end") or ""))
                expected_status = (
                    "selected" if existing_report and existing_report["name"].casefold() == file.name.casefold()
                    and existing_report.get("source_sha256") == fingerprint
                    else "alternate_source" if existing_report else "not_selected"
                )
                expected_report_id = existing_report["id"] if existing_report else None
                if stored["import_status"] == expected_status and stored["report_id"] == expected_report_id:
                    continue
            report = None
            start = end = None
            records = []
            metadata = {}
            quality = {}
            import_error = ""
            import_status = "unparsed"
            try:
                start, end, records, metadata = parse_xlsx(content, file.name)
                quality = import_quality(records, metadata)
                report = reports.get(end)
                import_status = (
                    "selected"
                    if report and report["name"].casefold() == file.name.casefold()
                    and report.get("source_sha256") == fingerprint
                    else "alternate_source" if report else "not_selected"
                )
            except (ValueError, KeyError, zipfile.BadZipFile, ET.ParseError) as exc:
                import_error = str(exc)
                print(f"Archived but could not parse source workbook {file.name}: {import_error}")
            report_id = report["id"] if report else None
            selected = int(import_status == "selected")
            con.execute(
                f"""INSERT INTO statgate_report_sources
                    (report_id,name,window_start,window_end,uploaded_at,period_source,source_sha256,
                     source_bytes,source_rows,is_selected,import_status,import_error,quality_json)
                    VALUES({','.join([marker] * 13)})
                    ON CONFLICT(name,source_sha256) DO UPDATE SET
                      report_id=excluded.report_id,window_start=excluded.window_start,
                      window_end=excluded.window_end,period_source=excluded.period_source,
                      source_bytes=excluded.source_bytes,source_rows=excluded.source_rows,
                      is_selected=excluded.is_selected,import_status=excluded.import_status,
                      import_error=excluded.import_error,quality_json=excluded.quality_json""",
                (report_id, file.name, start, end, datetime.now().astimezone().isoformat(timespec="seconds"),
                 metadata.get("period_source", "Unknown"), fingerprint, content, len(records), selected,
                 import_status, import_error, json.dumps(quality, ensure_ascii=False)),
            )
            source = con.execute(
                f"SELECT id FROM statgate_report_sources WHERE name={marker} AND source_sha256={marker}",
                (file.name, fingerprint),
            ).fetchone()
            con.execute(f"DELETE FROM statgate_report_source_rows WHERE source_id={marker}", (source["id"],))
            if records:
                con.cursor().executemany(
                    f"INSERT INTO statgate_report_source_rows(source_id,source_row,row_json) "
                    f"VALUES({marker},{marker},{marker})",
                    [(source["id"], row.get("source_row") or index, json.dumps(
                        row, ensure_ascii=False, sort_keys=True, default=str))
                     for index, row in enumerate(records, 1)],
                )


def sync_master_facilities():
    """Persist the master list privately and keep the database copy current."""
    if not MASTER_FACILITY_FILE.is_file():
        with db() as con:
            count = con.execute("SELECT COUNT(*) AS n FROM statgate_master_facilities").fetchone()["n"]
        if count:
            return
        raise FileNotFoundError(f"Master facility list was not found: {MASTER_FACILITY_FILE}")

    content = MASTER_FACILITY_FILE.read_bytes()
    fingerprint = hashlib.sha256(content).hexdigest()
    rows = load_master_facilities(MASTER_FACILITY_FILE)
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        stored = con.execute(
            f"SELECT source_sha256 FROM statgate_reference_files WHERE name={marker}",
            (MASTER_FACILITY_FILE.name,),
        ).fetchone()
        row_count = con.execute("SELECT COUNT(*) AS n FROM statgate_master_facilities").fetchone()["n"]
        if stored and stored["source_sha256"] == fingerprint and row_count == len(rows):
            return
        columns = ", ".join(MASTER_FACILITY_COLUMNS)
        values = ",".join([marker] * (len(MASTER_FACILITY_COLUMNS) + 1))
        con.execute("DELETE FROM statgate_master_facilities")
        con.cursor().executemany(
            f"INSERT INTO statgate_master_facilities(source_row,{columns}) VALUES({values})",
            [(index, *(row.get(column) or None for column in MASTER_FACILITY_COLUMNS))
             for index, row in enumerate(rows, 1)],
        )
        con.execute(
            f"""INSERT INTO statgate_reference_files(name,source_sha256,source_bytes,updated_at)
                VALUES({marker},{marker},{marker},{marker})
                ON CONFLICT(name) DO UPDATE SET source_sha256=excluded.source_sha256,
                  source_bytes=excluded.source_bytes,updated_at=excluded.updated_at""",
            (MASTER_FACILITY_FILE.name, fingerprint, content,
             datetime.now().astimezone().isoformat(timespec="seconds")),
        )


def database_master_facilities():
    columns = ", ".join(MASTER_FACILITY_COLUMNS)
    with db() as con:
        return [dict(row) for row in con.execute(
            f"SELECT {columns} FROM statgate_master_facilities ORDER BY source_row"
        )]


def import_administrative_boundaries(source_bytes, source_url=BOUNDARY_SOURCE_URL):
    """Validate and privately store boundary geometry and its licensed source archive."""
    layers = parse_boundary_archive(source_bytes)
    return _store_administrative_boundaries(source_bytes, layers, {
        "source_name": BOUNDARY_SOURCE_NAME,
        "source_url": source_url,
        "publisher": BOUNDARY_PUBLISHER,
        "boundary_vintage": BOUNDARY_VINTAGE,
        "reviewed_at": BOUNDARY_REVIEWED,
        "license": BOUNDARY_LICENSE,
        "license_url": BOUNDARY_LICENSE_URL,
        "caveat": BOUNDARY_CAVEAT,
    })


def import_uganda_census_boundaries(source_bytes):
    """Validate and privately store the pinned UBOS 2024 census boundary release."""
    layers = parse_uganda_census_boundary_archive(source_bytes)
    return _store_administrative_boundaries(source_bytes, layers, {
        "source_name": UGANDA_BOUNDARY_SOURCE_NAME,
        "source_url": UGANDA_BOUNDARY_SOURCE_URL,
        "publisher": UGANDA_BOUNDARY_PUBLISHER,
        "boundary_vintage": UGANDA_BOUNDARY_VINTAGE,
        "reviewed_at": UGANDA_BOUNDARY_REVIEWED,
        "license": UGANDA_BOUNDARY_LICENSE,
        "license_url": UGANDA_BOUNDARY_LICENSE_URL,
        "caveat": UGANDA_BOUNDARY_CAVEAT,
    })


def _store_administrative_boundaries(source_bytes, layers, source):
    digest = hashlib.sha256(source_bytes).hexdigest()
    counts = {str(level): len(features) for level, features in layers.items()}
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        existing = con.execute(
            f"SELECT 1 FROM statgate_boundary_sources WHERE source_sha256={marker}",
            (digest,),
        ).fetchone()
        if existing:
            return {"source_sha256": digest, "layer_counts": counts, "already_imported": True}
        con.execute(
            f"""INSERT INTO statgate_boundary_sources
                (source_sha256,source_name,source_url,publisher,boundary_vintage,reviewed_at,
                 license,license_url,caveat,layer_counts_json,source_bytes,imported_at)
                VALUES({','.join([marker] * 12)})""",
            (digest, source["source_name"], source["source_url"], source["publisher"],
             source["boundary_vintage"], source["reviewed_at"], source["license"],
             source["license_url"], source["caveat"],
             json.dumps(counts, sort_keys=True), source_bytes,
             datetime.now().astimezone().isoformat(timespec="seconds")),
        )
        values = [
            (digest, level, feature["id"], encode_feature(feature))
            for level, features in layers.items()
            for feature in features
        ]
        con.cursor().executemany(
            f"""INSERT INTO statgate_administrative_boundaries
                (source_sha256,admin_level,feature_id,feature_gzip)
                VALUES({','.join([marker] * 4)})""",
            values,
        )
    return {"source_sha256": digest, "layer_counts": counts, "already_imported": False}


def database_administrative_boundaries(report_rows=None, admin_levels=None):
    """Load private boundary features, optionally limited to report district names."""
    with db() as con:
        source = con.execute(
            "SELECT source_sha256,source_name,source_url,publisher,boundary_vintage,reviewed_at,"
            "license,license_url,caveat,layer_counts_json "
            "FROM statgate_boundary_sources ORDER BY imported_at DESC LIMIT 1"
        ).fetchone()
        if not source:
            return {}, {}
        marker = "%s" if DATABASE_URL else "?"
        query = (
            "SELECT admin_level,feature_gzip FROM statgate_administrative_boundaries "
            f"WHERE source_sha256={marker}"
        )
        parameters = [source["source_sha256"]]
        if admin_levels:
            levels = tuple(sorted({int(level) for level in admin_levels}))
            query += " AND admin_level IN (" + ",".join([marker] * len(levels)) + ")"
            parameters.extend(levels)
        query += " ORDER BY admin_level,feature_id"
        rows = con.execute(query, parameters).fetchall()
    layers = {}
    for row in rows:
        level = int(row["admin_level"])
        layers.setdefault(level, []).append(decode_feature(row["feature_gzip"]))
    if report_rows is not None:
        layers = scope_boundary_layers(layers, report_rows)
    metadata = dict(source)
    metadata["layer_counts"] = json.loads(metadata.pop("layer_counts_json"))
    return layers, metadata


def _submission_map_bundles(user):
    allowed_report_ids = visible_report_ids(user)
    return [
        bundle for bundle in debrief_bundles(include_overlaps=True)
        if bundle["report"]["id"] in allowed_report_ids
    ]


def _submission_map_catalog(user, report_rows=()):
    master_rows = [
        {
            "facility": str(row.get("facility_name") or ""),
            "region": str(row.get("region") or ""),
            "district": str(row.get("district") or ""),
        }
        for row in database_master_facilities()
        if row.get("region") and row.get("district")
    ]
    return scope_rows(master_rows + list(report_rows), user)


def submission_choropleth_options(user):
    bundles = _submission_map_bundles(user)
    catalog = _submission_map_catalog(
        user,
        [row for bundle in bundles for row in bundle["rows"]],
    )
    regions = sorted({
        str(row.get("region") or "").strip()
        for row in catalog if row.get("region")
    }, key=str.casefold)
    windows = []
    for bundle in reversed(bundles):
        report = bundle["report"]
        rows = scope_rows(bundle["rows"], user)
        windows.append({
            "window_end": str(report.get("window_end") or ""),
            "window": str(report.get("window") or ""),
            "name": str(report.get("name") or ""),
            "facilities": len(rows),
        })
    return {
        "windows": windows,
        "regions": regions,
        "default_window_end": windows[0]["window_end"] if windows else "",
    }


def submission_choropleth_payload(
    user, window_end="", level="district", metric="active_share", region_filter="",
    district_filter="", target=None,
):
    bundles = _submission_map_bundles(user)
    if not bundles:
        raise ValueError("No reporting windows are available yet.")
    if window_end:
        selected = next(
            (bundle for bundle in bundles
             if str(bundle["report"].get("window_end") or "") == window_end),
            None,
        )
        if selected is None:
            raise ValueError("That reporting window is unavailable.")
    else:
        selected = bundles[-1]

    report = selected["report"]
    rows = [dict(row) for row in scope_rows(selected["rows"], user)]
    catalog = _submission_map_catalog(user, rows)
    available_regions = {
        str(row.get("region") or "").strip().casefold()
        for row in catalog if row.get("region")
    }
    region_filter = str(region_filter or "").strip()
    district_filter = str(district_filter or "").strip()
    if region_filter and region_filter.casefold() not in available_regions:
        raise ValueError("That region is not available in the selected report window.")
    if district_filter and (
        level != "district"
        or not any(
            str(row.get("district") or "").strip().casefold() == district_filter.casefold()
            and (
                not region_filter
                or str(row.get("region") or "").strip().casefold() == region_filter.casefold()
            )
            for row in catalog
        )
    ):
        raise ValueError("That district is not available in the selected report window.")

    eligible_bundles = [
        bundle for bundle in bundles
        if bundle["report"].get("comparison_eligible")
        and str(bundle["report"].get("window_end") or "")
        < str(report.get("window_end") or "")
    ]
    comparison_bundle = (
        eligible_bundles[-1]
        if report.get("comparison_eligible") and eligible_bundles
        else None
    )
    previous_rows = (
        scope_rows(comparison_bundle["rows"], user)
        if comparison_bundle else []
    )
    previous_by_key = {
        identity_key(row.get("facility"), row.get("region"), row.get("district")): row
        for row in previous_rows
        if bool(row.get("history_matchable", 1))
    }
    for row in rows:
        previous = (
            previous_by_key.get(identity_key(
                row.get("facility"), row.get("region"), row.get("district")
            ))
            if bool(row.get("history_matchable", 1)) else None
        )
        row["previous_status"] = previous.get("status") if previous else None
        current_rate = rate_as_fraction(row.get("rate"))
        previous_rate = rate_as_fraction(previous.get("rate")) if previous else None
        row["rate_change_points"] = (
            (current_rate - previous_rate) * 100
            if current_rate is not None and previous_rate is not None else None
        )

    selected_rows = [
        row for row in rows
        if not region_filter
        or str(row.get("region") or "").strip().casefold() == region_filter.casefold()
        if not district_filter
        or str(row.get("district") or "").strip().casefold() == district_filter.casefold()
    ]
    master_rows = database_master_facilities()
    facility_points, _, facility_counts = match_eregister_facilities(
        selected_rows, master_rows
    )
    boundary_layers, boundary_metadata = database_administrative_boundaries(admin_levels=[2])
    return build_choropleth_payload(
        report_rows=rows,
        area_catalog_rows=catalog,
        district_features=boundary_layers.get(2, []),
        level=level,
        metric=metric,
        report_window=str(report.get("window") or ""),
        window_end=str(report.get("window_end") or ""),
        region_filter=region_filter,
        district_filter=district_filter,
        target=float(
            get_targets().get("daily_recording_rate_target", MAP_TARGET)
            if target is None else target
        ),
        comparison_available=comparison_bundle is not None,
        facility_counts=facility_counts,
        facility_points=facility_points,
        boundary_metadata=boundary_metadata,
    )


def submission_debrief_choropleth_png(user, report, level, region, district, target):
    payload = submission_choropleth_payload(
        user,
        window_end=str(report.get("window_end") or ""),
        level=level,
        metric="active_share",
        region_filter=region,
        district_filter=district if level == "district" else "",
        target=target,
    )
    return choropleth_png(payload, width=3000, height=1426)


def submission_choropleth_drilldown(user, window_end, region, district=""):
    region = str(region or "").strip()
    district = str(district or "").strip()
    if not window_end or not region:
        raise ValueError("Choose a reporting window and map area.")
    bundle = next(
        (item for item in _submission_map_bundles(user)
         if str(item["report"].get("window_end") or "") == window_end),
        None,
    )
    if bundle is None:
        raise ValueError("That reporting window is unavailable.")
    rows = scope_rows(bundle["rows"], user)
    catalog = _submission_map_catalog(user, rows)
    if not any(str(row.get("region") or "").strip().casefold() == region.casefold()
               and (not district or str(row.get("district") or "").strip().casefold() == district.casefold())
               for row in catalog):
        raise ValueError("No report data is available for that region or district.")
    scoped = [
        row for row in rows
        if str(row.get("region") or "").strip().casefold() == region.casefold()
        and (
            not district
            or str(row.get("district") or "").strip().casefold() == district.casefold()
        )
    ]
    def public_row(row):
        rate = rate_as_fraction(row.get("rate"))
        return {
            "facility": str(row.get("facility") or ""),
            "region": str(row.get("region") or ""),
            "district": str(row.get("district") or ""),
            "status": str(row.get("status") or "Unknown"),
            "rate": rate,
            "days_since_last": row.get("days_since_last"),
            "risk_band": str(row.get("risk_band") or ""),
            "risk_reason": str(row.get("risk_reason") or ""),
        }

    priorities = {"Dropped off": 0, "Silent": 1, "At risk": 2}
    flagged = sorted(
        (row for row in scoped if row.get("status") in priorities),
        key=lambda row: (
            priorities[row["status"]],
            str(row.get("region") or "").casefold(),
            str(row.get("district") or "").casefold(),
            str(row.get("facility") or "").casefold(),
        ),
    )
    return {
        "window": str(bundle["report"].get("window") or ""),
        "window_end": window_end,
        "region": region,
        "district": district,
        "facility_count": len(scoped),
        "facilities": [public_row(row) for row in scoped[:250]],
        "facilities_truncated": len(scoped) > 250,
        "flagged_count": len(flagged),
        "flagged": [public_row(row) for row in flagged],
    }


def _user_roles(con, user_id):
    marker = "%s" if DATABASE_URL else "?"
    return [r["name"] for r in con.execute(f"SELECT r.name FROM statgate_roles r JOIN statgate_user_roles ur ON ur.role_id=r.id WHERE ur.user_id={marker} ORDER BY r.name", (user_id,))]


def _serialize_user(con, row, include_scopes=True):
    user = dict(row)
    user.pop("password_hash", None)
    user["disabled"] = bool(user.get("disabled"))
    user["external_auth_only"] = bool(user.get("external_auth_only"))
    user["roles"] = _user_roles(con, user["id"])
    marker = "%s" if DATABASE_URL else "?"
    user["groups"] = [r["id"] for r in con.execute(f"SELECT g.id FROM statgate_user_groups g JOIN statgate_user_group_members gm ON gm.group_id=g.id WHERE gm.user_id={marker}", (user["id"],))]
    user["group_names"] = [r["name"] for r in con.execute(f"SELECT g.name FROM statgate_user_groups g JOIN statgate_user_group_members gm ON gm.group_id=g.id WHERE gm.user_id={marker}", (user["id"],))]
    if include_scopes:
        user["scopes"] = {scope: [r["unit_id"] for r in con.execute(f"SELECT unit_id FROM statgate_user_org_unit_scopes WHERE user_id={marker} AND scope_type={marker}", (user["id"], scope))] for scope in ("capture", "output", "search")}
        user["dimension_restrictions"] = [r["dimension"] for r in con.execute(f"SELECT dimension FROM statgate_user_dimension_restrictions WHERE user_id={marker}", (user["id"],))]
    return user


def user_for_token(token):
    if not token:
        return None
    digest = hashlib.sha256(token.encode()).hexdigest()
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        row = con.execute(f"SELECT u.* FROM statgate_sessions s JOIN statgate_users u ON u.id=s.user_id WHERE s.token_hash={marker} AND s.expires_at>{marker} AND u.disabled=0", (digest, datetime.now().astimezone().isoformat(timespec="seconds"))).fetchone()
        if not row:
            return None
        try:
            if row["expires_at"] and datetime.fromisoformat(row["expires_at"]).date() < datetime.now().date():
                return None
        except ValueError:
            pass
        user = _serialize_user(con, row)
    if user.get("expires_at"):
        try:
            if datetime.fromisoformat(user["expires_at"]).date() < datetime.now().date():
                return None
        except ValueError:
            return None
    return user


BILLING_FX_RATE = 4315.97
BILLING_FX_DATE = "2026-12-02"
BILLING_PLANS = {
    "monthly": {"label": "Monthly", "amount_usd": 20, "amount_ugx": 86500, "days": 31},
    "yearly": {"label": "Yearly", "amount_usd": 199, "amount_ugx": 859000, "days": 365},
}


def billing_status(user):
    if not user:
        return {"required": False, "active": False}
    if "Superuser" in user.get("roles", []):
        return {"required": False, "active": True, "exempt": True}
    marker = "%s" if DATABASE_URL else "?"
    now = datetime.now().astimezone().isoformat(timespec="seconds")
    with db() as con:
        active = con.execute(f"SELECT plan_code,ends_at FROM statgate_subscriptions WHERE user_id={marker} AND status='active' AND ends_at>{marker} ORDER BY ends_at DESC LIMIT 1", (user["id"], now)).fetchone()
        pending = con.execute(f"SELECT id,plan_code,amount_ugx,payment_method,payment_reference,created_at FROM statgate_payment_requests WHERE user_id={marker} AND status='pending' ORDER BY id DESC LIMIT 1", (user["id"],)).fetchone()
        settings = {row["setting_key"]: row["setting_value"] for row in con.execute("SELECT setting_key,setting_value FROM statgate_billing_settings")}
    return {"required": False, "active": bool(active), "subscription": dict(active) if active else None,
            "pending": dict(pending) if pending else None,
            "plans": BILLING_PLANS, "fx_rate": BILLING_FX_RATE, "fx_date": BILLING_FX_DATE,
            "payment_channels": {"MTN Mobile Money": settings.get("mtn_collection_number", ""),
                                 "Airtel Money": settings.get("airtel_collection_number", "")}}


def subscription_end(start, plan_code):
    if plan_code == "yearly":
        try:
            return start.replace(year=start.year + 1)
        except ValueError:
            return start.replace(year=start.year + 1, day=28)
    month = start.month + 1
    year = start.year + (month - 1) // 12
    month = (month - 1) % 12 + 1
    return start.replace(year=year, month=month, day=min(start.day, calendar.monthrange(year, month)[1]))


def effective_scope_names(user, scope="output"):
    if "Superuser" in user.get("roles", []):
        return None
    selected = set((user.get("scopes") or {}).get(scope, []))
    if not selected:
        return set()
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        units = {row["id"]: dict(row) for row in con.execute("SELECT id,unit_type,region,district,facility,parent_id FROM statgate_org_units")}
    visible = set(selected)
    for uid, unit in units.items():
        parent = unit.get("parent_id")
        while parent:
            if parent in selected:
                visible.add(uid)
                break
            parent = units.get(parent, {}).get("parent_id")
    out = set()
    for uid in visible:
        unit = units.get(uid)
        if not unit:
            continue
        if unit["unit_type"] == "national":
            return None
        if unit["unit_type"] == "region":
            out.add((unit["region"].casefold(), "", ""))
        elif unit["unit_type"] == "district":
            out.add((unit["region"].casefold(), unit["district"].casefold(), ""))
        elif unit["unit_type"] == "facility":
            out.add((unit["region"].casefold(), unit["district"].casefold(), unit["facility"].casefold()))
    return out


def scope_rows(rows, user, scope="output"):
    return list(rows)


def scope_bundles(bundles, user):
    result = []
    for bundle in bundles:
        report = dict(bundle["report"])
        result.append({"report": report, "rows": scope_rows(bundle["rows"], user)})
    return result


def bootstrap_superuser(payload):
    username = str(payload.get("username", "")).strip().casefold()
    first = str(payload.get("first_name", "")).strip()
    last = str(payload.get("last_name", "")).strip()
    if not re.fullmatch(r"[a-z0-9_.-]{3,80}", username):
        raise ValueError("Username must be 3 to 80 letters, numbers, dots, underscores, or hyphens.")
    if not first or not last:
        raise ValueError("First and last name are required.")
    encoded = password_hash(payload.get("password"))
    now = datetime.now().astimezone().isoformat(timespec="seconds")
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        if con.execute("SELECT 1 FROM statgate_users LIMIT 1").fetchone():
            raise ValueError("Initial setup has already been completed.")
        cur = con.execute(f"INSERT INTO statgate_users(username,email,first_name,last_name,password_hash,created_at,updated_at) VALUES({','.join([marker]*7)})", (username, str(payload.get("email") or "").strip(), first, last, encoded, now, now))
        uid = cur.lastrowid if not DATABASE_URL else con.execute("SELECT id FROM statgate_users WHERE username=%s", (username,)).fetchone()["id"]
        con.execute(f"INSERT INTO statgate_user_roles(user_id,role_id) VALUES({marker},{marker})", (uid, "superuser"))
    return uid


def login_user(username, password):
    marker = "%s" if DATABASE_URL else "?"
    now = datetime.now().astimezone().isoformat(timespec="seconds")
    with db() as con:
        row = con.execute(f"SELECT * FROM statgate_users WHERE lower(username)=lower({marker})", (str(username or "").strip(),)).fetchone()
        if not row or row["disabled"] or row["external_auth_only"] or not check_password(str(password or ""), row["password_hash"]):
            raise ValueError("Username or password is incorrect.")
        if row["expires_at"]:
            try:
                if datetime.fromisoformat(row["expires_at"]).date() < datetime.now().date():
                    raise ValueError("This account has expired. Contact your administrator.")
            except ValueError as exc:
                if "expired" in str(exc):
                    raise
                raise ValueError("This account has an invalid expiry date. Contact your administrator.")
        token = secrets.token_urlsafe(40)
        con.execute(f"INSERT INTO statgate_sessions(token_hash,user_id,expires_at,created_at) VALUES({','.join([marker]*4)})", (hashlib.sha256(token.encode()).hexdigest(), row["id"], (datetime.now().astimezone()+timedelta(hours=12)).isoformat(timespec="seconds"), now))
        user = _serialize_user(con, row)
    record_audit_event("user_login", user["username"], {"user_id": user["id"]})
    return token, user


def create_or_update_user(payload, actor):
    username = str(payload.get("username", "")).strip().casefold()
    first, last = str(payload.get("first_name", "")).strip(), str(payload.get("last_name", "")).strip()
    if not re.fullmatch(r"[a-z0-9_.-]{3,80}", username):
        raise ValueError("Username must be 3 to 80 letters, numbers, dots, underscores, or hyphens.")
    if not first or not last:
        raise ValueError("First and last name are required.")
    roles = list(dict.fromkeys(payload.get("roles") or ["Partner"]))
    if not roles:
        raise ValueError("Assign at least one user role.")
    valid_roles = set(ROLE_NAMES)
    if any(role not in valid_roles for role in roles):
        raise ValueError("Choose valid user roles.")
    actor_super = "Superuser" in actor.get("roles", [])
    if not actor_super and (roles != ["Partner"] and set(roles) != {"Partner"}):
        raise PermissionError("Regional Team Leads may only create and manage Partner accounts.")
    if not actor_super and any(role in ("Superuser", "Regional Team Lead") for role in roles):
        raise PermissionError("You do not have permission to assign privileged roles.")
    scopes = payload.get("scopes") if isinstance(payload.get("scopes"), dict) else {}
    for required_scope in ("capture", "output"):
        if not isinstance(scopes.get(required_scope), list) or not scopes[required_scope]:
            raise ValueError(f"Select at least one organisation unit for {required_scope} access.")
    try:
        max_level = int(payload.get("max_org_unit_level", 3))
    except (TypeError, ValueError) as exc:
        raise ValueError("Choose a valid maximum organisation unit level.") from exc
    if max_level not in (1, 2, 3):
        raise ValueError("Maximum organisation unit level must be Region, District, or Facility.")
    groups = payload.get("groups") if isinstance(payload.get("groups"), list) else []
    requested_ids = set(scopes.get("output", []))
    if not actor_super:
        actor_scope = effective_scope_names(actor, "output")
        requested_scope = effective_scope_names({"roles": [], "scopes": {"output": list(requested_ids)}}, "output")
        if requested_scope is None and actor_scope is not None:
            raise PermissionError("Partner access must stay within your assigned region and district scope.")
        actor_scope = actor_scope or set()
        requested_scope = requested_scope or set()
        for region, district, facility in requested_scope:
            if not any(ar == region and (not ad or ad == district) and (not af or af == facility) for ar, ad, af in actor_scope):
                raise PermissionError("Partner access must stay within your assigned region and district scope.")
    existing_id = payload.get("id")
    encoded = None
    if payload.get("password"):
        if payload.get("password") != payload.get("repeat_password"):
            raise ValueError("Password and repeat password do not match.")
        encoded = password_hash(payload["password"])
    if not existing_id and not encoded:
        raise ValueError("A password is required for a new user.")
    now = datetime.now().astimezone().isoformat(timespec="seconds")
    marker = "%s" if DATABASE_URL else "?"
    expiration = str(payload.get("expires_at") or "").strip() or None
    if expiration:
        try:
            expiration = datetime.strptime(expiration[:10], "%Y-%m-%d").date().isoformat()
        except ValueError as exc:
            raise ValueError("Account expiration must be a valid date (YYYY-MM-DD).") from exc
    with db() as con:
        if existing_id:
            old = con.execute(f"SELECT * FROM statgate_users WHERE id={marker}", (existing_id,)).fetchone()
            if not old:
                raise ValueError("User account was not found.")
            old_roles = _user_roles(con, existing_id)
            if not actor_super and old_roles != ["Partner"]:
                raise PermissionError("Regional Team Leads can manage Partner accounts only.")
            if not actor_super:
                old_scope_ids = [r["unit_id"] for r in con.execute(f"SELECT unit_id FROM statgate_user_org_unit_scopes WHERE user_id={marker} AND scope_type='output'", (existing_id,))]
                actor_scope = effective_scope_names(actor, "output")
                prior_scope = effective_scope_names({"roles": [], "scopes": {"output": old_scope_ids}}, "output")
                if prior_scope is None and actor_scope is not None:
                    raise PermissionError("This Partner account is outside your assigned scope.")
                actor_scope = actor_scope or set()
                prior_scope = prior_scope or set()
                if not prior_scope or any(not any(ar == r and (not ad or ad == d) and (not af or af == f) for ar, ad, af in actor_scope) for r, d, f in prior_scope):
                    raise PermissionError("This Partner account is outside your assigned scope.")
            if not actor_super and payload.get("disabled") and existing_id == actor.get("id"):
                raise PermissionError("You cannot disable your own account.")
            if actor_super and existing_id == actor.get("id") and ("Superuser" not in roles or payload.get("disabled")):
                raise ValueError("Keep your own Superuser access active to avoid locking the system.")
            if "Superuser" in old_roles and ("Superuser" not in roles or payload.get("disabled")):
                active_superusers = con.execute("SELECT COUNT(*) AS n FROM statgate_users u JOIN statgate_user_roles ur ON ur.user_id=u.id WHERE ur.role_id='superuser' AND u.disabled=0").fetchone()["n"]
                if active_superusers <= 1:
                    raise ValueError("At least one active Superuser account must remain.")
            values = [str(payload.get("email") or "").strip(), first, last, int(bool(payload.get("disabled"))), expiration,
                      str(payload.get("language") or "en"), str(payload.get("database_language") or "en"),
                      str(payload.get("mobile") or ""), str(payload.get("whatsapp") or ""), str(payload.get("telegram") or ""),
                      str(payload.get("oidc_identifier") or ""), str(payload.get("ldap_identifier") or ""),
                      int(bool(payload.get("external_auth_only"))), now, int(payload.get("max_org_unit_level", 3))]
            sets = "email={0},first_name={0},last_name={0},disabled={0},expires_at={0},language={0},database_language={0},mobile={0},whatsapp={0},telegram={0},oidc_identifier={0},ldap_identifier={0},external_auth_only={0},updated_at={0},max_org_unit_level={0}".format(marker)
            if encoded:
                sets += f",password_hash={marker}"
                values.append(encoded)
            values.append(existing_id)
            con.execute(f"UPDATE statgate_users SET {sets} WHERE id={marker}", values)
            uid = existing_id
            con.execute(f"DELETE FROM statgate_user_roles WHERE user_id={marker}", (uid,))
            con.execute(f"DELETE FROM statgate_user_org_unit_scopes WHERE user_id={marker}", (uid,))
            con.execute(f"DELETE FROM statgate_user_group_members WHERE user_id={marker}", (uid,))
            con.execute(f"DELETE FROM statgate_user_dimension_restrictions WHERE user_id={marker}", (uid,))
        else:
            cur = con.execute(f"INSERT INTO statgate_users(username,email,first_name,last_name,password_hash,disabled,expires_at,language,database_language,mobile,whatsapp,telegram,oidc_identifier,ldap_identifier,external_auth_only,created_at,updated_at,max_org_unit_level) VALUES({','.join([marker]*18)})",
                              (username, str(payload.get("email") or "").strip(), first, last, encoded, int(bool(payload.get("disabled"))), expiration, str(payload.get("language") or "en"), str(payload.get("database_language") or "en"), str(payload.get("mobile") or ""), str(payload.get("whatsapp") or ""), str(payload.get("telegram") or ""), str(payload.get("oidc_identifier") or ""), str(payload.get("ldap_identifier") or ""), int(bool(payload.get("external_auth_only"))), now, now, int(payload.get("max_org_unit_level", 3))))
            uid = cur.lastrowid if not DATABASE_URL else con.execute(f"SELECT id FROM statgate_users WHERE username={marker}", (username,)).fetchone()["id"]
        for role in roles:
            con.execute(f"INSERT INTO statgate_user_roles(user_id,role_id) VALUES({marker},{marker})", (uid, role.casefold().replace(" ", "_")))
        for group_id in groups:
            exists = con.execute(f"SELECT 1 FROM statgate_user_groups WHERE id={marker}", (group_id,)).fetchone()
            if exists:
                con.execute(f"INSERT INTO statgate_user_group_members(user_id,group_id) VALUES({marker},{marker}) ON CONFLICT(user_id,group_id) DO NOTHING", (uid, group_id))
        for scope, unit_ids in scopes.items():
            if scope not in ("capture", "output", "search") or not isinstance(unit_ids, list):
                continue
            for unit_id in set(str(v) for v in unit_ids):
                exists = con.execute(f"SELECT 1 FROM statgate_org_units WHERE id={marker}", (unit_id,)).fetchone()
                if exists:
                    con.execute(f"INSERT INTO statgate_user_org_unit_scopes(user_id,unit_id,scope_type) VALUES({','.join([marker]*3)})", (uid, unit_id, scope))
        for dimension in set(payload.get("dimension_restrictions") or []):
            if dimension in ("Nationality", "Age", "Gender"):
                con.execute(f"INSERT INTO statgate_user_dimension_restrictions(user_id,dimension) VALUES({marker},{marker})", (uid, dimension))
        row = con.execute(f"SELECT * FROM statgate_users WHERE id={marker}", (uid,)).fetchone()
        return _serialize_user(con, row)


def admin_users(actor):
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        users = [dict(r) for r in con.execute("SELECT * FROM statgate_users ORDER BY username")]
        if "Superuser" not in actor.get("roles", []):
            actor_scope = effective_scope_names(actor, "output")
            visible_users = []
            for row in users:
                if "Partner" not in _user_roles(con, row["id"]) or row["id"] == actor.get("id"):
                    continue
                selected = [r["unit_id"] for r in con.execute(f"SELECT unit_id FROM statgate_user_org_unit_scopes WHERE user_id={marker} AND scope_type='output'", (row["id"],))]
                scope = effective_scope_names({"roles": [], "scopes": {"output": selected}}, "output")
                if scope is None and actor_scope is None:
                    visible_users.append(row)
                    continue
                if scope and (actor_scope is None or all(any(ar == r and (not ad or ad == d) and (not af or af == f) for ar, ad, af in actor_scope) for r, d, f in scope)):
                    visible_users.append(row)
            users = visible_users
        return [_serialize_user(con, row) for row in users]


def user_groups_data():
    with db() as con:
        return [dict(r) for r in con.execute("SELECT id,name,description FROM statgate_user_groups ORDER BY name")]


def visible_report_ids(user):
    with db() as con:
        return {row["id"] for row in con.execute("SELECT id FROM statgate_reports")}


def reconciliation_spec():
    spec_path = ROOT / "reports" / "eregister_reconciliation.yaml"
    return json.loads(spec_path.read_text(encoding="utf-8"))


def reconciliation_query(con, query_id, **parameters):
    query = reconciliation_spec().get("queries", {}).get(query_id)
    if not query:
        raise ValueError(f"Reconciliation query is not configured: {query_id}")
    marker = "%s" if DATABASE_URL else "?"
    values = []
    def bind(match):
        name = match.group(1)
        if name not in parameters:
            raise ValueError(f"Missing reconciliation query parameter: {name}")
        values.append(parameters[name])
        return marker
    sql = re.sub(r":([a-z_]+)", bind, query)
    return [dict(row) for row in con.execute(sql, tuple(values))]


def latest_data_for_user(user, window_end=""):
    visible = visible_report_ids(user)
    if window_end:
        bundle = next((item for item in debrief_bundles(include_overlaps=True)
            if str(item["report"].get("window_end") or "") == window_end
            and item["report"]["id"] in visible), None)
        if not bundle:
            raise ValueError("Choose an available reporting window.")
        report = dict(bundle["report"])
        rows = scope_rows(bundle["rows"], user)
        for row in rows:
            row.setdefault("risk_band", "Insufficient history")
            row.setdefault("risk_reason", "Historical data is shown from the selected reporting window.")
            row.setdefault("previous_status", None)
            row.setdefault("previous_rate", None)
            row.setdefault("status_movement", "Unknown")
            row.setdefault("rate_change_points", None)
            row.setdefault("consecutive_flagged_weeks", 0)
        return {**report, "report_id": report["id"], "rows": rows}
    data = latest_facility_data()
    if data.get("report_id") in visible:
        data["rows"] = scope_rows(data.get("rows", []), user)
        return data
    bundles = [b for b in debrief_bundles(include_overlaps=True) if b["report"]["id"] in visible]
    if not bundles:
        return {"report_id": None, "rows": []}
    latest = bundles[-1]
    rows = scope_rows(latest["rows"], user)
    for row in rows:
        row.setdefault("risk_band", "Insufficient history")
        row.setdefault("risk_reason", "Historical data is shown from the latest report available in StatGate.")
        row.setdefault("previous_status", None); row.setdefault("previous_rate", None)
        row.setdefault("status_movement", "Unknown"); row.setdefault("rate_change_points", None)
        row.setdefault("consecutive_flagged_weeks", 0)
    return {"report_id": latest["report"]["id"], "name": latest["report"]["name"],
            "window": latest["report"]["window"], "window_end": latest["report"]["window_end"], "rows": rows}


def visible_period_filter(data, user, collection_name, rate_list=False):
    allowed_ids = visible_report_ids(user)
    with db() as con:
        allowed_ends = {str(row["window_end"]) for row in con.execute("SELECT id,window_end FROM statgate_reports") if row["id"] in allowed_ids}
    original = data.get("periods", [])
    indexes = [i for i, p in enumerate(original) if str(p.get("window_end")) in allowed_ends]
    data["periods"] = [original[i] for i in indexes]
    if collection_name in data:
        for item in data[collection_name]:
            if rate_list and isinstance(item.get("rates"), list):
                item["rates"] = [item["rates"][i] for i in indexes if i < len(item["rates"])]
    return data


def ensure_report_columns(con):
    if DATABASE_URL:
        columns = {r["column_name"] for r in con.execute(
            "SELECT column_name FROM information_schema.columns WHERE table_name='statgate_reports'")}
    else:
        columns = {r["name"] for r in con.execute("PRAGMA table_info(statgate_reports)")}
    if "recording" not in columns:
        con.execute("ALTER TABLE statgate_reports ADD COLUMN recording INTEGER NOT NULL DEFAULT 0")
    if "source_sha256" not in columns:
        con.execute("ALTER TABLE statgate_reports ADD COLUMN source_sha256 TEXT")
    if "period_source" not in columns:
        con.execute("ALTER TABLE statgate_reports ADD COLUMN period_source TEXT NOT NULL DEFAULT 'Unknown'")
    if "quality_json" not in columns:
        con.execute("ALTER TABLE statgate_reports ADD COLUMN quality_json TEXT")


def ensure_facility_row_columns(con):
    if DATABASE_URL:
        columns = {r["column_name"] for r in con.execute(
            "SELECT column_name FROM information_schema.columns WHERE table_name='statgate_facility_rows'")}
    else:
        columns = {r["name"] for r in con.execute("PRAGMA table_info(statgate_facility_rows)")}
    added = False
    if "analysis_excluded" not in columns:
        con.execute("ALTER TABLE statgate_facility_rows ADD COLUMN analysis_excluded INTEGER NOT NULL DEFAULT 0")
        added = True
    if "exclusion_reason" not in columns:
        con.execute("ALTER TABLE statgate_facility_rows ADD COLUMN exclusion_reason TEXT NOT NULL DEFAULT ''")
        added = True
    return added


def ensure_followup_action_columns(con):
    if DATABASE_URL:
        columns = {r["column_name"] for r in con.execute(
            "SELECT column_name FROM information_schema.columns WHERE table_name='statgate_followup_actions'")}
    else:
        columns = {r["name"] for r in con.execute("PRAGMA table_info(statgate_followup_actions)")}
    if "barrier" not in columns:
        con.execute("ALTER TABLE statgate_followup_actions ADD COLUMN barrier TEXT NOT NULL DEFAULT ''")


def migrate_legacy_facility_rows(con):
    old_count = con.execute("SELECT COUNT(*) AS n FROM statgate_facilities").fetchone()["n"]
    new_count = con.execute("SELECT COUNT(*) AS n FROM statgate_facility_rows").fetchone()["n"]
    if not old_count or new_count:
        return False
    reports = con.execute("SELECT id FROM statgate_reports ORDER BY window_end, id").fetchall()
    columns = ("report_id", "source_row", "history_matchable", "facility", "region", "district", "ownership",
               "rate", "weekday_rate", "status", "raw_status", "last_status", "movement", "rate_change",
               "days_recorded", "longest_silence", "days_since_last", "clients")
    marker = "%s" if DATABASE_URL else "?"
    query = f"INSERT INTO statgate_facility_rows ({','.join(columns)}) VALUES ({','.join([marker] * len(columns))})"
    for report in reports:
        legacy = con.execute(f"SELECT * FROM statgate_facilities WHERE report_id={marker} ORDER BY facility, district", (report["id"],)).fetchall()
        values = []
        for index, old in enumerate(legacy, 1):
            r = dict(old)
            values.append((r["report_id"], index, 1, r["facility"], r["region"], r["district"], r.get("ownership"),
                           r.get("rate"), r.get("weekday_rate"), r.get("status") or "Unknown", r.get("status"),
                           r.get("last_status"), r.get("movement"), r.get("rate_change"), r.get("days_recorded"),
                           r.get("longest_silence"), r.get("days_since_last"), r.get("clients")))
        if values:
            con.cursor().executemany(query, values)
    return bool(old_count)


def cell_column(ref: str) -> int:
    letters = re.match(r"[A-Z]+", ref).group(0)
    n = 0
    for char in letters:
        n = n * 26 + ord(char) - 64
    return n - 1


def read_sheet(book: zipfile.ZipFile, path: str, shared: list[str]) -> list[list[object]]:
    root = ET.fromstring(book.read(path))
    result = []
    for row in root.findall(".//m:sheetData/m:row", NS):
        values: list[object] = []
        for cell in row.findall("m:c", NS):
            idx = cell_column(cell.attrib["r"])
            while len(values) <= idx:
                values.append(None)
            value = cell.find("m:v", NS)
            inline = cell.find("m:is", NS)
            raw = "".join(t.text or "" for t in inline.findall(".//m:t", NS)) if inline is not None else (value.text if value is not None else None)
            if cell.attrib.get("t") == "s" and raw is not None:
                raw = shared[int(raw)]
            if raw is not None and cell.attrib.get("t") not in ("s", "inlineStr", "str"):
                try:
                    number = float(raw)
                    raw = int(number) if number.is_integer() else number
                except (TypeError, ValueError):
                    pass
            values[idx] = raw
        result.append(values)
    return result


def parse_period(text: str, filename: str) -> tuple[str, str]:
    match = re.search(r"(20\d{2}-\d{2}-\d{2})\s+(?:to|[-\u2013\u2014])\s+(20\d{2}-\d{2}-\d{2})", text, re.I)
    if match:
        return match.group(1), match.group(2)
    # Formats used by the supplied report workbooks.
    match = re.search(r"(\d{1,2})\s+([A-Za-z]+)\s+(20\d{2})\s+to\s+(\d{1,2})\s+([A-Za-z]+)\s+(20\d{2})", text, re.I)
    if match:
        a, am, ay, b, bm, by = match.groups()
        return f"{ay}-{MONTHS[am.lower()]:02}-{int(a):02}", f"{by}-{MONTHS[bm.lower()]:02}-{int(b):02}"
    match = re.search(r"(\d{1,2})\s+([A-Za-z]+)\s+(?:to|[-\u2013\u2014])\s+(\d{1,2})\s+([A-Za-z]+)\s+(20\d{2})", text, re.I)
    if match:
        a, am, b, bm, year = match.groups()
        first_year = int(year) - (1 if MONTHS[am.lower()] > MONTHS[bm.lower()] else 0)
        return f"{first_year}-{MONTHS[am.lower()]:02}-{int(a):02}", f"{year}-{MONTHS[bm.lower()]:02}-{int(b):02}"
    fallback = re.search(r"(\d{1,2})[-_ ](\d{1,2})[-_ ](20\d{2})", filename)
    if fallback:
        d, m, y = fallback.groups()
        end = f"{y}-{int(m):02}-{int(d):02}"
        return end, end
    return "Unknown period", datetime.now().strftime("%Y-%m-%d")


def reporting_period_source(text: str, filename: str) -> str:
    if parse_period(text, "")[0] != "Unknown period":
        return "Overview sheet"
    if parse_period("", filename)[0] != "Unknown period":
        return "Filename"
    return "Not found"


def excel_date(value):
    if value in (None, ""):
        return None
    if isinstance(value, (int, float)) and 20000 <= float(value) <= 80000:
        return (datetime(1899, 12, 30) + timedelta(days=float(value))).date().isoformat()
    return str(value).strip()


def parse_xlsx(data: bytes, filename: str) -> tuple[str, str, list[dict], dict]:
    with zipfile.ZipFile(__import__("io").BytesIO(data)) as book:
        workbook = ET.fromstring(book.read("xl/workbook.xml"))
        relationships = ET.fromstring(book.read("xl/_rels/workbook.xml.rels"))
        rels = {item.attrib["Id"]: item.attrib["Target"] for item in relationships}
        shared: list[str] = []
        if "xl/sharedStrings.xml" in book.namelist():
            strings = ET.fromstring(book.read("xl/sharedStrings.xml"))
            shared = ["".join(t.text or "" for t in item.findall(".//m:t", NS)) for item in strings.findall("m:si", NS)]
        sheets = []
        for sheet in workbook.find("m:sheets", NS):
            target = rels[sheet.attrib[f"{{{NS['r']}}}id"]].lstrip("/")
            sheets.append((sheet.attrib["name"], target if target.startswith("xl/") else "xl/" + target))
        overview_text = " ".join(str(v) for name, path in sheets if "overview" in name.lower() for row in read_sheet(book, path, shared) for v in row if v is not None)
        period_source = reporting_period_source(overview_text, filename)
        if period_source == "Not found":
            raise ValueError("Could not determine the reporting period from the Overview sheet or filename.")
        start, end = parse_period(overview_text, filename)
        facility_sheet = next(((name, path) for name, path in sheets if "facilit" in name.lower() and "consistency" in name.lower()), None)
        if facility_sheet is None:
            raise ValueError("No facility consistency sheet was found in this workbook.")
        table = read_sheet(book, facility_sheet[1], shared)
        header_index = next((i for i, row in enumerate(table) if any(str(v).strip().lower() == "facility" for v in row if v is not None)), None)
        if header_index is None:
            raise ValueError("The facility sheet does not contain a Facility column.")
        headers = [str(v).strip() if v is not None else "" for v in table[header_index]]
        aliases = {
            "facility": ("Facility",), "region": ("Region",), "district": ("District",),
            "ownership": ("Ownership",), "facility_level": ("Level", "Facility level"),
            "rate": ("Daily recording rate", "Daily recording rate (%)"),
            "weekday_rate": ("Weekday recording rate",),
            "status": ("Recording status", "Recording status this window", "Status"),
            "last_status": ("Status last window",), "movement": ("Movement", "Status change from last window"),
            "rate_change": ("Rate change (pts)", "Rate change"), "days_recorded": ("Days recorded",),
            "longest_silence": ("Longest silence (days)",), "days_since_last": ("Days since last record",),
            "days_since_first": ("Days since 1st", "Days since first"),
            "days_silent_before_restart": ("Days silent before restart",),
            "clients": ("Total clients (window)", "Total clients"),
            "clients_per_recorded_day": ("Avg clients / recorded day", "Average clients / recorded day"),
            "clients_per_calendar_day": ("Avg clients / calendar day", "Average clients / calendar day"),
            "services_recorded": ("Services recorded",), "baseline_clients": ("Baseline clients",),
            "first_record": ("First record (window)", "First record"), "last_record": ("Last record",),
            "baseline_last_record": ("Baseline last record",), "facility_history": ("Facility history", "History"),
        }
        indexes = {key: next((headers.index(alias) for alias in options if alias in headers), -1) for key, options in aliases.items()}
        metadata = {
            "period_source": period_source,
            "sheet_names": [name for name, _ in sheets],
            "facility_sheet": facility_sheet[0],
            "field_presence": {key: index >= 0 for key, index in indexes.items()},
        }
        records = []
        for source_row, row in enumerate(table[header_index + 1:], start=header_index + 2):
            record = {key: (row[idx] if 0 <= idx < len(row) else None) for key, idx in indexes.items()}
            if not any(value not in (None, "") for value in row):
                continue
            record["source_row"] = source_row
            record["facility"] = str(record["facility"] or "").strip()
            record["region"] = str(record["region"] or "").strip()
            record["district"] = str(record["district"] or "").strip()
            record["raw_status"] = str(record["status"] or "").strip()
            raw_status = record["raw_status"].lower()
            if "drop" in raw_status or "stopped" in raw_status:
                record["status"] = "Dropped off"
            elif "silent" in raw_status:
                record["status"] = "Silent"
            elif any(word in raw_status for word in ("risk", "interrupted", "low")):
                record["status"] = "At risk"
            elif "new" in raw_status:
                record["status"] = "Too new to assess"
            elif any(word in raw_status for word in ("active", "consistent")):
                record["status"] = "Active"
            else:
                record["status"] = "Unknown"
            try:
                record["rate"] = float(record["rate"]) if record["rate"] not in (None, "") else None
                if record["rate"] is not None and record["rate"] > 1:
                    record["rate"] /= 100
            except (TypeError, ValueError):
                record["rate"] = None
            for key in ("weekday_rate", "rate_change", "days_recorded", "longest_silence", "days_since_last",
                        "days_since_first", "days_silent_before_restart", "clients", "clients_per_recorded_day",
                        "clients_per_calendar_day", "services_recorded", "baseline_clients"):
                try:
                    record[key] = float(record[key]) if record[key] not in (None, "") else None
                except (TypeError, ValueError):
                    record[key] = None
            for key in ("first_record", "last_record", "baseline_last_record"):
                record[key] = excel_date(record[key])
            record["facility_level"] = str(record["facility_level"]).strip() if record["facility_level"] not in (None, "") else None
            record["facility_history"] = str(record["facility_history"]).strip() if record["facility_history"] not in (None, "") else None
            records.append(record)
        if not records:
            raise ValueError("No facility data rows were found in this workbook.")
        name_locations = {}
        identity_counts = {}
        for record in records:
            name = record["facility"].casefold()
            identity = (name, record["region"].casefold(), record["district"].casefold())
            name_locations.setdefault(name, set()).add(identity[1:])
            identity_counts[identity] = identity_counts.get(identity, 0) + 1
        for record in records:
            name = record["facility"].casefold()
            identity = (name, record["region"].casefold(), record["district"].casefold())
            record["history_matchable"] = len(name_locations[name]) == 1 and identity_counts[identity] == 1
        return start, end, records, metadata


class ReportConflict(Exception):
    def __init__(self, report):
        self.report = report


FACILITY_ROW_COLUMNS = (
    "report_id", "source_row", "history_matchable", "facility", "region", "district", "ownership", "facility_level",
    "rate", "weekday_rate", "status", "raw_status", "last_status", "movement", "rate_change", "days_recorded",
    "longest_silence", "days_since_last", "days_since_first", "days_silent_before_restart", "clients",
    "clients_per_recorded_day", "clients_per_calendar_day", "services_recorded", "baseline_clients", "first_record",
    "last_record", "baseline_last_record", "facility_history", "analysis_excluded", "exclusion_reason",
)


def facility_row_db_value(record, column, fallback_row):
    if column == "source_row":
        return record.get(column) or fallback_row
    if column in ("history_matchable", "analysis_excluded"):
        default = 1 if column == "history_matchable" else 0
        return int(bool(record.get(column, default)))
    return record.get(column)


def classify_analysis_rows(records):
    seen = set()
    classified = []
    signature_fields = [key for key in FACILITY_ROW_COLUMNS if key not in (
        "report_id", "source_row", "history_matchable", "analysis_excluded", "exclusion_reason")]
    required_fields = (("facility", "facility name"), ("region", "region"), ("district", "district"),
                       ("raw_status", "recording status"))
    for record in records:
        row = dict(record)
        reasons = []
        missing = []
        for field, label in required_fields:
            value = row.get(field)
            if field == "raw_status" and value in (None, ""):
                value = row.get("status")
            if not str(value or "").strip() or (
                    field in ("region", "district") and str(value).strip().casefold() == "unknown"):
                missing.append(label)
        if missing:
            reasons.append("Missing required values: " + ", ".join(missing))
        signature = json.dumps({key: row.get(key) for key in signature_fields},
                               ensure_ascii=False, sort_keys=True, default=str)
        if signature in seen:
            reasons.append("Exact duplicate of an earlier source row")
        else:
            seen.add(signature)
        row["analysis_excluded"] = bool(reasons)
        row["exclusion_reason"] = "; ".join(reasons)
        classified.append(row)
    return classified


def classify_existing_rows(con):
    marker = "%s" if DATABASE_URL else "?"
    report_ids = [row["id"] for row in con.execute("SELECT id FROM statgate_reports ORDER BY window_end, id")]
    for report_id in report_ids:
        rows = [dict(row) for row in con.execute(
            f"SELECT * FROM statgate_facility_rows WHERE report_id={marker} ORDER BY source_row", (report_id,))]
        classified = classify_analysis_rows(rows)
        updates = [(int(row["analysis_excluded"]), row["exclusion_reason"], report_id, row["source_row"])
                   for row in classified]
        if updates:
            con.cursor().executemany(
                f"UPDATE statgate_facility_rows SET analysis_excluded={marker}, exclusion_reason={marker} "
                f"WHERE report_id={marker} AND source_row={marker}", updates)


def save_report(name: str, start: str, end: str, records: list[dict], replace=False, source_hash=None,
                quality=None, period_source="Unknown", source_content=None):
    records = classify_analysis_rows(records)
    analysis_records = [r for r in records if not r["analysis_excluded"]]
    statuses = [r["status"] for r in analysis_records]
    active = sum(status == "Active" for status in statuses)
    recording = sum(r.get("rate") is not None for r in analysis_records)
    flagged = sum(status in ("At risk", "Silent", "Dropped off") for status in statuses)
    window = f"{start} to {end}"
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        existing = con.execute(f"SELECT * FROM statgate_reports WHERE window_end={marker}", (end,)).fetchone()
        if existing and not replace:
            raise ReportConflict(dict(existing))
        replaced_report = dict(existing) if existing else None
        if replaced_report:
            con.execute(
                f"UPDATE statgate_report_sources SET report_id=NULL,is_selected=0 "
                f"WHERE report_id={marker}",
                (replaced_report["id"],),
            )
        con.execute(f"DELETE FROM statgate_reports WHERE window_end={marker}", (end,))
        query = f'INSERT INTO statgate_reports(name,"window",window_end,uploaded_at,facilities,active,recording,flagged,coverage,source_sha256,period_source,quality_json) VALUES({",".join([marker] * 12)})'
        if DATABASE_URL:
            query += " RETURNING id"
        cur = con.execute(query, (name, window, end, datetime.now().astimezone().isoformat(timespec="seconds"),
                                  len(analysis_records), active, recording, flagged,
                                  recording / len(analysis_records) if analysis_records else 0, source_hash,
                                  period_source, json.dumps(quality or {}, ensure_ascii=False)))
        report_id = cur.fetchone()["id"] if DATABASE_URL else cur.lastrowid
        if source_content is not None:
            con.execute(f"INSERT INTO statgate_report_files(report_id,name,content_type,source_bytes,source_sha256) VALUES({','.join([marker]*5)}) ON CONFLICT(report_id) DO UPDATE SET name=excluded.name,content_type=excluded.content_type,source_bytes=excluded.source_bytes,source_sha256=excluded.source_sha256",
                        (report_id, name, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", source_content, source_hash))
            con.execute(
                f"""INSERT INTO statgate_report_sources
                    (report_id,name,window_start,window_end,uploaded_at,period_source,source_sha256,
                     source_bytes,source_rows,is_selected,import_status,quality_json)
                    VALUES({','.join([marker] * 12)})
                    ON CONFLICT(name,source_sha256) DO UPDATE SET report_id=excluded.report_id,
                      window_start=excluded.window_start,window_end=excluded.window_end,
                      period_source=excluded.period_source,source_bytes=excluded.source_bytes,
                      source_rows=excluded.source_rows,is_selected=1,import_status='selected',
                      import_error='',quality_json=excluded.quality_json""",
                (report_id, name, start, end, datetime.now().astimezone().isoformat(timespec="seconds"),
                 period_source, source_hash or hashlib.sha256(source_content).hexdigest(),
                 source_content, len(records), 1, "selected", json.dumps(quality or {}, ensure_ascii=False)),
            )
            source = con.execute(
                f"SELECT id FROM statgate_report_sources WHERE name={marker} AND source_sha256={marker}",
                (name, source_hash or hashlib.sha256(source_content).hexdigest()),
            ).fetchone()
            con.execute(f"DELETE FROM statgate_report_source_rows WHERE source_id={marker}", (source["id"],))
            if records:
                con.cursor().executemany(
                    f"INSERT INTO statgate_report_source_rows(source_id,source_row,row_json) "
                    f"VALUES({marker},{marker},{marker})",
                    [(source["id"], row.get("source_row") or index, json.dumps(
                        row, ensure_ascii=False, sort_keys=True, default=str))
                     for index, row in enumerate(records, 1)],
                )
        values = []
        for fallback_row, r in enumerate(records, 1):
            values.append(tuple(report_id if column == "report_id" else facility_row_db_value(r, column, fallback_row)
                                for column in FACILITY_ROW_COLUMNS))
        con.cursor().executemany(
            f"INSERT INTO statgate_facility_rows ({','.join(FACILITY_ROW_COLUMNS)}) VALUES({','.join([marker] * len(FACILITY_ROW_COLUMNS))})",
            values)
        audit_detail = {
            "report_id": report_id, "filename": name, "window": window,
            "source_sha256": source_hash, "period_source": period_source,
            "facilities": len(analysis_records), "source_rows": len(records),
            "quality_verdict": (quality or {}).get("verdict", "Unknown"),
            "replaced_report": replaced_report.get("name") if replaced_report else None,
            "replaced_sha256": replaced_report.get("source_sha256") if replaced_report else None,
        }
        con.execute(
            f"INSERT INTO statgate_audit_log(event_type, entity, occurred_at, detail_json) VALUES({marker},{marker},{marker},{marker})",
            ("report_imported" if not replaced_report else "report_replaced", str(end),
             datetime.now().astimezone().isoformat(timespec="seconds"),
             json.dumps(audit_detail, ensure_ascii=False, sort_keys=True)))
        return report_id


def replace_report_rows(con, report_id, records):
    classified = classify_analysis_rows(records)
    included = [row for row in classified if not row["analysis_excluded"]]
    statuses = [row["status"] for row in included]
    recording = sum(row.get("rate") is not None for row in included)
    marker = "%s" if DATABASE_URL else "?"
    con.execute(f"DELETE FROM statgate_facility_rows WHERE report_id={marker}", (report_id,))
    values = []
    for fallback_row, row in enumerate(classified, 1):
        values.append(tuple(report_id if column == "report_id" else facility_row_db_value(row, column, fallback_row)
                            for column in FACILITY_ROW_COLUMNS))
    if values:
        con.cursor().executemany(
            f"INSERT INTO statgate_facility_rows ({','.join(FACILITY_ROW_COLUMNS)}) "
            f"VALUES({','.join([marker] * len(FACILITY_ROW_COLUMNS))})", values)
    con.execute(
        f"""UPDATE statgate_reports SET facilities={marker}, active={marker}, recording={marker},
            flagged={marker}, coverage={marker} WHERE id={marker}""",
        (len(included), sum(status == "Active" for status in statuses), recording,
         sum(status in ("At risk", "Silent", "Dropped off") for status in statuses),
         recording / len(included) if included else 0, report_id))


def record_fingerprint(records):
    keys = [k for k in FACILITY_ROW_COLUMNS if k not in (
        "report_id", "source_row", "history_matchable", "analysis_excluded", "exclusion_reason")]
    payload = [{k: r.get(k) for k in keys} for r in records]
    payload.sort(key=lambda x: json.dumps(x, ensure_ascii=False, sort_keys=True, default=str))
    raw = json.dumps(payload, ensure_ascii=False, sort_keys=True, default=str, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


def import_quality(records, metadata=None):
    metadata = metadata or {}
    historical_only = bool(metadata.get("historical_only"))
    classified = classify_analysis_rows(records)
    exact_duplicates = sum("Exact duplicate" in row["exclusion_reason"] for row in classified)
    quarantined_rows = sum("Missing required values" in row["exclusion_reason"] for row in classified)
    analysis_excluded = sum(row["analysis_excluded"] for row in classified)
    status_counts = {}
    for row in records:
        status_counts[row["status"]] = status_counts.get(row["status"], 0) + 1
    duplicate_counts = {}
    for row in records:
        key = (row["facility"].casefold(), row["region"].casefold(), row["district"].casefold())
        duplicate_counts[key] = duplicate_counts.get(key, 0) + 1
    fields = ("rate", "weekday_rate", "ownership", "facility_level", "days_since_last", "clients", "services_recorded")
    presence = metadata.get("field_presence", {})
    required = {"facility": "Facility", "region": "Region", "district": "District",
                "status": "Recording status", "rate": "Daily recording rate"}
    field_state = lambda field: presence.get(field) if field in presence else (None if historical_only else True)
    missing_required = [label for field, label in required.items() if field_state(field) is False]
    unverified_required = [label for field, label in required.items() if field_state(field) is None]
    optional = {"ownership": "Ownership", "facility_level": "Facility level", "services_recorded": "Services recorded"}
    missing_optional = [label for field, label in optional.items() if field_state(field) is False]
    empty_optional = [] if historical_only else [
        label for field, label in optional.items()
        if field_state(field) is True and not any(r.get(field) not in (None, "") for r in records)]
    unknown_labels = sorted({str(r.get("raw_status") or "Unknown").strip() for r in records if r.get("status") == "Unknown"})
    duplicate_rows = sum(n - 1 for n in duplicate_counts.values() if n > 1)
    checklist = [
        {"label": "Reporting period identified", "ok": None if historical_only else metadata.get("period_source") in ("Overview sheet", "Filename"),
         "unverified": historical_only,
         "detail": "Original workbook is unavailable; date source cannot be verified." if historical_only else
                   f"Found in {metadata.get('period_source', 'Unknown').lower()}." if metadata.get("period_source") else "No reporting period source was recorded."},
        {"label": "Facility consistency sheet present", "ok": None if historical_only else bool(metadata.get("facility_sheet")),
         "unverified": historical_only,
         "detail": "Original workbook is unavailable; sheet names cannot be verified." if historical_only else
                   metadata.get("facility_sheet", "No facility consistency sheet was identified.")},
        {"label": "Required fields present", "ok": None if unverified_required else not missing_required,
         "unverified": bool(unverified_required),
         "detail": "Original workbook is unavailable; column presence cannot be verified." if unverified_required else
                   "All required columns were found." if not missing_required else "Missing columns: " + ", ".join(missing_required) + "."},
        {"label": "Status labels recognized", "ok": not status_counts.get("Unknown", 0),
         "detail": "All facility statuses were recognized." if not status_counts.get("Unknown", 0) else
                   f"{status_counts['Unknown']:,} unrecognized rows: " + ", ".join(unknown_labels[:8]) + "."},
        {"label": "No repeated facility-location rows", "ok": duplicate_rows == 0,
         "detail": "No repeated facility-location rows found." if duplicate_rows == 0 else
                   f"{duplicate_rows:,} extra rows share facility-location identities; {exact_duplicates:,} exact duplicates are excluded from analysis and {sum(not r.get('history_matchable', True) for r in records):,} ambiguous rows are excluded from history matching."},
        {"label": "Duplicate and incomplete rows", "ok": analysis_excluded == 0,
         "detail": "No exact duplicate or incomplete rows found." if analysis_excluded == 0 else
                   f"{exact_duplicates:,} exact duplicate and {quarantined_rows:,} incomplete rows will be retained in the source record but excluded from analysis."},
        {"label": "Facility identities unambiguous", "ok": not any(not r.get("history_matchable", True) for r in records),
         "detail": "Facility names can be matched to history." if not any(not r.get("history_matchable", True) for r in records) else
                   f"{sum(not r.get('history_matchable', True) for r in records):,} rows have ambiguous facility identities; retained in totals but excluded from histories."},
        {"label": "Optional equity/service fields", "ok": None if historical_only else not missing_optional and not empty_optional,
         "optional": True, "unverified": historical_only,
         "detail": "Original workbook is unavailable; optional source columns cannot be verified." if historical_only else
                   "; ".join(part for part in (
             "Missing columns: " + ", ".join(missing_optional) if missing_optional else "",
             "Present but empty: " + ", ".join(empty_optional) if empty_optional else "",
             "All optional fields have values" if not missing_optional and not empty_optional else "") if part) + "."},
    ]
    review_items = [item for item in checklist if item["ok"] is False and not item.get("optional")]
    return {
        "facilities": len(records), "active": status_counts.get("Active", 0),
        "recording": sum(r.get("rate") is not None for r in records),
        "flagged": sum(status_counts.get(s, 0) for s in ("At risk", "Silent", "Dropped off")),
        "statuses": status_counts, "unknown_statuses": status_counts.get("Unknown", 0),
        "ambiguous_rows": sum(not r.get("history_matchable", True) for r in records),
        "duplicate_rows": duplicate_rows,
        "data_cleaning": {"source_rows": len(records), "analysis_rows": len(records) - analysis_excluded,
                          "exact_duplicate_rows": exact_duplicates, "quarantined_rows": quarantined_rows},
        "field_coverage": {field: sum(r.get(field) not in (None, "") for r in records) for field in fields},
        "unknown_status_labels": unknown_labels,
        "missing_optional_fields": missing_optional,
        "empty_optional_fields": empty_optional,
        "checklist": checklist,
        "verdict": "Historical data only" if historical_only else "Looks complete" if not review_items else "Import with review",
        "metadata": metadata,
    }


def get_targets():
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        rows = con.execute(f"SELECT key, value FROM statgate_targets", ()).fetchall()
    return {r["key"]: r["value"] for r in rows}


def record_audit_event(event_type, entity, detail):
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        con.execute(
            f"INSERT INTO statgate_audit_log(event_type, entity, occurred_at, detail_json) VALUES({marker},{marker},{marker},{marker})",
            (event_type, entity, datetime.now().astimezone().isoformat(timespec="seconds"),
             json.dumps(detail, ensure_ascii=False, sort_keys=True)))


def audit_history(limit=200):
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        rows = con.execute(
            f"SELECT event_type, entity, occurred_at, detail_json FROM statgate_audit_log ORDER BY id DESC LIMIT {marker}",
            (max(1, min(int(limit), 1000)),)).fetchall()
    events = []
    for row in rows:
        event = dict(row)
        event["detail"] = json.loads(event.pop("detail_json") or "{}")
        events.append(event)
    return {"events": events}


def audit_history_for_user(user):
    return audit_history()


def update_target(payload):
    if not isinstance(payload, dict):
        raise ValueError("Settings must be a JSON object.")
    try:
        value = float(payload.get("daily_recording_rate_target"))
    except (TypeError, ValueError):
        raise ValueError("Enter a target between 1% and 100%.")
    if not math.isfinite(value) or not 0.01 <= value <= 1:
        raise ValueError("Enter a target between 1% and 100%.")
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        old = con.execute(f"SELECT value FROM statgate_targets WHERE key={marker}",
                          ("daily_recording_rate_target",)).fetchone()
        previous = float(old["value"]) if old else 0.8
        con.execute(
            f"UPDATE statgate_targets SET value={marker}, updated_at={marker} WHERE key={marker}",
            (value, datetime.now().astimezone().isoformat(timespec="seconds"), "daily_recording_rate_target"))
        con.execute(
            f"INSERT INTO statgate_audit_log(event_type, entity, occurred_at, detail_json) VALUES({marker},{marker},{marker},{marker})",
            ("target_updated", "daily_recording_rate_target", datetime.now().astimezone().isoformat(timespec="seconds"),
             json.dumps({"previous": previous, "value": value}, sort_keys=True)))
    return get_targets()


def identity_key(facility, region, district):
    identity = [re.sub(r"\s+", " ", str(value or "").strip()).casefold()
                for value in (facility, region, district)]
    return hashlib.sha256(json.dumps(identity, ensure_ascii=False, separators=(",", ":")).encode("utf-8")).hexdigest()


def followup_data():
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        latest = con.execute(
            'SELECT id, "window", window_end FROM statgate_reports ORDER BY window_end DESC, id DESC LIMIT 1').fetchone()
        actions = {
            row["identity_key"]: dict(row) for row in con.execute(
                "SELECT identity_key, facility, region, district, assigned_to, due_date, barrier, note, state, updated_at "
                "FROM statgate_followup_actions")
        }
        facilities = []
        if latest:
            rows = [dict(row) for row in con.execute(
                f"""SELECT report_id, source_row, facility, region, district, status, rate, days_since_last
                    FROM statgate_facility_rows
                    WHERE report_id={marker} AND COALESCE(analysis_excluded, 0)=0""", (latest["id"],))]
            priority_statuses = {"At risk", "Silent", "Dropped off"}
            for row in rows:
                key = identity_key(row["facility"], row["region"], row["district"])
                action = actions.pop(key, None)
                is_priority = row["status"] in priority_statuses
                if not is_priority and action is None:
                    continue
                state = action["state"] if action else None
                if not is_priority:
                    outcome = ("Not priority in latest report; action impact is not inferred"
                               if state == "Resolved" else "No longer priority in latest report")
                elif state == "Resolved":
                    outcome = "Marked resolved; facility remains priority in latest report"
                else:
                    outcome = "Priority in latest report"
                facilities.append({
                    **row, **(action or {}), "identity_key": key,
                    "has_action": action is not None, "is_priority": is_priority,
                    "action_outcome": outcome,
                })
        for key, action in actions.items():
            facilities.append({
                **action, "identity_key": key, "report_id": None, "source_row": None,
                "status": "Not in latest report", "rate": None, "days_since_last": None,
                "has_action": True, "is_priority": False,
                "action_outcome": "Not present in latest report",
            })
        priority_order = {"Dropped off": 0, "Silent": 1, "At risk": 2}
        facilities.sort(key=lambda row: (
            0 if row["is_priority"] else 1,
            priority_order.get(row["status"], 3),
            row.get("district", "").casefold(),
            row.get("facility", "").casefold(),
        ))
        today = datetime.now().date().isoformat()
        active_actions = [row for row in facilities if row["has_action"]]
        summary = {
            "priority_facilities": sum(row["is_priority"] for row in facilities),
            "no_action_logged": sum(row["is_priority"] and not row["has_action"] for row in facilities),
            "unassigned": sum(row["is_priority"] and not row.get("assigned_to") for row in facilities),
            "open": sum(row.get("state") == "Open" for row in active_actions),
            "in_progress": sum(row.get("state") == "In progress" for row in active_actions),
            "overdue": sum(bool(row.get("due_date") and row["due_date"] < today
                                and row.get("state") in ("Open", "In progress")) for row in active_actions),
            "resolved": sum(row.get("state") == "Resolved" for row in active_actions),
            "resolved_still_priority": sum(row.get("state") == "Resolved" and row["is_priority"]
                                           for row in active_actions),
            "not_in_latest_report": sum(row["status"] == "Not in latest report" for row in facilities),
        }
        return {
            "report_id": latest["id"] if latest else None,
            "window": latest["window"] if latest else "",
            "window_end": latest["window_end"] if latest else None,
            "facilities": facilities,
            "summary": summary,
        }


def update_followup_action(payload):
    allowed_barriers = {
        "Connectivity/network", "Power/electricity", "Device access", "Staffing/coverage",
        "Training/skills", "Workload/workflow", "Sync/software", "Data quality", "Other",
    }
    fields = {}
    for key, limit in (("assigned_to", 150), ("note", 2000)):
        value = payload.get(key, "")
        if not isinstance(value, str) or len(value) > limit:
            raise ValueError(f"{key.replace('_', ' ').capitalize()} must be no more than {limit} characters.")
        fields[key] = value.strip()
    barrier = payload.get("barrier", "")
    if not isinstance(barrier, str) or barrier not in allowed_barriers | {""}:
        raise ValueError("Choose a valid reported barrier or leave it blank.")
    fields["barrier"] = barrier
    due_date = payload.get("due_date") or None
    if due_date is not None:
        if not isinstance(due_date, str):
            raise ValueError("Due date must use YYYY-MM-DD format.")
        try:
            datetime.strptime(due_date, "%Y-%m-%d")
        except ValueError as exc:
            raise ValueError("Due date must use YYYY-MM-DD format.") from exc
    state = payload.get("state", "Open")
    if state not in ("Open", "In progress", "Resolved", "Not applicable"):
        raise ValueError("Choose a valid follow-up state.")
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        supplied_identity = payload.get("identity_key")
        if supplied_identity is not None:
            if not isinstance(supplied_identity, str) or not re.fullmatch(r"[a-f0-9]{64}", supplied_identity):
                raise ValueError("A valid saved action identity is required.")
            row = con.execute(
                f"SELECT facility, region, district FROM statgate_followup_actions WHERE identity_key={marker}",
                (supplied_identity,)).fetchone()
            if not row:
                raise ValueError("That saved follow-up action is no longer available. Refresh the action list and try again.")
            key = supplied_identity
        else:
            try:
                report_id = int(payload["report_id"])
                source_row = int(payload["source_row"])
            except (KeyError, TypeError, ValueError) as exc:
                raise ValueError("A valid report and facility row are required.") from exc
            row = con.execute(
                f"SELECT facility, region, district FROM statgate_facility_rows "
                f"WHERE report_id={marker} AND source_row={marker} AND COALESCE(analysis_excluded, 0)=0",
                (report_id, source_row)).fetchone()
            if not row:
                raise ValueError("That facility row is no longer available. Refresh the action list and try again.")
            key = identity_key(row["facility"], row["region"], row["district"])
        facility, region, district = row["facility"], row["region"], row["district"]
        con.execute(
            f"""INSERT INTO statgate_followup_actions
               (identity_key, facility, region, district, assigned_to, due_date, barrier, note, state, updated_at)
               VALUES ({','.join([marker] * 10)})
               ON CONFLICT(identity_key) DO UPDATE SET
               facility=excluded.facility, region=excluded.region, district=excluded.district,
               assigned_to=excluded.assigned_to, due_date=excluded.due_date, barrier=excluded.barrier, note=excluded.note,
               state=excluded.state, updated_at=excluded.updated_at""",
            (key, facility, region, district,
             fields["assigned_to"], due_date, fields["barrier"], fields["note"], state,
             datetime.now().astimezone().isoformat(timespec="seconds")))
        con.execute(
            f"INSERT INTO statgate_audit_log(event_type, entity, occurred_at, detail_json) VALUES({marker},{marker},{marker},{marker})",
            ("followup_updated", facility, datetime.now().astimezone().isoformat(timespec="seconds"),
            json.dumps({"facility": facility, "region": region, "district": district, "assigned_to": fields["assigned_to"],
                         "due_date": due_date, "barrier": fields["barrier"], "state": state}, ensure_ascii=False, sort_keys=True)))
    return {"ok": True}


def overlapping_reports(start, end):
    try:
        start_date = datetime.strptime(start, "%Y-%m-%d").date()
        end_date = datetime.strptime(end, "%Y-%m-%d").date()
    except (TypeError, ValueError):
        return []
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        reports = [dict(row) for row in con.execute(
            f'SELECT id, name, "window", window_end FROM statgate_reports WHERE window_end<>{marker} ORDER BY window_end',
            (end,))]
    result = []
    for report in reports:
        found = re.findall(r"\d{4}-\d{2}-\d{2}", str(report.get("window", "")))
        if len(found) < 2:
            continue
        prior_start, prior_end = (datetime.strptime(value, "%Y-%m-%d").date() for value in found[:2])
        first, last = max(start_date, prior_start), min(end_date, prior_end)
        if first <= last:
            result.append({"name": report["name"], "window": report["window"],
                           "overlap_days": (last - first).days + 1})
    return result


def non_overlapping_report_ids(reports):
    candidates = []
    for report in reports:
        dates = re.findall(r"\d{4}-\d{2}-\d{2}", str(report.get("window", "")))
        if len(dates) < 2:
            continue
        try:
            start = datetime.strptime(dates[0], "%Y-%m-%d").date()
            end = datetime.strptime(dates[1], "%Y-%m-%d").date()
        except ValueError:
            continue
        candidates.append((end, start, report["id"]))
    candidates.sort(reverse=True)
    selected = set()
    earliest_start = None
    for end, start, report_id in candidates:
        if earliest_start is None or end < earliest_start:
            selected.add(report_id)
            earliest_start = start
    return selected


def data_cleaning_summary(rows):
    exact_duplicates = sum("Exact duplicate" in str(row.get("exclusion_reason", "")) for row in rows)
    quarantined_rows = sum("Missing required values" in str(row.get("exclusion_reason", "")) for row in rows)
    excluded = sum(bool(row.get("analysis_excluded")) for row in rows)
    return {"source_rows": len(rows), "analysis_rows": len(rows) - excluded,
            "exact_duplicate_rows": exact_duplicates, "quarantined_rows": quarantined_rows}


def existing_report_preview(window_end, records, source_hash):
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        existing = con.execute(f"SELECT * FROM statgate_reports WHERE window_end={marker}", (window_end,)).fetchone()
        if not existing:
            return None
        report = dict(existing)
        if report.get("source_sha256"):
            identical = report["source_sha256"] == source_hash
        else:
            stored = [dict(r) for r in con.execute(
                f"SELECT * FROM statgate_facility_rows WHERE report_id={marker} ORDER BY source_row", (report["id"],))]
            identical = record_fingerprint(stored) == record_fingerprint(records)
        return {"name": report["name"], "window": report["window"], "uploaded_at": report["uploaded_at"],
                "facilities": report["facilities"], "identical": identical}


def report_data():
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        reports = [dict(r) for r in con.execute("SELECT * FROM statgate_reports ORDER BY window_end, id")]
        if not reports:
            return {"reports": [], "latest": None}
        eligible_ids = non_overlapping_report_ids(reports)
        eligible_reports = [report for report in reports if report["id"] in eligible_ids]
        previous_ids = {report["id"]: eligible_reports[index - 1]["id"]
                        for index, report in enumerate(eligible_reports) if index > 0}
        aggregates = {
            report["id"]: {
                "source_rows": 0, "excluded_rows": 0, "exact_duplicates": 0, "quarantined_rows": 0,
                "rates": [], "active": 0, "recording": 0, "flagged": 0, "clients_total": 0.0,
            }
            for report in reports
        }
        for row in con.execute(
                "SELECT report_id, analysis_excluded, exclusion_reason, status, rate, clients "
                "FROM statgate_facility_rows"):
            totals = aggregates[row["report_id"]]
            totals["source_rows"] += 1
            reason = str(row["exclusion_reason"] or "")
            totals["exact_duplicates"] += "Exact duplicate" in reason
            totals["quarantined_rows"] += "Missing required values" in reason
            if row["analysis_excluded"]:
                totals["excluded_rows"] += 1
                continue
            totals["active"] += row["status"] == "Active"
            totals["flagged"] += row["status"] in ("At risk", "Silent", "Dropped off")
            if row["rate"] is not None:
                totals["rates"].append(float(row["rate"]))
            totals["clients_total"] += float(row["clients"] or 0)
        for report in reports:
            report["quality"] = json.loads(report.pop("quality_json", None) or "{}")
            if not report["quality"]:
                historical_rows = [dict(row) for row in con.execute(
                    f"SELECT * FROM statgate_facility_rows WHERE report_id={marker}", (report["id"],))]
                report["quality"] = import_quality(historical_rows, {"historical_only": True, "field_presence": {}})
            totals = aggregates[report["id"]]
            report["quality"]["data_cleaning"] = {
                "source_rows": totals["source_rows"],
                "analysis_rows": totals["source_rows"] - totals["excluded_rows"],
                "exact_duplicate_rows": totals["exact_duplicates"],
                "quarantined_rows": totals["quarantined_rows"],
            }
            rates = sorted(totals["rates"])
            middle = len(rates) // 2
            median_rate = ((rates[middle - 1] + rates[middle]) / 2 if len(rates) % 2 == 0 else rates[middle]) if rates else None
            report["source_rows"] = totals["source_rows"]
            report["facilities"] = totals["source_rows"] - totals["excluded_rows"]
            report["active"] = totals["active"]
            report["active_share"] = report["active"] / report["facilities"] if report["facilities"] else 0
            report["recording"] = len(rates)
            report["flagged"] = totals["flagged"]
            report["coverage"] = report["recording"] / report["facilities"] if report["facilities"] else 0
            report["median_rate"] = median_rate
            report["clients_total"] = totals["clients_total"]
            report["comparison_eligible"] = report["id"] in eligible_ids
            report["comparison_previous_id"] = previous_ids.get(report["id"])
            report["status_comparable"] = report["id"] in previous_ids
        latest = dict(reports[-1])
        latest["rows"] = [dict(r) for r in con.execute(
            f"SELECT facility, region, district, ownership, facility_level, rate, weekday_rate, status, "
            f"last_status, movement, rate_change, days_recorded, days_since_last, clients, "
            f"clients_per_recorded_day, services_recorded, history_matchable "
            f"FROM statgate_facility_rows WHERE report_id={marker} "
            f"AND COALESCE(analysis_excluded, 0)=0 ORDER BY facility, source_row", (latest["id"],))]
        for row in latest["rows"]:
            row["days"] = row["days_recorded"]
            row["since"] = row["days_since_last"]
        comparison_reports = [
            {key: value for key, value in report.items() if key != "quality"}
            for report in reports if report["id"] in eligible_ids
        ]
        targets = get_targets()
        weekly_periods = expected_weekly_periods(reports)
        reports_by_end = {str(report["window_end"]): report for report in reports}
        return {"reports": comparison_reports, "all_reports": reports,
                "periods": [{"window_end": period["window_end"], "label": period["label"],
                             "missing": period["missing"],
                             "coverage": reports_by_end.get(period["window_end"], {}).get("coverage")}
                            for period in weekly_periods],
                "comparison_policy": "Newest report plus older windows with no overlap",
                "latest": latest, "targets": targets}


def latest_facility_data():
    marker = "%s" if DATABASE_URL else "?"
    target = float(get_targets().get("daily_recording_rate_target", 0.8))
    with db() as con:
        reports = [dict(row) for row in con.execute(
            'SELECT id, name, "window", window_end FROM statgate_reports ORDER BY window_end, id')]
        if not reports:
            return {"report_id": None, "rows": []}
        eligible_ids = non_overlapping_report_ids(reports)
        report = reports[-1]
        rows = [dict(row) for row in con.execute(
            f"SELECT * FROM statgate_facility_rows WHERE report_id={marker} "
            f"AND COALESCE(analysis_excluded, 0)=0 ORDER BY facility, source_row", (report["id"],))]
        history_by_end = {report["window_end"]: {}}
        for row in rows:
            if bool(row.get("history_matchable", 1)):
                key = identity_key(row["facility"], row["region"], row["district"])
                history_by_end[report["window_end"]][key] = row
        recent_reports = reports[-3:]
        for historical_report in recent_reports[:-1]:
            history_rows = con.execute(
                f"SELECT facility, region, district, status, rate, history_matchable "
                f"FROM statgate_facility_rows WHERE report_id={marker} "
                "AND COALESCE(analysis_excluded, 0)=0 AND COALESCE(history_matchable, 1)=1",
                (historical_report["id"],))
            history_by_end[historical_report["window_end"]] = {
                identity_key(row["facility"], row["region"], row["district"]): dict(row)
                for row in history_rows
            }
        latest_date = datetime.strptime(report["window_end"], "%Y-%m-%d").date()
        previous_report = reports[-2] if len(reports) > 1 else None
        previous_is_weekly = False
        if previous_report:
            previous_date = datetime.strptime(previous_report["window_end"], "%Y-%m-%d").date()
            previous_is_weekly = ((latest_date - previous_date).days == 7
                                  and report["id"] in eligible_ids
                                  and previous_report["id"] in eligible_ids)
        previous_by_key = history_by_end.get(previous_report["window_end"], {}) if previous_is_weekly else {}
        severity = {"Active": 0, "At risk": 1, "Silent": 2, "Dropped off": 3}
        flagged = {"At risk", "Silent", "Dropped off"}
        for row in rows:
            row["days"] = row["days_recorded"]
            row["since"] = row["days_since_last"]
            key = identity_key(row["facility"], row["region"], row["district"])
            prior = previous_by_key.get(key) if bool(row.get("history_matchable", 1)) else None
            row["previous_status"] = prior["status"] if prior else None
            row["previous_rate"] = prior["rate"] if prior else None
            row["previous_report_end"] = previous_report["window_end"] if prior else None
            row["rate_change_points"] = (
                (float(row["rate"]) - float(prior["rate"])) * 100
                if prior and row["rate"] is not None and prior["rate"] is not None else None
            )
            row["status_movement"] = "Unknown"
            if prior and prior["status"] in severity and row["status"] in severity:
                before, after = severity[prior["status"]], severity[row["status"]]
                row["status_movement"] = "Improved" if after < before else "Worsened" if after > before else "Unchanged"
            row["consecutive_flagged_weeks"] = 0
            if (row["status"] in flagged and bool(row.get("history_matchable", 1))
                    and report["id"] in eligible_ids):
                for index in range(len(recent_reports) - 1, -1, -1):
                    if index < len(recent_reports) - 1:
                        if (recent_reports[index]["id"] not in eligible_ids
                                or recent_reports[index + 1]["id"] not in eligible_ids):
                            break
                        this_date = datetime.strptime(recent_reports[index + 1]["window_end"], "%Y-%m-%d").date()
                        previous_date = datetime.strptime(recent_reports[index]["window_end"], "%Y-%m-%d").date()
                        if (this_date - previous_date).days != 7:
                            break
                    history_row = history_by_end.get(recent_reports[index]["window_end"], {}).get(key)
                    if not history_row or history_row["status"] not in flagged:
                        break
                    row["consecutive_flagged_weeks"] += 1
            rate = float(row["rate"]) if row["rate"] is not None else None
            delta = row["rate_change_points"]
            if row["status"] in flagged:
                row["risk_band"] = "Priority now"
                row["risk_reason"] = f"Latest report status is {row['status']}."
            elif prior is None or rate is None or prior["rate"] is None:
                row["risk_band"] = "Insufficient history"
                row["risk_reason"] = "No matched weekly rate history is available."
            elif delta <= -10 and rate < target:
                row["risk_band"] = "Watch next week"
                row["risk_reason"] = f"Rate fell {abs(delta):.1f} points to {rate * 100:.1f}%, below the {target * 100:.0f}% target."
            elif rate < target:
                row["risk_band"] = "Monitor"
                row["risk_reason"] = f"Current rate is {rate * 100:.1f}%, below the {target * 100:.0f}% target."
            else:
                row["risk_band"] = "Stable"
                row["risk_reason"] = "No current priority status or sharp rate decline."
        return {"report_id": report["id"], "name": report["name"], "window": report["window"],
                "window_end": report["window_end"], "rows": rows}


FACILITY_EXPORT_COLUMNS = (
    ("Facility", "facility", "text"),
    ("Region", "region", "text"),
    ("District", "district", "text"),
    ("Ownership", "ownership", "text"),
    ("Facility level", "facility_level", "text"),
    ("Current status", "status", "text"),
    ("Prior status", "previous_status", "text"),
    ("Status movement", "status_movement", "text"),
    ("Early-warning signal", "risk_band", "text"),
    ("Signal evidence", "risk_reason", "text"),
    ("Daily rate", "rate", "percent"),
    ("Weekday rate", "weekday_rate", "percent"),
    ("Prior daily rate", "previous_rate", "percent"),
    ("Rate change (percentage points)", "rate_change_points", "decimal"),
    ("Priority streak (weeks)", "consecutive_flagged_weeks", "integer"),
    ("Days recorded", "days_recorded", "decimal"),
    ("Days since last record", "days_since_last", "decimal"),
    ("Clients this window", "clients", "decimal"),
    ("Clients per recorded day", "clients_per_recorded_day", "decimal"),
    ("Services recorded", "services_recorded", "decimal"),
    ("First record", "first_record", "text"),
    ("Last record", "last_record", "text"),
)


def _xlsx_column_name(number):
    result = ""
    while number:
        number, remainder = divmod(number - 1, 26)
        result = chr(65 + remainder) + result
    return result


def _xlsx_cell(reference, value, style=0):
    style_attribute = f' s="{style}"' if style else ""
    if isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(float(value)):
        return f'<c r="{reference}"{style_attribute}><v>{value}</v></c>'
    text = "" if value is None else str(value)
    text = "".join(char for char in text if char in "\t\n\r" or (ord(char) >= 32 and not 0xD800 <= ord(char) <= 0xDFFF))
    return f'<c r="{reference}" t="inlineStr"{style_attribute}><is><t xml:space="preserve">{xml_escape(text)}</t></is></c>'


def build_facility_line_list_xlsx(rows):
    columns = len(FACILITY_EXPORT_COLUMNS)
    last_column = _xlsx_column_name(columns)
    sheet_rows = []
    header = "".join(_xlsx_cell(f"{_xlsx_column_name(i)}1", title, 1)
                     for i, (title, _, _) in enumerate(FACILITY_EXPORT_COLUMNS, 1))
    sheet_rows.append(f'<row r="1">{header}</row>')
    number_styles = {"percent": 2, "decimal": 3, "integer": 4}
    for row_number, row in enumerate(rows, 2):
        cells = []
        for column_number, (_, key, kind) in enumerate(FACILITY_EXPORT_COLUMNS, 1):
            style = number_styles.get(kind, 0)
            cells.append(_xlsx_cell(f"{_xlsx_column_name(column_number)}{row_number}", row.get(key), style))
        sheet_rows.append(f'<row r="{row_number}">{"".join(cells)}</row>')
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '</Types>')
    root_relationships = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>')
    workbook = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="Facility line list" sheetId="1" r:id="rId1"/></sheets></workbook>')
    workbook_relationships = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>')
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<numFmts count="3"><numFmt numFmtId="164" formatCode="0.0%"/>'
        '<numFmt numFmtId="165" formatCode="0.0"/>'
        '<numFmt numFmtId="166" formatCode="#,##0"/></numFmts>'
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="3"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF276696"/>'
        '<bgColor indexed="64"/></patternFill></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
    worksheet = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" '
        'activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
        '<sheetFormatPr defaultRowHeight="15"/><sheetData>'
        + "".join(sheet_rows) +
        f'</sheetData><autoFilter ref="A1:{last_column}{len(rows) + 1}"/></worksheet>')
    output = BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as workbook_zip:
        workbook_zip.writestr("[Content_Types].xml", content_types)
        workbook_zip.writestr("_rels/.rels", root_relationships)
        workbook_zip.writestr("xl/workbook.xml", workbook)
        workbook_zip.writestr("xl/_rels/workbook.xml.rels", workbook_relationships)
        workbook_zip.writestr("xl/styles.xml", styles)
        workbook_zip.writestr("xl/worksheets/sheet1.xml", worksheet)
    return output.getvalue()


def quality_history_data():
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        reports = [dict(row) for row in con.execute(
            "SELECT * FROM statgate_reports ORDER BY window_end, id")]
        eligible_ids = non_overlapping_report_ids(reports)
        for report in reports:
            quality = json.loads(report.pop("quality_json", None) or "{}")
            source_rows = [dict(row) for row in con.execute(
                f"SELECT analysis_excluded, exclusion_reason FROM statgate_facility_rows WHERE report_id={marker}",
                (report["id"],))]
            if not quality:
                historical_rows = [dict(row) for row in con.execute(
                    f"SELECT * FROM statgate_facility_rows WHERE report_id={marker}", (report["id"],))]
                quality = import_quality(historical_rows, {"historical_only": True, "field_presence": {}})
            quality["data_cleaning"] = data_cleaning_summary(source_rows)
            report["quality"] = quality
            report["comparison_eligible"] = report["id"] in eligible_ids
        return {"all_reports": reports}


def debrief_bundles(include_overlaps=False):
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        reports = [dict(r) for r in con.execute("SELECT * FROM statgate_reports ORDER BY window_end, id")]
        eligible_ids = non_overlapping_report_ids(reports)
        bundles = []
        for report in reports:
            if not include_overlaps and report["id"] not in eligible_ids:
                continue
            report["quality"] = json.loads(report.pop("quality_json", None) or "{}")
            source_rows = [dict(r) for r in con.execute(
                f"SELECT * FROM statgate_facility_rows WHERE report_id={marker} ORDER BY facility, source_row",
                (report["id"],))]
            if not report["quality"]:
                report["quality"] = import_quality(source_rows, {"historical_only": True, "field_presence": {}})
            report["quality"]["data_cleaning"] = data_cleaning_summary(source_rows)
            report["comparison_eligible"] = report["id"] in eligible_ids
            report["comparison_policy"] = (
                "All uploaded reporting windows, displayed as reported" if include_overlaps
                else "Newest report plus older windows with no overlap")
            rows = [row for row in source_rows if not bool(row.get("analysis_excluded"))]
            for row in rows:
                row["days"] = row.get("days_recorded")
                row["since"] = row.get("days_since_last")
            bundles.append({"report": report, "rows": rows})
        return bundles


def scoped_debrief_data(region, district=""):
    comparison_bundles = debrief_bundles()
    all_bundles = debrief_bundles(include_overlaps=True)
    national_rows = all_bundles[-1]["rows"] if all_bundles else []

    def scope(bundles):
        result = []
        for bundle in bundles:
            rows = [row for row in bundle["rows"] if str(row.get("region", "")) == region]
            if district:
                rows = [row for row in rows if str(row.get("district", "")) == district]
            result.append({"report": bundle["report"], "rows": rows})
        return result

    return scope(comparison_bundles), scope(all_bundles), national_rows


def select_debrief_window(comparison_bundles, all_bundles, window_end):
    if not window_end:
        return comparison_bundles, all_bundles, all_bundles[-1]["rows"] if all_bundles else []
    selected = next((bundle for bundle in all_bundles
        if str(bundle["report"].get("window_end") or "") == window_end), None)
    if selected is None:
        raise ValueError("Choose an available reporting window.")
    earlier = [bundle for bundle in comparison_bundles
        if str(bundle["report"].get("window_end") or "") < window_end]
    comparison = earlier + [selected]
    heatmap = [bundle for bundle in all_bundles
        if str(bundle["report"].get("window_end") or "") <= window_end]
    return comparison, heatmap, selected["rows"]


def expected_weekly_periods(reports):
    if not reports:
        return []
    if len(reports) < 2:
        report = dict(reports[0], missing=False)
        report["label"] = datetime.strptime(report["window_end"], "%Y-%m-%d").strftime("%d %b")
        return [report]
    by_end = {str(r["window_end"]): dict(r, missing=False) for r in reports}
    try:
        cursor = datetime.strptime(str(reports[1]["window_end"]), "%Y-%m-%d")
        last = datetime.strptime(str(reports[-1]["window_end"]), "%Y-%m-%d")
    except (KeyError, ValueError):
        return [dict(r, missing=False) for r in reports]
    periods = {}
    while cursor <= last:
        key = cursor.strftime("%Y-%m-%d")
        periods[key] = by_end.get(key, {"window_end": key, "name": "Not uploaded", "window": "Not uploaded",
                                       "missing": True})
        cursor += timedelta(days=7)
    for report in reports:
        key = str(report["window_end"])
        periods[key] = by_end[key]
    for period in periods.values():
        period["label"] = datetime.strptime(period["window_end"], "%Y-%m-%d").strftime("%d %b")
    return [periods[key] for key in sorted(periods)]


def performance_trend_data(region="", district=""):
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        reports = [dict(r) for r in con.execute("SELECT * FROM statgate_reports ORDER BY window_end, id")]
        if not reports:
            return {"scope": {"region": region or "Uganda", "district": district or ""}, "periods": []}
        eligible_ids = non_overlapping_report_ids(reports)
        eligible_reports = [report for report in reports if report["id"] in eligible_ids]
        baseline_id = eligible_reports[0]["id"]
        previous_ids = {report["id"] for report in eligible_reports[1:]}
        reports_by_end = {str(report["window_end"]): report for report in reports}
        report_metrics = {}
        matched_by_end = {}
        status_severity = {"Active": 0, "At risk": 1, "Silent": 2, "Dropped off": 3}
        priority_statuses = {"At risk", "Silent", "Dropped off"}
        for report in reports:
            clauses = [f"report_id={marker}"]
            params = [report["id"]]
            if region:
                clauses.append(f"region={marker}"); params.append(region)
            if district:
                clauses.append(f"district={marker}"); params.append(district)
            rows = [dict(r) for r in con.execute(
                f"SELECT facility, region, district, status, rate, history_matchable "
                f"FROM statgate_facility_rows WHERE {' AND '.join(clauses)} "
                "AND COALESCE(analysis_excluded, 0)=0", params)]
            rates = sorted(float(r["rate"]) for r in rows if r["rate"] is not None)
            n = len(rows); middle = len(rates) // 2
            med = ((rates[middle - 1] + rates[middle]) / 2 if len(rates) % 2 == 0 else rates[middle]) if rates else None
            active = sum(r["status"] == "Active" for r in rows)
            flagged = sum(r["status"] in ("At risk", "Silent", "Dropped off") for r in rows)
            end = str(report["window_end"])
            matched_by_end[end] = {
                identity_key(row["facility"], row["region"], row["district"]): row
                for row in rows if bool(row["history_matchable"])
            }
            previous_end = (datetime.strptime(end, "%Y-%m-%d").date() - timedelta(days=7)).isoformat()
            previous_report = reports_by_end.get(previous_end)
            movement = None
            repeat_priority = None
            matched_facilities = 0
            if previous_report and report["id"] in eligible_ids and previous_report["id"] in eligible_ids:
                previous_rows = matched_by_end.get(previous_end, {})
                current_rows = matched_by_end[end]
                common = current_rows.keys() & previous_rows.keys()
                movement = {"improved": 0, "unchanged": 0, "worsened": 0}
                for key in common:
                    old_status = previous_rows[key]["status"]
                    new_status = current_rows[key]["status"]
                    if old_status not in status_severity or new_status not in status_severity:
                        continue
                    old_severity = status_severity[old_status]
                    new_severity = status_severity[new_status]
                    category = "improved" if new_severity < old_severity else "worsened" if new_severity > old_severity else "unchanged"
                    movement[category] += 1
                matched_facilities = sum(
                    previous_rows[key]["status"] in status_severity
                    and current_rows[key]["status"] in status_severity for key in common)
                repeat_priority = sum(
                    previous_rows[key]["status"] in priority_statuses
                    and current_rows[key]["status"] in priority_statuses for key in common)
            report_metrics[str(report["window_end"])] = {
                "window_end": report["window_end"],
                "label": datetime.strptime(report["window_end"], "%Y-%m-%d").strftime("%d %b"),
                "window": report["window"], "missing": False, "no_data": n == 0,
                "facilities": n, "active": active, "active_share": active / n if n else None,
                "median_rate": med, "recording": len(rates), "coverage": len(rates) / n if n else None,
                "flagged": flagged, "flag_share": flagged / n if n else None,
                "repeat_priority": repeat_priority,
                "status_movement": movement,
                "matched_facilities": matched_facilities,
                "comparison_eligible": report["id"] in eligible_ids,
                "status_comparable": report["id"] in previous_ids,
                "baseline": report["id"] == baseline_id,
            }
        periods = []
        for expected in expected_weekly_periods(reports):
            report = reports_by_end.get(str(expected["window_end"]))
            if report is None:
                period = {"window_end": expected["window_end"], "label": expected["label"],
                          "window": "Not uploaded", "missing": True, "no_data": True,
                          "facilities": 0, "active": 0, "active_share": None,
                          "median_rate": None, "recording": 0, "coverage": None,
                          "flagged": 0, "flag_share": None,
                          "repeat_priority": None, "status_movement": None, "matched_facilities": 0,
                          "comparison_eligible": False, "status_comparable": False, "baseline": False}
                periods.append(period)
                continue
            periods.append(report_metrics[str(report["window_end"])])
        comparable = [period for period in periods
                      if period["comparison_eligible"] and period["status_comparable"]
                      and not period["missing"] and not period["no_data"]]
        narrative = {"available": False, "text": "Upload at least two comparable reporting windows to see what changed."}
        if len(comparable) >= 2:
            previous, latest = comparable[-2:]
            previous_active = previous["active"] / previous["facilities"] if previous["facilities"] else 0
            latest_active = latest["active"] / latest["facilities"] if latest["facilities"] else 0
            active_delta = (latest_active - previous_active) * 100
            previous_rate = previous["median_rate"]
            latest_rate = latest["median_rate"]
            rate_delta = None if previous_rate is None or latest_rate is None else (latest_rate - previous_rate) * 100
            flagged_delta = latest["flagged"] - previous["flagged"]

            def change_phrase(delta, label, unit="percentage points"):
                if delta is None:
                    return f"{label} could not be compared because a report has no rate values"
                if abs(delta) < 0.05:
                    return f"{label} was broadly unchanged"
                direction = "increased" if delta > 0 else "decreased"
                return f"{label} {direction} by {abs(delta):.1f} {unit}"

            active_text = change_phrase(active_delta, "Active share")
            rate_text = change_phrase(rate_delta, "Median daily rate")
            if flagged_delta > 0:
                flagged_text = f"priority facilities increased by {flagged_delta:,}"
            elif flagged_delta < 0:
                flagged_text = f"priority facilities decreased by {abs(flagged_delta):,}"
            else:
                flagged_text = "priority facility count was unchanged"
            narrative = {
                "available": True,
                "previous": previous["label"],
                "current": latest["label"],
                "active_delta_points": round(active_delta, 1),
                "rate_delta_points": round(rate_delta, 1) if rate_delta is not None else None,
                "flagged_delta": flagged_delta,
                "text": f"From {previous['label']} to {latest['label']}, {active_text}; {rate_text}; and {flagged_text} ({latest['flagged']:,} now). These are report-level totals; the facility count may change between reports.",
            }
        return {"scope": {"region": region or "Uganda", "district": district or ""},
                "periods": periods, "narrative": narrative,
                "excluded_overlapping_reports": len(reports) - len(eligible_reports)}

def facility_heatmap_data(region, district):
    marker = "%s" if DATABASE_URL else "?"
    with db() as con:
        reports = [dict(r) for r in con.execute("SELECT * FROM statgate_reports ORDER BY window_end, id")]
        if not reports:
            return {"periods": [], "facilities": [], "excluded_ambiguous": 0}
        eligible_ids = non_overlapping_report_ids(reports)
        weekly_periods = expected_weekly_periods(reports)
        facilities = {}
        excluded = 0
        for report in reports:
            source_rows = [dict(r) for r in con.execute(
                f"SELECT * FROM statgate_facility_rows WHERE report_id={marker} AND region={marker} AND district={marker} "
                "ORDER BY facility, source_row", (report["id"], region, district))]
            rows = [row for row in source_rows if not bool(row.get("analysis_excluded"))]
            excluded = max(excluded, sum(not bool(r.get("history_matchable", 1)) for r in rows))
            for row in rows:
                if not bool(row.get("history_matchable", 1)):
                    continue
                key = (row["facility"].strip().casefold(), row["region"].strip().casefold(), row["district"].strip().casefold())
                item = facilities.setdefault(key, {"facility": row["facility"], "region": row["region"],
                                                    "district": row["district"], "rates": {}, "status": "Unknown",
                                                    "rate_change": None, "days_since_last": None})
                item["rates"][str(report["window_end"])] = row.get("rate")
                if report["window_end"] == reports[-1]["window_end"]:
                    item["status"] = row["status"]
                    item["rate_change"] = row.get("rate_change")
                    item["days_since_last"] = row.get("days_since_last")
        return {"periods": [{"window_end": period["window_end"], "label": period["label"],
                              "missing": period["missing"]}
                             for period in weekly_periods],
                "facilities": [{**item, "rates": [item["rates"].get(period["window_end"])
                                                    for period in weekly_periods]}
                               for item in sorted(facilities.values(), key=lambda x: x["facility"].casefold())],
                "excluded_ambiguous": excluded,
                "excluded_overlapping_reports": len(reports) - len(eligible_ids)}


def seed_database():
    with db() as con:
        if con.execute("SELECT COUNT(*) AS n FROM statgate_reports").fetchone()["n"]:
            existing_reports = [dict(row) for row in con.execute(
                "SELECT id, name, window_end, source_sha256, period_source, quality_json FROM statgate_reports")]
            by_end = {str(report["window_end"]): report for report in existing_reports}
            catalog = {}
            source_quality = {}
            for file in sorted(REPORT_DIR.glob("*.xlsx")):
                try:
                    source = file.read_bytes()
                    start, end, rows, metadata = parse_xlsx(source, file.name)
                    catalog.setdefault(end, []).append(file.name)
                    source_quality[(end, file.name)] = (hashlib.sha256(source).hexdigest(),
                                                         import_quality(rows, metadata), start, rows)
                except (ValueError, KeyError, zipfile.BadZipFile, ET.ParseError) as exc:
                    print(f"Skipped source catalog entry {file.name}: {exc}")
            marker = "%s" if DATABASE_URL else "?"
            for end, names in catalog.items():
                report = by_end.get(end)
                if not report:
                    continue
                stored_source = source_quality.get((end, report["name"]))
                if stored_source and stored_source[0] == report.get("source_sha256"):
                    quality = stored_source[1]
                    period_source = quality.get("metadata", {}).get("period_source", report.get("period_source", "Unknown"))
                    stored_rows = [dict(row) for row in con.execute(
                        f"SELECT * FROM statgate_facility_rows WHERE report_id={marker} ORDER BY source_row",
                        (report["id"],))]
                    if record_fingerprint(stored_rows) != record_fingerprint(stored_source[3]):
                        replace_report_rows(con, report["id"], stored_source[3])
                else:
                    quality = json.loads(report.get("quality_json") or "{}")
                    period_source = report.get("period_source", "Unknown")
                metadata = quality.setdefault("metadata", {})
                if len(names) > 1:
                    metadata["duplicate_sources"] = names
                if (quality == json.loads(report.get("quality_json") or "{}") and
                        period_source == report.get("period_source")):
                    continue
                con.execute(
                    f"UPDATE statgate_reports SET quality_json={marker}, period_source={marker} WHERE id={marker}",
                    (json.dumps(quality, ensure_ascii=False), period_source, report["id"]))
            return
    newest_by_window = {}
    version_counts = {}
    source_names_by_window = {}
    for file in sorted(REPORT_DIR.glob("*.xlsx")):
        try:
            start, end, rows, metadata = parse_xlsx(file.read_bytes(), file.name)
            version = (file.stat().st_mtime, file.stat().st_size, file.name)
            version_counts[end] = version_counts.get(end, 0) + 1
            source_names_by_window.setdefault(end, []).append(file.name)
            if end not in newest_by_window or version > newest_by_window[end][0]:
                newest_by_window[end] = (version, file.name, start, rows, file.read_bytes(), metadata)
        except Exception as exc:
            print(f"Skipped {file.name}: {exc}")
    for end in sorted(newest_by_window):
        _, name, start, rows, source, metadata = newest_by_window[end]
        if version_counts[end] > 1:
            metadata["duplicate_sources"] = source_names_by_window[end]
        quality = import_quality(rows, metadata)
        save_report(name, start, end, rows, source_hash=hashlib.sha256(source).hexdigest(),
                    quality=quality, period_source=metadata["period_source"], source_content=source)
        print(f"Imported {name}: {len(rows):,} facilities")
        if version_counts[end] > 1:
            print(f"Review: {version_counts[end]} source files share reporting end {end}; selected {name} by modified time, then file size/name.")


class Handler(BaseHTTPRequestHandler):
    def auth_user(self):
        from http.cookies import SimpleCookie
        cookie = SimpleCookie()
        try:
            cookie.load(self.headers.get("Cookie", ""))
        except Exception:
            return None
        return user_for_token(cookie["statgate_session"].value if "statgate_session" in cookie else "")

    def read_json(self, limit=256 * 1024):
        size = int(self.headers.get("Content-Length", "0"))
        if size < 1 or size > limit:
            raise ValueError("Request is empty or too large.")
        value = json.loads(self.rfile.read(size))
        if not isinstance(value, dict):
            raise ValueError("Expected a JSON object.")
        return value

    def user_can_admin(self, user):
        return bool(user and set(user.get("roles", [])) & {"Superuser", "Regional Team Lead"})

    def require_superuser(self, user):
        if not user or "Superuser" not in user.get("roles", []):
            raise PermissionError("Only a Superuser can perform this action.")

    def ensure_region_scope(self, user, region, district="", scope_type="output"):
        return

    def ensure_facility_scope(self, user, region, district, facility, scope_type="capture"):
        return

    def scoped_report_data(self, user):
        base = report_data()
        if not base.get("latest"):
            return base
        scope = effective_scope_names(user, "output")
        if scope is None and len(visible_report_ids(user)) == len(base.get("all_reports", [])):
            return base
        visible = visible_report_ids(user)
        all_bundles = [b for b in debrief_bundles(include_overlaps=True) if b["report"]["id"] in visible]
        if not all_bundles:
            return {"reports": [], "all_reports": [], "periods": [], "latest": None,
                    "comparison_policy": base.get("comparison_policy", "")}
        report_meta = {r["id"]: r for r in base["all_reports"]}
        all_reports = []
        by_end = {}
        for bundle in all_bundles:
            rows = scope_rows(bundle["rows"], user)
            item = {key: value for key, value in report_meta.get(bundle["report"]["id"], bundle["report"]).items() if key != "quality"}
            metric = debrief_summary(rows)
            item.update({"facilities": metric["facilities"], "active": metric["active"], "active_share": metric["active_share"],
                         "recording": metric["recording"], "coverage": metric["recording"] / metric["facilities"] if metric["facilities"] else 0,
                         "flagged": metric["flagged"], "median_rate": metric["median_rate"], "clients_total": metric["clients"],
                         "source_rows": len(rows)})
            all_reports.append(item); by_end[str(item["window_end"])] = item
        latest = dict(all_reports[-1]); latest["rows"] = scope_rows(all_bundles[-1]["rows"], user)
        eligible = [item for item in all_reports if item.get("comparison_eligible")]
        return {"reports": eligible, "all_reports": all_reports,
                "periods": [{"window_end": period["window_end"], "label": period["label"],
                             "missing": period["missing"] or period["window_end"] not in by_end,
                             "coverage": by_end.get(period["window_end"], {}).get("coverage")}
                            for period in base.get("periods", []) if period["missing"] or period["window_end"] in by_end],
                "comparison_policy": base.get("comparison_policy", ""), "latest": latest,
                "targets": base.get("targets", {})}

    def send_bytes(self, status: int, content: bytes, content_type: str, content_encoding=None,
                   vary_accept_encoding=False, download_name=None, extra_headers=None):
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(content)))
        if download_name:
            self.send_header("Content-Disposition", f'attachment; filename="{download_name}"')
        if content_encoding:
            self.send_header("Content-Encoding", content_encoding)
        if vary_accept_encoding:
            self.send_header("Vary", "Accept-Encoding")
        self.send_header("Cache-Control", "no-store")
        for key, value in (extra_headers or {}).items():
            self.send_header(key, value)
        self.end_headers()
        self.wfile.write(content)

    def send_json(self, status: int, value, extra_headers=None):
        content = json.dumps(value, ensure_ascii=False).encode("utf-8")
        accepts_gzip = False
        for item in self.headers.get("Accept-Encoding", "").split(","):
            coding, *parameters = item.strip().lower().split(";")
            if coding != "gzip":
                continue
            quality = next((part.strip()[2:] for part in parameters if part.strip().startswith("q=")), "1")
            try:
                accepts_gzip = float(quality) > 0
            except ValueError:
                accepts_gzip = False
            break
        if accepts_gzip and len(content) >= 512:
            content = gzip.compress(content, compresslevel=1)
            self.send_bytes(status, content, "application/json; charset=utf-8", "gzip", True, extra_headers=extra_headers)
        else:
            self.send_bytes(status, content, "application/json; charset=utf-8", vary_accept_encoding=True, extra_headers=extra_headers)

    def workbook_upload(self):
        size = int(self.headers.get("Content-Length", "0"))
        if size < 1 or size > 30 * 1024 * 1024:
            raise ValueError("File is empty or larger than 30 MB.")
        body = self.rfile.read(size)
        content_type = self.headers.get("Content-Type", "")
        message = BytesParser(policy=policy.default).parsebytes(
            f"Content-Type: {content_type}\r\nMIME-Version: 1.0\r\n\r\n".encode() + body)
        parts = list(message.iter_parts())
        self.upload_fields = {}
        for item in parts:
            if item.get_filename():
                continue
            field = item.get_param("name", header="content-disposition") or ""
            raw = item.get_payload(decode=True) or b""
            try: value = raw.decode("utf-8").strip()
            except UnicodeDecodeError: value = ""
            if field in ("roles", "regions", "groups"):
                try: self.upload_fields[field] = json.loads(value)
                except (ValueError, TypeError): self.upload_fields[field] = [value] if value else []
        part = next(p for p in parts if p.get_filename())
        filename = Path(part.get_filename()).name
        if not filename.lower().endswith((".xlsx", ".xlsm")):
            raise ValueError("Please upload an .xlsx Excel workbook.")
        content = part.get_payload(decode=True)
        if not isinstance(content, bytes):
            raise ValueError("Could not read the uploaded Excel workbook data.")
        start, end, records, metadata = parse_xlsx(content, filename)
        return filename, content, start, end, records, metadata

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path
        if path == "/api/session":
            user = self.auth_user()
            with db() as con:
                needs_setup = con.execute("SELECT 1 FROM statgate_users LIMIT 1").fetchone() is None
            if user:
                user["scope_label"] = "Uganda / National"
                user["search_scope"] = None
            self.send_json(200, {"authenticated": bool(user), "setup_required": needs_setup,
                                 "user": user, "can_admin": self.user_can_admin(user),
                                 "is_superuser": bool(user and "Superuser" in user.get("roles", [])),
                                 "billing": (billing := billing_status(user)),
                                 "billing_required": False})
            return
        user = self.auth_user() if path.startswith("/api/") else None
        public_paths = {"/api/login", "/api/setup", "/api/logout"}
        if path.startswith("/api/") and path not in public_paths and not user:
            self.send_json(401, {"error": "Sign in to access StatGate."}); return
        if path.startswith("/api/admin/") and not self.user_can_admin(user):
            self.send_json(403, {"error": "You do not have access to user administration."}); return
        if path == "/api/billing/status":
            self.send_json(200, billing_status(user))
        elif path == "/api/admin/billing":
            if not user or "Superuser" not in user.get("roles", []):
                self.send_json(403, {"error": "Only Superusers can review billing requests."}); return
            with db() as con:
                requests = [dict(row) for row in con.execute("SELECT p.id,p.user_id,p.plan_code,p.amount_usd,p.amount_ugx,p.fx_rate,p.payment_method,p.payment_reference,p.status,p.created_at,u.username,u.first_name,u.last_name FROM statgate_payment_requests p JOIN statgate_users u ON u.id=p.user_id ORDER BY CASE p.status WHEN 'pending' THEN 0 ELSE 1 END,p.created_at DESC")]
                subscriptions = [dict(row) for row in con.execute("SELECT s.user_id,s.plan_code,s.status,s.amount_ugx,s.started_at,s.ends_at,u.username FROM statgate_subscriptions s JOIN statgate_users u ON u.id=s.user_id ORDER BY s.ends_at DESC LIMIT 100")]
                settings = {row["setting_key"]: row["setting_value"] for row in con.execute("SELECT setting_key,setting_value FROM statgate_billing_settings")}
            self.send_json(200, {"requests": requests, "subscriptions": subscriptions, "plans": BILLING_PLANS,
                                 "fx_rate": BILLING_FX_RATE, "fx_date": BILLING_FX_DATE,
                                 "payment_channels": settings})
        elif path == "/api/admin/users":
            self.send_json(200, {"users": admin_users(user), "roles": list(ROLE_NAMES), "groups": user_groups_data()})
        elif path == "/api/admin/org-units":
            with db() as con:
                units = [dict(row) for row in con.execute("SELECT id,unit_type,name,region,district,facility,parent_id,unit_level FROM statgate_org_units ORDER BY unit_level,region,district,facility")]
            units = scope_rows(units, user)
            self.send_json(200, {"units": units})
        elif path == "/api/admin/groups":
            self.send_json(200, {"groups": user_groups_data()})
        elif path == "/api/admin/reports":
            with db() as con:
                reports = [dict(r) for r in con.execute('SELECT id,name,"window",window_end FROM statgate_reports ORDER BY window_end DESC,id DESC')]
            self.send_json(200, {"reports": [{**report, "permissions": []} for report in reports],
                                 "visibility": "All authenticated users can view all reports."})
        elif path == "/api/admin/audit":
            self.send_json(200, audit_history_for_user(user))
        elif path == "/api/quality-history":
            try:
                quality = quality_history_data()
                visible = visible_report_ids(user)
                scoped_quality = []
                scoped_bundles = {b["report"]["id"]: b for b in debrief_bundles(include_overlaps=True)}
                for report in quality.get("all_reports", []):
                    if report["id"] not in visible: continue
                    bundle = scoped_bundles.get(report["id"])
                    metric_rows = scope_rows(bundle["rows"], user) if bundle else []
                    report["facilities"] = len(metric_rows)
                    report["source_rows"] = len(metric_rows)
                    report["active"] = sum(r.get("status") == "Active" for r in metric_rows)
                    report["flagged"] = sum(r.get("status") in ("At risk","Silent","Dropped off") for r in metric_rows)
                    report["recording"] = sum(r.get("rate") is not None for r in metric_rows)
                    report["coverage"] = report["recording"] / report["facilities"] if report["facilities"] else 0
                    report["quality"] = {"data_cleaning":{"analysis_rows":report["facilities"]}}
                    scoped_quality.append(report)
                self.send_json(200, {"all_reports": scoped_quality})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif re.fullmatch(r"/api/reports/\d+/download", path):
            try:
                report_id = int(path.split("/")[3])
                if report_id not in visible_report_ids(user):
                    self.send_json(404, {"error": "That report is not available to this account."}); return
                if "Superuser" in user.get("roles", []):
                    marker = "%s" if DATABASE_URL else "?"
                    with db() as con:
                        source = con.execute(f"SELECT name,content_type,source_bytes FROM statgate_report_files WHERE report_id={marker}", (report_id,)).fetchone()
                    if source:
                        self.send_bytes(200, bytes(source["source_bytes"]), source["content_type"], download_name=Path(source["name"]).name)
                        return
                bundle = next((b for b in debrief_bundles(include_overlaps=True) if b["report"]["id"] == report_id), None)
                if not bundle:
                    self.send_json(404, {"error": "The report file is no longer available."}); return
                rows = scope_rows(bundle["rows"], user)
                content = build_facility_line_list_xlsx(rows)
                safe_end = re.sub(r"[^0-9-]", "", str(bundle["report"].get("window_end") or "latest")) or "latest"
                self.send_bytes(200, content, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                download_name=f"statgate-{safe_end}-all-facilities.xlsx")
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/data":
            self.send_json(200, self.scoped_report_data(user))
        elif path == "/api/report-window":
            try:
                window_end = parse_qs(parsed.query).get("window_end", [""])[0].strip()
                report = latest_data_for_user(user, window_end)
                rows = report["rows"]
                metrics = debrief_summary(rows)
                report.update({key: metrics.get(key) for key in ("facilities", "active", "active_share", "recording", "flagged", "median_rate", "clients")})
                report["coverage"] = metrics["recording"] / metrics["facilities"] if metrics["facilities"] else None
                report["rows"] = rows
                self.send_json(200, report)
            except ValueError as exc:
                self.send_json(400, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/reconciliation":
            try:
                query = parse_qs(parsed.query)
                window_end = query.get("window_end", [""])[0].strip()
                region_filter = query.get("region", [""])[0].strip()
                district_filter = query.get("district", [""])[0].strip()
                if district_filter and not region_filter:
                    raise ValueError("Choose a region before filtering by district.")
                latest = latest_data_for_user(user, window_end) if window_end else latest_data_for_user(user)
                rows = [row for row in latest.get("rows", [])
                    if (not region_filter or str(row.get("region") or "").casefold() == region_filter.casefold())
                    and (not district_filter or str(row.get("district") or "").casefold() == district_filter.casefold())]
                master = [facility for facility in database_master_facilities()
                    if (not region_filter or str(facility.get("region") or "").casefold() == region_filter.casefold())
                    and (not district_filter or str(facility.get("district") or "").casefold() == district_filter.casefold())]
                matched, unmatched, counts = match_eregister_facilities(rows, master)
                coordinates_missing = sum(
                    1 for facility in master
                    if facility.get("region") and facility.get("district")
                    and (not str(facility.get("latitude") or "").strip()
                         or not str(facility.get("longitude") or "").strip())
                )
                missing_coordinates_by_district = {}
                for facility in master:
                    if (facility.get("region") and facility.get("district")
                            and (not str(facility.get("latitude") or "").strip()
                                 or not str(facility.get("longitude") or "").strip())):
                        key = (normalize_facility_key(facility.get("region")),
                            normalize_facility_key(facility.get("district"), district=True))
                        missing_coordinates_by_district[key] = missing_coordinates_by_district.get(key, 0) + 1
                unresolved_by_district = {}
                for facility in unmatched:
                    key = (normalize_facility_key(facility.get("region")),
                        normalize_facility_key(facility.get("district"), district=True))
                    unresolved_by_district[key] = unresolved_by_district.get(key, 0) + 1
                districts = {}
                all_rates = []
                all_client_values = []
                all_day_values = []
                all_client_day_pairs = []
                for row in rows:
                    district = str(row.get("district") or "Unknown")
                    region = str(row.get("region") or "Unknown")
                    district_key = (normalize_facility_key(region), normalize_facility_key(district, district=True))
                    item = districts.setdefault(district_key, {"region": region, "district": district, "facilities": 0,
                        "active": 0, "flagged": 0, "recording_values": [], "client_values": [], "day_values": [],
                        "client_day_pairs": []})
                    item["facilities"] += 1
                    item["active"] += row.get("status") == "Active"
                    item["flagged"] += row.get("status") in ("At risk", "Silent", "Dropped off")
                    rate = rate_as_fraction(row.get("rate"))
                    if rate is not None:
                        item["recording_values"].append(rate)
                        all_rates.append(rate)
                    if row.get("clients") is not None:
                        item["client_values"].append(row["clients"])
                        all_client_values.append(row["clients"])
                    days = row.get("days_recorded")
                    if days is not None:
                        item["day_values"].append(days)
                        all_day_values.append(days)
                    clients = row.get("clients")
                    if clients is not None and days is not None and days > 0:
                        item["client_day_pairs"].append((clients, days))
                        all_client_day_pairs.append((clients, days))
                for item in districts.values():
                    values = sorted(item.pop("recording_values"))
                    client_values = item.pop("client_values")
                    day_values = item.pop("day_values")
                    client_day_pairs = item.pop("client_day_pairs")
                    count = len(values)
                    item["median_rate"] = ((values[(count - 1) // 2] + values[count // 2]) / 2) if count else None
                    item["active_share"] = item["active"] / item["facilities"] if item["facilities"] else None
                    item["clients"] = sum(client_values) if client_values else None
                    item["active_days"] = sum(day_values) if day_values else None
                    district_key = (normalize_facility_key(item["region"]),
                        normalize_facility_key(item["district"], district=True))
                    item["map_cleanup_facilities"] = unresolved_by_district.get(district_key, 0)
                    item["missing_coordinates"] = missing_coordinates_by_district.get(district_key, 0)
                    item["clients_per_recorded_day"] = (
                        sum(pair[0] for pair in client_day_pairs) / sum(pair[1] for pair in client_day_pairs)
                        if client_day_pairs else None
                    )
                report_rows_by_district = {}
                for row in rows:
                    district_key = (normalize_facility_key(row.get("region")),
                        normalize_facility_key(row.get("district"), district=True))
                    report_rows_by_district.setdefault(district_key, []).append(row)
                facility_uid_index = {}
                for facility in master:
                    facility_uid = str(facility.get("dhis2_id") or facility.get("nhfr_identifier") or "").strip()
                    if not facility_uid:
                        continue
                    identity = (normalize_facility_key(facility.get("region")),
                        normalize_facility_key(facility.get("district"), district=True))
                    for name in (facility.get("facility_name"), facility.get("short_name")):
                        if not name:
                            continue
                        key = (normalize_facility_key(name), *identity)
                        facility_uid_index.setdefault(key, set()).add(facility_uid)
                report_spec = reconciliation_spec()
                with db() as con:
                    dhis_rows = reconciliation_query(con, "dhis2_clients_by_facility",
                        window_end=latest.get("window_end", ""))
                    sms_rows = reconciliation_query(con, "weekly_sms_clients_by_district",
                        window_end=latest.get("window_end", ""))
                    tablet_rows = reconciliation_query(con, "tablet_inventory_by_facility",
                        window_end=latest.get("window_end", ""))
                    clinical_rows = reconciliation_query(con, "clinical_outputs_by_facility",
                        window_end=latest.get("window_end", ""))
                dhis_by_uid = {str(item["facility_uid"]): float(item["reported_clients"]) for item in dhis_rows}
                sms_by_area = {
                    (normalize_facility_key(item["region"]), normalize_facility_key(item["district"], district=True)):
                    float(item["reported_clients"]) for item in sms_rows
                }
                source_comparison = []
                def facility_uid_for_report(row):
                    key = (normalize_facility_key(row.get("facility")),
                        normalize_facility_key(row.get("region")),
                        normalize_facility_key(row.get("district"), district=True))
                    candidate_uids = facility_uid_index.get(key, set())
                    return next(iter(candidate_uids)) if len(candidate_uids) == 1 else None
                for district_key, item in districts.items():
                    district_rows = report_rows_by_district.get(district_key, [])
                    er_clients = item.get("clients")
                    er_days = item.get("active_days")
                    known_client_total = bool(district_rows) and all(row.get("clients") is not None for row in district_rows)
                    dhis_values = []
                    for row in district_rows:
                        uid = facility_uid_for_report(row)
                        if uid in dhis_by_uid:
                            dhis_values.append(dhis_by_uid[uid])
                    sms_area = (normalize_facility_key(item["region"]),
                        normalize_facility_key(item["district"], district=True))
                    sms_value = sms_by_area.get(sms_area) if sms_area else None
                    dhis_value = sum(dhis_values) if dhis_values else None
                    dhis_complete = bool(district_rows) and len(dhis_values) == len(district_rows)
                    for source_name, reported_value, complete in (
                        ("DHIS2 / HMIS 105", dhis_value, dhis_complete),
                        ("Weekly SMS", sms_value, sms_value is not None),
                    ):
                        if reported_value is None:
                            state = "No data"
                        elif not complete:
                            state = "Partial source coverage"
                        elif not known_client_total:
                            state = "eRegister client total incomplete"
                        else:
                            state = "Compared"
                        variance = reported_value - er_clients if state == "Compared" and er_clients is not None else None
                        sync_state = (
                            "No data" if state == "No data" else state if variance is None else
                            "Aggregate exceeds eRegister" if variance > 0 else
                            "eRegister exceeds aggregate" if variance < 0 else "Aligned"
                        )
                        source_comparison.append({
                            "region": item["region"], "district": item["district"], "source": source_name,
                            "eregister_active_days": er_days, "eregister_clients": er_clients,
                            "aggregate_reported_clients": reported_value,
                            "variance": variance, "sync_lag_status": sync_state,
                        })
                capture_variance = None
                for source_name in ("DHIS2 / HMIS 105", "Weekly SMS"):
                    comparison_rows = [row for row in source_comparison if row["source"] == source_name]
                    if comparison_rows and all(row["variance"] is not None for row in comparison_rows):
                        capture_variance = sum(row["variance"] for row in comparison_rows)
                        break
                tablet_by_uid = {str(item["facility_uid"]): item for item in tablet_rows}
                tablet_fields = ("tablets_issued", "active_syncing", "returned_in_store", "damaged_or_lost")
                for district_key, item in districts.items():
                    district_rows = report_rows_by_district.get(district_key, [])
                    district_uids = [facility_uid_for_report(row) for row in district_rows]
                    district_tablets = [tablet_by_uid[uid] for uid in district_uids if uid and uid in tablet_by_uid]
                    district_complete = bool(district_rows) and None not in district_uids \
                        and len(set(district_uids)) == len(district_uids) \
                        and len(district_tablets) == len(district_rows) \
                        and all(all(record.get(field) is not None for field in tablet_fields) for record in district_tablets)
                    if district_complete:
                        issued = sum(float(record["tablets_issued"]) for record in district_tablets)
                        accounted = sum(float(record["active_syncing"]) + float(record["returned_in_store"])
                            + float(record["damaged_or_lost"]) for record in district_tablets)
                        item["tablets_issued"] = issued
                        item["accounted_tablets"] = accounted
                        item["asset_variance"] = issued - accounted
                        item["asset_status"] = "Balanced" if item["asset_variance"] == 0 else "Variance"
                    else:
                        item["tablets_issued"] = None
                        item["accounted_tablets"] = None
                        item["asset_variance"] = None
                        item["asset_status"] = "No data"
                selected_uids = [facility_uid_for_report(row) for row in rows]
                selected_tablets = [tablet_by_uid[uid] for uid in selected_uids if uid and uid in tablet_by_uid]
                tablet_complete = bool(rows) and None not in selected_uids and len(set(selected_uids)) == len(selected_uids) \
                    and len(selected_tablets) == len(rows) and all(
                    all(item.get(field) is not None for field in tablet_fields) for item in selected_tablets
                )
                tablets_issued = sum(float(item["tablets_issued"]) for item in selected_tablets) if tablet_complete else None
                tablets_accounted = sum(
                    float(item["active_syncing"]) + float(item["returned_in_store"]) + float(item["damaged_or_lost"])
                    for item in selected_tablets
                ) if tablet_complete else None
                tablet_accountability = (
                    sum(float(item["active_syncing"]) for item in selected_tablets) / tablets_issued
                    if tablet_complete and tablets_issued and tablets_issued > 0 else None
                )
                selected_uid_set = {uid for uid in selected_uids if uid}
                clinical_by_uid = {str(item["facility_uid"]): item for item in clinical_rows
                    if str(item["facility_uid"]) in selected_uid_set}
                clinical_facilities_loaded = len(clinical_by_uid)
                clinical_metrics = (
                    ("OPD attendance", "opd_attendance"),
                    ("Malaria RDT tests", "malaria_rdt_tests"),
                    ("Malaria RDT positive", "malaria_rdt_positive"),
                    ("ANC first visits", "anc_first_visits"),
                )
                clinical_summary = []
                for label, field in clinical_metrics:
                    metric_values = [clinical_by_uid[uid].get(field) for uid in selected_uid_set if uid in clinical_by_uid
                        and clinical_by_uid[uid].get(field) is not None]
                    complete = bool(rows) and len(selected_uid_set) == len(rows) \
                        and len(clinical_by_uid) == len(rows) and len(metric_values) == len(rows)
                    clinical_summary.append({
                        "source": "Clinical outputs", "metric": label,
                        "value": sum(float(value) for value in metric_values) if metric_values else None,
                        "status": "No data" if not metric_values else "Imported" if complete else "Partial source coverage",
                    })
                dhis_total = sum(row["aggregate_reported_clients"] for row in source_comparison
                    if row["source"] == "DHIS2 / HMIS 105" and row["aggregate_reported_clients"] is not None)
                sms_total = sum(row["aggregate_reported_clients"] for row in source_comparison
                    if row["source"] == "Weekly SMS" and row["aggregate_reported_clients"] is not None)
                def source_total_status(source_name, total):
                    source_rows = [row for row in source_comparison if row["source"] == source_name]
                    observed = [row for row in source_rows if row["aggregate_reported_clients"] is not None]
                    if not observed:
                        return None, "No data"
                    return total, "Imported" if len(observed) == len(source_rows) else "Partial source coverage"
                dhis_total, dhis_status = source_total_status("DHIS2 / HMIS 105", dhis_total)
                sms_total, sms_status = source_total_status("Weekly SMS", sms_total)
                all_rates.sort()
                middle = len(all_rates) // 2
                median_rate = ((all_rates[middle - 1] + all_rates[middle]) / 2
                    if all_rates and len(all_rates) % 2 == 0 else all_rates[middle] if all_rates else None)
                target = float(get_targets().get("daily_recording_rate_target", MAP_TARGET))
                total_clients = sum(all_client_values) if all_client_values else None
                total_days = sum(all_day_values) if all_day_values else None
                clients_per_recorded_day = (
                    sum(pair[0] for pair in all_client_day_pairs) / sum(pair[1] for pair in all_client_day_pairs)
                    if all_client_day_pairs else None
                )
                with db() as con:
                    causes = [dict(row) for row in con.execute(
                        "SELECT facility,region,district,cause,updated_by,updated_at FROM statgate_dropoff_causes")]
                cause_by_identity = {(item["facility"].casefold(), item["region"].casefold(), item["district"].casefold()): item["cause"] for item in causes}
                dropoff_facilities = [{"facility": row.get("facility"), "region": row.get("region"),
                    "district": row.get("district"), "status": row.get("status"),
                    "cause": cause_by_identity.get((str(row.get("facility") or "").casefold(),
                        str(row.get("region") or "").casefold(), str(row.get("district") or "").casefold()), "Uninvestigated")}
                    for row in rows if row.get("status") in ("At risk", "Silent", "Dropped off")]
                facility_effort = [{
                    "facility": row.get("facility"), "region": row.get("region"), "district": row.get("district"),
                    "active_days": row.get("days_recorded"), "clients": row.get("clients"),
                    "clients_per_recorded_day": (
                        row.get("clients") / row.get("days_recorded")
                        if row.get("clients") is not None and row.get("days_recorded")
                        and row.get("days_recorded") > 0 else None
                    ),
                    "peak_daily_clients": None, "capture_pattern": None,
                } for row in rows]
                facility_effort.sort(key=lambda row: (
                    str(row.get("region") or "").casefold(),
                    str(row.get("district") or "").casefold(),
                    str(row.get("facility") or "").casefold()))
                record_audit_event("reconciliation_report_viewed", user.get("username", "unknown"), {
                    "window_end": latest.get("window_end", ""), "region": region_filter,
                    "district": district_filter, "facilities": len(rows),
                })
                self.send_json(200, {"window": latest.get("window", ""), "window_end": latest.get("window_end", ""),
                    "total_facilities": len(rows), "active": sum(r.get("status") == "Active" for r in rows),
                    "flagged": sum(r.get("status") in ("At risk", "Silent", "Dropped off") for r in rows),
                    "mapped_facilities": len(matched), "unmatched_facilities": len(unmatched),
                    "active_rate_variance": (sum(r.get("status") == "Active" for r in rows) / len(rows) - target) if rows else None,
                    "median_daily_rate": median_rate, "clients_per_recorded_day": clients_per_recorded_day,
                    "capture_variance": capture_variance, "tablet_accountability": tablet_accountability, "target": target,
                    "missing_coordinates": coordinates_missing, "districts": sorted(districts.values(), key=lambda x: (x["region"].casefold(), x["district"].casefold())),
                    "facility_effort": facility_effort,
                    "source_comparison": source_comparison,
                    "dropoff_facilities": dropoff_facilities,
                    "source_reconciliation": [
                        {"source": "DHIS2 / HMIS 105", "metric": "Reported clients", "value": dhis_total, "status": dhis_status},
                        {"source": "Weekly SMS", "metric": "Reported clients", "value": sms_total, "status": sms_status},
                        {"source": "Tablet inventory", "metric": "Accountability rate", "value": tablet_accountability, "status": "Imported" if tablet_accountability is not None else "No data"},
                        {"source": "Clinical outputs", "metric": "Facility windows linked", "value": clinical_facilities_loaded or None, "status": "Imported" if clinical_facilities_loaded else "No data"},
                    ] + clinical_summary,
                    "external_sources": {"dhis2_sms": None, "tablet_inventory": None, "clinical_outputs": None},
                    "facility_match_counts": counts, "spec": report_spec})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/facilities":
            try:
                self.send_json(200, latest_data_for_user(user, parse_qs(parsed.query).get("window_end", [""])[0].strip()))
            except ValueError as exc:
                self.send_json(400, {"error": str(exc)})
        elif path == "/api/choropleth/options":
            try:
                self.send_json(200, submission_choropleth_options(user))
            except PermissionError as exc:
                self.send_json(403, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/choropleth/drilldown":
            try:
                query = parse_qs(parsed.query)
                self.send_json(200, submission_choropleth_drilldown(
                    user,
                    window_end=query.get("window_end", [""])[0].strip(),
                    region=query.get("region", [""])[0].strip(),
                    district=query.get("district", [""])[0].strip(),
                ))
            except ValueError as exc:
                self.send_json(400, {"error": str(exc)})
            except PermissionError as exc:
                self.send_json(403, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path in (
            "/api/choropleth", "/api/choropleth.png", "/api/choropleth.csv",
            "/api/choropleth/facilities.csv",
        ):
            try:
                query = parse_qs(parsed.query)
                payload = submission_choropleth_payload(
                    user,
                    window_end=query.get("window_end", [""])[0].strip(),
                    level=query.get("level", ["district"])[0].strip(),
                    metric=query.get("metric", ["active_share"])[0].strip(),
                    region_filter=query.get("region", [""])[0].strip(),
                    district_filter=query.get("district", [""])[0].strip(),
                )
                scope_slug = re.sub(
                    r"[^A-Za-z0-9_-]+", "-",
                    payload["region_filter"] or "assigned-areas",
                ).strip("-").lower()
                safe_end = re.sub(r"[^0-9-]", "", payload["window_end"]) or "latest"
                base_name = (
                    f"statgate-{payload['level']}-{payload['metric']}-"
                    f"{scope_slug}-{safe_end}"
                )
                if path.endswith("/facilities.csv"):
                    self.send_bytes(
                        200,
                        choropleth_facilities_csv(payload),
                        "text/csv; charset=utf-8",
                        download_name=f"{base_name}-facilities.csv",
                        extra_headers={"Cache-Control": "no-store"},
                    )
                elif path.endswith(".png"):
                    self.send_bytes(
                        200,
                        choropleth_png(payload),
                        "image/png",
                        download_name=f"{base_name}.png",
                        extra_headers={"Cache-Control": "no-store"},
                    )
                elif path.endswith(".csv"):
                    self.send_bytes(
                        200,
                        choropleth_csv(payload),
                        "text/csv; charset=utf-8",
                        download_name=f"{base_name}.csv",
                        extra_headers={"Cache-Control": "no-store"},
                    )
                else:
                    download = query.get("download", [""])[0] == "1"
                    self.send_bytes(
                        200,
                        choropleth_html(payload, downloadable=download),
                        "text/html; charset=utf-8",
                        download_name=f"{base_name}.html" if download else None,
                        extra_headers={"Cache-Control": "no-store"},
                    )
            except ValueError as exc:
                self.send_json(400, {"error": str(exc)})
            except PermissionError as exc:
                self.send_json(403, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path in ("/api/facility-map", "/api/facility-map.png",
                      "/api/facility-map/unmatched.csv"):
            try:
                query = parse_qs(parsed.query)
                region = query.get("region", [""])[0].strip()
                district = query.get("district", [""])[0].strip()
                status = query.get("status", [""])[0].strip()
                valid_statuses = {"", "Active", "At risk", "Silent", "Dropped off",
                                  "Too new to assess", "Unknown"}
                if status not in valid_statuses:
                    raise ValueError("Choose a valid eRegister status.")
                if district and not region:
                    raise ValueError("Choose a region before filtering by district.")
                data = latest_data_for_user(user, query.get("window_end", [""])[0].strip())
                rows = data.get("rows", [])
                if region and region not in {str(row.get("region") or "") for row in rows}:
                    raise ValueError("Choose a region in your current eRegister data.")
                if district and district not in {str(row.get("district") or "") for row in rows
                                                 if not region or row.get("region") == region}:
                    raise ValueError("Choose a district in your current eRegister data.")
                points, unresolved, counts = match_eregister_facilities(
                    [row for row in rows
                     if (not region or row.get("region") == region)
                     and (not district or row.get("district") == district)
                     and (not status or row.get("status") == status)],
                    database_master_facilities())
                boundary_scope_rows = [
                    row for row in rows
                    if (not region or row.get("region") == region)
                    and (not district or row.get("district") == district)
                ]
                boundary_layers, boundary_metadata = database_administrative_boundaries(
                    boundary_scope_rows)
                if path.endswith(".csv"):
                    self.send_bytes(
                        200,
                        unresolved_facilities_csv(unresolved),
                        "text/csv; charset=utf-8",
                        download_name=f"statgate-unmapped-eregister-facilities-{data.get('window_end') or 'latest'}.csv",
                    )
                elif path.endswith(".png"):
                    scope_name = f"{region}-{district}" if district else region or "national"
                    scope_slug = re.sub(r"[^A-Za-z0-9_-]+", "-", scope_name).strip("-").lower()
                    content = build_facility_map_png(
                        points, counts, scope_name, data.get("window") or "",
                        boundary_layers, boundary_metadata)
                    self.send_bytes(
                        200,
                        content,
                        "image/png",
                        download_name=f"statgate-facility-map-{scope_slug}-{data.get('window_end') or 'latest'}.png",
                    )
                else:
                    map_query = urlencode({key: value for key, value in
                                           (("region", region), ("district", district), ("status", status))
                                           if value})
                    unresolved_url = "/api/facility-map/unmatched.csv"
                    if map_query:
                        unresolved_url += "?" + map_query
                    content = build_facility_map(
                        points, counts, data.get("window") or "", unresolved_url,
                        boundary_layers, boundary_metadata)
                    download_name = None
                    if query.get("download", [""])[0] == "1":
                        scope_name = f"{region}-{district}" if district else region or "national"
                        scope_slug = re.sub(r"[^A-Za-z0-9_-]+", "-", scope_name).strip("-").lower()
                        download_name = (
                            f"statgate-facility-map-{scope_slug}-{data.get('window_end') or 'latest'}.html")
                    self.send_bytes(
                        200, content, "text/html; charset=utf-8", download_name=download_name)
            except ValueError as exc:
                self.send_json(400, {"error": str(exc)})
            except PermissionError as exc:
                self.send_json(403, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/facilities/export.xlsx":
            try:
                query = parse_qs(parsed.query)
                region = query.get("region", [""])[0].strip().casefold()
                district = query.get("district", [""])[0].strip().casefold()
                status = query.get("status", [""])[0].strip()
                risk_band = query.get("risk", [""])[0].strip()
                search = query.get("search", [""])[0].strip().casefold()
                sort = query.get("sort", [""])[0].strip()
                valid_statuses = {"", "Active", "At risk", "Silent", "Dropped off", "Too new to assess", "Unknown"}
                valid_risk_bands = {"", "Priority now", "Watch next week", "Monitor", "Stable", "Insufficient history"}
                if status not in valid_statuses or risk_band not in valid_risk_bands:
                    raise ValueError("Choose a valid status and early-warning filter.")
                data = latest_data_for_user(user)
                rows = [row for row in data["rows"]
                        if (not region or region == str(row.get("region", "")).casefold())
                        and (not district or district == str(row.get("district", "")).casefold())
                        and (not status or row.get("status") == status)
                        and (not risk_band or row.get("risk_band") == risk_band)
                        and (not search or search in " ".join(
                            str(row.get(key) or "") for key in ("facility", "region", "district")).casefold())]
                if sort == "clients":
                    rows.sort(key=lambda row: float(row.get("clients") or 0), reverse=True)
                else:
                    risk_order = {"Priority now": 0, "Watch next week": 1, "Monitor": 2,
                                  "Insufficient history": 3, "Stable": 4}
                    rows.sort(key=lambda row: (risk_order.get(row["risk_band"], 5),
                                               -(row.get("days_since_last") or 0), row["facility"].casefold()))
                filename = f"statgate-facility-line-list-{data.get('window_end') or 'latest'}.xlsx"
                content = build_facility_line_list_xlsx(rows)
                self.send_bytes(200, content,
                                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                download_name=filename)
            except ValueError as exc:
                self.send_json(400, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/actions":
            try:
                data = followup_data()
                data["facilities"] = scope_rows(data.get("facilities", []), user)
                self.send_json(200, data)
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/targets":
            try:
                self.send_json(200, get_targets())
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/audit":
            try:
                self.send_json(200, audit_history_for_user(user))
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/debrief/options":
            try:
                visible = visible_report_ids(user)
                query = parse_qs(parsed.query)
                window_end = query.get("window_end", [""])[0].strip()
                region_filter = query.get("region", [""])[0].strip()
                district_filter = query.get("district", [""])[0].strip()
                bundles = [b for b in debrief_bundles(include_overlaps=True)
                    if b["report"]["id"] in visible
                    and (not window_end or str(b["report"].get("window_end") or "") == window_end)]
                bundles = [{**b, "rows": scope_rows(b["rows"], user)} for b in bundles]
                rows = bundles[-1]["rows"] if bundles else []
                regions = sorted({str(r["region"]) for r in rows if r.get("region")
                    and (not region_filter or str(r["region"]) == region_filter)})
                districts = sorted({(str(r["region"]), str(r["district"])) for r in rows
                    if r.get("district") and (not region_filter or str(r["region"]) == region_filter)
                    and (not district_filter or str(r["district"]) == district_filter)})
                self.send_json(200, {"window": bundles[-1]["report"]["window"] if bundles else "", "regions": regions,
                                     "districts": [{"region": r, "district": d} for r, d in districts],
                                     "window_end": bundles[-1]["report"].get("window_end", "") if bundles else ""})
            except PermissionError as exc:
                self.send_json(403, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/trends":
            try:
                query = parse_qs(parsed.query)
                region = query.get("region", [""])[0].strip()
                district = query.get("district", [""])[0].strip()
                if district and not region:
                    raise ValueError("Choose a region before filtering by district.")
                if region: self.ensure_region_scope(user, region, district)
                self.send_json(200, visible_period_filter(performance_trend_data(region, district), user, "facilities", True))
            except PermissionError as exc:
                self.send_json(403, {"error": str(exc)})
            except ValueError as exc:
                self.send_json(400, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/heatmap":
            try:
                query = parse_qs(parsed.query)
                region = query.get("region", [""])[0]
                district = query.get("district", [""])[0]
                if not region or not district:
                    raise ValueError("Choose a region and district to view facility history.")
                self.ensure_region_scope(user, region, district)
                self.send_json(200, visible_period_filter(facility_heatmap_data(region, district), user, "facilities", True))
            except PermissionError as exc:
                self.send_json(403, {"error": str(exc)})
            except ValueError as exc:
                self.send_json(400, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/debrief/preview":
            try:
                query = parse_qs(parsed.query)
                level = query.get("level", ["region"])[0]
                region = query.get("region", [""])[0]
                district = query.get("district", [""])[0]
                if level not in ("region", "district") or not region:
                    raise ValueError("Choose a valid region and preview type.")
                if level == "district" and not district:
                    raise ValueError("Choose a district.")
                self.ensure_region_scope(user, region, district if level == "district" else "")
                comparison_scoped, scoped, national_rows = scoped_debrief_data(
                    region, district if level == "district" else "")
                allowed_ids = visible_report_ids(user)
                comparison_scoped = [b for b in comparison_scoped if b["report"]["id"] in allowed_ids]
                scoped = [b for b in scoped if b["report"]["id"] in allowed_ids]
                comparison_scoped, scoped, national_rows = select_debrief_window(
                    comparison_scoped, scoped, query.get("window_end", [""])[0].strip())
                comparison_scoped = scope_bundles(comparison_scoped, user)
                scoped = scope_bundles(scoped, user)
                national_rows = scope_rows(national_rows, user)
                if not scoped or not scoped[-1]["rows"]:
                    raise ValueError("No data is available for that region or district.")
                target = float(get_targets().get("daily_recording_rate_target", MAP_TARGET))
                map_image = submission_debrief_choropleth_png(
                    user, scoped[-1]["report"], level, region, district, target
                )
                deck = make_debrief(level, region, district, scoped, national_rows,
                                    ROOT / "frontend" / "assets" / "statgate-logo.png",
                                    target,
                                    heatmap_bundles=scoped,
                                    comparison_bundles=comparison_scoped,
                                    followups=scope_rows(followup_data().get("facilities", []), user),
                                    submission_choropleth_png=map_image)
                self.send_bytes(200, preview_html(deck).encode("utf-8"), "text/html; charset=utf-8")
            except ValueError as exc:
                self.send_json(400, {"error": str(exc)})
            except PermissionError as exc:
                self.send_json(403, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/debrief":
            try:
                query = parse_qs(parsed.query)
                level = query.get("level", ["region"])[0]
                region = query.get("region", [""])[0]
                district = query.get("district", [""])[0]
                if level not in ("region", "district") or not region:
                    raise ValueError("Choose a valid region and debrief type.")
                if level == "district" and not district:
                    raise ValueError("Choose a district.")
                self.ensure_region_scope(user, region, district if level == "district" else "")
                comparison_scoped, scoped, national_rows = scoped_debrief_data(
                    region, district if level == "district" else "")
                allowed_ids = visible_report_ids(user)
                comparison_scoped = [b for b in comparison_scoped if b["report"]["id"] in allowed_ids]
                scoped = [b for b in scoped if b["report"]["id"] in allowed_ids]
                comparison_scoped, scoped, national_rows = select_debrief_window(
                    comparison_scoped, scoped, query.get("window_end", [""])[0].strip())
                comparison_scoped = scope_bundles(comparison_scoped, user)
                scoped = scope_bundles(scoped, user)
                national_rows = scope_rows(national_rows, user)
                latest = scoped[-1]["rows"] if scoped else []
                if not latest:
                    raise ValueError("No data is available for that region or district.")
                target = float(get_targets().get("daily_recording_rate_target", MAP_TARGET))
                map_image = submission_debrief_choropleth_png(
                    user, scoped[-1]["report"], level, region, district, target
                )
                content = make_debrief(level, region, district, scoped, national_rows,
                                       ROOT / "frontend" / "assets" / "statgate-logo.png",
                                       target,
                                       heatmap_bundles=scoped,
                                       comparison_bundles=comparison_scoped,
                                       followups=scope_rows(followup_data().get("facilities", []), user),
                                       submission_choropleth_png=map_image)
                filename = "statgate-" + re.sub(r"[^A-Za-z0-9_-]+", "-", f"{region}-{district}" if level == "district" else region).strip("-").lower() + "-debrief.pptx"
                self.send_response(200)
                self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.presentationml.presentation")
                self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
                self.send_header("Content-Length", str(len(content)))
                self.send_header("Cache-Control", "no-store")
                self.end_headers()
                self.wfile.write(content)
            except ValueError as exc:
                self.send_json(400, {"error": str(exc)})
            except PermissionError as exc:
                self.send_json(403, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/assets/statgate-logo.png":
            self.send_bytes(200, (ROOT / "frontend" / "assets" / "statgate-logo.png").read_bytes(), "image/png")
        elif path == "/enhancements.js":
            self.send_bytes(200, (ROOT / "frontend" / "enhancements.js").read_bytes(), "text/javascript; charset=utf-8")
        elif path == "/access.js":
            self.send_bytes(200, (ROOT / "frontend" / "access.js").read_bytes(), "text/javascript; charset=utf-8")
        elif path == "/rankings.js":
            self.send_bytes(200, (ROOT / "frontend" / "rankings.js").read_bytes(), "text/javascript; charset=utf-8")
        elif path == "/choropleth.js":
            self.send_bytes(200, (ROOT / "frontend" / "choropleth.js").read_bytes(), "text/javascript; charset=utf-8")
        elif path == "/reconciliation.js":
            self.send_bytes(200, (ROOT / "frontend" / "reconciliation.js").read_bytes(), "text/javascript; charset=utf-8")
        elif path == "/" or path == "/index.html":
            page = (ROOT / "frontend" / "index.html").read_bytes()
            page = page.replace(b"</body>", b'<script src="/reconciliation.js"></script><script src="/enhancements.js"></script><script src="/access.js"></script></body>')
            self.send_bytes(200, page, "text/html; charset=utf-8")
        else:
            self.send_error(404)

    def do_POST(self):
        path = urlparse(self.path).path
        user = self.auth_user() if path not in ("/api/login", "/api/setup", "/api/logout") else None
        if path not in ("/api/login", "/api/setup", "/api/logout") and not user:
            self.send_json(401, {"error": "Sign in to access StatGate."}); return
        origin = self.headers.get("Origin")
        if origin and urlparse(origin).netloc.casefold() != self.headers.get("Host", "").casefold():
            self.send_json(403, {"error": "Cross-site request rejected."}); return
        if path == "/api/setup":
            try:
                payload = self.read_json()
                bootstrap_superuser(payload)
                token, signed_in = login_user(payload.get("username"), payload.get("password"))
                self.send_json(201, {"user": signed_in, "setup_required": False}, {"Set-Cookie": f"statgate_session={token}; HttpOnly; SameSite=Strict; Path=/; Max-Age=43200" + ("; Secure" if self.headers.get("X-Forwarded-Proto") == "https" else "")})
                return
            except ValueError as exc:
                self.send_json(400, {"error": str(exc)}); return
            except Exception as exc:
                self.send_json(500, {"error": str(exc)}); return
        if path == "/api/login":
            try:
                payload = self.read_json(16 * 1024)
                token, signed_in = login_user(payload.get("username"), payload.get("password"))
                self.send_json(200, {"user": signed_in}, {"Set-Cookie": f"statgate_session={token}; HttpOnly; SameSite=Strict; Path=/; Max-Age=43200" + ("; Secure" if self.headers.get("X-Forwarded-Proto") == "https" else "")})
            except ValueError as exc:
                self.send_json(401, {"error": str(exc)})
            return
        if path == "/api/logout":
            from http.cookies import SimpleCookie
            cookie = SimpleCookie(); cookie.load(self.headers.get("Cookie", ""))
            if "statgate_session" in cookie:
                marker = "%s" if DATABASE_URL else "?"
                token_hash = hashlib.sha256(cookie["statgate_session"].value.encode()).hexdigest()
                with db() as con:
                    row = con.execute(f"SELECT u.id,u.username FROM statgate_sessions s JOIN statgate_users u ON u.id=s.user_id WHERE s.token_hash={marker}", (token_hash,)).fetchone()
                    con.execute(f"DELETE FROM statgate_sessions WHERE token_hash={marker}", (token_hash,))
                if row:
                    record_audit_event("user_logout", row["username"], {"user_id": row["id"]})
            self.send_json(200, {"ok": True}, {"Set-Cookie": "statgate_session=; HttpOnly; SameSite=Strict; Path=/; Max-Age=0"})
            return
        if path == "/api/billing/request":
            try:
                payload = self.read_json(16 * 1024)
                plan_code = str(payload.get("plan_code") or "")
                plan = BILLING_PLANS.get(plan_code)
                method = str(payload.get("payment_method") or "").strip()
                reference = str(payload.get("payment_reference") or "").strip()
                if not plan:
                    raise ValueError("Choose a valid monthly or yearly plan.")
                if method not in ("MTN Mobile Money", "Airtel Money"):
                    raise ValueError("Choose a supported payment method.")
                if not 4 <= len(reference) <= 120:
                    raise ValueError("Enter the payment transaction reference (4 to 120 characters).")
                marker = "%s" if DATABASE_URL else "?"
                now = datetime.now().astimezone().isoformat(timespec="seconds")
                with db() as con:
                    pending = con.execute(f"SELECT id FROM statgate_payment_requests WHERE user_id={marker} AND status='pending'", (user["id"],)).fetchone()
                    if pending:
                        raise ValueError("You already have a payment request awaiting review.")
                    cur = con.execute(f"INSERT INTO statgate_payment_requests(user_id,plan_code,amount_usd,amount_ugx,fx_rate,payment_method,payment_reference,status,created_at) VALUES({','.join([marker]*9)}) RETURNING id", (user["id"], plan_code, plan["amount_usd"], plan["amount_ugx"], BILLING_FX_RATE, method, reference, "pending", now))
                    request_id = cur.fetchone()["id"]
                record_audit_event("billing_payment_submitted", user["username"], {"payment_id": request_id, "plan": plan_code, "amount_ugx": plan["amount_ugx"]})
                self.send_json(201, {"ok": True, "billing": billing_status(user)})
            except ValueError as exc:
                self.send_json(400, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": "Could not submit payment request: " + str(exc)})
            return
        if path == "/api/admin/billing-settings":
            try:
                self.require_superuser(user)
                payload = self.read_json(16 * 1024)
                marker = "%s" if DATABASE_URL else "?"
                with db() as con:
                    for key in ("mtn_collection_number", "airtel_collection_number"):
                        value = re.sub(r"\s+", " ", str(payload.get(key) or "").strip())[:80]
                        con.execute(f"INSERT INTO statgate_billing_settings(setting_key,setting_value) VALUES({marker},{marker}) ON CONFLICT(setting_key) DO UPDATE SET setting_value=excluded.setting_value", (key, value))
                self.send_json(200, {"ok": True})
            except PermissionError as exc:
                self.send_json(403, {"error": str(exc)})
            except ValueError as exc:
                self.send_json(400, {"error": str(exc)})
            return
        if path.startswith("/api/admin/billing/"):
            try:
                self.require_superuser(user)
                request_id = int(path.rsplit("/", 1)[1])
                payload = self.read_json(16 * 1024)
                decision = str(payload.get("decision") or "")
                if decision not in ("approve", "reject"):
                    raise ValueError("Choose approve or reject.")
                marker = "%s" if DATABASE_URL else "?"
                now_dt = datetime.now().astimezone()
                now = now_dt.isoformat(timespec="seconds")
                with db() as con:
                    payment = con.execute(f"SELECT * FROM statgate_payment_requests WHERE id={marker}", (request_id,)).fetchone()
                    if not payment:
                        self.send_json(404, {"error": "Payment request not found."}); return
                    if payment["status"] != "pending":
                        raise ValueError("This payment request has already been reviewed.")
                    con.execute(f"UPDATE statgate_payment_requests SET status={marker},reviewed_at={marker},reviewed_by={marker} WHERE id={marker}", ("approved" if decision == "approve" else "rejected", now, user["id"], request_id))
                    if decision == "approve":
                        current = con.execute(f"SELECT ends_at FROM statgate_subscriptions WHERE user_id={marker} AND status='active' AND ends_at>{marker} ORDER BY ends_at DESC LIMIT 1", (payment["user_id"], now)).fetchone()
                        try:
                            starts = max(now_dt, datetime.fromisoformat(current["ends_at"])) if current else now_dt
                        except ValueError:
                            starts = now_dt
                        ends = subscription_end(starts, payment["plan_code"]).isoformat(timespec="seconds")
                        con.execute(f"INSERT INTO statgate_subscriptions(user_id,plan_code,status,amount_usd,amount_ugx,fx_rate,started_at,ends_at,payment_id,created_at) VALUES({','.join([marker]*10)})", (payment["user_id"], payment["plan_code"], "active", payment["amount_usd"], payment["amount_ugx"], payment["fx_rate"], starts.isoformat(timespec="seconds"), ends, request_id, now))
                record_audit_event("billing_payment_" + decision, str(request_id), {"user_id": payment["user_id"], "reviewed_by": user["username"]})
                self.send_json(200, {"ok": True})
            except PermissionError as exc:
                self.send_json(403, {"error": str(exc)})
            except (ValueError, IndexError) as exc:
                self.send_json(400, {"error": str(exc) or "Invalid payment request."})
            except Exception as exc:
                self.send_json(500, {"error": "Could not review payment: " + str(exc)})
            return
        if path.startswith("/api/admin/") and not self.user_can_admin(user):
            self.send_json(403, {"error": "You do not have access to user administration."}); return
        if path == "/api/admin/users":
            try:
                payload = self.read_json()
                saved = create_or_update_user(payload, user)
                record_audit_event("user_saved", saved["username"], {"user_id": saved["id"], "roles": saved["roles"]})
                self.send_json(200, {"user": saved, "users": admin_users(user)})
            except PermissionError as exc:
                self.send_json(403, {"error": str(exc)})
            except ValueError as exc:
                self.send_json(400, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": "Could not save user: " + str(exc)})
            return
        if path == "/api/admin/groups":
            try:
                self.require_superuser(user)
                payload = self.read_json(16 * 1024)
                name = str(payload.get("name") or "").strip()
                if not name: raise ValueError("Group name is required.")
                group_id = hashlib.sha256(name.casefold().encode()).hexdigest()[:32]
                marker = "%s" if DATABASE_URL else "?"
                with db() as con:
                    con.execute(f"INSERT INTO statgate_user_groups(id,name,description) VALUES({','.join([marker]*3)}) ON CONFLICT(id) DO UPDATE SET name=excluded.name,description=excluded.description", (group_id, name, str(payload.get("description") or "")))
                self.send_json(200, {"groups": user_groups_data()})
            except PermissionError as exc: self.send_json(403, {"error": str(exc)})
            except ValueError as exc: self.send_json(400, {"error": str(exc)})
            return
        if path.startswith("/api/admin/reports/") and path.endswith("/permissions"):
            try:
                self.require_superuser(user)
                self.send_json(410, {"error": "Per-report visibility rules have been removed. All authenticated users can view all reports."})
            except PermissionError as exc: self.send_json(403, {"error": str(exc)})
            except (ValueError, IndexError) as exc: self.send_json(400, {"error": "Invalid report permission request."})
            return
        if path == "/api/targets":
            try:
                self.require_superuser(user)
                size = int(self.headers.get("Content-Length", "0"))
                if size < 1 or size > 16 * 1024:
                    raise ValueError("Settings update is empty or larger than 16 KB.")
                payload = json.loads(self.rfile.read(size))
                self.send_json(200, update_target(payload))
            except PermissionError as exc:
                self.send_json(403, {"error": str(exc)})
            except (ValueError, json.JSONDecodeError) as exc:
                self.send_json(400, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
            return
        if path == "/api/reconciliation/dropoff-cause":
            try:
                size = int(self.headers.get("Content-Length", "0"))
                if size < 1 or size > 16 * 1024:
                    raise ValueError("Cause update is empty or too large.")
                payload = json.loads(self.rfile.read(size))
                facility = str(payload.get("facility") or "").strip()
                region = str(payload.get("region") or "").strip()
                district = str(payload.get("district") or "").strip()
                cause = str(payload.get("cause") or "").strip()
                cause_table = next(table for table in reconciliation_spec()["tables"] if table["id"] == "dropoff_followup")
                allowed_causes = set(cause_table["root_cause_values"])
                if not facility or not region or not district or cause not in allowed_causes:
                    raise ValueError("Choose a facility, location, and valid root cause.")
                marker = "%s" if DATABASE_URL else "?"
                updated_at = datetime.now().astimezone().isoformat(timespec="seconds")
                with db() as con:
                    con.execute(f"""INSERT INTO statgate_dropoff_causes
                        (facility,region,district,cause,updated_by,updated_at) VALUES({','.join([marker]*6)})
                        ON CONFLICT(facility,region,district) DO UPDATE SET cause=excluded.cause,
                        updated_by=excluded.updated_by,updated_at=excluded.updated_at""",
                        (facility, region, district, cause, user.get("username", ""), updated_at))
                record_audit_event("dropoff_cause_updated", facility,
                    {"region": region, "district": district, "cause": cause, "updated_by": user.get("username", "")})
                self.send_json(200, {"facility": facility, "region": region, "district": district,
                    "cause": cause, "updated_by": user.get("username", ""), "updated_at": updated_at})
            except (ValueError, json.JSONDecodeError) as exc:
                self.send_json(400, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
            return
        if path == "/api/actions":
            try:
                size = int(self.headers.get("Content-Length", "0"))
                if size < 1 or size > 16 * 1024:
                    raise ValueError("Action update is empty or larger than 16 KB.")
                payload = json.loads(self.rfile.read(size))
                if not isinstance(payload, dict):
                    raise ValueError("Action update must be a JSON object.")
                self.ensure_facility_scope(user, payload.get("region", ""), payload.get("district", ""), payload.get("facility", ""), "capture")
                self.send_json(200, update_followup_action(payload))
            except PermissionError as exc:
                self.send_json(403, {"error": str(exc)})
            except (ValueError, json.JSONDecodeError) as exc:
                self.send_json(400, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
            return
        if path not in ("/api/upload", "/api/upload/preview"):
            self.send_error(404)
            return
        try:
            self.require_superuser(user)
            filename, content, start, end, records, metadata = self.workbook_upload()
            source_hash = hashlib.sha256(content).hexdigest()
            quality = import_quality(records, metadata)
            if path == "/api/upload/preview":
                existing = existing_report_preview(end, records, source_hash)
                overlaps = overlapping_reports(start, end)
                warnings = []
                if quality["unknown_statuses"]:
                    warnings.append(f"{quality['unknown_statuses']:,} rows have an unrecognized status label.")
                if quality["duplicate_rows"]:
                    warnings.append(f"{quality['duplicate_rows']:,} extra rows share facility-and-location identities. Exact duplicates are excluded from analysis; other ambiguous rows remain in totals but are excluded from history matching.")
                if existing:
                    warnings.append("A report for this reporting end date already exists.")
                self.send_json(200, {"filename": filename, "start": start, "end": end, "window": f"{start} to {end}",
                                     "quality": quality, "existing": existing, "overlaps": overlaps,
                                     "source_sha256": source_hash, "warnings": warnings})
                return
            replace = parse_qs(urlparse(self.path).query).get("replace", ["0"])[0] == "1"
            report_id = save_report(filename, start, end, records, replace=replace, source_hash=source_hash,
                        quality=quality, period_source=metadata["period_source"], source_content=content)
            sync_org_units()
            multipart_fields = getattr(self, "upload_fields", {})
            self.send_json(200, report_data())
        except ReportConflict as exc:
            self.send_json(409, {"error": "A report already exists for this reporting window.",
                                 "existing": {"name": exc.report["name"], "window": exc.report["window"]}})
        except PermissionError as exc:
            self.send_json(403, {"error": str(exc)})
        except (StopIteration, ValueError, zipfile.BadZipFile, ET.ParseError, KeyError) as exc:
            self.send_json(400, {"error": str(exc) or "No Excel file was attached."})

    def log_message(self, fmt, *args):
        print(f"{self.address_string()} - {fmt % args}")


if __name__ == "__main__":
    init_db()
    seed_database()
    sync_report_files()
    sync_report_sources()
    sync_master_facilities()
    sync_org_units()
    mode = "PostgreSQL" if DATABASE_URL else f"local SQLite preview ({PREVIEW_DB.relative_to(ROOT)})"
    print(f"StatGate running at http://127.0.0.1:{PORT} ({mode})")
    ThreadingHTTPServer(("127.0.0.1", PORT), Handler).serve_forever()
