"""StatGate: Python/PostgreSQL dashboard for eRegister Excel reports."""
from __future__ import annotations

import gzip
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

from debrief import make_debrief, summary as debrief_summary
from facility_map import (
    MASTER_FACILITY_FILE,
    build_facility_map,
    load_master_facilities,
    match_eregister_facilities,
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
        return psycopg.connect(DATABASE_URL, row_factory=dict_row)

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


def init_db():
    with db() as con:
        id_type = "BIGSERIAL PRIMARY KEY" if DATABASE_URL else "INTEGER PRIMARY KEY AUTOINCREMENT"
        report_id_type = "BIGINT" if DATABASE_URL else "INTEGER"
        marker = "%s" if DATABASE_URL else "?"
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_reports (
          id {id_type}, name TEXT NOT NULL, window TEXT NOT NULL,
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
        con.execute("CREATE INDEX IF NOT EXISTS statgate_facility_rows_region_idx ON statgate_facility_rows(report_id, region)")
        con.execute("CREATE INDEX IF NOT EXISTS statgate_facility_rows_district_idx ON statgate_facility_rows(report_id, district)")
        quality_columns_added = ensure_facility_row_columns(con)
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_targets (
          key TEXT NOT NULL, value REAL NOT NULL, updated_at TEXT NOT NULL,
          PRIMARY KEY(key))""")
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_followup_actions (
          identity_key TEXT PRIMARY KEY, facility TEXT NOT NULL, region TEXT NOT NULL, district TEXT NOT NULL,
          assigned_to TEXT NOT NULL DEFAULT '', due_date TEXT, barrier TEXT NOT NULL DEFAULT '', note TEXT NOT NULL DEFAULT '',
          state TEXT NOT NULL DEFAULT 'Open', updated_at TEXT NOT NULL)""")
        ensure_followup_action_columns(con)
        con.execute(f"""CREATE TABLE IF NOT EXISTS statgate_audit_log (
          id {id_type}, event_type TEXT NOT NULL, entity TEXT NOT NULL,
          occurred_at TEXT NOT NULL, detail_json TEXT NOT NULL DEFAULT '{{}}')""")
        con.execute("CREATE INDEX IF NOT EXISTS statgate_audit_log_time_idx ON statgate_audit_log(occurred_at)")
        init_access_schema(con, id_type, report_id_type)
        existing_target = con.execute("SELECT 1 FROM statgate_targets WHERE key='daily_recording_rate_target'").fetchone()
        if not existing_target:
            con.execute(f"INSERT INTO statgate_targets (key, value, updated_at) VALUES ({marker}, {marker}, {marker})",
                        ("daily_recording_rate_target", 0.8, datetime.now().astimezone().isoformat(timespec="seconds")))
        legacy_rows_migrated = migrate_legacy_facility_rows(con)
        if quality_columns_added or legacy_rows_migrated:
            classify_existing_rows(con)
    sync_org_units()


ROLE_NAMES = ("Superuser", "Regional Team Lead", "Partner", "Report Uploader", "Debrief Viewer")


def init_access_schema(con, id_type, report_id_type):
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
    con.execute("CREATE TABLE IF NOT EXISTS statgate_report_permissions (report_id BIGINT NOT NULL, permission_type TEXT NOT NULL, permission_value TEXT NOT NULL, PRIMARY KEY(report_id,permission_type,permission_value), FOREIGN KEY(report_id) REFERENCES statgate_reports(id) ON DELETE CASCADE)")
    for name in ROLE_NAMES:
        con.execute(f"INSERT INTO statgate_roles(id,name) VALUES({marker},{marker}) ON CONFLICT(id) DO NOTHING", (name.casefold().replace(" ", "_"), name))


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
        rows = latest_facility_data().get("rows", [])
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
    allowed = effective_scope_names(user, scope)
    if allowed is None:
        return list(rows)
    return [row for row in rows if any(
        (region == str(row.get("region") or "").casefold()
         and (not district or district == str(row.get("district") or "").casefold())
         and (not facility or facility == str(row.get("facility") or "").casefold()))
        for region, district, facility in allowed)]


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
    return token, user


def create_or_update_user(payload, actor):
    username = str(payload.get("username", "")).strip().casefold()
    first, last = str(payload.get("first_name", "")).strip(), str(payload.get("last_name", "")).strip()
    if not re.fullmatch(r"[a-z0-9_.-]{3,80}", username):
        raise ValueError("Username must be 3 to 80 letters, numbers, dots, underscores, or hyphens.")
    if not first or not last:
        raise ValueError("First and last name are required.")
    roles = list(dict.fromkeys(payload.get("roles") or ["Partner"]))
    valid_roles = set(ROLE_NAMES)
    if any(role not in valid_roles for role in roles):
        raise ValueError("Choose valid user roles.")
    actor_super = "Superuser" in actor.get("roles", [])
    if not actor_super and (roles != ["Partner"] and set(roles) != {"Partner"}):
        raise PermissionError("Regional Team Leads may only create and manage Partner accounts.")
    if not actor_super and any(role in ("Superuser", "Regional Team Lead") for role in roles):
        raise PermissionError("You do not have permission to assign privileged roles.")
    scopes = payload.get("scopes") if isinstance(payload.get("scopes"), dict) else {}
    groups = payload.get("groups") if isinstance(payload.get("groups"), list) else []
    requested_ids = set(scopes.get("output", []))
    if not actor_super:
        actor_scope = effective_scope_names(actor, "output") or set()
        requested_scope = effective_scope_names({"roles": [], "scopes": {"output": list(requested_ids)}}, "output") or set()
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
                actor_scope = effective_scope_names(actor, "output") or set()
                prior_scope = effective_scope_names({"roles": [], "scopes": {"output": old_scope_ids}}, "output") or set()
                if any(not any(ar == r and (not ad or ad == d) and (not af or af == f) for ar, ad, af in actor_scope) for r, d, f in prior_scope):
                    raise PermissionError("This Partner account is outside your assigned scope.")
            if not actor_super and payload.get("disabled") and existing_id == actor.get("id"):
                raise PermissionError("You cannot disable your own account.")
            if actor_super and existing_id == actor.get("id") and ("Superuser" not in roles or payload.get("disabled")):
                raise ValueError("Keep your own Superuser access active to avoid locking the system.")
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
            users = [row for row in users if "Partner" in _user_roles(con, row["id"]) and row["id"] != actor.get("id")]
        return [_serialize_user(con, row) for row in users]


def user_groups_data():
    with db() as con:
        return [dict(r) for r in con.execute("SELECT id,name,description FROM statgate_user_groups ORDER BY name")]


def visible_report_ids(user):
    marker = "%s" if DATABASE_URL else "?"
    roles = set(user.get("roles", [])); groups = set(user.get("groups", []))
    allowed = effective_scope_names(user, "output")
    with db() as con:
        reports = [r["id"] for r in con.execute("SELECT id FROM statgate_reports")]
        perms = {}
        for r in con.execute("SELECT report_id,permission_type,permission_value FROM statgate_report_permissions"):
            perms.setdefault(r["report_id"], []).append((r["permission_type"], r["permission_value"]))
    result = set()
    for rid in reports:
        rules = perms.get(rid, [])
        if not rules:
            result.add(rid); continue
        ok = False
        for kind, val in rules:
            if kind == "role" and val in roles: ok = True
            elif kind == "group" and val in groups: ok = True
            elif kind == "region" and (allowed is None or any(region == val.casefold() for region, _, _ in allowed)): ok = True
        if ok: result.add(rid)
    return result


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
                quality=None, period_source="Unknown"):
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
        con.execute(f"DELETE FROM statgate_reports WHERE window_end={marker}", (end,))
        query = f"INSERT INTO statgate_reports(name,window,window_end,uploaded_at,facilities,active,recording,flagged,coverage,source_sha256,period_source,quality_json) VALUES({','.join([marker] * 12)})"
        if DATABASE_URL:
            query += " RETURNING id"
        cur = con.execute(query, (name, window, end, datetime.now().astimezone().isoformat(timespec="seconds"),
                                  len(analysis_records), active, recording, flagged,
                                  recording / len(analysis_records) if analysis_records else 0, source_hash,
                                  period_source, json.dumps(quality or {}, ensure_ascii=False)))
        report_id = cur.fetchone()["id"] if DATABASE_URL else cur.lastrowid
        values = []
        for fallback_row, r in enumerate(records, 1):
            values.append(tuple(report_id if column == "report_id" else (r.get(column) if column != "source_row" else r.get("source_row", fallback_row))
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
        values.append(tuple(report_id if column == "report_id" else (
            row.get(column) if column != "source_row" else row.get("source_row", fallback_row))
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
            "SELECT id, window, window_end FROM statgate_reports ORDER BY window_end DESC, id DESC LIMIT 1").fetchone()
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
             json.dumps({"region": region, "district": district, "assigned_to": fields["assigned_to"],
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
            f"SELECT id, name, window, window_end FROM statgate_reports WHERE window_end<>{marker} ORDER BY window_end",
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
            "SELECT id, name, window, window_end FROM statgate_reports ORDER BY window_end, id")]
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
                    quality=quality, period_source=metadata["period_source"])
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
        allowed = effective_scope_names(user, scope_type)
        if allowed is None:
            return
        region_key, district_key = str(region).casefold(), str(district).casefold()
        if district_key:
            permitted = any(r == region_key and (not d or d == district_key) for r, d, _ in allowed)
        else:
            permitted = any(r == region_key and not d and not f for r, d, f in allowed)
        if not permitted:
            raise PermissionError("That region or district is outside your assigned data-output scope.")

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
                         "flagged": metric["flagged"], "median_rate": metric["median_rate"], "clients_total": metric["clients"]})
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
                scopes = effective_scope_names(user, "output")
                assigned_regions = sorted({r.title() for r, _, _ in scopes}) if scopes is not None else []
                user["scope_label"] = "Uganda / National" if scopes is None else "Uganda / " + (", ".join(assigned_regions) + (" Region" if len(assigned_regions) == 1 else "") if assigned_regions else "No assigned scope")
            self.send_json(200, {"authenticated": bool(user), "setup_required": needs_setup,
                                 "user": user, "can_admin": self.user_can_admin(user),
                                 "is_superuser": bool(user and "Superuser" in user.get("roles", []))})
            return
        user = self.auth_user() if path.startswith("/api/") else None
        public_paths = {"/api/login", "/api/setup", "/api/logout"}
        if path.startswith("/api/") and path not in public_paths and not user:
            self.send_json(401, {"error": "Sign in to access StatGate."}); return
        if path.startswith("/api/admin/") and not self.user_can_admin(user):
            self.send_json(403, {"error": "You do not have access to user administration."}); return
        if path == "/api/admin/users":
            self.send_json(200, {"users": admin_users(user), "roles": list(ROLE_NAMES), "groups": user_groups_data()})
        elif path == "/api/admin/org-units":
            with db() as con:
                units = [dict(row) for row in con.execute("SELECT id,unit_type,name,region,district,facility,parent_id,unit_level FROM statgate_org_units ORDER BY unit_level,region,district,facility")]
            self.send_json(200, {"units": units})
        elif path == "/api/admin/groups":
            self.send_json(200, {"groups": user_groups_data()})
        elif path == "/api/admin/audit":
            self.send_json(200, audit_history() if "Superuser" in user.get("roles", []) else {"events": []})
        elif path == "/api/quality-history":
            try:
                self.send_json(200, quality_history_data())
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/data":
            self.send_json(200, self.scoped_report_data(user))
        elif path == "/api/facilities":
            data = latest_facility_data(); data["rows"] = scope_rows(data.get("rows", []), user)
            self.send_json(200, data)
        elif path in ("/api/facility-map", "/api/facility-map/unmatched.csv"):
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
                data = latest_facility_data()
                rows = scope_rows(data.get("rows", []), user)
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
                    load_master_facilities(MASTER_FACILITY_FILE))
                if path.endswith(".csv"):
                    self.send_bytes(
                        200,
                        unresolved_facilities_csv(unresolved),
                        "text/csv; charset=utf-8",
                        download_name=f"statgate-unmapped-eregister-facilities-{data.get('window_end') or 'latest'}.csv",
                    )
                else:
                    map_query = urlencode({key: value for key, value in
                                           (("region", region), ("district", district), ("status", status))
                                           if value})
                    unresolved_url = "/api/facility-map/unmatched.csv"
                    if map_query:
                        unresolved_url += "?" + map_query
                    content = build_facility_map(
                        points, counts, data.get("window") or "", unresolved_url)
                    self.send_bytes(200, content, "text/html; charset=utf-8")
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
                data = latest_facility_data(); data["rows"] = scope_rows(data.get("rows", []), user)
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
                self.send_json(200, audit_history() if "Superuser" in user.get("roles", []) else {"events": []})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
        elif path == "/api/debrief/options":
            try:
                visible = visible_report_ids(user)
                bundles = [b for b in debrief_bundles() if b["report"]["id"] in visible]
                bundles = [{**b, "rows": scope_rows(b["rows"], user)} for b in bundles]
                rows = bundles[-1]["rows"] if bundles else []
                regions = sorted({str(r["region"]) for r in rows if r.get("region")})
                districts = sorted({(str(r["region"]), str(r["district"])) for r in rows if r.get("district")})
                self.send_json(200, {"window": bundles[-1]["report"]["window"] if bundles else "", "regions": regions,
                                     "districts": [{"region": r, "district": d} for r, d in districts]})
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
                elif effective_scope_names(user, "output") is not None:
                    raise PermissionError("Choose a region within your assigned scope.")
                self.send_json(200, performance_trend_data(region, district))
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
                self.send_json(200, facility_heatmap_data(region, district))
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
                if level == "district" and "Partner" in user.get("roles", []) and "Debrief Viewer" not in user.get("roles", []) and "Superuser" not in user.get("roles", []):
                    raise PermissionError("A Debrief Viewer role is required to download presentations.")
                comparison_scoped, scoped, national_rows = scoped_debrief_data(
                    region, district if level == "district" else "")
                allowed_ids = visible_report_ids(user)
                comparison_scoped = [b for b in comparison_scoped if b["report"]["id"] in allowed_ids]
                scoped = [b for b in scoped if b["report"]["id"] in allowed_ids]
                comparison_scoped = [{**b, "rows": scope_rows(b["rows"], user)} for b in comparison_scoped]
                scoped = [{**b, "rows": scope_rows(b["rows"], user)} for b in scoped]
                national_rows = scope_rows(national_rows, user)
                if not scoped or not scoped[-1]["rows"]:
                    raise ValueError("No data is available for that region or district.")
                deck = make_debrief(level, region, district, scoped, national_rows,
                                    ROOT / "frontend" / "assets" / "statgate-logo.png",
                                    float(get_targets().get("daily_recording_rate_target", 0.8)),
                                    heatmap_bundles=scoped,
                                    comparison_bundles=comparison_scoped,
                                    followups=followup_data().get("facilities", []))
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
                if "Partner" in user.get("roles", []) and "Debrief Viewer" not in user.get("roles", []) and "Superuser" not in user.get("roles", []):
                    raise PermissionError("A Debrief Viewer role is required to download presentations.")
                comparison_scoped, scoped, national_rows = scoped_debrief_data(
                    region, district if level == "district" else "")
                allowed_ids = visible_report_ids(user)
                comparison_scoped = [b for b in comparison_scoped if b["report"]["id"] in allowed_ids]
                scoped = [b for b in scoped if b["report"]["id"] in allowed_ids]
                comparison_scoped = [{**b, "rows": scope_rows(b["rows"], user)} for b in comparison_scoped]
                scoped = [{**b, "rows": scope_rows(b["rows"], user)} for b in scoped]
                national_rows = scope_rows(national_rows, user)
                latest = scoped[-1]["rows"] if scoped else []
                if not latest:
                    raise ValueError("No data is available for that region or district.")
                content = make_debrief(level, region, district, scoped, national_rows,
                                       ROOT / "frontend" / "assets" / "statgate-logo.png",
                                       float(get_targets().get("daily_recording_rate_target", 0.8)),
                                       heatmap_bundles=scoped,
                                       comparison_bundles=comparison_scoped,
                                       followups=followup_data().get("facilities", []))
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
        elif path == "/" or path == "/index.html":
            page = (ROOT / "frontend" / "index.html").read_bytes()
            page = page.replace(b"</body>", b'<script src="/enhancements.js"></script><script src="/access.js"></script></body>')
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
                with db() as con:
                    con.execute(f"DELETE FROM statgate_sessions WHERE token_hash={marker}", (hashlib.sha256(cookie["statgate_session"].value.encode()).hexdigest(),))
            self.send_json(200, {"ok": True}, {"Set-Cookie": "statgate_session=; HttpOnly; SameSite=Strict; Path=/; Max-Age=0"})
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
                report_id = int(path.split("/")[4]); payload = self.read_json(32 * 1024)
                rules = []
                for role in payload.get("roles", []):
                    if role in ROLE_NAMES: rules.append(("role", role))
                for group in payload.get("groups", []): rules.append(("group", str(group)))
                for region in payload.get("regions", []): rules.append(("region", str(region)))
                marker = "%s" if DATABASE_URL else "?"
                with db() as con:
                    con.execute(f"DELETE FROM statgate_report_permissions WHERE report_id={marker}", (report_id,))
                    for kind, value in rules:
                        con.execute(f"INSERT INTO statgate_report_permissions(report_id,permission_type,permission_value) VALUES({','.join([marker]*3)})", (report_id, kind, value))
                self.send_json(200, {"ok": True})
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
            except (ValueError, json.JSONDecodeError) as exc:
                self.send_json(400, {"error": str(exc)})
            except Exception as exc:
                self.send_json(500, {"error": str(exc)})
            return
        if path == "/api/actions":
            try:
                if "Partner" in user.get("roles", []) and "Superuser" not in user.get("roles", []):
                    raise PermissionError("Partner accounts have read-only access.")
                size = int(self.headers.get("Content-Length", "0"))
                if size < 1 or size > 16 * 1024:
                    raise ValueError("Action update is empty or larger than 16 KB.")
                payload = json.loads(self.rfile.read(size))
                if not isinstance(payload, dict):
                    raise ValueError("Action update must be a JSON object.")
                self.ensure_region_scope(user, payload.get("region", ""), payload.get("district", ""), "capture")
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
                        quality=quality, period_source=metadata["period_source"])
            sync_org_units()
            multipart_fields = getattr(self, "upload_fields", {})
            if multipart_fields:
                marker = "%s" if DATABASE_URL else "?"
                with db() as con:
                    con.execute(f"DELETE FROM statgate_report_permissions WHERE report_id={marker}", (report_id,))
                    for role in multipart_fields.get("roles", []):
                        if role in ROLE_NAMES:
                            con.execute(f"INSERT INTO statgate_report_permissions(report_id,permission_type,permission_value) VALUES({','.join([marker]*3)})", (report_id, "role", role))
                    for region in multipart_fields.get("regions", []):
                        con.execute(f"INSERT INTO statgate_report_permissions(report_id,permission_type,permission_value) VALUES({','.join([marker]*3)})", (report_id, "region", region))
                    for group in multipart_fields.get("groups", []):
                        con.execute(f"INSERT INTO statgate_report_permissions(report_id,permission_type,permission_value) VALUES({','.join([marker]*3)})", (report_id, "group", group))
            self.send_json(200, report_data())
        except ReportConflict as exc:
            self.send_json(409, {"error": "A report already exists for this reporting window.",
                                 "existing": {"name": exc.report["name"], "window": exc.report["window"]}})
        except (StopIteration, ValueError, zipfile.BadZipFile, ET.ParseError, KeyError) as exc:
            self.send_json(400, {"error": str(exc) or "No Excel file was attached."})

    def log_message(self, fmt, *args):
        print(f"{self.address_string()} - {fmt % args}")


if __name__ == "__main__":
    init_db()
    seed_database()
    sync_org_units()
    mode = "PostgreSQL" if DATABASE_URL else f"local SQLite preview ({PREVIEW_DB.relative_to(ROOT)})"
    print(f"StatGate running at http://127.0.0.1:{PORT} ({mode})")
    ThreadingHTTPServer(("127.0.0.1", PORT), Handler).serve_forever()
