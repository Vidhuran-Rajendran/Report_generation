"""
extract_weekly_data.py

Extracts:
1. Previous fully completed Monday-to-Sunday week from SQLite.
2. Quarter-to-report-week JobSimManagerStat totals grouped by project,
   domain, and week.
3. CAE worksheet rows from the adherence workbook.

The script always writes weekly_data.json into the current working directory,
so the existing pipeline output-folder logic remains supported.
"""

import json
import sqlite3
import re
import os
import csv
from urllib.parse import quote
import requests
from datetime import datetime, timedelta, time
from pathlib import Path

import pandas as pd


# ==========================================================
# CONFIGURATION
# ==========================================================

DB_PATH = r"\\10.204.74.174\database\simmanager.db"
OUTPUT_PATH = Path("weekly_data.json")
APPLICABLE_JSON_PATH = Path("applicable_dvp_catalog.json")
APPLICABLE_CSV_PATH = Path("applicable_dvp_catalog.csv")
APPLICABLE_SCOPE_PATH = Path(os.getenv("APPLICABLE_SCOPE_FILE", "applicable_project_scope.json"))
SIMMANAGER_BASE_URL = os.getenv("SIMMANAGER_BASE_URL", "https://simprodlb.mahindra.com:8443/SimManager").rstrip("/")
ENV_PATH = Path(__file__).resolve().with_name(".env")

def load_local_env(env_path=ENV_PATH):
    """Load KEY=VALUE entries from .env without adding a dependency."""
    if not env_path.exists():
        return False
    for raw_line in env_path.read_text(encoding="utf-8-sig").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value
    return True

load_local_env()
SIMMANAGER_BASE_URL = os.getenv("SIMMANAGER_BASE_URL", SIMMANAGER_BASE_URL).rstrip("/")
EXCEL_PATH = Path(
    r"\\10.204.74.174\database\Overall_adherence_Aug31_3PM.xlsx"
)
EXCEL_SHEET_NAME = "CAE"

MAX_ROWS_PER_TABLE = 20000
MAX_EXCEL_ROWS = 20000

TABLES = {
    "JobClusterStat": {
        "table_name": "JobClusterStat",
        "date_column": "ActualStartTime",
    },
    "JobSimManagerStat": {
        "table_name": "JobSimManagerStat",
        "date_column": "SMStartTime",
    },
    "dvpData": {
        "table_name": "dvpData",
        "date_column": "releasedDate",
    },
}



# ==========================================================
# SIMMANAGER APPLICABLE DVP EXTRACTION
# ==========================================================
VARIANT_FIELDS = ("variantResolved", "variant", "Variant", "variantCode", "vehicleVariant")
PATH_FIELDS = ("dvpProject", "dvpPoject", "DVPProject", "projectPath", "folderPath")
NAME_FIELDS = ("name", "dvpName", "dvpItemName", "DVPName", "DVPItemName")

def normalize_variant(value, project_code=""):
    text = re.sub(r"[^A-Z0-9]+", "_", str(value or "").strip().upper()).strip("_")
    project = _normalize_project_value(project_code)
    for prefix in sorted({project, project[2:] if project.startswith("RD") else project}, key=len, reverse=True):
        if prefix and text.startswith(prefix + "_"):
            text = text[len(prefix)+1:]
    return "" if text in {"", "UNKNOWN", "NOTAVAILABLE", "NOT_AVAILABLE", "UNSPECIFIED"} else text

def resolve_variant_from_record(record, project_code=""):
    for field in VARIANT_FIELDS:
        value = normalize_variant(record.get(field), project_code)
        if value:
            return value
    for field in PATH_FIELDS:
        path = str(record.get(field) or "").replace("\\", "/").strip("/")
        if not path:
            continue
        parts = [part for part in path.split("/") if part]
        project = _normalize_project_value(project_code)
        for index, part in enumerate(parts):
            if _normalize_project_value(part) == project and index + 1 < len(parts):
                return normalize_variant(parts[index + 1], project_code)
    return ""

def stable_applicable_identity(value):
    text = str(value or "").strip().upper()
    text = re.sub(r"/R\d{1,4}(?=[\-_/\s]|$)", "", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip(" /-_")

def _walk_json(value):
    if isinstance(value, dict):
        yield value
        for child in value.values():
            yield from _walk_json(child)
    elif isinstance(value, list):
        for child in value:
            yield from _walk_json(child)

def load_applicable_scope(weekly_job_df, weekly_dvp_df, latest_dvp_df=None):
    scope = []
    if APPLICABLE_SCOPE_PATH.exists():
        raw = json.loads(APPLICABLE_SCOPE_PATH.read_text(encoding="utf-8"))
        scope.extend(raw.get("scope", raw) if isinstance(raw, dict) else raw)
    for df in (weekly_job_df, weekly_dvp_df, latest_dvp_df):
        if df is None or df.empty:
            continue
        for row in df.to_dict("records"):
            path = next((str(row.get(field) or "").strip() for field in PATH_FIELDS if str(row.get(field) or "").strip()), "")
            if not path:
                continue
            project = resolve_dvp_project(row) or _normalize_project_value(row.get("projectCodeFinal") or row.get("projectCode"))
            variant = resolve_variant_from_record(row, project)
            domain = normalize_domain_key(row.get("domain") or row.get("Domain"))
            if project and domain:
                scope.append({"domain": domain, "projectCode": project, "variant": variant or "NotAvailable", "projectPath": path})
    unique = {}
    for item in scope:
        path = str(item.get("projectPath") or item.get("path") or "").strip()
        project = _normalize_project_value(item.get("projectCode") or item.get("project"))
        variant = normalize_variant(item.get("variant"), project)
        domain = normalize_domain_key(item.get("domain"))
        if path and project and domain:
            variant = variant or "NotAvailable"
            unique[(domain, project, variant)] = {"domain": domain, "projectCode": project, "variant": variant, "projectPath": path}
    result = list(unique.values())
    counts = {}
    for item in result:
        counts[item["domain"]] = counts.get(item["domain"], 0) + 1
    print(f"[applicable-scope] units={len(result)} by_domain={counts}")
    return result

def simmanager_login():
    username = os.getenv("SIMMANAGER_USERNAME")
    password = os.getenv("SIMMANAGER_PASSWORD")
    if not username or not password:
        raise RuntimeError(
            "SimManager credentials were not found. Create a .env file beside "
            "extract_weekly_data.py containing SIMMANAGER_USERNAME and "
            "SIMMANAGER_PASSWORD, or set those Windows environment variables."
        )
    session = requests.Session()
    verify_tls = os.getenv("SIMMANAGER_VERIFY_TLS", "true").strip().lower() not in {"0", "false", "no"}
    response = session.get(
        f"{SIMMANAGER_BASE_URL}/servlet/rest/login",
        params={"user": username, "passwd": password, "client": "smclient_V1"},
        timeout=30,
        verify=verify_tls,
    )
    response.raise_for_status()
    return session

def fetch_applicable_response(session, project_path):
    expr = f"[project.name=='{project_path}' && MM_applicability=='true'].dvpItem:DVPItem.[dvpParent.type.name=='System']"
    url = f"{SIMMANAGER_BASE_URL}/servlet/rest/query?type=DVP&expr={quote(expr, safe='')}&format=json&pageSize=1000"
    verify_tls = os.getenv("SIMMANAGER_VERIFY_TLS", "true").strip().lower() not in {"0", "false", "no"}
    response = session.get(url, timeout=300, verify=verify_tls)
    response.raise_for_status()
    return response.json()

def normalize_applicable_response(response, scope_item):
    rows = []
    seen = set()
    objects = response.get("objects", []) if isinstance(response, dict) else []
    if objects:
        for obj in objects:
            attrs = obj.get("attrs", {}) if isinstance(obj, dict) else {}
            name = ""
            for field in NAME_FIELDS:
                val = attrs.get(field, {})
                text = str(val.get("text") if isinstance(val, dict) else val or "").strip()
                if text:
                    name = text
                    break
            if not name:
                continue
            identity = stable_applicable_identity(name)
            if not identity or identity in seen:
                continue
            seen.add(identity)
            sys_val = next((attrs.get(k) for k in ("systemName", "owningSystem", "system", "subsystem", "parentName", "dvpParentName") if attrs.get(k) not in (None, "", {})), {})
            sys_name = str(sys_val.get("text") if isinstance(sys_val, dict) else sys_val or "").strip()
            rows.append({
                "domainResolved": scope_item["domain"],
                "projectCodeResolved": scope_item["projectCode"],
                "variantResolved": scope_item["variant"],
                "projectPath": scope_item["projectPath"],
                "applicableDvpIdentity": identity,
                "applicableDvpName": name,
                "systemName": sys_name,
                "sourceObjectId": str(obj.get("oid") or "").strip(),
            })
    else:
        for item in _walk_json(response):
            name = next((str(item.get(field) or "").strip() for field in NAME_FIELDS if str(item.get(field) or "").strip()), "")
            if not name:
                continue
            identity = stable_applicable_identity(name)
            if not identity or identity in seen:
                continue
            seen.add(identity)
            rows.append({
                "domainResolved": scope_item["domain"],
                "projectCodeResolved": scope_item["projectCode"],
                "variantResolved": scope_item["variant"],
                "projectPath": scope_item["projectPath"],
                "applicableDvpIdentity": identity,
                "applicableDvpName": name,
                "systemName": str(item.get("systemName") or item.get("parentName") or item.get("dvpParentName") or "").strip(),
                "sourceObjectId": str(item.get("objectId") or item.get("id") or "").strip(),
            })
    return rows

def extract_applicable_catalog(scope):
    if not scope:
        return {"rows": [], "summary_by_variant": [], "warnings": ["No applicable project paths found. Provide applicable_project_scope.json."]}
    session = simmanager_login()
    all_rows, warnings = [], []
    try:
        for unit in scope:
            try:
                rows = normalize_applicable_response(fetch_applicable_response(session, unit["projectPath"]), unit)
                all_rows.extend(rows)
                print(f"[applicable] {unit['projectCode']} / {unit['variant']} / {unit['domain']}: {len(rows)} unique DVPs")
            except Exception as exc:
                warnings.append(f"{unit['projectCode']} | {unit['variant']} | {unit['domain']}: {exc}")
    finally:
        session.close()
    summary = []
    grouped = {}
    for row in all_rows:
        key = (row["domainResolved"], row["projectCodeResolved"], row["variantResolved"])
        grouped.setdefault(key, set()).add(row["applicableDvpIdentity"])
    for (domain, project, variant), identities in sorted(grouped.items()):
        summary.append({"domainResolved": domain, "projectCodeResolved": project, "variantResolved": variant, "applicableDvpCount": len(identities)})
    return {"generated_at": datetime.now().isoformat(), "rows": all_rows, "summary_by_variant": summary, "warnings": warnings}

def _dvp_code_identity(value):
    """Prefer the structured DVP code; tolerate description/name changes."""
    text = stable_applicable_identity(value)
    match = re.search(r"(?:RD)?[A-Z0-9_]+-D-\d{4}-\d{3}", text, re.I)
    return match.group(0).upper() if match else text


def _row_revision(row):
    explicit = row.get("revision") or row.get("Revision") or row.get("dvpRevision")
    match = re.search(r"R?(\d{1,4})", str(explicit or ""), re.I)
    if match:
        return int(match.group(1))
    return extract_revision_for_extract(row.get("dvpName") or row.get("dvpItemName") or row.get("dvpReference")) or -1


def _date_rank(row):
    value = row.get("releasedDate") or row.get("releaseDate") or row.get("ReleaseDate") or ""
    parsed = pd.to_datetime(value, errors="coerce")
    return "" if pd.isna(parsed) else parsed.isoformat()


def _canonical_variant(row, project, identity_to_variants=None):
    variant = resolve_variant_from_record(row, project)
    if variant:
        return variant
    code = _dvp_code_identity(row.get("dvpReference") or row.get("dvpItemName") or row.get("dvpName"))
    candidates = sorted((identity_to_variants or {}).get(code, set()))
    return candidates[0] if len(candidates) == 1 else "NotAvailable"


def compare_applicable_with_database(catalog, latest_df, weekly_job_df, weekly_dvp_df, week_start, week_end_exclusive):
    latest_rows = latest_df.to_dict("records") if latest_df is not None and not latest_df.empty else []
    release_rows = weekly_dvp_df.to_dict("records") if weekly_dvp_df is not None and not weekly_dvp_df.empty else []
    catalog_rows = catalog.get("rows", []) or []
    identity_to_variants = {}
    for app in catalog_rows:
        identity_to_variants.setdefault(_dvp_code_identity(app.get("applicableDvpIdentity")), set()).add(app.get("variantResolved") or "NotAvailable")

    # Latest DB snapshot: highest revision, date, then object ID.
    latest_index = {}
    for raw in latest_rows:
        project = _normalize_project_value(raw.get("projectCodeResolved") or resolve_dvp_project(raw))
        domain = normalize_domain_key(raw.get("domainResolved") or raw.get("domain"))
        identity = _dvp_code_identity(raw.get("stableDvpIdentity") or raw.get("dvpReference") or raw.get("dvpItemName") or raw.get("dvpName"))
        variant = _canonical_variant(raw, project, identity_to_variants)
        if not (project and domain and identity):
            continue
        rank = (_row_revision(raw), _date_rank(raw), str(raw.get("objectId") or raw.get("id") or ""))
        key = (domain, project, variant, identity)
        if key not in latest_index or rank > latest_index[key][0]:
            latest_index[key] = (rank, raw)

    # Weekly released data: dvpData only, one highest revision per stable identity.
    weekly_index = {}
    for raw in release_rows:
        project = _normalize_project_value(resolve_dvp_project(raw) or raw.get("projectCodeResolved") or raw.get("projectCodeFinal") or raw.get("projectCode"))
        domain = normalize_domain_key(raw.get("domainResolved") or raw.get("domain"))
        identity = _dvp_code_identity(raw.get("dvpReference") or raw.get("dvpItemName") or raw.get("dvpName"))
        variant = _canonical_variant(raw, project, identity_to_variants)
        if not (project and domain and identity):
            continue
        rank = (_row_revision(raw), _date_rank(raw), str(raw.get("objectId") or raw.get("id") or ""))
        key = (domain, project, variant, identity)
        if key not in weekly_index or rank > weekly_index[key][0]:
            weekly_index[key] = (rank, raw)

    comparison, summaries, grouped = [], [], {}
    for app in catalog_rows:
        grouped.setdefault((app["domainResolved"], app["projectCodeResolved"], app.get("variantResolved") or "NotAvailable"), []).append(app)
    for (domain, project, variant), applicable_rows in sorted(grouped.items()):
        counts = {"meeting":0, "not_meeting_internal":0, "not_meeting_performance":0, "unclassified":0, "not_initiated":0}
        matched_weekly = set()
        for app in applicable_rows:
            identity = _dvp_code_identity(app["applicableDvpIdentity"])
            db_entry = latest_index.get((domain, project, variant, identity)) or latest_index.get((domain, project, "NotAvailable", identity))
            weekly_entry = weekly_index.get((domain, project, variant, identity)) or weekly_index.get((domain, project, "NotAvailable", identity))
            db = db_entry[1] if db_entry else None
            weekly = weekly_entry[1] if weekly_entry else None
            status = "not_initiated" if not db else classify_status_for_extract(db.get("dvpStatus"))
            if status not in counts:
                status = "unclassified"
            counts[status] += 1
            if weekly:
                matched_weekly.add(identity)
            comparison.append({**app,
                "applicableDvpIdentity": identity,
                "foundInDatabase": bool(db),
                "latestDbDvpName": str((db or {}).get("dvpName") or (db or {}).get("dvpItemName") or ""),
                "latestRevision": _row_revision(db) if db else None,
                "latestLoop": str((db or {}).get("applicablePhase") or (db or {}).get("loopCode") or ""),
                "latestStatus": str((db or {}).get("dvpStatus") or ""),
                "weeklyExecuted": False,
                "weeklyReleased": bool(weekly),
                "weeklyRevision": _row_revision(weekly) if weekly else None,
                "weeklyStatus": str((weekly or {}).get("dvpStatus") or ""),
                "reportingState": status.upper(),
                "systemName": app.get("systemName") or str((db or {}).get("systemName") or (db or {}).get("owningSystem") or ""),
            })
        total = len({ _dvp_code_identity(r["applicableDvpIdentity"]) for r in applicable_rows })
        summaries.append({"domainResolved":domain, "projectCodeResolved":project, "variantResolved":variant,
            "applicableDvpCount":total, "completedDvpCount":total-counts["not_initiated"], **counts,
            "weeklyReleased":len(matched_weekly), "weeklyNotYetInitiated":max(total-len(matched_weekly),0)})
    catalog["rows"] = comparison
    catalog["comparison_rows"] = comparison
    catalog["summary_by_variant"] = summaries
    return catalog


def classify_status_for_extract(status):
    text = str(status or "").strip().upper()
    if "NOT MEETING INTERNAL" in text:
        return "not_meeting_internal"
    if "NOT MEETING PERFORMANCE" in text or text in {"FAILED", "CRITICAL", "BELOW TARGET"}:
        return "not_meeting_performance"
    if "PERFORMANCE MET" in text or text in {"MEETING", "MET", "PASS", "PASSED"}:
        return "meeting"
    if "NOT INITIATED" in text or "NOT YET INITIATED" in text:
        return "not_initiated"
    return "unclassified"


def extract_revision_for_extract(value):
    match = re.search(r"/R(\d{1,4})(?=[\-_/\s]|$)", str(value or ""), re.I)
    return int(match.group(1)) if match else None

def write_applicable_outputs(catalog):
    APPLICABLE_JSON_PATH.write_text(json.dumps(catalog,indent=2,default=str),encoding="utf-8")
    fields=["domainResolved","projectCodeResolved","variantResolved","projectPath","applicableDvpIdentity","applicableDvpName","systemName","foundInDatabase","latestDbDvpName","latestRevision","latestLoop","latestStatus","weeklyExecuted","weeklyReleased","reportingState"]
    with APPLICABLE_CSV_PATH.open("w",newline="",encoding="utf-8-sig") as handle:
        writer=csv.DictWriter(handle,fieldnames=fields,extrasaction="ignore"); writer.writeheader(); writer.writerows(catalog.get("comparison_rows",catalog.get("rows",[])))

# ==========================================================
# DATE HELPERS
# ==========================================================

def get_previous_completed_week_range(reference_datetime=None):
    """
    Return the previous fully completed Monday-to-Sunday reporting week.

    Returns:
        week_start: Monday 00:00:00
        week_end_exclusive: following Monday 00:00:00
        week_end_display: Sunday date

    The result stays unchanged no matter which day in the current week the
    pipeline is run.
    """
    reference_datetime = reference_datetime or datetime.now()
    today = reference_datetime.date()
    current_week_monday = today - timedelta(days=today.weekday())
    previous_week_monday = current_week_monday - timedelta(days=7)
    previous_week_sunday = current_week_monday - timedelta(days=1)

    week_start = datetime.combine(previous_week_monday, time.min)
    week_end_exclusive = datetime.combine(current_week_monday, time.min)
    return week_start, week_end_exclusive, previous_week_sunday


def get_reporting_quarter_range(week_end_display, week_end_exclusive):
    """Return quarter start and the report-safe exclusive end boundary."""
    start_month = ((week_end_display.month - 1) // 3) * 3 + 1
    quarter_start = datetime(week_end_display.year, start_month, 1)
    return quarter_start, week_end_exclusive


def build_week_label(week_start, week_end_display):
    """Return a compact filename label such as Sep_01_to_07_2026."""
    if week_start.year == week_end_display.year:
        if week_start.month == week_end_display.month:
            return (
                f"{week_start:%b_%d}_to_"
                f"{week_end_display:%d_%Y}"
            )
        return (
            f"{week_start:%b_%d}_to_"
            f"{week_end_display:%b_%d_%Y}"
        )
    return (
        f"{week_start:%b_%d_%Y}_to_"
        f"{week_end_display:%b_%d_%Y}"
    )


# ==========================================================
# GENERIC HELPERS
# ==========================================================

def safe_json_records(df):
    return json.loads(
        df.fillna("").astype(str).to_json(
            orient="records",
            date_format="iso",
        )
    )


def build_table_profile(df):
    profile = {
        "row_count": int(len(df)),
        "column_count": int(len(df.columns)),
        "columns": [],
        "dtypes": {},
        "missing_values": {},
        "unique_values": {},
    }
    for column in df.columns:
        name = str(column)
        profile["columns"].append(name)
        profile["dtypes"][name] = str(df[column].dtype)
        profile["missing_values"][name] = int(df[column].isna().sum())
        profile["unique_values"][name] = int(df[column].nunique(dropna=True))
    return profile


def table_payload(df, table_name, date_column, max_rows):
    limited = len(df) > max_rows
    output_df = df.head(max_rows).copy() if limited else df.copy()
    return {
        "table_name": table_name,
        "date_column": date_column,
        "row_count": int(len(df)),
        "row_limit_applied": limited,
        "rows_in_payload": int(len(output_df)),
        "profile": build_table_profile(df),
        "sample_rows": safe_json_records(df.head(50)),
        "rows": safe_json_records(output_df),
    }


def _normalize_project_value(value):
    """Return a normalized uppercase project code or an empty string."""
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip().upper()
    if not text or text.lower() in {"nan", "none", "null"}:
        return ""
    return text


def _get_columns_by_alias(df, aliases):
    """Find a DataFrame column using case-insensitive aliases."""
    if df is None or df.empty:
        return None
    lowered = {str(column).lower(): column for column in df.columns}
    for alias in aliases:
        column = lowered.get(str(alias).lower())
        if column is not None:
            return column
    return None


def normalize_domain_key(value):
    """Normalize only the three approved report domains."""
    key = re.sub(r"[^A-Z0-9]+", "_", str(value or "").strip().upper()).strip("_")
    aliases = {
        "CRASH": "CRASH_OCCUPANTSAFETY",
        "CRASH_OCCUPANT_SAFETY": "CRASH_OCCUPANTSAFETY",
        "CRASH_OCCUPANTSAFETY": "CRASH_OCCUPANTSAFETY",
        "AD_DURABILITY": "AD-DURABILITY",
        "AD_CFD": "AD-CFD",
        "CFD": "AD-CFD",
    }
    return aliases.get(key, key)


APPROVED_DOMAINS = {
    "CRASH_OCCUPANTSAFETY",
    "AD-DURABILITY",
    "AD-CFD",
}


def resolve_dvp_project(record, known_projects=None):
    """Resolve a dvpData row to a project code.

    dvpData has no projectCode column in the current database. The project is
    resolved from dvpItemName, dvpName, or the database field dvpPoject.
    """
    known_projects = {
        _normalize_project_value(project)
        for project in (known_projects or [])
        if _normalize_project_value(project)
    }

    explicit = _normalize_project_value(
        record.get("projectCodeResolved")
        or record.get("projectCodeFinal")
        or record.get("projectCode")
        or record.get("project")
    )
    if explicit:
        return explicit

    candidate_values = [
        record.get("dvpItemName"),
        record.get("dvpName"),
        record.get("dvpPoject"),
        record.get("dvpProject"),
    ]

    for project_code in sorted(known_projects, key=len, reverse=True):
        for value in candidate_values:
            text = str(value or "").strip().upper().replace("\\", "/")
            normalized_path = f"/{text.strip('/')}/"
            if text.startswith(project_code) or f"/{project_code}/" in normalized_path:
                return project_code

    for value in candidate_values:
        text = str(value or "").strip().upper().replace("\\", "/")
        match = re.search(r"(?:^|/)(RD[A-Z0-9]+)(?:[-_/]|$)", text)
        if match:
            return match.group(1)

    return ""


def build_weekly_project_scope(weekly_job_df, weekly_dvp_df):
    """Build domain-specific weekly project sets and their unique union.

    Inclusion rule: a weekly simulation job or a weekly released DVP result.
    A common project remains separate under each applicable domain.
    """
    projects_by_domain = {}

    if weekly_job_df is not None and not weekly_job_df.empty:
        project_column = _get_columns_by_alias(
            weekly_job_df,
            ["projectCodeFinal", "projectCode", "project_code", "Project"],
        )
        domain_column = _get_columns_by_alias(
            weekly_job_df,
            ["domain", "Domain", "department", "Department", "simulationDomain"],
        )
        if project_column is not None:
            for record in weekly_job_df.to_dict("records"):
                project_code = _normalize_project_value(record.get(project_column))
                domain_key = normalize_domain_key(
                    record.get(domain_column) if domain_column is not None else ""
                )
                if project_code and domain_key in APPROVED_DOMAINS:
                    projects_by_domain.setdefault(domain_key, set()).add(project_code)

    known_projects = (
        set().union(*projects_by_domain.values())
        if projects_by_domain
        else set()
    )

    if weekly_dvp_df is not None and not weekly_dvp_df.empty:
        for record in weekly_dvp_df.to_dict("records"):
            project_code = resolve_dvp_project(record, known_projects)
            domain_key = normalize_domain_key(record.get("domain"))
            if project_code and domain_key in APPROVED_DOMAINS:
                projects_by_domain.setdefault(domain_key, set()).add(project_code)
                known_projects.add(project_code)

    unique_projects = (
        set().union(*projects_by_domain.values())
        if projects_by_domain
        else set()
    )
    return projects_by_domain, unique_projects


def stable_dvp_identity(record):
    """Create the identity used to collapse repeated DVP releases."""
    identity = str(
        record.get("dvpItemName")
        or record.get("dvpName")
        or record.get("objectId")
        or ""
    ).strip().upper()
    return re.sub(r"/R\d{3,}$", "", identity)


def extract_latest_released_status(conn, week_end_exclusive, unique_projects):
    """Return one latest released assessment per project, domain, and DVP.

    Historical rows are read up to the report cutoff and filtered in Python,
    because dvpData does not contain a projectCode database column.
    """
    normalized_projects = {
        _normalize_project_value(project)
        for project in unique_projects
        if _normalize_project_value(project)
    }
    if not normalized_projects:
        return pd.DataFrame()

    columns = get_table_columns(conn, "dvpData")
    date_column = choose_column(
        columns,
        ["releasedDate", "releaseDate", "ReleaseDate"],
    )
    id_column = choose_column(columns, ["id", "ID", "objectId"])

    query = f"""
        SELECT *
        FROM dvpData
        WHERE datetime({date_column}) < datetime(?)
        ORDER BY datetime({date_column}), {id_column}
    """
    historical_df = pd.read_sql_query(
        query,
        conn,
        params=[week_end_exclusive.strftime("%Y-%m-%d %H:%M:%S")],
    )

    resolved_rows = []
    for record in historical_df.to_dict("records"):
        project_code = resolve_dvp_project(record, normalized_projects)
        domain_key = normalize_domain_key(record.get("domain"))
        if project_code not in normalized_projects:
            continue
        if domain_key not in APPROVED_DOMAINS:
            continue
        identity = stable_dvp_identity(record)
        if not identity:
            continue

        resolved_record = dict(record)
        resolved_record["projectCodeResolved"] = project_code
        resolved_record["domainResolved"] = domain_key
        resolved_record["stableDvpIdentity"] = identity
        resolved_rows.append(resolved_record)

    if not resolved_rows:
        return pd.DataFrame()

    latest_df = pd.DataFrame(resolved_rows)
    # "Latest" = HIGHEST REVISION NUMBER (R001, R002 ...), release date only breaks ties.
    latest_df["_rev_rank"] = latest_df.apply(_row_revision, axis=1)
    latest_df["_date_rank"] = pd.to_datetime(latest_df[date_column], errors="coerce")
    latest_df = latest_df.sort_values(
        ["_rev_rank", "_date_rank", id_column], kind="mergesort", na_position="first"
    )
    latest_df["_latest_key"] = (
        latest_df["projectCodeResolved"].astype(str)
        + "|"
        + latest_df["domainResolved"].astype(str)
        + "|"
        + latest_df["stableDvpIdentity"].astype(str)
    )
    latest_df = latest_df.drop_duplicates(
        subset=["_latest_key"],
        keep="last",
    )
    return latest_df.drop(columns=["_latest_key", "_rev_rank", "_date_rank"]).reset_index(drop=True)


def find_timesheet_file():
    if not EXCEL_PATH.is_file():
        raise FileNotFoundError(
            "Timesheet Excel file was not found.\n"
            f"Expected network location: {EXCEL_PATH}\n"
            "Check the filename, network access, and folder permission."
        )
    return EXCEL_PATH


def extract_table(conn, table_name, date_column, start, end):
    query = f"""
        SELECT *
        FROM {table_name}
        WHERE datetime({date_column}) >= datetime(?)
          AND datetime({date_column}) < datetime(?)
    """
    return pd.read_sql_query(
        query,
        conn,
        params=[
            start.strftime("%Y-%m-%d %H:%M:%S"),
            end.strftime("%Y-%m-%d %H:%M:%S"),
        ],
    )


def get_table_columns(conn, table_name):
    rows = conn.execute(f'PRAGMA table_info("{table_name}")').fetchall()
    return [str(row[1]) for row in rows]


def choose_column(columns, candidates):
    lookup = {column.lower(): column for column in columns}
    for candidate in candidates:
        if candidate.lower() in lookup:
            return lookup[candidate.lower()]
    raise KeyError(
        f"None of the expected columns {candidates} were found. "
        f"Available columns: {columns}"
    )


def extract_quarterly_job_summary(conn, start, end):
    """Aggregate quarterly rows in SQLite to keep weekly_data.json compact."""
    table_name = "JobSimManagerStat"
    columns = get_table_columns(conn, table_name)
    date_column = choose_column(columns, ["SMStartTime"])
    project_column = choose_column(
        columns,
        ["projectCodeFinal", "projectCode", "project_code", "Project"],
    )
    domain_column = choose_column(
        columns,
        ["domain", "Domain", "department", "Department", "simulationDomain"],
    )

    query = f"""
        SELECT
            {project_column} AS projectCode,
            {domain_column} AS domain,
            strftime('%Y-W%W', datetime({date_column})) AS year_week,
            MIN(datetime({date_column})) AS SMStartTime,
            COUNT(*) AS job_count
        FROM {table_name}
        WHERE datetime({date_column}) >= datetime(?)
          AND datetime({date_column}) < datetime(?)
        GROUP BY
            {project_column},
            {domain_column},
            strftime('%Y-W%W', datetime({date_column}))
        ORDER BY year_week, projectCode, domain
    """
    return pd.read_sql_query(
        query,
        conn,
        params=[
            start.strftime("%Y-%m-%d %H:%M:%S"),
            end.strftime("%Y-%m-%d %H:%M:%S"),
        ],
    )


def extract_cae_timesheet(excel_path):
    try:
        df = pd.read_excel(
            excel_path,
            sheet_name=EXCEL_SHEET_NAME,
            engine="openpyxl",
        )
    except ValueError as exc:
        workbook = pd.ExcelFile(excel_path, engine="openpyxl")
        raise ValueError(
            f"Worksheet '{EXCEL_SHEET_NAME}' was not found. "
            f"Available worksheets: {workbook.sheet_names}"
        ) from exc
    return df.dropna(axis=0, how="all").dropna(axis=1, how="all")


# ==========================================================
# MAIN EXTRACTION
# ==========================================================

def extract():
    week_start, week_end_exclusive, week_end_display = (
        get_previous_completed_week_range()
    )
    quarter_start, quarter_data_end_exclusive = get_reporting_quarter_range(
        week_end_display,
        week_end_exclusive,
    )
    week_label = build_week_label(week_start, week_end_display)
    excel_path = find_timesheet_file()

    print("Connecting to database...")
    print(f"[extract] Database: {DB_PATH}")
    print(
        f"[extract] Reporting week: {week_start:%Y-%m-%d} "
        f"to {week_end_display:%Y-%m-%d}"
    )
    print(
        f"[extract] Quarter-to-report-week: {quarter_start:%Y-%m-%d} "
        f"to {week_end_display:%Y-%m-%d}"
    )
    print(f"[extract] CAE timesheet: {excel_path}")
    print(f"[extract] Output: {OUTPUT_PATH.resolve()}")

    iso_year, iso_week, _ = week_start.isocalendar()
    payload = {
        "report_type": "Weekly Simulation Operations Report",
        "generated_at": datetime.now().isoformat(),
        "week_start": week_start.strftime("%Y-%m-%d"),
        "week_end": week_end_display.strftime("%Y-%m-%d"),
        "week_end_exclusive": week_end_exclusive.strftime("%Y-%m-%d"),
        "year_week": f"{iso_year}-{iso_week:02d}",
        "week_label": week_label,
        "quarter_start": quarter_start.strftime("%Y-%m-%d"),
        "quarter_data_end": week_end_display.strftime("%Y-%m-%d"),
        "source_database": DB_PATH,
        "timesheet_file": excel_path.name,
        "tables": {},
        "quarterly_tables": {},
        "weekly_project_scope": {},
        "latest_status_tables": {},
        "applicable_dvp_catalog": {},
        "timesheet": {},
    }

    with sqlite3.connect(DB_PATH) as conn:
        for key, config in TABLES.items():
            table_name = config["table_name"]
            date_column = config["date_column"]
            print(f"[extract] Weekly: reading {table_name} using {date_column}")
            df = extract_table(
                conn,
                table_name,
                date_column,
                week_start,
                week_end_exclusive,
            )
            print(f"[extract] Weekly {table_name}: {len(df)} rows")
            payload["tables"][key] = table_payload(
                df,
                table_name,
                date_column,
                MAX_ROWS_PER_TABLE,
            )

        weekly_job_df = pd.DataFrame(
            payload["tables"]["JobSimManagerStat"].get("rows", [])
        )
        weekly_dvp_df = pd.DataFrame(
            payload["tables"]["dvpData"].get("rows", [])
        )
        projects_by_domain, unique_projects = build_weekly_project_scope(
            weekly_job_df, weekly_dvp_df
        )
        payload["weekly_project_scope"] = {
            "projects_by_domain": {
                domain: sorted(projects)
                for domain, projects in projects_by_domain.items()
            },
            "unique_projects": sorted(unique_projects),
            "unique_project_count": len(unique_projects),
            "inclusion_rule": "weekly simulation job OR weekly DVP release",
        }
        latest_df = extract_latest_released_status(
            conn, week_end_exclusive, unique_projects
        )
        payload["latest_status_tables"]["dvpData"] = table_payload(
            latest_df, "dvpData_latest_released_status", "releasedDate",
            MAX_ROWS_PER_TABLE,
        )
        payload["latest_status_tables"]["dvpData"]["as_of"] = (
            week_end_display.strftime("%Y-%m-%d")
        )
        print(
            f"[extract] Scope: {len(unique_projects)} unique weekly projects; "
            f"latest DVP snapshot: {len(latest_df)} rows"
        )
        applicable_scope = load_applicable_scope(weekly_job_df, weekly_dvp_df, latest_df)
        applicable_catalog = extract_applicable_catalog(applicable_scope)
        applicable_catalog = compare_applicable_with_database(
            applicable_catalog, latest_df, weekly_job_df, weekly_dvp_df,
            week_start, week_end_exclusive,
        )
        payload["applicable_dvp_catalog"] = applicable_catalog
        write_applicable_outputs(applicable_catalog)

        print("[extract] Quarterly: aggregating JobSimManagerStat by week")
        quarterly_df = extract_quarterly_job_summary(
            conn,
            quarter_start,
            quarter_data_end_exclusive,
        )
        payload["quarterly_tables"]["JobSimManagerStat"] = {
            "table_name": "JobSimManagerStat",
            "date_column": "SMStartTime",
            "quarter_start": quarter_start.strftime("%Y-%m-%d"),
            "data_end": week_end_display.strftime("%Y-%m-%d"),
            "aggregation": "project + domain + week",
            "row_count": int(len(quarterly_df)),
            "row_limit_applied": False,
            "rows_in_payload": int(len(quarterly_df)),
            "profile": build_table_profile(quarterly_df),
            "sample_rows": safe_json_records(quarterly_df.head(50)),
            "rows": safe_json_records(quarterly_df),
        }

    print(f"[extract] Reading Excel worksheet: {EXCEL_SHEET_NAME}")
    cae_df = extract_cae_timesheet(excel_path)
    payload["timesheet"]["CAE"] = {
        "file_name": excel_path.name,
        "sheet_name": EXCEL_SHEET_NAME,
        **table_payload(
            cae_df,
            EXCEL_SHEET_NAME,
            "Year-week",
            MAX_EXCEL_ROWS,
        ),
    }

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    OUTPUT_PATH.write_text(
        json.dumps(payload, indent=2, default=str),
        encoding="utf-8",
    )
    print(f"[extract] wrote {OUTPUT_PATH.resolve()}")
    print(f"[extract] file size: {OUTPUT_PATH.stat().st_size / 1024:.1f} KB")
    return OUTPUT_PATH


if __name__ == "__main__":
    extract()
