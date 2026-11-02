"""
domain_project_dvp_analysis.py

Creates domain-wise and project-wise weekly analytics
from weekly_data.json.

Output:
    domain_report_data.json
"""

import json
import re
from pathlib import Path

import pandas as pd


DATA_PATH = Path("weekly_data.json")
OUTPUT_PATH = Path("domain_report_data.json")


# ==========================================================
# BASIC HELPERS
# ==========================================================

def load_table(data, table_key):
    rows = (
        data.get("tables", {})
        .get(table_key, {})
        .get("rows", [])
    )

    return pd.DataFrame(rows)


def extract_project_code(value):
    """
    Extract project codes such as:
    RDD101, RDW623, RDU171, RDZ115.
    """

    if pd.isna(value):
        return ""

    value = str(value)

    match = re.search(
        r"\bRD[A-Z][0-9]{3}\b",
        value
    )

    if match:
        return match.group(0)

    return ""


def status_counts(dataframe, column):
    if (
        dataframe.empty
        or column not in dataframe.columns
    ):
        return {}

    return (
        dataframe[column]
        .fillna("Unknown")
        .astype(str)
        .value_counts()
        .to_dict()
    )


def safe_list(dataframe, columns, limit=20):
    """
    Converts selected DataFrame columns to JSON-safe records.
    Only existing columns are included.
    """

    columns = [
        column
        for column in columns
        if column in dataframe.columns
    ]

    if dataframe.empty or not columns:
        return []

    return (
        dataframe[columns]
        .fillna("")
        .astype(str)
        .head(limit)
        .to_dict("records")
    )


def filter_failed_dvps(dataframe):
    """
    Selects DVP records with status containing:
    'Not Meeting'
    """

    if (
        dataframe.empty
        or "dvpStatus" not in dataframe.columns
    ):
        return pd.DataFrame(
            columns=dataframe.columns
        )

    return dataframe[
        dataframe["dvpStatus"]
        .fillna("")
        .astype(str)
        .str.contains(
            "Not Meeting",
            case=False,
            na=False
        )
    ].copy()


# ==========================================================
# DATA PREPARATION
# ==========================================================

def prepare_data():
    if not DATA_PATH.exists():
        raise FileNotFoundError(
            f"Input file not found: {DATA_PATH}"
        )

    data = json.loads(
        DATA_PATH.read_text(
            encoding="utf-8"
        )
    )

    cluster = load_table(
        data,
        "JobClusterStat"
    )

    sim = load_table(
        data,
        "JobSimManagerStat"
    )

    dvp = load_table(
        data,
        "dvpData"
    )

    # ------------------------------------------------------
    # Date columns
    # ------------------------------------------------------

    for column in [
        "ActualStartTime",
        "ActualEndTime"
    ]:
        if column in cluster.columns:
            cluster[column] = pd.to_datetime(
                cluster[column],
                errors="coerce"
            )

    for column in [
        "SMStartTime",
        "SMEndTime"
    ]:
        if column in sim.columns:
            sim[column] = pd.to_datetime(
                sim[column],
                errors="coerce"
            )

    if "releasedDate" in dvp.columns:
        dvp["releasedDate"] = pd.to_datetime(
            dvp["releasedDate"],
            errors="coerce"
        )

    # ------------------------------------------------------
    # Numeric columns
    # ------------------------------------------------------

    for column in [
        "ElapsedTime",
        "cpus"
    ]:
        if column in cluster.columns:
            cluster[column] = pd.to_numeric(
                cluster[column],
                errors="coerce"
            ).fillna(0)

    # ------------------------------------------------------
    # Job IDs
    # ------------------------------------------------------

    if "JobID" in cluster.columns:
        cluster["JobID"] = (
            cluster["JobID"]
            .fillna("")
            .astype(str)
        )

    if "JobID" in sim.columns:
        sim["JobID"] = (
            sim["JobID"]
            .fillna("")
            .astype(str)
        )

    # ------------------------------------------------------
    # SimManager project code
    # ------------------------------------------------------

    if "projectCode" not in sim.columns:
        sim["projectCode"] = ""

    sim["projectCode"] = (
        sim["projectCode"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    if "project" in sim.columns:
        sim["projectCodeExtracted"] = (
            sim["project"]
            .apply(extract_project_code)
        )
    else:
        sim["projectCodeExtracted"] = ""

    sim["projectCodeFinal"] = (
        sim["projectCode"]
    )

    blank_project_code = (
        sim["projectCodeFinal"].eq("")
    )

    sim.loc[
        blank_project_code,
        "projectCodeFinal"
    ] = sim.loc[
        blank_project_code,
        "projectCodeExtracted"
    ]

    sim["projectCodeFinal"] = (
        sim["projectCodeFinal"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    # ------------------------------------------------------
    # DVP project code extraction
    # ------------------------------------------------------

    dvp_text_columns = [
        column
        for column in [
            "dvpName",
            "dvpProject",
            "dvpPoject",
            "systemName",
            "dvpItemName"
        ]
        if column in dvp.columns
    ]

    def extract_dvp_project_code(row):
        for column in dvp_text_columns:
            code = extract_project_code(
                row.get(column, "")
            )

            if code:
                return code

        return ""

    if not dvp.empty:
        dvp["projectCodeFinal"] = (
            dvp.apply(
                extract_dvp_project_code,
                axis=1
            )
        )
    else:
        dvp["projectCodeFinal"] = ""

    dvp["projectCodeFinal"] = (
        dvp["projectCodeFinal"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    return data, cluster, sim, dvp


# ==========================================================
# CLUSTER + SIMMANAGER JOIN
# ==========================================================

def build_joined_cpu(cluster, sim):
    if (
        cluster.empty
        or sim.empty
        or "JobID" not in cluster.columns
        or "JobID" not in sim.columns
    ):
        return pd.DataFrame()

    cluster_cpu = cluster.copy()

    if (
        "cpus" not in cluster_cpu.columns
        or "ElapsedTime" not in cluster_cpu.columns
    ):
        cluster_cpu["CPUHours"] = 0
    else:
        cluster_cpu["CPUHours"] = (
            cluster_cpu["cpus"]
            * cluster_cpu["ElapsedTime"]
            / 3600
        )

    sim_columns = [
        column
        for column in [
            "JobID",
            "SMUser",
            "domain",
            "project",
            "projectCodeFinal",
            "variantCode",
            "DVPName",
            "loopCode"
        ]
        if column in sim.columns
    ]

    joined = cluster_cpu.merge(
        sim[sim_columns],
        on="JobID",
        how="left"
    )

    return joined


# ==========================================================
# MAIN ANALYSIS
# ==========================================================

def build_domain_report_core():
    data, cluster, sim, dvp = (
        prepare_data()
    )

    joined = build_joined_cpu(
        cluster,
        sim
    )

    total_cpu_hours = 0

    if (
        not cluster.empty
        and "cpus" in cluster.columns
        and "ElapsedTime" in cluster.columns
    ):
        total_cpu_hours = round(
            float(
                (
                    cluster["cpus"]
                    * cluster["ElapsedTime"]
                ).sum()
                / 3600
            ),
            2
        )

    report = {
        "week_start": data.get(
            "week_start"
        ),
        "week_end": data.get(
            "week_end"
        ),
        "generated_from": (
            "weekly_data.json"
        ),
        "overall": {
            "simulation_jobs": int(
                len(sim)
            ),
            "cluster_jobs": int(
                len(cluster)
            ),
            "dvp_releases": int(
                len(dvp)
            ),
            "active_users": (
                int(sim["SMUser"].nunique())
                if "SMUser" in sim.columns
                else 0
            ),
            "domains": (
                int(sim["domain"].nunique())
                if "domain" in sim.columns
                else 0
            ),
            "projects": (
                int(sim["project"].nunique())
                if "project" in sim.columns
                else 0
            ),
            "project_codes": (
                int(
                    sim["projectCodeFinal"]
                    .replace("", pd.NA)
                    .nunique()
                )
                if "projectCodeFinal" in sim.columns
                else 0
            ),
            "cpu_count": (
                int(cluster["cpus"].sum())
                if "cpus" in cluster.columns
                else 0
            ),
            "cpu_hours": total_cpu_hours,
            "avg_runtime_hours": (
                round(
                    float(
                        cluster["ElapsedTime"].mean()
                        / 3600
                    ),
                    2
                )
                if (
                    not cluster.empty
                    and "ElapsedTime"
                    in cluster.columns
                )
                else 0
            ),
            "p95_runtime_hours": (
                round(
                    float(
                        cluster[
                            "ElapsedTime"
                        ].quantile(0.95)
                        / 3600
                    ),
                    2
                )
                if (
                    not cluster.empty
                    and "ElapsedTime"
                    in cluster.columns
                )
                else 0
            )
        },
        "domains": []
    }

    if "domain" not in sim.columns:
        OUTPUT_PATH.write_text(
            json.dumps(
                report,
                indent=2,
                default=str
            ),
            encoding="utf-8"
        )

        return OUTPUT_PATH

    domains = sorted(
        sim["domain"]
        .dropna()
        .astype(str)
        .unique()
    )

    # ======================================================
    # DOMAIN LOOP
    # ======================================================

    for domain in domains:
        sim_domain = sim[
            sim["domain"] == domain
        ].copy()

        if (
            not joined.empty
            and "domain" in joined.columns
        ):
            joined_domain = joined[
                joined["domain"] == domain
            ].copy()
        else:
            joined_domain = (
                pd.DataFrame()
            )

        if "domain" in dvp.columns:
            dvp_domain = dvp[
                dvp["domain"] == domain
            ].copy()
        else:
            dvp_domain = pd.DataFrame()

        failed_domain_dvps = (
            filter_failed_dvps(dvp_domain)
        )

        domain_item = {
            "domain": domain,
            "summary": {
                "simulation_jobs": int(
                    len(sim_domain)
                ),
                "active_users": (
                    int(
                        sim_domain[
                            "SMUser"
                        ].nunique()
                    )
                    if "SMUser"
                    in sim_domain.columns
                    else 0
                ),
                "project_count": (
                    int(
                        sim_domain[
                            "project"
                        ].nunique()
                    )
                    if "project"
                    in sim_domain.columns
                    else 0
                ),
                "project_code_count": (
                    int(
                        sim_domain[
                            "projectCodeFinal"
                        ]
                        .replace("", pd.NA)
                        .nunique()
                    )
                    if "projectCodeFinal"
                    in sim_domain.columns
                    else 0
                ),
                "dvp_count": int(
                    len(dvp_domain)
                ),
                "failed_dvp_count": int(
                    len(failed_domain_dvps)
                ),
                "cpu_hours": (
                    round(
                        float(
                            joined_domain[
                                "CPUHours"
                            ].sum()
                        ),
                        2
                    )
                    if (
                        not joined_domain.empty
                        and "CPUHours"
                        in joined_domain.columns
                    )
                    else 0
                ),
                "avg_runtime_hours": (
                    round(
                        float(
                            joined_domain[
                                "ElapsedTime"
                            ].mean()
                            / 3600
                        ),
                        2
                    )
                    if (
                        not joined_domain.empty
                        and "ElapsedTime"
                        in joined_domain.columns
                    )
                    else 0
                ),
                "p95_runtime_hours": (
                    round(
                        float(
                            joined_domain[
                                "ElapsedTime"
                            ].quantile(0.95)
                            / 3600
                        ),
                        2
                    )
                    if (
                        not joined_domain.empty
                        and "ElapsedTime"
                        in joined_domain.columns
                    )
                    else 0
                )
            },
            "projects": [],
            "dvp_status": status_counts(
                dvp_domain,
                "dvpStatus"
            ),
            "failed_dvps": safe_list(
                failed_domain_dvps,
                [
                    "dvpName",
                    "dvpProject",
                    "dvpPoject",
                    "domain",
                    "releasedDate",
                    "dvpStatus",
                    "systemName",
                    "analystRemarks",
                    "releasedBy",
                    "applicablePhase",
                    "projectGateway",
                    "dvpItemName",
                    "releaseType",
                    "projectCodeFinal"
                ],
                limit=30
            ),
            "top_users": [],
            "top_runtime_jobs": []
        }

        # --------------------------------------------------
        # Top users
        # --------------------------------------------------

        if "SMUser" in sim_domain.columns:
            users = (
                sim_domain["SMUser"]
                .fillna("Unknown")
                .astype(str)
                .value_counts()
                .head(10)
                .reset_index()
            )

            users.columns = [
                "user",
                "job_count"
            ]

            domain_item["top_users"] = (
                users.to_dict("records")
            )

        # --------------------------------------------------
        # Project code union
        #
        # Important:
        # Includes SimManager projects and DVP-only projects.
        # --------------------------------------------------

        sim_project_codes = set()

        if (
            "projectCodeFinal"
            in sim_domain.columns
        ):
            sim_project_codes = set(
                sim_domain[
                    "projectCodeFinal"
                ]
                .fillna("")
                .astype(str)
                .str.strip()
                .replace("", "Unknown")
                .unique()
            )

        dvp_project_codes = set()

        if (
            "projectCodeFinal"
            in dvp_domain.columns
        ):
            dvp_project_codes = set(
                dvp_domain[
                    "projectCodeFinal"
                ]
                .fillna("")
                .astype(str)
                .str.strip()
                .replace("", "Unknown")
                .unique()
            )

        project_codes = ( sim_project_codes .union(dvp_project_codes) )

        # ==================================================
        # PROJECT LOOP
        # ==================================================

        for project_code in sorted( project_codes ):
            if ( "projectCodeFinal" in sim_domain.columns ):
                sim_project = sim_domain[ sim_domain[ "projectCodeFinal" ] .fillna("") .astype(str) .str.strip() .replace( "", "Unknown" ) == project_code ].copy()
            else:
                sim_project = ( pd.DataFrame() )

            if ( not joined_domain.empty and "projectCodeFinal" in joined_domain.columns ):
                joined_project = ( joined_domain[ joined_domain[ "projectCodeFinal" ] .fillna("") .astype(str) .str.strip() .replace( "", "Unknown" ) == project_code ].copy() )
            else:
                joined_project = ( pd.DataFrame() )

            if ( not dvp_domain.empty and "projectCodeFinal" in dvp_domain.columns ):
                dvp_project = dvp_domain[ dvp_domain[ "projectCodeFinal" ] .fillna("") .astype(str) .str.strip() .replace( "", "Unknown" ) == project_code ].copy()
            else:
                dvp_project = ( pd.DataFrame() )

            failed_project_dvps = ( filter_failed_dvps( dvp_project ) )

            # ----------------------------------------------
            # Project dictionary
            # ----------------------------------------------

            project_item = { "project_code": ( project_code ), "project_paths": [],

                # Activity
                "job_count": int( len(sim_project) ),
                "jobs": int( len(sim_project) ),
                "active_users": ( int( sim_project[ "SMUser" ].nunique() ) if "SMUser" in sim_project.columns else 0 ),

                # Resource usage
                "cpu_hours": ( round( float( joined_project[ "CPUHours" ].sum() ), 2 )
                    if ( not joined_project.empty and "CPUHours" in joined_project.columns ) else 0 ),
                "avg_runtime_hours": ( round( float( joined_project[ "ElapsedTime" ].mean() / 3600 ), 2 )
                    if ( not joined_project.empty and "ElapsedTime" in joined_project.columns ) else 0 ),
                "p95_runtime_hours": ( round( float( joined_project[ "ElapsedTime" ].quantile(0.95) / 3600 ), 2 )
                    if ( not joined_project.empty and "ElapsedTime" in joined_project.columns ) else 0 ),
                "max_runtime_hours": ( round( float( joined_project[ "ElapsedTime" ].max() / 3600 ), 2 )
                    if ( not joined_project.empty and "ElapsedTime" in joined_project.columns ) else 0 ),

                # DVP status
                "dvp_count": int( len(dvp_project) ),
                "failed_dvp_count": int( len(failed_project_dvps) ),
                "dvp_status": status_counts( dvp_project, "dvpStatus" ),

                # All DVP items
                "dvp_items": safe_list( dvp_project, [ "dvpName", "dvpItemName", "dvpStatus", "systemName", "releasedDate", "releasedBy", "projectGateway", "releaseType", "analystRemarks", "applicablePhase", "projectCodeFinal" ], limit=25 ),

                # Failed or at-risk DVP items
                "failed_dvp_items": ( safe_list( failed_project_dvps, [ "dvpName", "dvpItemName", "dvpStatus", "systemName", "releasedDate", "releasedBy", "projectGateway", "releaseType", "analystRemarks", "applicablePhase", "projectCodeFinal" ], limit=25 ) ) }

            # ----------------------------------------------
            # Project paths
            # ----------------------------------------------

            if ( not sim_project.empty and "project" in sim_project.columns ):
                project_item[ "project_paths" ] = ( sim_project["project"] .fillna("") .astype(str) .value_counts() .head(5) .index .tolist() )

            domain_item["projects"].append( project_item )

        # --------------------------------------------------
        # Sort projects
        #
        # DVP risks first, then DVP count, CPU-hours and jobs.
        # --------------------------------------------------

        domain_item["projects"] = sorted(
            domain_item["projects"],
            key=lambda project: ( project.get( "failed_dvp_count", 0 ), project.get( "dvp_count", 0 ), project.get( "cpu_hours", 0 ), project.get( "job_count", 0 ) ), reverse=True )

        # --------------------------------------------------
        # Longest runtime jobs
        # --------------------------------------------------

        if ( not joined_domain.empty and "ElapsedTime" in joined_domain.columns ):
            longest = ( joined_domain .sort_values( "ElapsedTime", ascending=False ) .head(10) )

            domain_item[ "top_runtime_jobs" ] = safe_list( longest, [ "JobID", "JobName", "SMUser", "projectCodeFinal", "project", "Cluster", "Partition", "ElapsedTime", "cpus", "CPUHours" ], limit=10 )

        report["domains"].append( domain_item )

    # ======================================================
    # SAVE OUTPUT
    # ======================================================

    OUTPUT_PATH.write_text( json.dumps( report, indent=2, default=str ), encoding="utf-8" )

    print(f"Wrote {OUTPUT_PATH}")

    return OUTPUT_PATH


# ==========================================================
# INTEGRATED WEEKLY + LATEST DVP MAPPING
# ==========================================================
ALIASES = {
    "CRASH": "CRASH_OCCUPANTSAFETY",
    "CRASH_OCCUPANTSAFETY": "CRASH_OCCUPANTSAFETY",
    "AD_DURABILITY": "AD-DURABILITY",
    "AD-DURABILITY": "AD-DURABILITY",
    "AD_CFD": "CFD", "AD-CFD": "CFD",
    "FD_CFD": "CFD", "FD-CFD": "CFD",
    "CAE_CFD": "CFD", "CAE-CFD": "CFD",
    "CFD": "CFD",
}
APPROVED_DOMAINS = {"CRASH_OCCUPANTSAFETY", "AD-DURABILITY", "CFD"}


def normalize_domain(value):
    key = str(value or "").strip().upper().replace(" ", "_")
    return ALIASES.get(key, key)


def normalize_project(value):
    return str(value or "").strip().upper()


def resolve_project(record, known_projects):
    """Resolve project from exact path segments first, then name prefixes."""
    explicit = normalize_project(record.get("projectCodeResolved")or record.get("projectCodeFinal")or record.get("projectCode"))
    if explicit:
        return explicit

    values = [record.get("dvpPoject"), record.get("dvpProject"),record.get("dvpItemName"), record.get("dvpName"),]
    projects = sorted({normalize_project(x) for x in known_projects if normalize_project(x)},
                      key=len, reverse=True)

    # The path carries the clean project segment, e.g. /RDD101/.
    for value in values:
        text = str(value or "").strip().upper().replace("\\", "/")
        padded = f"/{text.strip('/')}/"
        for project in projects:
            if f"/{project}/" in padded:
                return project

    # DVP names often concatenate project and variant: RDD1012WDD15-...
    for value in values:
        text = str(value or "").strip().upper().replace("\\", "/")
        leaf = text.rsplit("/", 1)[-1]
        for project in projects:
            if leaf.startswith(project):
                return project

    # Final fallback when the project is not already in the weekly scope.
    for value in values:
        text = str(value or "").strip().upper().replace("\\", "/")
        matches = re.findall(r"(?:^|/)(RD[A-Z0-9]{3,})(?=[-_/]|$)", text)
        if matches:
            return matches[-1]
    return ""


def status_metrics(frame, jobs=0):
    if frame is None or frame.empty or "dvpStatus" not in frame.columns:
        return {
            "dvp_count": 0, "meeting": 0, "not_meeting": 0,
            "work_in_progress": 0, "solution_available": 0,
            "data_pending": 0, "other": 0, "pass_rate": None,
            "status": "ACTIVITY IN PROGRESS" if jobs else "NO ACTIVITY",
        }
    series = frame["dvpStatus"].fillna("").astype(str).str.strip().str.lower()
    meeting_mask = series.eq("performance met")
    not_meeting_mask = series.str.contains("not meeting", regex=False)
    wip_mask = series.str.contains("work in progress", regex=False)
    solution_mask = series.str.contains("solution", regex=False)
    pending_mask = series.str.contains("data pending", regex=False)
    known = meeting_mask | not_meeting_mask | wip_mask | solution_mask | pending_mask
    meeting = int(meeting_mask.sum())
    not_meeting = int(not_meeting_mask.sum())
    wip = int(wip_mask.sum())
    solution = int(solution_mask.sum())
    pending = int(pending_mask.sum())
    other = int((~known & series.ne("")).sum())
    total = len(frame)
    passed = meeting + solution
    if not_meeting:
        delivery = "ATTENTION"
    elif wip or pending:
        delivery = "ACTIVITY IN PROGRESS"
    elif total:
        delivery = "ON TRACK"
    elif jobs:
        delivery = "ACTIVITY IN PROGRESS"
    else:
        delivery = "NO ACTIVITY"
    assessed = meeting + not_meeting + wip + solution
    return {
        "dvp_count": int(total), "meeting": meeting,
        "not_meeting": not_meeting, "work_in_progress": wip,
        "solution_available": solution, "data_pending": pending,
        "other": other,
        "pass_rate": round(passed / assessed * 100.0, 1) if assessed else None,
        "status": delivery,
    }


def prepare_latest(weekly_data):
    rows = weekly_data.get("latest_status_tables", {}).get("dvpData", {}).get("rows", []) or []
    df = pd.DataFrame(rows)
    if df.empty:
        return df
    df["projectKey"] = df["projectCodeResolved"].fillna("").astype(str).str.strip().str.upper()
    source = df["domainResolved"] if "domainResolved" in df.columns else df["domain"]
    df["domainKey"] = source.apply(normalize_domain)
    return df


def prepare_weekly(weekly_data):
    rows = weekly_data.get("tables", {}).get("dvpData", {}).get("rows", []) or []
    df = pd.DataFrame(rows)
    if df.empty:
        return df
    known = weekly_data.get("weekly_project_scope", {}).get("unique_projects", []) or []
    df["projectCodeResolved"] = df.apply(lambda row: resolve_project(row, known), axis=1)
    df["projectKey"] = df["projectCodeResolved"].fillna("").astype(str).str.strip().str.upper()
    df["domainKey"] = df["domain"].apply(normalize_domain)
    return df


def rows_as_records(frame):
    if frame is None or frame.empty:
        return []
    return json.loads(frame.fillna("").astype(str).to_json(orient="records"))


def integrate_weekly_and_latest_status(weekly_data_path=DATA_PATH, report_path=OUTPUT_PATH):
    """Add overall and weekly DVP metrics directly in the analysis stage."""
    weekly_data = json.loads(Path(weekly_data_path).read_text(encoding="utf-8"))
    report = json.loads(Path(report_path).read_text(encoding="utf-8"))
    latest = prepare_latest(weekly_data)
    weekly = prepare_weekly(weekly_data)
    as_of = weekly_data.get("week_end")

    unresolved = weekly[weekly["projectKey"].eq("")] if not weekly.empty else pd.DataFrame()
    print(f"[analysis] latest rows: {len(latest)}")
    print(f"[analysis] weekly DVP rows: {len(weekly)}")
    print(f"[analysis] weekly resolved: {len(weekly) - len(unresolved)}")
    print(f"[analysis] weekly unresolved: {len(unresolved)}")
    if not unresolved.empty:
        print("[analysis] unresolved weekly rows:")
        print(unresolved[["dvpPoject", "dvpName", "domain"]].to_string(index=False))

    for domain in report.get("domains", []):
        domain_key = normalize_domain(domain.get("domain"))
        latest_domain = latest[latest["domainKey"].eq(domain_key)] if not latest.empty else pd.DataFrame()
        weekly_domain = weekly[weekly["domainKey"].eq(domain_key)] if not weekly.empty else pd.DataFrame()
        domain["latest_status"] = {"as_of": as_of, **status_metrics(latest_domain)}

        for project in domain.get("projects", []):
            project_key = normalize_project(project.get("project_code"))
            jobs = int(project.get("job_count") or project.get("jobs") or 0)
            lp = latest_domain[latest_domain["projectKey"].eq(project_key)] if not latest_domain.empty else pd.DataFrame()
            wp = weekly_domain[weekly_domain["projectKey"].eq(project_key)] if not weekly_domain.empty else pd.DataFrame()
            project["latest_status"] = {"as_of": as_of, **status_metrics(lp, jobs)}
            wm = status_metrics(wp)
            project["weekly_release"] = {
                "week_start": weekly_data.get("week_start"), "week_end": as_of,
                "released": wm["dvp_count"], "meeting": wm["meeting"],
                "not_meeting": wm["not_meeting"],
                "work_in_progress": wm["work_in_progress"],
                "solution_available": wm["solution_available"],
                "data_pending": wm["data_pending"], "other": wm["other"],
            }
            project["weekly_dvp_items"] = rows_as_records(wp)
            failed = wp[
                wp["dvpStatus"].fillna("").astype(str).str.contains("Not Meeting", case=False, na=False)
            ] if not wp.empty else pd.DataFrame()
            project["weekly_failed_dvps"] = rows_as_records(failed)
            project["weekly_resource"] = {
                "simulation_jobs": jobs,
                "cpu_hours": float(project.get("cpu_hours") or 0),
            }

    Path(report_path).write_text(json.dumps(report, indent=2, default=str), encoding="utf-8")
    print(f"[analysis] integrated weekly/latest DVP metrics into {report_path}")
    return Path(report_path)


_original_build_domain_report = build_domain_report_core


def build_domain_report():
    """Build analytics and integrate weekly/latest DVP metrics in one stage."""
    output_path = _original_build_domain_report()
    return integrate_weekly_and_latest_status(DATA_PATH, output_path)


if __name__ == "__main__":
    build_domain_report()
