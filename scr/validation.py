import sqlite3
import pandas as pd
from datetime import datetime, timedelta

# =====================================================
# CONFIG
# =====================================================

DB_PATH = r"\\10.204.74.174\database\simmanager.db"

# For exact validation of your generated PPT:
# PPT week was 2026-08-03 to 2026-08-10
# Generated at 2026-08-10 16:19:03
USE_MANUAL_RANGE = True

START_DATE = "2026-08-03 16:19:03"
END_DATE = "2026-08-10 16:19:03"

# If you want latest last 7 days instead, set USE_MANUAL_RANGE = False


# =====================================================
# DATE RANGE
# =====================================================

if USE_MANUAL_RANGE:
    start = START_DATE
    end = END_DATE
else:
    end_dt = datetime.now()
    start_dt = end_dt - timedelta(days=7)
    start = start_dt.strftime("%Y-%m-%d %H:%M:%S")
    end = end_dt.strftime("%Y-%m-%d %H:%M:%S")


print("=" * 100)
print("PPT DATA VALIDATION ITEMS FROM DB")
print("=" * 100)
print(f"Start Date : {start}")
print(f"End Date   : {end}")
print("=" * 100)


# =====================================================
# CONNECT DB
# =====================================================

conn = sqlite3.connect(DB_PATH)


# =====================================================
# LOAD WEEKLY DATA
# =====================================================

cluster_query = """
SELECT *
FROM JobClusterStat
WHERE datetime(ActualStartTime) >= datetime(?)
  AND datetime(ActualStartTime) < datetime(?)
"""

sim_query = """
SELECT *
FROM JobSimManagerStat
WHERE datetime(SMStartTime) >= datetime(?)
  AND datetime(SMStartTime) < datetime(?)
"""

dvp_query = """
SELECT *
FROM dvpData
WHERE datetime(releasedDate) >= datetime(?)
  AND datetime(releasedDate) < datetime(?)
"""

cluster = pd.read_sql_query(cluster_query, conn, params=[start, end])
sim = pd.read_sql_query(sim_query, conn, params=[start, end])
dvp = pd.read_sql_query(dvp_query, conn, params=[start, end])

conn.close()


# =====================================================
# CLEAN DATA
# =====================================================

cluster["ActualStartTime"] = pd.to_datetime(cluster["ActualStartTime"], errors="coerce")
cluster["ActualEndTime"] = pd.to_datetime(cluster["ActualEndTime"], errors="coerce")
cluster["ElapsedTime"] = pd.to_numeric(cluster["ElapsedTime"], errors="coerce").fillna(0)
cluster["cpus"] = pd.to_numeric(cluster["cpus"], errors="coerce").fillna(0)

sim["SMStartTime"] = pd.to_datetime(sim["SMStartTime"], errors="coerce")
sim["SMEndTime"] = pd.to_datetime(sim["SMEndTime"], errors="coerce")

dvp["releasedDate"] = pd.to_datetime(dvp["releasedDate"], errors="coerce")


# =====================================================
# 1. PPT KPI CARD ITEMS
# =====================================================

print("\n1. KPI CARD ITEMS TO MATCH WITH PPT")
print("-" * 100)

simulation_jobs = len(sim)
cluster_jobs = len(cluster)
active_users = sim["SMUser"].nunique()
projects = sim["project"].nunique()
domains = sim["domain"].nunique()
cpu_count_sum = int(cluster["cpus"].sum())
cpu_hours = round((cluster["cpus"] * cluster["ElapsedTime"]).sum() / 3600, 2)
avg_runtime_hrs = round(cluster["ElapsedTime"].mean() / 3600, 2)
p95_runtime_hrs = round(cluster["ElapsedTime"].quantile(0.95) / 3600, 2)
dvp_releases = len(dvp)

print(f"Simulation Jobs        : {simulation_jobs}")
print(f"Cluster Jobs           : {cluster_jobs}")
print(f"Active Users           : {active_users}")
print(f"Projects               : {projects}")
print(f"Domains                : {domains}")
print(f"CPU Count Sum          : {cpu_count_sum}")
print(f"CPU Hours              : {cpu_hours}")
print(f"Average Runtime Hours  : {avg_runtime_hrs}")
print(f"P95 Runtime Hours      : {p95_runtime_hrs}")
print(f"DVP Releases           : {dvp_releases}")

print("\nNOTE:")
print("PPT currently shows CPU Count Sum.")
print("For actual compute consumption, compare CPU Hours.")


# =====================================================
# 2. DATE RANGE CHECK
# =====================================================

print("\n2. DATE RANGE CHECK")
print("-" * 100)

print("Cluster ActualStartTime Min :", cluster["ActualStartTime"].min())
print("Cluster ActualStartTime Max :", cluster["ActualStartTime"].max())

print("SimManager SMStartTime Min  :", sim["SMStartTime"].min())
print("SimManager SMStartTime Max  :", sim["SMStartTime"].max())

print("DVP releasedDate Min        :", dvp["releasedDate"].min())
print("DVP releasedDate Max        :", dvp["releasedDate"].max())


# =====================================================
# 3. WEEKLY TREND ITEMS
# =====================================================

print("\n3. WEEKLY TREND ITEMS")
print("-" * 100)

sim_daily = (
    sim.assign(Date=sim["SMStartTime"].dt.date)
    .groupby("Date")
    .size()
    .reset_index(name="SimulationJobs")
)

cluster_daily = (
    cluster.assign(Date=cluster["ActualStartTime"].dt.date)
    .groupby("Date")
    .agg(
        ClusterJobs=("JobID", "count"),
        CPUCount=("cpus", "sum"),
        CPUHours=("ElapsedTime", lambda x: 0)
    )
    .reset_index()
)

cluster_daily_cpu_hours = (
    cluster.assign(
        Date=cluster["ActualStartTime"].dt.date,
        CPUHours=cluster["cpus"] * cluster["ElapsedTime"] / 3600
    )
    .groupby("Date")["CPUHours"]
    .sum()
    .reset_index()
)

cluster_daily = cluster_daily.drop(columns=["CPUHours"])
cluster_daily = cluster_daily.merge(cluster_daily_cpu_hours, on="Date", how="left")
cluster_daily["CPUHours"] = cluster_daily["CPUHours"].round(2)

print("\nDaily Simulation Jobs")
print(sim_daily.to_string(index=False))

print("\nDaily Cluster Jobs / CPU Count / CPU Hours")
print(cluster_daily.to_string(index=False))


# =====================================================
# 4. PROJECT CONSUMPTION BY JOB COUNT
# =====================================================

print("\n4. PROJECT CONSUMPTION BY JOB COUNT")
print("-" * 100)

top_project_code_jobs = (
    sim["projectCode"]
    .fillna("Unknown")
    .value_counts()
    .head(15)
    .reset_index()
)

top_project_code_jobs.columns = ["projectCode", "JobCount"]

print("\nTop Project Codes by SimManager Job Count")
print(top_project_code_jobs.to_string(index=False))

top_project_path_jobs = (
    sim["project"]
    .fillna("Unknown")
    .value_counts()
    .head(15)
    .reset_index()
)

top_project_path_jobs.columns = ["project", "JobCount"]

print("\nTop Project Paths by SimManager Job Count")
print(top_project_path_jobs.to_string(index=False))


# =====================================================
# 5. PROJECT CONSUMPTION BY CPU HOURS
# =====================================================

print("\n5. PROJECT CONSUMPTION BY CPU HOURS")
print("-" * 100)

cluster_for_join = cluster.copy()
sim_for_join = sim.copy()

cluster_for_join["JobID"] = cluster_for_join["JobID"].astype(str)
sim_for_join["JobID"] = sim_for_join["JobID"].astype(str)

cluster_for_join["CPUHours"] = (
    cluster_for_join["cpus"] * cluster_for_join["ElapsedTime"] / 3600
)

join_cols = [
    "JobID",
    "SMUser",
    "domain",
    "project",
    "projectCode",
    "variantCode",
    "DVPName"
]

join_cols = [col for col in join_cols if col in sim_for_join.columns]

joined = cluster_for_join.merge(
    sim_for_join[join_cols],
    on="JobID",
    how="left"
)

matched_rows = joined["project"].notna().sum()
unmatched_rows = len(joined) - matched_rows

print(f"Cluster rows                 : {len(cluster)}")
print(f"Matched with SimManager JobID : {matched_rows}")
print(f"Unmatched JobID rows          : {unmatched_rows}")

top_project_code_cpu = (
    joined.groupby("projectCode", dropna=False)["CPUHours"]
    .sum()
    .sort_values(ascending=False)
    .head(15)
    .reset_index()
)

top_project_code_cpu["CPUHours"] = top_project_code_cpu["CPUHours"].round(2)

print("\nTop Project Codes by CPU Hours")
print(top_project_code_cpu.to_string(index=False))

top_project_path_cpu = (
    joined.groupby("project", dropna=False)["CPUHours"]
    .sum()
    .sort_values(ascending=False)
    .head(15)
    .reset_index()
)

top_project_path_cpu["CPUHours"] = top_project_path_cpu["CPUHours"].round(2)

print("\nTop Project Paths by CPU Hours")
print(top_project_path_cpu.to_string(index=False))


# =====================================================
# 6. CLUSTER UTILIZATION ITEMS
# =====================================================

print("\n6. CLUSTER UTILIZATION ITEMS")
print("-" * 100)

cluster_by_cluster = (
    cluster.assign(CPUHours=cluster["cpus"] * cluster["ElapsedTime"] / 3600)
    .groupby("Cluster")
    .agg(
        Jobs=("JobID", "count"),
        CPUCount=("cpus", "sum"),
        CPUHours=("CPUHours", "sum"),
        AvgRuntimeSeconds=("ElapsedTime", "mean"),
        P95RuntimeSeconds=("ElapsedTime", lambda x: x.quantile(0.95))
    )
    .reset_index()
)

cluster_by_cluster["CPUHours"] = cluster_by_cluster["CPUHours"].round(2)
cluster_by_cluster["AvgRuntimeSeconds"] = cluster_by_cluster["AvgRuntimeSeconds"].round(2)
cluster_by_cluster["P95RuntimeSeconds"] = cluster_by_cluster["P95RuntimeSeconds"].round(2)

print("\nCluster Summary")
print(cluster_by_cluster.to_string(index=False))

partition_summary = (
    cluster.assign(CPUHours=cluster["cpus"] * cluster["ElapsedTime"] / 3600)
    .groupby(["Cluster", "Partition"])
    .agg(
        Jobs=("JobID", "count"),
        CPUCount=("cpus", "sum"),
        CPUHours=("CPUHours", "sum"),
        AvgRuntimeSeconds=("ElapsedTime", "mean"),
        P95RuntimeSeconds=("ElapsedTime", lambda x: x.quantile(0.95))
    )
    .reset_index()
    .sort_values("Jobs", ascending=False)
)

partition_summary["CPUHours"] = partition_summary["CPUHours"].round(2)
partition_summary["AvgRuntimeSeconds"] = partition_summary["AvgRuntimeSeconds"].round(2)
partition_summary["P95RuntimeSeconds"] = partition_summary["P95RuntimeSeconds"].round(2)

print("\nCluster + Partition Summary")
print(partition_summary.to_string(index=False))


# =====================================================
# 7. RUNTIME ANALYSIS ITEMS
# =====================================================

print("\n7. RUNTIME ANALYSIS ITEMS")
print("-" * 100)

print(f"Average Runtime Seconds : {round(cluster['ElapsedTime'].mean(), 2)}")
print(f"Average Runtime Hours   : {round(cluster['ElapsedTime'].mean() / 3600, 2)}")
print(f"Median Runtime Seconds  : {round(cluster['ElapsedTime'].median(), 2)}")
print(f"Median Runtime Hours    : {round(cluster['ElapsedTime'].median() / 3600, 2)}")
print(f"P90 Runtime Seconds     : {round(cluster['ElapsedTime'].quantile(0.90), 2)}")
print(f"P90 Runtime Hours       : {round(cluster['ElapsedTime'].quantile(0.90) / 3600, 2)}")
print(f"P95 Runtime Seconds     : {round(cluster['ElapsedTime'].quantile(0.95), 2)}")
print(f"P95 Runtime Hours       : {round(cluster['ElapsedTime'].quantile(0.95) / 3600, 2)}")
print(f"Max Runtime Seconds     : {round(cluster['ElapsedTime'].max(), 2)}")
print(f"Max Runtime Hours       : {round(cluster['ElapsedTime'].max() / 3600, 2)}")

long_jobs = (
    cluster.sort_values("ElapsedTime", ascending=False)
    .head(20)
    [
        [
            "JobID",
            "JobName",
            "ClusterUser",
            "Cluster",
            "Partition",
            "ActualStartTime",
            "ActualEndTime",
            "ElapsedTime",
            "cpus"
        ]
    ]
)

print("\nTop 20 Longest Runtime Jobs")
print(long_jobs.to_string(index=False))


# =====================================================
# 8. USER ACTIVITY ITEMS
# =====================================================

print("\n8. USER ACTIVITY ITEMS")
print("-" * 100)

top_sim_users = (
    sim["SMUser"]
    .fillna("Unknown")
    .value_counts()
    .head(15)
    .reset_index()
)

top_sim_users.columns = ["SMUser", "JobCount"]

print("\nTop SimManager Users by Job Count")
print(top_sim_users.to_string(index=False))

top_cluster_users = (
    cluster["ClusterUser"]
    .fillna("Unknown")
    .value_counts()
    .head(15)
    .reset_index()
)

top_cluster_users.columns = ["ClusterUser", "ClusterJobCount"]

print("\nTop Cluster Users by Cluster Job Count")
print(top_cluster_users.to_string(index=False))

top_user_cpu = (
    joined.groupby("SMUser", dropna=False)["CPUHours"]
    .sum()
    .sort_values(ascending=False)
    .head(15)
    .reset_index()
)

top_user_cpu["CPUHours"] = top_user_cpu["CPUHours"].round(2)

print("\nTop Users by CPU Hours")
print(top_user_cpu.to_string(index=False))


# =====================================================
# 9. DOMAIN AND PROJECT MIX ITEMS
# =====================================================

print("\n9. DOMAIN AND PROJECT MIX ITEMS")
print("-" * 100)

domain_jobs = (
    sim["domain"]
    .fillna("Unknown")
    .value_counts()
    .reset_index()
)

domain_jobs.columns = ["domain", "JobCount"]
domain_jobs["JobSharePercent"] = round(domain_jobs["JobCount"] / len(sim) * 100, 2)

print("\nDomain Job Count Share")
print(domain_jobs.to_string(index=False))

domain_cpu = (
    joined.groupby("domain", dropna=False)["CPUHours"]
    .sum()
    .sort_values(ascending=False)
    .reset_index()
)

domain_cpu["CPUHours"] = domain_cpu["CPUHours"].round(2)
domain_cpu["CPUHourSharePercent"] = round(
    domain_cpu["CPUHours"] / domain_cpu["CPUHours"].sum() * 100,
    2
)

print("\nDomain CPU Hour Share")
print(domain_cpu.to_string(index=False))


# =====================================================
# 10. DVP ITEMS
# =====================================================

print("\n10. DVP RELEASE HEALTH ITEMS")
print("-" * 100)

dvp_status = (
    dvp["dvpStatus"]
    .fillna("Unknown")
    .value_counts()
    .reset_index()
)

dvp_status.columns = ["dvpStatus", "Count"]
dvp_status["SharePercent"] = round(dvp_status["Count"] / len(dvp) * 100, 2)

print("\nDVP Status Count")
print(dvp_status.to_string(index=False))

if "domain" in dvp.columns:
    dvp_domain = (
        dvp["domain"]
        .fillna("Unknown")
        .value_counts()
        .reset_index()
    )

    dvp_domain.columns = ["domain", "DVPCount"]

    print("\nDVP Count by Domain")
    print(dvp_domain.to_string(index=False))

if "systemName" in dvp.columns:
    dvp_system = (
        dvp["systemName"]
        .fillna("Unknown")
        .value_counts()
        .head(20)
        .reset_index()
    )

    dvp_system.columns = ["systemName", "DVPCount"]

    print("\nTop DVP Systems")
    print(dvp_system.to_string(index=False))

if "dvpStatus" in dvp.columns:
    failed_dvps = dvp[
        dvp["dvpStatus"]
        .fillna("")
        .str.contains("Not Meeting", case=False, na=False)
    ]

    print("\nDVP Items Not Meeting Target / Performance")
    if len(failed_dvps) == 0:
        print("No failed DVP records found.")
    else:
        cols = [
            "dvpName",
            "dvpProject",
            "domain",
            "releasedDate",
            "dvpStatus",
            "systemName",
            "releasedBy",
            "projectGateway",
            "dvpItemName",
            "releaseType"
        ]

        cols = [col for col in cols if col in failed_dvps.columns]

        print(failed_dvps[cols].to_string(index=False))


# =====================================================
# DONE
# =====================================================

print("\n" + "=" * 100)
print("PRINT COMPLETE")
print("=" * 100)