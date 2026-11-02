import json
import subprocess
from pathlib import Path

import pandas as pd
import plotly.express as px
from google.cloud import storage

# =========================================================
# CONFIG
# =========================================================

PROJECT_ID = "hpc-mrv-mum-prd-250928"
BUCKET_NAME = "methods-ai-report"

# =========================================================
# DOWNLOAD FILES
# =========================================================

client = storage.Client(project=PROJECT_ID)
bucket = client.bucket(BUCKET_NAME)

files = {
    "cluster.csv": "weekly_reports/job_cluster_weekly.csv",
    "sim.csv": "weekly_reports/sim_manager_weekly.csv",
    "dvp.csv": "weekly_reports/dvp_weekly.csv"
}

for local_file, gcs_file in files.items():
    bucket.blob(gcs_file).download_to_filename(local_file)

print("Downloaded weekly files")

# =========================================================
# LOAD DATA
# =========================================================

cluster = pd.read_csv("cluster.csv")
sim = pd.read_csv("sim.csv")
dvp = pd.read_csv("dvp.csv")

# =========================================================
# DATES
# =========================================================

if "SMStartTime" in sim.columns:
    sim["SMStartTime"] = pd.to_datetime(sim["SMStartTime"])

if "ActualStartTime" in cluster.columns:
    cluster["ActualStartTime"] = pd.to_datetime(
        cluster["ActualStartTime"]
    )

# =========================================================
# KPI CALCULATIONS
# =========================================================

total_jobs = len(sim)

active_users = (
    sim["SMUser"].nunique()
    if "SMUser" in sim.columns else 0
)

projects = (
    sim["project"].nunique()
    if "project" in sim.columns else 0
)

domains = (
    sim["domain"].nunique()
    if "domain" in sim.columns else 0
)

cpu_usage = (
    cluster["cpus"].sum()
    if "cpus" in cluster.columns else 0
)

avg_runtime = (
    cluster["ElapsedTime"].mean() / 3600
    if "ElapsedTime" in cluster.columns else 0
)

dvp_count = len(dvp)

# =========================================================
# AGGREGATIONS
# =========================================================

top_projects = (
    sim.groupby("project")
    .size()
    .reset_index(name="Jobs")
    .sort_values("Jobs", ascending=False)
    .head(15)
)

top_users = (
    sim.groupby("SMUser")
    .size()
    .reset_index(name="Jobs")
    .sort_values("Jobs", ascending=False)
    .head(15)
)

domain_dist = (
    sim.groupby("domain")
    .size()
    .reset_index(name="Jobs")
)

cluster_usage = (
    cluster.groupby("Cluster")["cpus"]
    .sum()
    .reset_index()
)

# =========================================================
# PLOTLY CHARTS
# =========================================================

treemap_fig = px.treemap(
    top_projects,
    path=["project"],
    values="Jobs",
    title="Project Consumption"
)

user_fig = px.bar(
    top_users,
    x="SMUser",
    y="Jobs",
    color="Jobs",
    title="Top Users"
)

domain_fig = px.sunburst(
    domain_dist,
    path=["domain"],
    values="Jobs",
    title="Domain Distribution"
)

cluster_fig = px.bar(
    cluster_usage,
    x="Cluster",
    y="cpus",
    color="cpus",
    title="Cluster Utilization"
)

treemap_html = treemap_fig.to_html(full_html=False)
user_html = user_fig.to_html(full_html=False)
domain_html = domain_fig.to_html(full_html=False)
cluster_html = cluster_fig.to_html(full_html=False)

# =========================================================
# GEMINI PROMPT
# =========================================================

summary = {
    "Total Jobs": int(total_jobs),
    "Users": int(active_users),
    "Projects": int(projects),
    "Domains": int(domains),
    "CPU": int(cpu_usage),
    "DVPs": int(dvp_count),
    "Average Runtime": round(avg_runtime, 2)
}

prompt = f"""
You are Head of Simulation and Methods.

Weekly statistics:

{json.dumps(summary, indent=2)}

Top Projects:

{top_projects.to_json(orient='records')}

Top Users:

{top_users.to_json(orient='records')}

Return:

# Executive Summary

# Key Achievements

# Bottlenecks

# Resource Utilization

# Recommendations

Use HTML formatting with bullet points.
"""

# =========================================================
# GEMINI CLI
# =========================================================

try:

    result = subprocess.run(
        ["gemini", "-p", prompt],
        capture_output=True,
        text=True
    )

    gemini_insight = result.stdout

except Exception as e:

    gemini_insight = f"""
    <h2>Gemini Error</h2>
    <pre>{e}</pre>
    """

# =========================================================
# HTML DASHBOARD
# =========================================================

html = f"""
<!DOCTYPE html>
<html>

<head>

<meta charset="utf-8">

<title>Weekly Simulation Report</title>

https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap.min.css

<style>

body {{
    background:#0f172a;
    color:white;
}}

.kpi {{
    background:#1e293b;
    border-radius:15px;
    padding:20px;
    text-align:center;
    box-shadow:0 0 10px rgba(0,0,0,0.3);
}}

.section {{
    background:#1e293b;
    padding:20px;
    margin-top:20px;
    border-radius:15px;
}}

h1,h2 {{
    color:#60a5fa;
}}

</style>

</head>

<body>

<div class="container-fluid p-4">

<h1>Weekly Simulation Analytics Report</h1>

<div class="row mt-4">

<div class="col-md-2">
<div class="kpi">
<h4>Jobs</h4>
<h1>{total_jobs}</h1>
</div>
</div>

<div class="col-md-2">
<div class="kpi">
<h4>Users</h4>
<h1>{active_users}</h1>
</div>
</div>

<div class="col-md-2">
<div class="kpi">
<h4>Projects</h4>
<h1>{projects}</h1>
</div>
</div>

<div class="col-md-2">
<div class="kpi">
<h4>Domains</h4>
<h1>{domains}</h1>
</div>
</div>

<div class="col-md-2">
<div class="kpi">
<h4>CPU</h4>
<h1>{cpu_usage}</h1>
</div>
</div>

<div class="col-md-2">
<div class="kpi">
<h4>DVPs</h4>
<h1>{dvp_count}</h1>
</div>
</div>

</div>

<div class="section">
<h2>Executive Insights</h2>
{gemini_insight}
</div>

<div class="section">
{treemap_html}
</div>

<div class="section">
{user_html}
</div>

<div class="section">
{domain_html}
</div>

<div class="section">
{cluster_html}
</div>

</div>

</body>
</html>
"""

Path("weekly_report.html").write_text(
    html,
    encoding="utf-8"
)

print("Generated weekly_report.html")