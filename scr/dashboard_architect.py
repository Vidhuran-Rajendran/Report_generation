import json
import subprocess
import pandas as pd

# ==========================================================
# LOAD WEEKLY FILES
# ==========================================================

cluster = pd.read_csv("cluster.csv")
sim = pd.read_csv("sim.csv")
dvp = pd.read_csv("dvp.csv")

# ==========================================================
# BUILD DATA PROFILE
# ==========================================================

def build_profile(df, name):

    profile = {
        "table": name,
        "shape": {
            "rows": len(df),
            "columns": len(df.columns)
        },
        "columns": {},
        "sample_data": (
            df.head(20)
            .fillna("")
            .astype(str)
            .to_dict("records")
        )
    }

    for col in df.columns:

        profile["columns"][col] = {
            "dtype": str(df[col].dtype),
            "unique_values": int(df[col].nunique())
        }

    return profile

data_profile = {
    "JobClusterStat":
        build_profile(cluster, "JobClusterStat"),

    "JobSimManagerStat":
        build_profile(sim, "JobSimManagerStat"),

    "dvpData":
        build_profile(dvp, "dvpData")
}

# ==========================================================
# SAVE PROFILE
# ==========================================================

with open(
    "dataset_profile.json",
    "w",
    encoding="utf-8"
) as f:
    json.dump(
        data_profile,
        f,
        indent=2
    )

print("Dataset profile created")

# ==========================================================
# PROMPT
# ==========================================================

prompt = f"""
You are a world-class Data Visualization Architect.

You are designing a WEEKLY EXECUTIVE DASHBOARD for:

- Engineering Director
- Simulation Director
- HPC Operations Lead
- Program Managers
- CAE Managers

The goal is not to create basic graphs.

The goal is to create the BEST POSSIBLE executive report
that tells a weekly story.

==================================================
AVAILABLE DATA
==================================================

{json.dumps(data_profile, indent=2)}

==================================================
TASKS
==================================================

Analyse the datasets.

Determine:

1. Most important KPIs
2. Most important trends
3. Most important bottlenecks
4. Most important anomalies
5. Resource utilization metrics
6. Capacity planning metrics
7. DVP progress metrics
8. User productivity metrics

For each recommendation provide:

- Why it matters
- Business value
- Executive action

==================================================
VISUALIZATION REQUIREMENTS
==================================================

Choose the BEST visualization types.

Possible charts:

- Heatmap
- Treemap
- Sankey
- Sunburst
- Funnel
- Waterfall
- Bubble Chart
- Area Chart
- Box Plot
- Radar
- Timeline
- KPI Cards

Do NOT use pie charts unless unavoidable.

==================================================
DESIGN REQUIREMENTS
==================================================

Create:

1. Dashboard Layout
2. Storytelling Flow
3. KPIs
4. Best Visualizations
5. Modern UI Theme
6. Color Palette
7. Typography
8. Sections

The design should be better than:

- Power BI
- Fabric
- Datadog
- Grafana
- Tableau Executive Dashboard

==================================================
OUTPUT FORMAT
==================================================

Return in the following structure:

# EXECUTIVE STORY

# KPI RECOMMENDATIONS

# VISUALIZATION PLAN

# DASHBOARD LAYOUT

# COLOR PALETTE

# HTML STRUCTURE

# CSS DESIGN SYSTEM

# JAVASCRIPT ARCHITECTURE

# FINAL RECOMMENDATIONS

"""

# ==========================================================
# CALL GEMINI CLI
# ==========================================================

print("Calling Gemini...")

result = subprocess.run(
    [
        "gemini",
        "-p",
        prompt
    ],
    capture_output=True,
    text=True,
    encoding="utf-8"
)

response = result.stdout

# ==========================================================
# SAVE RESULT
# ==========================================================

with open(
    "gemini_dashboard_blueprint.md",
    "w",
    encoding="utf-8"
) as f:

    f.write(response)

print(
    "Dashboard blueprint saved to "
    "gemini_dashboard_blueprint.md"
)

# ==========================================================
# PREVIEW
# ==========================================================

print("\n")
print("=" * 80)
print("GEMINI RESPONSE")
print("=" * 80)
print(response[:5000])