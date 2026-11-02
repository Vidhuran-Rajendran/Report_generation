import json
import os
import re
import shutil
import subprocess
from pathlib import Path

ENV_PATH = Path(__file__).resolve().with_name(".env")

def load_local_env(env_path=ENV_PATH):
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

WEEKLY_DATA_PATH = Path("weekly_data.json")
DOMAIN_DATA_PATH = Path("domain_report_data.json")
SPEC_PATH = Path("report_spec.json")

MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash")




def extract_json_from_text(text):
    if not text:
        raise ValueError("Empty Gemini response")

    cleaned = text.strip()

    cleaned = cleaned.removeprefix("```json").strip()
    cleaned = cleaned.removeprefix("```").strip()
    cleaned = cleaned.removesuffix("```").strip()

    try:
        return json.loads(cleaned)
    except Exception:
        pass

    match = re.search(r"\{[\s\S]*\}", cleaned)

    if match:
        return json.loads(match.group(0))

    raise ValueError("Could not extract JSON from Gemini response")


def build_approved_summary(domain_data):
    """Remove raw rows before sending data for wording generation."""
    summary = {
        "week_start": domain_data.get("week_start"),
        "week_end": domain_data.get("week_end"),
        "overall": domain_data.get("overall", {}),
        "domains": [],
    }
    for domain in domain_data.get("domains", []):
        item = {
            "domain": domain.get("domain"),
            "summary": domain.get("summary", {}),
            "latest_status": domain.get("latest_status", {}),
            "projects": [],
        }
        for project in domain.get("projects", []):
            item["projects"].append({
                "project_code": project.get("project_code"),
                "latest_status": project.get("latest_status", {}),
                "weekly_release": project.get("weekly_release", {}),
                "weekly_resource": project.get("weekly_resource", {}),
            })
        summary["domains"].append(item)
    return summary


def build_report_figures(weekly_data):
    """Domain figures taken from the SAME model that draws the slides, so commentary matches the decks."""
    try:
        import report_builder as rb
        model = rb.Model(weekly_data)
    except Exception as exc:  # builder unavailable: fall back to the analytics summary only
        print(f"[gemini-info] report figures unavailable ({exc}); using analytics summary only", flush=True)
        return None
    out = []
    for dom in model.domains():
        units = model.select(domain=dom)
        o, w, d = rb.agg(units, "overall"), rb.agg(units, "weekly"), rb.agg(units, "old")
        projects = []
        for pj in sorted({u.project for u in units}):
            us = [u for u in units if u.project == pj]
            po, pw, pd_ = rb.agg(us, "overall"), rb.agg(us, "weekly"), rb.agg(us, "old")
            projects.append({"project": pj, "applicable_dvps": rb.total(po), "not_meeting_overall": rb.gaps(po),
                             "released_latest_revision": rb.total(pw), "released_old_revisions": rb.total(pd_),
                             "not_meeting_latest_revision": rb.gaps(pw)})
        rate = rb.pass_rate(o)
        out.append({"domain": rb.domain_label(dom),
                    "applicable_dvps": rb.total(o), "meeting_overall": o["meeting"],
                    "not_meeting_overall": rb.gaps(o), "not_initiated_overall": o["not_init"],
                    "overall_pass_rate_pct": None if rate is None else round(rate, 1),
                    "last_week_latest_revision_dvps": rb.total(w), "last_week_old_revision_releases": rb.total(d),
                    "last_week_total_releases": rb.total(w) + rb.total(d),
                    "last_week_latest_not_meeting": rb.gaps(w), "projects": projects})
    return out


def build_prompt(data):
    return f"""
You are a Principal Engineering Analytics Consultant.

Create a domain-wise weekly executive report for Simulation Operations,
HPC utilization, project workload, and DVP release progress.

Use the given approved summary exactly. Do not invent numbers.
When "report_figures" is present it is the authoritative source for every DVP count
(applicable, meeting, not meeting, last-week latest-revision releases, old-revision releases,
total releases). Quote only those figures; ignore any conflicting DVP counts elsewhere.
Use the domain names from report_figures (Crash and Occupant Safety are separate domains).
"Latest released status" is the authoritative DVP position as of the report cutoff.
"Weekly release" is movement during the selected week.
Do not infer resolution from simulation completion or reruns.
Do not calculate or change ATTENTION, ACTIVITY IN PROGRESS, ON TRACK, or NO ACTIVITY.
Only improve executive wording.

DATA:
{json.dumps(data, indent=2)}

Report requirement:

1. Overall executive summary.
2. Overall operational recommendations.
3. For each domain:

   - Top 3 critical issues.
   - Top 3 executive remarks.

Executive remarks should be VP/President level.

Critical issues should:
- be short
- avoid DVP IDs
- avoid simulation filenames
- avoid technical logs
- maximum 10 words each

Executive remarks should:
- focus on business impact
- focus on project health
- maximum 12 words each

Important:
- Use CPU-hours for compute consumption.
- Use job count for activity.
- Do not call CPU Count as CPU-hours.
- If a claim cannot be directly proven, use cautious wording.
- Return only valid JSON.
- No markdown.
- No code fences.
For every domain:

Identify:
1. Top critical issues this week
2. Key executive observations

Use business language.

Bad:
RDZ115-D-0402-001 failed

Good:
Lower control arm strength risk

Bad:
Runtime exceeded 25432 seconds

Good:
Long-running simulations affecting throughput

Return exactly this JSON schema:

{{
  "title": "Domain Wise Weekly Simulation Executive Report",
  "subtitle": "week range",
  "executive_summary": "2 to 4 sentence summary",
  "overall_insights": [
    "string",
    "string",
    "string"
  ],
  "overall_recommendations": [
    "string",
    "string",
    "string"
  ],
  "domains": [
    {{
  "domain": "domain name",
  "critical_issues": [
    "string",
    "string",
    "string"
  ],
  "executive_remarks": [
    "string",
    "string",
    "string"
  ]
    }}
  ],
  "final_actions": [
    "string",
    "string",
    "string",
    "string"
  ]
}}
"""


def fallback_spec(data):
    domain_items = []

    for d in data["domain_report_data"].get("domains", []):
        domain_items.append({
    "domain": d.get("domain", ""),
    "critical_issues": [
        "No critical issues identified"
    ],
    "executive_remarks": [
        "Domain workload reviewed",
        "Resource utilization monitored",
        "No major concerns identified"
    ]
})

    return {
        "title": "Domain Wise Weekly Simulation Executive Report",
        "subtitle": f"{data['domain_report_data'].get('week_start')} to {data['domain_report_data'].get('week_end')}",
        "executive_summary": "This report summarizes weekly simulation activity by domain, project, CPU-hours, users, runtime behavior, and DVP release status.",
        "overall_insights": [
            "Use CPU-hours to understand compute consumption.",
            "Use job count to understand activity.",
            "Domain-wise project and DVP tracking helps identify delivery and capacity risks."
        ],
        "overall_recommendations": [
            "Review high CPU-hour projects.",
            "Resolve DVPs not meeting performance.",
            "Monitor runtime outliers."
        ],
        "domains": domain_items,
        "final_actions": [
            "Review project-wise CPU-hour consumption.",
            "Review failed DVPs domain-wise.",
            "Investigate runtime outliers.",
            "Plan capacity for high-demand domains."
        ]
    }


def analyze():
    if not WEEKLY_DATA_PATH.exists():
        raise FileNotFoundError("weekly_data.json not found")

    if not DOMAIN_DATA_PATH.exists():
        raise FileNotFoundError("domain_report_data.json not found")

    weekly_data = json.loads(WEEKLY_DATA_PATH.read_text(encoding="utf-8"))
    domain_data = json.loads(DOMAIN_DATA_PATH.read_text(encoding="utf-8"))

    combined_data = {
        "domain_report_data": build_approved_summary(domain_data)
    }
    figures = build_report_figures(weekly_data)
    if figures:
        combined_data["report_figures"] = figures

    prompt = build_prompt(combined_data)

    spec = None
    gemini_command = os.getenv("GEMINI_CLI_COMMAND", "gemini")
    gemini_executable = shutil.which(gemini_command)
    if gemini_executable:
        try:
            print(f"[gemini-cli] Calling {gemini_executable} ({MODEL})...", flush=True)
            # Pass workspace trust to bypass headless trust check
            env = os.environ.copy()
            env["GEMINI_CLI_TRUST_WORKSPACE"] = "true"
            # Vertex AI mode when a Google Cloud project is configured (work accounts cannot use the
            # free Code Assist tier). Set GOOGLE_GENAI_USE_VERTEXAI=false in .env to opt out.
            if env.get("GOOGLE_CLOUD_PROJECT") and not env.get("GEMINI_API_KEY")                     and env.get("GOOGLE_GENAI_USE_VERTEXAI", "true").lower() != "false":
                env["GOOGLE_GENAI_USE_VERTEXAI"] = "true"
                # The user-level CLI setting may force the free "Code Assist" login; a workspace
                # setting in the run folder switches this tool to Vertex AI (project from .env).
                ws = Path(".gemini")
                ws.mkdir(exist_ok=True)
                (ws / "settings.json").write_text(
                    json.dumps({"security": {"auth": {"selectedType": "vertex-ai"}}}, indent=2), encoding="utf-8")
            
            # Fix: Pass the large prompt safely via stdin (input parameter) 
            # instead of exposing it as a direct command-line argument string.
            command = [gemini_executable, "--output-format", "json"]
            process = subprocess.run(
                command, 
                input=prompt, 
                capture_output=True, 
                text=True, 
                encoding="utf-8", 
                timeout=300, 
                check=False,
                shell=True,
                env=env
            )
            
            if process.returncode != 0:
                raise RuntimeError(process.stderr.strip() or f"Gemini CLI exit code {process.returncode}")
            raw = process.stdout.strip()
            parsed = json.loads(raw)
            
            if isinstance(parsed, dict) and isinstance(parsed.get("response"), str):
                spec = extract_json_from_text(parsed["response"])
            elif isinstance(parsed, dict) and "domains" in parsed:
                spec = parsed
            else:
                spec = extract_json_from_text(raw)
            print("[gemini-cli] Analysis completed successfully", flush=True)
            spec["_source"] = "gemini"
        except Exception as exc:
            print(f"[gemini-warning] Gemini CLI failed: {exc}. Using fallback spec.", flush=True)
            if "IneligibleTier" in str(exc) or "authenticat" in str(exc).lower():
                print("[gemini-hint] Account not eligible for the free Gemini tier. Set GEMINI_API_KEY "
                      "(Google AI Studio key) in scr/.env, then re-run.", flush=True)
    else:
        print(f"[gemini-info] Gemini CLI '{gemini_command}' not found; using fallback spec.", flush=True)
    if spec is None:
        spec = fallback_spec(combined_data)
        spec["_source"] = "fallback"

    SPEC_PATH.write_text(
        json.dumps(spec, indent=2),
        encoding="utf-8"
    )

    print(f"Wrote {SPEC_PATH}")
    return SPEC_PATH


if __name__ == "__main__":
    analyze()