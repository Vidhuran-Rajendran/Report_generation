#!/usr/bin/env python3
"""
Gemini-assisted validation of all weekly PPTs against simmanager.db.

The database comparison is deterministic. Gemini only reviews and classifies
findings as INFO, MILD, MODERATE, or BIG_ERROR and writes a readable report.

Requirements:
    pip install python-pptx google-genai

Environment:
    set GEMINI_API_KEY=your_key

Run:
    python gemini_ppt_validator.py ^
      --db "\\\\10.204.74.174\\database\\simmanager.db" ^
      --root "."

Outputs:
    gemini_validation_report.txt
    gemini_validation_report.json
"""

import argparse
import json
import os
import re
import sqlite3
import sys
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path

from pptx import Presentation

try:
    from google import genai
except ImportError:
    genai = None


def args_parser():
    p = argparse.ArgumentParser()
    p.add_argument("--db", required=True)
    p.add_argument("--root", default=".")
    p.add_argument("--model", default="gemini-2.5-flash")
    p.add_argument("--no-gemini", action="store_true")
    return p.parse_args()


def norm_project(v):
    v = str(v or "").strip().upper()
    return v[2:] if v.startswith("RD") else v


def norm_domain(v):
    k = str(v or "").strip().upper().replace(" ", "_")
    return {
        "CRASH_OCCUPANTSAFETY": "CRASH", "CRASH": "CRASH",
        "AD_DURABILITY": "AD-DURABILITY", "AD-DURABILITY": "AD-DURABILITY",
        "AD_CFD": "CFD", "AD-CFD": "CFD", "FD_CFD": "CFD",
        "FD-CFD": "CFD", "CAE_CFD": "CFD", "CFD": "CFD",
    }.get(k, k.replace("_", "-"))


def compact(v):
    return re.sub(r"\s+", " ", str(v or "")).strip()


def slide_text(slide):
    out = []
    for sh in slide.shapes:
        if getattr(sh, "has_text_frame", False) and compact(sh.text):
            out.append(compact(sh.text))
        if getattr(sh, "has_table", False):
            for row in sh.table.rows:
                for c in row.cells:
                    if compact(c.text):
                        out.append(compact(c.text))
    return "\n".join(out)


def dates_from_name(path):
    m = re.search(r"([A-Za-z]{3})_(\d{2})_to_(\d{2})_(\d{4})", path.stem)
    if m:
        mon, d1, d2, year = m.groups()
        return (datetime.strptime(f"{year}-{mon}-{d1}", "%Y-%b-%d"),
                datetime.strptime(f"{year}-{mon}-{d2}", "%Y-%b-%d"))
    m = re.search(r"([A-Za-z]{3})_(\d{2})_to_([A-Za-z]{3})_(\d{2})_(\d{4})", path.stem)
    if m:
        m1, d1, m2, d2, year = m.groups()
        return (datetime.strptime(f"{year}-{m1}-{d1}", "%Y-%b-%d"),
                datetime.strptime(f"{year}-{m2}-{d2}", "%Y-%b-%d"))
    raise ValueError("week dates not found in filename")


def identity(text):
    first = compact(text.splitlines()[0] if text else "")
    m = re.search(r"([^|]+)\|\s*(CRASH|AD-DURABILITY|CFD)\s+DOMAIN RESOURCE STATUS", first, re.I)
    return (compact(m.group(1)), norm_domain(m.group(2))) if m else (None, None)


def query(conn, start, end):
    conn.row_factory = sqlite3.Row
    return conn.execute("""
      SELECT projectCode, domain, SMUser, DVPName, loopCode, SMStartTime
      FROM JobSimManagerStat
      WHERE datetime(SMStartTime) >= datetime(?) AND datetime(SMStartTime) < datetime(?)
    """, (start.strftime("%Y-%m-%d %H:%M:%S"), end.strftime("%Y-%m-%d %H:%M:%S"))).fetchall()


def filtered(rows, project, domain):
    return [r for r in rows if norm_project(r["projectCode"]) == norm_project(project)
            and norm_domain(r["domain"]) == norm_domain(domain)]


def top_counts(rows, field, limit):
    c = defaultdict(int)
    for r in rows:
        c[compact(r[field]) or "Blank"] += 1
    return sorted(c.items(), key=lambda x: x[1], reverse=True)[:limit]


def quarterly(rows):
    c = defaultdict(int)
    for r in rows:
        try:
            dt = datetime.fromisoformat(compact(r["SMStartTime"]))
        except ValueError:
            continue
        y, w, _ = dt.isocalendar()
        c[f"{y}-W{w:02d}"] += 1
    return sorted(c.items())[-14:]


def has_label(text, label):
    u = compact(text).upper()
    return any(x and x in u for x in {compact(label).upper(), compact(label)[:15].upper(), compact(label)[:11].upper()})


def has_value(text, value):
    return bool(re.search(rf"(?<!\d){int(value)}(?!\d)", text))


def inspect_ppt(path, conn):
    start, sunday = dates_from_name(path)
    end = sunday + timedelta(days=1)
    qstart = datetime(sunday.year, ((sunday.month - 1)//3)*3 + 1, 1)
    weekly_all = query(conn, start, end)
    quarter_all = query(conn, qstart, end)
    prs = Presentation(str(path))
    findings = []

    for sn, slide in enumerate(prs.slides, 1):
        text = slide_text(slide)
        if "DOMAIN RESOURCE STATUS" not in text.upper():
            continue
        project, domain = identity(text)
        if not project or not domain:
            findings.append({"slide": sn, "severity": "BIG_ERROR", "type": "identity", "detail": "Project/domain title not detected"})
            continue
        wr = filtered(weekly_all, project, domain)
        qr = filtered(quarter_all, project, domain)
        if domain == "CFD" and not wr and not qr:
            findings.append({"slide": sn, "severity": "INFO", "type": "empty_cfd", "detail": "No CFD DB rows; empty CFD slide is valid"})
            continue

        checks = [
            ("Jobs by Loop Code", top_counts(wr, "loopCode", 6)),
            ("Project vs User ID", top_counts(wr, "SMUser", 5)),
            ("Project vs DVP Reference", top_counts(wr, "DVPName", 5)),
        ]
        for chart, items in checks:
            for label, val in items:
                if not has_label(text, label) or not has_value(text, val):
                    findings.append({"slide": sn, "severity": "BIG_ERROR", "type": "weekly_data", "chart": chart,
                                     "detail": f"Expected {label}={val} not found", "project": project, "domain": domain})

        # PPT intentionally labels alternate points when there are more than 8 weeks.
        weeks = quarterly(qr)
        visible = weeks if len(weeks) <= 8 else [x for i, x in enumerate(weeks) if i % 2 == 0]
        for label, val in visible:
            if not has_label(text, label):
                findings.append({"slide": sn, "severity": "MILD", "type": "quarter_label",
                                 "detail": f"Visible quarterly label {label} not found", "project": project, "domain": domain})
            if not has_value(text, val):
                findings.append({"slide": sn, "severity": "MODERATE", "type": "quarter_value",
                                 "detail": f"Quarterly value {label}={val} not found", "project": project, "domain": domain})
    return findings


def gemini_review(findings, model):
    if genai is None:
        return None, "google-genai is not installed"
    PROJECT_ID = "hpc-mrv-mum-prd-250928"
    LOCATION = "us-central1"
    MODEL = "gemini-2.5-flash"

    if not PROJECT_ID:
        return (None,"GOOGLE_CLOUD_PROJECT is not set",)

    client = genai.Client(
        vertexai=True,
        project=PROJECT_ID,
        location=LOCATION,
    )
    prompt = """You are reviewing deterministic PPT-vs-database validation findings.
Do not change database facts. Classify impact using exactly INFO, MILD, MODERATE, BIG_ERROR.
Rules: missing weekly chart label/value is BIG_ERROR; missing quarterly numeric value is MODERATE;
missing alternate quarterly label is MILD; empty CFD with no DB rows is INFO.
Return concise JSON with keys overall_severity, executive_summary, critical_files, recommendations.
Findings:\n""" + json.dumps(findings, ensure_ascii=False)
    response = client.models.generate_content(model=model, contents=prompt)
    return response.text, None


def main():
    a = args_parser()
    root, db = Path(a.root), Path(a.db)
    ppts = sorted(p for p in root.rglob("*.pptx") if not p.name.startswith("~$") and ".orig." not in p.name.lower())
    all_results = []
    with sqlite3.connect(str(db)) as conn:
        for ppt in ppts:
            try:
                findings = inspect_ppt(ppt, conn)
                all_results.append({"file": str(ppt), "findings": findings})
            except Exception as exc:
                all_results.append({"file": str(ppt), "findings": [{"severity": "BIG_ERROR", "type": "validator", "detail": str(exc)}]})

    flat = [{"file": r["file"], **f} for r in all_results for f in r["findings"]]
    counts = {s: sum(f.get("severity") == s for f in flat) for s in ("BIG_ERROR", "MODERATE", "MILD", "INFO")}
    gemini_text, gemini_error = (None, "disabled") if a.no_gemini else gemini_review(flat, a.model)

    report = {"database": str(db), "root": str(root), "ppt_count": len(ppts),
              "severity_counts": counts, "files": all_results,
              "gemini_review": gemini_text, "gemini_error": gemini_error}
    (root / "gemini_validation_report.json").write_text(json.dumps(report, indent=2), encoding="utf-8")

    lines = ["GEMINI PPT DATA VALIDATION", "="*72,
             f"PPT files: {len(ppts)}", f"BIG ERROR: {counts['BIG_ERROR']}",
             f"MODERATE: {counts['MODERATE']}", f"MILD: {counts['MILD']}", f"INFO: {counts['INFO']}", ""]
    for item in all_results:
        serious = [f for f in item["findings"] if f.get("severity") != "INFO"]
        label = "PASS" if not serious else max((f["severity"] for f in serious), key=lambda x: ("MILD","MODERATE","BIG_ERROR").index(x))
        lines.append(f"[{label}] {item['file']}")
        for f in item["findings"]:
            lines.append(f"  [{f['severity']}] slide {f.get('slide','-')}: {f['detail']}")
    if gemini_text:
        lines += ["", "GEMINI REVIEW", "-"*72, gemini_text]
    elif gemini_error and gemini_error != "disabled":
        lines += ["", f"Gemini review unavailable: {gemini_error}"]
    (root / "gemini_validation_report.txt").write_text("\n".join(lines), encoding="utf-8")
    print("\n".join(lines))
    return 1 if counts["BIG_ERROR"] else 0


if __name__ == "__main__":
    sys.exit(main())
