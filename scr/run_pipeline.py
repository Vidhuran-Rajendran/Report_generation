"""
run_pipeline.py

Creates a date-time output folder and runs the complete weekly report pipeline.

Output example:
outputs/2026-08-13_09-20-30/
    weekly_data.json
    domain_report_data.json
    report_spec.json
    domain_weekly_report.pptx
"""

import os
import sys
from pathlib import Path
from datetime import datetime


def create_run_folder():
    script_dir = Path(__file__).resolve().parent

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

    output_root = script_dir / "outputs"
    run_dir = output_root / timestamp

    run_dir.mkdir(parents=True, exist_ok=True)

    return script_dir, run_dir


def main():
    script_dir, run_dir = create_run_folder()

    # Add script folder to Python import path
    sys.path.insert(0, str(script_dir))

    # Change working directory to output folder
    os.chdir(run_dir)

    print("=" * 90)
    print("DOMAIN-WISE WEEKLY SIMULATION REPORT PIPELINE")
    print("=" * 90)
    print(f"Output folder: {run_dir}")
    print("=" * 90)

    from extract_weekly_data import extract
    from domain_project_dvp_analysis import build_domain_report
    from gemini_analyze import analyze
    # New generic builder (all variants, 4 domains, reconciled totals).
    # Set LEGACY_PPT=1 to use the old build_ppt.py instead.
    if os.environ.get("LEGACY_PPT") == "1":
        from build_ppt import build
    else:
        from report_builder import build

    print("\nStep 1: Extract weekly full-day data")
    extract()

    print("\nStep 2: Build domain/project/DVP analytics")
    build_domain_report()

    print("\nStep 3: Generate Gemini domain-wise insights")
    try:
        analyze()
    except Exception as exc:
        print(f"[warning] Step 3 (Gemini) failed: {exc}. Proceeding to Step 4.")

    print("\nStep 4: Build PowerPoint")
    ppt_result = build()

    print("\nDone")
    print(f"Output folder: {run_dir}")
    domain_reports = ppt_result.get("domain_reports", []) if isinstance(ppt_result, dict) else []
    project_reports = ppt_result.get("project_reports", []) if isinstance(ppt_result, dict) else []
    print(f"Domain-wise reports: {len(domain_reports)}")
    print(f"Project-wise reports: {len(project_reports)}")
    print(f"Domain folder: {run_dir / 'domain_wise'}")
    print(f"Project folder: {run_dir / 'project_wise'}")


if __name__ == "__main__":
    main()