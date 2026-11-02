#!/usr/bin/env python3
"""
validate_ppt_data.py

Simple validator that compares database values with every generated PowerPoint
in the consolidated root, domain_wise folder, and project_wise folder.
It checks the four database charts on each Domain Resource Status slide:

1. Jobs by Loop Code
2. Project vs User ID
3. Project vs DVP Reference
4. Quarterly Job Submission Overview

Requirements:
    pip install python-pptx

Examples:
    python validate_ppt_data.py ^
        --db "\\\\10.204.74.174\\database\\simmanager.db" ^
        --ppt "D101_weekly_report_Sep_14_to_20_2026.pptx"

    python validate_ppt_data.py --db simmanager.db --ppt report.pptx ^
        --start 2026-09-14 --end 2026-09-20

Notes:
- --end is inclusive. The SQL query internally uses the following day as the
  exclusive boundary.
- The reporting dates are automatically read from filenames such as
  Sep_14_to_20_2026 when --start and --end are omitted.
- Project codes with and without RD are treated as equal.
- AD-CFD and FD-CFD are treated as CFD.
"""

import argparse
import re
import sqlite3
import sys
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path

from pptx import Presentation


RESOURCE_MARKER = "DOMAIN RESOURCE STATUS"


def parse_args():
    parser = argparse.ArgumentParser(
        description="Compare JobSimManagerStat database values with a generated PPT."
    )
    parser.add_argument("--db", required=True, help="Path to simmanager.db")
    parser.add_argument(
        "--root",
        default=".",
        help=(
            "Weekly output folder containing the consolidated PPT, "
            "domain_wise folder, and project_wise folder."
        ),
    )
    parser.add_argument(
        "--ppt",
        default="",
        help="Optional single PPTX file. If omitted, all PPTX files under --root are checked.",
    )
    parser.add_argument("--start", default="", help="Reporting Monday: YYYY-MM-DD")
    parser.add_argument("--end", default="", help="Reporting Sunday, inclusive: YYYY-MM-DD")
    parser.add_argument(
        "--quarter-start",
        default="",
        help="Optional quarter start: YYYY-MM-DD. Default is derived from report end.",
    )
    return parser.parse_args()


def normalize_project(value):
    value = str(value or "").strip().upper()
    return value[2:] if value.startswith("RD") else value


def normalize_domain(value):
    key = str(value or "").strip().upper().replace(" ", "_")
    aliases = {
        "CRASH_OCCUPANTSAFETY": "CRASH",
        "CRASH_OCCUPANT_SAFETY": "CRASH",
        "CRASH": "CRASH",
        "AD-DURABILITY": "AD-DURABILITY",
        "AD_DURABILITY": "AD-DURABILITY",
        "AD-CFD": "CFD",
        "AD_CFD": "CFD",
        "FD-CFD": "CFD",
        "FD_CFD": "CFD",
        "CAE-CFD": "CFD",
        "CAE_CFD": "CFD",
        "CFD": "CFD",
    }
    return aliases.get(key, key.replace("_", "-"))


def compact_text(value):
    return re.sub(r"\s+", " ", str(value or "")).strip()


def slide_text(slide):
    parts = []
    for shape in slide.shapes:
        if getattr(shape, "has_text_frame", False):
            value = compact_text(shape.text)
            if value:
                parts.append(value)
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    value = compact_text(cell.text)
                    if value:
                        parts.append(value)
    return "\n".join(parts)


def parse_dates_from_filename(path):
    name = path.stem
    same_month = re.search(
        r"([A-Za-z]{3})_(\d{2})_to_(\d{2})_(\d{4})", name
    )
    if same_month:
        month, start_day, end_day, year = same_month.groups()
        start = datetime.strptime(f"{year}-{month}-{start_day}", "%Y-%b-%d")
        end = datetime.strptime(f"{year}-{month}-{end_day}", "%Y-%b-%d")
        return start, end

    cross_month = re.search(
        r"([A-Za-z]{3})_(\d{2})_to_([A-Za-z]{3})_(\d{2})_(\d{4})", name
    )
    if cross_month:
        start_month, start_day, end_month, end_day, year = cross_month.groups()
        start = datetime.strptime(f"{year}-{start_month}-{start_day}", "%Y-%b-%d")
        end = datetime.strptime(f"{year}-{end_month}-{end_day}", "%Y-%b-%d")
        return start, end

    raise ValueError(
        "Dates were not found in the PPT filename. Pass --start and --end."
    )


def get_dates(args, ppt_path):
    if args.start and args.end:
        start = datetime.strptime(args.start, "%Y-%m-%d")
        end = datetime.strptime(args.end, "%Y-%m-%d")
    elif args.start or args.end:
        raise ValueError("Provide both --start and --end, or provide neither.")
    else:
        start, end = parse_dates_from_filename(ppt_path)

    end_exclusive = end + timedelta(days=1)

    if args.quarter_start:
        quarter_start = datetime.strptime(args.quarter_start, "%Y-%m-%d")
    else:
        first_month = ((end.month - 1) // 3) * 3 + 1
        quarter_start = datetime(end.year, first_month, 1)

    return start, end, end_exclusive, quarter_start


def detect_slide_identity(text):
    first_line = compact_text(text.splitlines()[0] if text else "")
    match = re.search(
        r"([^|]+)\|\s*(CRASH|AD-DURABILITY|CFD)\s+DOMAIN RESOURCE STATUS",
        first_line,
        re.IGNORECASE,
    )
    if not match:
        return None, None
    project = compact_text(match.group(1))
    domain = normalize_domain(match.group(2))
    return project, domain


def get_resource_slides(ppt_path):
    prs = Presentation(str(ppt_path))
    slides = []
    for number, slide in enumerate(prs.slides, start=1):
        text = slide_text(slide)
        if RESOURCE_MARKER in text.upper():
            project, domain = detect_slide_identity(text)
            slides.append(
                {
                    "number": number,
                    "text": text,
                    "project": project,
                    "domain": domain,
                }
            )
    return slides


def query_rows(conn, start, end_exclusive):
    sql = """
        SELECT
            projectCode,
            domain,
            SMUser,
            DVPName,
            loopCode,
            SMStartTime
        FROM JobSimManagerStat
        WHERE datetime(SMStartTime) >= datetime(?)
          AND datetime(SMStartTime) < datetime(?)
    """
    conn.row_factory = sqlite3.Row
    return conn.execute(
        sql,
        (
            start.strftime("%Y-%m-%d %H:%M:%S"),
            end_exclusive.strftime("%Y-%m-%d %H:%M:%S"),
        ),
    ).fetchall()


def filter_rows(rows, project, domain):
    project_key = normalize_project(project)
    domain_key = normalize_domain(domain)
    output = []
    for row in rows:
        if normalize_project(row["projectCode"]) != project_key:
            continue
        if normalize_domain(row["domain"]) != domain_key:
            continue
        output.append(row)
    return output


def aggregate(rows, field, limit):
    counts = defaultdict(int)
    for row in rows:
        label = compact_text(row[field]) or "Blank"
        counts[label] += 1
    return sorted(counts.items(), key=lambda item: item[1], reverse=True)[:limit]


def aggregate_quarter(rows):
    counts = defaultdict(int)
    for row in rows:
        value = compact_text(row["SMStartTime"])
        try:
            parsed = datetime.fromisoformat(value)
        except ValueError:
            try:
                parsed = datetime.strptime(value[:16], "%Y-%m-%d %H:%M")
            except ValueError:
                continue
        iso_year, iso_week, _ = parsed.isocalendar()
        counts[f"{iso_year}-W{iso_week:02d}"] += 1
    return sorted(counts.items())


def text_contains_label(text, label):
    normalized_text = compact_text(text).upper()
    label = compact_text(label)
    if not label:
        return False

    candidates = {
        label.upper(),
        label[:15].upper(),
        label[:11].upper(),
    }
    return any(candidate and candidate in normalized_text for candidate in candidates)


def text_contains_value(text, value):
    return re.search(rf"(?<!\d){re.escape(str(int(value)))}(?!\d)", text) is not None


def validate_group(slide_text_value, title, expected_items):
    errors = []
    upper = slide_text_value.upper()
    if title.upper() not in upper:
        errors.append(f"Missing chart title: {title}")
        return errors

    for label, expected_value in expected_items:
        if not text_contains_label(slide_text_value, label):
            errors.append(f"{title}: missing label '{label}'")
        if not text_contains_value(slide_text_value, expected_value):
            errors.append(
                f"{title}: value {expected_value} for '{label}' was not found"
            )
    return errors


def validate_one_ppt(db_path, ppt_path, args):
    try:
        start, end, end_exclusive, quarter_start = get_dates(args, ppt_path)
    except Exception as exc:
        print(f"[FAIL] {ppt_path}: {exc}")
        return 1, 1, 0

    slides = get_resource_slides(ppt_path)
    if not slides:
        print(f"[SKIP] {ppt_path}: no Domain Resource Status slides")
        return 0, 0, 1

    try:
        with sqlite3.connect(str(db_path)) as conn:
            weekly_rows = query_rows(conn, start, end_exclusive)
            quarter_rows = query_rows(conn, quarter_start, end_exclusive)
    except Exception as exc:
        print(f"[FAIL] {ppt_path}: database query failed: {exc}")
        return 1, 1, 0

    file_errors = 0
    print("\n" + "-" * 78)
    print(f"PPT  : {ppt_path}")
    print(f"Week : {start:%Y-%m-%d} to {end:%Y-%m-%d}")
    print("-" * 78)

    for slide in slides:
        project = slide["project"]
        domain = slide["domain"]
        number = slide["number"]
        ppt_text = slide["text"]

        if not project or not domain:
            print(f"[FAIL] Slide {number}: project/domain could not be detected")
            file_errors += 1
            continue

        weekly = filter_rows(weekly_rows, project, domain)
        quarterly = filter_rows(quarter_rows, project, domain)

        loops = aggregate(weekly, "loopCode", 6)
        users = aggregate(weekly, "SMUser", 5)
        dvps = aggregate(weekly, "DVPName", 5)
        weeks = aggregate_quarter(quarterly)[-14:]

        errors = []
        errors.extend(validate_group(ppt_text, "Jobs by Loop Code", loops))
        errors.extend(validate_group(ppt_text, "Project vs User ID", users))
        errors.extend(validate_group(ppt_text, "Project vs DVP Reference", dvps))
        errors.extend(
            validate_group(
                ppt_text,
                "Quarterly Job Submission Overview",
                weeks,
            )
        )

        if weekly and not text_contains_value(ppt_text, len(weekly)):
            errors.append(f"Weekly total {len(weekly)} jobs was not found")

        # Empty CFD is valid when no CFD database rows exist.
        if domain == "CFD" and not weekly and not quarterly:
            errors = []
            status = "PASS-EMPTY"
        else:
            status = "PASS" if not errors else "FAIL"

        print(
            f"[{status}] Slide {number}: {project} | {domain} | "
            f"weekly DB rows={len(weekly)}"
        )
        for error in errors:
            print(f"  - {error}")

        file_errors += len(errors)

    if file_errors:
        print(f"FILE RESULT: FAILED, {file_errors} mismatch(es)")
        return file_errors, 1, 0

    print("FILE RESULT: PASSED")
    return 0, 1, 0


def find_all_ppts(root):
    return sorted(
        path
        for path in root.rglob("*.pptx")
        if not path.name.startswith("~$")
        and ".orig." not in path.name.lower()
    )


def main():
    args = parse_args()
    db_path = Path(args.db)

    if not db_path.is_file():
        print(f"ERROR: Database not found: {db_path}")
        return 1

    if args.ppt:
        ppt_paths = [Path(args.ppt)]
    else:
        root = Path(args.root)
        if not root.is_dir():
            print(f"ERROR: Weekly output folder not found: {root}")
            return 1
        ppt_paths = find_all_ppts(root)

    missing = [path for path in ppt_paths if not path.is_file()]
    if missing:
        for path in missing:
            print(f"ERROR: PPT not found: {path}")
        return 1

    if not ppt_paths:
        print("ERROR: No PPTX files were found.")
        return 1

    print("=" * 78)
    print("ALL WEEKLY PPT DATA VALIDATION")
    print("=" * 78)
    print(f"Database   : {db_path}")
    print(f"PPT files  : {len(ppt_paths)}")

    total_mismatches = 0
    checked_files = 0
    skipped_files = 0
    failed_files = 0

    for ppt_path in ppt_paths:
        mismatch_count, checked, skipped = validate_one_ppt(
            db_path,
            ppt_path,
            args,
        )
        total_mismatches += mismatch_count
        checked_files += checked
        skipped_files += skipped
        if mismatch_count:
            failed_files += 1

    print("\n" + "=" * 78)
    print(f"Total PPT files : {len(ppt_paths)}")
    print(f"Checked files   : {checked_files}")
    print(f"Skipped files   : {skipped_files}")
    print(f"Failed files    : {failed_files}")
    print(f"Mismatches      : {total_mismatches}")

    if total_mismatches:
        print("RESULT: FAILED")
        return 1

    print("RESULT: PASSED, all checked PPT values match the database")
    return 0


if __name__ == "__main__":
    sys.exit(main())
