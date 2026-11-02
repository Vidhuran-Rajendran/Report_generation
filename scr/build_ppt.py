# build_ppt.py
# McKinsey Style Weekly Simulation Executive Dashboard

import json
import re
import copy
from pathlib import Path
from openpyxl import load_workbook
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE
from pptx.chart.data import CategoryChartData
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from collections import defaultdict
from datetime import datetime
from pptx.enum.text import PP_ALIGN
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.oxml.xmlchemy import OxmlElement
from pptx.enum.shapes import (MSO_AUTO_SHAPE_TYPE,MSO_CONNECTOR,)

# ==========================================================
# CONFIGURATION
# ==========================================================

# These files are read from the current timestamped output folder.
INPUT_JSON = Path("domain_report_data.json")
WEEKLY_JSON = Path("weekly_data.json")
SPEC_JSON = Path("report_spec.json")

# The PowerPoint is also written to the current timestamped output folder.
OUTPUT_PPT = Path("domain_weekly_report.pptx")

# The Excel workbook is stored on the network.
EXCEL_PATH = Path(r"\\10.204.74.174\database\Overall_adherence_Aug31_3PM.xlsx")
EXCEL_SHEET_NAME = "CAE"
INCLUDED_DOMAINS = {"AD-DURABILITY", "AD-CFD", "CRASH_OCCUPANTSAFETY"}

def normalize_domain_key(value):
    raw = re.sub(r"[^A-Z0-9]+", "_", str(value or "").strip().upper()).strip("_")
    aliases = {
        "CRASH": "CRASH_OCCUPANTSAFETY",
        "CAE_CRASH": "CRASH_OCCUPANTSAFETY",
        "CRASH_OCCUPANT_SAFETY": "CRASH_OCCUPANTSAFETY",
        "CRASH_OCCUPANTSAFETY": "CRASH_OCCUPANTSAFETY",
        "AD_DURABILITY": "AD-DURABILITY",
        "DURABILITY": "AD-DURABILITY",
        "CAE_AD_DURABILITY": "AD-DURABILITY",
        "AD_CFD": "AD-CFD",
        "CFD": "AD-CFD",
    }
    return aliases.get(raw, raw)


def _final_domain_key(value):
    """Return the canonical reporting-domain key.

    Defined near normalize_domain_key because early variant and scope helpers
    call this function before the approved-domain slide section.
    """
    return normalize_domain_key(value)

def is_included_domain(domain):
    return normalize_domain_key(domain.get("domain", "")) in INCLUDED_DOMAINS

def load_cae_timesheet_rows():
    """Load the CAE sheet from the Excel file beside build_ppt.py."""
    if not EXCEL_PATH.exists():
        raise FileNotFoundError(f"Timesheet not found: {EXCEL_PATH}. ""Place the Excel file in the same folder as build_ppt.py.")
    
    workbook = load_workbook(EXCEL_PATH, read_only=True, data_only=True)
    
    if "CAE" not in workbook.sheetnames:
        workbook.close()
        raise KeyError(f"CAE sheet not found in {EXCEL_PATH.name}")
    
    sheet = workbook["CAE"]
    values = sheet.iter_rows(values_only=True)
    headers = [str(value or "").strip() for value in next(values)]
    rows = [dict(zip(headers, row)) for row in values]
    workbook.close()
    return rows
# Corporate target pass threshold (percentage)
CORPORATE_PASS_TARGET = 80

# =============================================================================
# PREMIUM CONSULTING STATUS THEME
# =============================================================================
COL_BG = RGBColor(255, 255, 255)
COL_TEXT = RGBColor(23, 32, 51)
COL_MUTED = RGBColor(102, 112, 133)

COL_RED = RGBColor(227, 27, 35)
COL_DARK_RED = RGBColor(150, 15, 30)
COL_BLUE = RGBColor(24, 168, 207)
COL_GREEN = RGBColor(25, 169, 116)
COL_YELLOW = RGBColor(255, 176, 0)
COL_AMBER = COL_YELLOW
COL_BLACK = RGBColor(23, 32, 51)

CARD_BG = RGBColor(255, 255, 255)
CARD_LINE = RGBColor(218, 223, 230)
TABLE_HEADER = RGBColor(23, 32, 51)
TABLE_ALT_ROW = RGBColor(248, 248, 248)
HEAT_RED = RGBColor(254, 226, 226)
HEAT_AMBER = RGBColor(255, 244, 204)
HEAT_GREEN = RGBColor(220, 252, 231)
WHITE = RGBColor(255, 255, 255)

KPI_COLORS = {
    "DVP TRACKED": COL_BLACK,
    "DVPS TRACKED": COL_BLACK,
    "WEEK DVP": COL_BLACK,
    "OVERALL DVP": COL_BLACK,
    "PASSED": COL_GREEN,
    "MEETING": COL_GREEN,
    "MEETING / SOLUTION AVAILABLE": COL_GREEN,
    "FAILED": COL_RED,
    "NOT MEETING": COL_RED,
    "CRITICALS": COL_RED,
    "WORK IN PROGRESS": COL_BLUE,
    "WIP": COL_BLUE,
    "SOLUTION": COL_YELLOW,
    "WEEK EFFORT": COL_YELLOW,
    "TARGET GAP POSITIVE": COL_GREEN,
    "TARGET GAP NEGATIVE": COL_RED,
}

# HELPERS

def fit_table( table, font_size=7.5, header_font_size=8, header_color=TABLE_HEADER, row_height=None, ):

    for row_index, row in enumerate(table.rows):

        if row_height is not None:
            row.height = Inches(row_height)

        for column_index in range(len(table.columns)):
            cell = table.cell(row_index,column_index,)
            cell.margin_left = Inches(0.04)
            cell.margin_right = Inches(0.04)
            cell.margin_top = Inches(0.02)
            cell.margin_bottom = Inches(0.02)

            text_frame = cell.text_frame
            text_frame.word_wrap = True

            if row_index == 0:

                cell.fill.solid()
                cell.fill.fore_color.rgb = (header_color)

            elif row_index % 2 == 0:

                cell.fill.solid()
                cell.fill.fore_color.rgb = (TABLE_ALT_ROW)

            else:

                cell.fill.solid()
                cell.fill.fore_color.rgb = (COL_BG)

            for paragraph in (text_frame.paragraphs):

                paragraph.alignment = (PP_ALIGN.LEFT)
                paragraph.font.name = "Aptos"
                paragraph.font.size = Pt(header_font_size if row_index == 0 else font_size)
                paragraph.font.bold = (row_index == 0)
                paragraph.font.color.rgb = (RGBColor(255, 255, 255) if row_index == 0 else COL_TEXT)



def set_axis_font( chart, size=6, ):
    try:
        chart.category_axis.tick_labels.font.name = "Aptos"
        chart.category_axis.tick_labels.font.size = Pt(size)
        chart.category_axis.tick_labels.font.color.rgb = COL_MUTED
    except Exception:
        pass
    try:
        chart.value_axis.tick_labels.font.name = "Aptos"
        chart.value_axis.tick_labels.font.size = Pt(size)
        chart.value_axis.tick_labels.font.color.rgb = COL_MUTED
    except Exception:
        pass
    try:
        chart.legend.font.name = "Aptos"
        chart.legend.font.size = Pt(size)
        chart.legend.font.color.rgb = COL_MUTED
    except Exception:
        pass

def set_axis_rotation(chart, degrees=90):
    try:
        tick_labels = chart.category_axis.tick_labels
        tx_pr = tick_labels._element.get_or_add_txPr()
        body_pr = tx_pr.find("{http://schemas.openxmlformats.org/"
            "drawingml/2006/main}bodyPr")

        if body_pr is None:
            body_pr = OxmlElement("a:bodyPr")
            tx_pr.insert(0, body_pr)

        body_pr.set("rot", str(int(degrees * 60000)))
        body_pr.set("vert", "horz")
    except Exception:
        pass

def get_nested_records(value):
    records = []
    if isinstance(value, list):
        for item in value:
            if isinstance(item, dict):
                records.append(item)
                records.extend(get_nested_records(item))

    elif isinstance(value, dict):
        for child in value.values():
            records.extend(get_nested_records(child))

    return records

def get_loop_code(record):
    return str( record.get("loopCode") or record.get("LoopCode") or record.get("loop_code") or record.get("loop") or "" ).strip()

def get_record_date(record):
    raw_value = ( record.get("ActualStartTime") or record.get("SMStartTime") or record.get("releasedDate") or record.get("date") or record.get("Date") )
    if not raw_value: return None
    text = str(raw_value).strip().replace("Z", "+00:00")

    try:
        return datetime.fromisoformat(text)
    except Exception:
        pass
    for pattern in ( "%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d-%m-%Y", "%m/%d/%Y", ):
        try:
            return datetime.strptime(text[:19], pattern)
        except Exception:
            continue
    return None

def get_record_jobs(record):
    return safe_int( record.get("job_count") or record.get("JobCount") or record.get("jobs") or 1 )

def get_dvp_reference(record):
    return str( record.get("dvpReference") or record.get("DVPReference") or record.get("dvpName") or record.get("DVPName") or record.get("dvpItemName") or record.get("DVPItemName") or "").strip()

def get_dvp_total_hours(record):
    return safe_float( record.get("totalHours") or record.get("TotalHours") or record.get("cpu_hours") or record.get("CPUHours") or record.get("total_cpu_hours") )

def safe_int(value, default=0):
    try: return int(float(value or 0))
    except (TypeError, ValueError): return default

def safe_float(value, default=0.0):
    try: return float(value or 0)
    except (TypeError, ValueError): return default

def normalize_status_name(status):
    value = str(status or "").strip().lower()
    if "not meeting internal target" in value:
        return "Not Meeting Internal Target"
    if "not meeting performance" in value:
        return "Not Meeting Performance"
    if "performance met" in value:
        return "Performance Met"
    if "work in progress" in value or value == "wip":
        return "Work In Progress"
    return str(status or "").strip()


def classify_dvp_status(status):
    """Return the common status bucket used across final revision summaries."""
    value = str(status or "").strip().lower()
    if not value:
        return "unclassified"
    if any(token in value for token in ("not meeting", "failed", "critical", "below target")):
        return "not_meeting"
    if any(token in value for token in ("work in progress", "in progress", "wip")):
        return "work_in_progress"
    if any(token in value for token in ("solution available", "solution", "report ready")):
        return "solution_available"
    if any(token in value for token in ("meeting", "performance met", "passed", "pass", "met")):
        return "meeting"
    return "unclassified"


def get_status_counts(obj):
    result = { "Performance Met": 0, "Not Meeting Performance": 0, "Not Meeting Internal Target": 0, "Work In Progress": 0, }
    for status, count in obj.get("dvp_status", {}).items():
        normalized = normalize_status_name(status)
        if normalized in result:
            result[normalized] += safe_int(count)
    return result

def failed_count(obj):
    summary = obj.get("summary", {})
    explicit = max( safe_int(obj.get("failed_dvp_count")), safe_int(obj.get("failed_dvp")), safe_int(summary.get("failed_dvp_count")), )
    status = get_status_counts(obj)
    status_failed = ( status["Not Meeting Performance"] + status["Not Meeting Internal Target"] )
    item_failed = max( len(obj.get("failed_dvp_items", [])), len(obj.get("failed_dvps", [])), )
    return max(explicit, status_failed, item_failed)

def domain_metrics(domain):
    summary = domain.get("summary", {})
    total = safe_int( summary.get( "dvp_count", domain.get("dvp_count", 0), ) )
    status = get_status_counts(domain)
    status_total = sum(status.values())
    if total == 0 and status_total > 0:
        total = status_total

    failed = min(failed_count(domain), total) if total else failed_count(domain)
    passed = max(total - failed, 0)
    rate = round((passed / total) * 100, 1) if total else 0.0
    return total, passed, failed, rate

def project_metrics(project):
    """Use latest released assessment; weekly release remains separate."""
    latest = project.get("latest_status") or {}
    if latest:
        total = safe_int(latest.get("dvp_count"))
        passed = safe_int(latest.get("meeting"))
        failed = safe_int(latest.get("not_meeting"))
        rate = latest.get("pass_rate")
        rate = safe_float(rate) if rate is not None else (round(passed / total * 100, 1) if total else 0.0)
        return total, passed, failed, rate
    
    total = safe_int(project.get("dvp_count"))
    status = get_status_counts(project)
    status_total = sum(status.values())
    
    if total == 0 and status_total > 0:
        total = status_total
        
    failed = min(failed_count(project), total) if total else failed_count(project)
    passed = max(total - failed, 0)
    rate = round((passed / total) * 100, 1) if total else 0.0
    return total, passed, failed, rate

def get_delivery_status(total_dvp, failed, jobs):
    """Classify released-result delivery without confusing jobs with releases."""
    total_dvp = safe_int(total_dvp)
    failed = safe_int(failed)
    jobs = safe_int(jobs)
    
    if total_dvp == 0 and jobs > 0:
        return "ACTIVITY IN PROGRESS", COL_BLUE
    
    if total_dvp == 0 and jobs == 0:
        return "NO ACTIVITY", COL_MUTED
    
    if failed > 0:
        return "ATTENTION", COL_RED
    return "ON TRACK", COL_GREEN


def get_pass_rate_display(total_dvp, rate):
    """Pass rate is undefined when no DVP result was released."""
    return f"{safe_float(rate):.1f}%" if safe_int(total_dvp) > 0 else "N/A"


def get_overall_project_status(domain_items):
    """Return one overall project status across all included domains.
    Priority:
        1. ATTENTION: one or more released DVP results failed.
        2. ACTIVITY IN PROGRESS: no failed release, but a domain has WIP or
           simulation jobs without a released DVP result.
        3. ON TRACK: released results exist and all released results passed.
        4. NO ACTIVITY: no releases, no WIP, and no simulation jobs.
    """
    has_failed_release = False
    has_activity_without_release = False
    has_work_in_progress = False
    has_successful_release = False

    for item in domain_items:
        total = safe_int(item.get("total"))
        failed = safe_int(item.get("failed"))
        passed = safe_int(item.get("passed"))
        wip = safe_int(item.get("work_in_progress"))
        project = item.get("project", {})
        jobs = safe_int(project.get("job_count") or project.get("jobs"))

        if failed > 0:
            has_failed_release = True
        if wip > 0:
            has_work_in_progress = True
        if total == 0 and jobs > 0:
            has_activity_without_release = True
        if total > 0 and passed > 0 and failed == 0:
            has_successful_release = True

    if has_failed_release:
        return "ATTENTION", COL_RED
    if has_work_in_progress or has_activity_without_release:
        return "ACTIVITY IN PROGRESS", COL_BLUE
    if has_successful_release:
        return "ON TRACK", COL_GREEN
    return "NO ACTIVITY", COL_MUTED


PHASE_RANK = {
    "01 PRE CONCEPT": 1, "02 CONCEPT": 2, "03 FEASIBILITY": 3,
    "04 LOOP1": 4, "05 LOOP2": 5, "06 LOOP3": 6,
    "07 VV": 7, "08 VP": 8, "09 VP1": 9, "10 SOP": 10,}


def _phase_rank(value):
    text = str(value or "").strip().upper()
    if text in PHASE_RANK:
        return PHASE_RANK[text]
    
    digits = "".join(ch for ch in text[:3] if ch.isdigit())
    return safe_int(digits, 0)


def _latest_status_rows(weekly_data):
    return (weekly_data.get("latest_status_tables", {})
            .get("dvpData", {}).get("rows", []) or [])


def _date_sort_value(record):
    """Return a timezone-neutral datetime for reliable sorting/comparison."""
    value = get_record_date(record)
    if value is None:
        return datetime.min
    if getattr(value, "tzinfo", None) is not None:
        return value.replace(tzinfo=None)
    return value


REVISION_PATTERN = re.compile(r"/R(\d{1,4})(?=[\-_/\s]|$)", re.IGNORECASE)


def _dvp_name(row):
    return str(row.get("dvpName") or row.get("dvpItemName") or row.get("name") or "").strip()


def _extract_revision(row):
    match = REVISION_PATTERN.search(_dvp_name(row))
    return int(match.group(1)) if match else None


def _stable_dvp_identity(row):
    explicit = str(row.get("stableDvpIdentity") or "").strip()
    if explicit:
        return re.sub(r"\s+", " ", explicit).upper()
    name = _dvp_name(row)
    if not name:
        return ""
    stable = REVISION_PATTERN.sub("/", name, count=1)
    stable = re.sub(r"\s+", " ", stable).replace("/-", "/").strip(" /-_")
    return stable.upper()


def _final_revision_loop(row):
    return str(row.get("applicablePhase") or row.get("loopCode") or
               row.get("LoopCode") or row.get("loop") or "").strip() or "Unspecified"


def _release_priority(row):
    release_type = str(row.get("releaseType") or row.get("release_type") or "").strip().lower()
    return {"x-release": 2, "iterationrelease": 1}.get(release_type, 0)


def _revision_sort_key(row):
    revision = _extract_revision(row)
    return (revision if revision is not None else -1,
            _release_priority(row), _date_sort_value(row),
            str(row.get("objectId") or ""))



VARIANT_FIELDS = ("variantResolved", "variantCodeResolved", "variantCode", "variant_code", "variant", "Variant", "vehicleVariant", "VehicleVariant", "modelVariant")
VARIANT_TEXT_FIELDS = ("dvpProject", "dvpPoject", "DVPProject", "dvpFolder", "folderPath", "dvpName", "DVPName", "dvpItemName", "DVPItemName", "dvpReference", "DVPReference", "JobName", "job_name")
INVALID_VARIANTS = {"", "UNKNOWN", "NOTAVAILABLE", "NOT AVAILABLE", "NA", "N/A", "NONE", "NULL", "UNSPECIFIED", "UNSPECIFIED VARIANT"}

def normalize_variant(value, project_code=""):
    text = re.sub(r"[^A-Z0-9]+", "_", str(value or "").strip().upper()).strip("_")
    project = str(project_code or "").strip().upper()
    aliases = {project, normalize_project_code(project), "RD" + normalize_project_code(project)}
    for prefix in sorted((x for x in aliases if x), key=len, reverse=True):
        if text == prefix: return ""
        if text.startswith(prefix + "_"):
            text = text[len(prefix)+1:]
            break
    return "" if text.replace("_", " ") in INVALID_VARIANTS else text

def get_row_project(row):
    return str(row.get("projectCodeResolved") or row.get("projectCodeFinal") or row.get("projectCode") or row.get("project_code") or row.get("Project") or row.get("project") or "").strip()

def explicit_variant(row, project_code=""):
    for field in VARIANT_FIELDS:
        value = normalize_variant(row.get(field), project_code)
        if value: return value
    return ""

def variant_catalog(weekly_data, project_code):
    result=set()
    for row in get_nested_records(weekly_data):
        row_project=get_row_project(row)
        if row_project and normalize_project_code(row_project) != normalize_project_code(project_code): continue
        value=explicit_variant(row,project_code)
        if value: result.add(value)
    return sorted(result,key=lambda x:(-len(x),x))

def resolve_variant(row, project_code, catalog=None):
    value=explicit_variant(row,project_code)
    if value: return value
    text="_".join(str(row.get(field) or "") for field in VARIANT_TEXT_FIELDS).upper()
    text=re.sub(r"[^A-Z0-9]+","_",text).strip("_")
    for candidate in catalog or []:
        token=normalize_variant(candidate,project_code)
        if token and re.search(rf"(?:^|_){re.escape(token)}(?:_|$)",text): return token
    return ""

def row_matches_variant(row, project_code, selected_variant, catalog=None):
    if not selected_variant: return True
    return resolve_variant(row,project_code,catalog) == normalize_variant(selected_variant,project_code)

def select_final_dvp_rows(rows):
    grouped=defaultdict(list)
    for raw in rows:
        row=dict(raw); identity=_stable_dvp_identity(row) or str(row.get("objectId") or _dvp_name(row)).upper()
        row["stable_identity"]=identity; row["revision_number"]=_extract_revision(row)
        row["selected_revision"]=(f"R{row['revision_number']:03d}" if row["revision_number"] is not None else "No revision")
        row["final_revision_loop"]=_final_revision_loop(row); grouped[identity].append(row)
    return [max(values,key=_revision_sort_key) for values in grouped.values()]

def variant_weekly_release(weekly_data, project_code, domain_name, selected_variant):
    period=_weekly_period(weekly_data); rows=[]
    for row in _latest_status_rows(weekly_data):
        if normalize_project_code(get_row_project(row)) != normalize_project_code(project_code): continue
        if not _matches_domain(row.get("domainResolved") or row.get("domain"),domain_name): continue
        if not row_matches_variant(row,project_code,selected_variant,variant_catalog(weekly_data,project_code)): continue
        date=get_record_date(row)
        if date and period["start"] and period["start"].date() <= date.date() <= period["end"].date(): rows.append(row)
    selected=select_final_dvp_rows(rows); counts=defaultdict(int)
    for row in selected: counts[classify_dvp_status(row.get("dvpStatus"))]+=1
    return {"released":len(selected),"dvp_count":len(selected),"meeting":counts["meeting"],"not_meeting":counts["not_meeting"],"work_in_progress":counts["work_in_progress"],"solution_available":counts["solution_available"],"unclassified":counts["unclassified"],"rows":selected}

def active_variant_units(data, weekly_data):
    units=set()
    for domain in data.get("domains",[]):
        for project in domain.get("projects",[]):
            code=str(project.get("project_code") or "").strip(); catalog=variant_catalog(weekly_data,code)
            for row in _latest_status_rows(weekly_data)+_weekly_table_rows(weekly_data,"JobSimManagerStat"):
                if normalize_project_code(get_row_project(row)) != normalize_project_code(code): continue
                if not _matches_domain(row.get("domainResolved") or row.get("domain") or row.get("Domain"),domain.get("domain")): continue
                variant=resolve_variant(row,code,catalog)
                if variant: units.add((_final_domain_key(domain.get("domain")),code,variant))
    return sorted(units,key=lambda x:(x[1],x[2],x[0]))

def _overall_current_phase(project_code, domain_name, weekly_data, selected_variant=None):
    project_key=normalize_project_code(project_code); catalog=variant_catalog(weekly_data,project_code); rows=[]
    for raw in _latest_status_rows(weekly_data):
        if normalize_project_code(get_row_project(raw)) != project_key: continue
        if not _matches_domain(raw.get("domainResolved") or raw.get("domain"),domain_name): continue
        if not row_matches_variant(raw,project_code,selected_variant,catalog): continue
        rows.append(raw)
    selected=select_final_dvp_rows(rows); counts=defaultdict(int)
    for row in selected: counts[classify_dvp_status(row.get("dvpStatus"))]+=1
    total=len(selected); category_total=sum(counts[k] for k in ("meeting","not_meeting","work_in_progress","solution_available","unclassified"))
    assert total == category_total, f"Variant status mismatch: {total} != {category_total}"
    classified=counts["meeting"]+counts["not_meeting"]
    return {"phase":"Final Revision","phase_start_date":None,"phase_start_display":"Highest revision per DVP","phase_start_dates":{},"final_revision_loops":sorted({_final_revision_loop(r) for r in selected}),"rows":selected,"dvp_count":total,"meeting":counts["meeting"],"not_meeting":counts["not_meeting"],"work_in_progress":counts["work_in_progress"],"solution_available":counts["solution_available"],"unclassified":counts["unclassified"],"pass_rate":(counts["meeting"]/classified*100.0) if classified else None,"not_meeting_rows":[r for r in selected if classify_dvp_status(r.get("dvpStatus"))=="not_meeting"],"sanity_flags":[]}
def _bar_value(slide, text, x, y, w, h, color=WHITE, size=7):
    add_text(slide, text, x, y + 0.07, w, max(0.12, h - 0.08),
             size=size, bold=True, color=color, align=PP_ALIGN.CENTER)

def _valued_status_bar(slide, x, y, w, h, values):
    colors = [COL_RED, COL_BLUE, COL_GREEN, COL_YELLOW, COL_MUTED]
    total = sum(safe_int(value) for value in values)
    bg = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Inches(x), Inches(y), Inches(w), Inches(h))
    bg.fill.solid(); bg.fill.fore_color.rgb = CARD_LINE; bg.line.color.rgb = CARD_LINE
    if total <= 0:
        return
    current_x = x
    for value, color in zip(values, colors):
        value = safe_int(value)
        if value <= 0:
            continue
        seg_w = w * value / total
        seg = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE,
            Inches(current_x), Inches(y), Inches(seg_w), Inches(h))
        seg.fill.solid(); seg.fill.fore_color.rgb = color; seg.line.color.rgb = color
        if seg_w >= 0.30:
            _bar_value(slide, str(value), current_x, y, seg_w, h,
                       COL_BLACK if color == COL_YELLOW else WHITE, 6)
        current_x += seg_w


def _status_legend(slide, x, y, width, values, compact=False):
    labels = ["Not meeting", "WIP", "Meeting", "Solution", "Unclassified"]
    colors = [COL_RED, COL_BLUE, COL_GREEN, COL_YELLOW, COL_MUTED]
    item_w = width / 5.0
    for i, (label, color, value) in enumerate(zip(labels, colors, values)):
        xx = x + i * item_w
        dot = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL,
            Inches(xx), Inches(y + 0.02), Inches(0.07), Inches(0.07))
        dot.fill.solid(); dot.fill.fore_color.rgb = color; dot.line.color.rgb = color
        add_text(slide, f"{label} {safe_int(value)}", xx + 0.09, y,
                 item_w - 0.09, 0.13, size=4 if compact else 5, color=COL_MUTED)


def add_overall_and_weekly_bars(slide, project_data, x, y, width, compact=False, weekly_data=None):
    """Draw overall and weekly release bars with values and separate legends."""
    overall = project_data.get("overall_status") or project_data.get("latest_status") or {}
    weekly = project_data.get("weekly_release") or {}
    overall_values = [safe_int(overall.get("not_meeting")),
                      safe_int(overall.get("work_in_progress")),
                      safe_int(overall.get("meeting")),
                      safe_int(overall.get("solution_available")),
                      safe_int(overall.get("unclassified"))]
    weekly_values = [safe_int(weekly.get("not_meeting")),
                     safe_int(weekly.get("work_in_progress")),
                     safe_int(weekly.get("meeting")),
                     safe_int(weekly.get("solution_available")),
                     safe_int(weekly.get("unclassified"))]
    overall_total = safe_int(overall.get("dvp_count")) or sum(overall_values)
    weekly_total = safe_int(weekly.get("released")) or sum(weekly_values)
    label_size = 6 if compact else 7
    bar_h = 0.28 if compact else 0.32

    add_text(slide, f"OVERALL | FINAL DVP REVISION: {overall.get('phase', '-')}", x, y, width, 0.15, size=label_size,
             bold=True, color=COL_MUTED)
    bar_y = y + 0.20
    _valued_status_bar(slide, x, bar_y, width, bar_h, overall_values)
    _status_legend(slide, x, bar_y + bar_h + 0.08, width, overall_values, compact)

    weekly_label_y = bar_y + bar_h + 0.43
    period = _weekly_period(weekly_data or {})
    add_text(slide, f"WEEKLY DVP RELEASES | {period['short']}", x, weekly_label_y, width, 0.15,
             size=label_size, bold=True, color=COL_MUTED)
    weekly_bar_y = weekly_label_y + 0.20
    if weekly_total:
        _valued_status_bar(slide, x, weekly_bar_y, width, bar_h, weekly_values)
    else:
        empty = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE,
            Inches(x), Inches(weekly_bar_y), Inches(width), Inches(bar_h))
        empty.fill.solid(); empty.fill.fore_color.rgb = CARD_LINE
        empty.line.color.rgb = CARD_LINE
        _bar_value(slide, "0 released", x, weekly_bar_y, width, bar_h,
                   COL_MUTED, 6 if compact else 7)
    _status_legend(slide, x, weekly_bar_y + bar_h + 0.08,
                   width, weekly_values, compact)
    return {"overall_total": overall_total, "weekly_total": weekly_total,
            "bottom_y": weekly_bar_y + bar_h + 0.25}


def _weekly_period(weekly_data):
    """Return reporting week dates and display labels."""
    start_text = str(weekly_data.get("week_start") or "").strip()
    end_text = str(weekly_data.get("week_end") or "").strip()
    try:
        start_date = datetime.strptime(start_text[:10], "%Y-%m-%d")
        end_date = datetime.strptime(end_text[:10], "%Y-%m-%d")
        return {
            "start": start_date,
            "end": end_date,
            "display": f"{start_date:%d-%b-%Y} to {end_date:%d-%b-%Y}",
            "short": f"{start_date:%d-%b} to {end_date:%d-%b-%Y}",
        }
    except Exception:
        return {"start": None, "end": None, "display": "Reporting week", "short": "Reporting week"}


def _normalize_loop_label(value):
    text = " ".join(str(value or "").strip().upper().replace("_", " ").split())
    aliases = {
        "LOOP1": "04 Loop1", "04 LOOP1": "04 Loop1",
        "LOOP2": "05 Loop2", "05 LOOP2": "05 Loop2",
        "LOOP3": "06 Loop3", "06 LOOP3": "06 Loop3",
        "VV": "07 VV", "07 VV": "07 VV",
        "VP": "08 VP", "08 VP": "08 VP",
        "KICK OFF": "00 Kick Off", "00 KICK OFF": "00 Kick Off",
        "PRECONCEPT1": "00 Preconcept1", "00 PRECONCEPT1": "00 Preconcept1",
        "CONCEPT": "02 Concept", "02 CONCEPT": "02 Concept",
    }
    return aliases.get(text, str(value or "Blank").strip() or "Blank")


def _weekly_loop_jobs(weekly_data, domain_name, project_code, selected_variant=None):
    values=defaultdict(int)
    for row in _final_sim_rows(weekly_data,domain_name,project_code,selected_variant):
        loop=_normalize_loop_label(row.get("loopCode") or row.get("LoopCode") or "Blank")
        values[loop]+=safe_int(row.get("job_count") or row.get("JobCount") or 1,1)
    return sorted(values.items(),key=lambda item:(-item[1],_phase_rank(item[0]),item[0]))
def add_weekly_simulation_bar(slide, project_data, weekly_data, domain_name,
                              project_code, current_loop, x, y, width,
                              selected_variant=None, compact=False):
    """Draw weekly jobs by loop: current loop green, all other loops red."""
    resource = project_data.get("weekly_resource") or {}
    cpu_hours = safe_float(resource.get("cpu_hours") or project_data.get("cpu_hours"))
    period = _weekly_period(weekly_data)
    current = _normalize_loop_label(current_loop)
    loop_items = _weekly_loop_jobs(weekly_data, domain_name, project_code, selected_variant)
    loop_map = dict(loop_items)
    if current not in loop_map:
        loop_items.append((current, 0))
    jobs = sum(value for _, value in loop_items)
    if jobs <= 0:
        jobs = safe_int(resource.get("simulation_jobs") or project_data.get("job_count") or project_data.get("jobs"))

    label_size = 5.5 if compact else 6.5
    bar_h = 0.23 if compact else 0.26
    add_text(slide, f"SIMULATION JOBS WEEKLY | {period['short']}", x, y, width, 0.15,
             size=int(label_size), bold=True, color=COL_MUTED)
    bar_y = y + 0.19
    bg = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Inches(x), Inches(bar_y), Inches(width), Inches(bar_h))
    bg.fill.solid(); bg.fill.fore_color.rgb = CARD_LINE; bg.line.color.rgb = CARD_LINE

    positive_total = sum(value for _, value in loop_items if value > 0)
    current_x = x
    if positive_total:
        for loop, value in loop_items:
            if value <= 0:
                continue
            seg_w = width * value / positive_total
            color = COL_GREEN if _normalize_loop_label(loop) == current else COL_RED
            seg = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE,
                Inches(current_x), Inches(bar_y), Inches(seg_w), Inches(bar_h))
            seg.fill.solid(); seg.fill.fore_color.rgb = color; seg.line.color.rgb = color
            if seg_w >= 0.30:
                _bar_value(slide, str(value), current_x, bar_y, seg_w, bar_h, WHITE, 5)
            current_x += seg_w
    else:
        _bar_value(slide, "0 jobs", x, bar_y, width, bar_h, COL_MUTED, 6)

    # Two-column legend, including current loop even when zero.
    legend_items = sorted(loop_items, key=lambda item: (0 if _normalize_loop_label(item[0]) == current else 1, -item[1], item[0]))[:6]
    for idx, (loop, value) in enumerate(legend_items):
        col = idx % 2; row = idx // 2
        lx = x + col * (width / 2.0)
        ly = bar_y + bar_h + 0.06 + row * 0.15
        is_current = _normalize_loop_label(loop) == current
        color = COL_GREEN if is_current else COL_RED
        dot = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL,
            Inches(lx), Inches(ly + 0.015), Inches(0.065), Inches(0.065))
        dot.fill.solid(); dot.fill.fore_color.rgb = color; dot.line.color.rgb = color
        suffix = " current" if is_current else ""
        add_text(slide, f"{_normalize_loop_label(loop)} {value}{suffix}", lx + 0.09, ly,
                 width / 2.0 - 0.10, 0.12, size=4 if compact else 5, color=COL_MUTED)

    footer_y = bar_y + bar_h + 0.06 + max(1, (len(legend_items) + 1) // 2) * 0.15
    add_text(slide, f"Total jobs: {jobs:,} | CPU hours: {cpu_hours:,.0f}", x, footer_y,
             width, 0.14, size=5 if compact else 6, color=COL_TEXT)

def slide_executive_dashboard(prs, data, spec, selected_variant=None):
    slide = prs.slides.add_slide( prs.slide_layouts[6] )
    set_bg(slide)
    included_domains = [ domain for domain in data.get("domains", []) if str( domain.get("domain", "") ).strip().upper() != "FD-NVH" ]
    project_records = {}

    for domain in included_domains:
        domain_name = str( domain.get( "domain", "Unknown", ) )
        
        for project in domain.get( "projects", [], ):
            project_code = str( project.get( "project_code", "Unknown", ) ).strip()

            if not project_code:
                continue

            if project_code not in project_records:
                project_records[project_code] = { "project_code": project_code, "total_dvp": 0, "failed": 0, "jobs": 0, "cpu_hours": 0.0, "domains": [], }

            total, passed, failed, rate = ( project_metrics(project) )
            status_counts = get_full_status_counts( project )
            project_record = project_records[ project_code ]
            project_record["total_dvp"] += total
            project_record["failed"] += failed
            project_record["jobs"] += safe_int( project.get( "job_count", project.get( "jobs", 0, ), ) )
            project_record["cpu_hours"] += safe_float( project.get( "cpu_hours", 0, ) )
            project_record["domains"].append({ "domain": domain_name, "project": project, "total": total, "passed": passed, "failed": failed, "rate": rate,
                                               "not_meeting": status_counts["not_meeting"],
                                               "work_in_progress": status_counts["work_in_progress"],
                                               "meeting": status_counts["meeting"],
                                               "solution": status_counts["solution"],
                                               })

    if not project_records:
        add_title(slide,"PROJECT-WISE SIMULATION STATUS","No project-level data available",)
        return slide

    selected_project = max( project_records.values(), key=lambda item: ( item["total_dvp"], item["failed"], item["jobs"], item["cpu_hours"], ), )
    project_code = selected_project[ "project_code" ]
    add_title( slide, f"{project_code} | VARIANT {selected_variant} ONLY | SIMULATION STATUS" if selected_variant else f"{project_code} | SIMULATION STATUS", "Project-wise weekly DVP status across simulation domains", )
    project_domains = selected_project[ "domains" ]
    overall_status, overall_status_color = get_overall_project_status(project_domains)
    add_text( slide, f"OVERALL PROJECT STATUS: {overall_status}", 8.55, 0.47, 4.30, 0.18, size=8, bold=True, color=overall_status_color, align=PP_ALIGN.RIGHT, )
    total_dvp = sum( item["total"] for item in project_domains )
    total_not_meeting = sum( item["not_meeting"] for item in project_domains )
    total_wip = sum( item["work_in_progress"] for item in project_domains )
    total_meeting = sum( item["meeting"] for item in project_domains )
    total_solution = sum( item["solution"] for item in project_domains )
    
    if ( total_not_meeting + total_wip + total_meeting + total_solution == 0 ):
        total_not_meeting = sum( item["failed"] for item in project_domains )
        total_meeting = sum( item["passed"] for item in project_domains )

    meeting_solution = ( total_meeting + total_solution )
    kpi_start_x = 0.42
    kpi_gap = 0.18
    kpi_width = 2.92

    add_kpi_card( slide, "Overall DVPs", total_dvp, kpi_start_x, w=kpi_width, value_color=COL_BLACK, )
    add_kpi_card( slide, "Overall status: Not meeting", total_not_meeting, kpi_start_x + kpi_width + kpi_gap, w=kpi_width, value_color=COL_RED, ) 
    add_kpi_card( slide, "Overall status: WIP", total_wip, kpi_start_x + 2 * ( kpi_width + kpi_gap ), w=kpi_width, value_color=COL_BLUE, ) 
    add_kpi_card( slide, "Overall status: Meeting / solution", meeting_solution, kpi_start_x + 3 * ( kpi_width + kpi_gap ), w=kpi_width, value_color=COL_GREEN, )
    project_domains.sort( key=lambda item: ( item["total"], item["failed"], safe_int( item["project"].get( "job_count", item["project"].get( "jobs", 0, ), ) ), ), reverse=True, )
    visible_domains = project_domains[:3]
    card_start_x = 0.42
    card_gap = 0.18
    card_width = ( 12.42 - 2 * card_gap ) / 3

    for index in range(3):
        x = card_start_x + index * ( card_width + card_gap )
        if index >= len( visible_domains ):
            add_card( slide, x, 1.78, card_width, 3.15, fill=CARD_BG, line=CARD_LINE, ) 
            add_text( slide, "NO ADDITIONAL DOMAIN", x + 0.18, 2.05, card_width - 0.36, 0.25, size=10, bold=True, color=COL_MUTED, )
            continue

        domain_item = visible_domains[ index ] 
        not_meeting = domain_item[ "not_meeting" ] 
        work_in_progress = domain_item[ "work_in_progress" ] 
        meeting = domain_item[ "meeting" ] 
        solution = domain_item[ "solution" ]

        if ( not_meeting + work_in_progress + meeting + solution == 0 ):
            not_meeting = domain_item[ "failed" ] 
            meeting = domain_item[ "passed" ]

        jobs = safe_int( domain_item["project"].get( "job_count", domain_item["project"].get("jobs", 0), ) )
        
        if domain_item["total"] == 0:
            status_text, accent_color = get_delivery_status(0, 0, jobs)
        elif not_meeting > 0:
            accent_color = COL_RED
            status_text = "ATTENTION"
        elif work_in_progress > 0:
            accent_color = COL_BLUE
            status_text = "IN PROGRESS"
        elif solution > 0:
            accent_color = COL_YELLOW
            status_text = "SOLUTION"
        else:
            accent_color = COL_GREEN
            status_text = "ON TRACK"

        add_card( slide, x, 1.78, card_width, 3.15, fill=CARD_BG, line=CARD_LINE, )
        accent = slide.shapes.add_shape( MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(x), Inches(1.78), Inches(card_width), Inches(0.10), )
        accent.fill.solid() 
        accent.fill.fore_color.rgb = ( accent_color )
        accent.line.color.rgb = ( accent_color )
        add_text( slide, domain_item["domain"], x + 0.18, 2.03, card_width - 1.30, 0.25, size=18, bold=True, )
        add_text( slide, status_text, x + card_width - 1.08, 2.04, 0.82, 0.18, size=10, bold=True, color=accent_color, align=PP_ALIGN.RIGHT, ) 
        add_overall_and_weekly_bars( slide=slide, project_data=domain_item["project"], x=x + 0.18, y=2.47, width=card_width - 0.36, compact=True, )

        cpu_hours = safe_float( domain_item["project"].get( "cpu_hours", 0, ) )
        add_text( slide, ( f"{jobs:,} simulation jobs | " f"{cpu_hours:,.0f} CPU hours" ), x + 0.18, 4.68, card_width - 0.36, 0.18, size=8, color=COL_TEXT, )

    add_card( slide, 0.42, 5.20, 12.42, 0.95, fill=COL_BLACK, line=COL_BLACK, ) 
    add_text( slide, "PROJECT ACTIONS", 0.66, 5.46, 1.60, 0.20, size=10, bold=True, color=RGBColor( 255, 255, 255, ),)
    actions = list( spec.get( "final_actions", [], ) or spec.get( "overall_recommendations", [], ) or [] )

    if not actions:
        if overall_status == "ATTENTION":
            actions = [ f"Review failed released DVP results for {project_code} and confirm mitigation owners.",
                       "Investigate long-running jobs for optimization opportunities.", ]
        elif overall_status == "ACTIVITY IN PROGRESS":
            actions = [f"Follow up active {project_code} simulation work and complete pending DVP result reviews and releases.",
                       "Monitor resource consumption and long-running jobs.",]
        elif overall_status == "ON TRACK":
            actions = [f"Continue monitoring {project_code} released DVP results and planned simulation activity.",
                       "Review resource usage for optimization opportunities.",]
        else:
            actions = [f"Confirm whether simulation activity is planned for {project_code} in the next reporting period.",
                       "Verify that all expected domain data sources are available.",]
        
    for action_index, action in enumerate( actions[:2] ):
        action_x = ( 2.75 if action_index == 0 else 8.25 )
        action_color = ( COL_RED if action_index == 0 else COL_YELLOW )
        number_box = slide.shapes.add_shape( MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(action_x), Inches(5.41), Inches(0.28), Inches(0.28), )
        number_box.fill.solid()
        number_box.fill.fore_color.rgb = ( action_color ) 
        number_box.line.color.rgb = ( action_color )
        add_text( slide, action_index + 1, action_x, 5.41, 0.28, 0.28, size=10, bold=True, color=( RGBColor( 255, 255, 255, ) if action_index == 0 else COL_BLACK ), align=PP_ALIGN.CENTER, ) 
        add_text( slide, action, action_x + 0.40, 5.37, 4.25, 0.36, size=10, bold=True, color=RGBColor( 255, 255, 255, ), )

    return project_code


def get_record_project_code(record): return str( record.get("projectCodeFinal") or record.get("project_code") or record.get("projectCode") or record.get("Project") or record.get("project") or "" ).strip()


def get_record_domain_name(record): return str( record.get("domain") or record.get("Domain") or record.get("department") or record.get("Department") or record.get("simulationDomain") or "" ).strip()


def project_domain_weekly_records(weekly_data, project_code, domain_name):
    project_key = str(project_code or "").strip().upper()
    domain_key = str(domain_name or "").strip().lower()
    result = []

    for record in get_nested_records(weekly_data):
        record_project = get_record_project_code(record).upper()
        record_domain = get_record_domain_name(record).lower()

        if project_key and record_project != project_key:
            continue

        if ( domain_key and record_domain and domain_key not in record_domain and record_domain not in domain_key ):
            continue

        result.append(record)
    return result


def get_project_domain_overall_dvp(project_data, weekly_data, project_code, domain_name):
    references = { get_dvp_reference(record) for record in project_domain_weekly_records( weekly_data, project_code, domain_name, ) if get_dvp_reference(record) }

    if references:
        return len(references)

    items = project_data.get("dvp_items", [])
    if items:
        return len(items)

    return safe_int(project_data.get("dvp_count", 0))


def get_project_domain_overall_effort(project_data, weekly_data, project_code, domain_name):
    total = sum( safe_float( record.get("CPUHours") or record.get("cpu_hours") or record.get("cpuHours") or record.get("TotalCPUHours") or record.get("total_cpu_hours") ) 
                for record in project_domain_weekly_records( weekly_data, project_code, domain_name, ) )

    if total > 0:
        return total

    return safe_float( project_data.get("cpu_hours") or project_data.get("CPUHours") or project_data.get("total_cpu_hours") )


def get_project_domain_monthly_trend(weekly_data, project_code, domain_name):
    values = defaultdict(int)

    for record in project_domain_weekly_records( weekly_data, project_code, domain_name, ):
        record_date = get_record_date(record)
        
        if record_date:
            values[record_date.strftime("%d %b")] += get_record_jobs(record)

    return list(values.items())[-8:]


def get_project_domain_loop_codes(weekly_data, project_code, domain_name):
    values = defaultdict(int)

    for record in project_domain_weekly_records( weekly_data, project_code, domain_name, ):
        loop_code = get_loop_code(record)
        
        if loop_code:
            values[loop_code] += get_record_jobs(record)

    return sorted(values.items(), key=lambda item: item[1], reverse=True)[:6]


def get_project_domain_users(weekly_data, project_code, domain_name):
    values = defaultdict(int)

    for record in project_domain_weekly_records( weekly_data, project_code, domain_name, ):
        user_id = str( record.get("ClusterUser") or record.get("SMUser") or record.get("user") or record.get("user_id") or record.get("token_id") or "" ).strip()
        
        if user_id:
            values[user_id] += get_record_jobs(record)

    return sorted(values.items(), key=lambda item: item[1], reverse=True)[:5]

def add_project_comparison_charts( slide, this_week_dvp, overall_dvp, week_effort, overall_effort, reports_released, critical_dvps, ):
    week_effort_per_dvp = ( safe_float(week_effort) / safe_int(this_week_dvp) if safe_int(this_week_dvp) else 0.0 )
    overall_effort_per_dvp = ( safe_float(overall_effort) / safe_int(overall_dvp) if safe_int(overall_dvp) else 0.0 )
    chart_configs = [
        {
            "title": "WEEK DVP VS OVERALL DVP",
            "categories": [ "Week DVP", "Overall DVP", ],
            "values": [ safe_int(this_week_dvp), safe_int(overall_dvp), ],
            "colors": [ COL_BLUE, COL_BLACK, ],
            "x": 0.42,
            "number_format": "0",
        },
        {
            "title": "EFFORT PER DVP: WEEK VS OVERALL",
            "categories": [ "Week effort / DVP", "Overall effort / DVP", ],
            "values": [ week_effort_per_dvp, overall_effort_per_dvp, ],
            "colors": [ COL_YELLOW, COL_BLACK, ],
            "x": 4.62,
            "number_format": "#,##0",
        },
        {
            "title": "CRITICAL DVP REPORT RELEASED",
            "categories": [ "Released", "Pending", ],
            "values": [ safe_int(reports_released), max( safe_int(critical_dvps) - safe_int(reports_released), 0, ), ],
            "colors": [ COL_GREEN, COL_RED, ],
            "x": 8.82,
            "number_format": "0",
        },
    ]

    for config in chart_configs:
        panel_x = config["x"]
        panel_y = 3.28
        panel_width = 4.00
        panel_height = 1.32

        add_card( slide, panel_x, panel_y, panel_width, panel_height, fill=CARD_BG, line=CARD_LINE, )
        add_text( slide, config["title"], panel_x + 0.18, panel_y + 0.12, panel_width - 0.36, 0.20, size=9, bold=True, color=COL_TEXT, )
        chart_data = CategoryChartData()
        chart_data.categories = config[ "categories" ]
        chart_data.add_series( "Value", config["values"], )
        chart = slide.shapes.add_chart( XL_CHART_TYPE.BAR_CLUSTERED, Inches(panel_x + 0.21), Inches(panel_y + 0.43), Inches(panel_width - 0.43), Inches(0.68), chart_data, ).chart
        chart.has_title = False
        chart.has_legend = False

        try:
            chart.category_axis.reverse_order = True
            chart.category_axis.tick_labels.font.name = ( "Aptos" )
            chart.category_axis.tick_labels.font.size = ( Pt(7) )
            chart.category_axis.tick_labels.font.color.rgb = ( COL_TEXT )
            
        except Exception:
            pass

        try:
            chart.value_axis.minimum_scale = 0
            chart.value_axis.tick_labels.font.name = ( "Aptos" )
            chart.value_axis.tick_labels.font.size = ( Pt(7) )
            chart.value_axis.tick_labels.font.color.rgb = ( COL_MUTED )
            chart.value_axis.has_major_gridlines = True
            chart.value_axis.major_gridlines.format.line.color.rgb = ( RGBColor( 225, 228, 233, ) )
            chart.value_axis.major_gridlines.format.line.width = ( Pt(0.5) )
            
        except Exception:
            pass

        try:
            chart.plots[0].gap_width = 25
            chart.plots[0].vary_by_categories = True
            chart.plots[0].has_data_labels = True
            labels = chart.plots[0].data_labels
            labels.show_value = True
            labels.position = (XL_LABEL_POSITION.OUTSIDE_END)
            labels.font.name = "Aptos"
            labels.font.size = Pt(6)
            labels.font.bold = True
            labels.font.color.rgb = COL_TEXT
            labels.number_format = config["number_format"]
            
        except Exception:
            pass

        try:
            for index, point in enumerate( chart.series[0].points ):
                color = config["colors"][ index % len(config["colors"]) ]
                point.format.fill.solid()
                point.format.fill.fore_color.rgb = ( color )
                point.format.line.color.rgb = ( color )
                
        except Exception:
            pass

        try:
            chart.chart_area.format.fill.solid()
            chart.chart_area.format.fill.fore_color.rgb = ( COL_BG )
            chart.chart_area.format.line.color.rgb = (COL_BG)
            chart.plot_area.format.fill.solid()
            chart.plot_area.format.fill.fore_color.rgb = (COL_BG)
            chart.plot_area.format.line.color.rgb = (COL_BG)
        except Exception:
            pass



def get_project_last_week_dvp( project_code, domain_name, weekly_data, ):
    current_week_start = None
    references = set()
    records = get_nested_records( weekly_data )
    dates = [ date for record in records if (date := get_record_date(record)) ]

    if dates:
        current_week_start = max(dates)

    for record in records:
        record_project = str( record.get("projectCodeFinal") or record.get("project_code") or record.get("projectCode") or record.get("Project") or "" ).strip()
        record_domain = str( record.get("domain") or record.get("Domain") or record.get("department") or record.get("Department") or "" ).strip()
        record_date = get_record_date(record)

        if record_project.upper() != str( project_code ).upper():
            continue

        if ( record_domain and str(domain_name).lower() not in record_domain.lower() and record_domain.lower() not in str(domain_name).lower() ):
            continue

        if not record_date or not current_week_start:
            continue

        days_difference = ( current_week_start.date() - record_date.date() ).days

        if 7 <= days_difference < 14:
            reference = get_dvp_reference( record )

            if reference:
                references.add(reference)

    return len(references)

def slide_domain( prs, domain, domain_spec, weekly_data, selected_project_code, ):

    domain_name = domain.get( "domain", "Unknown", )
    project_data = next( ( project for project in domain.get( "projects", [], ) if str( project.get( "project_code", "", ) ).strip().upper() == str( selected_project_code ).strip().upper() ), None, )

    if project_data is None:
        return None

    slide = prs.slides.add_slide( prs.slide_layouts[6] )
    set_bg(slide)
    add_title( slide, ( f"{selected_project_code} | " f"{domain_name.upper()} DOMAIN STATUS" ), ( "Selected project • DVP status, effort per DVP, " "reports and operational charts" ), )
    week_dvp, passed, failed, rate = ( project_metrics(project_data) )

    # KPI ROW
    kpi_start_x = 0.42
    kpi_gap = 0.13
    kpi_width = 3.02

    add_kpi_card( slide, "Week DVP", week_dvp, kpi_start_x, w=kpi_width, value_color=COL_BLACK, )
    add_kpi_card( slide, "Passed", passed, kpi_start_x + kpi_width + kpi_gap, w=kpi_width, value_color=COL_GREEN, )
    add_kpi_card( slide, "Failed", failed, kpi_start_x + 2 * ( kpi_width + kpi_gap ), w=kpi_width, value_color=COL_RED, )
    add_kpi_card( slide, "Pass rate", f"{rate:.1f}%", kpi_start_x + 3 * ( kpi_width + kpi_gap ), w=kpi_width, value_color=( COL_GREEN if rate >= CORPORATE_PASS_TARGET else COL_RED ), )

    # UPPER ROW
    upper_y = 1.58
    upper_height = 1.55

    # PASS VS FAIL
    add_card( slide, 0.42, upper_y, 2.42, upper_height, )
    add_text( slide, "PASS VS FAIL", 0.60, upper_y + 0.14, 1.40, 0.18, size=10, bold=True, )
    donut_data = CategoryChartData()
    donut_data.categories = [ "Passed", "Failed", ]
    donut_data.add_series( "Status", [ passed, failed, ], )
    donut_chart = slide.shapes.add_chart( XL_CHART_TYPE.DOUGHNUT, Inches(0.58), Inches(upper_y + 0.38), Inches(1.52), Inches(1.00), donut_data, ).chart
    donut_chart.has_title = False
    donut_chart.has_legend = True
    donut_chart.legend.font.name = "Aptos"
    donut_chart.legend.font.size = Pt(7)
    donut_chart.legend.include_in_layout = False

    try:
        donut_chart.series[ 0 ].points[ 0 ].format.fill.solid()
        donut_chart.series[ 0 ].points[ 0 ].format.fill.fore_color.rgb = ( COL_GREEN )
        donut_chart.series[ 0 ].points[ 0 ].format.line.color.rgb = ( COL_GREEN )
        donut_chart.series[ 0 ].points[ 1 ].format.fill.solid()
        donut_chart.series[ 0 ].points[ 1 ].format.fill.fore_color.rgb = ( COL_RED )
        donut_chart.series[ 0 ].points[ 1 ].format.line.color.rgb = ( COL_RED )

    except Exception:
        pass

    add_text( slide, f"{rate:.1f}%", 2.05, upper_y + 0.72, 0.55, 0.24, size=11, bold=True, color=( COL_GREEN if rate >= CORPORATE_PASS_TARGET else COL_RED ), align=PP_ALIGN.CENTER, )

    # CRITICAL DVP TABLE
    add_card( slide, 3.02, upper_y, 9.90, upper_height, )
    add_text( slide, "LAST WEEKL CRITICAL DVPS AND OWNING SYSTEM", 3.20, upper_y + 0.14, 4.00, 0.18, size=9, bold=True, )
    failed_items = get_failed_items( project_data )[:3]
    critical_table = slide.shapes.add_table( len(failed_items) + 1, 2, Inches(3.20), Inches(upper_y + 0.40), Inches(9.50), Inches(0.86), ).table
    set_table_widths( critical_table, [ 2.65, 6.85, ], )
    critical_table.cell( 0, 0, ).text = "Owning system"
    critical_table.cell( 0, 1, ).text = "Critical DVP"
    
    for row, item in enumerate( failed_items, start=1, ):
        critical_table.cell( row, 0, ).text = ( get_item_system(item) or domain_name )[:38]
        critical_table.cell( row, 1, ).text = ( get_item_name(item) or "Not available" )[:100]

    fit_table( critical_table, font_size=7.5, header_font_size=8, row_height=0.21, )

    # PROJECT-SPECIFIC VALUES
    overall_dvp = ( get_project_domain_overall_dvp( project_data, weekly_data, selected_project_code, domain_name, ) )

    if overall_dvp < week_dvp:
        overall_dvp = week_dvp

    week_effort = safe_float( project_data.get( "cpu_hours" ) or project_data.get( "CPUHours" ) or project_data.get( "total_cpu_hours" ) )
    overall_effort = ( get_project_domain_overall_effort( project_data, weekly_data, selected_project_code, domain_name, ) )

    if overall_effort < week_effort:
        overall_effort = week_effort

    critical_items = get_failed_items( project_data )
    critical_dvps = len( critical_items )
    reports_released = 0

    for item in critical_items:
        released_date = ( item.get( "releasedDate" ) or item.get( "reportReleasedDate" ) or item.get( "report_released_date" ))
        released_status = str( item.get( "reportReleased" ) or item.get( "report_released" ) or item.get( "released" ) or item.get( "reportStatus" ) or "" ).strip().lower()

        if ( released_date or released_status in { "yes", "true", "released", "complete", "completed", "closed", } ):
            reports_released += 1

    if reports_released > critical_dvps:
        reports_released = critical_dvps

    # MIDDLE COMPARISON CHARTS
    add_project_comparison_charts( slide, week_dvp, overall_dvp, week_effort, overall_effort, reports_released, critical_dvps, )

    # BOTTOM PROJECT-SPECIFIC CHARTS
    add_domain_bottom_charts( slide, selected_project_code, domain_name, weekly_data, )
    return slide
       
def get_selected_project_analytics( data, weekly_data, selected_project_code, ):
    selected_project_key = str( selected_project_code or "" ).strip().upper()
    user_records = {}
    reference_jobs = {}
    reference_cpu_hours = {}
    reference_users = defaultdict(set)
    user_references = defaultdict(set)
    total_jobs = 0
    total_cpu_hours = 0.0
    domain_names = []

    for domain in data.get( "domains", [], ):
        domain_name = str( domain.get( "domain", "Unknown", ) ).strip()
        
        if domain_name.upper() == "FD-NVH":
            continue

        project_data = next( ( project for project in domain.get( "projects", [], ) if str( project.get( "project_code", "", ) ).strip().upper() == selected_project_key ), None, )

        if project_data is None:
            continue

        if domain_name not in domain_names: domain_names.append( domain_name )

        for user in domain.get( "top_users", [], ):
            user_id = get_user_id( user )
            jobs = get_user_jobs(user)
            key = (user_id,domain_name,)

            if key not in user_records:
                user_records[key] = { "user_id": user_id, "department": domain_name, "jobs": 0, "dvp_releases": 0, "primary_reference": "", "cpu_hours": 0.0, }

            user_records[key][ "jobs" ] += jobs

        for dvp_item in project_data.get( "dvp_items", [], ):
            reference = ( get_item_reference( dvp_item ) or get_item_name( dvp_item ) )
            
            if not reference:
                continue

            reference_jobs[ reference ] = ( reference_jobs.get( reference, 0, ) + safe_int( dvp_item.get( "job_count", dvp_item.get( "jobs", 0, ), ) ) )
            item_hours = ( get_item_cpu_hours( dvp_item ) )
            reference_cpu_hours[ reference ] = ( reference_cpu_hours.get( reference, 0.0, ) + item_hours )
            
    weekly_records = ( project_domain_weekly_records( weekly_data, selected_project_code, "", ) )
    
    for record in weekly_records:
        domain_name = ( get_record_domain_name( record ) or "Unknown" )

        if domain_name.upper() == "FD-NVH":
            continue

        user_id = str( record.get( "ClusterUser" ) or record.get( "SMUser" ) or record.get( "user" ) or record.get( "user_id" ) or record.get( "token_id" ) or "Unknown" ).strip()
        reference = ( get_dvp_reference( record ) or "Unmapped DVP" )
        jobs = get_record_jobs( record )
        cpu_hours = safe_float( record.get( "CPUHours" ) or record.get( "cpu_hours" ) or record.get( "cpuHours" ) or record.get( "TotalCPUHours" ) or record.get( "total_cpu_hours" ) )
        key = ( user_id, domain_name, )

        if key not in user_records:
            user_records[key] = { "user_id": user_id, "department": domain_name, "jobs": 0, "dvp_releases": 0, "primary_reference": "", "cpu_hours": 0.0, }

        user_records[key][ "jobs" ] += jobs
        user_records[key][ "cpu_hours" ] += cpu_hours
        user_references[key].add( reference )
        reference_users[ reference ].add( user_id )
        reference_jobs[ reference ] = ( reference_jobs.get( reference, 0, ) + jobs )
        reference_cpu_hours[ reference ] = ( reference_cpu_hours.get( reference, 0.0, ) + cpu_hours )
        total_jobs += jobs
        total_cpu_hours += cpu_hours

    for key, record in user_records.items():
        references = user_references.get( key, set(), )
        record[ "dvp_releases" ] = len(references)

        if references:
            record[ "primary_reference" ] = max( references, key=lambda reference: ( reference_jobs.get( reference, 0, ) ), )

    users = sorted( user_records.values(), key=lambda item: ( item["jobs"], item["cpu_hours"], ), reverse=True, )
    references = sorted( reference_jobs.items(), key=lambda item: ( item[1], reference_cpu_hours.get( item[0], 0.0, ), ), reverse=True, )

    if total_jobs == 0:
        total_jobs = sum( user["jobs"] for user in users )

    if total_cpu_hours == 0:
        total_cpu_hours = sum( user["cpu_hours"] for user in users )

    if total_cpu_hours == 0:
        total_cpu_hours = sum( reference_cpu_hours.values() )

    return {
        "users": users,
        "references": references,
        "reference_jobs": reference_jobs,
        "reference_cpu_hours": (reference_cpu_hours),
        "active_users": len( { user["user_id"] for user in users if user["user_id"] != "Unknown" }),
        "total_jobs": total_jobs,
        "dvp_references": len(reference_jobs),
        "total_cpu_hours": (total_cpu_hours),
        "domains": domain_names,
    }

def slide_user_dvp_analytics( prs, data, weekly_data, selected_project_code, ):
    
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    analytics = (get_selected_project_analytics(data,weekly_data,selected_project_code,))
    users = analytics["users"]
    references = analytics["references"]
    reference_jobs = analytics["reference_jobs"]
    reference_cpu_hours = analytics["reference_cpu_hours"]

    add_title(slide,(f"{selected_project_code} | ""USER AND DVP WORKLOAD ANALYTICS"),("Selected project • Token workload, ""DVP releases and ownership"),)

    # =========================================================
    # KPI ROW
    # =========================================================

    kpi_start_x = 0.42
    kpi_width = 2.98
    kpi_gap = 0.15

    add_kpi_card( slide, "Active users", analytics[ "active_users" ], kpi_start_x, y=0.66, w=kpi_width, h=0.67, value_color=COL_BLACK, ) 
    add_kpi_card( slide, "Simulation jobs", analytics[ "total_jobs" ], kpi_start_x + kpi_width + kpi_gap, y=0.66, w=kpi_width, h=0.67, value_color=COL_BLUE, ) 
    add_kpi_card( slide, "DVP references", analytics[ "dvp_references" ], kpi_start_x + 2 * ( kpi_width + kpi_gap ), y=0.66, w=kpi_width, h=0.67, value_color=COL_GREEN, ) 
    add_kpi_card( slide, "CPU hours", ( f"{analytics['total_cpu_hours']:,.0f}" ), kpi_start_x + 3 * ( kpi_width + kpi_gap ), y=0.66, w=kpi_width, h=0.67, value_color=COL_YELLOW, )

    category_colors = [ COL_RED, COL_BLUE, COL_GREEN, COL_YELLOW, COL_DARK_RED, COL_BLACK, ]

    # =========================================================
    # TOKEN ID VS SIMULATION JOBS
    # =========================================================

    add_card( slide, 0.42, 1.55, 6.08, 2.43, fill=CARD_BG, line=CARD_LINE, ) 
    add_text( slide, "TOKEN ID VS SIMULATION JOBS", 0.62, 1.72, 3.40, 0.20, size=10, bold=True, )

    top_users = users[:6]

    if top_users:

        user_chart_data = (CategoryChartData())
        user_chart_data.categories = [user["user_id"]for user in top_users]
        user_chart_data.add_series("Jobs",[user["jobs"]for user in top_users],)
        user_chart = (slide.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED,Inches(0.64),Inches(2.08),Inches(5.56),Inches(1.55),user_chart_data,).chart)
        user_chart.has_title = True
        user_chart.chart_title.text_frame.text = ("Jobs")
        user_chart.has_legend = False
        style_chart(user_chart,axis_font_size=7,show_legend=False,)

        try:
            title_paragraph = (user_chart.chart_title.text_frame.paragraphs[0])
            title_paragraph.font.name = ("Aptos")
            title_paragraph.font.size = (Pt(12))
            title_paragraph.font.bold = True
            title_paragraph.font.color.rgb = (COL_BLACK)
            user_chart.category_axis.reverse_order = (True)
            user_chart.category_axis.tick_labels.font.size = (Pt(7.5))
            user_chart.plots[0].gap_width = 30
            user_chart.plots[0].vary_by_categories = True
            user_chart.plots[0].has_data_labels = True
            labels = (user_chart.plots[0].data_labels)
            labels.show_value = True
            labels.position = (XL_LABEL_POSITION.OUTSIDE_END)
            labels.font.name = "Aptos"
            labels.font.size = Pt(8)
            labels.font.bold = True
            labels.font.color.rgb = (COL_TEXT)

            for index, point in enumerate(user_chart.series[0].points):
                color = category_colors[index % len(category_colors)]
                point.format.fill.solid()
                point.format.fill.fore_color.rgb = (color)
                point.format.line.color.rgb = (color)

        except Exception:
            pass

    else:

        add_text( slide, ( "No selected-project user " "workload data available." ), 0.64, 2.40, 5.40, 0.35, size=9, color=COL_MUTED, )

    # =========================================================
    # DVP REFERENCE VS JOBS
    # =========================================================

    add_card( slide, 6.73, 1.55, 6.20, 2.43, fill=CARD_BG, line=CARD_LINE, )

    add_text( slide, "DVP REFERENCE VS JOBS", 6.93, 1.72, 3.40, 0.20, size=10, bold=True, )

    top_references = references[:6]

    if top_references:

        reference_chart_data = ( CategoryChartData() )

        reference_chart_data.categories = [ reference[:28] for reference, jobs in top_references ]

        reference_chart_data.add_series( "Jobs", [ jobs for reference, jobs in top_references ], )

        reference_chart = ( slide.shapes.add_chart( XL_CHART_TYPE.BAR_CLUSTERED, Inches(6.95), Inches(2.08), Inches(5.68), Inches(1.55), reference_chart_data, ).chart )

        reference_chart.has_title = True

        reference_chart.chart_title.text_frame.text = ( "Jobs" )

        reference_chart.has_legend = False

        style_chart( reference_chart, axis_font_size=7, show_legend=False, )
        try:

            title_paragraph = ( reference_chart .chart_title .text_frame .paragraphs[0] )
            title_paragraph.font.name = ( "Aptos" )
            title_paragraph.font.size = ( Pt(12) )
            title_paragraph.font.bold = True
            title_paragraph.font.color.rgb = ( COL_BLACK )
            reference_chart.category_axis.reverse_order = ( True )
            reference_chart.category_axis.tick_labels.font.size = ( Pt(7) )
            reference_chart.plots[ 0 ].gap_width = 30
            reference_chart.plots[ 0 ].vary_by_categories = True
            reference_chart.plots[ 0 ].has_data_labels = True
            labels = ( reference_chart .plots[0] .data_labels )
            labels.show_value = True
            labels.position = ( XL_LABEL_POSITION.OUTSIDE_END )
            labels.font.name = ( "Aptos" )
            labels.font.size = Pt(8)
            labels.font.bold = True
            labels.font.color.rgb = ( COL_TEXT )
            
            for index, point in enumerate( reference_chart .series[0] .points ):
                color = category_colors[ index % len(category_colors) ]
                point.format.fill.solid()
                point.format.fill.fore_color.rgb = ( color )
                point.format.line.color.rgb = ( color )

        except Exception:
            pass

    else:
        add_text( slide, ( "No selected-project DVP " "reference data available." ), 6.95, 2.40, 5.40, 0.35, size=9, color=COL_MUTED, )
    # =========================================================
    # WORKLOAD OWNERSHIP TABLE
    # =========================================================

    add_card( slide, 0.42, 4.20, 12.51, 2.48, fill=CARD_BG, line=CARD_LINE, ) 
    add_text( slide, ( "WORKLOAD OWNERSHIP " "AND DVP COVERAGE" ), 0.62, 4.37, 4.30, 0.20, size=10, bold=True, )

    table_users = users[:6] 
    ownership_table = ( slide.shapes.add_table( len(table_users) + 1, 6, Inches(0.62), Inches(4.72), Inches(12.08), Inches(1.55), ).table ) 
    set_table_widths( ownership_table, [ 1.45, 2.10, 0.75, 1.25, 4.53, 2.00, ], ) 
    headers = [ "Token ID", "Department", "Jobs", "DVP Releases", "Primary DVP Reference", "CPU Hours", ]
    
    for column, header in enumerate( headers ):
        ownership_table.cell( 0, column, ).text = header
        
    for row, user in enumerate( table_users, start=1, ):

        ownership_table.cell( row, 0, ).text = user[ "user_id" ] 
        ownership_table.cell( row, 1, ).text = user[ "department" ] 
        ownership_table.cell( row, 2, ).text = str( user["jobs"] ) 
        ownership_table.cell( row, 3, ).text = str( user["dvp_releases"] ) 
        ownership_table.cell( row, 4, ).text = ( user[ "primary_reference" ][:65] or "Not mapped" ) 
        ownership_table.cell( row, 5, ).text = ( f"{user['cpu_hours']:,.0f}" )

    fit_table( ownership_table, font_size=8, header_font_size=9, row_height=0.245, )
    return slide
       

def get_item_name(item):
    return str( item.get("dvpItemName") or item.get("dvpName") or item.get("dvp_item_name") or item.get("name") or "" ).strip()

def get_item_system(item):
    return str( item.get("systemName") or item.get("system") or item.get("subSystemName") or item.get("department") or item.get("dept") or "").strip()

def get_item_reference(item):
    return str( item.get("dvpReference") or item.get("dvpRef") or item.get("dvpId") or item.get("dvpID") or item.get("id") or get_item_name(item) ).strip()

def get_item_cpu_hours(item):
    return safe_float( item.get("cpu_hours") or item.get("CPUHours") or item.get("cpuHours") or item.get("total_cpu_hours") or item.get("TotalCPUHours") )

def get_failed_items(project):
    items = project.get("failed_dvp_items", [])
    if not items: items = project.get("failed_dvps", [])
    return items or []

def get_domain_failed_items(domain):
    items = list(domain.get("failed_dvps", []) or [])
    if not items:
        for project in domain.get("projects", []):
            items.extend(get_failed_items(project))
    return items



def get_user_id(user):
    return str( user.get("user") or user.get("user_id") or user.get("token_id") or user.get("SMUser") or user.get("User") or "Unknown" )

def get_user_jobs(user):
    return safe_int( user.get("job_count") or user.get("jobs") or user.get("Jobs") or user.get("simulation_jobs") )
def get_full_status_counts(obj):

    latest = obj.get("latest_status") or {}
    if latest:
        return {
            "not_meeting": safe_int(latest.get("not_meeting")),
            "work_in_progress": safe_int(latest.get("work_in_progress")),
            "meeting": safe_int(latest.get("meeting")),
            "solution": safe_int(latest.get("solution_available")),
        }
    result = { "not_meeting": 0, "work_in_progress": 0, "meeting": 0, "solution": 0, }

    for status, count in obj.get( "dvp_status", {}, ).items():
        status_name = str( status or "" ).strip().lower()
        value = safe_int(count)

        if "not meeting" in status_name:
            result["not_meeting"] += value

        elif ( "work in progress" in status_name or status_name == "wip" or "in progress" in status_name ):
            result["work_in_progress"] += value

        elif "solution" in status_name:
            result["solution"] += value

        elif ( "performance met" in status_name or status_name == "meeting" or status_name == "met" or status_name == "passed" or status_name == "pass" ):
            result["meeting"] += value

    return result

def add_status_stacked_bar( slide, x, y, w, h, not_meeting, work_in_progress, meeting, solution, ):

    bar_height = max( safe_float(h), 0.42, )
    status_values = [ { "value": safe_int(not_meeting), "color": COL_RED, }, 
                     { "value": safe_int(work_in_progress), "color": COL_BLUE, }, 
                     { "value": safe_int(meeting), "color": COL_GREEN, }, 
                     { "value": safe_int(solution), "color": COL_YELLOW, }, ]

    total_value = sum( item["value"] for item in status_values )

    background = slide.shapes.add_shape( MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(bar_height), )

    background.fill.solid()
    background.fill.fore_color.rgb = RGBColor( 235, 237, 240, )

    background.line.color.rgb = RGBColor( 235, 237, 240, )

    if total_value <= 0:
        return background
    current_x = x

    for item in status_values:
        value = item["value"]

        if value <= 0:
            continue

        segment_width = ( w * value / total_value )
        segment = slide.shapes.add_shape( MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(current_x), Inches(y), Inches(segment_width), Inches(bar_height), )
        segment.fill.solid()
        segment.fill.fore_color.rgb = item[ "color" ] 
        segment.line.color.rgb = item[ "color" ]
        current_x += segment_width

    return background


def get_week_dvp_count( domain, weekly_data, ):
    summary = domain.get( "summary", {}, )
    value = safe_int( summary.get( "dvp_count", domain.get( "dvp_count", 0, ), ) )

    if value > 0:
        return value

    project_total = sum( safe_int( project.get( "dvp_count", 0, ) )
        for project in domain.get( "projects", [], ) )

    return project_total

def get_overall_dvp_count( domain, weekly_data, ):
    domain_name = str( domain.get( "domain", "", ) ).strip().lower()
    references = set()

    for record in get_nested_records( weekly_data ):
        record_domain = str(
            record.get("domain")
            or record.get("Domain")
            or record.get("department")
            or record.get("Department")
            or record.get("simulationDomain")
            or ""
        ).strip().lower()

        if ( record_domain and domain_name and domain_name not in record_domain and record_domain not in domain_name ):
            continue

        reference = get_dvp_reference( record )

        if reference:
            references.add(reference)

    if references:
        return len(references)

    overall_count = 0

    for project in domain.get( "projects", [], ):

        project_items = project.get( "dvp_items", [], )

        if project_items: 
            overall_count += len( project_items )
        else:
            overall_count += safe_int( project.get( "dvp_count", 0, ) )

    if overall_count > 0:
        return overall_count

    return get_week_dvp_count( domain, weekly_data, )
    
def get_week_effort( domain, weekly_data, ):
    summary = domain.get( "summary", {}, )

    value = safe_float(
        summary.get("cpu_hours")
        or summary.get("CPUHours")
        or summary.get("total_cpu_hours")
        or summary.get("totalCpuHours")
    )

    if value > 0:
        return value

    return sum(
        safe_float(
            project.get("cpu_hours")
            or project.get("CPUHours")
            or project.get("total_cpu_hours")
        )
        for project in domain.get( "projects", [], ) )

def get_overall_effort( domain, weekly_data, ):

    domain_name = str( domain.get( "domain", "", ) ).strip().lower()
    total = 0.0

    for record in get_nested_records( weekly_data ):
        record_domain = str(
            record.get("domain")
            or record.get("Domain")
            or record.get("department")
            or record.get("Department")
            or record.get("simulationDomain")or "").strip().lower()

        if ( record_domain and domain_name and domain_name not in record_domain and record_domain not in domain_name ):
            continue

        total += safe_float(
            record.get("CPUHours")
            or record.get("cpu_hours")
            or record.get("cpuHours")
            or record.get("TotalCPUHours")
            or record.get("total_cpu_hours"))

    if total > 0:
        return total
    return get_week_effort( domain, weekly_data )

def get_critical_report_count( domain, ):
    released_count = 0

    for item in get_domain_failed_items( domain ):

        released_date = ( item.get("releasedDate") or item.get("reportReleasedDate") or item.get("report_released_date") )
        released_status = str(
            item.get("reportReleased")
            or item.get("report_released")
            or item.get("released")
            or item.get("reportStatus")
            or item.get("status")
            or ""
        ).strip().lower()

        if released_date:

            released_count += 1

        elif released_status in {
            "yes",
            "true",
            "released",
            "complete",
            "completed",
            "closed",
        }:

            released_count += 1

    return released_count

def get_domain_monthly_trend( domain, weekly_data, ):
    domain_name = str( domain.get( "domain", "", ) ).strip().lower()
    date_values = defaultdict(int)

    for record in get_nested_records( weekly_data ):
        record_domain = str(
            record.get("domain")
            or record.get("Domain")
            or record.get("department")
            or record.get("Department")
            or record.get("simulationDomain")or "").strip().lower()
        
        if ( record_domain and domain_name and domain_name not in record_domain and record_domain not in domain_name ):
            continue
        record_date = get_record_date( record )
        
        if not record_date:
            continue
        date_key = record_date.strftime( "%d %b" )
        date_values[date_key] += ( get_record_jobs(record) )

    return list( date_values.items() )[-8:]

def get_domain_loop_codes( domain, weekly_data, ):
    domain_name = str( domain.get( "domain", "", ) ).strip().lower()
    loop_values = defaultdict(int)

    for record in get_nested_records( weekly_data ):

        record_domain = str(
            record.get("domain")
            or record.get("Domain")
            or record.get("department")
            or record.get("Department")
            or record.get("simulationDomain")
            or ""
        ).strip().lower()

        if (
            record_domain
            and domain_name
            and domain_name not in record_domain
            and record_domain not in domain_name
        ):
            continue

        loop_code = get_loop_code(
            record
        )

        if loop_code:

            loop_values[loop_code] += (
                get_record_jobs(record)
            )

    return sorted(
        loop_values.items(),
        key=lambda item: item[1],
        reverse=True,
    )[:8]
def get_user_dvp_reference_data(
    weekly_data,
):

    user_dvp = defaultdict(
        lambda: defaultdict(int)
    )

    for record in get_nested_records(
        weekly_data
    ):

        user_id = str(
            record.get("ClusterUser")
            or record.get("SMUser")
            or record.get("user")
            or record.get("user_id")
            or record.get("token_id")
            or ""
        ).strip()

        reference = get_dvp_reference(
            record
        )

        if user_id and reference:

            user_dvp[user_id][
                reference
            ] += get_record_jobs(
                record
            )

    user_totals = sorted(
        (
            (
                user_id,
                sum(
                    references.values()
                ),
            )
            for user_id, references
            in user_dvp.items()
        ),
        key=lambda item: item[1],
        reverse=True,
    )

    selected_users = [
        item[0]
        for item in user_totals[:12]
    ]

    reference_totals = defaultdict(int)

    for user_id in selected_users:

        for reference, count in (
            user_dvp[user_id].items()
        ):

            reference_totals[
                reference
            ] += count

    selected_references = [
        item[0]
        for item in sorted(
            reference_totals.items(),
            key=lambda item: item[1],
            reverse=True,
        )[:10]
    ]

    return (
        user_dvp,
        selected_users,
        selected_references,
    )
def get_dvp_total_hours_data(
    weekly_data,
):

    total_hours = defaultdict(float)

    for record in get_nested_records(
        weekly_data
    ):

        reference = get_dvp_reference(
            record
        )

        if not reference:
            continue

        total_hours[
            reference
        ] += get_dvp_total_hours(
            record
        )

    return [
        item
        for item in sorted(
            total_hours.items(),
            key=lambda item: item[1],
            reverse=True,
        )
        if item[1] > 0
    ][:20]
    
    
def add_domain_comparison_metrics(
    slide,
    week_dvp,
    overall_dvp,
    week_effort,
    overall_effort,
    reports_released,
    critical_dvps,
):

    metrics = [
        {
            "left_label": "WEEK DVP",
            "left_value": str(week_dvp),
            "right_label": "OVERALL DVP",
            "right_value": str(overall_dvp),
            "color": COL_BLUE,
        },
        {
            "left_label": "WEEK EFFORT",
            "left_value": (
                f"{week_effort:,.0f} h"
            ),
            "right_label": "OVERALL EFFORT",
            "right_value": (
                f"{overall_effort:,.0f} h"
            ),
            "color": COL_YELLOW,
        },
        {
            "left_label": "REPORTS RELEASED",
            "left_value": str(
                reports_released
            ),
            "right_label": "CRITICAL DVPS",
            "right_value": str(
                critical_dvps
            ),
            "color": COL_GREEN,
        },
    ]

    start_x = 6.06
    start_y = 3.36
    card_width = 2.08
    gap = 0.10

    for index, metric in enumerate( metrics ):
        x = start_x + index * (card_width + gap)
        add_card(slide,x,start_y,card_width,0.43,fill=RGBColor(250,250,250,),line=CARD_LINE,)
        accent = slide.shapes.add_shape( MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(x), Inches(start_y), Inches(0.055), Inches(0.43), )
        accent.fill.solid()
        accent.fill.fore_color.rgb = ( metric["color"] )
        accent.line.color.rgb = ( metric["color"] )
        add_text( slide, metric["left_label"], x + 0.13, start_y + 0.045, 0.82, 0.11, size=5, bold=True, color=COL_MUTED, ) 
        add_text( slide, metric["left_value"], x + 0.13, start_y + 0.19, 0.86, 0.17, size=8, bold=True, color=metric["color"], ) 
        add_text( slide, metric["right_label"], x + 1.03, start_y + 0.045, 0.90, 0.11, size=5, bold=True, color=COL_MUTED, ) 
        add_text( slide, metric["right_value"], x + 1.03, start_y + 0.19, 0.90, 0.18, size=7, bold=True, color=COL_BLACK, )    
    
def add_domain_bottom_charts(
    slide,
    project_code,
    domain_name,
    weekly_data,
):

    category_colors = [
        COL_RED,
        COL_BLUE,
        COL_GREEN,
        COL_YELLOW,
        COL_DARK_RED,
        COL_BLACK,
    ]

    monthly_trend = (
        get_project_domain_monthly_trend(
            weekly_data,
            project_code,
            domain_name,
        )
    )

    project_users = (
        get_project_domain_users(
            weekly_data,
            project_code,
            domain_name,
        )
    )

    loop_codes = (
        get_project_domain_loop_codes(
            weekly_data,
            project_code,
            domain_name,
        )
    )

    # =========================================================
    # MONTHLY TREND
    # =========================================================

    add_card(
        slide,
        0.42,
        4.82,
        4.00,
        1.92,
        fill=CARD_BG,
        line=CARD_LINE,
    )

    add_text(
        slide,
        "MONTHLY TREND",
        0.60,
        4.96,
        2.50,
        0.20,
        size=9,
        bold=True,
    )

    if monthly_trend:

        monthly_data = CategoryChartData()

        monthly_data.categories = [
            item[0]
            for item in monthly_trend
        ]

        monthly_data.add_series(
            "Jobs",
            [
                item[1]
                for item in monthly_trend
            ],
        )

        monthly_chart = slide.shapes.add_chart(
            XL_CHART_TYPE.LINE_MARKERS,
            Inches(0.62),
            Inches(5.28),
            Inches(3.53),
            Inches(1.13),
            monthly_data,
        ).chart

        monthly_chart.has_title = True
        monthly_chart.chart_title.text_frame.text = (
            "Jobs"
        )

        monthly_chart.has_legend = False

        style_chart(
            monthly_chart,
            axis_font_size=6,
            show_legend=False,
        )

        try:
            title_paragraph = (
                monthly_chart
                .chart_title
                .text_frame
                .paragraphs[0]
            )

            title_paragraph.font.name = "Aptos"
            title_paragraph.font.size = Pt(12)
            title_paragraph.font.bold = True
            title_paragraph.font.color.rgb = (
                COL_BLACK
            )
        except Exception:
            pass

        try:
            series = monthly_chart.series[0]

            series.format.line.color.rgb = (
                COL_RED
            )

            series.format.line.width = Pt(2.4)

            series.marker.size = 7

            series.marker.format.fill.solid()

            series.marker.format.fill.fore_color.rgb = (
                COL_RED
            )

            series.marker.format.line.color.rgb = (
                COL_RED
            )
        except Exception:
            pass

    else:

        add_text(
            slide,
            "No project trend data available.",
            0.62,
            5.42,
            3.40,
            0.30,
            size=8,
            color=COL_MUTED,
        )

    # =========================================================
    # RESOURCE UTILIZATION
    # =========================================================

    add_card(
        slide,
        4.62,
        4.82,
        4.00,
        1.92,
        fill=CARD_BG,
        line=CARD_LINE,
    )

    add_text(
        slide,
        "RESOURCE UTILIZATION",
        4.80,
        4.96,
        2.80,
        0.20,
        size=9,
        bold=True,
    )

    if project_users:

        user_data = CategoryChartData()

        user_data.categories = [
            item[0]
            for item in project_users[:5]
        ]

        user_data.add_series(
            "Jobs",
            [
                item[1]
                for item in project_users[:5]
            ],
        )

        user_chart = slide.shapes.add_chart(
            XL_CHART_TYPE.BAR_CLUSTERED,
            Inches(4.80),
            Inches(5.28),
            Inches(3.56),
            Inches(1.13),
            user_data,
        ).chart

        user_chart.has_title = True
        user_chart.chart_title.text_frame.text = (
            "Jobs"
        )

        user_chart.has_legend = False

        style_chart(
            user_chart,
            axis_font_size=6,
            show_legend=False,
        )

        try:
            title_paragraph = (
                user_chart
                .chart_title
                .text_frame
                .paragraphs[0]
            )

            title_paragraph.font.name = "Aptos"
            title_paragraph.font.size = Pt(12)
            title_paragraph.font.bold = True
            title_paragraph.font.color.rgb = (
                COL_BLACK
            )
        except Exception:
            pass

        try:
            user_chart.category_axis.reverse_order = (
                True
            )

            user_chart.category_axis.tick_labels.font.name = (
                "Aptos"
            )

            user_chart.category_axis.tick_labels.font.size = (
                Pt(6.8)
            )

            user_chart.category_axis.tick_labels.font.color.rgb = (
                COL_TEXT
            )
        except Exception:
            pass

        try:
            user_chart.plots[0].gap_width = 24
            user_chart.plots[0].vary_by_categories = True
            user_chart.plots[0].has_data_labels = True

            labels = user_chart.plots[0].data_labels

            labels.show_value = True

            labels.position = (
                XL_LABEL_POSITION.OUTSIDE_END
            )

            labels.font.name = "Aptos"
            labels.font.size = Pt(7)
            labels.font.bold = True
            labels.font.color.rgb = COL_TEXT
        except Exception:
            pass

        try:
            for index, point in enumerate(
                user_chart.series[0].points
            ):

                color = category_colors[
                    index
                    % len(category_colors)
                ]

                point.format.fill.solid()

                point.format.fill.fore_color.rgb = (
                    color
                )

                point.format.line.color.rgb = (
                    color
                )
        except Exception:
            pass

    else:

        add_text(
            slide,
            "No project resource data available.",
            4.80,
            5.42,
            3.40,
            0.30,
            size=8,
            color=COL_MUTED,
        )

    # =========================================================
    # TOP LOOP CODES
    # =========================================================

    add_card( slide, 8.82, 4.82, 4.00, 1.92, fill=CARD_BG, line=CARD_LINE, )
    add_text( slide, "TOP LOOP CODES", 9.00, 4.96, 2.80, 0.20, size=9, bold=True, )

    if loop_codes:
        loop_data = CategoryChartData()
        loop_data.categories = [ item[0] for item in loop_codes[:5] ]
        loop_data.add_series( "Jobs", [ item[1] for item in loop_codes[:5] ], )
        loop_chart = slide.shapes.add_chart( XL_CHART_TYPE.BAR_CLUSTERED, Inches(9.00), Inches(5.28), Inches(3.56), Inches(1.13), loop_data, ).chart
        loop_chart.has_title = True
        loop_chart.chart_title.text_frame.text = ( "Jobs" )
        loop_chart.has_legend = False
        style_chart( loop_chart, axis_font_size=6, show_legend=False, )

        try:
            title_paragraph = ( loop_chart .chart_title .text_frame .paragraphs[0] )
            title_paragraph.font.name = "Aptos"
            title_paragraph.font.size = Pt(12)
            title_paragraph.font.bold = True
            title_paragraph.font.color.rgb = (COL_BLACK)
        except Exception:
            pass

        try:
            loop_chart.category_axis.reverse_order = (True)
            loop_chart.category_axis.tick_labels.font.name = ("Aptos")
            loop_chart.category_axis.tick_labels.font.size = (Pt(6.8))
            loop_chart.category_axis.tick_labels.font.color.rgb = (COL_TEXT)
        except Exception:
            pass

        try:
            loop_chart.plots[0].gap_width = 24
            loop_chart.plots[0].vary_by_categories = True
            loop_chart.plots[0].has_data_labels = True

            labels = loop_chart.plots[0].data_labels
            labels.show_value = True
            labels.position = (XL_LABEL_POSITION.OUTSIDE_END)
            labels.font.name = "Aptos"
            labels.font.size = Pt(7)
            labels.font.bold = True
            labels.font.color.rgb = COL_TEXT
        except Exception:
            pass

        try:
            for index, point in enumerate( loop_chart.series[0].points ):
                color = category_colors[ index % len(category_colors) ]
                point.format.fill.solid()
                point.format.fill.fore_color.rgb = ( color )
                point.format.line.color.rgb = ( color )
        except Exception:
            pass

    else:

        add_text( slide, "No project loop-code data available.", 9.00, 5.42, 3.40, 0.30, size=8, color=COL_MUTED, )


def get_runtime_project(item):
    return str( item.get("projectCodeFinal") or item.get("project_code") or item.get("project") or item.get("Project") or "Unknown" )

def get_runtime_user(item):
    return str( item.get("SMUser") or item.get("user") or item.get("user_id") or item.get("token_id") or "Unknown" )

def get_runtime_job_name(item):
    return str( item.get("JobName") or item.get("job_name") or item.get("job") or item.get("solver") or "Unknown" )

def get_runtime_cpu_hours(item):
    return safe_float( item.get("CPUHours") or item.get("cpu_hours") or item.get("cpuHours") or item.get("total_cpu_hours") )

def get_runtime_hours(item):
    return safe_float( item.get("runtime_hours") or item.get("RuntimeHours") or item.get("elapsed_hours") or item.get("ElapsedHours") or item.get("runtime") )



def get_spec_domain(spec, domain_name):
    for item in spec.get("domains", []):
        if item.get("domain") == domain_name:
            return item
    return { "domain": domain_name, "critical_issues": [], "executive_remarks": [], }

def get_all_projects(data):
    grouped = {}

    for domain in data.get("domains", []):
        domain_name = domain.get("domain", "Unknown")

        for project in domain.get("projects", []):
            code = str(project.get("project_code", "Unknown")).strip()

            if code not in grouped:
                grouped[code] = { "project": code, "dvp": 0, "critical": 0, "jobs": 0, "cpu_hours": 0.0, "p95_runtime_hours": 0.0,
                    "status": { "Performance Met": 0, "Not Meeting Performance": 0, "Not Meeting Internal Target": 0, "Work In Progress": 0, },
                    "domains": [], "failed_items": [], "domain_details": [],}

            record = grouped[code]
            total, passed, failed, rate = project_metrics(project)
            status = get_status_counts(project)

            record["dvp"] += total
            record["critical"] += failed
            record["jobs"] += safe_int(project.get("job_count", project.get("jobs", 0)))
            record["cpu_hours"] += safe_float(project.get("cpu_hours"))
            record["p95_runtime_hours"] = max( record["p95_runtime_hours"], safe_float(project.get("p95_runtime_hours")),)

            if domain_name not in record["domains"]:
                record["domains"].append(domain_name)
            for key, value in status.items():
                record["status"][key] += value
            record["failed_items"].extend(get_failed_items(project))

            record["domain_details"].append(
                {
                    "domain": domain_name,
                    "dvp": total,
                    "passed": passed,
                    "failed": failed,
                    "pass_rate": rate,
                    "jobs": safe_int(project.get("job_count", project.get("jobs", 0))),
                    "cpu_hours": safe_float(project.get("cpu_hours")),
                }
            )

    result = list(grouped.values())

    for record in result:
        record["cpu_hours"] = round(record["cpu_hours"], 1)
        record["p95_runtime_hours"] = round( record["p95_runtime_hours"], 1, )
        record["pass_rate"] = ( round( (max(record["dvp"] - record["critical"], 0) / record["dvp"]) * 100, 1, ) if record["dvp"] else 0.0 )
    return result



def style_table( table, header_color=TABLE_HEADER, ):
    fit_table( table, font_size=9, header_font_size=9, header_color=header_color, )

def set_table_widths(table, widths):
    for index, width in enumerate(widths):
        table.columns[index].width = Inches(width)

def set_cell_heat( cell, value, ):
    value = safe_float(value)
    cell.fill.solid()
    if value >= 5:        cell.fill.fore_color.rgb = HEAT_RED
    elif value > 0:        cell.fill.fore_color.rgb = HEAT_AMBER
    else:        cell.fill.fore_color.rgb = HEAT_GREEN
    for paragraph in cell.text_frame.paragraphs:
        paragraph.font.name = "Aptos"
        paragraph.font.bold = True
        if value >= 5:            paragraph.font.color.rgb = COL_DARK_RED
        elif value > 0:            paragraph.font.color.rgb = COL_AMBER
        else:            paragraph.font.color.rgb = COL_GREEN

def style_chart( chart, axis_font_size=7, show_legend=False, ):

    chart.has_legend = show_legend

    if show_legend:

        chart.legend.font.name = "Aptos"
        chart.legend.font.size = Pt( axis_font_size )
        chart.legend.font.color.rgb = (COL_MUTED )
        chart.legend.include_in_layout = False

    try:
        chart.category_axis.tick_labels.font.name = ("Aptos")
        chart.category_axis.tick_labels.font.size = Pt(axis_font_size)
        chart.category_axis.tick_labels.font.color.rgb = (COL_TEXT)
    except Exception:
        pass

    try:
        chart.value_axis.tick_labels.font.name = ("Aptos")
        chart.value_axis.tick_labels.font.size = Pt(axis_font_size)
        chart.value_axis.tick_labels.font.color.rgb = (COL_TEXT)
        chart.value_axis.has_major_gridlines = True
        chart.value_axis.major_gridlines.format.line.color.rgb = (RGBColor(225, 228, 233))
        chart.value_axis.major_gridlines.format.line.width = (Pt(0.6))
    except Exception:
        pass

    try:
        chart.chart_area.format.fill.solid()
        chart.chart_area.format.fill.fore_color.rgb = ( COL_BG )
        chart.chart_area.format.line.color.rgb = ( COL_BG )
    except Exception:
        pass

    try:
        chart.plot_area.format.fill.solid()
        chart.plot_area.format.fill.fore_color.rgb = ( COL_BG )
        chart.plot_area.format.line.color.rgb = ( COL_BG )
    except Exception:
        pass

def set_bg(slide):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = COL_BG

def add_text( slide, text, x, y, w, h, size=12, bold=False, color=COL_TEXT, align=PP_ALIGN.LEFT, ):
    box = slide.shapes.add_textbox( Inches(x), Inches(y), Inches(w), Inches(h), )
    text_frame = box.text_frame
    text_frame.clear()
    text_frame.word_wrap = True
    text_frame.margin_left = Inches(0.03)
    text_frame.margin_right = Inches(0.03)
    text_frame.margin_top = Inches(0.02)
    text_frame.margin_bottom = Inches(0.02)
    paragraph = text_frame.paragraphs[0]
    paragraph.text = str(text)
    paragraph.alignment = align
    paragraph.font.name = "Aptos"
    paragraph.font.size = Pt(size)
    paragraph.font.bold = bold
    paragraph.font.color.rgb = color

    return box

def add_card( slide, x, y, w, h, fill=CARD_BG, line=CARD_LINE, ):
    shape = slide.shapes.add_shape( MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h), )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.color.rgb = line
    shape.line.width = Pt(0.75)
    return shape

def add_title( slide, text, subtitle="", ):
    top_line = slide.shapes.add_shape( MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.055), )
    top_line.fill.solid()
    top_line.fill.fore_color.rgb = COL_RED
    top_line.line.color.rgb = COL_RED

    add_text( slide, text, 0.42, 0.16, 8.7, 0.36, size=20, bold=True, color=COL_TEXT, )

    if subtitle:
        add_text( slide, subtitle, 9.1, 0.18, 3.8, 0.22, size=6, color=COL_MUTED, align=PP_ALIGN.RIGHT, )

def add_kpi_card( slide, title, value, x, y=0.72, w=2.75, h=0.82, value_color=None, ):

    value = str(value)

    add_card( slide, x, y, w, h, fill=CARD_BG, line=CARD_LINE, )

    title_upper = str(title).strip().upper()

    if value_color is None:

        if title_upper in { "FAILED", "NOT MEETING", "CRITICALS", }:
            value_color = COL_RED

        elif title_upper in { "PASSED", "MEETING", "MEETING / SOLUTION AVAILABLE", "REPORTS RELEASED", }:
            value_color = COL_GREEN

        elif title_upper in { "WORK IN PROGRESS", "WIP", }:
            value_color = COL_BLUE

        elif title_upper in { "SOLUTION", "WEEK EFFORT", }:
            value_color = COL_YELLOW

        elif title_upper == "TARGET GAP":

            gap_value = safe_float( value .replace("%", "") .replace("+", "") )
            value_color = ( COL_GREEN if gap_value >= 0 else COL_RED )
        else:
            value_color = COL_BLACK

    add_text( slide, value, x + 0.18, y + 0.12, 1.05, 0.58, size=18, bold=True, color=value_color, )

    add_text(slide, title, x + 1.25, y + 0.15, w - 1.40, 0.42, size=10, bold=True, color=COL_MUTED, )

def risk_emoji(rate):
    if rate >= CORPORATE_PASS_TARGET:
        return "GREEN"
    if rate >= 70:
        return "AMBER"
    return "RED"

# SLIDE 1

# PROJECT SUMMARY
def slide_project_summary(prs, data):
    slide = prs.slides.add_slide( prs.slide_layouts[6] )

    set_bg(slide)

    projects = get_all_projects(data)

    if not projects:
        add_title( slide, "PROJECT EXECUTIVE SUMMARY", "No project-level DVP data available", )
        return

    projects.sort( key=lambda project: ( project["dvp"], project["critical"], project["cpu_hours"], ), reverse=True, )

    selected_project = projects[0]

    add_title( slide, f"PROJECT EXECUTIVE SUMMARY: {selected_project['project']}", "Domain-wise DVP split, delivery status and critical issue concentration", )
    project_dvp = safe_int( selected_project.get("dvp") )
    project_failed = safe_int( selected_project.get("critical") )
    project_passed = max( project_dvp - project_failed, 0, )
    project_pass_rate = ( round( project_passed / project_dvp * 100, 1, ) if project_dvp else 0.0 )

    target_gap = round( project_pass_rate - CORPORATE_PASS_TARGET, 1, )
    add_kpi_card( slide, "TOTAL DVP", project_dvp, 0.3, )
    add_kpi_card( slide, "PASSED", project_passed, 2.8, ) 
    add_kpi_card( slide, "FAILED", project_failed, 5.3, ) 
    add_kpi_card( slide, "PASS RATE", f"{project_pass_rate}%", 7.8, )
    add_kpi_card( slide, "TARGET GAP", f"{target_gap:+.1f}%", 10.3, )

    # =========================================================
    # DOMAIN-WISE DVP SPLIT CHART
    # =========================================================

    domain_details = sorted( selected_project.get( "domain_details", [], ), key=lambda detail: ( safe_int(detail.get("dvp")), safe_int(detail.get("failed")), ), reverse=True, )

    add_card( slide, 0.3, 2.0, 6.15, 2.35, )
    add_text( slide, "DVP SPLIT BY DOMAIN", 0.5, 2.17, 3.0, 0.25, size=12, bold=True, )

    if domain_details:
        domain_chart_data = CategoryChartData()
        domain_chart_data.categories = [ detail.get( "domain", "Unknown", ) for detail in domain_details ]
        domain_chart_data.add_series( "Passed", [ safe_int( detail.get("passed") ) for detail in domain_details ], )
        domain_chart_data.add_series( "Failed", [ safe_int( detail.get("failed") ) for detail in domain_details ], )
        domain_chart = slide.shapes.add_chart( XL_CHART_TYPE.BAR_STACKED, Inches(0.5), Inches(2.52), Inches(5.65), Inches(1.55), domain_chart_data, ).chart
        domain_chart.has_title = False
        style_chart( domain_chart, axis_font_size=6, show_legend=True, )

        try:
            domain_chart.series[0].format.fill.solid()
            domain_chart.series[0].format.fill.fore_color.rgb = COL_BLACK
            domain_chart.series[0].format.line.color.rgb = COL_BLACK

            domain_chart.series[1].format.fill.solid()
            domain_chart.series[1].format.fill.fore_color.rgb = COL_RED
            domain_chart.series[1].format.line.color.rgb = COL_RED
        except Exception:
            pass

    else:
        add_text( slide, "No domain-level DVP split available.", 0.5, 2.75, 4.0, 0.35, size=9, color=COL_MUTED, )

    # =========================================================
    # DOMAIN-WISE DVP TABLE
    # =========================================================

    add_card( slide, 6.65, 2.0, 6.35, 2.35, )
    add_text( slide, "DOMAIN-WISE PERFORMANCE DETAILS", 6.85, 2.17, 4.2, 0.25, size=12, bold=True, )
    domain_table = slide.shapes.add_table( len(domain_details) + 1, 6, Inches(6.85), Inches(2.52), Inches(5.85), Inches(1.55), ).table
    set_table_widths( domain_table, [ 1.75, 0.62, 0.68, 0.65, 0.9, 1.25, ], )
    domain_headers = [ "Domain", "DVP", "Pass", "Fail", "Pass %", "Status", ]

    for column, header in enumerate( domain_headers ):
        domain_table.cell( 0, column, ).text = header

    for row, detail in enumerate( domain_details, start=1, ):

        detail_dvp = safe_int( detail.get("dvp") ) 
        detail_passed = safe_int( detail.get("passed") ) 
        detail_failed = safe_int( detail.get("failed") ) 
        detail_rate = safe_float( detail.get("pass_rate") )

        if detail_rate >= CORPORATE_PASS_TARGET:
            status = "On target"
        elif detail_rate >= 70:
            status = "Monitor"
        else:
            status = "Below target"

        domain_table.cell( row, 0, ).text = str( detail.get( "domain", "Unknown", ) )
        domain_table.cell( row, 1, ).text = str(detail_dvp)
        domain_table.cell( row, 2, ).text = str(detail_passed)
        domain_table.cell( row, 3, ).text = str(detail_failed)
        domain_table.cell( row, 4, ).text = f"{detail_rate:.1f}%"
        domain_table.cell( row, 5, ).text = status
        set_cell_heat( domain_table.cell( row, 3, ), detail_failed, )
        set_cell_heat( domain_table.cell( row, 5, ), detail_failed, )

    fit_table( domain_table, font_size=7, header_font_size=7, row_height=0.25, )

    # =========================================================
    # PROJECT DVP STATUS BREAKDOWN
    # =========================================================

    add_card( slide, 0.3, 4.6, 4.2, 2.15, )
    add_text( slide, "PROJECT DVP STATUS", 0.5, 4.77, 3.0, 0.25, size=12, bold=True, )
    status_counts = selected_project.get( "status", {}, )

    status_rows = [
        ( "Performance Met", safe_int( status_counts.get( "Performance Met" ) ), ),
        ( "Not Meeting Performance", safe_int( status_counts.get( "Not Meeting Performance" ) ), ),
        ( "Not Meeting Internal Target", safe_int( status_counts.get( "Not Meeting Internal Target" ) ), ),
        ( "Work In Progress", safe_int( status_counts.get( "Work In Progress" ) ), ), ]
    
    status_table = slide.shapes.add_table( len(status_rows) + 1, 2, Inches(0.5), Inches(5.12), Inches(3.8), Inches(1.35), ).table

    set_table_widths( status_table, [ 2.95, 0.85, ], )

    status_table.cell( 0, 0, ).text = "DVP Status"

    status_table.cell( 0, 1, ).text = "Count"

    for row, status_item in enumerate( status_rows, start=1, ):

        status_label = status_item[0]
        status_value = status_item[1]

        status_table.cell( row, 0, ).text = status_label
        status_table.cell( row, 1, ).text = str(status_value)

        if "Not Meeting" in status_label:
            set_cell_heat( status_table.cell( row, 1, ), status_value, )

    fit_table( status_table, font_size=7, header_font_size=8, row_height=0.25, )

    # =========================================================
    # TOP FAILING SYSTEMS AND OWNING DOMAIN
    # =========================================================

    add_card( slide, 4.7, 4.6, 8.3, 2.15, )
    add_text( slide, "TOP FAILING SYSTEMS AND CRITICAL DVPS", 4.9, 4.77, 4.5, 0.25, size=12, bold=True, )

    failure_rows = []
    for failed_item in selected_project.get( "failed_items", [],):
        owning_domain = ""
        for detail in domain_details:
            if safe_int( detail.get("failed") ) > 0:
                owning_domain = str( detail.get( "domain", "", ) )
                break

        failure_rows.append({
                "system": ( get_item_system(failed_item) or "Not available" ),
                "domain": ( owning_domain or ", ".join( selected_project.get( "domains", [], ) ) ),
                "dvp": ( get_item_name(failed_item) or "Not available" ), } )

    failure_rows = failure_rows[:6]

    failure_table = slide.shapes.add_table( len(failure_rows) + 1, 3, Inches(4.9), Inches(5.12), Inches(7.8), Inches(1.35), ).table

    set_table_widths( failure_table, [ 1.8, 1.75, 4.25, ], )

    failure_headers = [ "Failing System", "Owning Domain", "Critical DVP", ]

    for column, header in enumerate( failure_headers ):
        failure_table.cell( 0, column, ).text = header

    for row, failure in enumerate( failure_rows, start=1, ):
        failure_table.cell( row, 0, ).text = failure["system"][:35]
        failure_table.cell( row, 1, ).text = failure["domain"][:35]
        failure_table.cell( row, 2, ).text = failure["dvp"][:85]

    fit_table( failure_table, font_size=6, header_font_size=7, row_height=0.22, )

# DOMAIN SLIDES

def slide_operational_trend( prs, data, weekly_data, ):

    slide = prs.slides.add_slide( prs.slide_layouts[6] ) 
    set_bg(slide) 
    add_title( slide, "OPERATIONAL TREND AND LOOP-CODE ANALYSIS", "Workload movement, runtime concentration and loop-code distribution", )

    records = get_nested_records( weekly_data )

    monthly_jobs = defaultdict(int)
    loop_jobs = defaultdict(int)

    for record in records:
        record_date = get_record_date(record)

        if record_date:
            month_key = record_date.strftime( "%Y-%m-%d" )
            monthly_jobs[month_key] += ( get_record_jobs(record) )

        loop_code = get_loop_code(record)

        if loop_code:
            loop_jobs[loop_code] += ( get_record_jobs(record) )
            
    monthly_points = sorted( monthly_jobs.items(), key=lambda item: item[0], )
    monthly_points = monthly_points[-12:]

    top_loops = sorted( loop_jobs.items(), key=lambda item: item[1], reverse=True, )[:10] 
    add_card( slide, 0.3, 0.85, 6.25, 3.0, ) 
    add_text( slide, "TOP LOOP CODES", 0.5, 1.02, 3.0, 0.23, size=11, bold=True, )

    if top_loops:
        loop_chart_data = CategoryChartData()
        loop_chart_data.categories = [ item[0] for item in top_loops ]
        loop_chart_data.add_series( "Jobs", [ item[1] for item in top_loops ], )
        loop_chart = slide.shapes.add_chart( XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.5), Inches(1.35), Inches(5.75), Inches(2.1), loop_chart_data, ).chart
        loop_chart.has_title = False
        style_chart( loop_chart, axis_font_size=5, show_legend=False, ) 
        set_axis_rotation( loop_chart, degrees=90, )

    else:
        add_text( slide, "Loop-code data is not available.", 0.5, 1.5, 4.0, 0.3, size=9, )

    add_card( slide, 6.75, 0.85, 6.25, 3.0, ) 
    add_text( slide, "MONTHLY TREND", 6.95, 1.02, 3.0, 0.23, size=11, bold=True, )

    if monthly_points:
        monthly_chart_data = CategoryChartData()
        monthly_chart_data.categories = [ item[0] for item in monthly_points ]
        monthly_chart_data.add_series( "Jobs", [ item[1] for item in monthly_points ], )
        monthly_chart = slide.shapes.add_chart( XL_CHART_TYPE.LINE_MARKERS, Inches(6.95), Inches(1.35), Inches(5.75), Inches(2.1), monthly_chart_data, ).chart       
        monthly_chart.has_title = False
        style_chart( monthly_chart, axis_font_size=5, show_legend=False, ) 
        set_axis_rotation( monthly_chart, degrees=90, )
    else:
        add_text( slide, "Time-series data is not available.", 6.95, 1.5, 4.0, 0.3, size=9, )

    runtime_rows = []

    for domain in data.get( "domains", [], ):
        domain_name = domain.get( "domain", "Unknown", )

        for runtime_job in domain.get( "top_runtime_jobs", [], ):
            runtime_rows.append( { "department": domain_name, "project": get_runtime_project( runtime_job ), 
                                  "token": get_runtime_user( runtime_job ), "job": get_runtime_job_name( runtime_job ), 
                                  "cpu": get_runtime_cpu_hours( runtime_job ), "runtime": get_runtime_hours( runtime_job ), } )

    runtime_rows.sort( key=lambda item: ( item["runtime"], item["cpu"], ), reverse=True, )
    runtime_rows = runtime_rows[:8]
    add_card( slide, 0.3, 4.05, 12.7, 2.7, )
    add_text( slide, "TOP RUNTIME JOBS", 0.5, 4.22, 3.0, 0.23, size=11, bold=True, )
    runtime_table = slide.shapes.add_table( len(runtime_rows) + 1, 6, Inches(0.5), Inches(4.55), Inches(12.1), Inches(1.85), ).table
    set_table_widths( runtime_table, [ 1.65, 1.15, 1.05, 4.6, 1.75, 1.9, ], )
    headers = [ "Department", "Project", "Token ID", "Job name", "CPU hours", "Runtime hours", ]

    for column, header in enumerate(headers):
        runtime_table.cell( 0, column, ).text = header

    for row, item in enumerate( runtime_rows, start=1, ):
        runtime_table.cell( row, 0, ).text = item["department"]
        runtime_table.cell( row, 1, ).text = item["project"]
        runtime_table.cell( row, 2, ).text = item["token"]
        runtime_table.cell( row, 3, ).text = item["job"][:70]
        runtime_table.cell( row, 4, ).text = f"{item['cpu']:.1f}"
        runtime_table.cell( row, 5, ).text = f"{item['runtime']:.1f}"
    fit_table( runtime_table, font_size=8, header_font_size=8, row_height=0.19, )


# CRITICAL ISSUES
def slide_criticals(prs, data):

    slide = prs.slides.add_slide( prs.slide_layouts[6] )
    set_bg(slide)
    add_title( slide, "CONSOLIDATED CRITICAL-ISSUE HEATMAP","Portfolio risks ranked by project and department", )
    projects = get_all_projects(data)
    projects.sort( key=lambda project: ( project["critical"], project["dvp"], ), reverse=True, )
    projects = projects[:11]
    add_card( slide, 0.3, 0.85, 12.7, 5.95, )
    critical_table = slide.shapes.add_table( len(projects) + 1, 6, Inches(0.5), Inches(1.15), Inches(12.1), Inches(5.2), ).table
    set_table_widths( critical_table, [ 1.1, 1.8, 0.75, 2.2, 4.35, 1.9, ], )

    headers = [ "Project", "Department", "Critical", "Owning system", "Top critical DVP", "Status", ]
    for column, header in enumerate(headers):
        critical_table.cell( 0, column, ).text = header

    for row, project in enumerate( projects, start=1, ):
        system = ""
        critical_dvp = ""

        if project["failed_items"]:
            system = get_item_system( project["failed_items"][0] )
            critical_dvp = get_item_name( project["failed_items"][0] )

        if project["critical"] >= 5:
            status = "High risk"
        elif project["critical"] > 0:
            status = "Monitor"
        else:
            status = "Healthy"

        critical_table.cell( row, 0, ).text = project["project"]
        critical_table.cell( row, 1, ).text = ", ".join( project["domains"][:2] )
        critical_table.cell( row, 2, ).text = str(project["critical"])        
        critical_table.cell( row, 3, ).text = ( system[:45] or "Not available" )
        critical_table.cell( row, 4, ).text = ( critical_dvp[:90] or "Not available" )
        critical_table.cell( row, 5, ).text = status
        set_cell_heat( critical_table.cell( row, 2, ), project["critical"], )
        set_cell_heat( critical_table.cell( row, 5, ), project["critical"], )
    fit_table( critical_table, font_size=8, header_font_size=9, row_height=0.37, )

# ACTIONS
def slide_actions(prs, spec):

    slide = prs.slides.add_slide( prs.slide_layouts[6] )

    set_bg(slide)

    add_title( slide, "EXECUTIVE ACTIONS AND DECISIONS", "Priority interventions, ownership and closure status",)

    action_records = []

    for action in ( spec.get("final_actions", []) or [] ):
        action_records.append( { "action": action, "source": "Executive action", } )

    for recommendation in ( spec.get( "overall_recommendations", [], ) or [] ):
        if recommendation not in [
            item["action"]
            for item in action_records ]:
            action_records.append( { "action": recommendation, "source": "Recommendation", } )

    action_records = action_records[:8]

    domain_names = [ item.get("domain", "") for item in spec.get( "domains", [], ) ]

    add_card( slide, 0.3, 0.85, 12.7, 5.9, )
    action_table = slide.shapes.add_table( len(action_records) + 1, 5, Inches(0.5), Inches(1.2), Inches(12.1), Inches(4.9), ).table
    set_table_widths( action_table, [ 0.85, 2.3, 6.55, 1.4, 1.0, ], )

    headers = [ "Priority", "Owner / department", "Action", "Source", "Status", ]

    for column, header in enumerate(headers):
        action_table.cell( 0, column, ).text = header

    for row, record in enumerate( action_records, start=1, ):
        action_text = record["action"]
        action_lower = action_text.lower()

        owner = "Methods / Simulation Operations"

        for domain_name in domain_names:
            search_name = ( domain_name.lower() .replace("ad-", "") .replace("fd-", "") .replace("_", " ") )

            if ( search_name and search_name in action_lower ):
                owner = domain_name
                break

        priority = "P2"

        if any( word in action_lower for word in ( "critical", "failing", "redesign", "review", "immediate", ) ):
            priority = "P1"

        action_table.cell( row, 0, ).text = priority
        action_table.cell( row, 1, ).text = owner
        action_table.cell( row, 2, ).text = action_text
        action_table.cell( row, 3, ).text = record["source"]
        action_table.cell( row, 4, ).text = "Open"

        set_cell_heat( action_table.cell( row, 0, ), 5 if priority == "P1" else 1, )

    fit_table( action_table, font_size=9, header_font_size=9, row_height=0.48, )
# =============================================================================
# FINAL APPROVED DOMAIN SLIDES
# =============================================================================
FINAL_DOMAIN_ORDER = ["AD-DURABILITY", "AD-CFD", "CRASH_OCCUPANTSAFETY"]
DOMAIN_VERTICAL_MAP = { "AD-DURABILITY": {"CAE AD DURABILITY"}, "CRASH_OCCUPANTSAFETY": {"CAE CRASH"}, "CFD": {"CFD", "CAE CFD", "AD CFD", "FD CFD"}, }

def _final_domain_label(value):
    return str(_final_domain_key(value) or "UNKNOWN").replace("_", "-")
def _weekly_table_rows(weekly_data, table_name):
    return ( weekly_data.get("tables", {}) .get(table_name, {}) .get("rows", []) or [] )

def _matches_domain(record_domain, domain_name):
    left = _final_domain_key(record_domain)
    right = _final_domain_key(domain_name)
    return left == right or left.replace("_", "-") == right.replace("_", "-")

def _find_project(domain, project_code):
    code = str(project_code or "").strip().upper()
    return next( ( project for project in domain.get("projects", []) if str(project.get("project_code", "")).strip().upper() == code ), None, )

def _critical_rows(project_data):
    rows = []
    weekly_failed = project_data.get("weekly_failed_dvps") or []
    source_items = weekly_failed if weekly_failed else get_failed_items(project_data)
    for item in source_items[:5]:
        status = normalize_status_name( item.get("dvpStatus") or item.get("status") or "Not Meeting Performance" )
        rows.append({"name": get_item_name(item) or "Not available",
                     "status": status or "Not Meeting Performance",
                     "remarks": str( item.get("analystRemarks") or item.get("remarks") or item.get("remark") or "Not available" ).replace("\n", " "),
                     "phase": str( item.get("applicablePhase") or item.get("phase") or "Not available" ), } )
    return rows


def _build_context_actions(overall, weekly_release, loop_items, period, project_code, domain_name):
    jobs = sum(value for _, value in loop_items)
    releases = safe_int(weekly_release.get("released"))
    nm = safe_int(overall.get("not_meeting"))
    current = _normalize_loop_label(overall.get("phase"))
    current_jobs = sum(value for loop, value in loop_items if _normalize_loop_label(loop) == current)
    other_jobs = max(jobs - current_jobs, 0)
    actions = []
    if nm:
        actions.append(f"Close {nm} retained Not Meeting DVP{'s' if nm != 1 else ''} in {current}; confirm owners and target dates.")
    elif safe_int(overall.get("work_in_progress")):
        wip = safe_int(overall.get("work_in_progress"))
        actions.append(f"Complete assessment of {wip} WIP DVP{'s' if wip != 1 else ''} in {current} before the next review.")
    else:
        actions.append(f"Maintain the current DVP position in {current} and monitor new releases.")
    if jobs and releases == 0:
        actions.append(f"{jobs} simulations ran during {period['display']}, but no DVP was formally released; review pending publication.")
    elif safe_int(weekly_release.get("not_meeting")):
        count = safe_int(weekly_release.get("not_meeting"))
        actions.append(f"Review {count} Not Meeting DVP release{'s' if count != 1 else ''} from {period['display']}.")
    elif jobs and current_jobs == 0 and other_jobs:
        actions.append(f"All {jobs} weekly jobs ran outside {current}; confirm current-loop activity planning.")
    elif jobs and other_jobs:
        actions.append(f"Prioritize {current_jobs} jobs in {current} and review the need for {other_jobs} earlier-loop jobs.")
    elif jobs:
        actions.append(f"All {jobs} weekly jobs align with {current}; complete assessment and formal release.")
    else:
        actions.append(f"No simulation or DVP release activity was recorded during {period['display']}; confirm the next milestone.")
    return actions[:2]


def _add_final_actions(slide, project_code, domain_name, overall,
                       weekly_release, weekly_data, selected_variant=None):
    period = _weekly_period(weekly_data)
    loop_items = _weekly_loop_jobs(weekly_data, domain_name, project_code, selected_variant)
    actions = _build_context_actions(overall, weekly_release, loop_items, period,
                                     project_code, domain_name)
    add_card(slide, 0.40, 5.77, 12.50, 1.31, fill=COL_BLACK, line=COL_BLACK)
    add_text(slide, "PROJECT ACTIONS", 0.70, 6.35, 1.70, 0.20, size=8, bold=True, color=WHITE)
    for idx, action in enumerate(actions):
        action_x = 2.78 if idx == 0 else 8.25
        box_color = COL_RED if idx == 0 else COL_YELLOW
        number = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE,
            Inches(action_x), Inches(6.29), Inches(0.31), Inches(0.31))
        number.fill.solid(); number.fill.fore_color.rgb = box_color; number.line.color.rgb = box_color
        add_text(slide, str(idx + 1), action_x, 6.34, 0.31, 0.14, size=8, bold=True,
                 color=WHITE if idx == 0 else COL_BLACK, align=PP_ALIGN.CENTER)
        add_text(slide, action, action_x + 0.42, 6.25,
                 4.70 if idx == 0 else 4.05, 0.42, size=7, bold=True, color=WHITE)

def slide_domain_status_final(prs, domain, weekly_data, selected_project_code, selected_variant=None):
    project_data = _find_project(domain, selected_project_code)
    if project_data is None:
        return None

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    label = _final_domain_label(domain.get("domain"))
    add_title(slide, f"{selected_project_code} | {label} DVP STATUS | VARIANT {selected_variant} ONLY" if selected_variant else f"{selected_project_code} | {label} DOMAIN STATUS")

    overall = _overall_current_phase(selected_project_code, domain.get("domain"), weekly_data, selected_variant)
    project_data["overall_status"] = overall
    weekly_release = variant_weekly_release(weekly_data, selected_project_code, domain.get("domain"), selected_variant) if selected_variant else (project_data.get("weekly_release") or {})
    if selected_variant:
        project_data = copy.deepcopy(project_data)
        project_data["weekly_release"] = weekly_release
        project_data["weekly_failed_dvps"] = [r for r in weekly_release.get("rows",[]) if classify_dvp_status(r.get("dvpStatus")) == "not_meeting"]
    overall_dvp = safe_int(overall.get("dvp_count"))
    overall_passed = safe_int(overall.get("meeting")) + safe_int(overall.get("solution_available"))
    overall_failed = safe_int(overall.get("not_meeting"))
    overall_wip = safe_int(overall.get("work_in_progress"))
    overall_rate = overall.get("pass_rate")
    overall_rate = safe_float(overall_rate) if overall_rate is not None else ( round(overall_passed / overall_dvp * 100.0, 1) if overall_dvp else 0.0 )
    week_dvp = safe_int(weekly_release.get("released"))
    passed = safe_int(weekly_release.get("meeting")) + safe_int(weekly_release.get("solution_available"))
    failed = safe_int(weekly_release.get("not_meeting"))
    kpi_x = [0.40, 3.57, 6.74, 9.91]
    jobs = safe_int(project_data.get("job_count") or project_data.get("jobs"))
    cpu_hours = safe_float(project_data.get("cpu_hours"))
    status_text, accent_color = get_delivery_status(overall_dvp, overall_failed, jobs)
    pass_rate_display = get_pass_rate_display(overall_dvp, overall_rate)
    pass_rate_color = (
        COL_MUTED
        if overall_dvp == 0
        else (COL_GREEN if overall_rate >= CORPORATE_PASS_TARGET else COL_RED)
    )
    kpi_values = [
        (f"Overall DVPs | Latest Revision", overall_dvp, COL_BLACK),
        ("Overall status: Meeting", overall_passed, COL_GREEN),
        ("Overall status: Not meeting", overall_failed, COL_RED),
        ("Overall pass rate", pass_rate_display, pass_rate_color),
    ]
    for x, (title, value, color) in zip(kpi_x, kpi_values):
        add_kpi_card(slide, title, value, x, y=0.70, w=3.02, h=0.82, value_color=color)

    add_text(
        slide,
        f"Overall uses latest-started loop: {overall.get('phase', '-')} | Loop start: {overall.get('phase_start_display', '-')}",
        7.10, 1.53, 5.75, 0.16,
        size=5, color=COL_MUTED, align=PP_ALIGN.RIGHT,
    )
    # Left status card
    add_card(slide, 0.40, 1.76, 4.03, 3.76)
    accent = slide.shapes.add_shape( MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0.40), Inches(1.76), Inches(4.03), Inches(0.10), )
    accent.fill.solid(); accent.fill.fore_color.rgb = accent_color; accent.line.color.rgb = accent_color
    add_text(slide, label, 0.60, 2.04, 2.50, 0.30, size=15, bold=True)
    add_text( slide, status_text, 3.18, 2.05, 0.92, 0.18, size=8, bold=True, color=accent_color, align=PP_ALIGN.RIGHT, )
    add_overall_and_weekly_bars( slide=slide, project_data=project_data, x=0.58, y=2.39, width=3.42, compact=False, weekly_data=weekly_data, )
    add_weekly_simulation_bar( slide=slide, project_data=project_data, weekly_data=weekly_data, domain_name=domain.get("domain"), project_code=selected_project_code, current_loop=overall.get("phase", "-"), x=0.58, y=4.35, width=3.42, compact=False )

    # Right-side tables: Overall Not Meeting first, last-week criticals second.
    add_card(slide, 4.78, 1.76, 8.12, 3.76)
    red_line = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Inches(4.78), Inches(1.76), Inches(8.12), Inches(0.10))
    red_line.fill.solid(); red_line.fill.fore_color.rgb = COL_RED
    red_line.line.color.rgb = COL_RED
    period = _weekly_period(weekly_data)

    # Table 1: Overall Not Meeting DVPs selected by final revision.
    add_text(slide, "OVERALL NOT MEETING DVPS | FINAL REVISION",
             4.96, 2.02, 5.20, 0.18, size=8, bold=True)
    add_text(slide, "Highest /R### retained | Reported loop shown for audit",
             9.15, 2.04, 3.35, 0.15, size=5, color=COL_MUTED, align=PP_ALIGN.RIGHT)
    nm_rows = overall.get("not_meeting_rows", [])[:4]
    nm_table = slide.shapes.add_table(max(len(nm_rows), 1) + 1, 6,
        Inches(5.02), Inches(2.28), Inches(7.65), Inches(1.18)).table
    set_table_widths(nm_table, [0.35, 2.55, 0.70, 1.05, 1.45, 1.55])
    for col, header in enumerate(["Sr.No", "DVP Name", "Final Rev", "Reported Loop",
                                  "Release Date & Time", "Status"]):
        nm_table.cell(0, col).text = header
    if nm_rows:
        for row_num, item in enumerate(nm_rows, 1):
            released = get_record_date(item)
            values = [row_num, _dvp_name(item)[:90],
                      item.get("selected_revision", "No revision"),
                      item.get("final_revision_loop", "Unspecified")[:25],
                      released.strftime("%d-%b-%Y %H:%M") if released else "-",
                      normalize_status_name(item.get("dvpStatus"))]
            for col, value in enumerate(values):
                nm_table.cell(row_num, col).text = str(value)
    else:
        for col, value in enumerate(["1", "No Overall Not Meeting DVPs", "-", "-", "-", "-"]):
            nm_table.cell(1, col).text = value
    fit_table(nm_table, font_size=4.5, header_font_size=5, row_height=0.18)

    # Table 2: Critical DVPs released in the selected reporting week.
    add_text(slide, "LAST WEEK CRITICAL DVPS AND OWNING SYSTEM", 4.96, 3.68,
             4.60, 0.18, size=8, bold=True)
    add_text(slide, period["display"], 9.15, 3.70, 3.35, 0.15,
             size=5, color=COL_MUTED, align=PP_ALIGN.RIGHT)
    criticals = _critical_rows(project_data)
    if not criticals:
        criticals = [{"name": f"No critical DVPs released from {period['display']}",
                      "status": "No release" if week_dvp == 0 else "Performance Met",
                      "remarks": "Simulation activity may still be in progress; no critical released result is available.",
                      "phase": "-"}]
    criticals = criticals[:3]
    table = slide.shapes.add_table(len(criticals) + 1, 5,
        Inches(5.02), Inches(3.94), Inches(7.65), Inches(1.25)).table
    set_table_widths(table, [0.35, 2.40, 0.95, 2.90, 1.05])
    for col, header in enumerate(["Sr.No", "DVP Name", "Status", "Remarks", "Applicable Phase"]):
        table.cell(0, col).text = header
    for row, item in enumerate(criticals, 1):
        values = [row, item["name"][:100], item["status"], item["remarks"][:150], item["phase"][:30]]
        for col, value in enumerate(values):
            table.cell(row, col).text = str(value)
    fit_table(table, font_size=5.0, header_font_size=5, row_height=0.25)
    _add_final_actions(slide, selected_project_code, domain.get("domain"),
                       overall, weekly_release, weekly_data, selected_variant)
    return slide

def _final_sim_rows(weekly_data, domain_name, project_code, selected_variant=None):
    rows=_weekly_table_rows(weekly_data,"JobSimManagerStat"); result=[]; catalog=variant_catalog(weekly_data,project_code)
    for row in rows:
        if not _matches_domain(row.get("domain") or row.get("Domain"),domain_name): continue
        if normalize_project_code(get_row_project(row)) != normalize_project_code(project_code): continue
        if not row_matches_variant(row,project_code,selected_variant,catalog): continue
        result.append(row)
    return result
def normalize_project_code(value):
    value = str(value or "").strip().upper()
    return value[2:] if value.startswith("RD") else value


def _cae_rows(weekly_data):
    """Return CAE worksheet rows embedded in weekly_data.json."""
    rows = weekly_data.get("cae_timesheet_rows")
    if rows:
        return rows
    return weekly_data.get("timesheet", {}).get("CAE", {}).get("rows", []) or []


def get_latest_cae_week(cae_rows):
    weeks = {
        str(row.get("Year-week") or "").strip()
        for row in cae_rows
        if str(row.get("Year-week") or "").strip()
    }
    if not weeks:
        return ""

    def week_key(value):
        try:
            year, week = value.split("-", 1)
            return int(year), int(week)
        except Exception:
            return 0, 0

    return max(weeks, key=week_key)


def get_domain_excel_rows(weekly_data, domain_name, selected_project_code):
    """Filter CAE worksheet rows by domain, selected project, and latest week."""
    cae_rows = _cae_rows(weekly_data)
    allowed_verticals = DOMAIN_VERTICAL_MAP.get(_final_domain_key(domain_name), set())
    selected_project = normalize_project_code(selected_project_code)
    latest_week = get_latest_cae_week(cae_rows)

    filtered = []
    for row in cae_rows:
        vertical = str(row.get("Vertical") or "").strip().upper()
        if allowed_verticals and vertical not in allowed_verticals:
            continue

        row_project = normalize_project_code(
            row.get("Project") or row.get("Project_code")
        )
        if selected_project and row_project != selected_project:
            continue

        row_week = str(row.get("Year-week") or "").strip()
        if latest_week and row_week != latest_week:
            continue

        filtered.append(row)

    return filtered, latest_week


def prepare_excel_resource_data(weekly_data, domain_name, selected_project_code):
    """Build all resource-slide metrics exclusively from CAE worksheet rows."""
    rows, latest_week = get_domain_excel_rows( weekly_data, domain_name, selected_project_code, )

    engineers = {}
    activity_hours = defaultdict(float)

    for row in rows:
        name = str(row.get("Name") or "Unknown").strip()
        token = str(row.get("Token_id") or row.get("Token ID") or "-").strip()
        project = str(row.get("Project") or row.get("Project_code") or "-").strip()
        milestone = str(row.get("Milestone") or "-").strip()
        activity = str(row.get("Activity") or "-").strip()
        booked_hours = safe_float( row.get("Activity_hours") or row.get("Activity Hours") or row.get("Hours") or 0 )
        availability = safe_float( row.get("Weekly_available_hrs") or row.get("Weekly Available Hours") or 0 )

        key = (name, token)
        record = engineers.setdefault(
            key,
            {
                "name": name,
                "token": token,
                "hours": 0.0,
                "project": project,
                "availability": availability,
                "milestones": defaultdict(float),
                "activities": defaultdict(float),
            },
        )
        record["hours"] += booked_hours
        record["milestones"][milestone] += booked_hours
        record["activities"][activity] += booked_hours
        activity_hours[activity] += booked_hours

    engineer_list = []
    for record in engineers.values():
        milestones = sorted( record["milestones"].items(), key=lambda item: item[1], reverse=True )
        activities = sorted( record["activities"].items(), key=lambda item: item[1], reverse=True )
        engineer_list.append(
            {
                "name": record["name"],
                "token": record["token"],
                "hours": record["hours"],
                "project": record["project"],
                "milestone": milestones[0][0] if milestones else "-",
                "availability": record["availability"],
                "activity": ", ".join(item[0] for item in activities[:2]) or "-",
            }
        )

    engineer_list.sort(key=lambda item: item["hours"], reverse=True)
    activities = sorted(activity_hours.items(), key=lambda item: item[1], reverse=True)

    return {
        "engineers": engineer_list,
        "activities": activities,
        "latest_week": latest_week,
        "total_hours": sum(item["hours"] for item in engineer_list),
        "project": normalize_project_code(selected_project_code),
    }


def _add_axis_titles(slide, panel_x, panel_y, panel_w, panel_h, x_title, y_title):
    """Place axis titles at one consistent relative position in all six panels."""
    add_text( slide, x_title, panel_x + 0.72, panel_y + panel_h - 0.27, panel_w - 1.02, 0.12, size=5, color=COL_MUTED, align=PP_ALIGN.CENTER, )

    # Build the title in a wide horizontal box, then rotate the complete box.
    # A narrow pre-rotated box causes PowerPoint to stack letters vertically.
    y_axis_box = add_text( slide, y_title, panel_x - 0.12, panel_y + (panel_h / 2.0) - 0.08, 0.62, 0.16, size=5, color=COL_MUTED, align=PP_ALIGN.CENTER, )
    y_axis_box.rotation = 270

def _add_small_panel(slide, x, y, w, h, title, tag, tag_color):
    add_card(slide, x, y, w, h)
    add_text(slide, title, x + 0.16, y + 0.11, w - 0.85, 0.20,
             size=8, bold=True)
    tag_shape = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Inches(x + w - 0.60), Inches(y + 0.09), Inches(0.44), Inches(0.20),
    )
    tag_shape.fill.solid()
    tag_shape.fill.fore_color.rgb = tag_color
    tag_shape.line.color.rgb = tag_color
    add_text(slide, tag, x + w - 0.58, y + 0.125, 0.40, 0.08,
             size=5, bold=True, color=WHITE, align=PP_ALIGN.CENTER)


def _add_compact_horizontal_bars(slide, items, x, y, w, h, color,
                                 x_title, y_title, max_items=8):
    visible = list(items[:max_items])
    if not visible:
        add_text(slide, "No matching data", x + 0.23, y + 0.60,
                 w - 0.46, 0.20, size=7, color=COL_MUTED)
        _add_axis_titles(slide, x, y, w, h, x_title, y_title)
        return

    maximum = max((safe_float(value) for _, value in visible), default=1.0) or 1.0
    row_h = h / len(visible)
    for index, (label, value) in enumerate(visible):
        yy = y + index * row_h
        numeric = safe_float(value)
        add_text(slide, str(label), x, yy, w * 0.35, row_h * 0.64,
                 size=6, color=COL_TEXT)
        background = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE,
            Inches(x + w * 0.37), Inches(yy + 0.01),
            Inches(w * 0.49), Inches(max(0.045, row_h * 0.29)),
        )
        background.fill.solid()
        background.fill.fore_color.rgb = RGBColor(231, 235, 240)
        background.line.color.rgb = RGBColor(231, 235, 240)
        if numeric > 0:
            bar = slide.shapes.add_shape( MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(x + w * 0.37), 
                                         Inches(yy + 0.01), 
                                         Inches(w * 0.49 * numeric / maximum), 
                                         Inches(max(0.045, row_h * 0.29)), )
            bar.fill.solid()
            bar.fill.fore_color.rgb = color
            bar.line.color.rgb = color
        display_value = f"{numeric:.1f}" if numeric % 1 else f"{numeric:.0f}"
        add_text(slide, display_value, x + w * 0.88, yy, w * 0.11,
                 row_h * 0.64, size=6, bold=True, align=PP_ALIGN.RIGHT)
    panel_x = x - 0.22
    panel_y = y - 0.55
    panel_w = w + 0.43
    panel_h = h + 0.82
    _add_axis_titles( slide, panel_x, panel_y, panel_w, panel_h, x_title, y_title, )

def _domain_db_rows(weekly_data, domain_name, project_code, quarterly=False, selected_variant=None):
    section="quarterly_tables" if quarterly else "tables"; rows=weekly_data.get(section,{}).get("JobSimManagerStat",{}).get("rows",[]) or []
    catalog=variant_catalog(weekly_data,project_code); output=[]
    for row in rows:
        if not _matches_domain(row.get("domain") or row.get("Domain"),domain_name): continue
        if normalize_project_code(get_row_project(row)) != normalize_project_code(project_code): continue
        if not row_matches_variant(row,project_code,selected_variant,catalog): continue
        output.append(row)
    return output
def _db_chart_data(weekly_data, domain_name, project_code, selected_variant=None):
    rows = _domain_db_rows(weekly_data, domain_name, project_code, selected_variant=selected_variant)
    users = defaultdict(int)
    dvps = defaultdict(int)
    loops = defaultdict(int)
    for row in rows:
        user = str(row.get("SMUser") or row.get("ClusterUser")
                   or row.get("user_id") or "Unknown").strip()
        dvp = str(row.get("DVPName") or row.get("dvpName")
                  or row.get("dvpReference") or row.get("DVPReference")
                  or "Unmapped DVP").strip()
        loop = str(row.get("loopCode") or row.get("LoopCode") or "Blank").strip()
        jobs = safe_int(row.get("job_count") or row.get("JobCount") or 1, 1)
        users[user] += jobs
        dvps[dvp] += jobs
        loops[loop] += jobs
    return {
        "users": sorted(users.items(), key=lambda item: item[1], reverse=True)[:5],
        "dvps": sorted(dvps.items(), key=lambda item: item[1], reverse=True)[:5],
        "loops": sorted(loops.items(), key=lambda item: item[1], reverse=True)[:6],
        "total_jobs": sum(users.values()),
    }


def _quarter_start_end(reference_date=None):
    reference_date = reference_date or datetime.now()
    quarter = (reference_date.month - 1) // 3
    start_month = quarter * 3 + 1
    start = datetime(reference_date.year, start_month, 1)
    if start_month == 10:
        end = datetime(reference_date.year + 1, 1, 1)
    else:
        end = datetime(reference_date.year, start_month + 3, 1)
    return start, end


def _quarterly_weekly_submissions(weekly_data, domain_name, project_code, selected_variant=None):
    rows = _domain_db_rows(weekly_data, domain_name, project_code, quarterly=True, selected_variant=selected_variant)
    counts = defaultdict(int)
    for row in rows:
        date_value = get_record_date(row)
        if not date_value:
            continue
        iso_year, iso_week, _ = date_value.isocalendar()
        key = f"{iso_year}-W{iso_week:02d}"
        counts[key] += safe_int(row.get("job_count") or row.get("JobCount") or 1, 1)
    return sorted(counts.items(), key=lambda item: item[0])


def _add_stacked_single_project(slide, items, x, y, w, h, x_title, y_title, total_text):
    """Draw one project stacked bar with complete legends and segment values."""
    colors = [ COL_RED, RGBColor(125, 187, 242), RGBColor(8, 117, 209), COL_GREEN, COL_YELLOW, ]
    visible_items = list(items[:5])
    total = sum(safe_float(value) for _, value in visible_items) or 1.0

    axis_x = x + 0.35
    axis_y = y + h - 0.42
    axis_line = slide.shapes.add_connector( MSO_CONNECTOR.STRAIGHT, Inches(axis_x), Inches(axis_y), Inches(axis_x + w - 0.57), Inches(axis_y), )
    axis_line.line.color.rgb = RGBColor(154, 164, 178)
    axis_line.line.width = Pt(0.7)

    current_x = x + 0.48
    bar_width = w - 0.83
    bar_y = y + 0.62

    for index, (label, value) in enumerate(visible_items):
        numeric = safe_float(value)
        width = bar_width * numeric / total
        color = colors[index % len(colors)]

        segment = slide.shapes.add_shape( MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(current_x), Inches(bar_y), Inches(max(width, 0.01)), Inches(0.31), )
        segment.fill.solid()
        segment.fill.fore_color.rgb = color
        segment.line.color.rgb = color

        # Show values inside segments that are wide enough.
        # Narrow segments still show their value in the legend below.
        if width >= 0.28:
            value_color = COL_BLACK if index in {1, 4} else WHITE
            display_value = f"{numeric:.1f}" if numeric % 1 else f"{numeric:.0f}"
            add_text( slide, display_value, current_x, bar_y + 0.075, max(width, 0.01), 0.13, size=5, bold=True, color=value_color, align=PP_ALIGN.CENTER, )

        current_x += width

        # Show all legends: three on the first row and up to two on the second.
        legend_column = index % 3
        legend_row = index // 3
        legend_x = x + 0.45 + legend_column * 1.05
        legend_y = y + 1.10 + legend_row * 0.22

        dot = slide.shapes.add_shape( MSO_AUTO_SHAPE_TYPE.OVAL, Inches(legend_x), Inches(legend_y + 0.02), Inches(0.07), Inches(0.07), )
        dot.fill.solid()
        dot.fill.fore_color.rgb = color
        dot.line.color.rgb = color

        display_value = f"{numeric:.1f}" if numeric % 1 else f"{numeric:.0f}"
        legend_text = f"{str(label)[:11]} ({display_value})"
        add_text( slide, legend_text, legend_x + 0.10, legend_y, 0.92, 0.13, size=4, color=COL_MUTED, )

    add_text( slide, total_text, x + 0.40, y + 1.67, w - 0.70, 0.16, size=6, bold=True, align=PP_ALIGN.CENTER, )
    _add_axis_titles(slide, x, y, w, h, x_title, y_title)

def _add_quarterly_chart(slide, items, x, y, w, h):
    if not items:
        add_text(slide, "No quarterly DB data available", x + 0.35, y + 0.75,
                 w - 0.70, 0.20, size=7, color=COL_MUTED, align=PP_ALIGN.CENTER)
        _add_axis_titles(slide, x, y, w, h, "Week Number", "Jobs Submitted")
        return
    visible = items[-14:]
    maximum = max(value for _, value in visible) or 1
    qx, qy, qw, qh = x + 0.48, y + 0.48, w - 0.75, h - 0.98
    for grid_value in (0, maximum // 3, (maximum * 2) // 3, maximum):
        py = qy + qh - (grid_value / maximum) * qh
        line = slide.shapes.add_connector( MSO_CONNECTOR.STRAIGHT, Inches(qx), Inches(py), Inches(qx + qw), Inches(py), )
        line.line.color.rgb = RGBColor(228, 232, 237)
        add_text(slide, grid_value, qx - 0.30, py - 0.04, 0.24, 0.10,
                 size=5, color=COL_MUTED, align=PP_ALIGN.RIGHT)
    previous = None
    for index, (label, value) in enumerate(visible):
        px = qx + index * qw / max(len(visible) - 1, 1)
        py = qy + qh - (value / maximum) * qh
        if previous:
            line = slide.shapes.add_connector( MSO_CONNECTOR.STRAIGHT, Inches(previous[0]), Inches(previous[1]), Inches(px), Inches(py), )
            line.line.color.rgb = RGBColor(16, 181, 232)
            line.line.width = Pt(1.6)
        marker = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL,
                                        Inches(px - 0.035), Inches(py - 0.035),
                                        Inches(0.07), Inches(0.07))
        marker.fill.solid(); marker.fill.fore_color.rgb = RGBColor(16, 181, 232)
        marker.line.color.rgb = RGBColor(16, 181, 232)
        add_text(slide, value, px - 0.16, py - 0.18, 0.32, 0.13,
                 size=5, bold=True, align=PP_ALIGN.CENTER)
        if index % 2 == 0 or len(visible) <= 8:
            add_text(slide, label, px - 0.31, qy + qh + 0.07, 0.62, 0.11,
                     size=4, color=COL_MUTED, align=PP_ALIGN.CENTER)
        previous = (px, py)
    _add_axis_titles(slide, x, y, w, h, "Week Number", "Jobs Submitted")


def slide_domain_resource_final(prs, domain, weekly_data, selected_project_code, selected_variant=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    domain_name = domain.get("domain", "")
    label = _final_domain_label(domain_name)
    add_title(slide, f"{selected_project_code} | {label} RESOURCE STATUS | VARIANT {selected_variant} ONLY" if selected_variant else f"{selected_project_code} | {label} DOMAIN RESOURCE STATUS",
              "DB workload + Excel CAE resource view")

    excel_data = prepare_excel_resource_data(weekly_data, domain_name, selected_project_code)
    db_data = _db_chart_data(weekly_data, domain_name, selected_project_code, selected_variant)
    quarterly = _quarterly_weekly_submissions(weekly_data, domain_name, selected_project_code, selected_variant)

    xs = [0.38, 4.70, 9.02]
    panel_w, panel_h = 3.92, 2.75
    top_y, bottom_y = 0.73, 3.72

    _add_small_panel(slide, xs[0], top_y, panel_w, panel_h,
                     "Booked Hours by Engineer", "EXCEL", COL_YELLOW)
    _add_compact_horizontal_bars(
        slide, [(item["name"], item["hours"]) for item in excel_data["engineers"]],
        xs[0] + 0.22, top_y + 0.55, panel_w - 0.43, 1.67,
        COL_YELLOW, "Booked Hours", "Engineer", max_items=7,
    )

    _add_small_panel(slide, xs[1], top_y, panel_w, panel_h,
                     "Hours by Activity", "EXCEL", COL_YELLOW)
    _add_compact_horizontal_bars(
        slide, excel_data["activities"], xs[1] + 0.22, top_y + 0.62,
        panel_w - 0.43, 1.50, RGBColor(8, 117, 209),
        "Activity Hours", "Activity", max_items=5,
    )

    _add_small_panel(slide, xs[2], top_y, panel_w, panel_h,
                     "Jobs by Loop Code", "DB", RGBColor(8, 117, 209))
    _add_compact_horizontal_bars(
        slide, db_data["loops"], xs[2] + 0.22, top_y + 0.58,
        panel_w - 0.43, 1.55, RGBColor(8, 117, 209),
        "Jobs", "Loop Code", max_items=6,
    )

    _add_small_panel(slide, xs[0], bottom_y, panel_w, panel_h,
                     "Project vs User ID", "DB", RGBColor(8, 117, 209))
    _add_stacked_single_project(
        slide, db_data["users"], xs[0], bottom_y, panel_w, panel_h,
        "Project Code", "Jobs",
        (
            f"Top 5 users | {sum(v for _, v in db_data['users'])} "
            f"of {db_data['total_jobs']} jobs"
        ),
    )

    _add_small_panel(slide, xs[1], bottom_y, panel_w, panel_h,
                     "Project vs DVP Reference", "DB", RGBColor(8, 117, 209))
    _add_stacked_single_project(
        slide, db_data["dvps"], xs[1], bottom_y, panel_w, panel_h,
        "Project Code", "Job Count",
        (
            f"Top 5 DVP references | {sum(v for _, v in db_data['dvps'])} "
            f"of {db_data['total_jobs']} jobs"
        ),
    )

    _add_small_panel(slide, xs[2], bottom_y, panel_w, panel_h,
                     "Quarterly Job Submission Overview", "DB-QTR", RGBColor(8, 117, 209))
    _add_quarterly_chart(slide, quarterly, xs[2], bottom_y, panel_w, panel_h)

    add_card(slide, 0.38, 6.72, 12.56, 0.30, fill=COL_BLACK, line=COL_BLACK)
    add_text(slide,
             "DB: Project/User, Project/DVP, Loop Code, Quarterly Weekly Submission  |  Excel CAE: Engineer Hours, Activity Hours",
             0.58, 6.82, 12.12, 0.09, size=6, bold=True,
             color=WHITE, align=PP_ALIGN.CENTER)
    return slide



REPORT_DOMAIN_KEYS = {"CRASH_OCCUPANTSAFETY", "AD-DURABILITY", "AD-CFD"}
_APPLICABLE_SUMMARY_CACHE = {}
_PROJECT_DOMAIN_CACHE = {}

def is_report_domain(value):
    return _final_domain_key(value) in REPORT_DOMAIN_KEYS

def _db_variant_summaries(weekly_data):
    """Create highest-revision variant summaries from latest DB status rows."""
    cache_key = (id(weekly_data), "DB_VARIANT_SUMMARIES")
    if cache_key in _APPLICABLE_SUMMARY_CACHE:
        return _APPLICABLE_SUMMARY_CACHE[cache_key]
    grouped = defaultdict(list)
    for row in _latest_status_rows(weekly_data):
        project = get_row_project(row)
        domain = _final_domain_key(row.get("domainResolved") or row.get("domain") or row.get("Domain"))
        if not project or domain not in REPORT_DOMAIN_KEYS:
            continue
        variant = resolve_variant(row, project, variant_catalog(weekly_data, project))
        if not variant:
            continue
        grouped[(domain, project, variant)].append(row)
    result = []
    for (domain, project, variant), rows in sorted(grouped.items()):
        selected = select_final_dvp_rows(rows)
        counts = defaultdict(int)
        for row in selected:
            counts[classify_dvp_status(row.get("dvpStatus"))] += 1
        weekly = variant_weekly_release(weekly_data, project, domain, variant)
        result.append({
            "domainResolved": domain,
            "projectCodeResolved": project,
            "variantResolved": variant,
            "applicableDvpCount": len(selected),
            "completedDvpCount": len(selected),
            "meeting": counts["meeting"],
            "not_meeting": counts["not_meeting"],
            "work_in_progress": counts["work_in_progress"],
            "solution_available": counts["solution_available"],
            "unclassified": counts["unclassified"],
            "not_initiated": 0,
            "weeklyReleased": safe_int(weekly.get("released")),
            "weeklyExecuted": 0,
            "weeklyExecutedNotReleased": 0,
            "weeklyCritical": safe_int(weekly.get("not_meeting")),
            "dataSource": "DB_FALLBACK",
        })
    _APPLICABLE_SUMMARY_CACHE[cache_key] = result
    return result


def applicable_summaries(weekly_data, project_code=None, domain_name=None):
    """API summaries enriched with DB fallback for missing project/domain/variant units."""
    cache_key = (id(weekly_data), normalize_project_code(project_code) if project_code else "", _final_domain_key(domain_name) if domain_name else "")
    if cache_key in _APPLICABLE_SUMMARY_CACHE:
        return _APPLICABLE_SUMMARY_CACHE[cache_key]
    merged = {}
    for row in weekly_data.get("applicable_dvp_catalog", {}).get("summary_by_variant", []) or []:
        domain = _final_domain_key(row.get("domainResolved"))
        project = str(row.get("projectCodeResolved") or "").strip()
        raw_variant = str(row.get("variantResolved") or "").strip()
        variant = normalize_variant(raw_variant, project)
        # NotAvailable is a valid reporting bucket when the source path genuinely has no variant.
        if not variant and raw_variant.upper().replace("_", " ") in {"NOTAVAILABLE", "NOT AVAILABLE", "N/A", "NA"}:
            variant = "NotAvailable"
        if domain in REPORT_DOMAIN_KEYS and project and variant:
            item = dict(row)
            item.update({"domainResolved": domain, "variantResolved": variant})
            item.setdefault("dataSource", "SIMMANAGER_API")
            merged[(domain, normalize_project_code(project), variant)] = item
    rows = list(merged.values())
    if project_code:
        rows = [r for r in rows if normalize_project_code(r.get("projectCodeResolved")) == normalize_project_code(project_code)]
    if domain_name:
        rows = [r for r in rows if _final_domain_key(r.get("domainResolved")) == _final_domain_key(domain_name)]
    rows.sort(key=lambda r: (_final_domain_key(r.get("domainResolved")), normalize_project_code(r.get("projectCodeResolved")), str(r.get("variantResolved"))))
    _APPLICABLE_SUMMARY_CACHE[cache_key] = rows
    return rows


def _active_projects_by_domain(weekly_data):
    """Applicable catalog controls report activation; weekly activity never suppresses a domain."""
    result = {key: set() for key in REPORT_DOMAIN_KEYS}
    summaries = weekly_data.get("applicable_dvp_catalog", {}).get("summary_by_variant", []) or []
    for row in summaries:
        domain = _final_domain_key(row.get("domainResolved"))
        project = str(row.get("projectCodeResolved") or "").strip()
        if domain in result and project and safe_int(row.get("applicableDvpCount")) > 0:
            result[domain].add(project)
    return result

def project_codes_from_applicable(data, weekly_data):
    active = _active_projects_by_domain(weekly_data)
    return sorted(set().union(*active.values()) if active else set(), key=normalize_project_code)


def domains_for_project_combined(data, weekly_data, project_code):
    cache_key = (id(data), id(weekly_data), normalize_project_code(project_code))
    if cache_key in _PROJECT_DOMAIN_CACHE:
        return _PROJECT_DOMAIN_CACHE[cache_key]
    active = _active_projects_by_domain(weekly_data)
    keys = [key for key in FINAL_DOMAIN_ORDER if any(normalize_project_code(p) == normalize_project_code(project_code) for p in active.get(key, set()))]
    lookup = {_final_domain_key(d.get("domain")): d for d in data.get("domains", []) if is_report_domain(d.get("domain"))}
    result = [lookup.get(key, {"domain": key, "projects": [{"project_code": project_code}]}) for key in keys]
    _PROJECT_DOMAIN_CACHE[cache_key] = result
    return result


def combined_variant_rows(weekly_data, project_code, domain_name=None):
    return applicable_summaries(weekly_data, project_code, domain_name)

def _status_rows_for_project_domain(weekly_data, project_code, domain_name):
    rows=[]; catalog=variant_catalog(weekly_data,project_code)
    for raw in _latest_status_rows(weekly_data):
        if normalize_project_code(get_row_project(raw)) != normalize_project_code(project_code): continue
        if _final_domain_key(raw.get("domainResolved") or raw.get("domain") or raw.get("Domain")) != _final_domain_key(domain_name): continue
        variant=resolve_variant(raw,project_code,catalog)
        if not variant: continue
        item=dict(raw); item["variantResolved"]=variant; rows.append(item)
    return select_final_dvp_rows(rows)


def _weekly_rows_for_project_domain(weekly_data, project_code, domain_name):
    rows=[]; catalog=variant_catalog(weekly_data,project_code)
    for table_name in ("dvpData",):
        for raw in _weekly_table_rows(weekly_data,table_name):
            if normalize_project_code(get_row_project(raw)) != normalize_project_code(project_code): continue
            if _final_domain_key(raw.get("domainResolved") or raw.get("domain") or raw.get("Domain")) != _final_domain_key(domain_name): continue
            variant=resolve_variant(raw,project_code,catalog)
            if not variant: continue
            item=dict(raw); item["variantResolved"]=variant; item["weeklySource"]=table_name; rows.append(item)
    return rows



# Chart data is dynamic. Only these three business states are charted.
CHART_MEETING = RGBColor(0, 166, 118)
CHART_NOT_MEETING_INTERNAL = RGBColor(247, 190, 44)
CHART_NOT_MEETING_PERFORMANCE = RGBColor(230, 126, 34)
CHART_STATUS_ITEMS = [
    ("Meeting", "meeting", CHART_MEETING),
    ("Not Meeting Internal", "not_meeting_internal", CHART_NOT_MEETING_INTERNAL),
    ("Not Meeting Performance", "not_meeting_performance", CHART_NOT_MEETING_PERFORMANCE),
]

def _chart_bucket(status):
    text = str(status or "").strip().upper()
    if "NOT MEETING INTERNAL" in text:
        return "not_meeting_internal"
    if "NOT MEETING PERFORMANCE" in text:
        return "not_meeting_performance"
    if "PERFORMANCE MET" in text or text in {"MEETING", "MET", "PASS", "PASSED"}:
        return "meeting"
    return None

def _weekly_variant_latest(weekly_data, project_code, domain_name, variant):
    """Read SQL-extracted weekly dvpData only and keep one highest revision per stable DVP."""
    selected = {}
    target_variant = normalize_variant(variant, project_code)
    target_is_na = not target_variant and str(variant or "").upper().replace("_", " ") in {"NOTAVAILABLE", "NOT AVAILABLE", "NA", "N/A"}
    catalog_variants = variant_catalog(weekly_data, project_code)
    identity_variants = defaultdict(set)
    for app in weekly_data.get("applicable_dvp_catalog", {}).get("rows", []) or []:
        if normalize_project_code(app.get("projectCodeResolved")) != normalize_project_code(project_code):
            continue
        if _final_domain_key(app.get("domainResolved")) != _final_domain_key(domain_name):
            continue
        identity = str(app.get("applicableDvpIdentity") or "").strip().upper()
        app_variant = normalize_variant(app.get("variantResolved"), project_code)
        if identity:
            identity_variants[identity].add(app_variant or "NotAvailable")
    for raw in _weekly_table_rows(weekly_data, "dvpData"):
        if _final_domain_key(raw.get("domainResolved") or raw.get("domain")) != _final_domain_key(domain_name):
            continue
        project = get_row_project(raw)
        if not project:
            parts = [x for x in str(raw.get("dvpPoject") or raw.get("dvpProject") or "").replace("\\", "/").split("/") if x]
            if "ProjectDVP" in parts:
                index = parts.index("ProjectDVP")
                project = parts[index + 2] if len(parts) > index + 2 else ""
        if normalize_project_code(project) != normalize_project_code(project_code):
            continue
        identity = _stable_dvp_identity(raw)
        resolved = resolve_variant(raw, project_code, catalog_variants)
        if not resolved and identity:
            candidates = sorted(identity_variants.get(identity, set()))
            resolved = candidates[0] if len(candidates) == 1 else "NotAvailable"
        normalized = normalize_variant(resolved, project_code)
        row_is_na = not normalized and str(resolved or "").upper().replace("_", " ") in {"NOTAVAILABLE", "NOT AVAILABLE", "NA", "N/A"}
        if target_is_na != row_is_na:
            continue
        if not target_is_na and normalized != target_variant:
            continue
        revision = _extract_revision(raw)
        rank = (revision if revision is not None else -1, _date_sort_value(raw), str(raw.get("objectId") or raw.get("id") or ""))
        if identity and (identity not in selected or rank > selected[identity][0]):
            selected[identity] = (rank, dict(raw))
    return [value[1] for value in selected.values()]

def _overall_three_counts(row):
    return {
        "meeting": safe_int(row.get("meeting")),
        "not_meeting_internal": safe_int(row.get("not_meeting_internal")),
        "not_meeting_performance": safe_int(row.get("not_meeting_performance") or row.get("not_meeting")),
    }

def _weekly_three_counts(weekly_data, project_code, domain_name, variant):
    counts = {key: 0 for _, key, _ in CHART_STATUS_ITEMS}
    records = _weekly_variant_latest(weekly_data, project_code, domain_name, variant)
    for item in records:
        bucket = _chart_bucket(item.get("dvpStatus"))
        if bucket:
            counts[bucket] += 1
    return counts, records

def _chart_counts(weekly_data, project_code, domain_name, row, weekly=False):
    """Return chart status counts and a concise footer for a variant summary."""
    if weekly:
        counts, records = _weekly_three_counts(
            weekly_data, project_code, domain_name, row.get("variantResolved")
        )
        revisions = sorted({
            revision for item in records
            if (revision := _extract_revision(item)) is not None
        })
        footer = "Latest revisions: " + (
            ", ".join(f"R{revision:03d}" for revision in revisions)
            if revisions else "No weekly DVP release"
        )
    else:
        counts = _overall_three_counts(row)
        footer = f"{sum(counts.values())} classified applicable DVPs"
    return counts, footer

def _chart_legend(slide, x, y, w):
    cell = w / 3.0
    for index, (label, key, color) in enumerate(CHART_STATUS_ITEMS):
        sx = x + index * cell
        box = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(sx), Inches(y + 0.01), Inches(0.08), Inches(0.08))
        box.fill.solid(); box.fill.fore_color.rgb = color; box.line.color.rgb = color
        add_text(slide, label, sx + 0.10, y, cell - 0.11, 0.12, size=5, color=COL_MUTED)

def _draw_three_state_bar(slide, counts, x, y, w, h=0.18):
    total = sum(counts.values())
    bg = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    bg.fill.solid(); bg.fill.fore_color.rgb = RGBColor(232,235,239); bg.line.color.rgb = RGBColor(210,214,220)
    if total <= 0:
        add_text(slide, "0", x, y + 0.04, w, 0.10, size=5, bold=True, color=COL_MUTED, align=PP_ALIGN.CENTER)
        return
    cursor = x
    for label, key, color in CHART_STATUS_ITEMS:
        value = safe_int(counts.get(key))
        if value <= 0:
            continue
        width = w * value / total
        seg = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(cursor), Inches(y), Inches(width), Inches(h))
        seg.fill.solid(); seg.fill.fore_color.rgb = color; seg.line.color.rgb = color
        if width >= 0.25:
            _bar_value(slide, str(value), cursor, y, width, h, COL_BLACK if color == CHART_NOT_MEETING_INTERNAL else WHITE, 5)
        cursor += width

def _draw_variant_bar_only(slide, variant, counts, x, y, w, footer):
    add_text(slide, str(variant or "NotAvailable"), x, y, w * 0.45, 0.13, size=6, bold=True)
    _draw_three_state_bar(slide, counts, x, y + 0.18, w, 0.16)
    add_text(slide, footer, x, y + 0.39, w, 0.10, size=4, color=COL_MUTED)

def _variant_stacked_card(slide, row, x, y, w, weekly=False, weekly_data=None, project_code=None, domain_name=None):
    add_card(slide, x, y, w, 0.76)
    variant = str(row.get("variantResolved") or "NotAvailable")
    if weekly:
        counts, records = _weekly_three_counts(weekly_data, project_code, domain_name, variant)
        total = len(records)
        revisions = sorted({revision for item in records if (revision := _extract_revision(item)) is not None})
        footer = "Latest revisions: " + (", ".join(f"R{r:03d}" for r in revisions) if revisions else "No weekly DVP release")
    else:
        counts = _overall_three_counts(row)
        total = sum(counts.values())
        footer = f"{total} classified applicable DVPs"
    add_text(slide, variant, x + 0.14, y + 0.11, w * 0.46, 0.16, size=7, bold=True)
    add_text(slide, f"{total} {'released' if weekly else 'classified'}", x + w - 1.20, y + 0.11, 1.02, 0.14, size=5, bold=True, color=COL_BLUE if weekly else COL_BLACK, align=PP_ALIGN.RIGHT)
    _draw_three_state_bar(slide, counts, x + 0.14, y + 0.34, w - 0.28, 0.18)
    add_text(slide, footer, x + 0.14, y + 0.59, w - 0.28, 0.12, size=4, color=COL_MUTED)

def slide_combined_domain_status(prs, domain, weekly_data, project_code):
    rows = [dict(r) for r in combined_variant_rows(weekly_data, project_code, domain.get("domain"))]
    if not rows:
        return None
    weekly_rows = _weekly_rows_for_project_domain(weekly_data, project_code, domain.get("domain"))
    weekly_by_variant = defaultdict(lambda: {"released": set(), "executed": set(), "critical": set()})
    latest_rows = _status_rows_for_project_domain(weekly_data, project_code, domain.get("domain"))
    latest_status = {(_stable_dvp_identity(r), r.get("variantResolved")): classify_dvp_status(r.get("dvpStatus")) for r in latest_rows}
    for item in weekly_rows:
        variant=item.get("variantResolved"); identity=_stable_dvp_identity(item) or get_dvp_reference(item).upper()
        if not identity: continue
        if item.get("weeklySource")=="dvpData":
            weekly_by_variant[variant]["released"].add(identity)
            if classify_dvp_status(item.get("dvpStatus"))=="not_meeting" or latest_status.get((identity,variant))=="not_meeting": weekly_by_variant[variant]["critical"].add(identity)
        else: weekly_by_variant[variant]["executed"].add(identity)
    for row in rows:
        bucket=weekly_by_variant[row.get("variantResolved")]
        row["weeklyReleased"]=len(bucket["released"])
        row["weeklyExecuted"]=len(bucket["executed"])
        row["weeklyExecutedNotReleased"]=len(bucket["executed"]-bucket["released"])
        row["weeklyCritical"]=len(bucket["critical"])
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_bg(slide)
    label = _final_domain_label(domain.get("domain"))
    api_backed = any(str(r.get("dataSource") or "").upper() != "DB_FALLBACK" for r in rows)
    subtitle = "All applicable variants | API universe compared with latest DB revision" if api_backed else "DB fallback | Applicable universe unavailable | Not initiated unavailable"
    add_title(slide, f"{project_code} | {label} DVP STATUS", subtitle)
    
    totals = {key: sum(safe_int(r.get(key)) for r in rows) for key in ("applicableDvpCount", "completedDvpCount", "not_initiated", "meeting", "not_meeting")}
    rate = (totals["meeting"] / (totals["meeting"] + totals["not_meeting"]) * 100) if totals["meeting"] + totals["not_meeting"] else 0
    
    kpi_values = [
        ("Applicable unique DVPs", totals["applicableDvpCount"], COL_BLACK),
        ("Assessed / initiated", totals["completedDvpCount"], COL_GREEN),
        ("Not initiated", totals["not_initiated"], COL_MUTED),
        ("Overall pass rate", f"{rate:.1f}%", COL_GREEN if rate >= CORPORATE_PASS_TARGET else COL_RED),
    ]
    for x, (title, value, color) in zip([0.40, 3.57, 6.74, 9.91], kpi_values):
        add_kpi_card(slide, title, value, x, y=0.70, w=3.02, h=0.82, value_color=color)
    
    # Left column: Overall by variant; weekly released DVPs by latest revision
    add_text(slide, "OVERALL BY VARIANT", 0.40, 1.62, 3.10, 0.18, size=9, bold=True)
    add_text(slide, "LAST WEEK RELEASED BY LATEST REVISION", 3.65, 1.62, 3.10, 0.18, size=8, bold=True)
    
    _chart_legend(slide,0.40,1.82,3.10)
    _chart_legend(slide, 3.65, 1.82, 3.10)
    rows = sorted(rows, key=lambda r: (-(safe_int(r.get("weeklyReleased"))+safe_int(r.get("weeklyExecutedNotReleased"))+safe_int(r.get("weeklyCritical"))), str(r.get("variantResolved") or "")))
    visible = rows[:4]
    for i, row in enumerate(visible):
        yy = 2.04 + i * 0.82
        _variant_stacked_card(slide, row, 0.40, yy, 3.15, False, weekly_data, project_code, domain.get("domain"))
        _variant_stacked_card(slide, row, 3.65, yy, 3.15, True, weekly_data, project_code, domain.get("domain"))
    
    # Right column: Tables matching the original template
    add_card(slide, 6.95, 1.62, 5.95, 3.90)
    red_line = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(6.95), Inches(1.62), Inches(5.95), Inches(0.08))
    red_line.fill.solid(); red_line.fill.fore_color.rgb = COL_RED; red_line.line.color.rgb = COL_RED
    
    # Table 1: Overall Not Meeting DVPs
    add_text(slide, "OVERALL NOT MEETING DVPS | FINAL REVISION", 7.10, 1.82, 4.00, 0.16, size=8, bold=True)
    add_text(slide, "Highest /R### retained", 11.10, 1.82, 1.70, 0.14, size=5, color=COL_MUTED, align=PP_ALIGN.RIGHT)
    
    comparison = weekly_data.get("applicable_dvp_catalog", {}).get("comparison_rows", []) or []
    relevant = [r for r in comparison if normalize_project_code(r.get("projectCodeResolved")) == normalize_project_code(project_code) and _matches_domain(r.get("domainResolved"), domain.get("domain"))]
    nm_rows = [r for r in relevant if classify_dvp_status(r.get("latestStatus")) == "not_meeting"]
    if not nm_rows:
        nm_rows = [{"variantResolved":r.get("variantResolved"),"applicableDvpName":_dvp_name(r),"latestRevision":_extract_revision(r),"latestStatus":r.get("dvpStatus")} for r in latest_rows if classify_dvp_status(r.get("dvpStatus"))=="not_meeting"]
    nm_rows = nm_rows[:3]
    
    table1 = slide.shapes.add_table(max(len(nm_rows), 1) + 1, 5, Inches(7.10), Inches(2.05), Inches(5.65), Inches(0.95)).table
    set_table_widths(table1, [0.35, 1.10, 2.30, 0.70, 1.20])
    for col, header in enumerate(["Sr.", "Variant", "DVP Name", "Rev", "Status"]):
        table1.cell(0, col).text = header
    if nm_rows:
        for row_num, item in enumerate(nm_rows, 1):
            vals = [str(row_num), str(item.get("variantResolved") or "-")[:12], str(item.get("applicableDvpName") or "-")[:45], str(item.get("latestRevision") or "-"), str(item.get("latestStatus") or "-")[:18]]
            for col, val in enumerate(vals):
                table1.cell(row_num, col).text = val
    else:
        for col, val in enumerate(["1", "-", "No Overall Not Meeting DVPs", "-", "-"]):
            table1.cell(1, col).text = val
    fit_table(table1, font_size=4.5, header_font_size=5, row_height=0.18)
    
    # Table 2: Last Week Critical / Not Meeting Releases
    period = _weekly_period(weekly_data)
    add_text(slide, "LAST WEEK CRITICAL DVPS AND OWNING SYSTEM", 7.10, 3.25, 4.00, 0.16, size=8, bold=True)
    add_text(slide, period.get("short", ""), 11.10, 3.25, 1.70, 0.14, size=5, color=COL_MUTED, align=PP_ALIGN.RIGHT)
    
    weekly_crit_rows = [r for r in relevant if r.get("weeklyReleased") and classify_dvp_status(r.get("latestStatus")) == "not_meeting"][:3]
    if not weekly_crit_rows:
        # Fall back to actual weekly released DVP rows when API comparison is absent.
        weekly_crit_rows = [
            {
                "variantResolved": r.get("variantResolved"),
                "applicableDvpName": _dvp_name(r),
                "latestStatus": r.get("dvpStatus"),
                "systemName": r.get("systemName") or r.get("dvpSystem") or "-",
            }
            for r in weekly_rows
            if r.get("weeklySource") == "dvpData"
            and classify_dvp_status(r.get("dvpStatus")) == "not_meeting"
        ][:3]
    
    table2 = slide.shapes.add_table(max(len(weekly_crit_rows), 1) + 1, 5, Inches(7.10), Inches(3.48), Inches(5.65), Inches(0.95)).table
    set_table_widths(table2, [0.35, 1.10, 2.30, 0.90, 1.00])
    for col, header in enumerate(["Sr.", "Variant", "DVP Name", "Status", "System"]):
        table2.cell(0, col).text = header
    if weekly_crit_rows:
        for row_num, item in enumerate(weekly_crit_rows, 1):
            vals = [str(row_num), str(item.get("variantResolved") or "-")[:12], str(item.get("applicableDvpName") or "-")[:45], str(item.get("latestStatus") or "-")[:16], str(item.get("systemName") or "-")[:15]]
            for col, val in enumerate(vals):
                table2.cell(row_num, col).text = val
    else:
        for col, val in enumerate(["1", "-", f"No critical DVPs released from {period.get('short', '')}", "No Release", "-"]):
            table2.cell(1, col).text = val
    fit_table(table2, font_size=4.5, header_font_size=5, row_height=0.18)
    
    # Bottom Actions Banner
    add_card(slide, 0.40, 5.75, 12.50, 1.30, fill=COL_BLACK, line=COL_BLACK)
    add_text(slide, "PROJECT ACTIONS", 0.70, 6.30, 1.70, 0.20, size=8, bold=True, color=WHITE)
    
    action1 = f"Review {totals['not_meeting']} not-meeting DVPs across variants and confirm mitigation owners." if totals['not_meeting'] > 0 else f"Maintain the current DVP position in Final Revision and monitor new releases."
    action2 = f"Follow up {totals['not_initiated']} uninitiated DVPs from SimManager catalog and align test timelines." if totals['not_initiated'] > 0 else f"All applicable DVPs initiated; verify coverage across planned test milestones."
    
    for idx, (action, col_bg) in enumerate([(action1, COL_RED), (action2, COL_YELLOW)]):
        ax = 2.78 if idx == 0 else 8.00
        num_box = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(ax), Inches(6.24), Inches(0.30), Inches(0.30))
        num_box.fill.solid(); num_box.fill.fore_color.rgb = col_bg; num_box.line.color.rgb = col_bg
        add_text(slide, str(idx + 1), ax, 6.29, 0.30, 0.14, size=8, bold=True, color=WHITE if idx == 0 else COL_BLACK, align=PP_ALIGN.CENTER)
        add_text(slide, action, ax + 0.38, 6.18, 4.60, 0.45, size=7, bold=True, color=WHITE)

    # Preserve every variant. Additional variants continue on dedicated combined
    # status pages rather than being silently dropped after the first four.
    overflow = rows[4:]
    for page_index in range(0, len(overflow), 6):
        chunk = overflow[page_index:page_index + 6]
        continuation = prs.slides.add_slide(prs.slide_layouts[6])
        set_bg(continuation)
        add_title(
            continuation,
            f"{project_code} | {label} DVP STATUS (CONTINUED)",
            f"All variants | Page {2 + page_index // 6}",
        )
        add_text(continuation, "OVERALL BY VARIANT", 0.48, 0.86, 5.70, 0.18, size=10, bold=True)
        add_text(continuation, "LAST WEEK RELEASED BY LATEST REVISION", 6.75, 0.86, 5.70, 0.18, size=9, bold=True)
        _chart_legend(continuation, 0.48, 1.08, 5.70)
        _chart_legend(continuation, 6.75, 1.08, 5.70)
        for row_index, item in enumerate(chunk):
            yy = 1.35 + row_index * 0.97
            _variant_stacked_card(continuation, item, 0.48, yy, 5.70, False, weekly_data, project_code, domain.get("domain"))
            _variant_stacked_card(continuation, item, 6.75, yy, 5.70, True, weekly_data, project_code, domain.get("domain"))

    return slide

def slide_project_variant_overview(prs,data,weekly_data,project_code):
    domains=domains_for_project_combined(data,weekly_data,project_code)
    if not domains:return None
    slide=prs.slides.add_slide(prs.slide_layouts[6]); set_bg(slide)
    add_title(slide,f"{project_code} | SIMULATION STATUS","Project domain status | Weekly reporting")
    domain_rows=[]
    for domain in domains:
        key=_final_domain_key(domain.get("domain")); rows=combined_variant_rows(weekly_data,project_code,key)
        domain_rows.append((key,rows))
    all_rows=[(key,r) for key,rows in domain_rows for r in rows]
    overall=[_chart_counts(weekly_data,project_code,key,r,False)[0] for key,r in all_rows]
    total = sum(sum(c.values()) for c in overall)
    failed = sum(c.get("not_meeting_performance", 0)+ c.get("not_meeting_internal", 0) for c in overall)
    wip = 0
    met = sum(c.get("meeting", 0)for c in overall)
    for x,(title,value,color) in zip([0.45,3.52,6.59,9.66],[("DVPs tracked",total,COL_BLACK),("Not meeting",failed,COL_RED),("Work in progress",wip,COL_BLUE),("Meeting / solution available",met,COL_GREEN)]): add_kpi_card(slide,title,value,x,y=0.72,w=2.92,h=0.76,value_color=color)
    # Original three-domain card template. Only variant bars inside each card are new.
    card_x=[0.45,4.57,8.69]; card_w=3.96
    for i,key in enumerate(FINAL_DOMAIN_ORDER[:3]):
        x=card_x[i]; rows=next((v for k,v in domain_rows if k==key),[])
        add_card(slide,x,1.72,card_w,3.42)
        status_counts=[_chart_counts(weekly_data,project_code,key,r,False)[0] for r in rows]
        gap=sum(c.get("not_meeting_performance", 0)+c.get("not_meeting_internal", 0) for c in status_counts)
        accent=COL_RED if gap else COL_GREEN
        stripe=slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE,Inches(x),Inches(1.72),Inches(card_w),Inches(0.08)); stripe.fill.solid(); stripe.fill.fore_color.rgb=accent; stripe.line.color.rgb=accent
        add_text(slide,_final_domain_label(key),x+0.18,1.98,2.7,0.23,size=11,bold=True)
        add_text(slide,"ATTENTION" if gap else "ON TRACK",x+3.03,2.00,0.70,0.13,size=6,bold=True,color=accent,align=PP_ALIGN.RIGHT)
        if not rows:
            add_text(slide,"0",x+0.18,2.30,0.42,0.35,size=18,bold=True); add_text(slide,"DVPs",x+0.70,2.39,0.55,0.13,size=6,color=COL_MUTED)
        else:
            _chart_legend(slide,x+0.18,2.31,card_w-0.36)
            for vi,row in enumerate(rows[:4]):
                counts,footer=_chart_counts(weekly_data,project_code,key,row,False)
                _draw_variant_bar_only(slide,row.get("variantResolved"),counts,x+0.18,2.59+vi*0.58,card_w-0.36,footer)
            if len(rows)>4:add_text(slide,f"+{len(rows)-4} variants in domain slide",x+0.18,4.95,card_w-0.36,0.11,size=5,bold=True,color=COL_BLUE)
    # Preserve the original full-width project actions panel.
    add_card(slide,0.45,5.38,12.20,1.12,fill=COL_BLACK,line=COL_BLACK)
    add_text(slide,"PROJECT ACTIONS",0.68,5.63,1.75,0.18,size=8,bold=True,color=WHITE)
    actions=[("1",COL_RED,"Review Not Meeting and Not Meeting Internal DVPs with domain owners and confirm closure plan."),("2",COL_YELLOW,"Validate weekly latest-revision releases and close unresolved variant/system ownership gaps.")]
    for idx,(num,color,text) in enumerate(actions):
        x=2.55+idx*5.0
        badge=slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE,Inches(x),Inches(5.56),Inches(0.30),Inches(0.30)); badge.fill.solid(); badge.fill.fore_color.rgb=color; badge.line.color.rgb=color
        add_text(slide,num,x,5.62,0.30,0.10,size=6,bold=True,color=WHITE if idx==0 else COL_BLACK,align=PP_ALIGN.CENTER)
        add_text(slide,text,x+0.42,5.55,4.35,0.42,size=6,bold=True,color=WHITE)
    return slide


# =============================================================================
# REPORT SET GENERATION
# =============================================================================
def get_report_file_suffix(weekly_data):
    """Return a compact weekly suffix such as Sep_14_to_20_2026."""
    existing = str(weekly_data.get("week_label") or "").strip()
    if existing:
        return existing

    start_text = str(weekly_data.get("week_start") or "").strip()
    end_text = str(weekly_data.get("week_end") or "").strip()
    if not start_text or not end_text:
        return "week_not_available"

    week_start = datetime.strptime(start_text, "%Y-%m-%d")
    week_end = datetime.strptime(end_text, "%Y-%m-%d")

    if week_start.year == week_end.year:
        if week_start.month == week_end.month:
            return f"{week_start:%b_%d}_to_{week_end:%d_%Y}"
        return f"{week_start:%b_%d}_to_{week_end:%b_%d_%Y}"
    return f"{week_start:%b_%d_%Y}_to_{week_end:%b_%d_%Y}"

def _new_presentation():
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    return prs

def _safe_file_name(value):
    text = str(value or "report").strip()
    for character in '<>:"/\\|?*': text = text.replace(character, "_")
    return text.replace(" ", "_")

def _approved_domain_data(data):
    copied=json.loads(json.dumps(data)); merged={}; order=[]
    for domain in copied.get("domains",[]):
        key=_final_domain_key(domain.get("domain"))
        if not key: continue
        if key not in merged:
            item=copy.deepcopy(domain); item["domain"]=key; merged[key]=item; order.append(key)
        else:
            merged[key].setdefault("projects",[]).extend(copy.deepcopy(domain.get("projects",[])))
            merged[key].setdefault("failed_dvps",[]).extend(copy.deepcopy(domain.get("failed_dvps",[])))
    copied["domains"]=[merged[key] for key in order if key in REPORT_DOMAIN_KEYS]
    return copied
def _project_codes_in_domain(domain):
    rows=[]
    for project in domain.get("projects", []):
        code=str(project.get("project_code") or "").strip()
        if not code: continue
        total, passed, failed, rate=project_metrics(project)
        rows.append((code,total,safe_int(project.get("job_count") or project.get("jobs")),
                     safe_float(project.get("cpu_hours")),failed))
    rows.sort(key=lambda z:(z[1],z[2],z[3],z[4]),reverse=True)
    return [z[0] for z in rows]

def _all_project_codes(data):
    scores=defaultdict(lambda:[0,0,0.0,0])
    for domain in data.get("domains",[]):
        for project in domain.get("projects",[]):
            code=str(project.get("project_code") or "").strip()
            if not code: continue
            total,passed,failed,rate=project_metrics(project)
            scores[code][0]+=total; scores[code][1]+=safe_int(project.get("job_count") or project.get("jobs"))
            scores[code][2]+=safe_float(project.get("cpu_hours")); scores[code][3]+=failed
    return [code for code,score in sorted(scores.items(),key=lambda z:tuple(z[1]),reverse=True)]

def _domains_for_project(data, project_code):
    return [d for d in data.get("domains",[]) if _find_project(d,project_code) is not None]

def _filtered_data_for_project(data, project_code, domains):
    allowed={_final_domain_key(d.get("domain")) for d in domains}
    filtered={k:v for k,v in data.items() if k!="domains"}; filtered["domains"]=[]
    for domain in data.get("domains",[]):
        if _final_domain_key(domain.get("domain")) not in allowed: continue
        project=_find_project(domain,project_code)
        if project is None: continue
        domain_copy = copy.deepcopy(domain)
        domain_copy["projects"] = [copy.deepcopy(project)]
        filtered["domains"].append(domain_copy)
    return filtered

def project_variant_pairs(data, weekly_data):
    return sorted({(code,variant) for _,code,variant in active_variant_units(data,weekly_data)}, key=lambda x:(x[0],x[1]))

def domain_project_variant_units(data, weekly_data, domain):
    units=[]
    for code,variant in project_variant_pairs(data,weekly_data):
        if _find_project(domain,code) is not None:
            units.append((code,variant))
    return units

def _variant_data_for_project(data, weekly_data, project_code, variant, domains):
    view=_filtered_data_for_project(data,project_code,domains)
    for domain in view.get("domains",[]):
        project=_find_project(domain,project_code)
        if project is None:
            continue
        overall=_overall_current_phase(project_code,domain.get("domain"),weekly_data,variant)
        if overall is None:
            overall = {"dvp_count": 0, "meeting": 0, "not_meeting": 0, "work_in_progress": 0, "solution_available": 0, "not_meeting_rows": []}
        project["latest_status"]=copy.deepcopy(overall)
        project["overall_status"]=copy.deepcopy(overall)
        project["weekly_release"]=variant_weekly_release(weekly_data,project_code,domain.get("domain"),variant)
        project["dvp_count"]=overall.get("dvp_count", 0)
        project["dvp_status"]={
            "Performance Met": overall.get("meeting", 0),
            "Not Meeting Performance": overall.get("not_meeting", 0),
            "Work In Progress": overall.get("work_in_progress", 0),
            "Solution Available": overall.get("solution_available", 0),
        }
        project["failed_dvp_items"]=copy.deepcopy(overall.get("not_meeting_rows", []))
    return view

def _domains_for_variant(data, weekly_data, project_code, variant):
    return [domain for domain in data.get("domains",[]) if _find_project(domain,project_code) is not None]
def _add_project_slide_set(prs, data, spec, weekly_data, project_code, domains, selected_variant):
    view=_variant_data_for_project(data,weekly_data,project_code,selected_variant,domains)
    slide_executive_dashboard(prs,view,spec,selected_variant)
    for domain in domains:
        slide_domain_status_final(prs,domain,weekly_data,project_code,selected_variant)
        slide_domain_resource_final(prs,domain,weekly_data,project_code,selected_variant)
def build_consolidated_report(data,spec,weekly_data,output_path):
    """Lightweight portfolio deck: one variant overview per active project."""
    prs=_new_presentation(); codes=project_codes_from_applicable(data,weekly_data)
    print(f"[ppt] Consolidated overview: {len(codes)} projects",flush=True)
    for index,code in enumerate(codes,1):
        print(f"[ppt] Consolidated {index}/{len(codes)}: {code}",flush=True)
        slide_project_variant_overview(prs,data,weekly_data,code)
    requested=Path(output_path); requested.parent.mkdir(parents=True,exist_ok=True)
    path=requested.with_name(f"{requested.stem}_{get_report_file_suffix(weekly_data)}{requested.suffix}")
    if len(prs.slides):
        print(f"[ppt] Saving consolidated: {path}",flush=True); prs.save(str(path))
    return path
def build_all_domain_reports(data, spec, weekly_data, output_dir):
    output_dir = Path(output_dir); output_dir.mkdir(parents=True, exist_ok=True); files = []
    active = _active_projects_by_domain(weekly_data)
    lookup = {_final_domain_key(d.get("domain")): d for d in data.get("domains", []) if is_report_domain(d.get("domain"))}
    def project_week_score(key, code):
        rows=combined_variant_rows(weekly_data,code,key)
        return sum(safe_int(r.get("weeklyReleased"))+safe_int(r.get("weeklyExecutedNotReleased"))+safe_int(r.get("weeklyCritical")) for r in rows)
    units=[]
    for key in FINAL_DOMAIN_ORDER:
        projects=list(active.get(key,set()))
        if projects:
            projects.sort(key=lambda code:(-project_week_score(key,code),normalize_project_code(code)))
            units.append((key,projects))
    print(f"[ppt] Domain-wise reports: {len(units)} domains", flush=True)
    for domain_index, (key, projects) in enumerate(units, 1):
        domain = lookup.get(key, {"domain": key, "projects": []})
        print(f"[ppt] Domain {domain_index}/{len(units)}: {key} ({len(projects)} projects)", flush=True)
        prs = _new_presentation()
        for index, code in enumerate(projects, 1):
            print(f"[ppt]   {key} project {index}/{len(projects)}: {code}", flush=True)
            status = slide_combined_domain_status(prs, domain, weekly_data, code)
            if status is not None:
                slide_domain_resource_final(prs, domain, weekly_data, code, None)
            else:
                print(f"[ppt-warning] No resolvable variants for {key} / {code}; skipped", flush=True)
        if not len(prs.slides):
            continue
        path = output_dir / f"{_safe_file_name(_final_domain_label(key))}_combined_variants_{get_report_file_suffix(weekly_data)}.pptx"
        print(f"[ppt] Saving domain report: {path}", flush=True); prs.save(str(path)); files.append(path)
    return files
def build_all_project_reports(data,spec,weekly_data,output_dir):
    output_dir=Path(output_dir); output_dir.mkdir(parents=True,exist_ok=True); files=[]
    codes=project_codes_from_applicable(data,weekly_data)
    print(f"[ppt] Candidate project-wise reports: {len(codes)} projects",flush=True)
    for index,code in enumerate(codes,1):
        reportable=[]
        for domain in domains_for_project_combined(data,weekly_data,code):
            rows=combined_variant_rows(weekly_data,code,domain.get("domain"))
            if rows: reportable.append(domain)
        if not reportable:
            print(f"[ppt-scope-skip] {code}: no reportable DVP domain/variant rows",flush=True); continue
        print(f"[ppt] Project {index}/{len(codes)}: {code} ({len(reportable)} domains)",flush=True)
        prs=_new_presentation()
        # Required order: all-domain consolidation first.
        overview=slide_project_variant_overview(prs,data,weekly_data,code)
        status_count=0
        for domain in reportable:
            print(f"[ppt]   Building {_final_domain_key(domain.get('domain'))} status/resource",flush=True)
            status=slide_combined_domain_status(prs,domain,weekly_data,code)
            if status is None: continue
            status_count+=1
            slide_domain_resource_final(prs,domain,weekly_data,code,None)
        if status_count==0:
            print(f"[ppt-warning] {code}: no status slides; skipped",flush=True); continue
        path=output_dir/f"{_safe_file_name(normalize_project_code(code) or code)}_weekly_report_{get_report_file_suffix(weekly_data)}.pptx"
        print(f"[ppt] Saving project report: {path} ({len(prs.slides)} slides)",flush=True); prs.save(str(path)); files.append(path)
    return files
def build():
    _APPLICABLE_SUMMARY_CACHE.clear(); _PROJECT_DOMAIN_CACHE.clear()
    
    # 1. Clean or recreate domain_wise/ and project_wise/
    domain_dir = Path("domain_wise")
    project_dir = Path("project_wise")
    if domain_dir.exists():
        for file in domain_dir.glob("*.pptx"):
            try:
                file.unlink()
            except Exception:
                pass
    else:
        domain_dir.mkdir(parents=True, exist_ok=True)

    if project_dir.exists():
        for file in project_dir.glob("*.pptx"):
            try:
                file.unlink()
            except Exception:
                pass
    else:
        project_dir.mkdir(parents=True, exist_ok=True)

    # Remove consolidated report if present
    if OUTPUT_PPT.exists():
        try:
            OUTPUT_PPT.unlink()
        except Exception:
            pass

    print("[ppt] Loading report inputs...", flush=True)
    with open(INPUT_JSON, "r", encoding="utf-8") as file:
        raw_data = json.load(file)
    if SPEC_JSON.exists():
        with open(SPEC_JSON, "r", encoding="utf-8") as file:
            spec = json.load(file)
    else:
        spec = {"overall_insights": [], "overall_recommendations": [], "domains": [], "final_actions": []}
    if WEEKLY_JSON.exists():
        with open(WEEKLY_JSON, "r", encoding="utf-8") as file:
            weekly_data = json.load(file)
    else:
        weekly_data = {}
    data = _approved_domain_data(raw_data)
    if not _cae_rows(weekly_data):
        weekly_data["cae_timesheet_rows"] = load_cae_timesheet_rows()

    print("[ppt] Generating domain-wise reports...", flush=True)
    domain_files = build_all_domain_reports(data, spec, weekly_data, domain_dir)
    print("[ppt] Generating project-wise reports...", flush=True)
    project_files = build_all_project_reports(data, spec, weekly_data, project_dir)
    print(f"Created {len(domain_files)} domain-wise, and {len(project_files)} project-wise reports.")
    return {"domain_reports": domain_files, "project_reports": project_files}

if __name__ == "__main__": build()
