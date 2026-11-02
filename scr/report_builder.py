"""
report_builder.py

Generic weekly DVP / simulation report builder (domain-wise and project-wise).

Two independent datasets, never mixed
    OVERALL  = SimManager applicable-DVP catalog (every variant), each DVP shown
               with the status of its latest revision in the database.
    WEEKLY   = SQL database `dvpData` rows released in the reporting week.
               A DVP can be released several times in a week (R001, R002 ...);
               only the HIGHEST REVISION NUMBER per DVP is kept.

Every slide shows 2 charts (overall | weekly) and 2 tables (overall | weekly).
All numbers come from one in-memory model, so cards, charts and tables reconcile.
Nothing is hard-coded per project / variant: everything is discovered from
weekly_data.json on each run.

Outputs (relative to the working directory):
    domain_wise/<DOMAIN>_weekly_report_<week>.pptx
    project_wise/<PROJECT>_weekly_report_<week>.pptx
    data_quality.json
"""

import json
import re
from collections import defaultdict
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_MARKER_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

WEEKLY_JSON = Path("weekly_data.json")

# ---------------------------------------------------------------------------
# Configuration (data-driven; extend here, not in slide code)
# ---------------------------------------------------------------------------
# Source domains reported at all (normalised keys).
APPROVED_BASE_DOMAINS = {"CRASH_OCCUPANTSAFETY", "AD-DURABILITY", "AD-CFD"}
# A source domain whose DVP names carry "-<MARKER>-" is split into reporting
# domains.  -C- = Crash, -S- = Occupant Safety.
DOMAIN_SPLIT_RULES = {"CRASH_OCCUPANTSAFETY": {"C": "CRASH", "S": "OCCUPANT_SAFETY"}}
UNSPLIT_SUFFIX = " (UNCLASSIFIED)"
DOMAIN_ORDER = ["AD-DURABILITY", "AD-CFD", "CRASH", "OCCUPANT_SAFETY"]
DOMAIN_LABELS = {"AD-DURABILITY": "AD Durability", "AD-CFD": "AD CFD",
                 "CRASH": "Crash", "OCCUPANT_SAFETY": "Occupant Safety"}
DOMAIN_ALIASES = {"CRASH": "CRASH_OCCUPANTSAFETY", "CRASH_OCCUPANT_SAFETY": "CRASH_OCCUPANTSAFETY",
                  "CRASH_OCCUPANTSAFETY": "CRASH_OCCUPANTSAFETY", "AD_DURABILITY": "AD-DURABILITY",
                  "AD_CFD": "AD-CFD", "CFD": "AD-CFD"}
# Excel CAE timesheet "Vertical" column -> reporting domain (case-insensitive).
DOMAIN_VERTICALS = {"AD-DURABILITY": {"CAE AD DURABILITY"}, "CRASH": {"CAE CRASH"},
                    "OCCUPANT_SAFETY": {"CAE OS"}, "AD-CFD": {"CFD", "CAE CFD", "AD CFD", "FD CFD"}}
BASE_OF = {child: base for base, rule in DOMAIN_SPLIT_RULES.items() for child in rule.values()}
PASS_TARGET = 80.0
MAX_BARS = 8        # bars per chart before the slide continues on a new page
MAX_TABLE_ROWS = 4

# ---------------------------------------------------------------------------
# Theme
# ---------------------------------------------------------------------------
FONT = "Calibri"
NAVY = RGBColor(0x0F, 0x17, 0x2A)
NAVY2 = RGBColor(0x1B, 0x2A, 0x49)
INK = RGBColor(0x1F, 0x29, 0x3B)
MUTED = RGBColor(0x6B, 0x75, 0x88)
LINE = RGBColor(0xE1, 0xE5, 0xEC)
BG = RGBColor(0xF3, 0xF5, 0xF9)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RED = RGBColor(0xD0, 0x1B, 0x3A)
GREEN = RGBColor(0x0E, 0x9F, 0x6E)
AMBER = RGBColor(0xF5, 0xA6, 0x23)
ORANGE = RGBColor(0xE0, 0x5A, 0x1B)
BLUE = RGBColor(0x2B, 0x7C, 0xD3)
TEAL = RGBColor(0x0B, 0x8F, 0xA6)
GREY = RGBColor(0xC3, 0xC9, 0xD4)
SOFT = RGBColor(0xF8, 0xF9, 0xFC)

# key, label, fill colour, data-label colour
SERIES = [
    ("meeting", "Meeting", GREEN, WHITE),
    ("nm_int", "Not meeting - internal target", AMBER, INK),
    ("nm_perf", "Not meeting - performance", ORANGE, WHITE),
    ("other", "In progress / other", BLUE, WHITE),
    ("not_init", "Not initiated", GREY, INK),
]
COUNT_KEYS = [s[0] for s in SERIES]
WEEKLY_SERIES = [s for s in SERIES if s[0] != "not_init"]


# ===========================================================================
# DATA MODEL
# ===========================================================================
def norm_domain(value):
    key = re.sub(r"[^A-Z0-9]+", "_", str(value or "").strip().upper()).strip("_")
    return DOMAIN_ALIASES.get(key, key)


def split_domain(base, *names):
    rule = DOMAIN_SPLIT_RULES.get(base)
    if not rule:
        return base
    for name in names:
        match = re.search(r"-([A-Z])-", str(name or "").upper())
        if match and match.group(1) in rule:
            return rule[match.group(1)]
    return base + UNSPLIT_SUFFIX


def domain_label(key):
    return DOMAIN_LABELS.get(key, key.replace("_", " ").title())


def project_from(*values):
    """RD code from a path/name, else the folder after ProjectDVP/<platform>/."""
    for value in values:
        text = str(value or "").upper().replace("\\", "/")
        m = re.search(r"(?:^|/)(RD[A-Z]\d{3})(?=[_/\-]|$|\d)", text)
        if m:
            return m.group(1)
    for value in values:
        text = str(value or "").replace("\\", "/")
        m = re.search(r"ProjectDVP/[^/]+/([^/]+)", text, re.IGNORECASE)
        if m and m.group(1).upper() != "CONSULTANT_DATA":
            return m.group(1).upper()
    return ""


def norm_project(value):
    """Upper-case project code; 'M110' -> 'RDM110' (same project, no RD prefix)."""
    text = str(value or "").strip().upper()
    return "RD" + text if re.fullmatch(r"[A-Z]\d{3}", text) else text


def variant_label(variant, path, project):
    """Display variant. 'NotAvailable' falls back to the folder-path leaf."""
    blank = {"", "NOTAVAILABLE", "NOT AVAILABLE", "NA", "N/A", "UNKNOWN", "NONE", "NULL"}
    prefix = re.compile(r"^RD[A-Z]\d{3}[_-]?", re.IGNORECASE)
    clean = lambda t: prefix.sub("", str(t).strip()).strip("_- ").upper()
    text = str(variant or "").strip()
    if text.upper() not in blank and clean(text):
        return clean(text)
    leaf = str(path or "").replace("\\", "/").rstrip("/").split("/")[-1]
    if leaf and leaf.upper() != str(project).upper():
        cleaned = clean(leaf)
        if cleaned and cleaned != str(project).upper():
            return cleaned
    return "BASE"


def status_bucket(found, status):
    if not found:
        return "not_init"
    text = str(status or "").strip().upper()
    if not text:
        return "other"
    if "NOT MEETING" in text and "INTERNAL" in text:
        return "nm_int"
    if "NOT MEETING" in text:
        return "nm_perf"
    if "MET" in text or text in {"MEETING", "PASS"}:
        return "meeting"
    return "other"


def revision_of(name):
    m = re.search(r"/R(\d{1,4})(?=[-_/\s]|$)", str(name or ""), re.IGNORECASE)
    return int(m.group(1)) if m else None


def stable_identity(name):
    text = re.sub(r"/R\d{1,4}(?=[-_/\s]|$)", "/", str(name or ""), count=1, flags=re.IGNORECASE)
    text = re.sub(r"\s+", " ", text).replace("/-", "-").replace("/", "-")
    return text.strip(" -_").upper()


def empty_counts():
    return {k: 0 for k in COUNT_KEYS}


class Unit:
    """One (domain, project, variant) reporting unit."""

    def __init__(self, domain, project, variant):
        self.domain, self.project, self.variant = domain, project, variant
        self.applicable = {}    # identity -> applicable DVP (latest DB status)   -> OVERALL
        self.weekly = {}        # identity -> highest-revision weekly release     -> WEEKLY (latest rev)
        self.weekly_old = []    # superseded release rows of the week (older revisions) -> WEEKLY (old rev)
        self.jobs = []          # SimManager jobs of the week
        self.shared_jobs = []   # jobs that cannot be split by -C-/-S-
        self.flags = []
        self.overall_source = "applicable"   # or "db" (latest-revision snapshot fallback)

    def overall_counts(self):
        out = empty_counts()
        for row in self.applicable.values():
            out[row["bucket"]] += 1
        return out

    def weekly_counts(self):
        out = empty_counts()
        for row in self.weekly.values():
            out[row["bucket"]] += 1
        return out

    def flag(self, text):
        if text not in self.flags:
            self.flags.append(text)

    def old_counts(self):
        out = empty_counts()
        for row in self.weekly_old:
            out[row["bucket"]] += 1
        return out

    def weekly_release_rows(self):
        """latest-revision DVPs + older-revision rows = every release row of the week"""
        return len(self.weekly) + len(self.weekly_old)


class Model:
    def __init__(self, weekly):
        self.weekly_data = weekly
        self.week_label = str(weekly.get("week_label") or "").replace("_", " ") or "Week n/a"
        self.week_file = str(weekly.get("week_label") or "week")
        self.units = {}
        self.flags = defaultdict(int)
        self.notes = []
        self.weekly_raw_rows = 0
        self.spec = weekly.get("_report_spec") or {}
        self.cae_rows = (weekly.get("cae_timesheet_rows")
                         or (weekly.get("timesheet", {}).get("CAE", {}) or {}).get("rows") or [])
        self.quarterly = (weekly.get("quarterly_tables", {}).get("JobSimManagerStat", {}) or {}).get("rows") or []
        self._load_catalog()
        self._load_latest_snapshot()
        self._load_weekly_sql()
        self._load_sim_jobs()

    def unit(self, domain, project, variant):
        key = (domain, project, variant)
        if key not in self.units:
            self.units[key] = Unit(domain, project, variant)
        return self.units[key]

    # -- OVERALL: applicable catalog -----------------------------------------
    def _load_catalog(self):
        rows = (self.weekly_data.get("applicable_dvp_catalog") or {}).get("rows") or []
        for r in rows:
            base = norm_domain(r.get("domainResolved"))
            if base not in APPROVED_BASE_DOMAINS:
                self.flags[f"applicable-catalog DVPs in domain '{base}' (outside the 4 reported domains, ignored)"] += 1
                continue
            names = (r.get("applicableDvpName"), r.get("applicableDvpIdentity"), r.get("latestDbDvpName"))
            domain = split_domain(base, *names)
            project = norm_project(project_from(r.get("projectPath")) or r.get("projectCodeResolved"))
            if not project:
                self.flags["catalog rows without a project (skipped)"] += 1
                continue
            variant = variant_label(r.get("variantResolved"), r.get("projectPath"), project)
            found = bool(r.get("foundInDatabase"))
            status = r.get("latestStatus")
            if found and not str(status or "").strip():
                self.flags["found in database but status value missing"] += 1
            if domain.endswith(UNSPLIT_SUFFIX):
                self.flags["DVPs with no -C-/-S- marker (kept in unclassified domain)"] += 1
            ident = stable_identity(r.get("applicableDvpIdentity") or r.get("applicableDvpName"))
            unit = self.unit(domain, project, variant)
            if ident in unit.applicable:
                self.flags["duplicate applicable DVP rows ignored"] += 1
                continue
            name = r.get("latestDbDvpName") if found else r.get("applicableDvpName")
            unit.applicable[ident] = {
                "name": str(name or r.get("applicableDvpName") or ""),
                "rev": r.get("latestRevision") if found else None,
                "loop": r.get("latestLoop") or "",
                "status": str(status or "").strip() or ("Not initiated" if not found else "Status missing"),
                "bucket": status_bucket(found, status),
            }

    # -- OVERALL fallback: DB latest-revision snapshot --------------------------
    def _load_latest_snapshot(self):
        """Projects/domains with no applicable list still get an overall chart:
        the latest released revision of every DVP up to the week end (SQL DB)."""
        covered = {(u.domain, u.project) for u in self.units.values() if u.applicable}
        rows = (self.weekly_data.get("latest_status_tables", {}).get("dvpData") or {}).get("rows") or []
        added = defaultdict(int)
        for r in rows:
            base = norm_domain(r.get("domainResolved") or r.get("domain"))
            if base not in APPROVED_BASE_DOMAINS:
                continue
            name = r.get("dvpName") or r.get("dvpItemName")
            domain = split_domain(base, name, r.get("dvpItemName"))
            project = norm_project(project_from(r.get("dvpPoject"), name)
                                   or r.get("projectCodeResolved"))
            if not project or (domain, project) in covered:
                continue
            variant = variant_label(None, r.get("dvpPoject"), project)
            ident = stable_identity(name)
            unit = self.unit(domain, project, variant)
            unit.overall_source = "db"
            unit.flag("no applicable list - overall chart uses DB latest revision")
            prev = unit.applicable.get(ident)
            rev = revision_of(name)
            if prev is None or (rev or -1) >= (prev["rev"] or -1):
                status = str(r.get("dvpStatus") or "").strip()
                unit.applicable[ident] = {"name": str(name or ""), "rev": rev, "loop": r.get("applicablePhase") or "",
                                          "status": status or "Status missing", "bucket": status_bucket(True, status)}
            added[(domain, project)] += 1
        if added:
            self.notes.append(f"{len(added)} project/domain pairs have no applicable list; their overall chart uses "
                              f"the DB latest revision of each released DVP (marked *).")

    # -- WEEKLY: SQL dvpData, highest revision per DVP ------------------------
    def _load_weekly_sql(self):
        rows = (self.weekly_data.get("tables", {}).get("dvpData") or {}).get("rows") or []
        self.weekly_raw_rows = len(rows)
        best, rev_count, rows_count, audit = {}, defaultdict(set), defaultdict(int), []
        rows_by_key = defaultdict(list)

        def audit_row(r, reporting_domain, project, variant, rev, key, reason=""):
            audit.append({"source_domain": r.get("domain"), "reporting_domain": reporting_domain,
                          "project": project, "variant": variant, "dvpName": r.get("dvpName"),
                          "revision": rev if rev is not None else "", "status": r.get("dvpStatus"),
                          "releasedDate": r.get("releasedDate"), "releasedBy": r.get("releasedBy"),
                          "releaseType": r.get("releaseType"), "dvpPath": r.get("dvpPoject"),
                          "_key": key, "_row": r, "excluded_reason": reason})

        for r in rows:
            base = norm_domain(r.get("domainResolved") or r.get("domain"))
            if base not in APPROVED_BASE_DOMAINS:
                self.flags["weekly SQL releases outside reported domains (ignored)"] += 1
                audit_row(r, "", project_from(r.get("dvpPoject")), "", revision_of(r.get("dvpName")), None,
                          "domain outside the 4 reported domains")
                continue
            name = r.get("dvpName") or r.get("dvpItemName")
            domain = split_domain(base, name, r.get("dvpItemName"))
            project = norm_project(project_from(r.get("dvpPoject"), r.get("dvpProject"), name)
                                   or r.get("projectCodeResolved"))
            if not project:
                self.flags["weekly SQL releases with unresolved project (ignored)"] += 1
                audit_row(r, domain, "", "", revision_of(name), None, "project could not be resolved")
                continue
            variant = variant_label(None, r.get("dvpPoject") or r.get("dvpProject"), project)
            ident = stable_identity(name)
            rev = revision_of(name)
            key = (domain, project, variant, ident)
            rev_count[key].add(rev)
            rows_count[key] += 1
            rows_by_key[key].append(r)
            audit_row(r, domain, project, variant, rev, key)
            rank = (rev if rev is not None else -1, str(r.get("releasedDate") or ""), str(r.get("id") or ""))
            if key not in best or rank > best[key][0]:
                best[key] = (rank, r)
        catalog_variants = defaultdict(set)
        catalog_identities = defaultdict(set)
        for u in self.units.values():
            catalog_variants[(u.domain, u.project)].add(u.variant)
            for ident in u.applicable:
                catalog_identities[(u.domain, u.project, ident)].add(u.variant)
        for (domain, project, variant, ident), (_, r) in best.items():
            name = r.get("dvpName") or r.get("dvpItemName")
            target = variant
            if variant not in catalog_variants.get((domain, project), set()):
                cands = catalog_identities.get((domain, project, ident), set())
                if len(cands) == 1:
                    target = next(iter(cands))
            unit = self.unit(domain, project, target)
            if not unit.applicable and not unit.weekly:
                unit.flag("weekly release only - project/variant not in applicable catalog")
            elif ident not in unit.applicable:
                self.flags["weekly releases not in applicable list (shown in weekly only)"] += 1
            revs = sorted(x for x in rev_count[(domain, project, variant, ident)] if x is not None)
            status = str(r.get("dvpStatus") or "").strip()
            if not status:
                self.flags["weekly releases with missing status"] += 1
            unit.weekly[ident] = {
                "name": str(name or ""), "rev": revision_of(name), "revs": revs,
                "n_rev": len(revs) or 1, "loop": r.get("applicablePhase") or "",
                "status": status or "Status missing", "bucket": status_bucket(True, status),
                "date": str(r.get("releasedDate") or "")[:10],
                "n_rows": rows_count[(domain, project, variant, ident)],
            }
            for old in rows_by_key[(domain, project, variant, ident)]:
                if old is r:
                    continue
                ostatus = str(old.get("dvpStatus") or "").strip()
                unit.weekly_old.append({
                    "name": str(old.get("dvpName") or ""), "rev": revision_of(old.get("dvpName")),
                    "status": ostatus or "Status missing", "bucket": status_bucket(True, ostatus),
                    "date": str(old.get("releasedDate") or "")[:10], "latest_rev": revision_of(name), "ident": ident,
                })
        for e in audit:
            k = e.pop("_key")
            row = e.pop("_row")
            e["kept_as_latest_revision"] = ("" if k is None else ("YES" if best[k][1] is row else "no - superseded"))
            e["revisions_released_this_week"] = "" if k is None else len(rev_count[k])
        self.weekly_audit = audit
        multi = sum(1 for u in self.units.values() for w in u.weekly.values() if w["n_rev"] > 1)
        if multi:
            self.notes.append(f"{multi} DVPs were released more than once this week; "
                              f"only the highest revision number is counted.")

    # -- weekly SimManager jobs -------------------------------------------------
    def _load_sim_jobs(self):
        rows = (self.weekly_data.get("tables", {}).get("JobSimManagerStat") or {}).get("rows") or []
        shared, outside = defaultdict(int), defaultdict(int)
        for r in rows:
            base = norm_domain(r.get("domain"))
            if base not in APPROVED_BASE_DOMAINS:
                outside[str(r.get("domain"))] += 1
                continue
            project = norm_project(r.get("projectCode") or project_from(r.get("project")))
            if not project:
                self.flags["simulation jobs with unresolved project (ignored)"] += 1
                continue
            variant = variant_label(r.get("variantCode"), r.get("project"), project)
            rule = DOMAIN_SPLIT_RULES.get(base)
            if rule:
                kids = [u for u in self.units.values()
                        if u.domain in rule.values() and u.project == project and u.variant == variant]
                if not kids:   # no DVP unit: show the activity on every child domain
                    kids = [self.unit(child, project, variant) for child in rule.values()]
                    for k in kids:
                        k.flag("simulation activity only - no DVPs for this project/variant")
                for u in kids:
                    u.shared_jobs.append(r)
                shared[base] += 1
            else:
                unit = self.unit(base, project, variant)
                unit.jobs.append(r)
                if not unit.applicable and not unit.weekly:
                    unit.flag("simulation activity only - no DVPs for this project/variant")
        for dom, n in outside.items():
            self.flags[f"simulation jobs in domain '{dom}' (outside the 4 reported domains): {n}"] += 1
        for base, n in shared.items():
            self.notes.append(f"{n} {base} simulation jobs carry no -C-/-S- marker; shown as shared activity "
                              f"on Crash and Occupant Safety (not double counted in DVP totals).")

    # -- queries -------------------------------------------------------------------
    @staticmethod
    def reportable(u):
        return bool(u.applicable or u.weekly or u.jobs or u.shared_jobs)

    def domains(self):
        keys = {u.domain for u in self.units.values() if self.reportable(u)}
        ordered = [d for d in DOMAIN_ORDER if d in keys]
        return ordered + sorted(keys - set(ordered))

    def projects(self):
        return sorted({u.project for u in self.units.values() if self.reportable(u)})

    def select(self, domain=None, project=None):
        out = [u for u in self.units.values() if self.reportable(u)
               and (domain is None or u.domain == domain) and (project is None or u.project == project)]
        return sorted(out, key=lambda u: (u.project, u.variant))

    # -- resources: DB workload + Excel CAE timesheet ---------------------------
    @staticmethod
    def _norm_proj(value):
        text = str(value or "").strip().upper()
        return text[2:] if text.startswith("RD") else text

    def latest_cae_week(self):
        weeks = {str(r.get("Year-week") or "").strip() for r in self.cae_rows
                 if str(r.get("Year-week") or "").strip()}

        def key(v):
            try:
                y, w = v.split("-", 1)
                return int(y), int(w)
            except ValueError:
                return 0, 0
        return max(weeks, key=key) if weeks else ""

    def resource_for(self, domain, project):
        units = self.select(domain=domain, project=project)
        jobs = [j for u in units for j in u.jobs + u.shared_jobs]
        users, dvps, loops = defaultdict(int), defaultdict(int), defaultdict(int)
        for j in jobs:
            users[str(j.get("SMUser") or "Unknown").strip()] += 1
            dvps[str(j.get("DVPName") or "Unmapped DVP").strip()] += 1
            loops[str(j.get("loopCode") or "Blank").strip()] += 1
        top = lambda d, n: sorted(d.items(), key=lambda t: -t[1])[:n]
        week = self.latest_cae_week()
        verticals = DOMAIN_VERTICALS.get(domain, set())
        engineers, activities = defaultdict(float), defaultdict(float)
        for r in self.cae_rows:
            if week and str(r.get("Year-week") or "").strip() != week:
                continue
            if verticals and str(r.get("Vertical") or "").strip().upper() not in verticals:
                continue
            if self._norm_proj(r.get("Project") or r.get("Project_code")) != self._norm_proj(project):
                continue
            try:
                hours = float(r.get("Activity_hours") or r.get("Activity Hours") or 0)
            except ValueError:
                hours = 0.0
            engineers[str(r.get("Name") or "Unknown").strip()] += hours
            activities[str(r.get("Activity") or "-").strip()] += hours
        base = BASE_OF.get(domain, domain)
        weekly = defaultdict(int)
        for r in self.quarterly:
            if norm_domain(r.get("domain")) != base or self._norm_proj(r.get("projectCode")) != self._norm_proj(project):
                continue
            try:
                weekly[str(r.get("year_week"))] += int(float(r.get("job_count") or 1))
            except ValueError:
                pass
        return {"jobs": len(jobs), "users": top(users, 6), "dvps": top(dvps, 6), "loops": top(loops, 6),
                "engineers": top(engineers, 7), "activities": top(activities, 6), "excel_week": week,
                "quarterly": sorted(weekly.items())[-14:], "shared": any(u.shared_jobs for u in units)}

    def reconcile(self):
        checks = []
        for d in self.domains():
            us = self.select(domain=d)
            projects = {u.project for u in us}
            o_card = total(agg(us, "overall"))
            o_var = sum(total(u.overall_counts()) for u in us)
            o_proj = sum(total(agg([u for u in us if u.project == p], "overall")) for p in projects)
            w_card = total(agg(us, "weekly"))
            w_var = sum(len(u.weekly) for u in us)
            checks.append({"scope": d, "units": len(us),
                           "overall_card": o_card, "overall_sum_variants": o_var, "overall_sum_projects": o_proj,
                           "weekly_card": w_card, "weekly_sum_variants": w_var,
                           "ok": o_card == o_var == o_proj and w_card == w_var})
        return checks


def agg(units, which="overall"):
    out = empty_counts()
    for u in units:
        counts = {"overall": u.overall_counts, "weekly": u.weekly_counts, "old": u.old_counts}[which]()
        for k, v in counts.items():
            out[k] += v
    return out


def total(counts):
    return sum(counts.values())


def raw_weekly(units):
    return sum(u.weekly_release_rows() for u in units)


def old_rev_text(unit, ident):
    revs = sorted({o["rev"] for o in unit.weekly_old if o["ident"] == ident and o["rev"] is not None})
    return ", ".join(f"R{r:03d}" for r in revs) if revs else "-"


def pass_rate(counts):
    assessed = counts["meeting"] + counts["nm_int"] + counts["nm_perf"]
    return counts["meeting"] / assessed * 100.0 if assessed else None


def gaps(counts):
    return counts["nm_int"] + counts["nm_perf"]


# ===========================================================================
# DRAWING HELPERS
# ===========================================================================
def new_prs():
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    return prs


def rect(slide, x, y, w, h, fill=WHITE, line=None, shape=MSO_SHAPE.RECTANGLE, radius=None):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.shadow.inherit = False
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(0.75)
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = radius
    return s


def card(slide, x, y, w, h, accent=None):
    rect(slide, x, y, w, h, WHITE, LINE, MSO_SHAPE.ROUNDED_RECTANGLE, 0.025)
    if accent is not None:
        rect(slide, x + 0.18, y, 0.9, 0.05, accent)


def text(slide, value, x, y, w, h, size=11, bold=False, color=INK, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(value)
    run.font.size, run.font.bold, run.font.name = Pt(size), bold, FONT
    run.font.color.rgb = color
    return box


def pill(slide, label, x, y, w, fill, color=WHITE, size=8):
    rect(slide, x, y, w, 0.24, fill, None, MSO_SHAPE.ROUNDED_RECTANGLE, 0.5)
    text(slide, label, x, y, w, 0.24, size=size, bold=True, color=color, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE)


def new_slide(prs, title, subtitle, week, page_note=""):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = BG
    rect(slide, 0, 0, 13.333, 0.95, NAVY)
    rect(slide, 0, 0, 0.18, 0.95, RED)
    rect(slide, 0, 0.95, 13.333, 0.04, NAVY2)
    text(slide, title, 0.5, 0.13, 9.4, 0.42, size=22, bold=True, color=WHITE)
    text(slide, subtitle, 0.5, 0.57, 9.4, 0.28, size=11, color=GREY)
    pill(slide, week, 10.35, 0.2, 2.55, NAVY2, WHITE, 10)
    if page_note:
        text(slide, page_note, 10.35, 0.56, 2.55, 0.25, size=9, color=GREY, align=PP_ALIGN.RIGHT)
    return slide


def footer(slide, note):
    text(slide, note, 0.45, 7.16, 12.4, 0.25, size=8, color=MUTED)


def kpi(slide, label, value, x, y, w, color=INK, sub="", h=0.82):
    rect(slide, x, y, w, h, WHITE, LINE, MSO_SHAPE.ROUNDED_RECTANGLE, 0.06)
    rect(slide, x, y + 0.12, 0.06, h - 0.24, color)
    text(slide, label.upper(), x + 0.2, y + 0.08, w - 0.28, 0.18, size=8, bold=True, color=MUTED)
    text(slide, value, x + 0.2, y + 0.24, w - 0.28, 0.4, size=23, bold=True, color=color)
    if sub:
        text(slide, sub, x + 0.2, y + 0.6, w - 0.28, 0.18, size=7.5, color=MUTED)


def kpi_row(slide, overall, latest, old, y=1.12, db_fallback=False):
    rate = pass_rate(overall)
    items = [
        ("Applicable DVPs", f"{total(overall)}", INK, "* incl. DB latest revision" if db_fallback else "overall universe"),
        ("Not meeting", f"{gaps(overall)}", RED, f"{overall['nm_perf']} perf · {overall['nm_int']} internal"),
        ("Pass rate", "n/a" if rate is None else f"{rate:.0f}%",
         MUTED if rate is None else (GREEN if rate >= PASS_TARGET else RED), f"overall · target {PASS_TARGET:.0f}%"),
        ("Latest revision", f"{total(latest)}", TEAL, f"last week · {gaps(latest)} not meeting"),
        ("Old revisions", f"{total(old)}", ORANGE, f"last week · {gaps(old)} not meeting"),
        ("Total releases", f"{total(latest) + total(old)}", INK, f"{total(latest)} latest + {total(old)} old"),
    ]
    gap = 0.12
    w = (12.43 - gap * (len(items) - 1)) / len(items)
    for i, (a, b, c, d) in enumerate(items):
        kpi(slide, a, b, 0.45 + i * (w + gap), y, w, c, d)


def legend(slide, x, y, series=None):
    cx = x
    for _, name, color, _ in (series or SERIES):
        rect(slide, cx, y + 0.045, 0.11, 0.11, color)
        text(slide, name, cx + 0.16, y, 2.4, 0.2, size=8.5, color=MUTED)
        cx += 0.16 + 0.072 * len(name) + 0.3


def stacked_chart(slide, labels, counts_list, series, x, y, w, h, font=9):
    data = CategoryChartData()
    data.categories = labels
    for key, name, _, _ in series:
        data.add_series(name, [c[key] for c in counts_list])
    frame = slide.shapes.add_chart(XL_CHART_TYPE.BAR_STACKED, Inches(x), Inches(y), Inches(w), Inches(h), data)
    chart = frame.chart
    chart.font.name, chart.font.size = FONT, Pt(font)
    chart.has_title = False
    chart.has_legend = False
    plot = chart.plots[0]
    plot.gap_width, plot.overlap = (35 if len(labels) > 3 else 140), 100
    chart.category_axis.reverse_order = True
    chart.category_axis.tick_labels.font.size = Pt(font)
    chart.category_axis.format.line.color.rgb = LINE
    chart.category_axis.has_major_gridlines = False
    chart.value_axis.visible = False
    chart.value_axis.has_major_gridlines = False
    for s, (_, _, color, lc) in zip(plot.series, series):
        s.format.fill.solid()
        s.format.fill.fore_color.rgb = color
        dl = s.data_labels
        dl.show_value = True
        dl.number_format, dl.number_format_is_linked = '0;;;', False
        dl.font.size, dl.font.bold, dl.font.color.rgb = Pt(font), True, lc
    return chart


def empty_panel(slide, message, x, y, w, h):
    rect(slide, x + w / 2 - 0.22, y + h / 2 - 0.5, 0.44, 0.44, SOFT, LINE, MSO_SHAPE.OVAL)
    text(slide, "0", x + w / 2 - 0.22, y + h / 2 - 0.5, 0.44, 0.44, size=14, bold=True, color=MUTED,
         align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    text(slide, message, x + 0.3, y + h / 2 + 0.05, w - 0.6, 0.4, size=10.5, color=MUTED, align=PP_ALIGN.CENTER)


def chart_panel(slide, x, y, w, h, title, tag, color, units, label_fn, which, grand_total):
    """One chart panel. which: overall (applicable) | weekly (latest revision) | old (older revisions)."""
    card(slide, x, y, w, h, color)
    text(slide, title, x + 0.2, y + 0.12, w - 1.45, 0.24, size=10, bold=True)
    pill(slide, tag, x + w - 1.3, y + 0.1, 1.15, color, WHITE, 7.5)
    series = SERIES if which == "overall" else WEEKLY_SERIES
    getter = {"overall": lambda u: u.overall_counts(), "weekly": lambda u: u.weekly_counts(),
              "old": lambda u: u.old_counts()}[which]
    empty = {"overall": "No applicable DVPs for this selection", "weekly": "No DVP released last week (latest revision)",
             "old": "No older revisions released last week"}[which]
    counts = [getter(u) for u in units]
    if not units or grand_total == 0:
        empty_panel(slide, empty, x, y + 0.3, w, h - 0.3)
        return
    labels = [f"{shorten(label_fn(u), 24)}{'*' if which == 'overall' and u.overall_source == 'db' else ''}  ({total(c)})"
              for u, c in zip(units, counts)]
    stacked_chart(slide, labels, counts, series, x + 0.06, y + 0.4, w - 0.12, h - 0.46, font=8.5)


def table(slide, headers, rows, x, y, widths, row_h=0.27, size=8.5, align_left=(0, 1), status_col=None):
    shape = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(x), Inches(y),
                                   Inches(sum(widths)), Inches(row_h * (len(rows) + 1)))
    tbl = shape.table
    tbl.first_row, tbl.horz_banding = True, False
    for i, wd in enumerate(widths):
        tbl.columns[i].width = Inches(wd)
    for r in range(len(rows) + 1):
        tbl.rows[r].height = Inches(row_h)

    def put(cell, value, bold, color, bg, left):
        cell.fill.solid()
        cell.fill.fore_color.rgb = bg
        cell.margin_left = cell.margin_right = Inches(0.06)
        cell.margin_top = cell.margin_bottom = Inches(0.01)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT if left else PP_ALIGN.CENTER
        run = p.add_run()
        run.text = str(value)
        run.font.size, run.font.bold, run.font.name = Pt(size), bold, FONT
        run.font.color.rgb = color

    for c, head in enumerate(headers):
        put(tbl.cell(0, c), head, True, WHITE, NAVY2, c in align_left)
    for r, row in enumerate(rows, 1):
        bg = WHITE if r % 2 else SOFT
        for c, val in enumerate(row):
            color, bold = INK, False
            if status_col is not None and c == status_col:
                low = str(val).lower()
                color = RED if "perf" in low else (ORANGE if "internal" in low or "nm int" in low else
                                                    (GREEN if low.startswith("met") else INK))
                bold = True
            put(tbl.cell(r, c), val, bold, color, bg, c in align_left)
    return tbl


def shorten(value, n):
    value = re.sub(r"\s+", " ", str(value or "")).strip()
    return value if len(value) <= n else value[:n - 1] + "…"


def dvp_title(name, limit):
    name = re.sub(r"/R\d{1,4}-?", " - ", str(name or ""), count=1, flags=re.IGNORECASE)
    return shorten(name, limit)


def rev_text(rev):
    return f"R{rev:03d}" if isinstance(rev, int) else "-"


def short_loop(loop):
    return shorten(re.sub(r"^\d+\s*", "", str(loop or "")), 12) or "-"


# ===========================================================================
# SLIDES
# ===========================================================================
def table_panel(slide, x, y, w, h, title, tag, color, headers, rows, widths, count_text,
                status_col, empty_text, align_left=(0, 1), max_rows=MAX_TABLE_ROWS, row_h=0.27, size=8.5):
    card(slide, x, y, w, h, color)
    text(slide, title, x + 0.2, y + 0.12, w - 2.9, 0.24, size=10, bold=True)
    if len(rows) > max_rows:
        count_text = f"top {max_rows} of {len(rows)}"
    text(slide, count_text, x + w - 3.15, y + 0.14, 1.45, 0.2, size=8.5, color=MUTED, align=PP_ALIGN.RIGHT)
    pill(slide, tag, x + w - 1.65, y + 0.1, 1.5, color, WHITE, 7.5)
    if rows:
        table(slide, headers, rows[:max_rows], x + 0.12, y + 0.44, widths, row_h=row_h, size=size,
              status_col=status_col, align_left=align_left)
    else:
        text(slide, empty_text, x + 0.25, y + 0.85, w - 0.5, 0.4, size=11, bold=True, color=MUTED)


def overall_tag(units):
    sources = {u.overall_source for u in units if u.applicable}
    if sources == {"db"}:
        return "DB LATEST"
    return "APPLICABLE / DB*" if len(sources) > 1 else "APPLICABLE"


def overall_gap_rows(units):
    items = []
    for u in units:
        for r in u.applicable.values():
            if r["bucket"] in ("nm_perf", "nm_int"):
                items.append((0 if r["bucket"] == "nm_perf" else 1, u.variant, r))
    items.sort(key=lambda t: (t[0], t[1], t[2]["name"]))
    return items


def weekly_rows_sorted(units):
    order = {"nm_perf": 0, "nm_int": 1, "other": 2, "meeting": 3}
    items = [(order.get(r["bucket"], 4), u, r) for u in units for r in u.weekly.values()]
    items.sort(key=lambda t: (t[0], t[1].project, t[1].variant, t[2]["name"]))
    return items


def two_tables(slide, units, y=4.55, h=1.95):
    gapitems = overall_gap_rows(units)
    rows = [[shorten(v, 10), dvp_title(r["name"], 40), rev_text(r["rev"]), short_loop(r["loop"]),
             "Performance" if b == 0 else "Internal"] for b, v, r in gapitems]
    table_panel(slide, 0.45, y, 6.1, h, "OVERALL · NOT MEETING DVPs", overall_tag(units), BLUE,
                ["Variant", "DVP", "Rev", "Loop", "Gap"], rows, [0.8, 2.75, 0.5, 0.9, 0.9],
                f"{len(gapitems)} total", 4, "No applicable DVP is below target")
    wk = weekly_rows_sorted(units)
    wrows = []
    for _, u, r in wk:
        ident = stable_identity(r["name"])
        status = r["status"].replace("Not Meeting ", "NM ").replace("Performance Met", "Met")
        wrows.append([shorten(u.variant, 9), dvp_title(r["name"], 30), rev_text(r["rev"]),
                      old_rev_text(u, ident), shorten(status, 15)])
    n_old = sum(len(u.weekly_old) for u in units)
    table_panel(slide, 6.78, y, 6.1, h, "LAST WEEK · RELEASES", "SQL DATABASE", TEAL,
                ["Variant", "DVP (latest revision)", "Latest", "Old revs", "Status"], wrows,
                [0.75, 2.25, 0.65, 1.0, 1.25], f"{len(wk)} latest + {n_old} old", 4, "No DVP released last week")


def two_charts(slide, units, label_fn, y=2.22, h=2.23, all_units=None):
    """3 charts: overall (applicable) | last week latest revision | last week old revisions."""
    legend(slide, 0.5, 1.98)
    basis = all_units if all_units is not None else units
    w, gap = 4.05, 0.14
    chart_panel(slide, 0.45, y, w, h, "OVERALL · APPLICABLE", overall_tag(basis), BLUE, units, label_fn,
                "overall", total(agg(basis, "overall")))
    chart_panel(slide, 0.45 + w + gap, y, w, h, "LAST WEEK · LATEST REV", "SQL DATABASE", TEAL, units, label_fn,
                "weekly", total(agg(basis, "weekly")))
    chart_panel(slide, 0.45 + 2 * (w + gap), y, w, h, "LAST WEEK · OLD REV", "SQL DATABASE", ORANGE, units, label_fn,
                "old", total(agg(basis, "old")))


def actions_for(units):
    o, w = agg(units, "overall"), agg(units, "weekly")
    acts = []
    if o["nm_perf"]:
        worst = max(units, key=lambda u: u.overall_counts()["nm_perf"])
        acts.append(f"Close {o['nm_perf']} not-meeting-performance DVPs (most: {worst.project} {worst.variant}).")
    if o["nm_int"]:
        worst = max(units, key=lambda u: u.overall_counts()["nm_int"])
        acts.append(f"Review {o['nm_int']} internal-target gaps (most: {worst.project} {worst.variant}).")
    if gaps(w):
        acts.append(f"{gaps(w)} of this week's {total(w)} releases are not meeting - confirm owners.")
    if o["not_init"]:
        worst = max(units, key=lambda u: u.overall_counts()["not_init"])
        acts.append(f"Initiate {o['not_init']} pending DVPs (largest backlog: {worst.project} {worst.variant}).")
    return acts or ["Maintain current position and monitor new releases."]


def actions_bar(slide, units, y=6.58):
    rect(slide, 0.45, y, 12.43, 0.5, NAVY, None, MSO_SHAPE.ROUNDED_RECTANGLE, 0.12)
    text(slide, "ACTIONS", 0.65, y + 0.15, 1, 0.2, size=9, bold=True, color=GREY)
    for i, act in enumerate(actions_for(units)[:3]):
        rect(slide, 1.55 + i * 3.8, y + 0.15, 0.2, 0.2, [RED, AMBER, TEAL][i], None, MSO_SHAPE.OVAL)
        text(slide, str(i + 1), 1.55 + i * 3.8, y + 0.15, 0.2, 0.2, size=8, bold=True,
             color=INK if i == 1 else WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        text(slide, shorten(act, 78), 1.83 + i * 3.8, y + 0.07, 3.5, 0.38, size=8.5, bold=True, color=WHITE,
             anchor=MSO_ANCHOR.MIDDLE)


def week_strip_text(units):
    jobs = sum(len(u.jobs) for u in units)
    shared = sum(len(u.shared_jobs) for u in units)
    if not (jobs or shared):
        return ""
    loops = sorted({str(j.get("loopCode") or "") for u in units for j in u.jobs + u.shared_jobs if j.get("loopCode")})
    txt = f"{jobs + shared} simulation jobs this week"
    if shared:
        txt += " (shared Crash / Occupant Safety source)"
    return txt + (f" · loops: {', '.join(loops)}" if loops else "")


def cover_slide(prs, model, title, subtitle, units, chips):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = NAVY
    rect(slide, 0, 0, 0.35, 7.5, RED)
    rect(slide, 8.9, 0, 4.433, 7.5, NAVY2)
    text(slide, "WEEKLY SIMULATION & DVP REPORT", 1.0, 1.6, 7.5, 0.3, size=12, bold=True, color=AMBER)
    text(slide, title, 1.0, 2.0, 7.6, 1.3, size=40, bold=True, color=WHITE)
    text(slide, subtitle, 1.0, 3.35, 7.6, 0.4, size=15, color=GREY)
    pill(slide, model.week_label, 1.0, 4.0, 2.6, RED, WHITE, 12)
    o, w = agg(units, "overall"), agg(units, "weekly")
    stats = [("APPLICABLE DVPs", total(o), WHITE), ("MEETING", o["meeting"], GREEN),
             ("NOT MEETING", gaps(o), RED), ("RELEASED THIS WEEK", total(w), TEAL)]
    for i, (lab, val, col) in enumerate(stats):
        y = 1.3 + i * 1.3
        text(slide, lab, 9.4, y, 3.4, 0.25, size=10, bold=True, color=GREY)
        text(slide, str(val), 9.4, y + 0.25, 3.4, 0.7, size=38, bold=True, color=col)
    text(slide, shorten("  ·  ".join(chips), 110), 1.0, 6.7, 7.8, 0.3, size=10, color=GREY)
    return slide


def domain_overview(prs, model, title, subtitle, units, label_fn, group_key, group_label, group_names):
    """Project-deck overview: 3 charts + 2 summary tables; charts paginate by MAX_BARS variants."""
    chunks = [units[i:i + MAX_BARS] for i in range(0, max(len(units), 1), MAX_BARS)] or [[]]
    orows, wrows = [], []
    group_names = sorted(group_names, key=lambda g: -total(agg([u for u in units if group_key(u) == g], "overall")))
    for g in group_names:
        us = [u for u in units if group_key(u) == g]
        o, w, d = agg(us, "overall"), agg(us, "weekly"), agg(us, "old")
        r = pass_rate(o)
        orows.append([group_label(g), len(us), total(o), o["meeting"], gaps(o), "n/a" if r is None else f"{r:.0f}%"])
        wrows.append([group_label(g), total(w), total(d), total(w) + total(d), w["meeting"], gaps(w)])
    lat, old = agg(units, "weekly"), agg(units, "old")
    for page, chunk in enumerate(chunks, 1):
        note = f"page {page}/{len(chunks)}" if len(chunks) > 1 else ""
        slide = new_slide(prs, title, subtitle, model.week_label, note)
        kpi_row(slide, agg(units, "overall"), lat, old, db_fallback=any(u.overall_source == "db" for u in units))
        two_charts(slide, chunk, label_fn, all_units=units)
        table_panel(slide, 0.45, 4.55, 6.1, 1.95, "OVERALL · SUMMARY", overall_tag(units), BLUE,
                    ["Group", "Var.", "DVPs", "Met", "Not met", "Pass"], orows, [1.5, 0.6, 0.8, 0.8, 0.9, 0.8],
                    f"{len(orows)} groups", None, "No data", (0,), max_rows=5, row_h=0.24, size=8)
        trows = wrows + [["TOTAL", total(lat), total(old), total(lat) + total(old), lat["meeting"], gaps(lat)]]
        table_panel(slide, 6.78, 4.55, 6.1, 1.95, "LAST WEEK · SUMMARY", "SQL DATABASE", TEAL,
                    ["Group", "Latest", "Old", "Total", "Met", "Not met"], trows, [1.5, 0.8, 0.7, 0.8, 0.7, 0.9],
                    f"{total(lat)} latest + {total(old)} old", None, "No DVP released last week", (0,),
                    max_rows=5, row_h=0.24, size=8)
        actions_bar(slide, units)
        footer(slide, "Overall = applicable catalog (latest DB status) · Last week = SQL releases: latest revision per DVP "
                      "and older revisions released in the same week · Total = latest + old")


def project_slides(prs, model, domain, project, units):
    chunks = [units[i:i + MAX_BARS] for i in range(0, len(units), MAX_BARS)] or [[]]
    for page, chunk in enumerate(chunks, 1):
        note = f"page {page}/{len(chunks)}" if len(chunks) > 1 else ""
        slide = new_slide(prs, f"{project} · {domain_label(domain)}",
                          f"{len(units)} variant(s) · overall status, last week latest revision and old revisions",
                          model.week_label, note)
        kpi_row(slide, agg(units, "overall"), agg(units, "weekly"), agg(units, "old"),
                db_fallback=any(u.overall_source == "db" for u in units))
        two_charts(slide, chunk, lambda u: u.variant, all_units=units)
        two_tables(slide, units)
        actions_bar(slide, units)
        strip = week_strip_text(units)
        flags = sorted({f for u in units for f in u.flags})
        lat, old = total(agg(units, "weekly")), total(agg(units, "old"))
        footer(slide, f"Last week: {lat} latest + {old} old = {lat + old} release rows" +
               (" · Simulation: " + strip if strip else "") + (" · Flags: " + "; ".join(flags) if flags else ""))


def quality_slide(prs, model, scope_units, scope_name):
    slide = new_slide(prs, "Data coverage & reconciliation", scope_name, model.week_label)
    card(slide, 0.45, 1.2, 6.3, 5.8, BLUE)
    text(slide, "CARDS, CHARTS AND TABLES USE THE SAME DATA", 0.65, 1.34, 5.9, 0.25, size=10, bold=True)
    rows = []
    for p in sorted({u.project for u in scope_units}):
        us = [u for u in scope_units if u.project == p]
        ov, wk = total(agg(us, "overall")), total(agg(us, "weekly"))
        sv_o, sv_w = sum(total(u.overall_counts()) for u in us), sum(len(u.weekly) for u in us)
        rows.append([p, len(us), ov, wk, "OK" if (ov == sv_o and wk == sv_w) else "MISMATCH"])
    ov, wk = total(agg(scope_units, "overall")), total(agg(scope_units, "weekly"))
    rows.append(["TOTAL", len(scope_units), ov, wk, "OK"])
    table(slide, ["Project", "Variants", "Overall DVPs", "Weekly DVPs", "Check"], rows[:14], 0.6, 1.75,
          [1.4, 0.9, 1.3, 1.3, 1.0], row_h=0.3, size=9, align_left=(0,))
    card(slide, 6.9, 1.2, 5.98, 5.8, ORANGE)
    text(slide, "SOURCE-DATA FLAGS (NOT SILENTLY DROPPED)", 7.1, 1.34, 5.6, 0.25, size=10, bold=True)
    flags = sorted({f for u in scope_units for f in u.flags})
    items = flags + [f"{n} × {k}" for k, n in sorted(model.flags.items())] + model.notes
    if model.weekly_raw_rows:
        items.append(f"Weekly SQL: {model.weekly_raw_rows} release rows read, highest revision kept per DVP.")
    y = 1.8
    if not items:
        text(slide, "No data-quality issues detected.", 7.1, y, 5.6, 0.3, size=12, bold=True, color=GREEN)
    for item in items[:11]:
        rect(slide, 7.1, y + 0.05, 0.1, 0.1, AMBER, None, MSO_SHAPE.OVAL)
        text(slide, item, 7.3, y, 5.4, 0.4, size=9.5)
        y += 0.43
    footer(slide, "Not initiated = applicable DVP with no database record (counted, never omitted).")


# ===========================================================================
# RESOURCE SLIDE  (DB workload + Excel CAE timesheet)
# ===========================================================================
def _num(v):
    return f"{v:.1f}" if v % 1 else f"{v:.0f}"


def bar_panel(slide, x, y, w, h, title, tag, tag_color, items, bar_color, empty_msg, sub=""):
    card(slide, x, y, w, h, tag_color)
    text(slide, title, x + 0.2, y + 0.12, w - 1.4, 0.24, size=10, bold=True)
    pill(slide, tag, x + w - 1.1, y + 0.1, 0.95, tag_color, WHITE if tag_color != AMBER else INK, 7.5)
    if sub:
        text(slide, sub, x + 0.2, y + 0.36, w - 0.4, 0.18, size=8, color=MUTED)
    if not items:
        empty_panel(slide, empty_msg, x, y + 0.3, w, h - 0.3)
        return
    data = CategoryChartData()
    data.categories = [shorten(label, 24) for label, _ in items]
    data.add_series("Value", [value for _, value in items])
    frame = slide.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(x + 0.08), Inches(y + 0.55),
                                   Inches(w - 0.16), Inches(h - 0.62), data)
    chart = frame.chart
    chart.font.name, chart.font.size = FONT, Pt(8.5)
    chart.has_legend = chart.has_title = False
    chart.category_axis.reverse_order = True
    chart.category_axis.format.line.color.rgb = LINE
    chart.value_axis.visible = False
    chart.value_axis.has_major_gridlines = False
    plot = chart.plots[0]
    plot.gap_width = 45 if len(items) > 3 else 120
    ser = plot.series[0]
    ser.format.fill.solid()
    ser.format.fill.fore_color.rgb = bar_color
    dl = ser.data_labels
    dl.show_value, dl.font.size, dl.font.bold, dl.font.color.rgb = True, Pt(8.5), True, INK
    dl.number_format, dl.number_format_is_linked = "General", False


def line_panel(slide, x, y, w, h, title, tag, tag_color, items, sub=""):
    card(slide, x, y, w, h, tag_color)
    text(slide, title, x + 0.2, y + 0.12, w - 1.4, 0.24, size=10, bold=True)
    pill(slide, tag, x + w - 1.1, y + 0.1, 0.95, tag_color, WHITE, 7.5)
    if sub:
        text(slide, sub, x + 0.2, y + 0.36, w - 0.4, 0.18, size=8, color=MUTED)
    if not items:
        empty_panel(slide, "No quarterly DB data for this selection", x, y + 0.3, w, h - 0.3)
        return
    data = CategoryChartData()
    data.categories = [label.replace("2026-", "") for label, _ in items]
    data.add_series("Jobs", [value for _, value in items])
    frame = slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(x + 0.08), Inches(y + 0.55),
                                   Inches(w - 0.16), Inches(h - 0.62), data)
    chart = frame.chart
    chart.font.name, chart.font.size = FONT, Pt(8)
    chart.has_legend = chart.has_title = False
    chart.value_axis.has_major_gridlines = True
    chart.value_axis.major_gridlines.format.line.color.rgb = LINE
    chart.value_axis.tick_labels.font.size = Pt(8)
    chart.category_axis.tick_labels.font.size = Pt(8)
    ser = chart.plots[0].series[0]
    ser.smooth = False
    ser.format.line.color.rgb = TEAL
    ser.format.line.width = Pt(2.25)
    ser.marker.style = XL_MARKER_STYLE.CIRCLE
    ser.marker.size = 7
    ser.marker.format.fill.solid()
    ser.marker.format.fill.fore_color.rgb = TEAL
    ser.marker.format.line.color.rgb = WHITE
    dl = ser.data_labels
    dl.show_value, dl.font.size, dl.font.bold, dl.font.color.rgb = True, Pt(8), True, INK
    dl.number_format, dl.number_format_is_linked = "0", False


def resource_slide(prs, model, domain, project):
    res = model.resource_for(domain, project)
    slide = new_slide(prs, f"{project} · {domain_label(domain)} · Resources",
                      "DB workload (SimManager jobs) + Excel CAE timesheet", model.week_label)
    w, h, gap = 4.05, 2.62, 0.14
    xs = [0.45 + i * (w + gap) for i in range(3)]
    ys = [1.15, 1.15 + h + gap]
    wk = res["excel_week"] or "n/a"
    eng_total = sum(v for _, v in res["engineers"])
    bar_panel(slide, xs[0], ys[0], w, h, "Booked hours by engineer", "EXCEL", AMBER, res["engineers"], AMBER,
              "No Excel hours for this project / vertical", f"CAE timesheet week {wk} · {_num(eng_total)} h")
    bar_panel(slide, xs[1], ys[0], w, h, "Hours by activity", "EXCEL", AMBER, res["activities"], BLUE,
              "No Excel activity hours for this project / vertical", f"CAE timesheet week {wk}")
    bar_panel(slide, xs[2], ys[0], w, h, "Jobs by loop code", "DB", BLUE, res["loops"], BLUE,
              "No simulation jobs this week", f"{res['jobs']} jobs this week")
    bar_panel(slide, xs[0], ys[1], w, h, "Jobs by user ID", "DB", BLUE, res["users"], ORANGE,
              "No simulation jobs this week", f"top 6 of {res['jobs']} jobs")
    bar_panel(slide, xs[1], ys[1], w, h, "Jobs by DVP reference", "DB", BLUE, res["dvps"], GREEN,
              "No simulation jobs this week", f"top 6 of {res['jobs']} jobs")
    line_panel(slide, xs[2], ys[1], w, h, "Quarterly job submissions", "DB-QTR", TEAL, res["quarterly"],
               "jobs per week, quarter to date")
    notes = ["DB: SimManager jobs of the report week; quarterly = weekly submission trend",
             f"Excel CAE: engineer / activity hours (timesheet week {wk})"]
    if res["shared"]:
        notes.append("Crash and Occupant Safety share one SimManager domain - jobs shown on both")
    footer(slide, "  |  ".join(notes))


def insights_slide(prs, model, domain, units):
    """Gemini wording for a domain (only when report_spec.json came from Gemini)."""
    spec = model.spec
    if not spec:
        return
    base = BASE_OF.get(domain, domain)
    doms = spec.get("domains", [])
    entry = (next((d for d in doms if str(d.get("domain", "")).strip().lower() == domain_label(domain).lower()), None)
             or next((d for d in doms if norm_domain(d.get("domain")) == domain), None)
             or next((d for d in doms if norm_domain(d.get("domain")) == base), None))
    remarks = (entry or {}).get("executive_remarks") or []
    issues = (entry or {}).get("critical_issues") or []
    recs = spec.get("overall_recommendations") or spec.get("final_actions") or []
    if not (remarks or issues or recs):
        return
    slide = new_slide(prs, f"{domain_label(domain)} · Insights", "AI-generated commentary (Gemini) on this week's data",
                      model.week_label)
    for x, title, items, color in ((0.45, "EXECUTIVE REMARKS", remarks, BLUE), (6.78, "CRITICAL ISSUES", issues, RED)):
        card(slide, x, 1.2, 6.1, 3.4, color)
        text(slide, title, x + 0.2, 1.34, 5.7, 0.25, size=10, bold=True)
        y = 1.8
        for item in items[:6]:
            rect(slide, x + 0.22, y + 0.06, 0.1, 0.1, color, None, MSO_SHAPE.OVAL)
            text(slide, shorten(item, 150), x + 0.45, y, 5.4, 0.45, size=10.5)
            y += 0.5
    card(slide, 0.45, 4.75, 12.43, 2.2, TEAL)
    text(slide, "RECOMMENDED ACTIONS", 0.65, 4.89, 6, 0.25, size=10, bold=True)
    y = 5.3
    for i, item in enumerate(recs[:4], 1):
        pill(slide, str(i), 0.65, y, 0.3, TEAL, WHITE, 9)
        text(slide, shorten(item, 160), 1.1, y + 0.02, 11.5, 0.3, size=10.5)
        y += 0.42
    footer(slide, "Commentary generated by Gemini from the aggregated report data; figures on other slides come from the databases.")


# ===========================================================================
# DECKS
# ===========================================================================
def domain_weekly_overview(prs, model, domain, units):
    """Consolidated domain slide: LAST WEEK ONLY, tallying latest-revision DVPs + older revisions = total releases."""
    label = domain_label(domain)
    active = [u for u in units if u.weekly or u.weekly_old]
    active.sort(key=lambda u: (-u.weekly_release_rows(), u.project, u.variant))
    lat, old = agg(units, "weekly"), agg(units, "old")
    n_lat, n_old = total(lat), total(old)
    rate = pass_rate(lat)
    projects = sorted({u.project for u in active})
    jobs = sum(len(u.jobs) for u in units)
    shared = sum(len(u.shared_jobs) for u in units)
    by_project = []
    for pj in projects:
        us = [u for u in units if u.project == pj]
        a, b = agg(us, "weekly"), agg(us, "old")
        by_project.append([pj, total(a), total(b), total(a) + total(b), a["meeting"], gaps(a)])
    by_project.sort(key=lambda r: -r[3])
    CH, ROWS = 10, 13
    chart_pages = max(1, -(-len(active) // CH))
    tbl_pages = max(1, -(-len(by_project) // ROWS))
    n_pages = max(chart_pages, tbl_pages)
    for page in range(1, n_pages + 1):
        chunk = active[(page - 1) * CH: page * CH]
        note = f"page {page}/{n_pages}" if n_pages > 1 else ""
        slide = new_slide(prs, f"{label} · Weekly Release Summary",
                          f"{len(projects)} project{'s' if len(projects) != 1 else ''} released last week · "
                          f"latest revision + older revisions = total releases", model.week_label, note)
        items = [
            ("Latest revision", f"{n_lat}", TEAL, "unique DVPs · highest rev"),
            ("Old revisions", f"{n_old}", ORANGE, "superseded releases"),
            ("Total releases", f"{n_lat + n_old}", INK, f"{n_lat} latest + {n_old} old"),
            ("Meeting", f"{lat['meeting']}", GREEN, "latest revision"),
            ("Not meeting", f"{gaps(lat)}", RED, f"{lat['nm_perf']} perf · {lat['nm_int']} internal"),
            ("Pass rate", "n/a" if rate is None else f"{rate:.0f}%",
             MUTED if rate is None else (GREEN if rate >= PASS_TARGET else RED),
             f"{jobs + shared} sim jobs" + (" (shared)" if shared else "")),
        ]
        gap_x = 0.12
        w = (12.43 - gap_x * (len(items) - 1)) / len(items)
        for i, (a, b, c, d) in enumerate(items):
            kpi(slide, a, b, 0.45 + i * (w + gap_x), 1.12, w, c, d)
        legend(slide, 0.5, 1.98, WEEKLY_SERIES)
        cw, cgap = 4.05, 0.14
        for j, (ttl, which, color, tag) in enumerate((("LAST WEEK · LATEST REV", "weekly", TEAL, "SQL DATABASE"),
                                                       ("LAST WEEK · OLD REV", "old", ORANGE, "SQL DATABASE"))):
            chart_panel(slide, 0.45 + j * (cw + cgap), 2.22, cw, 4.25, ttl, tag, color, chunk,
                        lambda u: f"{u.project} · {u.variant}", which, n_lat if which == "weekly" else n_old)
        part = by_project[(page - 1) * ROWS: page * ROWS]
        trows = [list(r) for r in part]
        if page == n_pages:
            trows.append(["TOTAL", n_lat, n_old, n_lat + n_old, lat["meeting"], gaps(lat)])
        table_panel(slide, 0.45 + 2 * (cw + cgap), 2.22, cw, 4.25, "BY PROJECT", "SQL DATABASE", TEAL,
                    ["Project", "Latest", "Old", "Total", "Met", "Not met"], trows,
                    [0.8, 0.55, 0.45, 0.5, 0.45, 0.7], f"{len(by_project)} project{'s' if len(by_project) != 1 else ''}",
                    None, "No DVP released last week", (0,), max_rows=15, row_h=0.245, size=8)
        acts = []
        if gaps(lat):
            worst = max(by_project, key=lambda r: r[5])
            acts.append(f"{gaps(lat)} of {n_lat} latest releases not meeting - most in {worst[0]}; confirm owners.")
        if n_old:
            acts.append(f"{n_old} older-revision releases superseded within the week - latest revision counted.")
        if not n_lat:
            acts.append(f"No {label} DVP released last week - confirm no pending submissions.")
        idle = [pj for pj in sorted({u.project for u in units}) if pj not in projects]
        if idle:
            acts.append(f"{len(idle)} project(s) had no release last week: {', '.join(idle[:4])}{'…' if len(idle) > 4 else ''}.")
        rect(slide, 0.45, 6.58, 12.43, 0.5, NAVY, None, MSO_SHAPE.ROUNDED_RECTANGLE, 0.12)
        text(slide, "ACTIONS", 0.65, 6.73, 1, 0.2, size=9, bold=True, color=GREY)
        for i, act in enumerate((acts or ["Maintain current position and monitor new releases."])[:3]):
            rect(slide, 1.55 + i * 3.8, 6.73, 0.2, 0.2, [RED, AMBER, TEAL][i], None, MSO_SHAPE.OVAL)
            text(slide, str(i + 1), 1.55 + i * 3.8, 6.73, 0.2, 0.2, size=8, bold=True,
                 color=INK if i == 1 else WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            text(slide, shorten(act, 78), 1.83 + i * 3.8, 6.65, 3.5, 0.38, size=8.5, bold=True, color=WHITE,
                 anchor=MSO_ANCHOR.MIDDLE)
        footer(slide, f"Tally: {n_lat} latest-revision DVPs + {n_old} older-revision releases = {n_lat + n_old} release rows "
                      f"in the SQL database for {model.week_label}. Overall (applicable) status is on each project slide.")


def build_domain_deck(model, domain, out_dir):
    units = model.select(domain=domain)
    if not units:
        return None
    prs = new_prs()
    projects = sorted({u.project for u in units})
    cover_slide(prs, model, domain_label(domain), f"{len(projects)} projects · {len(units)} variants", units,
                projects)
    domain_weekly_overview(prs, model, domain, units)
    insights_slide(prs, model, domain, units)
    for p in sorted(projects, key=lambda p: -total(agg([u for u in units if u.project == p], "overall"))):
        project_slides(prs, model, domain, p, [u for u in units if u.project == p])
        resource_slide(prs, model, domain, p)
    quality_slide(prs, model, units, f"{domain_label(domain)} · coverage")
    path = Path(out_dir) / f"{safe(domain_label(domain))}_weekly_report_{model.week_file}.pptx"
    prs.save(str(path))
    return path


def build_project_deck(model, project, out_dir):
    units = model.select(project=project)
    if not units:
        return None
    prs = new_prs()
    domains = [d for d in model.domains() if any(u.domain == d for u in units)]
    cover_slide(prs, model, project, f"{len(domains)} domains · {len(units)} variants", units,
                [domain_label(d) for d in domains])
    domain_overview(prs, model, f"{project} · Weekly Simulation Status",
                    f"{len(domains)} domain(s) · {len(units)} variant(s) · all variants included", units,
                    lambda u: f"{domain_label(u.domain)} · {u.variant}", lambda u: u.domain, domain_label, domains)
    for d in domains:
        project_slides(prs, model, d, project, [u for u in units if u.domain == d])
        resource_slide(prs, model, d, project)
    quality_slide(prs, model, units, f"{project} · coverage")
    path = Path(out_dir) / f"{safe(project)}_weekly_report_{model.week_file}.pptx"
    prs.save(str(path))
    return path


def safe(value):
    return re.sub(r"[^A-Za-z0-9_.-]+", "_", str(value)).strip("_")


def write_audit(model):
    """Every raw weekly release row with the decision taken, so any slide number can be traced."""
    import csv
    cols = ["source_domain", "reporting_domain", "project", "variant", "dvpName", "revision", "status",
            "releasedDate", "releasedBy", "releaseType", "kept_as_latest_revision",
            "revisions_released_this_week", "excluded_reason", "dvpPath"]
    with open("weekly_release_audit.csv", "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.DictWriter(fh, fieldnames=cols, extrasaction="ignore")
        writer.writeheader()
        for row in sorted(model.weekly_audit, key=lambda e: (str(e["reporting_domain"]), str(e["project"]),
                                                              str(e["dvpName"]))):
            writer.writerow(row)
    # per project reconciliation: raw rows -> unique DVPs
    rec = defaultdict(lambda: [0, 0])
    for e in model.weekly_audit:
        if e["excluded_reason"]:
            continue
        rec[(e["reporting_domain"], e["project"], e["variant"])][0] += 1
        rec[(e["reporting_domain"], e["project"], e["variant"])][1] += 1 if e["kept_as_latest_revision"] == "YES" else 0
    with open("weekly_release_reconciliation.csv", "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh)
        writer.writerow(["reporting_domain", "project", "variant", "release_rows_in_db", "unique_dvps_latest_revision",
                         "superseded_rows"])
        for (d, p, v), (rows_, kept) in sorted(rec.items()):
            writer.writerow([d, p, v, rows_, kept, rows_ - kept])
    print(f"[report] wrote weekly_release_audit.csv ({len(model.weekly_audit)} rows) and weekly_release_reconciliation.csv")


SPEC_JSON = Path("report_spec.json")


def load_spec():
    """Gemini insights, used only when they really came from Gemini."""
    if not SPEC_JSON.exists():
        return {}
    try:
        spec = json.loads(SPEC_JSON.read_text(encoding="utf-8"))
    except ValueError:
        return {}
    return spec if spec.get("_source") == "gemini" else {}


def build(weekly_path=WEEKLY_JSON):
    weekly = json.loads(Path(weekly_path).read_text(encoding="utf-8"))
    weekly["_report_spec"] = load_spec()
    model = Model(weekly)
    domain_dir, project_dir = Path("domain_wise"), Path("project_wise")
    for folder in (domain_dir, project_dir):
        folder.mkdir(parents=True, exist_ok=True)
        for old in folder.glob("*.pptx"):
            try:
                old.unlink()
            except OSError:
                pass

    checks = model.reconcile()
    print(f"[report] domains: {', '.join(model.domains())}")
    print(f"[report] projects: {', '.join(model.projects())}")
    print(f"[report] weekly SQL rows read: {model.weekly_raw_rows}")
    print(f"[report] Gemini insights: {'used' if model.spec else 'not available (fallback spec / no Gemini) - insights slide skipped'}")
    for c in checks:
        print(f"[report] reconcile {c['scope']}: overall card={c['overall_card']} variants={c['overall_sum_variants']} "
              f"projects={c['overall_sum_projects']} | weekly card={c['weekly_card']} variants={c['weekly_sum_variants']} "
              f"{'OK' if c['ok'] else 'MISMATCH'}")
    for key, n in sorted(model.flags.items()):
        print(f"[report-flag] {n} x {key}")
    for note in model.notes:
        print(f"[report-flag] {note}")
    if model.weekly_raw_rows == 0:
        print("[report-warning] weekly dvpData has 0 rows for this week - weekly charts will be empty. "
              "Re-run extraction (Step 1) if the database has releases for the week.")

    write_audit(model)
    domain_files = [p for p in (build_domain_deck(model, d, domain_dir) for d in model.domains()) if p]
    project_files = [p for p in (build_project_deck(model, p, project_dir) for p in model.projects()) if p]

    Path("data_quality.json").write_text(json.dumps({
        "week": model.week_label, "weekly_sql_rows": model.weekly_raw_rows, "reconciliation": checks,
        "flags": dict(model.flags), "notes": model.notes,
        "unit_flags": {f"{u.project}|{u.variant}|{u.domain}": u.flags for u in model.units.values() if u.flags},
        "units": [{"domain": u.domain, "project": u.project, "variant": u.variant,
                   "overall": u.overall_counts(), "weekly": u.weekly_counts(), "weekly_old": u.old_counts(),
                   "release_rows": u.weekly_release_rows(),
                   "jobs": len(u.jobs), "shared_jobs": len(u.shared_jobs)} for u in model.select()],
    }, indent=2), encoding="utf-8")
    if any(not c["ok"] for c in checks):
        print("[report-warning] reconciliation mismatch - see data_quality.json")
    print(f"Created {len(domain_files)} domain-wise and {len(project_files)} project-wise reports.")
    return {"domain_reports": domain_files, "project_reports": project_files}


if __name__ == "__main__":
    build()
