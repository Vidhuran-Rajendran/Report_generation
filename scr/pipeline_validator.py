import json
from pathlib import Path


def validate_weekly_data(path=Path("weekly_data.json")):
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    errors = []
    scope = data.get("weekly_project_scope", {})
    by_domain = scope.get("projects_by_domain", {})
    union = set().union(*(set(v) for v in by_domain.values())) if by_domain else set()
    declared = set(scope.get("unique_projects", []))
    if union != declared:
        errors.append("weekly project union does not match projects_by_domain")
    latest = (data.get("latest_status_tables", {}).get("dvpData", {}).get("rows", []))
    seen = set()
    for row in latest:
        project = row.get("projectCodeResolved")
        domain = row.get("domainResolved")
        identity = row.get("stableDvpIdentity")
        if not project or not domain or not identity or not row.get("releasedDate"):
            errors.append("latest status row has unresolved required fields")
            continue
        if project not in declared:
            errors.append(f"latest status introduced non-weekly project {project}")
        key = (project, domain, identity)
        if key in seen:
            errors.append(f"duplicate latest status key {key}")
        seen.add(key)
    if errors:
        raise ValueError("Weekly data validation failed:\n- " + "\n- ".join(sorted(set(errors))))
    return True


def validate_domain_report(path=Path("domain_report_data.json")):
    report = json.loads(Path(path).read_text(encoding="utf-8"))
    errors = []
    for domain in report.get("domains", []):
        for project in domain.get("projects", []):
            latest = project.get("latest_status", {})
            weekly = project.get("weekly_release", {})
            if latest.get("dvp_count", 0) != latest.get("meeting", 0) + latest.get("not_meeting", 0):
                errors.append(f"latest reconciliation failed for {project.get('project_code')}")
            if weekly.get("released", 0) != weekly.get("meeting", 0) + weekly.get("not_meeting", 0):
                errors.append(f"weekly reconciliation failed for {project.get('project_code')}")
    if errors:
        raise ValueError("Domain report validation failed:\n- " + "\n- ".join(errors))
    return True
