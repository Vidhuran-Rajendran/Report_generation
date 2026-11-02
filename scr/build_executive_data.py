import json
from pathlib import Path

INPUT_FILE = Path("domain_report_data.json")
SPEC_FILE = Path("report_spec.json")
OUTPUT_FILE = Path("executive_report.json")


def get_failed_dvp_count(obj):

    value = int(
        obj.get(
            "failed_dvp_count",
            0
        ) or 0
    )

    status_count = 0

    for status, count in obj.get(
        "dvp_status",
        {}
    ).items():

        if "not meeting" in str(status).lower():
            status_count += int(count or 0)

    return max(value,status_count)


def build_dashboard(domain_data):

    total_projects = 0
    total_dvp = 0
    total_critical = 0

    domain_health = []

    for domain in domain_data["domains"]:

        total_projects += len(
            domain.get(
                "projects",
                []
            )
        )

        summary = domain.get(
            "summary",
            {}
        )

        dvp = int(
            summary.get(
                "dvp_count",
                0
            )
        )

        failed = get_failed_dvp_count(
            domain
        )

        passed = max(
            0,
            dvp - failed
        )

        pass_rate = (
            round(
                passed * 100 / dvp,
                1
            )
            if dvp
            else 0
        )

        total_dvp += dvp
        total_critical += failed

        domain_health.append(
            {
                "domain":
                domain["domain"],

                "pass_rate":
                pass_rate,

                "critical":
                failed
            }
        )

    overall_pass_rate = (
        round(
            (
                (
                    total_dvp -
                    total_critical
                )
                /
                total_dvp
            )
            *
            100,
            1
        )
        if total_dvp
        else 0
    )

    return {
        "total_projects":
        total_projects,

        "total_dvp":
        total_dvp,

        "criticals":
        total_critical,

        "pass_rate":
        overall_pass_rate,

        "domain_health":
        domain_health
    }


def build_top_projects(domain_data):

    projects = []

    for domain in domain_data["domains"]:

        for project in domain.get(
            "projects",
            []
        ):

            projects.append(
                {
                    "project":
                    project.get(
                        "project_code",
                        "Unknown"
                    ),

                    "domain":
                    domain["domain"],

                    "dvp":
                    project.get(
                        "dvp_count",
                        0
                    ),

                    "critical":
                    get_failed_dvp_count(
                        project
                    )
                }
            )

    projects.sort(
        key=lambda x:
        (
            x["critical"],
            x["dvp"]
        ),
        reverse=True
    )

    return projects[:10]


def build_domain_section(
    domain,
    spec_lookup
):

    summary = domain.get(
        "summary",
        {}
    )

    total_dvp = int(
        summary.get(
            "dvp_count",
            0
        )
    )

    failed = get_failed_dvp_count(
        domain
    )

    passed = max(
        0,
        total_dvp - failed
    )

    pass_rate = (
        round(
            passed * 100 / total_dvp,
            1
        )
        if total_dvp
        else 0
    )

    top_project = None
    max_dvp = -1

    activities = []

    for project in domain.get(
        "projects",
        []
    ):

        project_dvp = int(
            project.get(
                "dvp_count",
                0
            )
        )

        if project_dvp > max_dvp:

            max_dvp = project_dvp

            top_project = (
                project.get(
                    "project_code",
                    ""
                )
            )

        for item in project.get(
            "dvp_items",
            []
        ):

            activities.append(
                item.get(
                    "dvpItemName"
                )
                or
                item.get(
                    "dvpName"
                )
            )

    activities = [
        x for x in activities
        if x
    ][:5]

    domain_spec = spec_lookup.get(
        domain["domain"],
        {}
    )

    return {

        "domain":
        domain["domain"],

        "summary":
        {
            "dvp":
            total_dvp,

            "passed":
            passed,

            "failed":
            failed,

            "pass_rate":
            pass_rate
        },

        "top_project":
        top_project,

        "activities":
        activities,

        "critical_issues":
        domain_spec.get(
            "critical_issues",
            []
        ),

        "executive_remarks":
        domain_spec.get(
            "executive_remarks",
            []
        ),

        "top_users":
        domain.get(
            "top_users",
            []
        )[:5]
    }


def build():

    domain_data = json.loads(
        INPUT_FILE.read_text(
            encoding="utf-8"
        )
    )

    spec = json.loads(
        SPEC_FILE.read_text(
            encoding="utf-8"
        )
    )

    spec_lookup = {
        x["domain"]: x
        for x in spec.get(
            "domains",
            []
        )
    }

    report = {

        "dashboard":
        build_dashboard(
            domain_data
        ),

        "top_projects":
        build_top_projects(
            domain_data
        ),

        "domains":
        [
            build_domain_section(
                domain,
                spec_lookup
            )
            for domain
            in domain_data["domains"]
        ],

        "actions":
        spec.get(
            "final_actions",
            []
        ),

        "overall_summary":
        spec.get(
            "executive_summary",
            ""
        ),

        "overall_insights":
        spec.get(
            "overall_insights",
            []
        ),

        "overall_recommendations":
        spec.get(
            "overall_recommendations",
            []
        )
    }

    OUTPUT_FILE.write_text(
        json.dumps(
            report,
            indent=2
        ),
        encoding="utf-8"
    )

    print(
        f"Wrote {OUTPUT_FILE}"
    )


if __name__ == "__main__":
    build()
