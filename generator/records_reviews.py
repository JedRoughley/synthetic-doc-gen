"""Record builders for the two review templates (DOC-005 and DOC-006)."""
from datetime import timedelta

from content import OBSERVATION, PLAIN_CLOSE, ACTION, RISK, DECISION, SYSTEMS, VENDORS, make_slots, paragraph, bullet
from reference import SAMPLE_NAMES, gbp

OBJECTIVES = ["Reduce deployment failures", "Deliver the telemetry migration", "Improve on-call handover notes"]
COMPETENCIES = ["Technical delivery", "Collaboration", "Ownership"]
RATINGS = ["Exceeds", "Meets", "Partially meets"]
RISK_CATEGORIES = ["Continuity", "Security", "Commercial", "Data protection"]


def annual_review(rng, as_of, spec):
    employee, manager, hr = rng.sample(SAMPLE_NAMES, 3)
    slots = make_slots(rng, as_of, system=rng.choice(SYSTEMS))
    period_year = as_of.year - 1
    weights = [40, 35, 25]
    evidence = [rng.randint(2, 6) for _ in COMPETENCIES]
    values = {
        "document_title": f"{spec['Document name']}: {employee}",
        "document_reference": f"APR-{period_year}-{rng.randint(1000, 9999)}",
        "period_start": f"{period_year}-01-01",
        "period_end": f"{period_year}-12-31",
        "employee_name": employee,
        "job_title": "Senior Software Engineer",
        "department": "Platform engineering",
        "line_manager_name": manager,
        "prepared_date": as_of.isoformat(),
        "version": "1.0",
        "strengths": paragraph(rng, slots, 3, banks=[OBSERVATION, PLAIN_CLOSE]),
        "development_areas": paragraph(rng, slots, 3, banks=[ACTION, RISK]),
        "overall_rating": rng.choice(["Meets expectations", "Exceeds expectations"]),
        "employee_comments": paragraph(rng, slots, 2, banks=[OBSERVATION, PLAIN_CLOSE]),
        "signoff_employee_name": employee,
        "signoff_employee_date": as_of.isoformat(),
        "signoff_manager_name": manager,
        "signoff_manager_date": as_of.isoformat(),
        "signoff_hr_name": hr,
        "signoff_hr_date": as_of.isoformat(),
    }
    for n, name in enumerate(OBJECTIVES, start=1):
        values[f"objective_{n}_name"] = name
        values[f"objective_{n}_weighting"] = f"{weights[n - 1]}%"
        values[f"objective_{n}_rating"] = rng.choice(RATINGS)
    for n, name in enumerate(COMPETENCIES, start=1):
        values[f"competency_{n}_name"] = name
        values[f"competency_{n}_rating"] = rng.choice(["Strong", "Consistent", "Developing"])
        values[f"competency_{n}_evidence"] = bullet(rng, slots, OBSERVATION)
    extras = {
        "1. Objectives achieved": [
            ("caption", "Table 1: Objective weighting"),
            ("table", ["Objective", "Weighting (%)"], [[name, f"{w}%"] for name, w in zip(OBJECTIVES, weights)]
             + [["Total", "100%"]]),
            ("fig", "chart_1", "Figure 1: Objective weighting for the review period"),
            ("p", paragraph(rng, slots, 2, banks=[OBSERVATION, PLAIN_CLOSE])),
        ],
        "2. Competency ratings": [
            ("fig", "chart_2", "Figure 2: Evidence points recorded for each competency"),
            ("p", paragraph(rng, slots, 2, banks=[OBSERVATION, ACTION])),
        ],
        "3. Strengths": [("p", paragraph(rng, slots, 2, banks=[OBSERVATION, PLAIN_CLOSE]))],
        "4. Development areas": [("p", paragraph(rng, slots, 2, banks=[ACTION, RISK]))],
        "5. Overall rating": [("p", paragraph(rng, slots, 2, banks=[PLAIN_CLOSE, OBSERVATION]))],
        "6. Employee comments": [("p", paragraph(rng, slots, 2, banks=[OBSERVATION, PLAIN_CLOSE]))],
        "7. Sign-off": [("p", "The sign-off record is held by the HR business partner.")],
    }
    charts = {
        "chart_1": {"kind": "bar", "title": "Objective weighting", "ylabel": "Weighting (%)",
                    "categories": ["Objective 1", "Objective 2", "Objective 3"],
                    "series": {"Weighting (%)": weights},
                    "alt": f"Bar chart of the three objective weightings for {employee}, totalling 100 per cent."},
        "chart_2": {"kind": "bar", "title": "Evidence points", "ylabel": "Points",
                    "categories": COMPETENCIES,
                    "series": {"Evidence points": evidence},
                    "alt": f"Bar chart of evidence points recorded for three competencies."},
    }
    return {"values": values, "extras": extras, "charts": charts, "pii": True, "author": manager}


def vendor_review(rng, as_of, spec):
    vendor = rng.choice(VENDORS)
    slots = make_slots(rng, as_of, vendor=vendor, system=rng.choice(SYSTEMS))
    annual_current = [round(rng.uniform(80000, 260000), 2) for _ in range(3)]
    annual_proposed = [round(a * rng.uniform(0.88, 1.02), 2) for a in annual_current]
    targets = [99.9, 100.0]
    achieved = [round(rng.uniform(99.2, 99.97), 2), round(rng.uniform(96, 99.5), 2)]
    contract_value = round(sum(annual_current), 2)
    values = {
        "document_title": f"{spec['Document name']}: {vendor}",
        "document_reference": f"VCR-{as_of.year}-{rng.randint(100, 999)}",
        "vendor_name": vendor,
        "contract_reference": f"CT-{rng.randint(10000, 99999)}",
        "contract_value": gbp(contract_value),
        "renewal_date": (as_of + timedelta(days=rng.randint(60, 200))).isoformat(),
        "prepared_by": "Procurement Analyst",
        "prepared_date": as_of.isoformat(),
        "version": f"1.{rng.randint(0, 3)}",
        "contract_summary": paragraph(rng, slots, 3, banks=[OBSERVATION, PLAIN_CLOSE]),
        "annual_value_current": gbp(annual_current[0]),
        "annual_value_proposed": gbp(annual_proposed[0]),
        "payment_terms_current": "30 days",
        "payment_terms_proposed": "45 days",
        "notice_period_current": "90 days",
        "notice_period_proposed": "120 days",
        "sla_1_name": "Service availability",
        "sla_1_target": f"{targets[0]:.2f}%",
        "sla_1_actual": f"{achieved[0]:.2f}%",
        "sla_2_name": "Incident response time",
        "sla_2_target": "30 minutes",
        "sla_2_actual": f"{rng.randint(12, 44)} minutes",
        "overall_risk_rating": rng.choice(["Low", "Medium", "High"]),
        "risk_1": bullet(rng, slots, RISK),
        "risk_2": bullet(rng, slots, RISK),
        "data_protection_status": rng.choice(["Completed, with no open actions", "Completed, with two minor actions", "Ongoing, due for review next quarter"]),
        "security_status": rng.choice(["Completed, with one open action", "Completed, with no open actions", "Completed, pending a penetration test"]),
        "recommendation": paragraph(rng, slots, 2, banks=[DECISION, PLAIN_CLOSE]),
        "approval_procurement_name": "Recorded in the approval log",
        "approval_procurement_date": as_of.isoformat(),
        "approval_legal_name": "Recorded in the approval log",
        "approval_legal_date": as_of.isoformat(),
    }
    years = ["Year 1", "Year 2", "Year 3"]
    comparison = [[y, gbp(c), gbp(p)] for y, c, p in zip(years, annual_current, annual_proposed)]
    comparison.append(["Total", gbp(round(sum(annual_current), 2)), gbp(round(sum(annual_proposed), 2))])
    extras = {
        "1. Contract summary": [("p", paragraph(rng, slots, 2, banks=[OBSERVATION, PLAIN_CLOSE]))],
        "2. Commercial terms": [
            ("caption", "Table 1: Cost comparison by contract year (£)"),
            ("table", ["Contract year", "Current (£)", "Proposed (£)"], comparison),
            ("p", paragraph(rng, slots, 2, banks=[OBSERVATION, DECISION])),
        ],
        "3. Service levels": [
            ("fig", "chart_1", "Figure 1: Service level targets and achieved levels (%)"),
            ("p", paragraph(rng, slots, 2, banks=[OBSERVATION, RISK])),
        ],
        "4. Risk assessment": [
            ("fig", "chart_2", "Figure 2: Risk scores by category"),
            ("p", paragraph(rng, slots, 2, banks=[RISK, PLAIN_CLOSE])),
        ],
        "5. Compliance": [("p", paragraph(rng, slots, 2, banks=[PLAIN_CLOSE, OBSERVATION]))],
        "6. Recommendation": [("p", paragraph(rng, slots, 2, banks=[DECISION, ACTION]))],
        "7. Approvals": [("p", rng.choice(["Approval decisions are recorded in the approval log, not in this document.", "The approval decisions are held in the contract register and are not repeated here.", "Signed approvals are filed with the contract record for audit purposes."]))],
    }
    charts = {
        "chart_1": {"kind": "bar", "title": "Service levels: target and achieved", "ylabel": "Percent",
                    "categories": ["Availability", "Response time"],
                    "series": {"Target (%)": targets, "Achieved (%)": achieved},
                    "alt": f"Grouped bar chart of target and achieved service levels for {vendor}."},
        "chart_2": {"kind": "bar", "title": "Risk scores", "ylabel": "Score (1 to 5)",
                    "categories": RISK_CATEGORIES,
                    "series": {"Score (1 to 5)": [rng.randint(1, 5) for _ in RISK_CATEGORIES]},
                    "alt": f"Bar chart of risk scores for four categories of the {vendor} contract."},
    }
    return {"values": values, "extras": extras, "charts": charts, "pii": False, "author": values["prepared_by"]}
