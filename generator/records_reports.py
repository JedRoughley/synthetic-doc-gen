"""Record builders for the two report templates (DOC-001 and DOC-002)."""
from datetime import timedelta

from content import OBSERVATION, PLAIN_CLOSE, ACTION, RISK, DECISION, REFERENCE, PROJECTS, SYSTEMS, TEAMS, make_slots, paragraph, bullet
from records_common import money_table, month_window, share_table
from reference import gbp

RAG = ["Green", "Amber", "Red"]


def monthly_operations(rng, as_of, spec):
    start, end = month_window(as_of, rng.randint(1, 6))
    system = rng.choice(SYSTEMS)
    slots = make_slots(rng, as_of, system=system, team=rng.choice(TEAMS))
    availability = round(rng.uniform(99.4, 99.99), 2)
    utilisation = [rng.randint(52, 88) for _ in range(4)]
    severities = ["Severity 1", "Severity 2", "Severity 3", "Severity 4"]
    counts = [rng.randint(0, 3), rng.randint(3, 12), rng.randint(8, 24), rng.randint(10, 30)]
    incidents = sum(counts)
    current = [rng.randint(12, 30) for _ in range(4)]
    planned = [c + rng.randint(2, 8) for c in current]
    clusters = ["Cluster A", "Cluster B", "Cluster C", "Cluster D"]
    values = {
        "document_title": f"{spec['Document name']}: {system.title()}",
        "document_reference": f"OPS-{end.isoformat()[:7]}-{system[:3].upper()}",
        "period_start": start.isoformat(),
        "period_end": end.isoformat(),
        "prepared_by": "Operations Manager",
        "prepared_date": as_of.isoformat(),
        "version": f"1.{rng.randint(0, 4)}",
        "summary": paragraph(rng, slots, 3, banks=[OBSERVATION, PLAIN_CLOSE, REFERENCE], refs=[3]),
        "metric_1_name": "Service availability",
        "metric_1_actual": f"{availability:.2f}%",
        "metric_1_target": "99.90%",
        "metric_2_name": "p95 response time",
        "metric_2_actual": f"{rng.randint(150, 260)} ms",
        "metric_2_target": "250 ms",
        "metric_3_name": "Deployments completed",
        "metric_3_actual": str(rng.randint(8, 30)),
        "metric_3_target": "12",
        "incident_count": str(incidents),
        "incident_summary": paragraph(rng, slots, 2, banks=[OBSERVATION, RISK]),
        "capacity_utilisation_pct": f"{sum(utilisation) / len(utilisation):.1f}%",
        "figure_1_image": "",
        "figure_1_caption": "Average weekly utilisation for the reporting period",
        "data_sources": "Monitoring exports, the incident register and the capacity planning workbook.",
    }
    for n in (1, 2):
        values[f"action_{n}_description"] = f"Review {system} alert thresholds and runbook steps"
        values[f"action_{n}_owner"] = rng.choice(["Reliability Lead", "Platform Architect"])
        values[f"action_{n}_due"] = slots["date"] if n == 1 else (as_of.replace(day=28)).isoformat()
    extras = {
        "1. Summary": [("p", paragraph(rng, slots, 3)), ("p", paragraph(rng, slots, 3, banks=[OBSERVATION, PLAIN_CLOSE]))],
        "2. Key metrics": [("p", paragraph(rng, slots, 3, banks=[OBSERVATION, PLAIN_CLOSE]))],
        "3. Incidents": [
            ("caption", "Table 1: Incidents by severity"),
            ("table", ["Severity", "Count", "Share (%)"], share_table(severities, counts)),
            ("p", paragraph(rng, slots, 3, banks=[OBSERVATION, ACTION])),
        ],
        "4. Capacity": [
            ("fig", "chart_2", "Figure 2: Current and planned nodes by cluster"),
            ("p", paragraph(rng, slots, 3, banks=[OBSERVATION, RISK])),
        ],
        "5. Actions": [("p", paragraph(rng, slots, 3, banks=[ACTION, PLAIN_CLOSE]))],
        "Appendix A: Data sources": [("p", paragraph(rng, slots, 2, banks=[PLAIN_CLOSE, OBSERVATION]))],
    }
    charts = {
        "chart_1": {"kind": "line", "title": "Average weekly utilisation", "ylabel": "Utilisation (%)",
                    "categories": [f"Week {i}" for i in range(1, 5)],
                    "series": {"Utilisation (%)": utilisation},
                    "alt": f"Line chart of weekly utilisation for {system}, rising from {utilisation[0]}% to {utilisation[-1]}%."},
        "chart_2": {"kind": "bar", "title": "Nodes by cluster", "ylabel": "Nodes",
                    "categories": clusters,
                    "series": {"Current nodes": current, "Planned nodes": planned},
                    "alt": f"Grouped bar chart comparing current and planned nodes across four clusters for {system}."},
    }
    return {"values": values, "extras": extras, "charts": charts, "pii": False, "author": values["prepared_by"]}


def project_status(rng, as_of, spec):
    project = rng.choice(PROJECTS)
    slots = make_slots(rng, as_of, project=project, team=rng.choice(TEAMS))
    start, end = month_window(as_of, rng.randint(1, 4))
    areas = ["scope", "schedule", "budget", "quality", "resourcing"]
    statuses = {area: rng.choice(RAG) for area in areas}
    remaining = [rng.randint(60, 90)]
    for _ in range(5):
        remaining.append(max(0, remaining[-1] - rng.randint(8, 16)))
    ideal = [round(remaining[0] * (1 - i / 5)) for i in range(6)]
    cost_labels = ["Engineering labour", "Cloud hosting", "Licences", "Contingency"]
    cost_amounts = [round(rng.uniform(20000, 140000), 2) for _ in cost_labels]
    forecast = round(sum(cost_amounts), 2)
    risk_areas = ["Scope", "Schedule", "Budget", "Quality"]
    likelihood = [rng.randint(1, 5) for _ in risk_areas]
    impact = [rng.randint(1, 5) for _ in risk_areas]
    values = {
        "document_title": f"{spec['Document name']}: {project}",
        "document_reference": f"PS-{project[:3].upper()}-{end.isoformat()[:7]}",
        "project_name": f"Project {project}",
        "period_start": start.isoformat(),
        "period_end": end.isoformat(),
        "overall_rag": statuses["schedule"] if "Red" in statuses.values() else "Amber",
        "prepared_by": "Project Manager",
        "prepared_date": as_of.isoformat(),
        "version": f"0.{rng.randint(2, 9)}",
        "summary": paragraph(rng, slots, 3, banks=[OBSERVATION, PLAIN_CLOSE, REFERENCE], refs=[4]),
        "budget_approved": gbp(forecast + round(rng.uniform(5000, 40000), 2)),
        "budget_spent": gbp(round(forecast * rng.uniform(0.4, 0.7), 2)),
        "budget_forecast": gbp(forecast),
        "top_risk": bullet(rng, slots, RISK),
        "top_issue": bullet(rng, slots, OBSERVATION),
        "decision_required": bullet(rng, slots, DECISION),
    }
    for area in areas:
        values[f"rag_{area}"] = statuses[area]
        values[f"rag_{area}_comment"] = bullet(rng, slots, OBSERVATION)
    milestones = ["Design sign-off", "Pilot cutover", "Full migration"]
    for n, name in enumerate(milestones, start=1):
        values[f"milestone_{n}_name"] = name
        values[f"milestone_{n}_due"] = (as_of + timedelta(days=30 * n)).isoformat()
        values[f"milestone_{n}_status"] = ["Complete", "On track", "At risk"][n - 1]
    extras = {
        "1. Overview": [("p", paragraph(rng, slots, 3)), ("p", paragraph(rng, slots, 2, banks=[OBSERVATION, PLAIN_CLOSE]))],
        "2. RAG status": [("p", paragraph(rng, slots, 3, banks=[OBSERVATION, REFERENCE], refs=[4]))],
        "3. Milestones": [
            ("fig", "chart_1", "Figure 1: Remaining story points against the ideal burndown"),
            ("p", paragraph(rng, slots, 3, banks=[OBSERVATION, ACTION])),
        ],
        "4. Budget": [
            ("caption", "Table 1: Forecast cost breakdown (£)"),
            ("table", ["Cost category", "Forecast (£)"], money_table(cost_labels, cost_amounts)),
            ("p", paragraph(rng, slots, 2, banks=[OBSERVATION, PLAIN_CLOSE])),
        ],
        "5. Risks and issues": [
            ("fig", "chart_2", "Figure 2: Likelihood and impact scores by risk area"),
            ("p", paragraph(rng, slots, 3, banks=[RISK, OBSERVATION])),
        ],
        "6. Decisions required": [("p", paragraph(rng, slots, 2, banks=[DECISION, PLAIN_CLOSE]))],
    }
    charts = {
        "chart_1": {"kind": "line", "title": "Burndown", "ylabel": "Story points",
                    "categories": [f"Sprint {i}" for i in range(1, 7)],
                    "series": {"Remaining (points)": remaining, "Ideal (points)": ideal},
                    "alt": f"Burndown chart for {project} with remaining points falling below the ideal line."},
        "chart_2": {"kind": "bar", "title": "Risk scores", "ylabel": "Score (1 to 5)",
                    "categories": risk_areas,
                    "series": {"Likelihood": likelihood, "Impact": impact},
                    "alt": f"Grouped bar chart of likelihood and impact scores for four risk areas on {project}."},
    }
    return {"values": values, "extras": extras, "charts": charts, "pii": False, "author": values["prepared_by"]}
