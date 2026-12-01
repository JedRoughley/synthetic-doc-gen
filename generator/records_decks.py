"""Record builders for the two presentation templates (DOC-003 and DOC-004)."""
from content import OBSERVATION, PLAIN_CLOSE, ACTION, RISK, DECISION, PROJECTS, TEAMS, make_slots, paragraph, bullet
from records_common import money_table
from reference import gbp


def executive_briefing(rng, as_of, spec):
    project = rng.choice(PROJECTS)
    slots = make_slots(rng, as_of, project=project, team=rng.choice(TEAMS))
    revenue_plan = round(rng.uniform(4_000_000, 9_000_000), 2)
    revenue_actual = round(revenue_plan * rng.uniform(0.92, 1.08), 2)
    actual_months = [rng.randint(300, 420) for _ in range(6)]
    plan_months = [round(v * rng.uniform(0.95, 1.05)) for v in actual_months]
    programmes = ["Platform", "Data", "Security", "Customer"]
    budget = [rng.randint(300, 900) for _ in programmes]
    spent = [round(b * rng.uniform(0.6, 1.05)) for b in budget]
    values = {
        "document_title": f"{spec['Document name']}: {project}",
        "document_reference": f"EB-{as_of.isoformat()[:7]}-{project[:2].upper()}",
        "prepared_by": "Strategy Lead",
        "prepared_date": as_of.isoformat(),
        "purpose": bullet(rng, slots, PLAIN_CLOSE),
        "decision_needed": bullet(rng, slots, DECISION),
        "situation_1": bullet(rng, slots, OBSERVATION),
        "situation_2": bullet(rng, slots, OBSERVATION),
        "situation_3": bullet(rng, slots, ACTION),
        "key_message_1": bullet(rng, slots, OBSERVATION),
        "key_message_2": bullet(rng, slots, OBSERVATION),
        "key_message_3": bullet(rng, slots, PLAIN_CLOSE),
        "revenue_actual": gbp(revenue_actual),
        "revenue_plan": gbp(revenue_plan),
        "operating_margin_pct": f"{rng.uniform(9, 22):.1f}%",
        "financial_note": bullet(rng, slots, PLAIN_CLOSE),
        "risk_1": bullet(rng, slots, RISK),
        "risk_2": bullet(rng, slots, RISK),
        "recommendation": bullet(rng, slots, DECISION),
        "next_step_1": bullet(rng, slots, ACTION),
        "next_step_2": bullet(rng, slots, ACTION),
        "next_step_3": bullet(rng, slots, ACTION),
    }
    for n in range(1, 9):
        values[f"speaker_notes_{n}"] = paragraph(rng, slots, 2)
    cost_labels = programmes
    cost_amounts = [round(s * 1000.0, 2) for s in spent]
    slides = {
        3: [("pic", "chart_1", "Figure 1: Monthly revenue against plan")],
        4: [("pic", "chart_2", "Figure 2: Budget and spend by area (£ thousands)")],
        5: [("table", ["Area", "Cost (£)"], money_table(cost_labels, cost_amounts))],
    }
    charts = {
        "chart_1": {"kind": "line", "title": "Monthly revenue against plan", "ylabel": "£ thousands",
                    "categories": [f"Month {i}" for i in range(1, 7)],
                    "series": {"Actual": actual_months, "Plan": plan_months},
                    "alt": f"Line chart of monthly actual revenue against plan for {project}, both series rising over six months."},
        "chart_2": {"kind": "bar", "title": "Budget and spend by area", "ylabel": "£ thousands",
                    "categories": programmes,
                    "series": {"Budget": budget, "Spend": spent},
                    "alt": f"Grouped bar chart of budget and spend for four areas of {project}."},
    }
    return {"values": values, "extras": {}, "slides": slides, "charts": charts, "pii": False,
            "author": values["prepared_by"]}


def quarterly_review(rng, as_of, spec):
    project = rng.choice(PROJECTS)
    slots = make_slots(rng, as_of, project=project, team=rng.choice(TEAMS))
    # The review covers the last completed quarter, so step back from the current one.
    current_quarter = (as_of.month - 1) // 3 + 1
    quarter = current_quarter - 1 or 4
    year = as_of.year if current_quarter > 1 else as_of.year - 1
    segments = ["Enterprise", "Mid-market", "Public sector", "Small business"]
    retention = [round(rng.uniform(88, 99), 1) for _ in segments]
    bookings = [rng.randint(40, 90) for _ in range(6)]
    plan = [round(b * rng.uniform(0.92, 1.08)) for b in bookings]
    lines = ["Platform licences", "Managed services", "Support contracts"]
    amounts = [round(rng.uniform(300000, 1400000), 2) for _ in lines]
    revenue = round(sum(amounts), 2)
    values = {
        "document_title": f"{spec['Document name']}: {project}",
        "document_reference": f"QBR-{year}-Q{quarter}-{project[:2].upper()}",
        "quarter_label": f"{year} Q{quarter}",
        "prepared_date": as_of.isoformat(),
        "prepared_by": "Finance Business Partner",
        "performance_summary": bullet(rng, slots, OBSERVATION),
        "headline_metric_1": bullet(rng, slots, OBSERVATION),
        "headline_metric_2": bullet(rng, slots, OBSERVATION),
        "customer_count": f"{rng.randint(800, 9800):,}",
        "customer_retention_pct": f"{retention[0]:.1f}%",
        "nps_score": str(rng.randint(30, 60)),
        "on_time_delivery_pct": f"{rng.uniform(95, 99.5):.1f}%",
        "incident_count": str(rng.randint(4, 20)),
        "capacity_note": bullet(rng, slots, OBSERVATION),
        "revenue_actual": gbp(revenue),
        "revenue_plan": gbp(round(revenue * rng.uniform(0.94, 1.06), 2)),
        "gross_margin_pct": f"{rng.uniform(30, 48):.1f}%",
        "financial_commentary": bullet(rng, slots, PLAIN_CLOSE),
        "priority_1": bullet(rng, slots, ACTION),
        "priority_2": bullet(rng, slots, ACTION),
        "priority_3": bullet(rng, slots, RISK),
        "decision_1": bullet(rng, slots, DECISION),
        "decision_2": bullet(rng, slots, DECISION),
    }
    for n in range(1, 9):
        values[f"speaker_notes_{n}"] = paragraph(rng, slots, 2)
    slides = {
        3: [("pic", "chart_1", "Figure 1: Monthly bookings against plan")],
        4: [("pic", "chart_2", "Figure 2: Customer retention by segment (%)")],
        6: [("table", ["Business line", "Revenue (£)"], money_table(lines, amounts))],
    }
    charts = {
        "chart_1": {"kind": "line", "title": "Monthly bookings", "ylabel": "Bookings (£ thousands)",
                    "categories": [f"Month {i}" for i in range(1, 7)],
                    "series": {"Bookings": bookings, "Plan": plan},
                    "alt": f"Line chart of monthly bookings against plan for {project} across six months."},
        "chart_2": {"kind": "bar", "title": "Retention by segment", "ylabel": "Retention (%)",
                    "categories": segments,
                    "series": {"Retention (%)": retention},
                    "alt": f"Bar chart of customer retention percentages for four segments of {project}."},
    }
    return {"values": values, "extras": {}, "slides": slides, "charts": charts, "pii": False,
            "author": values["prepared_by"]}
