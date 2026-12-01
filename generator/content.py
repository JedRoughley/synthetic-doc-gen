"""Sentence banks and topic lists for the synthetic engineering documents.

Sentences are kept short and plain so the readability check (T15) passes on
normal text. Every word used here is part of the project vocabulary, which the
spell check (T12) accepts.
"""
import re
from datetime import timedelta

from reference import flesch

SYSTEMS = [
    "payments gateway", "identity service", "telemetry pipeline", "order ledger",
    "edge cache tier", "batch scheduler", "document store", "search index",
    "notification relay", "billing engine", "build farm", "data lake ingestion",
]
TEAMS = [
    "Platform team", "Reliability team", "Data engineering team", "Mobile team",
    "Security engineering team", "Infrastructure team",
]
PROJECTS = ["Atlas", "Beacon", "Cobalt", "Dynamo", "Ember", "Foundry", "Granite", "Harbour"]
VENDORS = [
    "Brightwater Cloud Ltd", "Halden Networks Ltd", "Quarry Data Systems Ltd",
    "Tallis Hosting Ltd", "Meridian Storage Ltd",
]
ROLES = [
    "Operations Manager", "Project Manager", "Finance Business Partner", "Strategy Lead",
    "Procurement Analyst", "Head of Engineering", "Reliability Lead", "Platform Architect",
]

OBSERVATION = [
    "The {system} handled {count} requests per second at peak.",
    "Average latency on the {system} fell to {ms} milliseconds after the change.",
    "The {team} reviewed {count} alerts raised against the {system}.",
    "Error rates on the {system} stayed below {errpct} percent for most of the period.",
    "Spare capacity on the {system} was {pct} percent at the busiest hour.",
    "Most manual steps on the {system} are now automated.",
    "The {system} recovered within {ms} seconds during the planned failover test.",
    "Ownership of the {system} moved to the {team} in the second week.",
    "Storage use on the {system} grew by {pct} percent over the period.",
    "Dependency checks on the {system} now run on every change.",
    "Two releases touched the {system} without any customer impact.",
    "Two releases touched the {system} without any customer impact.",
    "The rollback path for the {system} was exercised once and worked as designed.",
    "Queue depth on the {system} peaked at {count} messages during the batch window.",
    "The {team} traced most slow requests on the {system} to one database query.",
    "A cache warm-up step was added to the {system} before the morning peak.",
    "Failed jobs on the {system} fell from {count} to a handful after the retry change.",
    "The {system} passed its disaster recovery rehearsal within the agreed window.",
    "Log volume from the {system} rose by {pct} percent, mostly from debug output.",
    "Two configuration drifts were found on the {system} and corrected the same day.",
    "The {team} moved the {system} onto the new monitoring agent without downtime.",
    "Connection pools on the {system} were resized after the spike in February traffic.",
    "Certificates for the {system} were renewed early, with no service impact.",
]
ACTION = [
    "The {team} will update the {system} runbook by {date}.",
    "The {team} will add a dashboard for the {system} before {date}.",
    "Owners for the {system} follow-up are named in the action table.",
    "The {team} will repeat the load test on the {system} in the next period.",
    "A review of the {system} alert thresholds is due on {date}.",
    "The {team} will close the open items on the {system} by {date}.",
    "The {team} will test the {system} failover path again before {date}.",
    "Capacity limits for the {system} will be reviewed with finance by {date}.",
    "Training on the new {system} alerts is booked for {date}.",
    "The {team} will publish the {system} cost report by {date}.",
    "The {team} will retire the old {system} job schedule by {date}.",
]
RISK = [
    "There is a risk that {vendor} delays delivery of the new storage tier.",
    "A shortage of skilled engineers could slow the {project} work.",
    "Growth on the {system} may exceed the current budget forecast.",
    "The {system} depends on a single certificate authority, which is a known weakness.",
    "Limited test capacity could hide defects until late in the {project} schedule.",
    "A late change to the {vendor} contract could move the {project} milestone.",
    "Key knowledge of the {system} sits with two people, which is a single point of failure.",
    "Certificate expiry on the {system} would cause an outage if the renewal step failed.",
    "The {vendor} support queue is longer than agreed, which slows incident response.",
]
DECISION = [
    "The steering group is asked to confirm the revised scope for {project}.",
    "Approval is needed to fund the second phase of the {system} upgrade.",
    "The steering group should agree the new target date for {project}.",
    "The steering group is asked to accept the revised budget for the {system} work.",
    "A decision is needed on whether to extend the {vendor} contract for one year.",
]
REFERENCE = [
    "Section {ref} gives the detail behind these figures.",
    "The figures in Section {ref} support this conclusion.",
    "Section {ref} lists the supporting evidence.",
]
PLAIN_CLOSE = [
    "No further action is needed on this point this period.",
    "The position will be reviewed again at the next meeting.",
    "Results are consistent with the previous period.",
    "The team is comfortable with the current position and the trend.",
    "This item stays open until the evidence is reviewed by the owner.",
    "Figures are taken from the system of record and have not been adjusted.",
    "Nothing in this period changes the overall plan for the work.",
]

BANKS = [OBSERVATION, ACTION, RISK, DECISION, REFERENCE, PLAIN_CLOSE]

# Words used in captions, chart labels and table headings, which are not in the sentence banks.
EXTRA_VOCABULARY = [
    "burndown", "cutover", "labour", "licences", "contingency", "hosting", "utilisation",
    "nodes", "cluster", "severity", "likelihood", "impact", "score", "scores", "area", "areas",
    "bookings", "retention", "segment", "segments", "availability", "response", "minutes",
    "remaining", "ideal", "points", "sprint", "weighting", "objective", "objectives",
    "competency", "competencies", "evidence", "rating", "ratings", "contract", "renewal",
    "vendor", "notice", "payment", "terms", "proposed", "current", "actual", "target",
    "monitoring", "exports", "register", "workbook", "planning", "margin", "gross", "operating",
    "revenue", "plan", "forecast", "approved", "spend", "budget", "milestone", "milestones",
    "steering", "sign", "off", "employee", "manager", "signoff", "tier", "lake", "ingestion",
]


def make_slots(rng, as_of, system=None, team=None, project=None, vendor=None):
    """Return the slot values shared by the sentences of one document."""
    return {
        "system": system or rng.choice(SYSTEMS),
        "team": team or rng.choice(TEAMS),
        "project": project or rng.choice(PROJECTS),
        "vendor": vendor or rng.choice(VENDORS),
        "count": f"{rng.randint(800, 9800):,}",
        "pct": f"{rng.randint(2, 98)}.{rng.randint(0, 9)}",
        "errpct": f"{rng.uniform(0.2, 2.5):.1f}",
        "ms": str(rng.randint(40, 480)),
        "date": (as_of + timedelta(days=rng.randint(10, 60))).isoformat(),
    }


def sentence(rng, bank, slots, ref=None):
    """Pick a sentence from a bank, avoiding one already used in this document."""
    seen = slots.setdefault("_seen", set())
    for _ in range(12):
        template = rng.choice(bank)
        if "{ref}" in template:
            template = template.replace("{ref}", str(ref if ref is not None else 1))
        text = template.format(**slots)
        if text not in seen:
            break
    seen.add(text)
    return text


def paragraph(rng, slots, count=3, banks=None, refs=None):
    """Build a body paragraph from distinct sentences across the given banks.

    A paragraph of 40 words or more is redrawn if it reads below the readability
    threshold (T15), so the generator meets the same rule the checks apply.
    """
    banks = banks or [OBSERVATION, ACTION, RISK, PLAIN_CLOSE]
    for _ in range(8):
        picked = []
        for _ in range(count):
            bank = rng.choice(banks)
            text = sentence(rng, bank, slots, ref=rng.choice(refs) if refs and bank is REFERENCE else None)
            if text not in picked:
                picked.append(text)
        result = " ".join(picked)
        if len(result.split()) < 40 or flesch(result) >= 48:
            break
    return result


def bullet(rng, slots, bank=None):
    return sentence(rng, bank or OBSERVATION, slots)


def vocabulary():
    """Every lower-case word the generator can write, for the spell check (T12)."""
    words = set(EXTRA_VOCABULARY)
    sources = [SYSTEMS, TEAMS, PROJECTS, VENDORS, ROLES] + BANKS
    for source in sources:
        for item in source:
            words.update(re.findall(r"[A-Za-z]+", item.lower()))
    return words
