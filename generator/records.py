"""Dispatch from a TIDP row to the record builder for its template."""
from pathlib import Path

from records_decks import executive_briefing, quarterly_review
from records_reports import monthly_operations, project_status
from records_reviews import annual_review, vendor_review

BUILDERS = {
    "monthly_operations_report.docx": monthly_operations,
    "project_status_report.docx": project_status,
    "executive_briefing.pptx": executive_briefing,
    "quarterly_business_review.pptx": quarterly_review,
    "annual_performance_review.docx": annual_review,
    "vendor_contract_review.docx": vendor_review,
}


def build_record(doc_id, rng, as_of, spec):
    """Build the content for one TIDP row. Rows that share a template share a builder."""
    return BUILDERS[Path(spec["Template file"]).name](rng, as_of, spec)
