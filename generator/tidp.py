"""Load the TIDP workbook, so the generator and the checks read the same metadata."""
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
TIDP_PATH = ROOT / "tidp" / "task_information_delivery_plan.xlsx"


def load_tidp():
    """Return one dict per document type, keyed by the TIDP column headings."""
    sheet = load_workbook(TIDP_PATH)["TIDP"]
    header = [cell.value for cell in sheet[1]]
    specs = []
    for values in sheet.iter_rows(min_row=2, values_only=True):
        spec = dict(zip(header, values))
        spec["Applicable test IDs"] = [t.strip() for t in spec["Applicable test IDs"].split(",")]
        spec["Template path"] = ROOT / spec["Template file"]
        specs.append(spec)
    return specs
