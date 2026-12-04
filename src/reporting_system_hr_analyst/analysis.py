"""Reconcile payroll postings and prepare the Finance handoff."""

from collections import Counter, defaultdict
from dataclasses import dataclass, field
from decimal import Decimal

from .workbooks import NODES, BlobReader, WorkbookError, money, months, rows, single, validate, workbook


@dataclass
class PersonnelTotals:
    included: Decimal = Decimal(0)
    additional: Decimal = Decimal(0)
    evidence: list[dict] = field(default_factory=list)


@dataclass
class HRAnalysis:
    handoff: dict


def analyze(request: dict, read_blob: BlobReader) -> HRAnalysis:
    """Read the selected blob versions for both windows and reconcile each month."""
    validate(NODES["HRInput"], request, "run input")
    required = months(request["period"]) | months(request["comparison"])
    received = set()
    seen = set()
    groups = defaultdict(PersonnelTotals)
    for ref in request["workbooks"]:
        with workbook(ref, read_blob) as book:
            submission = single(book, "Submission")
            month = submission["period_month"]
            if submission["status"] != "Closed":
                raise WorkbookError("Expected a closed HR submission")
            if month in received or month not in required:
                raise WorkbookError(f"Duplicate or unexpected HR month {month}")
            received.add(month)
            totals = Counter()
            for row in rows(book, "PersonnelCosts"):
                posting = row["posting_id"]
                if posting in seen:
                    raise WorkbookError("PersonnelCosts: duplicate posting ID")
                seen.add(posting)
                if row["posting_date"][:7] != month:
                    raise WorkbookError(f"PersonnelCosts: date outside {month}")
                amount = row["amount_pln"]
                group = groups[month, row["cost_center_id"], row["cost_category"]]
                if row["cost_treatment"] == "IncludedInProduction":
                    group.included += amount
                    totals["included_in_production_pln"] += amount
                else:
                    group.additional += amount
                    totals["additional_personnel_cost_pln"] += amount
                group.evidence.append({**ref, "sheet": "PersonnelCosts", "row_id": posting})
                totals["posting_count"] += 1
                totals["personnel_cost_pln"] += amount
            for key, declared in single(book, "ControlTotals").items():
                if totals[key] != declared:
                    raise WorkbookError(f"ControlTotals: {key} does not reconcile")

    if missing := sorted(required - received):
        raise WorkbookError(f"Missing HR months: {', '.join(missing)}")
    output = [
        {
            "month": month,
            "cost_center_id": center,
            "cost_category": category,
            "personnel_cost_pln": money(group.included + group.additional),
            "included_in_production_pln": money(group.included),
            "additional_personnel_cost_pln": money(group.additional),
            "evidence": sorted(group.evidence, key=lambda source: source["row_id"]),
        }
        for (month, center, category), group in sorted(groups.items())
    ]
    return HRAnalysis({"run_id": request["run_id"], "rows": output})
