import json
import os
from decimal import Decimal
from io import BytesIO
from pathlib import Path

import pytest
from openpyxl import load_workbook

from reporting_system_hr_analyst import WorkbookError, analyze
from reporting_system_hr_analyst.workbooks import NODES

CONTRACT = Path(os.environ.get("RS_CONTRACT_DIR", ".reference/contracts/hr/v1"))
EXAMPLE = CONTRACT / "fixtures/HR-2026-06-example.xlsx"
TEMPLATE = CONTRACT / "fixtures/HR-monthly-template.xlsx"
REF = {"blob": "hr/2026-06.xlsx", "version_id": "v3"}
WINDOW = {"from_month": "2026-06", "through_month": "2026-06"}


def request():
    return {"run_id": "rs-15", "department": "HR", "workbooks": [REF], "period": WINDOW, "comparison": WINDOW}


def edited(source, changes=(), edit=None):
    book = load_workbook(source)
    for sheet, address, value in changes:
        book[sheet][address] = value
    if edit:
        edit(book)
    content = BytesIO()
    book.save(content)
    book.close()
    return content.getvalue()


def handoff(data, run=None):
    return analyze(run or request(), lambda name, version: data).handoff


def test_example_against_frozen_handoff():
    reads = []

    def read(name, version):
        reads.append((name, version))
        return EXAMPLE.read_bytes()

    result = analyze(request(), read).handoff
    assert reads == [(REF["blob"], REF["version_id"])]
    NODES["HROutput"].validate(json.loads(json.dumps(result), parse_float=Decimal))
    assert result["run_id"] == "rs-15"
    assert [
        (
            r["cost_center_id"],
            r["cost_category"],
            r["personnel_cost_pln"],
            r["included_in_production_pln"],
            r["additional_personnel_cost_pln"],
        )
        for r in result["rows"]
    ] == [
        ("CC-FACTORY", "Salary", 2500, 2500, 0),
        ("CC-OFFICE", "Benefits", 150.25, 0, 150.25),
        ("CC-OFFICE", "Salary", 1500, 0, 1500),
    ]
    assert result["rows"][1]["evidence"] == [
        {**REF, "sheet": "PersonnelCosts", "row_id": "HR-2606-003"},
        {**REF, "sheet": "PersonnelCosts", "row_id": "HR-2606-004"},
    ]


def test_empty_closed_comparison_and_immutable_reads():
    previous = {"blob": "hr/2026-05.xlsx", "version_id": "v1"}
    empty = edited(TEMPLATE, [("Submission", "B2", "2026-05"), ("Submission", "E2", "Closed")])
    sources = {(previous["blob"], "v1"): empty, (REF["blob"], "v3"): EXAMPLE.read_bytes()}
    run = {
        **request(),
        "comparison": {"from_month": "2026-05", "through_month": "2026-06"},
        "workbooks": [REF, previous],
    }
    result = analyze(run, lambda *ref: sources[ref]).handoff
    assert result == handoff(EXAMPLE.read_bytes())
    run["workbooks"].reverse()
    assert analyze(run, lambda *ref: sources[ref]).handoff == result


@pytest.mark.parametrize(
    ("sheet", "cell", "value", "error"),
    [
        ("Submission", "E2", "Draft", "closed"),
        ("Submission", "F2", "EUR", "Submission"),
        ("Submission", "D2", 0, "Submission"),
        ("Submission", "A2", "Sales", "Submission"),
        ("PersonnelCosts", "A3", "HR-2606-001", "duplicate posting"),
        ("PersonnelCosts", "B2", "2026-05-01", "date outside"),
        ("PersonnelCosts", "B2", "2026-06-31", "invalid posting_date"),
        ("PersonnelCosts", "C2", "Alice Example", "PersonnelCosts"),
        ("PersonnelCosts", "D2", "Travel", "PersonnelCosts"),
        ("PersonnelCosts", "E2", "Unsure", "PersonnelCosts"),
        ("PersonnelCosts", "F2", 1.005, "PersonnelCosts"),
        ("PersonnelCosts", "F2", "=100+50", "PersonnelCosts"),
        ("PersonnelCosts", "G1", "employee_name", "expected columns"),
        ("PersonnelCosts", "G3", "Alice Example", "unexpected columns"),
        ("ControlTotals", "A2", 3, "posting_count"),
        ("ControlTotals", "B2", 4000, "personnel_cost_pln"),
        ("ControlTotals", "C2", 0, "included_in_production_pln"),
        ("ControlTotals", "D2", 0, "additional_personnel_cost_pln"),
    ],
)
def test_bad_submission_fails_without_exposing_values(sheet, cell, value, error):
    with pytest.raises(WorkbookError, match=error) as failure:
        handoff(edited(EXAMPLE, [(sheet, cell, value)]))
    assert "Alice Example" not in str(failure.value)


@pytest.mark.parametrize(
    ("changes", "error"),
    [
        ({"comparison": {"from_month": "2026-05", "through_month": "2026-05"}}, "Missing HR months"),
        ({"period": {"from_month": "2026-07", "through_month": "2026-06"}}, "ends before"),
        ({"workbooks": [REF, {**REF, "version_id": "v4"}]}, "Duplicate or unexpected"),
        ({"workbooks": [{"blob": REF["blob"]}]}, "run input"),
    ],
)
def test_invalid_run(changes, error):
    with pytest.raises(WorkbookError, match=error):
        handoff(EXAMPLE.read_bytes(), {**request(), **changes})


def test_repeated_posting_in_distinct_months():
    changes = [("Submission", "B2", "2026-05"), *(("PersonnelCosts", f"B{i}", "2026-05-31") for i in range(2, 6))]
    earlier = edited(EXAMPLE, changes)
    prior = {"blob": "hr/prior.xlsx", "version_id": "v1"}
    run = {**request(), "workbooks": [REF, prior], "comparison": {"from_month": "2026-05", "through_month": "2026-05"}}
    with pytest.raises(WorkbookError, match="duplicate posting"):
        analyze(run, lambda name, version: earlier if version == "v1" else EXAMPLE.read_bytes())


def test_native_and_iso_dates_and_source_order_are_equivalent():
    def reverse_benefits(book):
        sheet = book["PersonnelCosts"]
        for col in range(1, 7):
            a, b = sheet.cell(4, col), sheet.cell(5, col)
            a.value, b.value = b.value, a.value

    assert handoff(edited(EXAMPLE, [("PersonnelCosts", "B2", "2026-06-30")], reverse_benefits)) == handoff(
        EXAMPLE.read_bytes()
    )


def test_reject_unknown_sheets_and_invalid_xlsx():
    with pytest.raises(WorkbookError, match="sheets"):
        handoff(edited(EXAMPLE, edit=lambda book: book.create_sheet("Employees")))
    with pytest.raises(WorkbookError, match="XLSX"):
        handoff(b"invalid")
