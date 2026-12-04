"""Read the pinned v1 workbooks used by this specialist."""

import json
from collections.abc import Callable
from contextlib import contextmanager
from datetime import date, datetime
from decimal import Decimal
from importlib.resources import files
from io import BytesIO
from zipfile import BadZipFile

from jsonschema import Draft202012Validator
from openpyxl import load_workbook


class WorkbookError(ValueError):
    """The supplied run or a source workbook violates the reporting contract."""


def validators(filename):
    schema = json.loads(files(__package__).joinpath(filename).read_text(encoding="utf-8"), parse_float=Decimal)
    return {key: Draft202012Validator({**schema, "$ref": f"#/$defs/{key}"}) for key in schema["$defs"]}


SHEETS = validators("workbooks.schema.json")
NODES = validators("handoffs.schema.json")
BlobReader = Callable[[str, str], bytes]


def validate(validator, data, location):
    error = next(validator.iter_errors(data), None)
    if error:
        raise WorkbookError(f"{location}: invalid field at {error.json_path}")


def months(window):
    try:
        first = date.fromisoformat(window["from_month"] + "-01")
        last = date.fromisoformat(window["through_month"] + "-01")
    except ValueError as exc:
        raise WorkbookError("Invalid reporting month") from exc
    if last < first:
        raise WorkbookError("Reporting window ends before it starts")
    index = first.year * 12 + first.month - 1
    stop = last.year * 12 + last.month
    return {f"{i // 12:04}-{i % 12 + 1:02}" for i in range(index, stop)}


@contextmanager
def workbook(ref, read_blob):
    source = BytesIO(read_blob(ref["blob"], ref["version_id"]))
    try:
        book = load_workbook(source, read_only=True, data_only=False)
    except (BadZipFile, KeyError, OSError) as exc:
        raise WorkbookError("Invalid XLSX workbook") from exc
    try:
        if set(book.sheetnames) != set(SHEETS):
            raise WorkbookError("Expected Submission, PersonnelCosts and ControlTotals sheets")
        yield book
    finally:
        book.close()


def rows(book, sheet):
    validator = SHEETS[sheet]
    definition = validator.schema["$defs"][sheet]
    worksheet = book[sheet]
    worksheet.reset_dimensions()
    records = iter(worksheet.values)
    header = next(records, ())
    while header and header[-1] is None:
        header = header[:-1]
    if len(header) != len(set(header)) or set(header) != set(definition["properties"]):
        raise WorkbookError(f"{sheet}: expected columns {list(definition['properties'])}")
    for number, cells in enumerate(records, 2):
        if all(value is None for value in cells):
            continue
        if any(value is not None for value in cells[len(header) :]):
            raise WorkbookError(f"{sheet} row {number}: unexpected columns")
        row = dict(zip(header, (cells + (None,) * len(header))[: len(header)], strict=True))
        for key, value in row.items():
            field = definition["properties"][key]
            if field.get("format") == "date":
                if isinstance(value, datetime):
                    value = value.date()
                if isinstance(value, date):
                    value = value.isoformat()
                try:
                    if date.fromisoformat(value).isoformat() != value:
                        raise ValueError
                except (TypeError, ValueError) as exc:
                    raise WorkbookError(f"{sheet} row {number}: invalid {key}") from exc
                row[key] = value
            elif field.get("type") == "number" and type(value) in (float, int):
                row[key] = Decimal(str(value))
        validate(validator, row, f"{sheet} row {number}")
        yield row


def single(book, sheet):
    records = list(rows(book, sheet))
    if len(records) != 1:
        raise WorkbookError(f"{sheet}: expected exactly one record")
    return records[0]


def money(value):
    """Convert exact arithmetic to a JSON number at the output boundary."""
    number = float(value)
    if Decimal(str(number)) != value:
        raise WorkbookError("Currency total exceeds the lossless JSON number range")
    return number
