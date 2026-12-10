import argparse
import csv
import json
import math
import os
import re
import sys
import tempfile
from contextlib import contextmanager
from pathlib import Path
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException

SHEET = "Supplier Data"
MAX_ROWS = 1_048_576
MAX_COLUMNS = 16_384
EXCEL_ESCAPE = re.compile(r"_x[0-9A-Fa-f]{4}_")
XML_INVALID = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]")


def read_config(path):
    config = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(config, dict) or config.keys() - {"protected_columns", "numeric_columns"}:
        raise ValueError("Config must be an object with protected_columns and optional numeric_columns.")
    protected = config.get("protected_columns")
    numeric = config.get("numeric_columns", [])
    for key, names in (("protected_columns", protected), ("numeric_columns", numeric)):
        if not isinstance(names, list) or any(not isinstance(name, str) or not name for name in names):
            raise ValueError(f"{key} must be an array of nonempty header names.")
        if len(names) != len(set(names)):
            raise ValueError(f"{key} contains duplicate header names.")
    if not protected:
        raise ValueError("protected_columns must name at least one column.")
    if set(protected) & set(numeric):
        raise ValueError("Protected and numeric columns must be distinct.")
    return set(protected), set(numeric)


def validate_headers(headers, required_columns):
    if not headers or not all(headers) or len(headers) != len(set(headers)):
        raise ValueError("CSV must have a header row with nonempty, unique column names.")
    if len(headers) > MAX_COLUMNS:
        raise ValueError(f"CSV exceeds Excel's {MAX_COLUMNS} column limit.")
    missing = required_columns - set(headers)
    if missing:
        raise ValueError(f"Configured columns missing from CSV: {', '.join(sorted(missing))}.")


def validate_record(row_number, row, headers):
    if row_number > MAX_ROWS:
        raise ValueError(f"CSV exceeds Excel's {MAX_ROWS} row limit.")
    if len(row) != len(headers):
        raise ValueError(f"CSV record {row_number} has {len(row)} fields, expected {len(headers)}.")


def read_csv_for_conversion(path, required_columns):
    with path.open(encoding="utf-8-sig", newline="") as source:
        reader = csv.reader(source, strict=True)
        headers = next(reader, [])
        validate_headers(headers, required_columns)
        rows = []
        for row_number, row in enumerate(reader, 2):
            validate_record(row_number, row, headers)
            rows.append(row)
    return headers, rows


def set_text(cell, value):
    if len(value.encode("utf-16-le")) // 2 > 32767 or XML_INVALID.search(value):
        raise ValueError(f"Cell {cell.coordinate} contains text Excel cannot store.")
    if EXCEL_ESCAPE.search(value):
        raise ValueError(f"Cell {cell.coordinate} contains an Excel escape sequence such as _x0041_.")
    cell.value = value
    cell.data_type = "s"


def write_workbook(path, headers, rows, protected, numeric):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = SHEET
    sheet.freeze_panes = "A2"
    protected_fill = PatternFill("solid", fgColor="176158")
    other_fill = PatternFill("solid", fgColor="23374B")
    header_font = Font(color="FFFFFF", bold=True)
    text_alignment = Alignment(horizontal="left")
    for column, header in enumerate(headers, 1):
        cell = sheet.cell(1, column)
        set_text(cell, header)
        cell.fill = protected_fill if header in protected else other_fill
        cell.font = header_font
        longest = max((len(row[column - 1]) for row in rows), default=0)
        sheet.column_dimensions[cell.column_letter].width = min(48, max(14, longest + 3, len(header) + 3))
    for row_number, row in enumerate(rows, 2):
        for column, (header, value) in enumerate(zip(headers, row), 1):
            cell = sheet.cell(row_number, column)
            if header not in numeric:
                cell.number_format = "@"
                if header in protected:
                    cell.alignment = text_alignment
                set_text(cell, value)
            elif value != "":
                try:
                    number = float(value)
                    if not math.isfinite(number):
                        raise ValueError
                except ValueError:
                    raise ValueError(f"Cell {cell.coordinate} ({header}) requires a finite number.") from None
                cell.value = number
    workbook.save(path)


def mismatch(row, column, header, expected, actual_type, actual, checked, reason):
    return {
        "status": "FAIL",
        "checked": checked,
        "row": row,
        "column": get_column_letter(column),
        "header": header,
        "cell": f"{get_column_letter(column)}{row}",
        "expected": expected,
        "actual": actual,
        "actual_type": actual_type,
        "reason": reason,
    }


def verify_workbook(path, csv_path, protected, numeric):
    workbook = load_workbook(path, data_only=False, keep_links=False)
    try:
        if SHEET not in workbook.sheetnames:
            return {"status": "FAIL", "checked": 0, "reason": f"Missing worksheet {SHEET!r}."}
        with csv_path.open(encoding="utf-8-sig", newline="") as source:
            reference = csv.reader(source, strict=True)
            return compare_sheet(workbook[SHEET], reference, protected, numeric)
    finally:
        workbook.close()


def compare_sheet(sheet, reference, protected, numeric):
    headers = next(reference, [])
    validate_headers(headers, protected | numeric)
    protected_columns = [(column, header) for column, header in enumerate(headers, 1) if header in protected]
    checked = 0
    for column, header in protected_columns:
        cell = sheet.cell(1, column)
        if cell.data_type != "s" or cell.value != header:
            return mismatch(1, column, header, header, cell.data_type, cell.value, checked, "Protected header differs.")
    first_column, first_header = protected_columns[0]
    last_row = sheet.max_row
    row_number = 1
    for row_number, row in enumerate(reference, 2):
        validate_record(row_number, row, headers)
        if row_number > last_row:
            return mismatch(row_number, first_column, first_header, row[first_column - 1], "missing",
                            None, checked, "Workbook row is missing.")
        for column, header in protected_columns:
            expected = row[column - 1]
            cell = sheet.cell(row_number, column)
            blank = expected == "" and cell.value is None
            text_matches = cell.data_type == "s" and cell.value == expected
            if not (blank or text_matches):
                return mismatch(row_number, column, header, expected, cell.data_type, cell.value,
                                checked, "Protected value or cell type differs.")
            checked += 1
    if last_row > row_number:
        cell = sheet.cell(row_number + 1, first_column)
        return mismatch(row_number + 1, first_column, first_header, None, cell.data_type, cell.value,
                        checked, "Workbook contains an extra row.")
    return {"status": "PASS", "checked": checked, "rows": row_number - 1}


@contextmanager
def staged_file(path):
    with tempfile.NamedTemporaryFile(dir=path.parent, suffix=path.suffix, delete=False) as temp:
        staged = Path(temp.name)
    try:
        yield staged
    finally:
        staged.unlink(missing_ok=True)


def validate_paths(args, workbook):
    outputs = [workbook] if args.command == "convert" else []
    if args.report is not None:
        outputs.append(args.report)
    for output in outputs:
        for other in (args.csv, args.config, workbook, args.report):
            if other is None or other is output:
                continue
            if output.resolve() == other.resolve() or (
                output.exists() and other.exists() and output.samefile(other)
            ):
                raise ValueError(f"Input and output paths must be distinct: {output} and {other}.")
    if workbook.suffix.lower() != ".xlsx":
        raise ValueError("Workbook path must end in .xlsx.")


def parse_args(argv):
    parser = argparse.ArgumentParser(description="Convert supplier CSVs and verify protected Excel cells.")
    commands = parser.add_subparsers(dest="command", required=True)
    for name in ("convert", "verify"):
        command = commands.add_parser(name)
        command.add_argument("csv", type=Path)
        command.add_argument("--config", type=Path, required=True)
        command.add_argument("--report", type=Path, help="Also save the JSON verification report to this file.")
        option = "--output" if name == "convert" else "--workbook"
        command.add_argument(option, dest="workbook", type=Path, required=True)
    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    paths_validated = False
    try:
        validate_paths(args, args.workbook)
        paths_validated = True
        protected, numeric = read_config(args.config)
        if args.command == "convert":
            headers, rows = read_csv_for_conversion(args.csv, protected | numeric)
            with staged_file(args.workbook) as staged:
                write_workbook(staged, headers, rows, protected, numeric)
                report = verify_workbook(staged, args.csv, protected, numeric)
                if report["status"] == "PASS":
                    os.replace(staged, args.workbook)
        else:
            report = verify_workbook(args.workbook, args.csv, protected, numeric)
    except (OSError, ValueError, SyntaxError, csv.Error, BadZipFile, InvalidFileException, KeyError) as error:
        report = {"status": "ERROR", "reason": str(error)}

    report.update(sheet=SHEET, csv=str(args.csv), workbook=str(args.workbook))
    rendered = json.dumps(report, indent=2, default=str)
    if paths_validated and args.report is not None:
        try:
            with staged_file(args.report) as staged:
                staged.write_text(rendered + "\n", encoding="utf-8")
                os.replace(staged, args.report)
        except OSError as error:
            print(rendered)
            print(f"Could not save report: {error}", file=sys.stderr)
            return 2
    print(rendered)
    return {"PASS": 0, "FAIL": 1, "ERROR": 2}[report["status"]]


if __name__ == "__main__":
    sys.exit(main())
