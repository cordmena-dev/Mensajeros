"""Build a Resumen sheet from the Sheet1 movements report of a backup workbook.

Reads the pasted "Detallado Movimientos" report in Sheet1, locates its header
row by content, copies every movement row (rows with a Número de Guia) into a
new Resumen sheet inside the same workbook, and prints a short summary when
run as a script:

    python resumen.py [workbook_path]

workbook_path defaults to today's backup, the same rule as main.backup_path.
Sheet1 and every other pre-existing sheet are left untouched.
"""

import sys
from datetime import date
from decimal import Decimal

from openpyxl import load_workbook

import main

REPORT_SHEET = "Sheet1"
RESUMEN_SHEET = "Resumen"
# Destination column order chosen by the user: money together, observations
# last. Columns are located in the source by exact header-name match, so this
# order is also how the six values are looked up per source row.
HEADERS = ("Cajero", "Concepto", "Número de Guia", "Ingresos", "Egresos",
           "Observaciones")
TOTAL_HEADERS = ("Ingresos", "Egresos")


def _is_empty(value):
    return value is None or (isinstance(value, str) and not value.strip())


def _locate_header_row(sheet, workbook_path):
    """Find the report header row and map each header to its column index.

    The header row is identified by content: the first row containing the
    most of the four exact header strings. Columns are resolved by exact
    header-name match within that row, never by a hardcoded letter.
    """
    best_row = None
    best_columns = {}
    best_count = 0
    for row_cells in sheet.iter_rows():
        values = [cell.value for cell in row_cells]
        columns = {}
        for header in HEADERS:
            if header in values:
                columns[header] = values.index(header) + 1
        if len(columns) > best_count:
            best_row, best_columns, best_count = (
                row_cells[0].row, columns, len(columns))
        if best_count == len(HEADERS):
            break
    if best_row is None:
        raise ValueError(
            f"Sheet {REPORT_SHEET!r} in workbook {workbook_path!r}: none of "
            f"the headers {', '.join(HEADERS)} were found")
    missing = [header for header in HEADERS if header not in best_columns]
    if missing:
        raise ValueError(
            f"Sheet {REPORT_SHEET!r} in workbook {workbook_path!r}: header "
            f"row {best_row} is missing {', '.join(missing)} "
            f"(found {best_count} of {len(HEADERS)} headers)")
    return best_row, best_columns


def _excel_lock_error(workbook_path):
    """Actionable error for a workbook locked by Excel, open or save time."""
    return RuntimeError(
        f"Could not open or save {workbook_path!r}: the file is open in "
        "Excel. Close it there and run the build again.")


def _movement_rows(sheet, header_row, columns):
    """Rows after the header row whose Número de Guia cell is non-empty."""
    guia_column = columns["Número de Guia"]
    rows = []
    for row in range(header_row + 1, sheet.max_row + 1):
        if not _is_empty(sheet.cell(row=row, column=guia_column).value):
            rows.append(row)
    return rows


def build_resumen(workbook_path=None):
    """Copy the Sheet1 movements into a Resumen sheet of the same workbook.

    workbook_path=None means today's backup path (same rule as main.backup_path).
    Movement rows keep their source order and values verbatim, including rows
    whose Tipo is Egreso. An existing Resumen sheet is replaced, so re-running
    is idempotent. Returns {"rows": <int>, "ingresos": <sum>, "egresos": <sum>}.
    """
    if workbook_path is None:
        workbook_path = main.backup_path(date.today())

    try:
        workbook = load_workbook(workbook_path)
    except PermissionError as error:
        raise _excel_lock_error(workbook_path) from error
    if REPORT_SHEET not in workbook.sheetnames:
        raise ValueError(
            f"Workbook {workbook_path!r} is missing sheet {REPORT_SHEET!r}")
    sheet = workbook[REPORT_SHEET]

    header_row, columns = _locate_header_row(sheet, workbook_path)
    movement_rows = _movement_rows(sheet, header_row, columns)
    if not movement_rows:
        raise ValueError(
            f"Sheet {REPORT_SHEET!r} in workbook {workbook_path!r}: no "
            f"movement rows with a Número de Guia were found under the "
            f"header row {header_row}")

    data = []
    totals = dict.fromkeys(TOTAL_HEADERS, 0)
    for source_row in movement_rows:
        values = [sheet.cell(row=source_row, column=columns[header]).value
                  for header in HEADERS]
        data.append(values)
        for header in TOTAL_HEADERS:
            value = values[HEADERS.index(header)]
            if _is_empty(value):
                continue
            if not isinstance(value, (int, float, Decimal)):
                raise ValueError(
                    f"Sheet {REPORT_SHEET!r} in workbook {workbook_path!r}: "
                    f"{header} value {value!r} in row {source_row} of "
                    f"{REPORT_SHEET} is not numeric")
            totals[header] += value

    if RESUMEN_SHEET in workbook.sheetnames:
        workbook.remove(workbook[RESUMEN_SHEET])
    resumen_sheet = workbook.create_sheet(RESUMEN_SHEET)
    resumen_sheet.append(HEADERS)
    for source_row, values in zip(movement_rows, data):
        resumen_sheet.append(values)
        for header in HEADERS:
            # Copy each source cell's own number format: the money columns
            # keep their accounting format, Observaciones stays General.
            resumen_sheet.cell(
                row=resumen_sheet.max_row,
                column=HEADERS.index(header) + 1).number_format = (
                    sheet.cell(row=source_row,
                               column=columns[header]).number_format)
    resumen_sheet.freeze_panes = "A2"

    try:
        workbook.save(workbook_path)
    except PermissionError as error:
        raise _excel_lock_error(workbook_path) from error

    return {"rows": len(data), "ingresos": totals["Ingresos"],
            "egresos": totals["Egresos"]}


def _cli():
    """Run build_resumen for an optional workbook path and print a summary."""
    arguments = sys.argv[1:]
    if arguments:
        backup = arguments[0]
    else:
        backup = main.backup_path(date.today())
    try:
        summary = build_resumen(backup)
    except (ValueError, RuntimeError, PermissionError,
            FileNotFoundError) as error:
        print(f"Error: {error}", file=sys.stderr)
        raise SystemExit(1) from None
    print(f"Resumen: {summary['rows']} row(s), "
          f"Ingresos total {summary['ingresos']}, "
          f"Egresos total {summary['egresos']}")
    print(f"Saved {backup}")


if __name__ == "__main__":
    _cli()
