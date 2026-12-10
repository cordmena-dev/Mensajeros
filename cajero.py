"""Extract one courier's guide/value rows from Resumen into Hoja1 N:O.

Reads the Resumen sheet built by resumen.py, selects the rows of one exact
Cajero under two exact Conceptos, and copies their Número de Guia and
Ingresos verbatim into Hoja1 below the 'N° GUIA ' / 'VALOR' headers in
columns N:O, clearing the destination block first so re-running is
idempotent:

    python cajero.py [workbook_path]

workbook_path defaults to today's backup, the same rule as main.backup_path.
The Cajero comparison is exact: letter by letter, case and whitespace
included, with no normalization.
"""

import sys
from datetime import date
from decimal import Decimal

from openpyxl import load_workbook

import main
import resumen

RESUMEN_SHEET = resumen.RESUMEN_SHEET
HOJA1_SHEET = "Hoja1"
# Exact strings requested by the user; never normalized before comparison.
CAJERO = "273592682 - AGE 550 Melba Liliana Castro Imbajoa"
CONCEPTOS = ("PAGO_DE_ENVIO_AL_COBRO", "PAGO_DE_ENVIO_CONTRAPAGO")
SOURCE_HEADERS = ("Cajero", "Concepto", "Número de Guia", "Ingresos")
GUIDE_HEADER = "N° GUIA "  # trailing space is part of the real header
VALUE_HEADER = "VALOR"
GUIDE_COLUMN = 14  # N
VALUE_COLUMN = 15  # O
FIRST_DATA_ROW = 4
GUIDE_FORMAT = "0"
# Accounting format taken from the existing O4 of the real workbook; used as
# the fallback when O4 itself has no format.
VALUE_FORMAT = '_-[$$-240A]\\ * #,##0_-;\\-[$$-240A]\\ * #,##0_-;' \
    '_-[$$-240A]\\ * "-"??_-;_-@_-'


def _verify_destination(sheet):
    """Require the exact Hoja1 N3/O3 headers before touching anything."""
    for column, (cell_name, expected) in (
            (GUIDE_COLUMN, ("N3", GUIDE_HEADER)),
            (VALUE_COLUMN, ("O3", VALUE_HEADER))):
        found = sheet.cell(row=3, column=column).value
        if found != expected:
            raise ValueError(
                f"Sheet {HOJA1_SHEET!r} cell {cell_name}: found {found!r}, "
                f"expected {expected!r}")


def _selected_rows(sheet, header_row, columns, workbook_path):
    """(guide, ingresos) tuples of the rows matching Cajero and Conceptos.

    Selection is exact string equality on both columns, source order kept.
    Raises when a selected Ingresos value is not numeric, and when nothing
    matches (listing the Cajero values actually found).
    """
    cajero_column = columns["Cajero"]
    concepto_column = columns["Concepto"]
    guia_column = columns["Número de Guia"]
    ingresos_column = columns["Ingresos"]
    selected = []
    found_cajeros = set()
    for row in range(header_row + 1, sheet.max_row + 1):
        cajero_value = sheet.cell(row=row, column=cajero_column).value
        if resumen._is_empty(cajero_value):
            continue
        found_cajeros.add(cajero_value)
        if cajero_value != CAJERO:
            continue
        if sheet.cell(row=row, column=concepto_column).value not in CONCEPTOS:
            continue
        ingresos = sheet.cell(row=row, column=ingresos_column).value
        if not resumen._is_empty(ingresos) and not isinstance(
                ingresos, (int, float, Decimal)):
            raise ValueError(
                f"Sheet {RESUMEN_SHEET!r} in workbook {workbook_path!r}: "
                f"Ingresos value {ingresos!r} in row {row} of "
                f"{RESUMEN_SHEET} is not numeric")
        selected.append((sheet.cell(row=row, column=guia_column).value,
                         ingresos))
    if not selected:
        listed = ", ".join(
            repr(value) for value in sorted(found_cajeros, key=str))
        raise ValueError(
            f"Sheet {RESUMEN_SHEET!r} in workbook {workbook_path!r}: no rows "
            f"match Cajero {CAJERO!r} with concepts "
            f"{', '.join(CONCEPTOS)}; Cajero values found: {listed or 'none'}")
    return selected


def _clear_block(sheet):
    """Clear the N:O destination block from row 4 down to its last non-empty row."""
    for column in (GUIDE_COLUMN, VALUE_COLUMN):
        last = FIRST_DATA_ROW - 1
        for row in range(FIRST_DATA_ROW, sheet.max_row + 1):
            if not resumen._is_empty(sheet.cell(row=row, column=column).value):
                last = row
        for row in range(FIRST_DATA_ROW, last + 1):
            sheet.cell(row=row, column=column).value = None


def extract_cajero(workbook_path=None):
    """Copy the selected Resumen rows into Hoja1 N4:O of the same workbook.

    workbook_path=None means today's backup path (same rule as main.backup_path).
    The destination block is cleared first, so re-running never duplicates
    rows. Values are copied verbatim. Returns
    {"rows": <int>, "ingresos": <sum of the written values>}.
    """
    if workbook_path is None:
        workbook_path = main.backup_path(date.today())

    try:
        workbook = load_workbook(workbook_path)
    except PermissionError as error:
        raise resumen._excel_lock_error(workbook_path) from error
    for sheet_name in (RESUMEN_SHEET, HOJA1_SHEET):
        if sheet_name not in workbook.sheetnames:
            raise ValueError(
                f"Workbook {workbook_path!r} is missing sheet {sheet_name!r}")
    source = workbook[RESUMEN_SHEET]
    destination = workbook[HOJA1_SHEET]

    _verify_destination(destination)
    header_row, columns = resumen._locate_header_row(source, workbook_path)
    selected = _selected_rows(source, header_row, columns, workbook_path)

    _clear_block(destination)
    value_format = destination.cell(
        row=FIRST_DATA_ROW, column=VALUE_COLUMN).number_format
    if value_format == "General":
        value_format = VALUE_FORMAT
    for offset, (guia, ingresos) in enumerate(selected):
        row = FIRST_DATA_ROW + offset
        guide_cell = destination.cell(row=row, column=GUIDE_COLUMN)
        guide_cell.value = guia
        guide_cell.number_format = GUIDE_FORMAT
        value_cell = destination.cell(row=row, column=VALUE_COLUMN)
        value_cell.value = ingresos
        value_cell.number_format = value_format

    try:
        workbook.save(workbook_path)
    except PermissionError as error:
        raise resumen._excel_lock_error(workbook_path) from error

    total = sum(ingresos for _, ingresos in selected
                if not resumen._is_empty(ingresos))
    return {"rows": len(selected), "ingresos": total}


def _cli():
    """Run extract_cajero for an optional workbook path and print a summary."""
    arguments = sys.argv[1:]
    if arguments:
        backup = arguments[0]
    else:
        backup = main.backup_path(date.today())
    try:
        summary = extract_cajero(backup)
    except (ValueError, RuntimeError, PermissionError,
            FileNotFoundError) as error:
        print(f"Error: {error}", file=sys.stderr)
        raise SystemExit(1) from None
    print(f"{CAJERO}: {summary['rows']} row(s) copied to {HOJA1_SHEET} "
          f"N:O, Ingresos total {summary['ingresos']}")
    print(f"Saved {backup}")


if __name__ == "__main__":
    _cli()
