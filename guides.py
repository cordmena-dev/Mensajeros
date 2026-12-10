"""Copy per-courier guides from the Asiganaciones sheet into Hoja1 of the daily backup workbook."""

import sys
from datetime import date

from openpyxl import load_workbook

import main

SOURCE_SHEET = "Asiganaciones"
DEST_SHEET = "Hoja1"
GUIA_HEADER = "GUIA"
GUIDE_COLUMN_HEADER = "N° GUIA"
FIRST_GUIDE_ROW = 3
FIRST_DEST_GUIDE_ROW = 4
NUMBER_COLUMN = 1


def _normalize(label):
    """Normalize a courier/header label for comparison: drop spaces, uppercase."""
    return "".join(str(label).split()).upper()


def _is_empty(value):
    return value is None or (isinstance(value, str) and not value.strip())


def _source_blocks(sheet):
    """Map normalized courier label -> GUIA column index, from the row 1 block headers."""
    row1_ranges = {}
    for merged in sheet.merged_cells.ranges:
        if merged.min_row == 1:
            row1_ranges[(merged.min_row, merged.min_col)] = merged
    blocks = {}
    for cell in sheet[1]:
        if _is_empty(cell.value):
            continue
        label = _normalize(cell.value)
        merged = row1_ranges.get((cell.row, cell.column))
        min_col = cell.column
        max_col = merged.max_col if merged else cell.column
        guia_column = None
        for column in range(min_col, max_col + 1):
            header = sheet.cell(row=2, column=column).value
            if not _is_empty(header) and _normalize(header) == GUIA_HEADER:
                guia_column = column
                break
        if guia_column is None:
            raise ValueError(
                f"Sheet {SOURCE_SHEET!r}: courier {cell.value!r} has no "
                f"{GUIA_HEADER!r} header in row 2 of its block "
                f"(columns {min_col}-{max_col})")
        blocks[label] = guia_column
    return blocks


def _destination_blocks(sheet, source_labels):
    """Map normalized courier label -> destination guide column index, from row 2 labels."""
    blocks = {}
    for cell in sheet[2]:
        if _is_empty(cell.value):
            continue
        label = _normalize(cell.value)
        if label not in source_labels:
            continue
        header = sheet.cell(row=3, column=cell.column).value
        if _is_empty(header) or _normalize(header) != _normalize(GUIDE_COLUMN_HEADER):
            raise ValueError(
                f"Sheet {DEST_SHEET!r}: courier {cell.value!r} has no "
                f"{GUIDE_COLUMN_HEADER!r} header in row 3 below its label")
        blocks[label] = cell.column
    return blocks


def _read_guides(sheet, column):
    """Collect the non-empty values of a GUIA column from row 3 down, in order."""
    guides = []
    for row in range(FIRST_GUIDE_ROW, sheet.max_row + 1):
        value = sheet.cell(row=row, column=column).value
        if not _is_empty(value):
            guides.append(value)
    return guides


def _capacity(sheet):
    """Number of contiguously numbered rows in column A starting at row 4."""
    capacity = 0
    expected = 1
    row = FIRST_DEST_GUIDE_ROW
    while sheet.cell(row=row, column=NUMBER_COLUMN).value == expected:
        capacity += 1
        expected += 1
        row += 1
    return capacity


def _clear_column(sheet, column):
    """Clear a guide column from row 4 down to its last non-empty row."""
    last = FIRST_DEST_GUIDE_ROW - 1
    for row in range(FIRST_DEST_GUIDE_ROW, sheet.max_row + 1):
        if not _is_empty(sheet.cell(row=row, column=column).value):
            last = row
    for row in range(FIRST_DEST_GUIDE_ROW, last + 1):
        sheet.cell(row=row, column=column).value = None


def copy_guides(workbook_path=None):
    """Copy each courier's guides from Asiganaciones into Hoja1 of a backup workbook.

    workbook_path=None means today's backup path (same rule as main.backup_path).
    Couriers with zero guides are skipped entirely. Returns a summary dict
    mapping courier label to the number of guides copied.
    """
    if workbook_path is None:
        workbook_path = main.backup_path(date.today())

    workbook = load_workbook(workbook_path)
    try:
        source = workbook[SOURCE_SHEET]
        destination = workbook[DEST_SHEET]
    except KeyError as error:
        raise ValueError(
            f"Workbook {workbook_path!r} is missing sheet {error}") from None

    source_blocks = _source_blocks(source)
    if not source_blocks:
        raise ValueError(
            f"Sheet {SOURCE_SHEET!r}: no courier block headers found in row 1")
    destination_blocks = _destination_blocks(destination, source_blocks)
    capacity = _capacity(destination)

    # Read and validate every courier before touching the destination sheet.
    plan = []
    for label, source_column in source_blocks.items():
        guides = _read_guides(source, source_column)
        if not guides:
            continue  # courier without guides: omit it entirely
        if label not in destination_blocks:
            raise ValueError(
                f"Sheet {DEST_SHEET!r}: no courier block found for {label!r}")
        if len(guides) > capacity:
            raise ValueError(
                f"Courier {label} has {len(guides)} guides but {DEST_SHEET} "
                f"only has {capacity} numbered rows available (column A, rows "
                f"{FIRST_DEST_GUIDE_ROW}-{FIRST_DEST_GUIDE_ROW + capacity - 1})")
        plan.append((label, destination_blocks[label], guides))

    for label, dest_column, courier_guides in plan:
        _clear_column(destination, dest_column)
        for offset, guide in enumerate(courier_guides):
            destination.cell(
                row=FIRST_DEST_GUIDE_ROW + offset,
                column=dest_column).value = guide

    try:
        workbook.save(workbook_path)
    except PermissionError as error:
        raise RuntimeError(
            f"Could not save {workbook_path!r}: the file is open in Excel. "
            "Close it there and run the copy again.") from error

    return {label: len(courier_guides) for label, _, courier_guides in plan}


def _cli():
    """Run copy_guides for today's backup and print a per-courier summary."""
    backup = main.backup_path(date.today())
    try:
        summary = copy_guides(backup)
    except (PermissionError, RuntimeError) as error:
        print(f"Error: {error}", file=sys.stderr)
        raise SystemExit(1) from None
    if not summary:
        print("No courier had guides; nothing was copied.")
        return
    for label, count in summary.items():
        print(f"{label}: {count} guide(s) copied to {DEST_SHEET}.")
    print(f"Saved {backup}")


if __name__ == "__main__":
    _cli()
