"""Tests for cajero.extract_cajero: extracting one courier's rows from Resumen.

Every test builds its fixture in a temp directory by copying
control-mensajeros-base.xlsx and synthesizing a Resumen sheet; the real
files under respaldos/ are never touched.
"""

import contextlib
import hashlib
import io
import os
import shutil
import stat
import sys
import tempfile
import unittest
from unittest import mock

from openpyxl import load_workbook

import cajero
import resumen

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BASE_WORKBOOK = os.path.join(REPO_ROOT, "control-mensajeros-base.xlsx")

RESUMEN_SHEET = "Resumen"
HOJA1_SHEET = "Hoja1"
GUIDE_COLUMN = 14  # N
VALUE_COLUMN = 15  # O
VALUE_FORMAT = cajero.VALUE_FORMAT

# The base template already carries the expected destination layout:
# N3='N° GUIA ' (trailing space), O3='VALOR', O4 with the accounting format.

# Real-report look-alikes (verified against control-mensajeros-dic-10):
TARGET = cajero.CAJERO
UPPER_TWIN = "273592681 - AGE 550 MELBA LILIANA CASTRO IMBAJOA "
ID_TWIN = "273592684 - AGE 550 MELBA LILIANA CASTRO IMBAJOA "
CASE_TWIN = "273592682 - AGE 550 MELBA LILIANA CASTRO IMBAJOA"  # same ID, upper
TRAILING_TWIN = TARGET + " "  # same ID, extra trailing space
NEQUI_CONCEPTS = ("Consignación a Nequi",
                  "Consignacion aut. pago canales Nequi")

# Column layout of the real Resumen sheet (verified against
# control-mensajeros-dic-10); fixture-only, the script never uses letters.
RESUMEN_COLUMNS = {
    "Cajero": "A", "Concepto": "H", "Número de Guia": "V",
    "Ingresos": "AB", "Egresos": "AC", "Observaciones": "T",
}


def movement(cajero_name, concepto, guia, ingresos):
    """One Resumen data row with all six columns (two are irrelevant here)."""
    return {"Cajero": cajero_name, "Concepto": concepto,
            "Número de Guia": guia, "Ingresos": ingresos,
            "Egresos": 0, "Observaciones": None}


def scenario_movements():
    """Rows mixing the target courier with every twin and the Nequi concepts.

    Target selection must be exactly the four PAGO rows, in source order.
    """
    return [
        movement(UPPER_TWIN, "PAGO_DE_ENVIO_AL_COBRO", 900, 31000),
        movement(TARGET, "PAGO_DE_ENVIO_AL_COBRO", 101, 31000),
        movement(TARGET, "Consignación a Nequi", 102, 89900),
        movement(CASE_TWIN, "PAGO_DE_ENVIO_AL_COBRO", 901, 31000),
        movement(TARGET, "PAGO_DE_ENVIO_CONTRAPAGO", 103, 124900),
        movement(TARGET, "PAGO_DE_ENVIO_CONTRAPAGO", 104, 124900),
        movement(TRAILING_TWIN, "PAGO_DE_ENVIO_AL_COBRO", 902, 31000),
        movement(TARGET, "PAGO_DE_ENVIO_AL_COBRO", 105, 31000),
        movement(TARGET, NEQUI_CONCEPTS[1], 106, 50000),
        movement(ID_TWIN, "PAGO_DE_ENVIO_AL_COBRO", 903, 31000),
    ]


def write_resumen(path, *, header_row=1, columns=None, movements=None,
                  prelude=()):
    """Create (or replace) a synthetic Resumen sheet in the workbook."""
    columns = columns if columns is not None else dict(RESUMEN_COLUMNS)
    movements = scenario_movements() if movements is None else movements
    workbook = load_workbook(path)
    if RESUMEN_SHEET in workbook.sheetnames:
        workbook.remove(workbook[RESUMEN_SHEET])
    sheet = workbook.create_sheet(RESUMEN_SHEET)
    for coord, value in (prelude or {}).items():
        sheet[coord] = value
    for header, letter in columns.items():
        sheet[f"{letter}{header_row}"] = header
    for offset, movement_row in enumerate(movements):
        row = header_row + 1 + offset
        for header, letter in columns.items():
            sheet[f"{letter}{row}"] = movement_row[header]
    workbook.save(path)


def write_hoja1_block(path, *, n3=None, o3=None, planted=None):
    """Optionally override the destination headers or plant stale data."""
    workbook = load_workbook(path)
    sheet = workbook[HOJA1_SHEET]
    if n3 is not None:
        sheet["N3"] = n3
    if o3 is not None:
        sheet["O3"] = o3
    for coord, value in (planted or {}).items():
        sheet[coord] = value
    workbook.save(path)


def read_block(path, last_row=20):
    """List the Hoja1 N:O data rows (from row 4) as value tuples."""
    sheet = load_workbook(path)[HOJA1_SHEET]
    return [
        (sheet.cell(row=row, column=GUIDE_COLUMN).value,
         sheet.cell(row=row, column=VALUE_COLUMN).value)
        for row in range(4, last_row + 1)
    ]


class ExtractCajeroTests(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.tmpdir, True)
        self.path = os.path.join(self.tmpdir, "backup.xlsx")
        shutil.copy2(BASE_WORKBOOK, self.path)

    def write_default(self, **kwargs):
        write_resumen(self.path, **kwargs)

    def file_digest(self):
        with open(self.path, "rb") as handle:
            return hashlib.sha256(handle.read()).hexdigest()

    def snapshot(self, skip_hoja1_columns=(GUIDE_COLUMN, VALUE_COLUMN)):
        """Map every cell outside the destination block to (value, format)."""
        workbook = load_workbook(self.path)
        data = {}
        for sheet in workbook.worksheets:
            skipped = (set(skip_hoja1_columns)
                       if sheet.title == HOJA1_SHEET else set())
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.column in skipped:
                        continue
                    data[(sheet.title, cell.coordinate)] = (
                        cell.value, cell.number_format)
        return data

    def test_target_courier_rows_written_in_source_order(self):
        self.write_default()
        result = cajero.extract_cajero(self.path)
        expected = [(101, 31000), (103, 124900), (104, 124900), (105, 31000)]
        self.assertEqual(result["rows"], 4)
        self.assertEqual(result["ingresos"], 311800)
        block = read_block(self.path)
        self.assertEqual(block[:4], expected)
        self.assertEqual(block[4:], [(None, None)] * (len(block) - 4))

    def test_lookalike_cajeros_are_not_selected(self):
        self.write_default()
        cajero.extract_cajero(self.path)
        guides = [guide for guide, _ in read_block(self.path, 10)]
        for twin_guide in (900, 901, 902, 903):
            self.assertNotIn(twin_guide, guides)

    def test_nequi_concepts_of_target_are_not_selected(self):
        self.write_default()
        cajero.extract_cajero(self.path)
        guides = [guide for guide, _ in read_block(self.path, 10)]
        self.assertNotIn(102, guides)
        self.assertNotIn(106, guides)

    def test_rerun_is_idempotent_and_clears_stale_block(self):
        self.write_default()
        write_hoja1_block(self.path, planted={"N4": 777, "O40": 999})
        cajero.extract_cajero(self.path)
        cajero.extract_cajero(self.path)
        block = read_block(self.path, 45)
        self.assertEqual(block[:4],
                         [(101, 31000), (103, 124900), (104, 124900),
                          (105, 31000)])
        self.assertEqual(block[4:], [(None, None)] * (len(block) - 4))

    def test_wrong_destination_header_raises_valueerror(self):
        self.write_default()
        for coord, wrong in (("N3", "N° GUIA"), ("O3", "VALOR ")):
            write_hoja1_block(self.path, n3=cajero.GUIDE_HEADER,
                              o3=cajero.VALUE_HEADER)
            write_hoja1_block(self.path, **{coord.lower(): wrong})
            digest_before = self.file_digest()
            with self.assertRaises(ValueError) as context:
                cajero.extract_cajero(self.path)
            message = str(context.exception)
            self.assertIn(coord, message)
            self.assertIn(repr(wrong), message)
            self.assertIn(repr(cajero.GUIDE_HEADER if coord == "N3"
                               else cajero.VALUE_HEADER), message)
            self.assertEqual(self.file_digest(), digest_before)

    def test_missing_resumen_sheet_raises_valueerror_naming_it(self):
        with self.assertRaises(ValueError) as context:
            cajero.extract_cajero(self.path)
        message = str(context.exception)
        self.assertIn("Resumen", message)
        self.assertIn(self.path.replace("\\", "\\\\"), message)

    def test_missing_source_header_raises_valueerror_naming_it(self):
        for header in cajero.SOURCE_HEADERS:
            columns = dict(RESUMEN_COLUMNS)
            del columns[header]
            self.write_default(columns=columns)
            with self.assertRaises(ValueError) as context:
                cajero.extract_cajero(self.path)
            self.assertIn(header, str(context.exception))

    def test_zero_matches_lists_the_cajeros_found(self):
        self.write_default(movements=[
            movement(UPPER_TWIN, "PAGO_DE_ENVIO_AL_COBRO", 900, 31000),
            movement(ID_TWIN, "PAGO_DE_ENVIO_CONTRAPAGO", 903, 124900),
        ])
        with self.assertRaises(ValueError) as context:
            cajero.extract_cajero(self.path)
        message = str(context.exception)
        self.assertIn(UPPER_TWIN, message)
        self.assertIn(ID_TWIN, message)
        self.assertIn(cajero.CAJERO, message)

    def test_non_numeric_ingresos_in_selected_row_raises_and_leaves_file_intact(
            self):
        self.write_default(movements=[
            movement(TARGET, "PAGO_DE_ENVIO_AL_COBRO", 101, 31000),
            movement(TARGET, "PAGO_DE_ENVIO_AL_COBRO", 102, "31,000"),
        ])
        digest_before = self.file_digest()
        with self.assertRaises(ValueError) as context:
            cajero.extract_cajero(self.path)
        message = str(context.exception)
        self.assertIn("Ingresos", message)
        self.assertIn(RESUMEN_SHEET, message)
        # source row: Resumen header row 1 + second movement = row 3
        self.assertIn("3", message)
        self.assertIn("31,000", message)
        self.assertEqual(self.file_digest(), digest_before)

    def test_formats_applied_to_written_guide_and_value_cells(self):
        self.write_default()
        cajero.extract_cajero(self.path)
        sheet = load_workbook(self.path)[HOJA1_SHEET]
        for row in range(4, 8):
            self.assertEqual(
                sheet.cell(row=row, column=GUIDE_COLUMN).number_format, "0")
            self.assertEqual(
                sheet.cell(row=row, column=VALUE_COLUMN).number_format,
                VALUE_FORMAT)

    def test_everything_outside_n4o_is_untouched(self):
        self.write_default()
        before = self.snapshot()
        cajero.extract_cajero(self.path)
        self.assertEqual(self.snapshot(), before)

    def test_load_permission_error_becomes_excel_lock_runtimeerror(self):
        self.write_default()
        digest_before = self.file_digest()
        with mock.patch.object(cajero, "load_workbook",
                               side_effect=PermissionError(
                                   13, "Permission denied")):
            with self.assertRaises(RuntimeError) as context:
                cajero.extract_cajero(self.path)
        message = str(context.exception)
        self.assertIn("Excel", message)
        self.assertIn("backup.xlsx", message)
        self.assertEqual(self.file_digest(), digest_before)

    def test_save_permission_error_os_level_readonly_becomes_runtimeerror(self):
        self.write_default()
        digest_before = self.file_digest()
        os.chmod(self.path, stat.S_IREAD)
        self.addCleanup(os.chmod, self.path, stat.S_IWRITE | stat.S_IREAD)
        with self.assertRaises(RuntimeError) as context:
            cajero.extract_cajero(self.path)
        self.assertIn("Excel", str(context.exception))
        self.assertEqual(self.file_digest(), digest_before)

    def test_cli_prints_row_count_and_total(self):
        self.write_default()
        stdout = io.StringIO()
        with mock.patch.object(sys, "argv", ["cajero.py", self.path]):
            with contextlib.redirect_stdout(stdout):
                cajero._cli()
        output = stdout.getvalue()
        self.assertIn("4 row(s)", output)
        self.assertIn("311800", output)
        self.assertIn(f"Saved {self.path}", output)

    def test_cli_zero_matches_exits_non_zero_without_traceback(self):
        self.write_default(movements=[
            movement(UPPER_TWIN, "PAGO_DE_ENVIO_AL_COBRO", 900, 31000)])
        stderr = io.StringIO()
        with mock.patch.object(sys, "argv", ["cajero.py", self.path]):
            with contextlib.redirect_stderr(stderr):
                with self.assertRaises(SystemExit) as context:
                    cajero._cli()
        self.assertEqual(context.exception.code, 1)
        output = stderr.getvalue()
        self.assertIn("Cajero", output)
        self.assertNotIn("Traceback", output)
        self.assertEqual(len(output.strip().splitlines()), 1)


if __name__ == "__main__":
    sys.path.insert(0, REPO_ROOT)
    unittest.main()
