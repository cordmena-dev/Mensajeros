"""Tests for resumen.build_resumen: building the Resumen sheet from Sheet1.

Every test builds its fixture in a temp directory by copying
control-mensajeros-base.xlsx and synthesizing a Sheet1 movements report;
the real files under respaldos/ are never touched.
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

import resumen

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BASE_WORKBOOK = os.path.join(REPO_ROOT, "control-mensajeros-base.xlsx")

REPORT_SHEET = "Sheet1"
RESUMEN_SHEET = "Resumen"
HEADERS = ("Cajero", "Concepto", "Número de Guia", "Ingresos", "Egresos",
           "Observaciones")
INGRESOS_FORMAT = '[$-10409]#,##0;\\(#,##0\\)'

# Column layout of the real report (verified against control-mensajeros-dic-10).
DEFAULT_COLUMNS = {
    "Cajero": "A",
    "Concepto": "H",
    "Observaciones": "T",
    "Número de Guia": "V",
    "Ingresos": "AB",
    "Egresos": "AC",
}


def default_movements():
    return [
        {"Cajero": "Ana ", "Concepto": "Venta mostrador",
         "Número de Guia": 101, "Ingresos": 1500.5, "Egresos": 0,
         "Observaciones": "Pago en efectivo "},
        {"Cajero": "Beto", "Concepto": "Venta online",
         "Número de Guia": 102, "Ingresos": 250, "Egresos": 300,
         "Observaciones": None},
        {"Cajero": "Caro", "Concepto": "Venta telefono",
         "Número de Guia": 103, "Ingresos": 0, "Egresos": 50,
         "Observaciones": "Cliente nuevo"},
    ]


def write_report(path, *, header_row=11, columns=None, movements=None,
                 footers=(), extras=None, number_format=INGRESOS_FORMAT,
                 prelude=()):
    """Create (or replace) a synthetic Sheet1 movements report in the workbook.

    columns maps each exact header string to its column letter; movements is a
    list of {header: value} dicts written below the header row; footers is a
    list of {coord: value} dicts written after the movements; extras maps
    movement offset -> {coord: value} for unrelated columns (e.g. Tipo).
    """
    columns = columns if columns is not None else dict(DEFAULT_COLUMNS)
    movements = default_movements() if movements is None else movements
    workbook = load_workbook(path)
    if REPORT_SHEET in workbook.sheetnames:
        workbook.remove(workbook[REPORT_SHEET])
    sheet = workbook.create_sheet(REPORT_SHEET)
    for coord, value in (prelude or {}).items():
        sheet[coord] = value
    for header, letter in columns.items():
        sheet[f"{letter}{header_row}"] = header
    for offset, movement in enumerate(movements):
        row = header_row + 1 + offset
        for header, letter in columns.items():
            cell = sheet[f"{letter}{row}"]
            cell.value = movement[header]
            if header in ("Ingresos", "Egresos") and number_format:
                cell.number_format = number_format
        for coord, value in (extras or {}).get(offset, {}).items():
            sheet[coord] = value
    for coord, value in footers:
        sheet[coord] = value
    workbook.save(path)


def read_resumen(path):
    """List the Resumen data rows (below the header) as value lists."""
    sheet = load_workbook(path)[RESUMEN_SHEET]
    return [list(row) for row in sheet.iter_rows(min_row=2, values_only=True)]


class BuildResumenTests(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.tmpdir, True)
        self.path = os.path.join(self.tmpdir, "backup.xlsx")
        shutil.copy2(BASE_WORKBOOK, self.path)

    def write_default_report(self, **kwargs):
        write_report(self.path, **kwargs)

    def file_digest(self):
        with open(self.path, "rb") as handle:
            return hashlib.sha256(handle.read()).hexdigest()

    def snapshot(self):
        """Map every cell of every sheet except Resumen to (value, format)."""
        workbook = load_workbook(self.path)
        data = {}
        for sheet in workbook.worksheets:
            if sheet.title == RESUMEN_SHEET:
                continue
            for row in sheet.iter_rows():
                for cell in row:
                    data[(sheet.title, cell.coordinate)] = (
                        cell.value, cell.number_format)
        return data

    def resumen_headers(self):
        sheet = load_workbook(self.path)[RESUMEN_SHEET]
        return [sheet.cell(row=1, column=column).value
                for column in range(1, len(HEADERS) + 1)]

    def test_resumen_header_row_is_exact_six_headers_in_order(self):
        self.write_default_report()
        resumen.build_resumen(self.path)
        self.assertEqual(self.resumen_headers(), list(HEADERS))
        rows = read_resumen(self.path)
        self.assertEqual(len(rows), 3)
        for row in rows:
            self.assertEqual(len(row), 6)
        first = default_movements()[0]
        self.assertEqual(
            rows[0], [first[header] for header in HEADERS])

    def test_values_copied_verbatim_in_source_order(self):
        movements = [
            {"Cajero": "Ana ", "Concepto": "Venta mostrador",
             "Número de Guia": 101, "Ingresos": 1500.5, "Egresos": 0,
             "Observaciones": "Pago en efectivo "},
            {"Cajero": "Beto", "Concepto": " Reembolso",
             "Número de Guia": 102, "Ingresos": 250, "Egresos": 300,
             "Observaciones": "Nota urgente"},
        ]
        write_report(self.path, movements=movements)
        result = resumen.build_resumen(self.path)
        self.assertEqual(result["rows"], 2)
        self.assertEqual(result["ingresos"], 1750.5)
        self.assertEqual(result["egresos"], 300)
        rows = read_resumen(self.path)
        self.assertEqual(rows[0], list(movements[0].values()))
        self.assertIsInstance(rows[0][0], str)
        self.assertTrue(rows[0][0].endswith(" "))
        self.assertIsInstance(rows[0][2], int)
        self.assertEqual(rows[1], list(movements[1].values()))
        self.assertTrue(rows[1][5].endswith("e"))

    def test_empty_observaciones_stays_empty_not_none_string(self):
        self.write_default_report()
        resumen.build_resumen(self.path)
        rows = read_resumen(self.path)
        self.assertIsNone(rows[1][5])
        self.assertEqual(rows[0][5], "Pago en efectivo ")
        self.assertEqual(rows[2][5], "Cliente nuevo")

    def test_egresos_copied_verbatim_and_formatted_in_its_column_only(self):
        self.write_default_report()
        result = resumen.build_resumen(self.path)
        self.assertEqual(result["egresos"], 350)
        rows = read_resumen(self.path)
        self.assertEqual([row[4] for row in rows], [0, 300, 50])
        self.assertIsInstance(rows[1][4], int)
        sheet = load_workbook(self.path)[RESUMEN_SHEET]
        for row in range(2, 5):
            self.assertEqual(
                sheet.cell(row=row, column=5).number_format, INGRESOS_FORMAT)
        self.assertEqual(sheet["E1"].number_format, "General")
        self.assertEqual(sheet["F2"].number_format, "General")

    def test_footer_rows_without_guia_are_dropped(self):
        footers = [("AD230", "Total Ingresos"), ("AD231", "Total Egresos"),
                   ("AD232", "Saldo Total")]
        self.write_default_report(footers=footers)
        result = resumen.build_resumen(self.path)
        self.assertEqual(result["rows"], 3)
        rows = read_resumen(self.path)
        self.assertEqual(len(rows), 3)
        flattened = [value for row in rows for value in row]
        for _, label in footers:
            self.assertNotIn(label, flattened)

    def test_egreso_tipo_rows_are_kept_and_counted(self):
        extras = {0: {"C12": "Egreso"}, 2: {"C14": "Egreso"}}
        self.write_default_report(extras=extras)
        result = resumen.build_resumen(self.path)
        self.assertEqual(result["rows"], 3)
        rows = read_resumen(self.path)
        self.assertEqual([row[2] for row in rows], [101, 102, 103])

    def test_header_row_found_by_content_not_by_position(self):
        prelude = {
            "B1": "Basura", "D2": "otra basura",
            "B3": "Cajero",  # decoy: only one of the six headers
        }
        columns = {"Cajero": "B", "Concepto": "D", "Observaciones": "F",
                   "Número de Guia": "H", "Ingresos": "J", "Egresos": "M"}
        write_report(self.path, header_row=5, columns=columns, prelude=prelude)
        result = resumen.build_resumen(self.path)
        self.assertEqual(result["rows"], 3)
        rows = read_resumen(self.path)
        first = default_movements()[0]
        self.assertEqual(rows[0], [first[header] for header in HEADERS])
        self.assertEqual(rows[2][2], 103)
        self.assertEqual(self.resumen_headers(), list(HEADERS))

    def test_missing_sheet1_raises_error_naming_it(self):
        with self.assertRaises(ValueError) as context:
            resumen.build_resumen(self.path)
        message = str(context.exception)
        self.assertIn("Sheet1", message)
        self.assertIn(self.path.replace("\\", "\\\\"), message)

    def test_missing_observaciones_header_raises_error_naming_it(self):
        columns = dict(DEFAULT_COLUMNS)
        del columns["Observaciones"]
        write_report(self.path, columns=columns)
        with self.assertRaises(ValueError) as context:
            resumen.build_resumen(self.path)
        self.assertIn("Observaciones", str(context.exception))

    def test_missing_egresos_header_raises_error_naming_it(self):
        columns = dict(DEFAULT_COLUMNS)
        del columns["Egresos"]
        write_report(self.path, columns=columns)
        with self.assertRaises(ValueError) as context:
            resumen.build_resumen(self.path)
        self.assertIn("Egresos", str(context.exception))

    def test_missing_header_raises_error_naming_it(self):
        columns = dict(DEFAULT_COLUMNS)
        del columns["Concepto"]
        write_report(self.path, columns=columns)
        with self.assertRaises(ValueError) as context:
            resumen.build_resumen(self.path)
        self.assertIn("Concepto", str(context.exception))

    def test_no_movement_rows_raises_error(self):
        write_report(self.path, movements=[])
        with self.assertRaises(ValueError) as context:
            resumen.build_resumen(self.path)
        message = str(context.exception)
        self.assertIn("movement", message)
        self.assertIn("Número de Guia", message)

    def test_rerun_replaces_resumen_idempotently(self):
        self.write_default_report()
        resumen.build_resumen(self.path)
        self.write_default_report(
            movements=default_movements()[:2], footers=[("AD214", "Saldo")])
        resumen.build_resumen(self.path)
        workbook = load_workbook(self.path)
        self.assertEqual(
            [sheet.title for sheet in workbook.worksheets].count(
                RESUMEN_SHEET), 1)
        rows = read_resumen(self.path)
        self.assertEqual(len(rows), 2)
        self.assertEqual([row[2] for row in rows], [101, 102])

    def test_older_four_column_resumen_is_replaced_by_six_column_one(self):
        self.write_default_report()
        workbook = load_workbook(self.path)
        stale = workbook.create_sheet(RESUMEN_SHEET)
        for column, header in enumerate(
                ("Cajero", "Concepto", "Número de Guia", "Ingresos"), 1):
            stale.cell(row=1, column=column).value = header
        stale["A2"] = "VIEJO"
        stale["D2"] = 999
        workbook.save(self.path)
        before = self.snapshot()
        resumen.build_resumen(self.path)
        workbook = load_workbook(self.path)
        self.assertEqual(
            [sheet.title for sheet in workbook.worksheets].count(
                RESUMEN_SHEET), 1)
        self.assertEqual(self.resumen_headers(), list(HEADERS))
        rows = read_resumen(self.path)
        self.assertEqual(len(rows), 3)
        for row in rows:
            self.assertEqual(len(row), 6)
        self.assertNotIn("VIEJO", [value for row in rows for value in row])
        self.assertEqual(self.snapshot(), before)

    def test_everything_outside_resumen_is_untouched(self):
        self.write_default_report(extras={1: {"C13": "Egreso"}})
        before = self.snapshot()
        resumen.build_resumen(self.path)
        after = self.snapshot()
        self.assertEqual(before, after)

    def test_ingresos_and_egresos_number_format_applied_to_data_cells(self):
        self.write_default_report()
        resumen.build_resumen(self.path)
        sheet = load_workbook(self.path)[RESUMEN_SHEET]
        for row in range(2, 5):
            self.assertEqual(
                sheet.cell(row=row, column=4).number_format, INGRESOS_FORMAT)
            self.assertEqual(
                sheet.cell(row=row, column=5).number_format, INGRESOS_FORMAT)
        self.assertEqual(sheet["D1"].number_format, "General")
        self.assertEqual(sheet["E1"].number_format, "General")

    def test_text_ingresos_raises_valueerror_and_leaves_file_intact(self):
        movements = [
            {"Cajero": "Ana", "Concepto": "Venta", "Número de Guia": 101,
             "Ingresos": 100, "Egresos": 0, "Observaciones": None},
            {"Cajero": "Beto", "Concepto": "Venta", "Número de Guia": 102,
             "Ingresos": "1.500", "Egresos": 0, "Observaciones": None},
        ]
        write_report(self.path, movements=movements)
        digest_before = self.file_digest()
        with self.assertRaises(ValueError) as context:
            resumen.build_resumen(self.path)
        message = str(context.exception)
        self.assertIn("Ingresos", message)
        self.assertIn("Sheet1", message)
        self.assertIn("13", message)  # source row of the offending cell
        self.assertIn("1.500", message)
        self.assertEqual(self.file_digest(), digest_before)

    def test_text_egresos_raises_valueerror_and_leaves_file_intact(self):
        movements = [
            {"Cajero": "Ana", "Concepto": "Venta", "Número de Guia": 101,
             "Ingresos": 100, "Egresos": 0, "Observaciones": None},
            {"Cajero": "Beto", "Concepto": "Venta", "Número de Guia": 102,
             "Ingresos": 100, "Egresos": "40,50", "Observaciones": None},
        ]
        write_report(self.path, movements=movements)
        digest_before = self.file_digest()
        with self.assertRaises(ValueError) as context:
            resumen.build_resumen(self.path)
        message = str(context.exception)
        self.assertIn("Egresos", message)
        self.assertIn("Sheet1", message)
        self.assertIn("13", message)
        self.assertIn("40,50", message)
        self.assertEqual(self.file_digest(), digest_before)

    def test_cli_text_ingresos_exits_non_zero_without_traceback(self):
        movements = [
            {"Cajero": "Ana", "Concepto": "Venta", "Número de Guia": 101,
             "Ingresos": "N/A", "Egresos": 0, "Observaciones": None},
        ]
        write_report(self.path, movements=movements)
        stderr = io.StringIO()
        with mock.patch.object(sys, "argv", ["resumen.py", self.path]):
            with contextlib.redirect_stderr(stderr):
                with self.assertRaises(SystemExit) as context:
                    resumen._cli()
        self.assertEqual(context.exception.code, 1)
        output = stderr.getvalue()
        self.assertIn("Ingresos", output)
        self.assertIn("N/A", output)
        self.assertNotIn("Traceback", output)

    def test_cli_nonexistent_path_exits_non_zero_without_traceback(self):
        missing = os.path.join(self.tmpdir, "no-such.xlsx")
        stderr = io.StringIO()
        with mock.patch.object(sys, "argv", ["resumen.py", missing]):
            with contextlib.redirect_stderr(stderr):
                with self.assertRaises(SystemExit) as context:
                    resumen._cli()
        self.assertEqual(context.exception.code, 1)
        output = stderr.getvalue()
        self.assertIn("no-such.xlsx", output)
        self.assertNotIn("Traceback", output)

    def test_cli_prints_row_count_and_both_totals(self):
        self.write_default_report()
        stdout = io.StringIO()
        with mock.patch.object(sys, "argv", ["resumen.py", self.path]):
            with contextlib.redirect_stdout(stdout):
                resumen._cli()
        output = stdout.getvalue()
        self.assertIn("3 row(s)", output)
        self.assertIn("Ingresos total 1750.5", output)
        self.assertIn("Egresos total 350", output)
        self.assertIn(f"Saved {self.path}", output)

    def test_zero_and_text_guia_values_are_kept_empty_guia_dropped(self):
        movements = [
            {"Cajero": "A", "Concepto": "V", "Número de Guia": 0,
             "Ingresos": 10, "Egresos": 0, "Observaciones": None},
            {"Cajero": "B", "Concepto": "V", "Número de Guia": "ABC-001",
             "Ingresos": 20, "Egresos": 0, "Observaciones": None},
            {"Cajero": "C", "Concepto": "V", "Número de Guia": "0",
             "Ingresos": 30, "Egresos": 0, "Observaciones": None},
            {"Cajero": "D", "Concepto": "V", "Número de Guia": None,
             "Ingresos": 40, "Egresos": 0, "Observaciones": None},
            {"Cajero": "E", "Concepto": "V", "Número de Guia": "",
             "Ingresos": 50, "Egresos": 0, "Observaciones": None},
        ]
        write_report(self.path, movements=movements)
        result = resumen.build_resumen(self.path)
        self.assertEqual(result["rows"], 3)
        self.assertEqual(result["ingresos"], 60)
        self.assertEqual(result["egresos"], 0)
        rows = read_resumen(self.path)
        self.assertEqual([row[2] for row in rows], [0, "ABC-001", "0"])
        self.assertIsInstance(rows[2][2], str)

    def test_preexisting_resumen_at_first_position_is_replaced_in_place(self):
        self.write_default_report()
        workbook = load_workbook(self.path)
        junk = workbook.create_sheet(RESUMEN_SHEET, 0)
        junk["A1"] = "VIEJO"
        junk["A2"] = 999
        workbook.save(self.path)
        self.assertEqual(load_workbook(self.path).sheetnames[0], RESUMEN_SHEET)
        before = self.snapshot()
        resumen.build_resumen(self.path)
        workbook = load_workbook(self.path)
        self.assertEqual(
            [sheet.title for sheet in workbook.worksheets].count(
                RESUMEN_SHEET), 1)
        self.assertEqual(self.resumen_headers(), list(HEADERS))
        rows = read_resumen(self.path)
        self.assertEqual(len(rows), 3)
        first = default_movements()[0]
        self.assertEqual(rows[0], [first[header] for header in HEADERS])
        self.assertEqual(self.snapshot(), before)

    def test_os_level_readonly_file_raises_runtimeerror_and_leaves_file_intact(
            self):
        self.write_default_report()
        digest_before = self.file_digest()
        os.chmod(self.path, stat.S_IREAD)
        self.addCleanup(os.chmod, self.path, stat.S_IWRITE | stat.S_IREAD)
        with self.assertRaises(RuntimeError) as context:
            resumen.build_resumen(self.path)
        self.assertIn("Excel", str(context.exception))
        self.assertEqual(self.file_digest(), digest_before)

    def test_ingresos_format_on_every_data_cell(self):
        movements = [
            {"Cajero": f"C{i}", "Concepto": "Venta", "Número de Guia": 100 + i,
             "Ingresos": i * 100.5, "Egresos": 0, "Observaciones": None}
            for i in range(1, 6)
        ]
        write_report(self.path, movements=movements)
        resumen.build_resumen(self.path)
        sheet = load_workbook(self.path)[RESUMEN_SHEET]
        for row in range(2, 2 + len(movements)):
            self.assertEqual(
                sheet.cell(row=row, column=4).number_format, INGRESOS_FORMAT)
            self.assertEqual(
                sheet.cell(row=row, column=5).number_format, INGRESOS_FORMAT)

    def test_save_permission_error_becomes_runtimeerror_and_leaves_file_intact(
            self):
        self.write_default_report()
        digest_before = self.file_digest()
        real_load = resumen.load_workbook

        def fake_load(*args, **kwargs):
            workbook = real_load(*args, **kwargs)
            workbook.save = mock.Mock(
                side_effect=PermissionError(13, "Permission denied"))
            return workbook

        with mock.patch.object(resumen, "load_workbook", fake_load):
            with self.assertRaises(RuntimeError) as context:
                resumen.build_resumen(self.path)
        self.assertIn("Excel", str(context.exception))
        self.assertEqual(self.file_digest(), digest_before)

    def test_load_permission_error_becomes_runtimeerror_and_leaves_file_intact(
            self):
        self.write_default_report()
        digest_before = self.file_digest()
        with mock.patch.object(resumen, "load_workbook",
                               side_effect=PermissionError(13, "Permission denied")):
            with self.assertRaises(RuntimeError) as context:
                resumen.build_resumen(self.path)
        message = str(context.exception)
        self.assertIn("Excel", message)
        self.assertIn("backup.xlsx", message)
        self.assertEqual(self.file_digest(), digest_before)

    def test_cli_load_permission_error_prints_one_actionable_line(self):
        self.write_default_report()
        stderr = io.StringIO()
        with mock.patch.object(resumen, "load_workbook",
                               side_effect=PermissionError(13, "Permission denied")):
            with mock.patch.object(sys, "argv", ["resumen.py", self.path]):
                with contextlib.redirect_stderr(stderr):
                    with self.assertRaises(SystemExit) as context:
                        resumen._cli()
        self.assertEqual(context.exception.code, 1)
        output = stderr.getvalue()
        self.assertIn("Excel", output)
        self.assertIn("backup.xlsx", output)
        self.assertNotIn("Traceback", output)
        self.assertEqual(len(output.strip().splitlines()), 1)

    def test_cli_exits_non_zero_when_sheet1_missing(self):
        stderr = io.StringIO()
        with mock.patch.object(sys, "argv", ["resumen.py", self.path]):
            with contextlib.redirect_stderr(stderr):
                with self.assertRaises(SystemExit) as context:
                    resumen._cli()
        self.assertEqual(context.exception.code, 1)
        self.assertIn("Sheet1", stderr.getvalue())


if __name__ == "__main__":
    sys.path.insert(0, REPO_ROOT)
    unittest.main()
