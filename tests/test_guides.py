"""Tests for guides.copy_guides: copying courier guides into Hoja1 of a backup workbook.

Every test builds its fixture in a temp directory by copying
control-mensajeros-base.xlsx; respaldos/ is never touched.
"""

import contextlib
import hashlib
import guides
import io
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from unittest import mock

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BASE_WORKBOOK = os.path.join(REPO_ROOT, "control-mensajeros-base.xlsx")

# Source GUIA columns per courier, verified against the base workbook layout.
SOURCE_GUIDE_COLUMNS = {"MSJ1": 2, "MSJ2": 9, "MSJ3": 16, "MSJ4": 23}

# Destination guide columns in Hoja1 (verified layout: single columns B, D, F, H).
DEST_GUIDE_COLUMNS = {"MSJ1": 2, "MSJ2": 4, "MSJ3": 6, "MSJ4": 8}


def _column_of(cell):
    return column_index_from_string(re.sub(r"[^A-Z]", "", cell.coordinate))


def _signature(cell):
    border = cell.border
    return (
        cell.value,
        cell.number_format,
        cell.font.name,
        cell.font.size,
        cell.font.bold,
        border.left.style,
        border.right.style,
        border.top.style,
        border.bottom.style,
    )


def snapshot(path, skip_hoja1_columns=()):
    """Map every cell (except skipped Hoja1 columns) to its value/style signature."""
    workbook = load_workbook(path)
    data = {}
    for sheet in workbook.worksheets:
        skipped = set(skip_hoja1_columns) if sheet.title == "Hoja1" else set()
        for row in sheet.iter_rows():
            for cell in row:
                if _column_of(cell) in skipped:
                    continue
                data[(sheet.title, cell.coordinate)] = _signature(cell)
    return data


class GuideCopyTests(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, self.tmpdir, True)
        self.path = os.path.join(self.tmpdir, "backup.xlsx")
        shutil.copy2(BASE_WORKBOOK, self.path)

    def inject(self, guides_by_courier):
        """Write synthetic guides into Asiganaciones, clearing the GUIA columns first."""
        workbook = load_workbook(self.path)
        source = workbook["Asiganaciones"]
        for column in set(SOURCE_GUIDE_COLUMNS.values()):
            for row in range(3, source.max_row + 1):
                source.cell(row=row, column=column).value = None
        for courier, guides in guides_by_courier.items():
            column = SOURCE_GUIDE_COLUMNS[courier]
            for offset, guide in enumerate(guides):
                source.cell(row=3 + offset, column=column).value = guide
        workbook.save(self.path)

    def read_dest_column(self, letter, last_row=20):
        workbook = load_workbook(self.path)
        sheet = workbook["Hoja1"]
        return [sheet[f"{letter}{row}"].value for row in range(4, last_row + 1)]

    def file_digest(self):
        with open(self.path, "rb") as handle:
            return hashlib.sha256(handle.read()).hexdigest()

    def test_all_couriers_written_in_order(self):
        self.inject({
            "MSJ1": [101, 102],
            "MSJ2": [201, 202, 203],
            "MSJ3": [301],
            "MSJ4": [401, 402],
        })
        guides.copy_guides(self.path)
        self.assertEqual(self.read_dest_column("B", 8), [101, 102, None, None, None])
        self.assertEqual(self.read_dest_column("D", 8), [201, 202, 203, None, None])
        self.assertEqual(self.read_dest_column("F", 8), [301, None, None, None, None])
        self.assertEqual(self.read_dest_column("H", 8), [401, 402, None, None, None])

    def test_zero_guide_courier_skipped_and_prefilled_value_survives(self):
        self.inject({"MSJ1": [101], "MSJ2": [], "MSJ3": [301, 302]})
        workbook = load_workbook(self.path)
        sheet = workbook["Hoja1"]
        sheet["D4"] = 999
        workbook.save(self.path)
        guides.copy_guides(self.path)
        self.assertEqual(self.read_dest_column("D", 6), [999, None, None])
        self.assertEqual(self.read_dest_column("B", 6), [101, None, None])
        self.assertEqual(self.read_dest_column("F", 6), [301, 302, None])

    def test_rerun_is_idempotent_and_drops_stale_guides(self):
        self.inject({"MSJ1": [1, 2, 3, 4, 5], "MSJ2": [201]})
        guides.copy_guides(self.path)
        self.inject({"MSJ1": [11, 12], "MSJ2": [201]})
        guides.copy_guides(self.path)
        self.assertEqual(self.read_dest_column("B", 8), [11, 12, None, None, None])
        self.assertEqual(self.read_dest_column("D", 8), [201, None, None, None, None])

    def test_over_capacity_aborts_without_saving(self):
        self.inject({"MSJ1": list(range(1, 133))})  # 132 guides > 131 numbered rows
        digest_before = self.file_digest()
        with self.assertRaises(ValueError) as context:
            guides.copy_guides(self.path)
        message = str(context.exception)
        self.assertIn("MSJ1", message)
        self.assertIn("132", message)
        self.assertEqual(self.file_digest(), digest_before)
        self.assertEqual(self.read_dest_column("B", 8), [None] * 5)

    def test_type_and_style_fidelity(self):
        self.inject({"MSJ1": [12345, "000123"]})
        workbook = load_workbook(self.path)
        style_only = lambda coord: _signature(workbook["Hoja1"][coord])[1:]
        before = {coord: style_only(coord) for coord in ("B4", "B5", "B3")}
        guides.copy_guides(self.path)
        workbook = load_workbook(self.path)
        sheet = workbook["Hoja1"]
        self.assertEqual(sheet["B4"].value, 12345)
        self.assertIsInstance(sheet["B4"].value, int)
        self.assertEqual(sheet["B5"].value, "000123")
        self.assertIsInstance(sheet["B5"].value, str)
        after = {coord: style_only(coord) for coord in ("B4", "B5", "B3")}
        self.assertEqual(before, after)
        self.assertEqual(sheet["B4"].number_format, "0")
        self.assertEqual(sheet["B4"].border.left.style, "thin")

    def test_everything_outside_guide_columns_unchanged(self):
        self.inject({"MSJ1": [101, 102], "MSJ2": [201], "MSJ4": [401, 402, 403]})
        before = snapshot(self.path, skip_hoja1_columns=(2, 4, 6, 8))
        guides.copy_guides(self.path)
        after = snapshot(self.path, skip_hoja1_columns=(2, 4, 6, 8))
        self.assertEqual(before, after)

    def test_missing_source_guia_header_raises_clear_error(self):
        self.inject({"MSJ1": [101]})
        workbook = load_workbook(self.path)
        workbook["Asiganaciones"]["B2"] = "XX"
        workbook.save(self.path)
        with self.assertRaises(ValueError) as context:
            guides.copy_guides(self.path)
        message = str(context.exception)
        for expected in ("Asiganaciones", "MSJ1", "GUIA"):
            self.assertIn(expected, message)

    def test_missing_destination_courier_label_raises_clear_error(self):
        self.inject({"MSJ1": [101]})
        workbook = load_workbook(self.path)
        workbook["Hoja1"]["B2"] = None
        workbook.save(self.path)
        with self.assertRaises(ValueError) as context:
            guides.copy_guides(self.path)
        message = str(context.exception)
        for expected in ("Hoja1", "MSJ1"):
            self.assertIn(expected, message)

    def test_locked_workbook_raises_actionable_error_and_leaves_file_intact(self):
        self.inject({"MSJ1": [101]})
        digest_before = self.file_digest()
        real_load = guides.load_workbook

        def fake_load(*args, **kwargs):
            workbook = real_load(*args, **kwargs)
            workbook.save = mock.Mock(
                side_effect=PermissionError(13, "Permission denied"))
            return workbook

        with mock.patch.object(guides, "load_workbook", fake_load):
            with self.assertRaises(RuntimeError) as context:
                guides.copy_guides(self.path)
        self.assertIn("Excel", str(context.exception))
        self.assertEqual(self.file_digest(), digest_before)

    def test_cli_exits_non_zero_on_save_failure(self):
        stderr = io.StringIO()
        with mock.patch.object(guides, "copy_guides",
                               side_effect=RuntimeError("close Excel")):
            with contextlib.redirect_stderr(stderr):
                with self.assertRaises(SystemExit) as context:
                    guides._cli()
        self.assertEqual(context.exception.code, 1)
        self.assertIn("Excel", stderr.getvalue())

    def test_importing_main_creates_or_modifies_nothing_in_respaldos(self):
        # Run in an isolated workspace holding an empty respaldos/ so the test
        # never depends on (or touches) the real backup directory's contents.
        workspace = tempfile.mkdtemp()
        self.addCleanup(shutil.rmtree, workspace, True)
        os.mkdir(os.path.join(workspace, "respaldos"))
        script = (
            "import hashlib, os, sys\n"
            "def snap():\n"
            "    out = {}\n"
            "    for name in sorted(os.listdir('respaldos')):\n"
            "        path = os.path.join('respaldos', name)\n"
            "        stat = os.stat(path)\n"
            "        try:\n"
            "            with open(path, 'rb') as handle:\n"
            "                digest = hashlib.sha256(handle.read()).hexdigest()\n"
            "        except OSError:\n"
            "            digest = 'unreadable'\n"
            "        out[name] = (digest, stat.st_mtime, stat.st_size)\n"
            "    return out\n"
            "before = snap()\n"
            f"sys.path.insert(0, {REPO_ROOT!r})\n"
            "import main\n"
            "after = snap()\n"
            "sys.exit(0 if before == after else 1)\n"
        )
        result = subprocess.run(
            [sys.executable, "-c", script],
            cwd=workspace, capture_output=True, text=True, timeout=120)
        self.assertEqual(
            result.returncode, 0,
            f"importing main changed respaldos/: {result.stderr}")


if __name__ == "__main__":
    sys.path.insert(0, REPO_ROOT)
    unittest.main()
