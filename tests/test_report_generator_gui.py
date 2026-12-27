from __future__ import annotations

import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

import report_generator as rg
import report_generator_gui as rgg
from tests.test_report_generator import _create_sample_folder


class ReportGeneratorGuiHelperTests(unittest.TestCase):
    def test_load_folder_and_build_run_rows(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            _create_sample_folder(base)
            loaded = rgg.load_acquisition_folder(base)

            self.assertEqual(loaded.log_path.name, "measurement_log.xlsx")
            self.assertIsNotNone(loaded.manifest_path)
            rows = rgg.build_run_rows(loaded, "CH1", "CH2")
            by_run = {r.run: r for r in rows}

            self.assertEqual(by_run[24].matched_count, 5)
            self.assertEqual(by_run[24].total_columns, 5)
            self.assertEqual(by_run[24].screenshot_names, ("capture_001.png",))
            self.assertEqual(by_run[25].matched_count, 5)
            self.assertEqual(by_run[25].screenshot_names, ("capture_002.png",))
            self.assertEqual(by_run[26].matched_count, 2)
            self.assertEqual(by_run[27].matched_count, 1)
            self.assertEqual(by_run[27].screenshot_names, ())

    def test_collect_assignments_validation_and_order(self) -> None:
        with self.assertRaisesRegex(ValueError, "Select at least one run"):
            rgg.collect_assignments([(24, False, "Ready"), (25, False, "Max")])

        with self.assertRaisesRegex(ValueError, "Run 25 is selected but has no name"):
            rgg.collect_assignments([(24, True, "Ready"), (25, True, "   ")])

        result = rgg.collect_assignments(
            [(25, True, "Max Load"), (26, False, ""), (24, True, "Ready")]
        )
        self.assertEqual(
            result,
            [
                rg.RunAssignment(run=25, condition="Max Load"),
                rg.RunAssignment(run=24, condition="Ready"),
            ],
        )

    def test_parse_criteria_inputs(self) -> None:
        parsed = rgg.parse_criteria_inputs(
            {"Vo Max": "44.1", "Vo Min": "  ", "Io Max": "1.3"}
        )
        self.assertEqual(parsed, {"Vo Max": 44.1, "Vo Min": None, "Io Max": 1.3})

        with self.assertRaisesRegex(ValueError, "must be a number"):
            rgg.parse_criteria_inputs({"Vo Max": "abc"})

    def test_gui_helper_pipeline_generates_report(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            _create_sample_folder(base)
            loaded = rgg.load_acquisition_folder(base)
            assignments = rgg.collect_assignments(
                [(24, True, "Startup"), (25, True, "Steady State")]
            )
            criteria = rgg.parse_criteria_inputs(
                {"Vo Max": "44.1", "Vo Min": "", "Io Max": "1.3", "Io Rated": "0.36"}
            )
            out_path = base / "gui_report.xlsx"
            warnings = rg.generate_report(
                log_path=loaded.log_path,
                output_path=out_path,
                sources={"vo": "CH1", "io": "CH2"},
                assignments=assignments,
                criteria=criteria,
                manifest_path=loaded.manifest_path,
            )
            self.assertEqual(warnings, [])
            wb = load_workbook(out_path, data_only=False)
            ws = wb["Evaluation Results"]
            self.assertEqual(ws["B5"].value, "Startup")
            self.assertEqual(ws["B6"].value, "Steady State")
            self.assertEqual(ws["C7"].value, 44.1)
            self.assertIsNone(ws["D7"].value)
            self.assertEqual(len(ws._images), 2)
            wb.close()


if __name__ == "__main__":
    unittest.main()
