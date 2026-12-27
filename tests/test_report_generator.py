from __future__ import annotations

import json
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook
from PIL import Image

import report_generator as rg


def _create_sample_folder(base: Path) -> tuple[Path, Path]:
    """Create a synthetic Oscilloscope Acquisition App folder for testing."""
    log_path = base / "measurement_log.xlsx"
    wb = Workbook()
    ws = wb.worksheets[0]
    ws.title = "Metadata"
    ws.append(["Field", "Value"])
    ws.append(["Maker", "YOKOGAWA"])
    ws.append(["Model", "DLM3054"])
    ws.append(["Serial Number", "90ZA01573"])

    ml = wb.create_sheet("Measurement_Log")
    ml.append(
        [
            "Timestamp",
            "Run",
            "Source 1",
            "Label 1",
            "Source 2",
            "Label 2",
            "Measurement Type",
            "Gating",
            "Value",
            "Unit",
            "Status",
            "Error",
        ]
    )
    # Run 24 (normal OK values)
    ml.append(["2026-12-22 00:06:22", 24, "CH1", None, None, None, "Maximum", "OFF", 43.0, "V", "OK", None])
    ml.append(["2026-12-22 00:06:22", 24, "CH1", None, None, None, "Minimum", "OFF", 41.5, "V", "OK", None])
    ml.append(["2026-12-22 00:06:22", 24, "CH2", None, None, None, "Maximum", "OFF", 1.2, "A", "OK", None])
    ml.append(["2026-12-22 00:06:22", 24, "CH2", None, None, None, "Mean", "OFF", 0.302, "A", "OK", None])
    ml.append(["2026-12-22 00:06:22", 24, "CH2", None, None, None, "RMS", "OFF", 0.312, "A", "OK", None])
    # Run 25 (normal OK values)
    ml.append(["2026-12-22 00:06:32", 25, "CH1", None, None, None, "Maximum", "OFF", 43.4, "V", "OK", None])
    ml.append(["2026-12-22 00:06:32", 25, "CH1", None, None, None, "Minimum", "OFF", 41.2, "V", "OK", None])
    ml.append(["2026-12-22 00:06:32", 25, "CH2", None, None, None, "Maximum", "OFF", 1.21, "A", "OK", None])
    ml.append(["2026-12-22 00:06:32", 25, "CH2", None, None, None, "Mean", "OFF", 0.202, "A", "OK", None])
    ml.append(["2026-12-22 00:06:32", 25, "CH2", None, None, None, "RMS", "OFF", 0.222, "A", "OK", None])
    # Run 26 (sentinel value 9.9e37 and missing Io)
    ml.append(["2026-12-22 00:06:39", 26, "CH1", None, None, None, "Maximum", "OFF", 9.9e37, "V", "OK", None])
    ml.append(["2026-12-22 00:06:39", 26, "CH1", None, None, None, "Minimum", "OFF", 40.0, "V", "ERR", "Timeout"])
    # Run 27 (duplicate CH1 Maximum)
    ml.append(["2026-12-22 00:06:45", 27, "CH1", None, None, None, "Maximum", "OFF", 42.0, "V", "OK", None])
    ml.append(["2026-12-22 00:06:45", 27, "CH1", None, None, None, "Maximum", "SCREEN", 42.1, "V", "OK", None])
    wb.save(log_path)

    # Create a temp Excel lock file that must be ignored
    (base / "~$measurement_log.xlsx").write_text("lock", encoding="utf-8")

    # Create 3 oscilloscope screenshots (to test 2-per-row wrapping)
    for idx in (1, 2, 3):
        img = Image.new("RGB", (1920, 1080), color=(20 * idx, 60, 120))
        img.save(base / f"capture_{idx:03d}.png")

    manifest_path = base / "acquisition_manifest.json"
    manifest = {
        "schema_version": "1.0",
        "manifest_id": "test-manifest",
        "save_events": [
            {
                "run": 24,
                "saved_at": "2026-12-22T08:06:22+00:00",
                "files": [
                    {"path": "measurement_log.xlsx", "type": "measurement_workbook"},
                    {"path": "capture_001.png", "type": "screenshot"},
                    {"path": "../escape.png", "type": "screenshot"},
                ],
            },
            {
                "run": 25,
                "saved_at": "2026-12-22T08:06:32+00:00",
                "files": [
                    {"path": "capture_002.png", "type": "screenshot"},
                    {"path": "capture_002.png", "type": "screenshot"},  # duplicate
                ],
            },
            {
                "run": 26,
                "saved_at": "2026-12-22T08:06:39+00:00",
                "files": [
                    {"path": "capture_003.png", "type": "screenshot"},
                ],
            },
        ],
    }
    manifest_path.write_text(json.dumps(manifest), encoding="utf-8")
    return log_path, manifest_path


class ReportGeneratorTests(unittest.TestCase):
    def test_discover_acquisition_files_ignores_temp_lock(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            expected_log, expected_manifest = _create_sample_folder(base)
            log_path, manifest_path = rg.discover_acquisition_files(base)
            self.assertEqual(log_path, expected_log.resolve())
            self.assertEqual(manifest_path, expected_manifest.resolve())

    def test_discover_acquisition_files_parent_folder_fallback(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            parent = Path(tmp)
            sub = parent / "output"
            sub.mkdir()
            expected_log, expected_manifest = _create_sample_folder(sub)

            log_path, manifest_path = rg.discover_acquisition_files(parent)
            self.assertEqual(log_path, expected_log.resolve())
            self.assertEqual(manifest_path, expected_manifest.resolve())

            # Multiple matching subfolders should tell the user which ones exist
            sub2 = parent / "output2"
            sub2.mkdir()
            _create_sample_folder(sub2)
            with self.assertRaisesRegex(FileNotFoundError, "output, output2"):
                rg.discover_acquisition_files(parent)

    def test_manifest_deduplicates_and_blocks_traversal(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            _, manifest_path = _create_sample_folder(base)
            data = rg.read_manifest(manifest_path)
            self.assertEqual(len(data.screenshots_by_run[24]), 1)
            self.assertEqual(data.screenshots_by_run[24][0].name, "capture_001.png")
            self.assertEqual(len(data.screenshots_by_run[25]), 1)

    def test_generate_report_with_formulas_and_screenshots(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            log_path, manifest_path = _create_sample_folder(base)
            out_path = base / "report.xlsx"

            warnings = rg.generate_report(
                log_path=log_path,
                output_path=out_path,
                sources={"vo": "CH1", "io": "CH2"},
                assignments=[
                    rg.RunAssignment(24, "test1"),
                    rg.RunAssignment(25, "test2"),
                ],
                criteria={
                    "Vo Max": 44.1,
                    "Vo Min": 39.9,
                    "Io Max": 1.3,
                    "Io Rated": 0.36,
                },
                manifest_path=manifest_path,
            )

            self.assertEqual(warnings, [])
            wb = load_workbook(out_path, data_only=False)
            self.assertEqual(wb.sheetnames, ["Evaluation Results"])
            ws = wb["Evaluation Results"]

            # Title banner
            self.assertEqual(
                ws["A1"].value,
                "Load Current and Output Voltage Evaluation Result",
            )

            # Measured values
            self.assertEqual(ws["C5"].value, 43.0)
            self.assertEqual(ws["D5"].value, 41.5)
            self.assertEqual(ws["E6"].value, 1.21)
            self.assertEqual(ws["G6"].value, 0.222)

            # Criteria & formulas
            self.assertEqual(ws["C7"].value, 44.1)
            self.assertEqual(
                ws["C8"].value,
                '=IF(C7="","",IF(COUNT(C5:C6)<>2,"NG",IF(MAX(C5:C6)<C7,"OK","NG")))',
            )
            self.assertEqual(
                ws["D8"].value,
                '=IF(D7="","",IF(COUNT(D5:D6)<>2,"NG",IF(MIN(D5:D6)>D7,"OK","NG")))',
            )
            self.assertIsNone(ws["G7"].value)
            self.assertIsNone(ws["G8"].value)

            # Conditional formatting rules present
            self.assertGreaterEqual(len(ws.conditional_formatting), 1)

            # Two screenshots embedded with Fig captions below each image
            self.assertEqual(len(ws._images), 2)
            caption_cells = {}
            for row in ws.iter_rows(min_row=10):
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.startswith("Fig "):
                        caption_cells[cell.value] = (cell.row, cell.column)
            self.assertIn("Fig 1. test1", caption_cells)
            self.assertIn("Fig 2. test2", caption_cells)
            # Images anchored at row 13 (0-indexed row 12); captions must be below them
            for img in ws._images:
                img_row_1based = img.anchor._from.row + 1
                self.assertLess(img_row_1based, caption_cells["Fig 1. test1"][0])
                self.assertLess(img_row_1based, caption_cells["Fig 2. test2"][0])
            wb.close()

    def test_sentinel_non_ok_duplicate_and_blank_criteria(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            log_path, manifest_path = _create_sample_folder(base)
            out_path = base / "report_edge.xlsx"

            warnings = rg.generate_report(
                log_path=log_path,
                output_path=out_path,
                sources={"vo": "CH1", "io": "CH2"},
                assignments=[
                    rg.RunAssignment(26, "edge"),
                    rg.RunAssignment(27, "dup"),
                ],
                criteria={},  # leave blank for Excel user input
                manifest_path=manifest_path,
            )

            self.assertTrue(any("status 'ERR'" in w for w in warnings))
            self.assertTrue(any("2 matching records" in w for w in warnings))
            self.assertTrue(any("no screenshot" in w for w in warnings))

            wb = load_workbook(out_path, data_only=False)
            self.assertIn("Review Notes", wb.sheetnames)
            ws = wb["Evaluation Results"]
            # Sentinel 9.9e37 preserved with scientific notation format
            self.assertEqual(ws["C5"].value, 9.9e37)
            self.assertIn("E+00", ws["C5"].number_format)
            # Non-OK and duplicate left blank
            self.assertIsNone(ws["D5"].value)
            self.assertIsNone(ws["C6"].value)
            # Criteria blank
            self.assertIsNone(ws["C7"].value)
            # 1 screenshot embedded (Run 26)
            self.assertEqual(len(ws._images), 1)
            wb.close()

    def test_overwrite_guard(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            log_path, manifest_path = _create_sample_folder(base)
            out_path = base / "report.xlsx"
            out_path.write_text("existing", encoding="utf-8")

            with self.assertRaises(FileExistsError):
                rg.generate_report(
                    log_path=log_path,
                    output_path=out_path,
                    sources={"vo": "CH1", "io": "CH2"},
                    assignments=[rg.RunAssignment(24, "test1")],
                    manifest_path=manifest_path,
                    overwrite=False,
                )

    def test_cli_non_interactive_end_to_end(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            base = Path(tmp)
            _create_sample_folder(base)
            out_path = base / "cli_out.xlsx"
            rc = rg.main(
                [
                    str(base),
                    "--vo",
                    "CH1",
                    "--io",
                    "CH2",
                    "--run",
                    "24:Ready",
                    "--run",
                    "25:Max Load",
                    "--criteria",
                    "Vo Max=44.1",
                    "--output",
                    str(out_path),
                    "--overwrite",
                ]
            )
            self.assertEqual(rc, 0)
            self.assertTrue(out_path.is_file())


if __name__ == "__main__":
    unittest.main()
