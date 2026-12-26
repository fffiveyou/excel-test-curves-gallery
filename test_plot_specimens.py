"""Offline checks for the public example. No plotting dependency needed."""
import csv
from contextlib import redirect_stderr, redirect_stdout
import io
from pathlib import Path
import tempfile
import unittest

from openpyxl import load_workbook

import plot_specimens as plot


class SpecimenTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.source = self.root / "workbook.xlsx"
        self.summary = self.root / "peaks.csv"

    def run_cli(self, *args):
        with redirect_stdout(io.StringIO()), redirect_stderr(io.StringIO()):
            plot.main([str(item) for item in args])

    def edit(self, change):
        wb = load_workbook(io.BytesIO(plot.SAMPLE.read_bytes()))
        change(wb.worksheets[0])
        wb.save(str(self.source))

    def test_sample_csv_and_no_plot(self):
        self.source.write_bytes(plot.SAMPLE.read_bytes())
        self.run_cli("--input", self.source, "--check-only", "--summary", self.summary)
        with self.summary.open(encoding="utf-8-sig", newline="") as src:
            rows = list(csv.reader(src))
        self.assertEqual(len(rows), 19)
        self.assertEqual(rows[-1], ["试件S06", "改性组 B", "25", "815.3", "9.5", "809.1", "内置模拟数据"])
        self.assertFalse((self.root / "comparison.png").exists())
        self.assertEqual(self.source.read_bytes(), plot.SAMPLE.read_bytes())

    def test_variable_length_and_first_tied_peak(self):
        def update(sheet):
            sheet["D3"] = 900
            sheet["D4"] = 900
            sheet.append([12, 60, 100, 120])
            sheet["A26"] = 11.75
        self.edit(update)
        sheets, sample = plot.read_sheets(self.source)
        self.assertFalse(sample)
        self.assertEqual(list(plot.peaks(sheets))[2][2:], (26, 900, 0.5, 120))

    def test_bad_values_report_exact_cell(self):
        for coord, value in [("C3", None), ("C4", "=1+1"), ("A5", 0), ("A26", 13),
                             ("B6", True), ("E5", 7), ("D8", 921), ("A1", "strain")]:
            with self.subTest(coord=coord):
                self.edit(lambda sheet: sheet.__setitem__(coord, value))
                with self.assertRaisesRegex(ValueError, "试件S01 " + coord):
                    plot.read_sheets(self.source)

    def test_percent_format_is_not_percent_points(self):
        def update(sheet):
            sheet["A3"] = 0.005
            sheet["A3"].number_format = "0.0%"
        self.edit(update)
        with self.assertRaisesRegex(ValueError, "A3.*百分"):
            plot.read_sheets(self.source)

    def test_interior_gap_is_not_interpolated(self):
        def update(sheet):
            for column in "ABCD":
                sheet[column + "9"] = None
        self.edit(update)
        with self.assertRaisesRegex(ValueError, "第 9 行"):
            plot.read_sheets(self.source)

    def test_existing_output_protected_before_writing_either_file(self):
        image = self.root / "plot.png"
        self.summary.write_bytes(b"prior")
        with self.assertRaises(SystemExit):
            self.run_cli("--summary", self.summary, "--output", image)
        self.assertEqual(self.summary.read_bytes(), b"prior")
        self.assertFalse(image.exists())
        image.write_bytes(b"existing")
        with self.assertRaises(SystemExit):
            self.run_cli("--output", image)
        self.assertEqual(image.read_bytes(), b"existing")

    def test_invalid_input_creates_no_outputs(self):
        self.edit(lambda sheet: sheet.__setitem__("D3", "bad"))
        with self.assertRaises(SystemExit):
            self.run_cli("--input", self.source, "--summary", self.summary)
        self.assertFalse(self.summary.exists())
        self.assertFalse((self.root / "comparison.png").exists())


if __name__ == "__main__":
    unittest.main()
