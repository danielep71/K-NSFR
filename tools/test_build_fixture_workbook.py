"""Tests of the fixture workbook writer (tools/build_fixture_workbook.py)."""

from __future__ import annotations

import contextlib
import io
import json
import re
import shutil
import tempfile
import unittest
import zipfile
from pathlib import Path

import build_fixture_workbook as bfw
import build_template as bt

FIXTURES = Path(__file__).resolve().parents[1] / "tests" / "fixtures"
NEUTRAL = FIXTURES / "neutral-synthetic"


def shared_strings(path: Path) -> set[str]:
    with zipfile.ZipFile(path) as z:
        return set(re.findall(r"<t[^>]*>([^<]*)</t>", z.read("xl/sharedStrings.xml").decode("utf-8")))


class FixtureWorkbookTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory()
        self.folder = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def copy(self) -> Path:
        target = self.folder / "fixture"
        shutil.copytree(NEUTRAL, target)
        return target

    def edit_parameters(self, folder: Path, change: str, to: str) -> None:
        path = folder / "parameters.json"
        text = path.read_text(encoding="utf-8")
        self.assertIn(change, text)
        path.write_text(text.replace(change, to, 1), encoding="utf-8")

    def test_every_committed_fixture_builds_with_the_template_layout(self) -> None:
        for folder in sorted(p.parent for p in FIXTURES.glob("*/fixture.json")):
            with self.subTest(fixture=folder.name):
                out = self.folder / f"{folder.name}.xlsx"
                fixture = bfw.build(folder, out)
                with zipfile.ZipFile(out) as z:
                    xml = z.read("xl/workbook.xml").decode("utf-8")
                sheets = re.findall(r'<sheet name="([^"]+)"', xml)
                self.assertEqual(tuple(sheets), bt.SHEETS)
                names = {n for n in re.findall(r'<definedName name="([^"]+)"', xml) if not n.startswith("_xlnm.")}
                self.assertEqual(names, set(bt.NAMES))
                strings = shared_strings(out)
                self.assertTrue({p["record_id"] for p in fixture.positions} <= strings)
                self.assertTrue({c["category"] for c in fixture.parameters["categories"]} <= strings)

    def test_the_factor_table_holds_each_row_with_its_factors_and_cells(self) -> None:
        rows = {(r[0], r[2]): r for r in bfw.Fixture(NEUTRAL).factor_rows()}
        self.assertEqual(len(rows), 7)
        a2 = rows[("C 81.00", "SYN-A2")]
        self.assertEqual(a2[4:7], ["LEAF", "123", "123"])
        self.assertEqual([str(v) if v is not None else None for v in a2[7:11]], ["0", "0.25", "0.5", None])
        self.assertEqual(a2[7:11], a2[11:15], "the applied factors are the regulatory ones")
        self.assertEqual(rows[("C 80.00", "SYN-R5")][5], "3")

    def test_the_summary_sums_every_row_of_each_side(self) -> None:
        summary = bfw.Fixture(NEUTRAL).summary_rows()
        self.assertEqual([s[1:4] for s in summary], [["1", "Required stable funding", "RSF"],
                                                     ["2", "Available stable funding", "ASF"],
                                                     ["3", "Net stable funding ratio", "NSFR"]])
        self.assertEqual(summary[0][4].split(";"), [f"C 80.00|SYN-R{n}" for n in range(1, 6)])
        self.assertEqual(summary[1][4], "C 81.00|SYN-A1;C 81.00|SYN-A2")
        self.assertEqual(summary[2][4], "")

    def test_the_undated_bucket_becomes_the_engines_bucket_number(self) -> None:
        categories = {c[0]: c for c in bfw.Fixture(NEUTRAL).category_rows()}
        self.assertEqual(categories["SYN-OFF"][3:8], ["MATURITY", "3", "SYN-R5", "SYN-R5", "SYN-R5"])
        self.assertEqual(categories["SYN-OWN"][4], "")

    def test_other_bands_are_refused(self) -> None:
        folder = self.copy()
        self.edit_parameters(folder, '"months": [6, 12]', '"months": [3, 12]')
        with self.assertRaisesRegex(bfw.FixtureError, "bands"):
            bfw.Fixture(folder)

    def test_an_unknown_bucket_is_refused(self) -> None:
        folder = self.copy()
        self.edit_parameters(folder, '"factors": {"ge_1y": "1"}', '"factors": {"gt_2y": "1"}')
        with self.assertRaisesRegex(bfw.FixtureError, "unknown buckets"):
            bfw.Fixture(folder)

    def test_a_category_without_three_rows_is_refused(self) -> None:
        folder = self.copy()
        self.edit_parameters(folder, '"rows": ["SYN-A1", "SYN-A1", "SYN-A1"]', '"rows": ["SYN-A1"]')
        with self.assertRaisesRegex(bfw.FixtureError, "three rows"):
            bfw.Fixture(folder)

    def test_an_amount_a_worksheet_would_round_is_refused(self) -> None:
        folder = self.copy()
        positions = folder / "positions.csv"
        text = positions.read_text(encoding="utf-8")
        self.assertIn(",75000.1234,", text)
        positions.write_text(text.replace(",75000.1234,", ",123456789012345.6789,"), encoding="utf-8")
        with self.assertRaisesRegex(bfw.FixtureError, "r-002 amount 123456789012345.6789 has more than 15"):
            bfw.Fixture(folder)
        positions.write_text(text.replace(",75000.1234,", ",12345678901.2345,"), encoding="utf-8")
        self.assertEqual(len(bfw.Fixture(folder).positions), 6, "15 significant digits are held")

    def test_a_factor_a_worksheet_would_round_is_refused(self) -> None:
        folder = self.copy()
        self.edit_parameters(folder, '"ge_1y": "0.2"', '"ge_1y": "0.2000000000000001"')
        with self.assertRaisesRegex(bfw.FixtureError, "SYN-R5 factor ge_1y"):
            bfw.Fixture(folder)

    def test_a_run_table_without_one_row_is_refused(self) -> None:
        folder = self.copy()
        run = folder / "run.csv"
        lines = run.read_text(encoding="utf-8").splitlines()
        run.write_text("\n".join([*lines, lines[1]]) + "\n", encoding="utf-8")
        with self.assertRaisesRegex(bfw.FixtureError, "one row, not 2"):
            bfw.Fixture(folder)

    def test_a_missing_run_setting_is_refused(self) -> None:
        folder = self.copy()
        run = folder / "run.csv"
        header, values = run.read_text(encoding="utf-8").splitlines()
        run.write_text(header.replace("as_of_date", "as_of") + "\n" + values + "\n", encoding="utf-8")
        with self.assertRaisesRegex(bfw.FixtureError, "as_of_date"):
            bfw.Fixture(folder)

    def test_the_command_line_writes_the_workbook_or_reports_the_refusal(self) -> None:
        out = self.folder / "out.xlsx"
        with contextlib.redirect_stdout(io.StringIO()) as printed:
            self.assertEqual(bfw.main([str(NEUTRAL), str(out)]), 0)
        self.assertIn("FX-0001, 7 factor rows, 6 categories, 6 positions", printed.getvalue())
        self.assertTrue(out.is_file())
        folder = self.copy()
        fixture = json.loads((folder / "parameters.json").read_text(encoding="utf-8"))
        fixture["bands"]["months"] = [6, 24]
        (folder / "parameters.json").write_text(json.dumps(fixture), encoding="utf-8")
        with contextlib.redirect_stderr(io.StringIO()) as reported:
            self.assertEqual(bfw.main([str(folder), str(self.folder / "refused.xlsx")]), 1)
        self.assertIn("bands are [6, 12] months, not [6, 24]", reported.getvalue())
        self.assertFalse((self.folder / "refused.xlsx").exists())


if __name__ == "__main__":
    unittest.main()
