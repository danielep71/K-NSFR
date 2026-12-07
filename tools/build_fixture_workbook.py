"""Write a numerical fixture's inputs into the contract template, for the engine to run (#138).

Reads tests/fixtures/<name>/ (fixture.json, run.csv, positions.csv and
parameters.json) and writes a workbook with the layout of
templates/NSFR_Template.xlsx (tools/build_template.py), which this builder
subclasses:

- the run settings, from run.csv;
- the factor table: one LEAF row per row of the parameter set, with the row's
  factors as both its regulatory and its applied factors, and an amount cell and
  a factor cell in each bucket that has a factor;
- the category table, from the parameter set's categories;
- the summary map: line 1 (RSF) sums every C 80.00 row, line 2 (ASF) every
  C 81.00 row, and line 3 is the ratio. These are the fixture's totals: the
  exact sums of the weighted amounts by side (docs/validation/VALIDATION.md);
- the positions, from positions.csv. A fixture holds no derivatives table and no
  bank figures, so Derivatives and BankCells stay empty.

The engine measures residual maturity in bands of 6 and 12 months: a parameter
set with other bands is refused, as is a fixture whose inputs the template
cannot hold, such as an amount or factor of more than 15 significant digits,
which a worksheet number would round. The workbook holds no VBA: import the engine's modules before a
run. Until #137 admits them into src/, they are those of prototype/src/, in the
order prototype/tools/lo_regression.py loads them. It is a test input, never
committed.

Usage: python tools/build_fixture_workbook.py tests/fixtures/<name> OUT.xlsx
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import json
import sys
from collections.abc import Sequence
from decimal import Decimal
from pathlib import Path
from typing import Any

import build_template as base

BUCKETS = ("lt_6m", "6m_1y", "ge_1y", "hqla")
LETTERS = dict(zip(BUCKETS, "123H", strict=True))   # the engine's cell letter of each bucket
UNDATED = {"": "", "lt_6m": "1", "6m_1y": "2", "ge_1y": "3"}
BANDS = [6, 12]
SIDES = {"rsf": "C 80.00", "asf": "C 81.00"}
DIGITS = 15   # significant digits a worksheet number holds exactly
SUMMARY = (("0010", "1", "Required stable funding", "RSF", "C 80.00"),
           ("0020", "2", "Available stable funding", "ASF", "C 81.00"),
           ("0030", "3", "Net stable funding ratio", "NSFR", ""))


class FixtureError(Exception):
    """A fixture that the contract template cannot hold."""


def read_csv(path: Path) -> list[dict[str, str]]:
    with path.open(encoding="utf-8", newline="") as handle:
        return list(csv.DictReader(handle))


class Fixture:
    """The inputs of one fixture directory, checked against what the template holds."""

    def __init__(self, folder: Path) -> None:
        self.folder = folder
        self.fixture: dict[str, Any] = json.loads((folder / "fixture.json").read_text(encoding="utf-8"))
        inputs = self.fixture["inputs"]
        runs = read_csv(folder / inputs["run"])
        if len(runs) != 1:
            raise FixtureError(f"{folder.name}: the run table must hold one row, not {len(runs)}")
        self.run = runs[0]
        self.positions = read_csv(folder / inputs["positions"])
        self.parameters: dict[str, Any] = json.loads((folder / inputs["parameters"]).read_text(encoding="utf-8"))
        self.check()

    def check(self) -> None:
        name = self.folder.name
        months = self.parameters["bands"]["months"]
        if months != BANDS:
            raise FixtureError(f"{name}: the engine's bands are {BANDS} months, not {months}")
        for row in self.parameters["rows"]:
            unknown = set(row["factors"]) - set(BUCKETS)
            if unknown:
                raise FixtureError(f"{name}: row {row['template']} {row['row_id']} has unknown buckets {unknown}")
        for category in self.parameters["categories"]:
            if category["undated_bucket"] not in UNDATED:
                raise FixtureError(f"{name}: category {category['category']} has an unknown undated bucket")
            if len(category["rows"]) != 3:
                raise FixtureError(f"{name}: category {category['category']} must map three rows")
        settings = {code for code, *_ in base.RUN_SETTINGS}
        missing = settings - set(self.run)
        if missing:
            raise FixtureError(f"{name}: run settings missing: {sorted(missing)}")
        numbers = [(f"position {p['record_id']} amount", p["amount"]) for p in self.positions]
        numbers += [(f"row {r['template']} {r['row_id']} factor {b}", v) for r in self.parameters["rows"]
                    for b, v in r["factors"].items()]
        for where, text in numbers:
            if len(Decimal(text).normalize().as_tuple().digits) > DIGITS:
                raise FixtureError(f"{name}: {where} {text} has more than {DIGITS} significant digits, "
                                   "which a worksheet number cannot hold")

    def factor_rows(self) -> list[list[Any]]:
        """The factor table: template, row, ID, item, kind, cells, then the factors and the reference."""
        table = []
        for row in self.parameters["rows"]:
            factors = row["factors"]
            cells = "".join(LETTERS[b] for b in BUCKETS if b in factors)
            values = [Decimal(factors[b]) if b in factors else None for b in BUCKETS]
            table.append([row["template"], row["row_id"], row["row_id"], f"{row['template']} row {row['row_id']}",
                          "LEAF", cells, cells, *values, *values, f"{row['source_id']} {row['locator']}", ""])
        return table

    def category_rows(self) -> list[list[str]]:
        return [[c["category"], c["description"], c["template"], c["bucket_rule"], UNDATED[c["undated_bucket"]],
                 *c["rows"], "", f"{c['source_id']} {c['locator']}"] for c in self.parameters["categories"]]

    def summary_rows(self) -> list[list[str]]:
        rows = []
        for code, ident, item, measure, template in SUMMARY:
            plus = ";".join(f"{r['template']}|{r['row_id']}" for r in self.parameters["rows"]
                            if r["template"] == template)
            rows.append([code, ident, item, measure, plus, ""])
        return rows


class FixtureBuilder(base.Builder):
    """The contract template, its Params and Positions filled with one fixture."""

    def __init__(self, path: Path, fixture: Fixture) -> None:
        self.fixture = fixture
        super().__init__(path)

    def build(self) -> None:
        self.sheets()
        self.inputs()
        self.wb.close()

    def params(self) -> None:
        """The run settings, then the three tables, each as long as the fixture needs."""
        ws = self.run_settings()
        f = self.f
        tables = [("hdrFactors", "Factor table - C 80.00 and C 81.00 rows (from the fixture's parameter set)",
                   ["Template", "Row", "ID", "Item", "Kind", "Amount cells", "Factor cells", "Reg <6M",
                    "Reg 6M-1Y", "Reg >=1Y", "Reg HQLA", "Applied <6M", "Applied 6M-1Y", "Applied >=1Y",
                    "Applied HQLA", "Reference", "Children"], self.fixture.factor_rows()),
                  ("hdrCategories", "Category table - classification of positions",
                   ["Category", "Description", "Template", "Bucket rule", "Undated bucket",
                    "Row unencumbered or <6M", "Row encumbered 6M-1Y", "Row encumbered >=1Y", "Memo row",
                    "Reference"], self.fixture.category_rows()),
                  ("hdrSummary", "Summary map - C 84.00",
                   ["Row", "ID", "Item", "Measure", "Plus (Template|ID; ...)", "Minus"],
                   self.fixture.summary_rows())]
        top = 4 + len(base.RUN_SETTINGS) + 3
        for name, title, labels, rows in tables:
            ws.write(top - 1, 2, title, f["section"])
            self.headers(ws, top, 2, labels, "hdr_in")
            self.name(name, ws, top, 2)
            for i, values in enumerate(rows):
                for c, value in enumerate(values):
                    if isinstance(value, Decimal):
                        ws.write_number(top + 1 + i, 2 + c, float(value), f["in_gen"])
                    elif value:
                        ws.write_string(top + 1 + i, 2 + c, value, f["in_txt"])
            if name == "hdrCategories":
                self.wb.define_name("CategoryList", f"='Params'!$C${top + 2}:$C${top + 1 + len(rows)}")
            top += len(rows) + 4

    def inputs(self) -> None:
        """The run settings and the positions, typed as the contract template expects."""
        f = self.f
        params = self.wb.get_worksheet_by_name("Params")
        for i, (code, _desc, style, _values) in enumerate(base.RUN_SETTINGS):
            value = self.fixture.run[code]
            if code == "as_of_date":
                params.write_datetime(4 + i, 3, dt.datetime.fromisoformat(value), f[style])
            elif value:
                params.write_string(4 + i, 3, value, f[style])
        sheet = self.wb.get_worksheet_by_name("Positions")
        for r, position in enumerate(self.fixture.positions):
            for c, (field, _w, style, _v) in enumerate(base.POSITION_COLUMNS):
                value = position[field]
                if not value:
                    continue
                if field == "amount":
                    sheet.write_number(5 + r, 2 + c, float(Decimal(value)), f[style])
                elif field.endswith("_date"):
                    sheet.write_datetime(5 + r, 2 + c, dt.datetime.fromisoformat(value), f[style])
                else:
                    sheet.write_string(5 + r, 2 + c, value, f[style])


def build(folder: Path, out: Path) -> Fixture:
    """Write the workbook of one fixture; return the fixture read."""
    fixture = Fixture(folder)
    out.parent.mkdir(parents=True, exist_ok=True)
    FixtureBuilder(out, fixture).build()
    return fixture


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("fixture", type=Path, help="a folder under tests/fixtures/")
    parser.add_argument("out", type=Path, help="the workbook to write (.xlsx)")
    args = parser.parse_args(argv)
    try:
        fixture = build(args.fixture, args.out)
    except FixtureError as error:
        print(f"error: {error}", file=sys.stderr)
        return 1
    print(f"written {args.out}: {fixture.fixture['fixture_id']}, {len(fixture.parameters['rows'])} factor rows, "
          f"{len(fixture.parameters['categories'])} categories, {len(fixture.positions)} positions")
    return 0


if __name__ == "__main__":
    sys.exit(main())
