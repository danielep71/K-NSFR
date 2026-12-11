"""Build the macro-free K-NSFR prototype workbook: the contract template filled with the demo.

Writes templates/NSFR_Template.xlsx with the layout of the repository's
contract template (../tools/build_template.py, contract 2.1.0), which this
builder subclasses, filled from tests/derivations/prototype/: the regulatory
tables as the Params tables, the synthetic demo as the run settings, the
Positions, Derivatives and BankCells rows and the bank settings, the demo's
expected values as the TestCatalogue, and the sheet buttons, which call the
host macros by name. Every table is located through the workbook name of its
first header cell (hdr*), every setting through the workbook name equal to its
field name. The template holds no VBA: save it as .xlsm and import the modules
of src/ (see docs/methodology/PROTOTYPE.md).

The demo's derivative inputs become two netting sets: one with the positive
fair value and the variation margin received, one with the negative fair
value and the variation margin posted.

Usage: python tools/build_template.py
"""

from __future__ import annotations

import datetime as dt
import importlib.util
import json
import sys
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "templates/NSFR_Template.xlsx"
DER = ROOT / "tests/derivations/prototype"
TABLES = json.loads((DER / "regulatory-tables.json").read_text())
DEMO = json.loads((DER / "demo-positions.json").read_text())
BANK = json.loads((DER / "demo-bank-cells.json").read_text())
EXPECTED = json.loads((DER / "demo.expected.json").read_text())

_spec = importlib.util.spec_from_file_location("contract_template", ROOT.parent / "tools" / "build_template.py")
assert _spec is not None and _spec.loader is not None
base: Any = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(base)
sys.path.insert(0, str(DER))
import make_fixture  # type: ignore[import-not-found,unused-ignore]  # noqa: E402

ROWS = TABLES["rows"]
CATS = TABLES["categories"]
SUMM = TABLES["summary"]
P = DEMO["params"]
OVR = P["applied_overrides"]
DERIVATIVE_INPUTS = {"DRV_FV_ASSET": ("NS-1", 3), "DRV_VM_RECEIVED": ("NS-1", 5),
                     "DRV_FV_LIAB": ("NS-2", 4), "DRV_VM_POSTED": ("NS-2", 6)}
FT = 4 + len(base.RUN_SETTINGS) + 3   # factor table header row, as in the contract template
SH = 16                               # C 84.00 header row of Results, as in the contract template
CK = 14                               # check counts header row of Reconciliation, as in the contract template
INPUT_ROWS = base.INPUT_ROWS


def iso(text: str) -> dt.datetime:
    return dt.datetime.fromisoformat(text)


class DemoBuilder(base.Builder):  # type: ignore[misc]
    """The contract template, its tables and inputs filled with the prototype's demo."""

    def __init__(self, path: Path) -> None:
        super().__init__(path)
        self.wb.set_properties({"title": "K-NSFR prototype", "author": "", "company": "", "comments": "",
                                "created": base.CREATED})
        f, grey = self.fmt, base.GREY
        self.f.update({
            "desc_b": f(font_size=9, bold=True),
            "ref": f(font_size=8, font_color="#595959"),
            "fix_pct": f(font_size=9, border=1, border_color=grey, num_format="0.0%", align="center",
                         bg_color="#F2F2F2"),
            "grey": f(bg_color="#D9D9D9", border=1, border_color=grey),
            "dec6": f(font_size=9, num_format="0.000000", border=1, border_color=grey),
        })

    def build(self) -> None:
        self.sheets()
        self.demo_inputs()
        self.demo_outputs()
        self.demo_tests()
        self.wb.close()

    def ws(self, name: str) -> Any:
        return self.wb.get_worksheet_by_name(name)

    def buttons(self, ws: Any, row: int, col: int, items: list[tuple[str, str]]) -> None:
        for i, (caption, macro) in enumerate(items):
            ws.insert_button(row, col, {"macro": macro, "caption": caption, "width": 132, "height": 24,
                                        "x_offset": 4 + i * 140, "y_offset": 4})

    # -- README -----------------------------------------------------------------------------------

    def readme_rows(self) -> tuple[str, list[tuple[str, str | None]]]:
        return ("Prototype NSFR benchmark: recalculate the net stable funding ratio of the EU CRR from positions, "
                "and reconcile a bank's C 80.00 / C 81.00 / C 84.00 figures cell by cell."), [
            ("Purpose", None),
            ("What it does", "An independent recalculation of the NSFR (CRR Part Six, Title IV, Art. 428a-428ah, "
             "consolidated version 02013R0575-20260626) to benchmark a bank's own calculation. Two uses, "
             "separately or together: (1) a positions run - classify each position into a row and maturity "
             "bucket of C 80.00 / C 81.00, weight it with the CRR factor and derive C 84.00 and the NSFR; (2) a "
             "reconciliation of the bank's reported templates - arithmetic re-performance, factor conformity "
             "against the CRR, and, with a positions run, amounts and stable funding cell by cell."),
            ("Attribution", "Reconciliation splits the NSFR difference into: arithmetic (bank amounts x bank "
             "factors, summed bottom-up, minus what the bank reported), factor effect (bank amounts x CRR factors "
             "minus bank amounts x bank factors) and amounts / classification (benchmark minus restated)."),
            ("How to use", None),
            ("1. Enable macros", "This file is the macro-free template. Save it as an Excel Macro-Enabled "
             "Workbook (.xlsm), import the .bas modules and the .cls classes of the repository's src/core, src/api and src/host "
             "(Alt+F11, File > Import File), save, reopen and click Enable Content."),
            ("2. Params", "The run settings of contract 2.1.0: as_of_date, profile_id (eu-crr-standard), "
             "reporting_entity_id and the others. The factor table lists every row of C 80.00 and C 81.00 with "
             "its regulatory factors (grey, transcribed from the CRR) and the applied factors (yellow, used by "
             "the run). An applied factor that differs makes the run WHAT-IF. Rows 1.6, 1.10.1, 1.10.5 and 2.4 "
             "take factors set by the competent authority: enter them as applied factors. The category table "
             "maps each classification code to template rows; the summary map builds C 84.00."),
            ("3. Positions", "One row per position in the contract's columns, in units of the reporting "
             "currency: category, amount, maturity_date (blank = the category's undated bucket) and, for an "
             "encumbered asset, encumbrance_end_date. The prototype classifies by category: side, item_type, "
             "counterparty_type and transaction_type are not read."),
            ("4. Derivatives", "One row per netting set: positive or negative fair value, variation margin "
             "received and posted. The engine nets them; initial margin posted is a position."),
            ("5. Bank figures", "BankCells holds the bank's figures as (template, row, column, value). Import bank "
             "workbook reads every visible sheet titled C 80.00, C 81.00 or C 84.00 laid out as the ITS templates "
             "(column codes 0010... in one header row, row codes in one column). Import bank CSV reads the export "
             "format RowColumn_Index,Suffix,Amount (e.g. 'C 80.00 c0010 r0040,a,123.45'). bank_amount_unit "
             "(units, thousands or millions) converts bank amounts to units."),
            ("6. Run", "Run benchmark (macro RunNSFR) rebuilds Results, C80, C81, PositionCalc, Reconciliation "
             "and Checks. A rejected position or a derivative row that cannot be booked withholds the benchmark "
             "totals (INVALID); the bank checks still run."),
            ("Conventions", None),
            ("Buckets", "Residual maturity < 6 months if the maturity date is before the reporting date + 6 "
             "calendar months; 6 months to < 1 year if before + 12 months; otherwise 1 year or more. HQLA assets "
             "go to the HQLA column of C 80.00. The encumbrance end date selects the row (unencumbered or < 6 "
             "months / 6 months to < 1 year / 1 year or more)."),
            ("Derivatives", "NSFR derivative assets = max(0, positive fair values - variation margin received); "
             "liabilities = max(0, negative fair values - variation margin posted). The excess of assets takes "
             "100% RSF (1.7.2), an excess of liabilities 0% ASF (2.7); 5% RSF on the gross negative fair value "
             "(1.7.1) [Art. 428d, 428s(2), 428ah(2), 428k(4)]."),
            ("Memo rows", "'of which' rows (residential mortgages, retail bonds, operational deposits...) receive "
             "the amount of the categories that name them, weighted with the main row's factor, and stay out of "
             "totals."),
            ("Known template gap", "C 81.00 has no 6M-1Y applicable-factor cell for AT1, Tier 2 and other capital "
             "instruments, and its standard factor there is 0%; the CRR gives 50% (Art. 428l(d)). The benchmark "
             "applies 50% and the FACTOR check names it."),
            ("Sheets", None),
            ("Params / Positions / Derivatives / BankCells", "Inputs (yellow cells)."),
            ("Results", "Status, run class, ASF, RSF, NSFR, the counts and C 84.00."),
            ("C80 / C81", "Benchmark replica of C 80.00 and C 81.00: amounts, regulatory factor, applied factor "
             "(effective, where amounts exist) and stable funding."),
            ("PositionCalc", "Every position and derivative input: row, bucket, encumbrance, factor, stable "
             "funding, status."),
            ("Reconciliation", "Attribution and every check, cell by cell: filter Result for DIFF and MISSING; "
             "sort Impact for the factor differences that matter."),
            ("Checks / TestCatalogue", "Diagnostics of the last run; regression of the demo against the "
             "independent Python reference (tests/derivations/prototype/nsfr_reference.py)."),
            ("Status", None),
            ("Prototype", "Not for regulatory reporting. Factors verified against the CRR consolidated version "
             "02013R0575-20260626 and the templates of Implementing Regulation (EU) 2024/3117 (#132); the factor "
             "of non-performing off-balance-sheet items is unresolved. Simplified NSFR (C 82.00 / C 83.00), "
             "consolidation, currencies and national discretions are out of scope. The demo data are synthetic."),
        ]

    # -- Params -----------------------------------------------------------------------------------

    def params(self) -> None:
        """The contract's run settings, then the factor, category and summary tables, each as long as needed."""
        ws = self.run_settings()
        f = self.f
        ws.write(FT - 1, 2, "Factor table - C 80.00 and C 81.00 rows (version " + TABLES["parameter_version"] + ")",
                 f["section"])
        self.headers(ws, FT, 2, ["Template", "Row", "ID", "Item", "Kind", "Amount cells", "Factor cells",
                                 "Reg <6M", "Reg 6M-1Y", "Reg >=1Y", "Reg HQLA", "Applied <6M", "Applied 6M-1Y",
                                 "Applied >=1Y", "Applied HQLA", "Reference", "Children"], "hdr_in")
        ws.set_row(FT, 30)
        self.name("hdrFactors", ws, FT, 2)
        for i, row in enumerate(ROWS):
            rr = FT + 1 + i
            applied = OVR.get(f"{row['template']}|{row['id']}", row["regulatory"])
            vals = [row["template"], row["row"], row["id"], row["item"], row["kind"], row["amount_buckets"],
                    row["factor_buckets"]]
            for c, v in enumerate(vals):
                ws.write_string(rr, 2 + c, v, f["desc_b"] if (row["kind"] == "AGG" and c == 5) else
                                (f["code"] if c < 3 else f["desc"]))
            for b in range(4):
                cell_ok = "123H"[b] in row["amount_buckets"]
                leaf = row["kind"] in ("LEAF", "APPL") and cell_ok
                rv, av = row["regulatory"][b], applied[b]
                if rv is not None:
                    ws.write_number(rr, 9 + b, rv, f["fix_pct"])
                else:
                    ws.write_blank(rr, 9 + b, None, f["fix_pct"] if leaf else f["grey"])
                if leaf and av is not None:
                    ws.write_number(rr, 13 + b, av, f["in_pct"])
                else:
                    ws.write_blank(rr, 13 + b, None, f["in_pct"] if leaf else f["grey"])
            ws.write_string(rr, 17, row["reference"], f["ref"])
            ws.write_string(rr, 18, ",".join(row["children"]), f["ref"])
        ft_end = FT + len(ROWS)
        ws.data_validation(FT + 1, 13, ft_end, 16, {"validate": "decimal", "criteria": "between", "minimum": 0,
                                                    "maximum": 1, "error_title": "Factor",
                                                    "error_message": "Enter a decimal from 0 to 1 (5% = 0.05)."})
        ws.conditional_format(FT + 1, 13, ft_end, 16, {
            "type": "formula",
            "criteria": f"=AND(ISNUMBER(J{FT + 2}),ISNUMBER(N{FT + 2}),ABS(N{FT + 2}-J{FT + 2})>1E-12)",
            "format": f["cf_warn"]})
        ct = ft_end + 4
        ws.write(ct - 1, 2, "Category table - classification of positions", f["section"])
        self.headers(ws, ct, 2, ["Category", "Description", "Template", "Bucket rule", "Undated bucket",
                                 "Row unencumbered or <6M", "Row encumbered 6M-1Y", "Row encumbered >=1Y",
                                 "Memo row", "Reference"], "hdr_in")
        ws.set_row(ct, 30)
        self.name("hdrCategories", ws, ct, 2)
        for i, cat in enumerate(CATS):
            vals = [cat["category"], cat["description"], cat["template"], cat["bucket_rule"], cat["undated"],
                    *cat["row_ids"], cat["memo_id"], cat["reference"]]
            for c, v in enumerate(vals):
                ws.write_string(ct + 1 + i, 2 + c, v, f["code"] if c == 0 else f["desc"])
        ct_end = ct + len(CATS)
        self.wb.define_name("CategoryList", f"='Params'!$C${ct + 2}:$C${ct_end + 1}")
        st = ct_end + 4
        ws.write(st - 1, 2, "Summary map - C 84.00", f["section"])
        self.headers(ws, st, 2, ["Row", "ID", "Item", "Measure", "Plus (Template|ID; ...)", "Minus"], "hdr_in")
        self.name("hdrSummary", ws, st, 2)
        for i, s in enumerate(SUMM):
            vals = [s["row"], s["id"], s["item"], s["measure"], ";".join(s["plus"]), ";".join(s["minus"])]
            for c, v in enumerate(vals):
                ws.write_string(st + 1 + i, 2 + c, v, f["code"] if c < 2 else f["desc"])
        ws.freeze_panes(FT + 1, 5)

    # -- inputs -----------------------------------------------------------------------------------

    def demo_inputs(self) -> None:
        """The demo's run settings, positions, netting sets and bank figures, with the buttons of each sheet."""
        self.demo_settings()
        self.demo_derivatives(self.demo_positions())
        self.demo_bank()

    def demo_settings(self) -> None:
        f = self.f
        settings = {"contract_version": "2.1.0", "profile_id": P["ProfileID"], "profile_version": "1",
                    "register_version": "1", "parameter_set_id": "prototype-demo", "parameter_set_version": "1",
                    "as_of_date": iso(P["ReportingDate"]), "reporting_entity_id": "SYNTHETIC-DEMO-BANK",
                    "basis": "individual", "reporting_currency": P["ReportingCurrency"], "amount_unit": "units",
                    "source_system": "prototype-demo", "extracted_at": f"{P['ReportingDate']}T18:00:00Z"}
        params = self.ws("Params")
        for i, (code, _desc, style, _values) in enumerate(base.RUN_SETTINGS):
            value = settings[code]
            if isinstance(value, dt.datetime):
                params.write_datetime(4 + i, 3, value, f[style])
            else:
                params.write_string(4 + i, 3, value, f[style])

    def demo_positions(self) -> dict[str, list[Any]]:
        """Write the demo positions; return the derivative inputs grouped by netting set."""
        f = self.f
        tables = make_fixture.ref.Tables(TABLES, OVR)
        pos = self.ws("Positions")
        sets: dict[str, list[Any]] = {}
        row = 5
        for p in DEMO["positions"]:
            if p[2] in DERIVATIVE_INPUTS:
                set_id, column = DERIVATIVE_INPUTS[p[2]]
                entry = sets.setdefault(set_id, [set_id, "Synthetic netting set", p[4], None, None, None, None, []])
                entry[column] = p[3]
                entry[7].append(p[0])
                continue
            if p[7] or p[8] is not None:
                raise SystemExit(f"{p[0]}: the contract has no bucket or factor override")
            record = make_fixture.position_row(p, tables.cats[p[2]])
            for c, (field, _w, style, _v) in enumerate(base.POSITION_COLUMNS):
                value = record[field]
                if field == "amount":
                    pos.write_number(row, 2 + c, float(value), f[style])
                elif field.endswith("_date"):
                    if value:
                        pos.write_datetime(row, 2 + c, iso(value), f[style])
                elif value:
                    pos.write_string(row, 2 + c, value, f[style])
            row += 1
        self.buttons(pos, 3, 7, [("Run benchmark", "RunNSFR")])
        pos.set_row(3, 28)
        return sets

    def demo_derivatives(self, sets: dict[str, list[Any]]) -> None:
        f = self.f
        drv = self.ws("Derivatives")
        for i, (set_id, desc, ccy, *amounts, ids) in enumerate(sets[k] for k in sorted(sets)):
            values = [set_id, desc, ccy, *amounts, "demo-positions.json:" + "+".join(ids)]
            for c, ((_field, _w, style, _v), value) in enumerate(zip(base.DERIVATIVE_COLUMNS, values, strict=True)):
                if isinstance(value, (int, float)):
                    drv.write_number(5 + i, 2 + c, value, f[style])
                elif value is not None:
                    drv.write_string(5 + i, 2 + c, value, f[style])

    def demo_bank(self) -> None:
        f = self.f
        bank = self.ws("BankCells")
        bank.write_string(4, 3, "units", f["in_ctr"])
        for i, (t, rw, col, val) in enumerate(BANK["cells"]):
            rr = 10 + i
            for c, v in enumerate((t, rw, col)):
                bank.write_string(rr, 2 + c, v, f["in_ctr"])
            bank.write_number(rr, 5, val, f["in_amt"])
            bank.write_string(rr, 6, "demo", f["in_txt"])
        self.buttons(bank, 3, 6, [("Import bank workbook", "ImportBankWorkbook"), ("Import bank CSV", "ImportBankCsv")])
        self.buttons(bank, 6, 6, [("Clear bank figures", "ClearBankCells"), ("Run benchmark", "RunNSFR")])

    # -- outputs ----------------------------------------------------------------------------------

    def demo_outputs(self) -> None:
        """Buttons, and the row labels and formats the host fills; the host rewrites the labels at each run."""
        f = self.f
        res = self.ws("Results")
        self.buttons(res, 2, 5, [("Run benchmark", "RunNSFR"), ("Clear outputs", "ClearOutputs")])
        res.set_row(2, 28)
        for i, s in enumerate(SUMM):
            rr = SH + 1 + i
            bold = s["id"] in ("1", "2", "3")
            res.write_string(rr, 2, s["row"], f["code"])
            res.write_string(rr, 3, s["id"], f["code"])
            res.write_string(rr, 4, s["item"], f["desc_b"] if bold else f["desc"])
            for c in range(4):
                res.write_blank(rr, 5 + c, None, f["out_pct2"] if c == 3 else (f["out_amt_b"] if bold else
                                                                               f["out_amt"]))
        for sheet, template, nb in (("C80", "C 80.00", 4), ("C81", "C 81.00", 3)):
            ws = self.ws(sheet)
            for i, row in enumerate(r for r in ROWS if r["template"] == template):
                rr = 7 + i
                bold = row["kind"] == "AGG" and row["id"].count(".") <= 1
                ws.write_string(rr, 2, row["row"], f["code"])
                ws.write_string(rr, 3, row["id"], f["code"])
                ws.write_string(rr, 4, "   " * row["id"].count(".") + row["item"], f["desc_b"] if bold else f["desc"])
                for b in range(nb):
                    has = "123H"[b] in row["amount_buckets"]
                    fac = row["kind"] in ("LEAF", "APPL", "MEMO") and has
                    ws.write_blank(rr, 5 + b, None, (f["out_amt_b"] if bold else f["out_amt"]) if has else f["grey"])
                    ws.write_blank(rr, 5 + nb + b, None, f["out_pct"] if fac else f["grey"])
                    ws.write_blank(rr, 5 + 2 * nb + b, None, f["out_pct"] if fac else f["grey"])
                ws.write_blank(rr, 5 + 3 * nb, None, f["out_amt_b"] if bold else f["out_amt"])
        self.buttons(self.ws("Reconciliation"), 2, 9, [("Run benchmark", "RunNSFR")])

    # -- tests ------------------------------------------------------------------------------------

    def demo_tests(self) -> None:
        """The demo's expected values against the cells the run writes."""
        f = self.f
        tc = self.ws("TestCatalogue")
        tc.write(2, 2, "Demo results against the independent Python reference (tests/derivations/prototype/"
                 "nsfr_reference.py). Valid only for the demo inputs as delivered.", f["note"])
        e = EXPECTED
        tests: list[tuple[str, Any, str, str]] = [
            ("Status", e["status"], "=Results!$D$6", "text"), ("Run class", e["run_class"], "=Results!$D$7", "text"),
            ("ASF", e["ASF"], "=Results!$D$10", "num"), ("RSF", e["RSF"], "=Results!$D$11", "num"),
            ("NSFR", e["NSFR"], "=Results!$D$12", "num")]
        for i, s in enumerate(SUMM):
            if s["measure"] == "NSFR":
                tests.append((f"C 84.00 r{s['row']} ratio", e["NSFR"], f"=Results!$I${SH + 2 + i}", "num"))
                continue
            amt, val = e["summary"][s["row"]]
            col = "G" if s["measure"] == "RSF" else "H"
            tests.append((f"C 84.00 r{s['row']} amount", amt, f"=Results!$F${SH + 2 + i}", "num"))
            tests.append((f"C 84.00 r{s['row']} {s['measure']}", val, f"=Results!${col}${SH + 2 + i}", "num"))
        for template, sheet, scol in (("C 80.00", "C80", "R"), ("C 81.00", "C81", "O")):
            for i, row in enumerate(r for r in ROWS if r["template"] == template):
                tests.append((f"{template} r{row['row']} ({row['id']}) stable funding",
                              e["rows"][f"{template}|{row['row']}"], f"={sheet}!${scol}${8 + i}", "num"))
        span = f"$6:$K${5 + INPUT_ROWS}"
        for pid, (bucket, _rowcode, factor, _sfv) in e["positions"].items():
            if factor is None:
                continue
            match = f'MATCH("{pid}",PositionCalc!$C$6:$C${5 + INPUT_ROWS},0)'
            tests.append((f"{pid} factor", factor, f"=INDEX(PositionCalc!$K{span},{match})", "num"))
            tests.append((f"{pid} bucket", bucket, f"=INDEX(PositionCalc!$H$6:$H${5 + INPUT_ROWS},{match})", "text"))
        for li, lvl in enumerate(["reported", "reperformed", "restated", "benchmark"]):
            for ci, m in enumerate(["ASF", "RSF", "NSFR"]):
                tests.append((f"Reconciliation {lvl} {m}", e["headline"][lvl][ci],
                              f"=Reconciliation!${'IJK'[ci]}${6 + li}", "num"))
        for i, chk in enumerate(["ARITHMETIC", "FACTOR", "AMOUNT", "STABLE FUNDING"]):
            for c, result in enumerate(["MATCH", "DIFF", "MISSING", "INFO"]):
                tests.append((f"Reconciliation count {chk} {result}", e["counts"].get(f"{chk}|{result}", 0),
                              f"=Reconciliation!${'IJKL'[c]}${CK + 2 + i}", "num"))
        for k, (desc, exp, formula, kind) in enumerate(tests):
            rr = 6 + k
            tc.write(rr, 2, f"T-{k + 1:03d}", f["code"])
            tc.write(rr, 3, desc, f["desc"])
            if kind == "num":
                style = f["out_amt"] if abs(exp) >= 2 else f["dec6"]
                tc.write_number(rr, 4, exp, style)
                tc.write_formula(rr, 5, formula, style)
                tc.write_formula(rr, 6, f'=IF(ISNUMBER(F{rr + 1}),IF(ABS(F{rr + 1}-E{rr + 1})<=1E-6*MAX(1,'
                                 f'ABS(E{rr + 1})),"PASS","FAIL"),"FAIL")', f["out_txt"])
            else:
                tc.write_string(rr, 4, exp, f["out_txt"])
                tc.write_formula(rr, 5, formula, f["out_txt"])
                tc.write_formula(rr, 6, f'=IF(F{rr + 1}=E{rr + 1},"PASS","FAIL")', f["out_txt"])
            tc.write(rr, 7, "nsfr_reference.py", f["ref"])
        last = 6 + len(tests)
        tc.write_formula(3, 3, f'=COUNTIF(G7:G{last},"PASS")&" of {len(tests)} PASS"', f["desc_b"])
        tc.conditional_format(6, 6, last, 6, {"type": "cell", "criteria": "==", "value": '"PASS"',
                                              "format": f["cf_pass"]})
        tc.conditional_format(6, 6, last, 6, {"type": "cell", "criteria": "==", "value": '"FAIL"',
                                              "format": f["cf_fail"]})
        self.tests = len(tests)


def main() -> int:
    OUT.parent.mkdir(parents=True, exist_ok=True)
    builder = DemoBuilder(OUT)
    builder.build()
    print(f"written {OUT.relative_to(ROOT)}: {len(ROWS)} factor rows, {len(CATS)} categories, "
          f"{len(DEMO['positions'])} demo positions, {len(BANK['cells'])} bank cells, {builder.tests} tests")
    return 0


if __name__ == "__main__":
    sys.exit(main())
