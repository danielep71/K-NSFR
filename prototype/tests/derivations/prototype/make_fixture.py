"""Write the prototype's demo as the numerical fixture tests/fixtures/prototype-demo (FX-0002, #136).

The expected results come from nsfr_reference.py, which shares no code with the
VBA: its engine runs on the demo positions that contract 2.1.0 and the fixture
rules can hold. The parameter set cites, for every category and row, the S-01
locators that regulatory-tables.verification.json records (#132).

Positions left out, with the reason recorded in the fixture's description:
derivative inputs (the fixture rules hold no derivatives table), positions on a
row whose factor the competent authority sets, and a position with a bucket
override, which contract 2.0.0 removed (ADR-014).

Usage:
    python prototype/tests/derivations/prototype/make_fixture.py           # write the fixture
    python prototype/tests/derivations/prototype/make_fixture.py --check   # compare with the committed one
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import nsfr_reference as ref

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[3]
TARGET = ROOT / "tests" / "fixtures" / "prototype-demo"
VERIFICATION = json.loads((HERE / "regulatory-tables.verification.json").read_text())
BUCKET_KEYS = ("lt_6m", "6m_1y", "ge_1y", "hqla")
UNDATED = {"": "", "1": "lt_6m", "2": "6m_1y", "3": "ge_1y"}
RUN_FIELDS = ["contract_version", "profile_id", "profile_version", "register_version", "parameter_set_id",
              "parameter_set_version", "as_of_date", "reporting_entity_id", "basis", "reporting_currency",
              "amount_unit", "source_system", "extracted_at", "bank_amount_unit", "bank_abs_tolerance",
              "bank_rel_tolerance", "bank_factor_tolerance"]
POSITION_FIELDS = ["record_id", "side", "item_type", "description", "amount", "currency", "maturity_kind",
                   "maturity_date", "category", "encumbered", "encumbrance_end_date", "counterparty_type",
                   "transaction_type", "source_record"]
FINANCIAL = ("SFT_FC_", "LOAN_FC_", "FC_")
BANDS_LOCATOR = ("Article 428q (residual maturity) and Articles 428k to 428o and 428r to 428ah (less than six "
                 "months, six months to less than one year, one year or more)")


def leave_out(t: ref.Tables, position: list[Any]) -> str:
    """Why a demo position stays out of the fixture, or an empty text."""
    pid, _desc, cat, _amount, _ccy, _mat, _enc, override, factor_override, _c = position
    category = t.cats[cat]
    if category["bucket_rule"] == "DERIVATIVE":
        return "a derivative input"
    if any(t.by_id[(category["template"], r)]["kind"] == "APPL" for r in category["row_ids"] if r):
        return "a row whose factor the competent authority sets"
    if override or factor_override is not None:
        return "a bucket or factor override"
    return ""


def locator(template: str, ident: str) -> str:
    """The S-01 locators of a row, bucket by bucket, as one text."""
    entry = next(e for e in VERIFICATION["rows"] if e["template"] == template and e["id"] == ident)
    parts = []
    for name, loc in zip(("below 6 months", "6 months to 1 year", "1 year or more", "HQLA"),
                         entry.get("locators") or [], strict=False):
        if loc:
            parts.append(f"{loc.replace('S-01 ', '')} ({name})")
    return "; ".join(parts)


def number(value: Any) -> str:
    return format(Decimal(str(value)).normalize(), "f")


def position_row(position: list[Any], category: dict[str, Any]) -> dict[str, str]:
    pid, desc, cat, amount, ccy, mat, enc, _o, _f, _c = position
    asf = category["template"] == "C 81.00"
    item = ("own_funds" if cat.startswith("CAP_") else "liability") if asf else \
        ("off_balance_sheet" if cat.startswith("OBS_") else "asset")
    financial = cat.startswith(FINANCIAL)
    return {"record_id": pid, "side": "asf" if asf else "rsf", "item_type": item, "description": desc,
            "amount": number(amount), "currency": ccy, "maturity_kind": "dated" if mat else "no_stated_maturity",
            "maturity_date": mat, "category": cat, "encumbered": "true" if enc else "false",
            "encumbrance_end_date": enc,
            "counterparty_type": "not_applicable" if item == "own_funds" else ("financial_customer" if financial
                                                                             else "other"),
            "transaction_type": "secured_lending" if cat.startswith("SFT_") else "none",
            "source_record": f"demo-positions.json:{pid}"}


def csv_text(fields: list[str], rows: list[dict[str, str]]) -> str:
    out = io.StringIO()
    writer = csv.DictWriter(out, fieldnames=fields, lineterminator="\n")
    writer.writeheader()
    writer.writerows(rows)
    return out.getvalue()


def fixed(value: Decimal, places: int) -> str:
    return format(value.quantize(Decimal(1).scaleb(-places)), "f")


def build() -> dict[str, str]:
    params = ref.DEMO["params"]
    t = ref.Tables(ref.TABLES, params["applied_overrides"])
    kept: list[tuple[list[Any], str]] = []
    left: list[tuple[list[Any], str]] = []
    for position in ref.DEMO["positions"]:
        reason = leave_out(t, position)
        (left if reason else kept).append((position, reason))
    positions = [p for p, _ in kept]
    eng = ref.run_engine(t, params, positions)
    if eng["status"] != "VALID":
        raise SystemExit(f"the reference rejects the fixture positions: {eng['status']} {eng['errors']}")
    asf, rsf = eng["summary"]["ASF"], eng["summary"]["RSF"]
    cats = sorted({p[2] for p in positions})
    rows_used: dict[tuple[str, str], dict[str, Any]] = {}
    categories = []
    for code in cats:
        c = t.cats[code]
        for ident in c["row_ids"]:
            rows_used[(c["template"], ident)] = t.by_id[(c["template"], ident)]
        categories.append({"category": code, "side": "asf" if c["template"] == "C 81.00" else "rsf",
                           "description": c["description"], "template": c["template"],
                           "bucket_rule": c["bucket_rule"], "undated_bucket": UNDATED[c["undated"]],
                           "rows": c["row_ids"], "source_id": "S-01",
                           "locator": locator(c["template"], c["row_ids"][0])})
    rows = []
    for (template, ident), r in sorted(rows_used.items()):
        factors = {BUCKET_KEYS[b]: number(f) for b, f in enumerate(r["regulatory"]) if f is not None}
        rows.append({"template": template, "row_id": ident, "factors": factors, "source_id": "S-01",
                     "locator": locator(template, ident)})
    parameters = {"parameter_set_id": "prototype-demo", "parameter_set_version": 1, "profile_id": "eu-crr-standard",
                  "register_version": 1, "effective_from": params["ReportingDate"], "review_status": "draft",
                  "bands": {"months": [6, 12], "source_id": "S-01", "locator": BANDS_LOCATOR},
                  "categories": categories, "rows": rows}
    run = {"contract_version": "2.1.0", "profile_id": "eu-crr-standard", "profile_version": "1",
           "register_version": "1", "parameter_set_id": "prototype-demo", "parameter_set_version": "1",
           "as_of_date": params["ReportingDate"], "reporting_entity_id": "SYNTHETIC-DEMO-BANK",
           "basis": "individual", "reporting_currency": params["ReportingCurrency"], "amount_unit": "units",
           "source_system": "prototype-demo", "extracted_at": f"{params['ReportingDate']}T18:00:00Z",
           **{name: "" for name in RUN_FIELDS[13:]}}
    calc = {c["id"]: c for c in eng["calc"]}
    weighted = [{"record_id": p[0], "amount": number(p[3]), "factor": number(calc[p[0]]["factor"]),
                 "weighted": number(calc[p[0]]["sf"])} for p in positions]
    source = (HERE / "nsfr_reference.py").read_bytes()
    left_text = "; ".join(f"{p[0]} ({reason})" for p, reason in left)
    fixture: dict[str, Any] = {
        "fixture_schema_version": 2, "fixture_id": "FX-0002",
        "title": "Prototype demo: synthetic positions with factors cited from S-01",
        "kind": "validation", "contract_version": "2.1.0",
        "inputs": {"run": "run.csv", "positions": "positions.csv", "parameters": "parameters.json"},
        "provenance": {
            "data": "synthetic", "author": "danielep71", "created": "2026-12-07",
            "sources": ["S-01 Articles 428k to 428ah, consolidated version 02013R0575-20260626, as verified in #132"],
            "note": f"The {len(positions)} positions of the prototype's synthetic demo that contract 2.1.0 and the "
                    f"fixture rules can hold. Left out: {left_text}."},
        "derivation": {
            "method": "independent-tool", "independent_of_implementation": True,
            "description": "Derived by the prototype's Python reference nsfr_reference.py (SHA-256 "
                           f"{hashlib.sha256(source).hexdigest()}), which shares no code with the VBA, with: python "
                           "prototype/tests/derivations/prototype/make_fixture.py. Each weighted amount is the "
                           "reference's amount x factor; the totals are their exact sums by side; the ratio is ASF / "
                           "RSF rounded half-even once to six decimals.",
            "weighted": weighted,
            "available_stable_funding": fixed(asf, 8), "required_stable_funding": fixed(rsf, 8)},
        "expected": {"status": "ok", "input_fingerprint": "", "available_stable_funding": fixed(asf, 8),
                     "required_stable_funding": fixed(rsf, 8), "ratio": fixed(ref.ratio(asf, rsf), 6),
                     "diagnostics": []},
        "comparison": {"default": "exact", "exceptions": []},
        "review": {"status": "draft", "reviewer": None, "date": None},
        "execution": recorded_execution(),
    }
    files = {"run.csv": csv_text(RUN_FIELDS, [run]),
             "positions.csv": csv_text(POSITION_FIELDS, [position_row(p, t.cats[p[2]]) for p in positions]),
             "parameters.json": json.dumps(parameters, indent=1) + "\n"}
    fixture["expected"]["input_fingerprint"] = fingerprint(files)
    files["fixture.json"] = json.dumps(fixture, indent=1) + "\n"
    return files


def recorded_execution() -> dict[str, Any]:
    """The committed fixture's runs: a run is recorded host evidence, never derived here."""
    committed = TARGET / "fixture.json"
    if committed.exists():
        return dict(json.loads(committed.read_text())["execution"])
    return {"status": "not-executed", "runs": []}


def fingerprint(files: dict[str, str]) -> str:
    """The input fingerprint, as the contract checker computes it."""
    sys.path.insert(0, str(ROOT / "tools"))
    import check_contracts as contracts  # type: ignore[import-not-found]  # noqa: PLC0415

    schema = contracts.load_schema(ROOT)
    tables = {name: (list(rows[0]), [dict(zip(rows[0], r, strict=True)) for r in rows[1:]])
              for name, rows in (("run", list(csv.reader(io.StringIO(files["run.csv"])))),
                                 ("positions", list(csv.reader(io.StringIO(files["positions.csv"])))))}
    return str(contracts.fingerprint(schema, tables))


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true", help="compare with the committed fixture")
    args = ap.parse_args()
    files = build()
    if args.check:
        stale = [name for name, text in files.items()
                 if not (TARGET / name).exists() or (TARGET / name).read_text() != text]
        print("stale: " + ", ".join(stale) if stale else "fixture up to date")
        return 1 if stale else 0
    TARGET.mkdir(parents=True, exist_ok=True)
    for name, text in files.items():
        (TARGET / name).write_text(text)
    print(f"written {TARGET}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
