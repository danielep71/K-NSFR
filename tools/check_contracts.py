#!/usr/bin/env python3
"""Validate the NSFR input contract, its documentation and its synthetic examples.

This is the reference validation of docs/contracts/CONTRACTS.md: it checks the
form of an input, never a regulatory result. It computes reconciliation totals
of the input tables and the input fingerprint; it applies no factor.

This Source Code Form is subject to the terms of the Mozilla Public
License, v. 2.0. If a copy of the MPL was not distributed with this
file, You can obtain one at https://mozilla.org/MPL/2.0/.
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import re
import sys
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, localcontext
from pathlib import Path
from typing import Any

CONTRACTS = Path("docs/contracts")
SCHEMA = CONTRACTS / "nsfr-contract-v2.json"
DOCUMENT = CONTRACTS / "CONTRACTS.md"
EXAMPLES = CONTRACTS / "examples"
IDENTIFIER = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$")
CURRENCY = re.compile(r"^[A-Z]{3}$")
TIMESTAMP = re.compile(r"^[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}Z$")
POSITIVE_INTEGER = re.compile(r"^[1-9][0-9]{0,8}$")
SCALE = Decimal("0.0001")
PLACES = {"amount": 4, "fraction": 6, "bank_value": 10}  # canonical decimals of each numeric type
LIMIT = Decimal(10) ** 15  # an amount has at most 15 integer digits
PRECISION = 60  # exact for any sum of contract amounts
WIDTH = "#cells"  # marks a row whose cell count differs from its header
SIDES = {"own_funds": "asf", "liability": "asf", "asset": "rsf", "off_balance_sheet": "rsf"}
ORDER = ("run", "positions", "derivatives", "bank_cells")
FAIR_VALUES = ("positive_fair_value", "negative_fair_value")
DERIVATIVE_AMOUNTS = (*FAIR_VALUES, "variation_margin_received", "variation_margin_posted")

Row = dict[str, str]
Table = tuple[list[str], list[Row]]


@dataclass(frozen=True, order=True)
class Diagnostic:
    code: str
    record_id: str
    field: str

    def as_dict(self) -> dict[str, str]:
        return {"code": self.code, "record_id": self.record_id, "field": self.field}


def load_schema(root: Path) -> dict[str, Any]:
    data: dict[str, Any] = json.loads((root / SCHEMA).read_text(encoding="utf-8"))
    return data


def read_table(path: Path) -> Table:
    with path.open(encoding="utf-8", newline="") as handle:
        reader = csv.reader(handle)
        rows = list(reader)
    if not rows:
        return [], []
    header, body = rows[0], rows[1:]
    table = []
    for values in body:
        row = dict(zip(header, values, strict=False))
        if len(values) != len(header):
            row[WIDTH] = str(len(values))
        table.append(row)
    return header, table


def read_input(schema: Mapping[str, Any], directory: Path) -> dict[str, Table]:
    """The input tables of one directory; an optional table is supplied when its file exists."""
    tables = {}
    for name, spec in schema["tables"].items():
        path = directory / spec["file"]
        if path.exists() or not spec.get("optional"):
            tables[name] = read_table(path)
    return tables


def parse_date(value: str) -> date | None:
    try:
        return date.fromisoformat(value) if re.fullmatch(r"[0-9]{4}-[0-9]{2}-[0-9]{2}", value) else None
    except ValueError:
        return None


def timestamp_ok(value: str) -> bool:
    if not TIMESTAMP.match(value):
        return False
    try:
        datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        return False
    return True


def amount_code(value: str, pattern: str) -> str | None:
    """The diagnostic for an amount, or None when it is valid."""
    try:
        number = Decimal(value)
    except InvalidOperation:
        return "NSFR-E004"
    if not number.is_finite():
        return "NSFR-E004"
    if number < 0:
        return "NSFR-E005"
    if number >= LIMIT:
        return "NSFR-E016"
    exponent = number.as_tuple().exponent
    if isinstance(exponent, int) and exponent < -4:
        return "NSFR-E006"
    return None if re.match(pattern, value) else "NSFR-E002"


def value_code(spec: Mapping[str, Any], value: str, schema: Mapping[str, Any]) -> str | None:
    """The diagnostic for one present value, judged by its declared type."""
    kind = spec["type"]
    if kind == "enum":
        if value in spec["values"]:
            return None
        return "NSFR-E012" if value in spec.get("unsupported", []) else "NSFR-E002"
    if kind == "amount":
        return amount_code(value, schema["amount"]["pattern"])
    checks: dict[str, Callable[[], bool]] = {
        "identifier": lambda: bool(IDENTIFIER.match(value)),
        "integer": lambda: bool(POSITIVE_INTEGER.match(value)),
        "date": lambda: parse_date(value) is not None,
        "timestamp": lambda: timestamp_ok(value),
        "currency": lambda: bool(CURRENCY.match(value)),
        "text": lambda: bool(value.strip()),
        "fraction": lambda: bool(re.match(schema["fraction"]["pattern"], value)),
        "code": lambda: bool(re.match(schema["code"]["pattern"], value)),
        "bank_value": lambda: (value == schema["bank_value"]["error"]
                               or bool(re.match(schema["bank_value"]["pattern"], value))),
    }
    return None if checks[kind]() else "NSFR-E002"


def condition(rule: str, row: Row, supplied: frozenset[str]) -> tuple[bool, bool]:
    """Whether a conditional value is required, and whether it is allowed at all."""
    match = re.fullmatch(r"(only )?when (\w+) is (\w+)", rule)
    if not match:
        raise ValueError(f"unknown condition: {rule}")
    optional, subject, state = match.groups()
    holds = subject in supplied if state == "supplied" else row.get(subject) == state
    return holds and not optional, holds


def field_diagnostics(spec: Mapping[str, Any], row: Row, record_id: str,
                      schema: Mapping[str, Any], supplied: frozenset[str]) -> list[Diagnostic]:
    name = spec["name"]
    value = row.get(name, "")
    if spec["required"] is not True:
        required, allowed = condition(spec["required"], row, supplied)
        if (required and not value) or (value and not allowed):
            return [Diagnostic("NSFR-E011", record_id, name)]
        if not value:
            return []
    elif not value:
        return [Diagnostic("NSFR-E001", record_id, name)]
    code = value_code(spec, value, schema)
    return [Diagnostic(code, record_id, name)] if code else []


def header_diagnostics(header: list[str], fields: Sequence[Mapping[str, Any]], table: str) -> list[Diagnostic]:
    expected = [spec["name"] for spec in fields]
    return [] if header == expected else [Diagnostic("NSFR-E013", table, "header")]


def row_id(table: str, row: Row) -> str:
    """How a diagnostic names a row: its record or netting-set ID, or the bank cell."""
    if table == "bank_cells":
        return f"{row.get('template', '')} r{row.get('row', '')} c{row.get('column', '')}"
    if table == "derivatives":
        return row.get("netting_set_id", "") or "?"
    return row.get("record_id", "") or "?"


def position_diagnostics(row: Row, record_id: str, run: Row) -> list[Diagnostic]:
    found = currency_diagnostics(row, record_id, run)
    as_of = parse_date(run.get("as_of_date", ""))
    for name in ("maturity_date", "encumbrance_end_date"):
        when = parse_date(row.get(name, ""))
        if as_of and when and when < as_of:
            found.append(Diagnostic("NSFR-E008", record_id, name))
    item_side = SIDES.get(row.get("item_type", ""))
    if item_side and row.get("side") in ("asf", "rsf") and item_side != row.get("side"):
        found.append(Diagnostic("NSFR-E009", record_id, "item_type"))
    if row.get("side") == "asf" and row.get("encumbered") == "true":
        found.append(Diagnostic("NSFR-E017", record_id, "encumbered"))
    return found


def currency_diagnostics(row: Row, record_id: str, run: Row) -> list[Diagnostic]:
    if CURRENCY.match(row.get("currency", "")) and row.get("currency") != run.get("reporting_currency"):
        return [Diagnostic("NSFR-E007", record_id, "currency")]
    return []


def derivative_diagnostics(row: Row, record_id: str, run: Row, schema: Mapping[str, Any]) -> list[Diagnostic]:
    found = currency_diagnostics(row, record_id, run)
    pattern = schema["amount"]["pattern"]
    values = [row.get(name, "") for name in FAIR_VALUES]
    if all(amount_code(value, pattern) is None and Decimal(value) > 0 for value in values):
        found.append(Diagnostic("NSFR-E018", record_id, "negative_fair_value"))
    return found


def table_diagnostics(schema: Mapping[str, Any], name: str, table: Table, run: Row,
                      supplied: frozenset[str]) -> list[Diagnostic]:
    spec = schema["tables"][name]
    header, rows = table
    found = header_diagnostics(header, spec["fields"], name)
    seen: set[tuple[str, ...]] = set()
    for row in rows:
        record_id = row_id(name, row)
        key = tuple(row.get(field, "") for field in spec["key"])
        if key in seen:
            found.append(Diagnostic("NSFR-E003", record_id, spec["key"][-1]))
        seen.add(key)
        if WIDTH in row:
            found.append(Diagnostic("NSFR-E013", record_id, "cells"))
        for field in spec["fields"]:
            found += field_diagnostics(field, row, record_id, schema, supplied)
        if name == "positions":
            found += position_diagnostics(row, record_id, run)
        elif name == "derivatives":
            found += derivative_diagnostics(row, record_id, run, schema)
    return found


def validate(schema: Mapping[str, Any], tables: Mapping[str, Table]) -> list[Diagnostic]:
    """Every contract-stage diagnostic for one input, sorted."""
    supplied = frozenset(tables)
    run_header, run_rows = tables["run"]
    found = header_diagnostics(run_header, schema["tables"]["run"]["fields"], "run")
    if len(run_rows) != 1:
        found.append(Diagnostic("NSFR-E013", "run", "rows"))
    run = run_rows[0] if run_rows else {}
    found += [Diagnostic("NSFR-E013", "run", "cells") for row in run_rows if WIDTH in row]
    for spec in schema["tables"]["run"]["fields"]:
        found += field_diagnostics(spec, run, "run", schema, supplied)
    for name in ORDER[1:]:
        if name in tables:
            found += table_diagnostics(schema, name, tables[name], run, supplied)
    if not any(tables[name][1] for name in ORDER[1:] if name in tables):
        found.append(Diagnostic("NSFR-E019", "input", "rows"))
    return sorted(set(found))


def money(value: Decimal) -> str:
    return str(value.quantize(SCALE))


def canonical_value(kind: str, value: str, schema: Mapping[str, Any]) -> str:
    """A numeric value with its type's fixed decimals and no negative zero; any other value as is."""
    if kind not in PLACES or not value or (kind == "bank_value" and value == schema["bank_value"]["error"]):
        return value
    number = Decimal(value) + 0  # adding zero turns -0 into 0
    return str(number.quantize(Decimal(1).scaleb(-PLACES[kind])))


def reconciliation(tables: Mapping[str, Table]) -> dict[str, Any]:
    """Counts and amount totals of every table; no factor applied."""
    with localcontext() as context:
        context.prec = PRECISION
        return exact_reconciliation(tables)


def exact_reconciliation(tables: Mapping[str, Table]) -> dict[str, Any]:
    positions = tables["positions"][1]
    sides: dict[str, list[Any]] = {"asf": [0, Decimal(0)], "rsf": [0, Decimal(0)]}
    groups: dict[tuple[str, str], list[Any]] = {}
    for row in positions:
        amount = Decimal(row["amount"])
        for bucket in (sides[row["side"]], groups.setdefault((row["side"], row["category"]),
                                                              [0, Decimal(0)])):
            bucket[0] += 1
            bucket[1] += amount
    netting_sets = tables.get("derivatives", ([], []))[1]
    cells = tables.get("bank_cells", ([], []))[1]
    return {
        "record_count": len(positions),
        "sides": {side: {"count": count, "amount": money(total)}
                  for side, (count, total) in sides.items()},
        "categories": [{"side": side, "category": key, "count": count, "amount": money(total)}
                       for (side, key), (count, total) in sorted(groups.items())],
        "netting_sets": {"count": len(netting_sets),
                         **{name: money(sum((Decimal(row[name]) for row in netting_sets), Decimal(0)))
                            for name in DERIVATIVE_AMOUNTS}},
        "bank_cells": {template: sum(1 for row in cells if row["template"] == template)
                       for template in sorted({row["template"] for row in cells})},
    }


def canonical(schema: Mapping[str, Any], tables: Mapping[str, Table]) -> str:
    """The canonical text of a valid input: schema column order, rows by key, fixed decimals per type."""
    buffer = io.StringIO()
    writer = csv.writer(buffer, lineterminator="\n")
    for table in ORDER:
        if table not in tables:
            continue
        spec = schema["tables"][table]
        names = [field["name"] for field in spec["fields"]]
        kinds = {field["name"]: field["type"] for field in spec["fields"]}
        rows = [[canonical_value(kinds[name], row.get(name, ""), schema) for name in names]
                for row in tables[table][1]]
        key = [names.index(name) for name in spec.get("key", [])]
        rows.sort(key=lambda values: tuple(values[index] for index in key))
        buffer.write(f"[{table}]\n")
        writer.writerow(names)
        writer.writerows(rows)
    return buffer.getvalue()


def fingerprint(schema: Mapping[str, Any], tables: Mapping[str, Table]) -> str:
    with localcontext() as context:
        context.prec = PRECISION
        text = canonical(schema, tables)
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def evaluate_example(schema: Mapping[str, Any], directory: Path) -> dict[str, Any]:
    tables = read_input(schema, directory)
    diagnostics = validate(schema, tables)
    if diagnostics:
        return {"diagnostics": [d.as_dict() for d in diagnostics]}
    return {"diagnostics": [], "reconciliation": reconciliation(tables),
            "input_fingerprint": fingerprint(schema, tables)}


def section(text: str, anchor: str) -> str:
    """The text from an anchor to the next anchor."""
    start = text.find(f'<a id="{anchor}"></a>')
    if start < 0:
        return ""
    end = text.find("<a id=", start + 1)
    return text[start:] if end < 0 else text[start:end]


def document_problems(schema: Mapping[str, Any], text: str) -> list[str]:
    """Every field heads one row of its table's section; every diagnostic one row of the document."""
    problems = []
    for name, table in schema["tables"].items():
        body = section(text, table["section"])
        for spec in table["fields"]:
            count = len(re.findall(rf"^\| `{re.escape(spec['name'])}` \|", body, re.M))
            if count != 1:
                problems.append(f"{DOCUMENT}: `{spec['name']}` must head exactly one row of the "
                                f"{name} table, found {count}")
    for code in schema["diagnostics"]:
        count = len(re.findall(rf"^\| `{re.escape(code)}` \|", text, re.M))
        if count != 1:
            problems.append(f"{DOCUMENT}: `{code}` must head exactly one table row, found {count}")
    return problems


def check(root: Path) -> list[str]:
    schema = load_schema(root)
    problems = document_problems(schema, (root / DOCUMENT).read_text(encoding="utf-8"))
    directories = sorted(path for path in (root / EXAMPLES).iterdir() if path.is_dir())
    if not directories:
        problems.append(f"{EXAMPLES}: no examples")
    for directory in directories:
        expected = json.loads((directory / "expected.json").read_text(encoding="utf-8"))
        actual = evaluate_example(schema, directory)
        if actual != expected:
            name = directory.relative_to(root).as_posix()
            problems.append(f"{name}: result differs from expected.json:\n"
                            f"{json.dumps(actual, indent=2, sort_keys=True)}")
    return problems


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0] if __doc__ else None)
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument("--show", type=Path, help="print the result of one example directory")
    args = parser.parse_args(argv)
    root = args.root.resolve()
    if args.show:
        print(json.dumps(evaluate_example(load_schema(root), args.show), indent=2, sort_keys=True))
        return 0
    problems = check(root)
    for problem in problems:
        print(problem, file=sys.stderr)
    print(f"check_contracts: {len(problems)} problem(s)")
    return 1 if problems else 0


if __name__ == "__main__":
    raise SystemExit(main())
