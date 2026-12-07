<a id="nsfr-input-parameter-and-result-contracts"></a>

# 📐 NSFR input, parameter and result contracts

**K-NSFR** · [Overview](../../README.md) · [Documentation](../../README.md#documentation) · [Governance](../GOVERNANCE.md)

[![Stage](https://img.shields.io/badge/Stage-Prototype_setup-BF8700?style=flat-square)](../../README.md#status)

Contract version **2.1.0** for profile `eu-crr-standard` version 1 and
[source register](../methodology/SOURCE_REGISTER.md) version 1. Tracking: #9;
version 2.0.0: #135 (ADR-014); version 2.1.0: #134.

This document defines what the planned engine accepts and returns. The
machine-readable form is [nsfr-contract-v2.json](nsfr-contract-v2.json);
`tools/check_contracts.py` (gate `contracts`) checks that every field and
diagnostic below matches it and that the [examples](#synthetic-examples)
give their expected results. Contract validation checks the form of an
input. It never proves that a category or a result is regulatorily
correct; that belongs to the parameter set ([PROD-01](../BACKLOG.md#later-calculation-work))
and to independent validation (#10).

<a id="scope-of-version-2"></a>

## 📌 Scope of version 2

- One institution on an individual basis (ADR-009), one reporting currency,
  one as-of date per run.
- One record per position: an own-funds item, a liability, an asset or an
  off-balance-sheet item. A position is never split or netted by the
  contract.
- One record per derivative netting set (S-01 Article 428d), in its own
  table; a derivative is never a position.
- Optionally, the bank's own figures in the stable-funding templates
  C 80.00, C 81.00 and C 84.00, for the
  [reconciliation with a bank's figures](../SCOPE.md#bank-figure-reconciliation)
  (ADR-013).
- Not supported, and rejected with `NSFR-E012`: the consolidated basis,
  netted transactions (S-01 Article 428e), a derivative entered as a
  position, and the templates C 82.00 and C 83.00. Each needs its own
  decision and issue before admission.
- No value is inferred: a missing value is an error, never a zero or a
  default.

Version 2.0.0 replaces 1.0.0, which no engine implemented. A position names
a category of the parameter set instead of an article key; the run gains the
bank settings; the derivatives and bank-cell tables are new; the overrides
of a factor or a bucket do not exist, and a what-if run uses its own
parameter set. `NSFR-E010` (an article of the other side) is withdrawn with
the article key; its number is not reused. Version 2.1.0 adds `NSFR-E023`,
the rejection of an input beyond the engine's numeric range (#134).

<a id="input-tables"></a>

## 📥 Input tables

An input is UTF-8 CSV tables with a header row, the columns in the order
listed: `run.csv`, with exactly one row; `positions.csv`, with one row per
position; and, when supplied, `derivatives.csv` and `bank_cells.csv`. An
optional table is supplied when its file exists; a supplied table may have
no rows. An empty cell is a missing value. An input needs at least one
position, netting set or bank cell.

<a id="run-table"></a>

### Run

| Field | Type | Required | Meaning |
| --- | --- | --- | --- |
| `contract_version` | enum `2.0.0`, `2.1.0` | Yes | The contract the input follows; 2.1.0 only adds a diagnostic, so an input of 2.0.0 stays valid |
| `profile_id` | enum `eu-crr-standard` | Yes | The regulatory profile |
| `profile_version` | enum `1` | Yes | The profile version (ADR-009) |
| `register_version` | enum `1` | Yes | The source register version the parameter set cites |
| `parameter_set_id` | identifier | Yes | The parameter set holding the categories and factors |
| `parameter_set_version` | positive integer, 1 to 9 ASCII digits, no leading zero | Yes | Its version |
| `as_of_date` | date | Yes | The reporting date; every residual maturity is measured from it |
| `reporting_entity_id` | identifier | Yes | The institution reported on |
| `basis` | enum `individual` | Yes | `consolidated` is rejected in version 2 |
| `reporting_currency` | currency | Yes | The only currency of the run |
| `amount_unit` | enum `units` | Yes | Amounts of positions and netting sets are in units of the reporting currency, never thousands or millions |
| `source_system` | text | Yes | The system the input was extracted from |
| `extracted_at` | timestamp | Yes | When it was extracted, in UTC |
| `bank_amount_unit` | enum `units`, `thousands`, `millions` | When `bank_cells` is supplied, otherwise empty | The unit of the bank's amount cells; the bank's factors and ratio are never scaled |
| `bank_abs_tolerance` | amount | No; only when `bank_cells` is supplied | The absolute difference, in units, under which a bank amount matches; empty means an exact comparison |
| `bank_rel_tolerance` | fraction | No; only when `bank_cells` is supplied | The difference relative to the absolute bank amount under which it matches; not applied to a zero bank amount; empty means exact |
| `bank_factor_tolerance` | fraction | No; only when `bank_cells` is supplied | The absolute difference under which a bank factor or ratio matches; empty means exact |

The tolerances apply only to the comparison with the bank's figures. The
engine's own results stay exact (ADR-010).

<a id="positions-table"></a>

### Positions

| Field | Type | Required | Meaning |
| --- | --- | --- | --- |
| `record_id` | identifier | Yes | Stable, unique key of the position; never its row number |
| `side` | enum `asf`, `rsf` | Yes | Available or required stable funding |
| `item_type` | enum `own_funds`, `liability`, `asset`, `off_balance_sheet` | Yes | `own_funds` and `liability` belong to `asf`, the others to `rsf`; `derivative` is rejected: a derivative belongs in the derivatives table |
| `description` | text | Yes | A human-readable label; never parsed |
| `amount` | amount | Yes | The carrying amount, a non-negative decimal with at most four decimal places |
| `currency` | currency | Yes | Must equal `reporting_currency` |
| `maturity_kind` | enum `dated`, `no_stated_maturity` | Yes | Whether the position has a contractual maturity date |
| `maturity_date` | date | When `maturity_kind` is `dated`, otherwise empty | Contractual maturity; not before `as_of_date` |
| `category` | identifier | Yes | A category of the parameter set (see [categories](#categories)) |
| `encumbered` | enum `true`, `false` | Yes | Whether the position is encumbered at the as-of date; `true` only on the `rsf` side |
| `encumbrance_end_date` | date | When `encumbered` is `true`, otherwise empty | End of the encumbrance; not before `as_of_date` |
| `counterparty_type` | enum `financial_customer`, `other`, `not_applicable` | Yes | Needed for the S-01 Article 510 treatment of short-term transactions with financial customers |
| `transaction_type` | enum `secured_lending`, `capital_market_driven`, `unsecured`, `none` | Yes | `derivative` and `netted` are rejected |
| `source_record` | text | Yes | Lineage: the record in `source_system` the position comes from |

<a id="derivatives-table"></a>

### Derivatives

One row per netting set, with its fair values already netted within the set
(S-01 Article 428d). A netting set has a positive or a negative net fair
value, not both. Initial margin posted is a position.

| Field | Type | Required | Meaning |
| --- | --- | --- | --- |
| `netting_set_id` | identifier | Yes | Stable, unique key of the netting set |
| `description` | text | Yes | A human-readable label; never parsed |
| `currency` | currency | Yes | Must equal `reporting_currency` |
| `positive_fair_value` | amount | Yes | The net positive fair value of the set, or 0 |
| `negative_fair_value` | amount | Yes | The net negative fair value of the set as an absolute value, or 0 |
| `variation_margin_received` | amount | Yes | Variation margin received on the set |
| `variation_margin_posted` | amount | Yes | Variation margin posted on the set |
| `source_record` | text | Yes | Lineage: the record in `source_system` the netting set comes from |

How the netting sets are weighted, and which variation margin is eligible,
is the cited articles' and the parameter set's, not the contract's.

<a id="bank-cells-table"></a>

### Bank cells

One row per cell of the bank's own templates, as the
[template layout](#parameter-set) of the parameter set names it. The three
[import formats](../SCOPE.md#reconciliation-inputs) (typed into the
workbook, the CSV export and a bank workbook) all produce this table.

| Field | Type | Required | Meaning |
| --- | --- | --- | --- |
| `template` | enum `C 80.00`, `C 81.00`, `C 84.00` | Yes | The template; `C 82.00` and `C 83.00` are rejected |
| `row` | code | Yes | The row code, such as `0040` |
| `column` | code | Yes | The column code, such as `0010` |
| `value` | bank value | Yes | The bank's figure: an amount in `bank_amount_unit`, a factor or the ratio |
| `source` | text | Yes | Lineage: the cell or line the figure was read from |

The key is the template, row and column together.

<a id="value-types"></a>

### Value types

| Type | Form |
| --- | --- |
| identifier | 1 to 64 characters: a letter or digit, then letters, digits, `.`, `_` or `-` |
| date | ISO 8601 calendar date `YYYY-MM-DD` |
| timestamp | ISO 8601 UTC `YYYY-MM-DDThh:mm:ssZ` |
| currency | three upper-case letters (ISO 4217); the code list itself is not checked |
| amount | digits, optionally a point and one to four decimals; at most 15 integer digits; no sign, exponent, grouping or spaces. Positive and negative positions are told apart by `side` and `item_type`, never by sign |
| fraction | a decimal from 0 to 1 with at most six decimals |
| code | four digits, as the templates number their rows and columns |
| bank value | an optional minus sign, 1 to 15 digits, optionally a point and 1 to 10 decimals; or `ERROR` for a cell that holds a worksheet error in the bank's file |
| text | any non-empty text |

<a id="categories"></a>

### Categories

A category is defined by the parameter set, never by the contract. It names
its side, the register article that governs it, the template and the rows
the position enters, and its bucket rule. The contract checks only the form
of the code; the engine rejects a code the parameter set does not define,
and a category of the other side. The codes in the examples are synthetic
and state no treatment.

The contract carries dates, not residual maturities or bands: the engine
derives each residual maturity from `as_of_date` and `maturity_date` (or
`encumbrance_end_date`), and the band boundaries come, with their citations,
from the parameter set. A position with `no_stated_maturity` takes its
category's undated bucket, or is rejected when the category has none.

<a id="parameter-set"></a>

## ⚙️ Parameter set

A parameter set is versioned configuration, never input data. It carries
`parameter_set_id`, `parameter_set_version`, `profile_id`, `register_version`,
`effective_from`, `review_status` and:

- `bands`: the band boundaries in calendar months, with the register
  `source_id` and the `locator` they are taken from;
- `categories`: each with its `category`, `side`, `description`, `template`,
  `bucket_rule` (`MATURITY`, `HQLA`, `FIXED1`, `FIXED3`), `undated_bucket`
  (a bucket, or empty for none), the three `rows` it enters (unencumbered or
  encumbered for less than the first band, for less than the second, and
  beyond), and the `source_id` and `locator` of the article that governs it;
- `rows`: each template row with its `template`, `row_id`, the `factors` of
  its buckets (`lt_6m`, `6m_1y`, `ge_1y`, `hqla`; each a decimal from 0 to 1)
  and the `source_id` and `locator` of those factors.

`review_status` is `synthetic`, `draft`, `reviewed` or `what-if`. A
`what-if` set holds factors that differ from the regulatory ones; a result
computed with it carries `what_if` true and is never a regulatory figure.
The format under PROD-01 also carries the template layout that the
reconciliation needs: each row's code, parent and memo rows, its amount and
factor cells, and the C 84.00 map.

No regulatory parameter set exists in this repository yet. The synthetic set
of the neutral fixture FX-0001 and the draft set of FX-0002, whose factors
cite S-01 as verified in #132, are fixture data, not the reviewed set of
PROD-01 (ADR-011). Regulatory values are reviewed under
[PROD-01](../BACKLOG.md#later-calculation-work) and cited through the
register, as [AGENTS.md](../../AGENTS.md#what-the-documentation-describes)
requires. The engine rejects a run whose parameter set is unknown, does not
match the profile and register, or lacks a category or a factor that a
position needs.

<a id="result"></a>

## 📤 Result

A result has `status` `ok` or `rejected`, echoes the run identity
(`contract_version`, profile, register, parameter set, `as_of_date`,
`reporting_entity_id`) and carries:

- `what_if`, true when the parameter set is a `what-if` set;
- `input_fingerprint` and `configuration_fingerprint` (see
  [repeatability](#repeatability));
- when `ok`: `available_stable_funding`, `required_stable_funding` and
  `ratio`, plus the reconciliation below; without positions and netting
  sets, no totals and `NSFR-W002`;
- when bank cells are supplied: `bank_reconciliation`;
- `diagnostics`, possibly empty.

A contract-stage rejection carries no fingerprint; an engine-stage rejection
carries the input fingerprint. A `rejected` result carries no total and no
ratio. When required stable
funding is zero, the ratio is not reported and `NSFR-W001` explains why. The
[validation rules](../validation/VALIDATION.md#arithmetic-scale-and-rounding)
fix the reported scales: both totals with eight decimals, and the ratio as a
decimal with six decimals, rounded half-even once from the exact quotient.

<a id="reconciliation"></a>

### Reconciliation

Every result of a valid input reports, before any factor: the record count;
the count and amount total of each side; the count and amount total of each
pair of side and category; the count of netting sets and the total of each
of their amounts; and the count of bank cells per template. Totals are exact
decimal sums, shown with four decimals, computed with enough precision that
no input within the amount limits can overflow them. They let a reviewer tie
the input to the source system independently of the calculation. The
engine's numeric type must carry the same limits; the
[validation rules](../validation/VALIDATION.md#numeric-range) record its
range.

<a id="bank-reconciliation"></a>

### Bank reconciliation

`bank_reconciliation` reports the four levels of ASF, RSF and the ratio
(reported, re-performed, restated and benchmark) and the effects between
them, as the [scope](../SCOPE.md#bank-figure-reconciliation) defines them,
and one check per bank cell: `ARITHMETIC`, `FACTOR`, `AMOUNT` or
`STABLE FUNDING`, with the bank's figure scaled to units, the engine's, the
difference and a status `MATCH`, `DIFF`, `MISSING` or `ERROR`. A cell whose
value is `ERROR` is reported, never read as zero. The exact layout of this
part is settled when the reconciliation is admitted (#137).

<a id="diagnostics"></a>

## 🩺 Diagnostics

Each diagnostic names its code, the row (the `record_id`, the
`netting_set_id`, the bank cell as `template rROW cCOLUMN`, or `run`,
`input` or a table name for a table-level problem) and the field.
Contract-stage diagnostics come from validating the input alone;
engine-stage ones need the parameter set. Any error rejects the whole run:
no partial result is produced.

| Code | Stage | Meaning |
| --- | --- | --- |
| `NSFR-E001` | Contract | A required value is missing |
| `NSFR-E002` | Contract | A value does not match its type, pattern or enumeration |
| `NSFR-E003` | Contract | A table's key appears more than once (reported once per repeated key) |
| `NSFR-E004` | Contract | An amount is not a finite decimal number, such as `NaN` or `Infinity` |
| `NSFR-E005` | Contract | An amount is negative |
| `NSFR-E006` | Contract | An amount has more than four decimal places |
| `NSFR-E007` | Contract | A currency of a position or netting set differs from the reporting currency |
| `NSFR-E008` | Contract | A maturity or encumbrance end date is before the as-of date |
| `NSFR-E009` | Contract | `item_type` does not belong to the `side` |
| `NSFR-E011` | Contract | A conditional value is missing, or present when it must be empty |
| `NSFR-E012` | Contract | The input uses a feature that this contract version does not support |
| `NSFR-E013` | Contract | The run table does not have exactly one row, or a table's columns or a row's cells differ from the contract |
| `NSFR-E016` | Contract | An amount has more than fifteen integer digits |
| `NSFR-E017` | Contract | An ASF position is encumbered |
| `NSFR-E018` | Contract | A netting set has both a positive and a negative fair value |
| `NSFR-E019` | Contract | The input has no position, no netting set and no bank cell |
| `NSFR-E014` | Engine | The parameter set is unknown, or does not match the profile and register |
| `NSFR-E015` | Engine | The parameter set defines no category with the position's code |
| `NSFR-E020` | Engine | The position's category belongs to the other side |
| `NSFR-E021` | Engine | The position has no maturity date and its category has no undated bucket |
| `NSFR-E022` | Engine | The parameter set has no factor for the position's row and bucket |
| `NSFR-E023` | Engine | A total or the ratio would exceed the engine's numeric range: the input is rejected, never rounded ([numeric range](../validation/VALIDATION.md#numeric-range)) |
| `NSFR-W001` | Engine | Required stable funding is zero, so the ratio is not reported |
| `NSFR-W002` | Engine | The input has no position and no netting set, so only the bank's figures are reconciled |

<a id="repeatability"></a>

## 🔁 Immutability and repeatability

- The engine never changes the input or the parameter set; the API copies
  both into a run-local snapshot before calling the core.
- The input fingerprint is the SHA-256 of the canonical input: for each
  supplied table, in the order run, positions, derivatives and bank cells,
  a `[table]` line, the header and the rows sorted by the table's key,
  columns in contract order, amounts with exactly four decimals, fractions
  with six and numeric bank values with ten, without a negative zero, CSV
  with LF line ends. Row order and trailing zeros therefore do not change it.
- The configuration fingerprint is the SHA-256 of the parameter set in its
  canonical form, defined with the parameter-set format under PROD-01; the
  result also names the source commit of the engine.
- The same input fingerprint, configuration fingerprint and engine commit
  give a byte-identical result.

<a id="synthetic-examples"></a>

## 🧪 Synthetic examples

[`examples/`](examples) holds one directory per case, each with its input
tables and the `expected.json` the checker must reproduce: the diagnostics,
or for a valid input its reconciliation and input fingerprint. All data is
synthetic ([data policy](../DATA_POLICY.md)).

| Example | Shows |
| --- | --- |
| `valid-basic` | A valid input on both sides, with dated, undated, encumbered and S-01 Article 510 positions, and its reconciliation totals |
| `valid-derivatives-bank` | A valid input with two netting sets and bank cells of the three templates, one of them a worksheet error, in thousands and with tolerances |
| `invalid-positions` | At least one row per position error: missing, malformed, non-finite, negative, over-precise and over-limit amounts, a malformed date, another currency, a past maturity date, a side mismatch, an encumbered ASF position, a missing and an unexpected conditional date, a derivative, an extra cell and a duplicate `record_id` |
| `invalid-derivatives-bank` | Netting sets with both fair values, another currency, a negative margin and a duplicate key; bank cells of an unsupported template, with a malformed code or value, a duplicate cell and a missing source; a missing bank unit and an out-of-range tolerance |
| `invalid-run-bank-fields` | Bank settings without bank cells |
| `invalid-run-basis` | The consolidated basis, rejected in version 2 |
| `invalid-run-rows` | A run table with two rows |
| `invalid-empty` | An input with no position, netting set or bank cell |

<a id="changing-the-contract"></a>

## 🔀 Changing the contract

A change to a field, a type, an enumeration or a diagnostic changes the
contract version, the JSON file, this document and the examples together,
under an issue I approve. Adding an optional field or a new diagnostic is a
minor version; removing or redefining one is a major version.
