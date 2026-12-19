<a id="numerical-fixtures-and-validation-rules"></a>

# 🧪 Numerical fixtures and validation rules

**K-NSFR** · [Overview](../../README.md) · [Documentation](../../README.md#documentation) · [Governance](../GOVERNANCE.md)

[![Stage](https://img.shields.io/badge/Stage-Prototype_setup-BF8700?style=flat-square)](../../README.md#status)

Fixture rules version **2**, for [contract](../contracts/CONTRACTS.md) version
2.1.0. Tracking: #10; version 2: #135 (ADR-014).

This document defines how a numerical fixture is recorded, how its expected
result is derived and how an engine result is compared with it. The
machine-readable form is [fixture-v2.json](fixture-v2.json);
`tools/check_fixtures.py` (gate `fixtures`) checks every fixture under
[`tests/fixtures/`](../../tests/fixtures) against it. The repository holds
these rules, one [neutral example](#neutral-example) and one validation fixture
from the [prototype's demo](#prototype-demo). Validating
production numbers belongs to the [later calculation work](../BACKLOG.md#later-calculation-work):
PROD-01 admits the parameters, PROD-02 the validation and classification,
PROD-03 the aggregation and the ratio, and PROD-04 the end-to-end validation.

<a id="principles"></a>

## 📌 Principles

- **Independent oracle.** An expected result is derived by hand, by an
  independent tool or from a published source, never solely from the
  implementation under test. An engine output may be compared with a fixture;
  it is never copied into one. The `fixtures` gate derives every expected
  result a second time with exact rational arithmetic in Python, which shares
  no code with the VBA engine.
- **Registered is not executed.** A fixture is *registered* when it is in
  `tests/fixtures/` and passes the `fixtures` gate. It is *executed* only when
  a run of the engine at a recorded commit, on a recorded host, is listed in
  its `execution.runs` with evidence. The gate never runs the engine, so a
  green gate is not execution evidence (ADR-006).
- **Synthetic data.** Every fixture follows the
  [data policy](../DATA_POLICY.md).
- **Cited factors.** A validation fixture takes every factor from the
  [source register](../methodology/SOURCE_REGISTER.md), by entry ID and
  locator, as [AGENTS.md](../../AGENTS.md#what-the-documentation-describes)
  requires; an entry still marked "to verify" is never used for an expected
  result. Only a neutral example uses synthetic factors.

<a id="fixture-layout"></a>

## 🗂️ Fixture layout

A fixture is a directory under `tests/fixtures/` holding `fixture.json`, the
two input tables of the contract (`run.csv` and `positions.csv`) and the
parameter set it uses (`parameters.json`).

<a id="fixture-fields"></a>

### Fixture fields

| Field | Required | Meaning |
| --- | --- | --- |
| `fixture_schema_version` | Yes | `2`, the version of these rules |
| `fixture_id` | Yes | `FX-` and four digits; stable, never reused |
| `title` | Yes | What the fixture shows |
| `kind` | Yes | `neutral-example` (synthetic factors, no regulatory meaning) or `validation` (cited factors) |
| `contract_version` | Yes | The contract the inputs follow; must equal the contract's |
| `inputs` | Yes | The input files, relative to the fixture directory |
| `inputs.run` | Yes | The run table |
| `inputs.positions` | Yes | The positions table |
| `inputs.parameters` | Yes | The parameter set |
| `provenance` | Yes | Where the data comes from |
| `provenance.data` | Yes | `synthetic`; no other value is admitted |
| `provenance.author` | Yes | Who wrote the fixture |
| `provenance.created` | Yes | When, as an ISO date |
| `provenance.sources` | Yes | Register entries and locators the expected result relies on, each starting with a verified `S-` entry ID, such as `S-01 Article 428b`; empty only for a neutral example |
| `provenance.note` | No | Any further remark |
| `derivation` | Yes | How the expected result was obtained |
| `derivation.method` | Yes | `hand`, `independent-tool` or `published`; there is no value for the implementation under test |
| `derivation.independent_of_implementation` | Yes | Must be `true` |
| `derivation.description` | Yes | The steps, the tool and its version, or the publication and its locator |
| `derivation.weighted` | When `expected.status` is `ok` | One step per position: `record_id`, `amount`, `factor` and `weighted`, which is exactly `amount` × `factor` |
| `derivation.available_stable_funding` | When `expected.status` is `ok` | The derived ASF total |
| `derivation.required_stable_funding` | When `expected.status` is `ok` | The derived RSF total |
| `expected` | Yes | The result the engine must give |
| `expected.status` | Yes | `ok` or `rejected` |
| `expected.input_fingerprint` | When the input passes contract validation | The contract's input fingerprint, as `check_contracts.py` computes it; a hash is not derived by hand |
| `expected.available_stable_funding` | When `ok` | ASF with eight decimals |
| `expected.required_stable_funding` | When `ok` | RSF with eight decimals |
| `expected.ratio` | When `ok` | The ratio with six decimals, or `null` with `NSFR-W001` |
| `expected.diagnostics` | Yes | Every diagnostic, sorted by code, `record_id` and field |
| `comparison` | Yes | How results are compared |
| `comparison.default` | Yes | `exact`; no other value is admitted |
| `comparison.exceptions` | Yes | Approved tolerances, usually none (see [comparison](#comparison)) |
| `review` | Yes | Independent review of the fixture |
| `review.status` | Yes | `draft`, `reviewed` or `approved` |
| `review.reviewer` | Yes | Who reviewed it; `null` while `draft` |
| `review.date` | Yes | When, as an ISO date; `null` while `draft` |
| `execution` | Yes | Whether the engine has run it |
| `execution.status` | Yes | `not-executed` or `executed` |
| `execution.runs` | Yes | Each run: `engine_commit`, `host`, `date`, `result` and `evidence`; empty while `not-executed` |

The checker requires every required field of `fixture-v2.json` to head
exactly one row of this table.

<a id="fixture-parameter-set"></a>

### Parameter set

`parameters.json` carries the parameter-set fields of the
[contract](../contracts/CONTRACTS.md#parameter-set): the bands, the
categories and the rows. In a fixture:

- the bands are two increasing whole numbers of calendar months; a date
  falls in the first band when it is before the as-of date plus the first
  number of months, the day clamped to the month's end, in the second when
  it is before the as-of date plus the second number, and in the third
  otherwise;
- a category is defined once, has a known bucket rule, an undated bucket
  that is a bucket or empty, and three rows, one per encumbrance band; a
  row is defined once per template, and each of its factors is a decimal
  from 0 to 1 with at most four decimals, under a known bucket;
- a position takes its category's bucket: `HQLA` gives `hqla`, `FIXED1`
  gives `lt_6m`, `FIXED3` gives `ge_1y`, and `MATURITY` gives the band of
  the maturity date, or the undated bucket for a position with
  `no_stated_maturity`. It takes the category's first row when it is not
  encumbered, and otherwise the row of the band of its encumbrance end date.
  Its factor is that row's factor for that bucket;
- in a validation fixture the bands, every category and every row name a
  normative register entry (`S-` and two digits) and its locator; the
  checker rejects an entry that is not in the register, or whose status is
  not verified or still has something to verify;
- in a neutral example `review_status` is `synthetic`, and the bands, every
  category and every row have `source_id` `synthetic` and `locator` `none`.
  Synthetic categories and factors are chosen for arithmetic; any
  coincidence with a regulatory treatment carries no meaning. How the
  engine refuses synthetic parameters outside tests is decided with the
  parameter-set format under PROD-01;
- the inputs are the run and positions tables only: the derivatives and the
  bank cells are outside these rules until a fixture needs them, which
  changes the rules.

<a id="arithmetic-scale-and-rounding"></a>

## 🧮 Arithmetic, scale and rounding

These rules settle what the contract leaves to #10 (ADR-010).

- **Weighted amounts.** Each position's weighted amount is its amount times
  its factor, exactly: at most four plus four decimals, never rounded.
- **Totals.** Available and required stable funding are the exact sums of the
  weighted amounts of their side, reported with exactly eight decimals, so
  reporting never rounds them.
- **Ratio.** The ratio is available divided by required stable funding,
  reported as a decimal, not a percentage (`1.000000` is 100%), with six
  decimals. It is the exact quotient rounded once, half-even: a tie goes to
  the even last digit, so `1.2345675` gives `1.234568` and `1.2345665` gives
  `1.234566`. An implementation that rounds an intermediate approximation,
  such as a 28-digit VBA `Decimal` quotient, must still give the result of
  rounding the exact quotient; the tie and near-tie fixtures of the
  [case plan](#case-plan) detect double rounding.
- **Zero denominator.** When required stable funding is zero, the result is
  `ok`, `ratio` is `null` and `NSFR-W001` explains why. When only available
  stable funding is zero, the ratio is `0.000000`.
- **Order.** Exact sums do not depend on the order of the positions; a result
  never changes when the rows are permuted, and every list in a result is
  sorted by its keys.
- **Cancellation.** Contract amounts are never negative and a sign is never
  carried, so no cancellation occurs within a side; the case returns if a
  later contract admits signed amounts.
- **Non-finite values.** The contract rejects `NaN` and `Infinity`
  (`NSFR-E004`). Expected and actual values are finite decimal text; a
  comparison involving a non-finite value fails.

<a id="numeric-range"></a>

### Numeric range of the engine

| Quantity | Largest value | Fits VBA `Currency` (922,337,203,685,477.5807, 4 decimals) | Fits VBA `Decimal` (79,228,162,514,264,337,593,543,950,335, up to 28 decimals) |
| --- | --- | --- | --- |
| Amount | 999,999,999,999,999.9999 | No | Yes |
| Weighted amount | 999,999,999,999,999.9999 × 1, with up to eight decimals | No | Yes |
| ASF or RSF total, eight decimals | The sum over all positions of a side | No | Yes, while the total stays below about 7.9 × 10<sup>20</sup>, about 790,000 positions at the largest amount |
| Ratio | ASF divided by the smallest non-zero RSF, 0.00000001 | No | Not always |

`Currency` therefore cannot hold every contract amount, and the engine uses
`Decimal` (a `Variant` built with `CDec`) for amounts, weighted amounts,
totals and the ratio; `Double` is never authoritative (ADR-010). An input
whose totals or ratio would exceed `Decimal` must be rejected with a
diagnostic, never rounded or truncated: `NSFR-E023`, added in contract 2.1.0
(#134). The prototype applies it before it calculates: the absolute amounts
of a run, and the bank's amount cells in units, must sum to at most the
largest `Decimal` divided by 10<sup>6</sup>, and the bank's factors and ratio
must stay within 10<sup>6</sup>, so that no total, product or ratio numerator
scaled by 10<sup>6</sup> can leave the range; a value `CDec` cannot hold, and
a ratio whose quotient would leave the range, are rejected too. The ratio is
the exact quotient rounded once: the prototype scales both totals to whole
numbers and corrects the integer quotient by its remainder, so a 28-digit
`Decimal` division never rounds it twice. When the totals carry too many
decimals for that, it rounds the 28-digit quotient, which gives the same
result unless the quotient lies within its own error of a tie; such a ratio
is rejected with `NSFR-E023` rather than guessed.

<a id="comparison"></a>

## ⚖️ Comparison

The default is exact: every field of `expected` must equal the engine's
result, as text in the reported scale. A field must be present on both
sides: a missing field never equals an explicit `null`. Decimal arithmetic with one defined
rounding makes the result reproducible character for character, so no
tolerance is needed by default.

A tolerance is an exception. It applies to one numeric field
(`available_stable_funding`, `required_stable_funding` or `ratio`), names
the issue I approved it in, and states why exact comparison cannot hold:

| Key | Meaning |
| --- | --- |
| `field` | The tolerated field |
| `mode` | `absolute`: the values may differ by at most `tolerance`; `relative`: by at most `tolerance` × the expected value, and never less than `floor` |
| `tolerance` | A non-negative decimal |
| `floor` | The absolute allowance near zero; required with `relative`, where a relative tolerance alone would shrink to zero |
| `reason` | Why exact comparison cannot hold |
| `approved_in` | The issue that approved it, such as `#10` |

Status, fingerprints and diagnostics are always compared exactly.

<a id="engine-stage-diagnostics"></a>

## 🩺 Engine-stage diagnostics

Contract validation comes first; a contract-stage error rejects the input
before any factor is looked up, and the result then has no fingerprint. After
it, in a fixture:

| Diagnostic | `record_id` | Field | When |
| --- | --- | --- | --- |
| `NSFR-E014` | `run` | The run field that differs | `parameter_set_id`, `parameter_set_version`, `profile_id` or `register_version` of the run differs from the parameter set |
| `NSFR-E015` | The position | `category` | The parameter set defines no category with the position's code |
| `NSFR-E020` | The position | `category` | The category belongs to the other side |
| `NSFR-E021` | The position | `maturity_date` | The position has `no_stated_maturity` and its category no undated bucket |
| `NSFR-E022` | The position | `category` | The category's row for the encumbrance band is not defined, or has no factor for the bucket |
| `NSFR-E023` | `positions`, or `run` for the ratio | `amount`, or `ratio` | A total or the ratio would exceed the engine's numeric range |
| `NSFR-W001` | `run` | `required_stable_funding` | Required stable funding is zero |

An engine-stage error rejects the run with the input fingerprint and no total.

<a id="case-plan"></a>

## 🗺️ Case plan

Planned cases are registered as fixtures with the engine work named in the
last column, and executed by the test harness (#12); the contract examples
already cover contract-stage validation.

| Area | Case | Expected | Status |
| --- | --- | --- | --- |
| Valid | Both sides, dated, undated and encumbered positions, a maturity on the one-year boundary, a zero factor, rows out of order | `ok` with totals and ratio | Registered: `FX-0001`, neutral |
| Valid | The same with cited factors | `ok` | Registered: `FX-0002`, from the prototype's demo, with a draft parameter set (#136); a reviewed parameter set comes with PROD-01 |
| Invalid | Every contract error | The contract diagnostics | Covered by the [contract examples](../contracts/CONTRACTS.md#synthetic-examples) |
| Parameters | The parameter set differs from the run | `NSFR-E014` | Planned: PROD-02 |
| Parameters | An undefined category; a category of the other side; an undated position without an undated bucket; a missing row or factor | `NSFR-E015`; `NSFR-E020`; `NSFR-E021`; `NSFR-E022` | Planned: PROD-02; the checker's own tests cover the rules |
| Zero denominator | No RSF position, or only zero RSF factors | `ok`, no ratio, `NSFR-W001` | Planned: PROD-03 |
| Zero numerator | No ASF position | Ratio `0.000000` | Planned: PROD-03 |
| Maturity boundary | Maturity date equal to the as-of date; the day before | Accepted; `NSFR-E008` | Accepted case planned: PROD-02; rejection of an earlier date covered by the contract examples, the day-before boundary planned: PROD-02 |
| Maturity boundary | Residual maturity on each band boundary of the parameter set, and one day either side | The band of each side | Planned: PROD-02 |
| Encumbrance boundary | End date equal to the as-of date, on each band boundary and one day either side | The band of each side | Planned: PROD-02 |
| Classification | Each bucket rule; an encumbered position in each band; an encumbered ASF position | The row and bucket of each case; `NSFR-E017` | `NSFR-E017` covered by the contract examples. `FX-0002` covers the four bucket rules, undated positions and encumbrance for six months to one year and for one year or more; the rest is planned: PROD-02 |
| Currency and entity | Another currency; the consolidated basis | `NSFR-E007`; `NSFR-E012` | Covered by the contract examples. A second entity cannot occur: the run has one row (`NSFR-E013`) |
| Range | Amounts at the contract maximum with factor 1; totals and a ratio beyond `Decimal` | Exact totals; `NSFR-E023` | Planned: PROD-03; the prototype's LibreOffice regression rejects an amount of 10<sup>23</sup> (#134) |
| Rounding | Quotients exactly on a half at the seventh decimal, with an odd and an even sixth digit; quotients one unit either side | Half-even; no double rounding | Planned: PROD-03 |
| Order | The same positions in two orders | Identical results | Planned: PROD-03; `FX-0001` lists its rows out of order |
| Round trip | Trailing zeros and the reported scales written and read back | Unchanged values and fingerprint | Planned: PROD-03 |

<a id="neutral-example"></a>

## 🧪 Neutral example

[`tests/fixtures/neutral-synthetic/`](../../tests/fixtures/neutral-synthetic)
is `FX-0001`. It contains six synthetic positions, six synthetic categories
and seven synthetic rows, with a zero factor, a maturity on the one-year
boundary and an asset encumbered for nine months. Its derivation was worked
out by hand:

- available stable funding is 1,125,000.25;
- required stable funding is 166,250.09255;
- the ratio is 6.766915.

The `fixtures` gate re-derives these values. The fixture stays `draft`
until I review it. It is `executed`: the engine ran it on the supported host
at `ca1be29` and gave these values exactly
([fixture record](../../tests/evidence/fixtures/ca1be29217e02d0fe3f875a593648332535ba120.json), #138;
[running a fixture](#running-a-fixture)). It shows the
format only and is no evidence of any NSFR treatment.

<a id="prototype-demo"></a>

## 🧪 Prototype demo

[`tests/fixtures/prototype-demo/`](../../tests/fixtures/prototype-demo) is
`FX-0002`, a validation fixture (#136). It holds the positions of the
prototype's synthetic demo that contract 2.1.0 and these rules can hold, and
a parameter set with the categories and rows they use; every category, row
and band cites S-01 with the locators verified in #132. Six positions are
left out and named in the fixture: four derivative inputs, since these rules
hold no derivatives table, and two positions on rows whose factor the
competent authority sets.

Its expected result comes from the prototype's Python reference
`nsfr_reference.py`, which shares no code with the VBA:

- available stable funding is 4,681,500,000;
- required stable funding is 2,476,950,000;
- the ratio is 1.890026.

`python prototype/tests/derivations/prototype/make_fixture.py` writes the
fixture, and `--check` compares it with the committed one; the description
records the reference's SHA-256. It keeps the committed `execution` section,
since a run is recorded host evidence, never derived. The `fixtures` gate re-derives every
weighted amount and total independently. The fixture stays `draft` until I
review it. It is `executed`: the engine ran it on the supported host at
`ca1be29` and gave these values exactly
([fixture record](../../tests/evidence/fixtures/ca1be29217e02d0fe3f875a593648332535ba120.json), #138). Its parameter set is
`draft`, not the reviewed set of PROD-01.

Of the case plan, `FX-0002` registers the valid case with cited factors and
part of the classification cases. The demo covers none of the others: the
parameter mismatches, the zero numerator and denominator, the maturity and
encumbrance boundaries, the range, the rounding ties, the row order and the
round trip stay planned under PROD-02 and PROD-03.

<a id="running-a-fixture"></a>

## ▶️ Running a fixture

`python tools/build_fixture_workbook.py tests/fixtures/<name> <out>.xlsx`
writes a fixture's inputs into the
[workbook template](../SOURCE_CONTROL.md#workbook-template), for the engine
to run (#138):

- the run settings, from `run.csv`;
- the factor table: one row per row of the parameter set, its factors as
  both the regulatory and the applied factors, with an amount cell in each
  bucket that has a factor;
- the category table, from the parameter set's categories, the undated
  bucket as the engine's bucket number;
- the C 84.00 summary map: required stable funding sums every C 80.00 row,
  available stable funding every C 81.00 row. These are the fixture's totals,
  the exact sums of the weighted amounts by side;
- the positions, from `positions.csv`. A fixture holds no derivatives and no
  bank figures.

The engine measures residual maturity in bands of 6 and 12 months, so the
writer refuses a parameter set with other bands, and any input the template
cannot hold, such as an amount or a factor of more than 15 significant
digits, which a worksheet number would round. The workbook holds no VBA and
is never committed: import the modules of `src/manifest.txt` before a run.

A run passes when the engine reports `VALID` with no error or warning,
accepts every position, and gives the fixture's expected available and
required stable funding and ratio exactly. The engine computes no input
fingerprint, so the fingerprint is not compared.

The prototype's LibreOffice regression (`prototype/tools/lo_regression.py`)
runs every registered fixture this way. LibreOffice has no `Decimal` and is
not the supported host, so its run checks the mapping and the logic and is
no execution evidence: only a run on the supported host, recorded as host
evidence, sets a fixture to `executed`. `tools/host/Test-NSFR-Fixtures.ps1`
makes that run for every registered fixture and writes its
[fixture record](HOST_EVIDENCE.md#fixture-record).

<a id="changing-the-rules"></a>

## 🔀 Changing the rules

A change to a field, the scales, the rounding or the comparison changes
`fixture_schema_version`, `fixture-v2.json`, this document, the checker and
every fixture together, under an issue I approve, and is recorded in the
[decision log](../DECISIONS.md).
