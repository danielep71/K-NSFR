<a id="scope-and-maturity"></a>

# 🎯 Scope and maturity

**K-NSFR** · [Overview](../README.md) · [Documentation](../README.md#documentation) · [Governance](GOVERNANCE.md)

[![Stage](https://img.shields.io/badge/Stage-Prototype_setup-BF8700?style=flat-square)](../README.md#status)

This is the scope decision for [issue #2](https://github.com/danielep71/K-NSFR/issues/2),
dated 2026-10-28. It defines planned capabilities, not implemented calculations.

<a id="users-and-use-cases"></a>

## 👥 Users and use cases

| User | Intended use | Boundary |
| --- | --- | --- |
| Risk analyst or advisor | Inspect synthetic funding and asset classifications, scenario inputs, and reconciliations | No client data or operational reliance in setup |
| Instructor or learner | Explain ASF, RSF, and the effect of classification assumptions using reviewed examples | Teaching examples must identify their profile and assumptions |
| Methodology reviewer | Trace future rules and parameters to sources and independently derived expected results | A passing software check is not regulatory approval |
| Developer or maintainer | Build deterministic components and reproduce tests and host imports | Setup tooling does not constitute an NSFR engine |

Future reference calculations should expose available stable funding (ASF),
required stable funding (RSF), diagnostics, and traceable reconciliation outputs.
Input scope must explicitly identify the as-of date, reporting perimeter,
currency basis, and methodology version. No default entity consolidation,
currency conversion, or missing-data interpretation is implied.

<a id="regulatory-profiles"></a>

## 📜 Regulatory profiles

| Profile identifier | Role | Status and admission condition |
| --- | --- | --- |
| `eu-crr-standard` | First planned calculation profile for the standard EU CRR NSFR | Selected target; version 1 is bound to the CRR consolidated version `02013R0575-20260626`, individual basis (ADR-009, [source register](methodology/SOURCE_REGISTER.md)); no executable profile exists |
| `basel-reference` | Conceptual and educational comparison | Reference-only; no executable mapping or equivalence to the EU profile is claimed |

**Currently supported executable regulatory profiles: none.** These identifiers
are repository design choices, not official regulatory labels. A future profile
must bind a jurisdiction, applicability decision, exact source version, effective
date range, parameter version, and review status. An unknown or unapproved profile
must fail explicitly; it must never silently fall back to another profile.

Simplified NSFR treatments, national discretions, other jurisdictions, and
institution-specific interpretations are outside the initial target. They require
separate applicability decisions and independently validated fixtures before
being admitted. The [source register](methodology/SOURCE_REGISTER.md) (#8) owns
source verification and the applicability of version 1; this document specifies
no legal thresholds, weightings, reporting obligations, or effective legal text.

<a id="bank-figure-reconciliation"></a>

## ⚖️ Reconciliation with a bank's figures

I decided on 2026-12-01 (#133, ADR-013) that the reference engine reconciles
its benchmark with a bank's own figures in the stable-funding templates
C 80.00, C 81.00 and C 84.00 (R-02 Article 17 and Annex I, section 7), as my
[prototype](../prototype/docs/methodology/PROTOTYPE.md#reconciliation) does.
It is a different control from the input totals of the
[contract](contracts/CONTRACTS.md#reconciliation), which tie the input to its
source system.

The engine attributes the difference between the bank's figures and its own
across four levels of ASF, RSF and the ratio:

| Level | Figures |
| --- | --- |
| Reported | The bank's C 84.00, else its C 80.00 and C 81.00 totals |
| Re-performed | The bank's amounts times the bank's factors, summed bottom-up |
| Restated | The bank's amounts times the parameter set's factors |
| Benchmark | The engine's run on the positions |

The effects between the levels are the bank's arithmetic (re-performed minus
reported), its factors (restated minus re-performed), and its amounts and
classification (benchmark minus restated). A bank's figures can also be
reconciled without positions; then only the first three levels exist.

It excludes:

- any regulatory submission: the engine neither produces nor validates a
  reporting file, and a reconciliation is no statement that the bank's report
  is correct;
- real bank data in this repository: the bank figures of fixtures, examples
  and evidence are synthetic, under the [data policy](DATA_POLICY.md);
- the templates C 82.00 and C 83.00 of the simplified methodology, and every
  template outside the stable-funding section.

<a id="reconciliation-inputs"></a>

### 📥 Inputs for the contract decision

The workbook template keeps its `BankCells` sheet. Contract 2.0.0 (#135,
ADR-014) settles these inputs:

| Input | The prototype's form | Contract 2.0.0 |
| --- | --- | --- |
| Bank cells | One row per cell: template, row code, column code, value, source | The [bank cells](contracts/CONTRACTS.md#bank-cells-table) table, keyed by template, row and column; a worksheet error is the value `ERROR`, never zero |
| Manual entry | Typed or pasted into `BankCells` | The same table; every hand-entered cell is validated like an imported one |
| CSV import | The export format `RowColumn_Index,Suffix,Amount`, for example `C 80.00 c0010 r0040,a,123.45` | Converted into bank cells by the import; a malformed amount is rejected by the value type, never read in part (the prototype's defect #226); the import itself is admitted with the prototype (#137) |
| Workbook import | Every visible sheet titled `C 80.00`, `C 81.00` or `C 84.00`, with one header row of column codes and one column of row codes | A host adapter (ADR-004) that produces the same bank cells, without touching a workbook the user has open (#227); admitted with the prototype (#137) |
| Amount scale | `AmountScale`: units of the reporting currency per bank amount (1, 1000...) | `bank_amount_unit` in the run (`units`, `thousands`, `millions`); positions and netting sets stay in units; factors and the ratio are never scaled |
| Tolerances | `AbsTolerance`, `RelTolerance` and `FactorTolerance` for the comparison with the bank | Optional run fields `bank_abs_tolerance`, `bank_rel_tolerance` and `bank_factor_tolerance`, used only against the bank's figures; empty means exact, and the engine's own results stay exact (ADR-010) |
| Template rows and factor cells | The factor table maps each template row and column to its factor cell | The parameter set's template layout under PROD-01, including the cells the templates lack, such as the 6M-1Y factor cell of C 81.00 rows 0040-0060 |

<a id="reference-use-and-production-admission"></a>

## 🛡️ Reference use and production admission

The setup baseline may be used to review architecture and repository processes.
Even an educational numerical example requires reviewed provenance before it
can be presented as an NSFR result. Later reference releases may demonstrate
synthetic calculations with explicit limitations.

Production use remains out of scope until a separately approved workstream
establishes regulatory applicability, independent numerical validation, data
quality and reconciliation controls, access and operational controls, change
management, supported-host evidence, and my accountable sign-off. Passing
portable CI or an Excel smoke test alone does not satisfy this gate.

<a id="v010-inclusions-and-exclusions"></a>

## 📦 v0.1.0 inclusions and exclusions

The setup milestone defines governance, architecture, source provenance,
contracts, static checks, neutral test infrastructure and candidate-bound host
evidence for the harness through the existing setup issues. Host packaging and
source synchronization were deferred to v0.2.0 (#13), which delivered them on
2026-11-10; their round trip passed on the supported host at `e85af34` (#195)
and at `658717c`, with the admitted engine (#137).

Outside the non-admitted `prototype/` (ADR-011), it does not introduce
regulatory formulas or parameter percentages. It does not calculate ASF/RSF or
a ratio, certify compliance, ingest production/client data, implement bank
connectors, create regulatory submissions, automate consolidation or FX, or
build a web service. It was released as the tag `v0.1.0` on 2026-11-10 (#22),
under the [release procedure](RELEASE.md). Neutral scaffold tests must not be
described as numerical NSFR validation.

See [architecture](ARCHITECTURE.md), [decisions](DECISIONS.md), and
[follow-on backlog](BACKLOG.md) for delivery boundaries.
