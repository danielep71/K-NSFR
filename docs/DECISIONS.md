<a id="decision-log"></a>

# 🧭 Decision log

**K-NSFR** · [Overview](../README.md) · [Documentation](../README.md#documentation) · [Governance](GOVERNANCE.md)

[![Stage](https://img.shields.io/badge/Stage-Prototype_setup-BF8700?style=flat-square)](../README.md#status)

The decisions that shape this project, each with its rationale and
consequence. A later decision supersedes an earlier one explicitly; none is
rewritten silently.

<a id="baseline-decision"></a>

## 📌 Baseline decision

Issue: [#2](https://github.com/danielep71/K-NSFR/issues/2).
Decision date: 2026-10-28.
Status: selected implementation baseline for the development branch after
integration of issue #2. These decisions do not certify host execution or
regulatory correctness.

<a id="recorded-decisions"></a>

## 🗂️ Recorded decisions

| ID | Decision and rationale | Consequence / revisit trigger |
| --- | --- | --- |
| ADR-001 | Keep v0.1.0 setup-only; the repository has governance tools but no numerical engine | No regulatory formulas or parameter tables; production capability requires separately reviewed work |
| ADR-002 | Use Excel/VBA for an inspectable workbook reference implementation; retain Python/JavaScript for repository tooling | Windows 11 / Microsoft 365 desktop Excel / VBA7 / 64-bit is the initial intended host; revisit if deployment or scale requirements exceed this profile |
| ADR-003 | Select EU CRR standard NSFR as the first planned profile; Basel is reference-only | No executable profile is currently supported; #8 must establish exact applicability and version before implementation |
| ADR-004 | Separate core, API, and host with one-way dependencies | Determinism and independent testing take precedence over worksheet convenience; no hidden host inputs in calculations |
| ADR-005 | Keep exported source canonical and data synthetic | #4 defines text conventions, #13 packaging; real data and operational deployment require separate approval and controls |
| ADR-006 | Distinguish planned support, portable checks, host execution, and numerical validation | A green repository workflow cannot be cited as proof of Excel or NSFR correctness |
| ADR-007 | Prefer explicit decimal scale for monetary inputs; Currency/Decimal remain provisional pending #9/#10 range, rounding and coercion tests | Do not implement numerical logic before those tests; supersede the preference if domain limits require another representation. Superseded in part by ADR-010 |
| ADR-008 | VBA source is ASCII only; standard modules carry the `NSFR_Core_`, `NSFR_API_` or `NSFR_Host_` prefix, and classes, forms, sheets, tests and examples follow the [house-style naming table](VBA_HOUSE_STYLE.md#naming); core and API validate before an operation instead of trapping errors, and among admitted modules `On Error` appears only at the host boundary; tests and examples may use `On Error GoTo` to report a failure. Decided on 2026-11-05 in #118, after the baseline; amended on 2026-11-10 in #196 to allow handlers in tests and examples, as the static checks do | One rule each in the house style, implementation conventions, architecture and source-control documents; revisit if host round-trip evidence (#13/#14) or the static checks (#11) require otherwise. Superseded in part by ADR-012: the error-handling rule and the naming table |
| ADR-009 | Version 1 of `eu-crr-standard` is bound to the CRR consolidated version `02013R0575-20260626` and to a single institution on an individual basis; consolidation, group and scheme treatments and the simplified calculation are outside it. Decided on 2026-11-05 in #8, after the baseline | The [source register](methodology/SOURCE_REGISTER.md) records the sources and their verification; a later legal version or a wider entity scope needs a new register version and a new decision |
| ADR-010 | Results are exact decimal arithmetic: weighted amounts are never rounded, the ASF and RSF totals are reported with eight decimals, and the ratio is reported as a decimal with six decimals, rounded half-even once from the exact quotient; fixtures compare results exactly, and a tolerance is an exception I approve per fixture. The engine holds amounts, weighted amounts, totals and the ratio in VBA `Decimal`, because the contract's largest amount exceeds the `Currency` range; this supersedes the `Currency` preference of ADR-007. Decided on 2026-11-05 in #10, after the baseline | The [validation rules](validation/VALIDATION.md#arithmetic-scale-and-rounding) record the scales, the [numeric range](validation/VALIDATION.md#numeric-range) and the comparison; an input beyond the `Decimal` range is rejected with `NSFR-E023`, added in contract 2.1.0 (#134) |
| ADR-011 | My NSFR benchmark prototype is stored as delivered in `prototype/`, with only the changes that [provenance](PROVENANCE.md) lists, and is not admitted: it is no engine, parameter set, fixture or expected result of this project, and ADR-001 still holds for everything outside it. The byte and Markdown checks apply to it; the VBA static checks skip exactly that directory. Decided on 2026-11-05 in #130, after the baseline; amended on 2026-11-23 in #223: its VBA is reformatted to the house style of ADR-012, without behavior change; amended on 2026-12-07 in #137: its seven VBA modules and two classes leave `prototype/` for `src/core/`, `src/api/` and `src/host/`, where the `vba-static` gate checks them and `src/manifest.txt` lists them; the rest of `prototype/` (its specification, builder, regression, derivations and demo) stays stored and not admitted | The milestone v0.2.0 - Prototype setup brings it into line piece by piece, each under its own issue, with the contracts, ADR-010, the source register and Excel evidence; a piece leaves `prototype/` only when it is admitted |
| ADR-012 | From 2026-11-23 every VBA component follows the [house style](VBA_HOUSE_STYLE.md): 79-column banners; a component header and procedure headers with nine fixed fields; DECLARE, INITIALIZE, task, EXIT PROCEDURE and ERROR HANDLER sections; intent comments over statements indented two levels; aligned declarations; and its naming table. Where it differs from an earlier rule, it prevails. A procedure that can fail unexpectedly holds the error-handling pattern in every layer, core and API included: `On Error GoTo ErrorHandler`, capture of `Err`, best-effort cleanup under `On Error Resume Next` only inside the handler, and a descriptive re-raise with the procedure's name as source; this supersedes ADR-008's rule that core and API hold no `On Error`. ADR-008's ASCII-only source and component prefixes stay. Decided on 2026-11-23 in #222; amended on 2026-12-07 in #137: the `VBA.` qualifier on library functions is optional, so that the admitted prototype modules still run in LibreOffice Basic | The `vba-static` gate enforces the mechanical rules; existing modules are reformatted without behavior change (#222, #223); a handler is added to an existing procedure, or an existing public name changed, only by a reviewed behavior change such as the prototype's admission (#137) |
| ADR-013 | The reference engine reconciles its benchmark with a bank's own C 80.00, C 81.00 and C 84.00 figures and attributes the difference across four levels: reported, re-performed, restated and benchmark. The bank figures enter as bank cells, typed into the template's `BankCells` sheet, imported from the CSV export format, or read from a bank workbook by a host adapter, and an amount scale converts them to units. It excludes any regulatory submission or statement that the bank's report is correct, real bank data in this repository, and the C 82.00 and C 83.00 templates. Decided on 2026-12-01 in #133 | [Scope](SCOPE.md#bank-figure-reconciliation) records the levels and the exclusions; the contract decision (#135) settles the [inputs](SCOPE.md#reconciliation-inputs), and the reconciliation enters the engine with the prototype's admission (#137) |
| ADR-014 | Contract 2.0.0 replaces 1.0.0, which no engine implemented. A position names a category of the parameter set instead of an article key: each category cites the article that governs it and gives its side, template, bucket rule, undated bucket and three rows by encumbrance band, and each row its factors per bucket, so that the engine can fill and reconcile the templates (ADR-013). No position overrides a factor or a bucket: a what-if run uses a parameter set whose `review_status` is `what-if`, and its result carries `what_if`. Derivatives enter as one record per netting set (S-01 Article 428d) in an optional table; netted transactions (S-01 Article 428e) stay rejected. The bank's figures enter as an optional bank-cell table, with `bank_amount_unit` and optional comparison tolerances in the run; the engine's own results stay exact (ADR-010). The run's contract fields replace the prototype's `Perimeter` and version label. Fixture rules version 2 follow the contract. Decided on 2026-12-01 in #135 | The [contract](contracts/CONTRACTS.md), its examples, the [fixture rules](validation/VALIDATION.md) and FX-0001 change together; the prototype's API takes a typed request and returns a typed result, and the workbook template follows contract 2.0.0, both under #135; the parameter-set format, with the template layout, is PROD-01's |

<a id="changing-a-decision"></a>

## 🔄 Changing a decision

Alternatives and the selected layout are documented in
[ARCHITECTURE.md](ARCHITECTURE.md). Interpretation choices beyond ADR-009, the
parameter set (PROD-01), the workbook schema (#135, #137) and production-readiness
approval remain follow-on decisions; [BACKLOG.md](BACKLOG.md) assigns the
calculation work. Record a new
dated decision with its rationale and superseded ID when changing this baseline;
do not silently rewrite historical decisions.
