<a id="nsfr-benchmark-prototype"></a>

# 🧪 NSFR benchmark prototype (not admitted)

**K-NSFR** · [Overview](../README.md) · [Documentation](../README.md#documentation) · [Governance](../docs/GOVERNANCE.md)

[![Stage](https://img.shields.io/badge/Stage-Prototype_setup-BF8700?style=flat-square)](../README.md#status)

> [!WARNING]
> Nothing in this directory is admitted ([ADR-011](../docs/DECISIONS.md#recorded-decisions)).
> It is my benchmark prototype, stored as I delivered it; its VBA modules left
> for the repository's `src/` in #137. Its factors are
> verified against the [source register](../docs/methodology/SOURCE_REGISTER.md)
> (#132), except one unresolved row, but form no parameter set. Its VBA has run in
> LibreOffice only, never in Excel. Do not use it for regulatory reporting, and
> do not cite its values as expected results.

The prototype recalculates the EU CRR NSFR from positions and reconciles it
with a bank's C 80.00, C 81.00 and C 84.00 figures. Its
[specification](docs/methodology/PROTOTYPE.md) describes the calculation, the
reconciliation, the evidence and its departures from the recorded conventions.
The milestone v0.2.0 - Prototype setup brings it into line piece by piece,
each piece under its own issue.

<a id="contents"></a>

## 🗂️ Contents

| Path | Holds |
| --- | --- |
| `tools/build_template.py` | Generates the macro-free workbook `prototype/templates/NSFR_Template.xlsx`, which is ignored and never committed |
| `templates/README.md` | Keeps the output directory, which the generator does not create |
| `tools/lo_regression.py` | Headless regression of the VBA in LibreOffice |
| `tests/derivations/prototype/` | Transcribed regulatory tables, the synthetic demo, demo bank figures, expected values and the independent Python reference |
| `docs/methodology/PROTOTYPE.md` | The specification |

The paths in the specification are relative to this directory. Run its
commands from here, for example `python tools/build_template.py`.

<a id="how-the-repository-treats-it"></a>

## 🧭 How the repository treats it

- The byte and Markdown checks of Repository integrity apply here as to
  every other file.
- The VBA static checks skip this directory, and only this directory
  (`NOT_ADMITTED` in `tools/check_vba.py`, with a test); since #137 it holds
  no VBA. Ruff and mypy check
  `tools/` only, and the contract and fixture checks read only their own
  files under `docs/` and `tests/fixtures/`, so the prototype's Python and data
  are outside them too.
- Of its dependencies, `openpyxl` and LibreOffice are not locked or installed
  by CI; `xlsxwriter` is locked for the root workbook template. Their licenses
  are listed in
  [licensing](../docs/LICENSING.md#prototype-tool-licenses).
- The relative links of the specification were changed, so that they resolve
  from this directory; this README was added, and `templates/README.md` so
  that the output directory exists. On 2026-11-23 the seven VBA modules were
  reformatted to the [house style](../docs/VBA_HOUSE_STYLE.md) (ADR-012,
  #223): headers, banners, sections, intent comments, `VBA.` qualifiers and
  local variable names changed; procedure and constant names, signatures,
  string literals and logic did not, and no error handler was added. The
  library calls keep no `VBA.` qualifier, which LibreOffice Basic rejects, so
  that `tools/lo_regression.py` still runs; it passes on the reformatted
  modules. On 2026-12-01 (#135, ADR-014) `NSFR_API_Run` came to take the
  typed request `CRunRequest` and return the typed result `CRunResult`, two
  class modules added in `src/api/`, instead of 2-D arrays and `ByRef`
  arguments; `NSFR_Host_Main` builds the request and reads the result, the
  calculation and its outputs did not change, and no error handler was
  added. `tools/lo_regression.py` loads the class modules and gained a
  stopped-run case, and passes; `tools/build_template.py` tells the user to
  import the classes too; the specification lists them. On 2026-12-01
  (#134, ADR-010) the calculation and the reconciliation moved from `Double`
  to `Decimal`: exact weighted amounts, totals with eight decimals, ratios
  rounded half-even once from the exact quotient, a range check with
  `NSFR-E023`, exact comparisons unless a tolerance is entered (the demo's
  are blank), and an exact, locale-free conversion of the CSV amounts
  (#226). `nsfr_reference.py` computes in `Decimal` too; the demo's bank
  NSFR is reported with six decimals, and two of its stable-funding cells
  lost a floating-point residue. On 2026-12-07 (#132) the regulatory tables
  were verified against the source register: every factor has its S-01
  locator in `regulatory-tables.verification.json`, the `reference` of each
  row cites it, operational deposits of one year or more take S-01's 50%,
  and the demo's non-performing off-balance-sheet position became a
  committed facility, because that row's factor is unresolved. On the same
  day (#136) `make_fixture.py` was added: it writes the demo, as far as
  contract 2.1.0 can hold it, as the validation fixture `FX-0002`. On the
  same day (#137) the known defects #227 to #229 were fixed: the bank
  workbook import closes only a workbook it opened, the host's error
  handlers follow ADR-012 and return one failure format, a derivative row
  that cannot be booked is counted apart from the positions, and the
  output tables are cleared down to their last used row. Then the host
  moved to the repository's contract template: it reads the contract's run
  settings, positions, derivatives per netting set and bank settings, and
  writes the replica and C 84.00 rows from the Params tables;
  `tools/build_template.py` subclasses that template's builder and fills it
  with the demo, whose minority interest L022 took a nearest possible
  maturity instead of its bucket override. Last (#137), the seven modules
  and two classes moved to the repository's `src/core/`, `src/api/` and
  `src/host/` and into `src/manifest.txt`; `NamedCell` and `EndOperation`
  lost their `On Error Resume Next`, a restore that fails is reported, and
  the citations name the source register's entries.
  `tools/lo_regression.py` loads the modules from there. The regression replaces `CDec` by `CDbl`,
  because LibreOffice Basic has no `Decimal`, and gained the malformed-CSV,
  range, import, unbooked-derivative and restore cases. Every other file is
  byte for byte as delivered, apart from Git's line-end normalization of the
  `.bas` files.

<a id="known-defects"></a>

## 🐞 Known defects

The defects found while the prototype was incorporated are tracked as issues
(#226 to #229) and fixed in the piece that admits or changes the code
concerned. The CSV import's malformed amounts (#226) were fixed in #134,
with the exact conversion of the bank's figures; #227 to #229 in #137.
