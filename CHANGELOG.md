<a id="changelog"></a>

# 📜 Changelog

**K-NSFR** · [Overview](README.md) · [Documentation](README.md#documentation) · [Governance](docs/GOVERNANCE.md)

[![Stage](https://img.shields.io/badge/Stage-Prototype_setup-BF8700?style=flat-square)](README.md#status)

What each version adds, newest first. The [release procedure](docs/RELEASE.md)
moves the *Unreleased* entries under a version when its release candidate is
selected. No version contains a validated NSFR calculation or claims
regulatory compliance.

<a id="unreleased"></a>

## 🚧 Unreleased

Nothing yet.

<a id="v020"></a>

## 🏷️ 0.2.0, prototype setup — 2026-12-26

The milestone `v0.2.0 - Prototype setup`, on `release/0.2.0`: the
candidate for the tag `v0.2.0`. #203 certifies it, and the
[setup readiness report](docs/SETUP_READINESS.md#v020) summarizes it.

<a id="governance-and-process-020"></a>

### ⚖️ Governance and process

- `release/0.2.0` is the active release branch (#189).
- The documents name the milestone by its new title, `v0.2.0 - Prototype
  setup` (#199).
- The documentation describes the delivered template and synchronization, the
  three host evidence records and the tag `v0.1.0`; the installation guide
  uses a neutral example path; the `content` gate no longer needs XlsxWriter
  (#193).
- The documents record v0.1.0 as released, account for the committed
  template, say that the round trip has no host evidence record yet, and
  claim only the test coverage that exists; a release with the template needs
  a synchronization record; abuse is reported through GitHub (#201).
- The template's gaps against contract v1 and the prototype are recorded,
  with #133, #135 and #137 as owners; ADR-008 allows `On Error GoTo` in tests
  and examples, as the static checks already did; the cleanup evidence is
  required of the first host module that changes application settings
  (#196).
- Dependabot on `main` targets `release/0.2.0` (#202), and the release
  procedure says how a new target reaches `main`.
- The page badges show the stage *Prototype setup* (#209), and so does the
  About description (#211).
- The About description names an unvalidated prototype engine instead of
  none (#203).
- Repository integrity runs on every pull request, whatever its base, so a PR
  stacked on another task branch gets the required check; pushes still run it
  on `main` and `release/**` only (#213).
- An unchanged synchronization PR, whose head is the integration merge
  commit, names the integration's final-head review instead of needing a new
  one (#214).
- While iterating, contributors run the checks of the changed files; the
  full check runs locally after a conflict resolved in code and before a
  release tag, and in the required check on every PR (#217).
- A new VBA house style (ADR-012): nine-field headers, body sections, intent
  comments, `VBA.`-qualified library functions, and an error-handling
  pattern in every layer that supersedes ADR-008's rule for core and API.
  The `vba-static` gate checks its layout, and `NSFR_Host_Sync` and the test
  harness are reformatted without behavior change (#222).
- The `VBA.` qualifier on library functions is optional (ADR-012 amended);
  the `vba-static` gate no longer requires it (#137).

<a id="checks-020"></a>

### ✅ Checks and dependencies

- Ruff 0.17.3, mypy 2.4.1 and XlsxWriter 3.3.1. XlsxWriter 3.3 rounds row
  heights to Excel's 0.25-point grid, so the regenerated template differs
  from the previous one in row heights only (#207).
- Ruff 0.17.4, mypy-extensions 1.2.0 and types-PyYAML 6.0.12.20261103 (#221).
- Ruff 0.17.6, PyYAML 6.0.4, markdown-it-py 4.3.0, types-PyYAML
  6.0.12.20261122, XlsxWriter 3.3.4 and mypy's runtime dependency librt
  0.17.0 (#243).
- XlsxWriter 3.3.5 (#258).
- types-PyYAML 6.0.12.20261206 (#268).
- `actions/create-github-app-token` 3.4.0 in the traffic workflow (#220).
- The CodeQL action 4.39.5 and `actions/setup-node` 7.2.0 in the workflows
  (#242).
- The CodeQL action 4.39.6 in the workflows (#257).
- The CodeQL action 4.39.7 in the workflows (#267).

<a id="nsfr-foundations-020"></a>

### 🏦 NSFR foundations

- The reconciliation with a bank's C 80.00, C 81.00 and C 84.00 figures, with
  its four attribution levels, is in scope; ADR-013 records its exclusions,
  and the scope lists the inputs that the contract decision settles (#133).
- Contract 2.0.0 (ADR-014): positions name a category of the parameter set,
  derivatives enter per netting set, and the bank's figures enter as
  optional bank cells with their unit and tolerances; no override of a
  factor or a bucket. Fixture rules version 2 and `FX-0001` follow (#135).
- The prototype's regulatory tables are verified against S-01 and the R-02
  templates: each factor has its locator, operational deposits of one year or
  more take 50%, and the source register records the open items (#132).
- `FX-0002`, a validation fixture from the prototype's demo, with factors
  cited from S-01 and expected results from the Python reference (#136).

<a id="prototype-and-engine"></a>

### 🏗️ Prototype and engine

- The prototype's seven VBA modules follow the house style; their behavior
  stays as delivered (#223).
- The prototype's `NSFR_API_Run` takes the typed request `CRunRequest` and
  returns the typed result `CRunResult`; its calculation is unchanged, and the
  LibreOffice regression gains a stopped-run case (#135).
- The prototype calculates and reconciles in `Decimal`: exact weighted
  amounts, totals with eight decimals, the ratio rounded half-even once,
  exact comparisons unless a tolerance is entered, and an exact CSV import
  that rejects malformed amounts (#134, #226). Contract 2.1.0 adds
  `NSFR-E023` for an input beyond the numeric range.
- The prototype's known defects are fixed: the bank workbook import closes
  only a workbook it opened (#227); the host's error handlers follow
  ADR-012 and return `FAIL: <description> (<number>)` (#228); a derivative
  row that cannot be booked is counted apart, so accepted and rejected
  positions add up to the positions read (#229); output tables are cleared
  down to their last used row. Each has a LibreOffice regression case (#137).
- The prototype runs on the contract template: its host module reads the
  run settings, positions, derivatives and bank settings of contract 2.1.0
  and writes the replica and C 84.00 rows itself; the template defines
  `resSummaryValues`, `rsfValues` and `asfValues` and a tenth Results row;
  the prototype's builder fills the template with the demo. The demo's
  minority interest takes a maturity date instead of a bucket override, so
  `FX-0002` now holds 54 positions (ratio 1.890026) (#137).
- The prototype's seven VBA modules and two classes are admitted into
  `src/core/`, `src/api/` and `src/host/` and listed in `src/manifest.txt`;
  the `vba-static` gate checks them without exception. The host no longer
  uses `On Error Resume Next` outside an error handler, and a run reports an
  application setting it could not restore; the modules cite S-01 and R-02
  by their register IDs (#137).
- `NSFR_Host_Main.SetRestoreFault` makes the next restore of one setting
  fail; `Test-NSFR-Operation.ps1` runs the engine in Excel with success, a
  primary error, a failed restore and both, and writes an operation record
  that the `host-evidence` gate validates; the LibreOffice regression runs
  the same cases (#137).

<a id="host-020"></a>

### 💻 Host

- The macro-free workbook template `templates/NSFR_Template.xlsx`, generated
  reproducibly by `tools/build_template.py` with a hash-locked XlsxWriter, and
  the `template` gate that rebuilds and compares it (#13).
- The source manifest `src/manifest.txt`, checked by the `vba-static` gate;
  the host module `NSFR_Host_Sync`, which imports and exports exactly the
  listed components after a backup copy; and `Test-NSFR-Sync.ps1`, which runs
  the round trip on the supported host (#13).
- The workbook template's inputs follow contract 2.0.0: the run settings,
  the Positions, new Derivatives and BankCells sheets and the bank settings;
  its README names the prototype-setup stage (#135).
- Excel opens the template again: the first value cells of C 80.00 and
  C 81.00 are named `rsfValues` and `asfValues`, because Excel refuses a
  workbook name that starts like a cell reference, as `c80Values` did; the
  `template` gate rejects such a name (#251).
- `Test-NSFR-Sync.ps1` writes a synchronization record, validated by the
  `host-evidence` gate, and its layout check also compares the sheets and
  workbook names with the template (#195).
- `Test-NSFR-Sync.ps1` prints the reason of a round trip that did not pass,
  asks to propose only a passing record that the gate accepts, and exits
  with 1 otherwise (#195).
- The template and synchronization round trip passed on the supported host
  at `e85af34`; its synchronization record replaces, in the documents, the
  unrecorded run at `cadf916` (#195).
- The harness's `CheckText` names a final line break that only one text
  has, and the end of a text that is shorter, instead of an empty line past
  the end of both (#230). `RecordCleanup` validates the case ID as an outcome
  does: a cleanup of an invalid or undeclared case is a run-level problem
  (#231). The self-test covers both.
- `tools/build_fixture_workbook.py` writes a registered fixture into the
  workbook template, so that the engine can run it; the prototype's
  LibreOffice regression runs `FX-0001` and `FX-0002` and compares their
  status, totals and ratio with the expected result. This is no execution
  evidence: a fixture is executed only by a recorded run on the supported
  host (#138).
- `tools/host/Test-NSFR-Fixtures.ps1` runs every registered fixture through
  the engine on the supported host and writes a fixture record,
  `tests/evidence/fixtures/<SHA>.json`; the `host-evidence` gate binds it to
  its commit and compares the values it records with each fixture's
  expected result again (#138).
- `Test-NSFR-Fixtures.ps1` keeps the name of the macro it runs for every
  fixture: PowerShell ignores the case of a variable name, so the entry of
  the first fixture replaced it and the second fixture could not run. A test
  rejects a host script that assigns one variable under two spellings
  (#138).
- The round trip with the twelve components of the admitted engine and the
  four operation and cleanup cases passed on the supported host at
  `658717c`; their records are committed and cited (#137).
- Both registered fixtures, `FX-0001` and `FX-0002`, passed on the supported
  host at `ca1be29`. Their fixture record is committed, and both fixtures are
  `executed`, with that run in `execution.runs`; `make_fixture.py` keeps
  the recorded runs of `FX-0002` (#138).
- In Excel, at `88cb890`, the bank workbook import opened, read and closed a
  closed workbook, and read a workbook already open with unsaved changes
  and left it open and unchanged (#227).

<a id="not-in-this-version-020"></a>

### 🚫 Not in this version

- No validated calculation: the parameter set and both fixtures are
  drafts I have not reviewed, and the factor of C 80.00 row 1.10.4 is
  unresolved.
- No host other than Windows 11 Enterprise 25H2 with 64-bit Microsoft 365
  Apps, at builds 20527.20194 and, for the certification of the candidate,
  20625.20254.
- No production or client data, and no NSFR correctness or compliance
  claim.

<a id="v010"></a>

## 🏷️ 0.1.0, repository setup — 2026-11-10

The setup milestone, `v0.1.0 - Repo setup`, on `release/0.1.0`: the candidate
for the tag `v0.1.0`. #22 certifies it, and the
[setup readiness report](docs/SETUP_READINESS.md) summarizes it.

<a id="governance-and-process"></a>

### ⚖️ Governance and process

- Release-branch workflow, squash task merges, merge-commit integration into
  `main` and synchronization back (#1, #29).
- Scope, the EU CRR standard profile as the first planned target, and the
  core/API/host architecture (#2, #27); decisions ADR-001 to ADR-011.
- Licensing under MPL-2.0, provenance, synthetic-data and security policies
  (#3, #30, #32); the repository has been public since 2026-10-28, with private
  vulnerability reporting (#68, #69, #71).
- Commit messages, review evidence and issue closure (#50, #54); editorial and
  assistant rules in `AGENTS.md` (#99); a code of conduct (#147).
- Issue forms, label catalogue schema 2 with synchronization and drift checks,
  and issue triage of assignee, priority, milestone, start date and target
  end date (#7, #83, #89, #91, #167).
- Repository settings reference with dated read-back, and enforcement observed
  with deliberately failing probes (#15, #80, #97).
- Release and closeout procedure and this changelog (#19); installation guide
  (#18).
- Audit of every tracked file (#20) and of the documentation and comments
  (#21), and the setup readiness report (#22).

<a id="checks"></a>

### ✅ Checks

- One required check, Repository integrity, running `tools/check.py`: 17
  portable gates over committed text, Markdown links and anchors, YAML,
  workflows, strict Python typing, lint and tests, labels, issue forms,
  contracts, fixtures, VBA static rules and host evidence (#6, #93, #117,
  #144, #145).
- Hash-locked Python tools, SHA-pinned actions and Dependabot updates against
  the release branch (#6, #85).
- CodeQL default setup (#75), replaced by the advanced setup for Actions,
  Python and JavaScript (#146).
- Byte-for-byte convention for future copies of regulatory sources (#95).

<a id="nsfr-foundations"></a>

### 🏦 NSFR foundations, without a calculation

- Regulatory source register for the planned profile (#8).
- Input, parameter and result contracts with synthetic examples (#9).
- Numerical fixture schema and validation rules: exact decimal results, scales,
  rounding and comparison (#10).
- VBA static checks with regression fixtures (#11).
- My benchmark prototype, stored as delivered and not admitted (#130).

<a id="host"></a>

### 💻 Host

- Neutral VBA test harness and its self-test (#12).
- Candidate-bound host evidence, recorded by `Record-HostEvidence.ps1` and
  verified for a branch by `Verify-NSFR-Branch.ps1` (#14, #162).
- The self-test passed on Windows 11 with Microsoft 365 Excel, 64-bit, at
  `5231985` and `dec4ad5` (#175, #178), and at the release candidate `87d4618`
  (#186).

<a id="operations"></a>

### 📈 Operations

- Daily traffic collection into the protected `traffic-history` branch, with a
  GitHub App token and an alert issue (#16, #103, #143).

<a id="not-in-this-version"></a>

### 🚫 Not in this version

- No ASF, RSF or ratio, and no admitted engine or workbook.
- No workbook template or source synchronization: #13, in v0.2.0.
- No verified regulatory parameter set, and no executed numerical fixture.
