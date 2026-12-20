<div align="center">

<a id="k-nsfr"></a>

# 🏦 K-NSFR

<a id="an-auditable-net-stable-funding-ratio-reference-project-in-excelvba"></a>

### An auditable Net Stable Funding Ratio reference project in Excel/VBA

**Planned EU CRR standard profile · Synthetic examples · Traceable rules and evidence · Setup stage**

<br>

[![Stage](https://img.shields.io/badge/Stage-Prototype_setup-BF8700?style=for-the-badge)](#status)
[![Target](https://img.shields.io/badge/Target-Excel_VBA_64--bit-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](#requirements)
[![Platform](https://img.shields.io/badge/Platform-Windows_11-0078D6?style=for-the-badge)](#requirements)
[![License](https://img.shields.io/badge/License-MPL_2.0-2ea44f?style=for-the-badge)](LICENSE)

<br>

[Status](#status) · [Scope](#scope) · [Requirements](#requirements) · [Quick start](#quick-start) · [Layout](#layout) · [Documentation](#documentation) · [Validation](#validation) · [Roadmap](#roadmap)

</div>

> [!IMPORTANT]
> **Prototype setup (v0.2.0).** No admitted NSFR calculation engine or
> validated regulatory profile exists yet: the workbook template is a macro-free
> layout without factors or data, and the benchmark
> [prototype](prototype/README.md) is stored but not admitted; its VBA modules
> are in `src/` (#137), with a draft parameter set and no Excel evidence of
> their calculation. Do not use this baseline for
> regulatory reporting, production decisions or a claim of compliance.

<a id="what-this-project-is"></a>

## ✨ What this project is

K-NSFR is being prepared as a reviewable Excel/VBA reference implementation of
the Net Stable Funding Ratio. Its initial audience is risk analysts, reviewers,
instructors and developers working with synthetic cases. The first planned
calculation profile is the EU CRR standard NSFR; Basel material is a conceptual
reference, not an interchangeable rule set. Source and interpretation decisions
must be approved before any numerical implementation.

<a id="status"></a>

## 🎯 Status

| Area | Current state |
| --- | --- |
| Repository | Governance, licensing, architecture, source conventions and portable CI are in place |
| Calculation | No validated calculation. The benchmark [prototype](prototype/README.md)'s VBA modules are in `src/core/`, `src/api/` and `src/host/` (#137); they ran both registered fixtures, `FX-0001` and `FX-0002`, on the supported host at `ca1be29` ([record](tests/evidence/fixtures/ca1be29217e02d0fe3f875a593648332535ba120.json), #138), but both fixtures are drafts I have not reviewed |
| Tests | A neutral VBA [test harness](tests/README.md) with its self-test; it passed in Excel with three PASS [host evidence records](tests/evidence/README.md) |
| Regulatory profiles | None executable or validated; EU CRR standard is a planned target |
| Workbook host | Windows 11 / Microsoft 365 desktop Excel / 64-bit VBA7 is the declared target; a macro-free [workbook template](docs/INSTALLATION.md#template-and-synchronization) and the module that synchronizes its VBA with `src/` exist; the host modules in `src/host/` import a bank workbook and run the prototype's calculation (#137), with no validated result |
| Data | Synthetic-only policy; no production or client data |

<a id="scope"></a>

## 🎯 Scope

The setup milestones establish the process and evidence needed to build a
deterministic calculation core, a typed API and a narrow Excel host adapter.
Future work must trace methodology and parameters to applicable sources,
separately validate numerical cases and record actual host execution. Read the
[scope](docs/SCOPE.md) and [architecture](docs/ARCHITECTURE.md) before using
the backlog as an implementation plan.

<a id="requirements"></a>

## 🧰 Requirements

The intended engine host is **Windows 11 with Microsoft 365 desktop Excel,
VBA7 and 64-bit Office**. On that host the neutral test harness has three PASS
[host evidence records](tests/evidence/README.md); no engine exists to run. Portable repository checks run on Ubuntu 24.04 with Python 3.13
and Node 22; passing them does not prove Excel compatibility or regulatory
correctness. See [implementation conventions](docs/IMPLEMENTATION.md#supported-and-tested-environments)
for the support matrix and [source-control conventions](docs/SOURCE_CONTROL.md)
for exported modules.

<a id="quick-start"></a>

## 🚀 Quick start

Clone the repository and work on the active release branch:

```sh
git clone https://github.com/danielep71/K-NSFR.git
cd K-NSFR
git checkout release/0.2.0
```

- **Portable checks:** install the [locked tools](tools/README.md#running-the-checks),
  then run `python tools/check.py --ci` on a clean, committed checkout.
- **Supported host:** with Excel closed, run
  `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\host\Verify-NSFR-Branch.ps1 -Branch release/0.2.0`.
  It builds the neutral harness in a new workbook, runs its self-test and
  writes a host evidence record.

The [installation guide](docs/INSTALLATION.md) gives the prerequisites, the
manual route and troubleshooting.

<a id="layout"></a>

## 🗂️ Layout

| Path | Content |
| --- | --- |
| `docs/` | Scope, architecture, conventions, governance and decisions; `contracts/`, `methodology/` and `validation/` hold the contracts, the source register and the validation rules |
| `src/` | The admitted VBA modules: the prototype's core (`core/`), its API with the typed request and result (`api/`), its host module and the host synchronization module (`host/`), and the manifest of the workbook's components |
| `templates/` | The macro-free workbook template, generated by `tools/build_template.py` |
| `tests/` | The neutral VBA harness (`core/`), the numerical fixtures (`fixtures/`) and the host evidence records (`evidence/`) |
| `tools/` | The portable checks, their tests and the host scripts (`host/`) |
| `prototype/` | My benchmark prototype's specification, builder, regression and derivations, stored and not admitted (ADR-011) |
| `.github/` | Workflows, issue forms, the PR template, the Dependabot configuration and the label catalogue with its scripts |

Admitted core and API modules live in `src/core/` and `src/api/`
([architecture](docs/ARCHITECTURE.md)).

<a id="documentation"></a>

## 📚 Documentation

| Read | Purpose |
| --- | --- |
| [Scope](docs/SCOPE.md) · [Architecture](docs/ARCHITECTURE.md) | Users, profiles, boundaries and planned layout |
| [Implementation conventions](docs/IMPLEMENTATION.md) · [Source control](docs/SOURCE_CONTROL.md) | API, numeric, host, encoding and generated-file rules |
| [Installation and host setup](docs/INSTALLATION.md) | Portable checks, host prerequisites, the three routes to run the harness, and troubleshooting |
| [Decision log](docs/DECISIONS.md) · [Backlog](docs/BACKLOG.md) | Selected decisions and later calculation work |
| [Regulatory source register](docs/methodology/SOURCE_REGISTER.md) | NSFR sources, their verification, concept mapping and applicability of the planned profile |
| [Input and result contracts](docs/contracts/CONTRACTS.md) | Field dictionary, parameter and result schemas, diagnostics and synthetic examples |
| [Numerical fixtures and validation rules](docs/validation/VALIDATION.md) · [Host evidence](docs/validation/HOST_EVIDENCE.md) | Fixture schema, independent derivation, scales, rounding, comparison and the case plan; the record of a run on the supported host |
| [Contributor guide](CONTRIBUTING.md) · [Code of conduct](CODE_OF_CONDUCT.md) · [Working rules](AGENTS.md) · [Tooling](tools/README.md) · [VBA house style](docs/VBA_HOUSE_STYLE.md) | Expected behavior, editorial rules, reproducible checks and implementation review |
| [Neutral test harness](tests/README.md) | The VBA test harness, its self-test and how to run it in Excel |
| [NSFR benchmark prototype](prototype/README.md) | My prototype, stored with its behavior as delivered and not admitted (ADR-011) |
| [Documentation style](docs/WRITING_STYLE.md) | Consistent glyphs, badges, navigation and evidence wording |
| [Governance](docs/GOVERNANCE.md) | Issues, labels, branches and integration |
| [Release procedure](docs/RELEASE.md) · [Changelog](CHANGELOG.md) · [Setup readiness](docs/SETUP_READINESS.md) | Versions, release candidate, tag, rollback, milestone closure, what each version adds, and the readiness reports of v0.1.0 and v0.2.0 |
| [Repository settings](docs/REPOSITORY_SETTINGS.md) · [Settings evidence](docs/REPOSITORY_SETTINGS_EVIDENCE.md) | Non-default settings and their dated read-back |
| [License](LICENSE) · [Distribution](docs/LICENSING.md) · [Third-party notices](docs/licenses/THIRD_PARTY_NOTICES.txt) · [Provenance](docs/PROVENANCE.md) · [File audit](docs/FILE_AUDIT.md) · [Documentation audit](docs/DOC_AUDIT.md) | MPL-2.0 selection, rights, attributions, provenance inventory, and the audits of every tracked file and of the documentation |
| [Synthetic data](docs/DATA_POLICY.md) · [Security](SECURITY.md) | Data boundaries and private vulnerability reporting |
| [Traffic history](docs/TRAFFIC.md) | Daily traffic collection, its credential and its alert |

<a id="validation"></a>

## ✅ Validation

The required **Repository integrity** check validates committed text, Markdown
file and explicit-anchor links, fences, YAML and workflow syntax, strict Python
typing/lint/tests, the input/result contracts and their examples, the
numerical fixtures, the VBA static rules and the manifest, the workbook
template against its generator, the label catalogue and the issue-form
configuration. Live
issues are audited separately by the issue triage workflow. The check runs on
documentation-only and synchronization PRs. It never runs Excel: a run on
the supported host is proved only by a [host evidence record](docs/validation/HOST_EVIDENCE.md),
bound to its commit and validated by the `host-evidence` gate (#14). The
synchronization round trip is run by `tools/host/Test-NSFR-Sync.ps1` (#13),
which writes a synchronization record validated by the same gate; it passed
at `e85af34` ([record](tests/evidence/sync/e85af345d203cd50e0ebe9ecda09622af2704530.json), #195), and again at `658717c` with the twelve components of the admitted engine ([record](tests/evidence/sync/658717c99c7905a62f83df8521ce0e9233fa497d.json), #137). `tools/host/Test-NSFR-Fixtures.ps1` runs the registered
fixtures through the engine and writes a fixture record, also validated by
that gate; both fixtures passed at `ca1be29` ([record](tests/evidence/fixtures/ca1be29217e02d0fe3f875a593648332535ba120.json), #138). `tools/host/Test-NSFR-Operation.ps1`
runs the engine's success, primary error and failed restore cases and writes
an operation record, validated by that gate too; all four cases passed at `658717c` ([record](tests/evidence/operation/658717c99c7905a62f83df8521ce0e9233fa497d.json), #137). Independent numerical validation comes later. Follow the commands in
[governance](docs/GOVERNANCE.md#local-validation) for portable local checks.

<a id="roadmap"></a>

## 🗺️ Roadmap

The repository setup, v0.1.0, was tagged on 2026-11-10 (#22). The
[v0.2.0 prototype setup milestone](https://github.com/danielep71/K-NSFR/milestone/2)
uses `release/0.2.0` as its active development branch. Task PRs target that
branch; I control integration into `main`. The
[follow-on backlog](docs/BACKLOG.md) separates future calculation work from
these setup milestones. No release or numerical capability is implied by the
branch name.

<a id="license-data-and-security"></a>

## ⚖️ License, data and security

K-NSFR uses [MPL-2.0](LICENSE) for contributions the rights holders can license.
The repository has been public since 2026-10-28; the post-publication review
is recorded in #19. Examples and fixtures must be synthetic. Report
suspected vulnerabilities privately as described in [SECURITY.md](SECURITY.md).
