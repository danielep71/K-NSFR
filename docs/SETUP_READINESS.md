<a id="setup-readiness-report"></a>

# 🏁 Setup readiness reports

**K-NSFR** · [Overview](../README.md) · [Documentation](../README.md#documentation) · [Governance](GOVERNANCE.md)

[![Stage](https://img.shields.io/badge/Stage-Prototype_setup-BF8700?style=flat-square)](../README.md#status)

One report per version summarizes what it delivers, what it does not, and
what comes next. Each report is a snapshot of its release candidate and is
not updated afterwards: the [changelog](../CHANGELOG.md) records what
changed since.

<a id="v020"></a>

## 🏷️ v0.2.0, prototype setup

Tracking: #203. The exact candidate, its runs and my review are recorded in
#203 and in the release PR, as the
[release procedure](RELEASE.md#release-candidate) requires. The report is a
snapshot of the v0.2.0 candidate, dated 2026-12-26 in the
[changelog](../CHANGELOG.md#v020).

> [!IMPORTANT]
> v0.2.0 admits my benchmark prototype as an engine that runs in Excel. Its
> results are not validated: its parameter set and both fixtures are drafts I
> have not reviewed. It makes no NSFR correctness or compliance claim.

<a id="v020-capabilities"></a>

### ✅ Completed capabilities

| Capability | Where | Issues |
| --- | --- | --- |
| Macro-free workbook template, generated reproducibly and checked by the `template` gate | [Template](SOURCE_CONTROL.md#workbook-template) | #13, #207, #251 |
| Synchronization of the listed VBA components between `src/` and a workbook, with a synchronization record | [Installation](INSTALLATION.md#template-and-synchronization), [record](validation/HOST_EVIDENCE.md#synchronization-record) | #13, #195 |
| Scope of the reconciliation with a bank's C 80.00, C 81.00 and C 84.00 figures (ADR-013) | [Scope](SCOPE.md), [decisions](DECISIONS.md) | #133 |
| Contract 2.1.0 (ADR-014) and fixture rules version 2 | [Contracts](contracts/CONTRACTS.md), [validation](validation/VALIDATION.md) | #134, #135 |
| VBA house style (ADR-012), checked by the `vba-static` gate | [House style](VBA_HOUSE_STYLE.md) | #222, #223 |
| The prototype's typed API, its `Decimal` calculation, and its regulatory tables verified against S-01 and R-02 | [Prototype](../prototype/README.md), [register](methodology/SOURCE_REGISTER.md) | #132, #134, #135, #226 |
| The prototype's VBA admitted into `src/` as an engine on the contract template, with its known defects fixed | `src/manifest.txt`, [implementation](IMPLEMENTATION.md) | #137, #227, #228, #229 |
| Operation and cleanup in Excel: success, a primary error, a failed restore and both | [Operation record](validation/HOST_EVIDENCE.md#operation-record) | #137 |
| Validation fixtures `FX-0001` and `FX-0002`, executed by the engine on the supported host | [Validation](validation/VALIDATION.md#case-plan), [fixture record](validation/HOST_EVIDENCE.md#fixture-record) | #135, #136, #138 |
| Harness checks of final line breaks and of cleanup case IDs | [Harness](../tests/README.md#what-fails-a-run) | #230, #231 |
| The required check on every PR, the review of an unchanged synchronization PR, and the scope of local checks | [Governance](GOVERNANCE.md), [contributing](../CONTRIBUTING.md) | #213, #214, #217 |

<a id="v020-limitations"></a>

### ⚠️ Limitations

- **No validated calculation:** the engine computes ASF, RSF and the ratio
  with the prototype's parameter set, a draft that is not the reviewed set of
  PROD-01. Both fixtures stay `draft` until I review them. The factor of
  C 80.00 row 1.10.4 is unresolved
  ([register](methodology/SOURCE_REGISTER.md#unresolved-interpretations)).
- **Host coverage:** every host record of this version comes from one host,
  Windows 11 Enterprise 25H2 with 64-bit Microsoft 365 Apps, on two builds:
  OS build 26200.9974 with Apps build 20527.20194 for the records of
  2026-12-11 and 2026-12-19, and OS build 26200.10251 with Apps build
  20625.20254 for the harness and synchronization records of the candidate
  (#203). The LibreOffice regression is no host
  evidence. The routes listed as not executed in the
  [installation guide](INSTALLATION.md#executed-outcomes) are NOT RUN.
- **Review:** I am the sole maintainer. The rulesets require no approving
  review, and the automated code review is not an independent approval.

<a id="v020-next-milestone"></a>

### 🗺️ Next milestone

No milestone after v0.2.0 exists yet. The next work is the
[calculation backlog](BACKLOG.md#later-calculation-work), from PROD-01; I
create its milestone and issues when I schedule it.

<a id="v010"></a>

## 🏷️ v0.1.0, repository setup

This report summarizes what the repository setup delivers, what it does not,
and what comes next. Tracking: #22. The exact candidate, its runs and my
review are recorded in #22 and in the release PR, as the
[release procedure](RELEASE.md#release-candidate) requires.

The report is a snapshot of v0.1.0, tagged on 2026-11-10. It is not updated
as v0.2.0 progresses: the [changelog](../CHANGELOG.md) records what changed
since.

> [!IMPORTANT]
> v0.1.0 is a repository setup. It contains no NSFR calculation, no admitted
> engine or workbook and no verified regulatory parameter. It certifies the
> process, not a result.

<a id="capabilities"></a>

### ✅ Completed capabilities

| Capability | Where | Issues |
| --- | --- | --- |
| Release-branch workflow, review evidence and issue closure | [Governance](GOVERNANCE.md), [release procedure](RELEASE.md) | #1, #19, #50 |
| Scope, architecture and decisions ADR-001 to ADR-011 | [Scope](SCOPE.md), [architecture](ARCHITECTURE.md), [decisions](DECISIONS.md) | #2 |
| License, provenance, synthetic data and security policies | [Licensing](LICENSING.md), [provenance](PROVENANCE.md), [data policy](DATA_POLICY.md), [SECURITY.md](../SECURITY.md) | #3, #68, #69 |
| Source-control, implementation and VBA conventions | [Source control](SOURCE_CONTROL.md), [implementation](IMPLEMENTATION.md), [house style](VBA_HOUSE_STYLE.md) | #4, #5, #118 |
| Issue forms, label catalogue and issue triage with dates | [Governance](GOVERNANCE.md#issues) | #7, #83, #89, #167 |
| One required check of 17 portable gates, hash-locked tools and SHA-pinned actions | [Tooling](../tools/README.md) | #6, #93, #117, #145 |
| Repository settings, read back and enforced | [Settings evidence](REPOSITORY_SETTINGS_EVIDENCE.md) | #15, #80 |
| Regulatory source register for the planned profile | [Register](methodology/SOURCE_REGISTER.md) | #8 |
| Input, parameter and result contracts with synthetic examples | [Contracts](contracts/CONTRACTS.md) | #9 |
| Numerical fixture schema and validation rules | [Validation](validation/VALIDATION.md) | #10 |
| VBA static checks | [Tooling](../tools/README.md#vba-static-checks) | #11 |
| Neutral VBA harness, run on the supported host | [Harness](../tests/README.md), [records](../tests/evidence/README.md) | #12, #14 |
| Host evidence bound to a commit, recorded and verified by script | [Host evidence](validation/HOST_EVIDENCE.md), [installation](INSTALLATION.md) | #14, #18 |
| Daily traffic collection | [Traffic](TRAFFIC.md) | #16 |
| Audit of every tracked file and of the documentation | [File audit](FILE_AUDIT.md), [documentation audit](DOC_AUDIT.md) | #20, #21 |

<a id="limitations"></a>

### ⚠️ Limitations

- **No calculation:** no ASF, RSF or ratio exists. The benchmark
  [prototype](../prototype/README.md) is stored and not admitted (ADR-011).
- **Host coverage:** one host build ran the neutral harness, on Windows 11
  Enterprise 25H2 with Microsoft 365 Apps build 20430.20180, 64-bit. Other
  hosts are NOT RUN.
- **No workbook template or source synchronization:** they come with #13.
- **Review:** I am the sole maintainer. The rulesets require no approving
  review, and the automated code review is not an independent approval.
- **Issue records:**
  - The 54 issues closed before the start-date rule of 2026-11-09 (#167) have
    no start date. The rule applies to open issues.
  - #1 to #7 were closed on 2026-10-28, before the closure rule of #50. Their
    evidence links are in their bodies; only #4 also has a resolution section,
    from its maintenance audit.
- **Historical review gaps:** the gaps recorded in #22 on 2026-10-30 and
  2026-11-01 stay as recorded. Some early PRs carry an automated review of an
  earlier head, or an accepted review of the base merge only.

<a id="practices"></a>

### 🧭 Setup practices

The [release procedure](RELEASE.md#setup-practices) records each setup
practice as adopted, adapted, authored, deferred or not adopted, with its
reason.

<a id="next-milestone"></a>

### 🗺️ Next milestone: v0.2.0 - Prototype Setup

| Issue | Work |
| --- | --- |
| #13 | Host template and source synchronization |
| #132 | Verify the prototype's regulatory tables against the source register |
| #133 | Decide the scope of the reconciliation with a bank's NSFR templates |
| #134 | Use VBA Decimal in the prototype's calculation core |
| #135 | Reconcile the prototype's input model with the NSFR contract |
| #136 | Register the prototype's demo and Python reference as numerical fixtures |
| #137 | Admit the prototype's VBA modules into `src/` |
| #138 | Run the admitted prototype in Excel and record host evidence |

The calculation work after it is in the [backlog](BACKLOG.md#later-calculation-work).
