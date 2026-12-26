<a id="synthetic-data-policy"></a>

# 🧪 Synthetic-data policy

**K-NSFR** · [Overview](../README.md) · [Documentation](../README.md#documentation) · [Governance](GOVERNANCE.md)

[![Stage](https://img.shields.io/badge/Stage-Prototype_setup-BF8700?style=flat-square)](../README.md#status)

What data this repository may hold, and how to check it before committing.

<a id="allowed-data"></a>

## ✅ Allowed data

Repository issues, source, fixtures, workbooks, test outputs, logs, screenshots,
and PR attachments may contain only synthetic or suitably non-identifying data.
Construct examples independently; avoid copying or lightly masking real client,
employer, employee, customer, account, or transaction records. Fictional names,
identifiers, dates, and amounts must not be reversible to real cases. Record
fixture generation method and expected-result provenance when numerical cases
are introduced. No production feeds, credentials, or proprietary templates are
admitted to this setup repository.

<a id="review-before-committing"></a>

## 🔍 Review before committing

Before adding a fixture or artifact, inspect its content and metadata, including
hidden workbook sheets, comments, author fields, external links, embedded
objects, and cached data. Treat an unexpected real-world match or uncertain
source as a blocker: keep it outside the repo and ask me for private
review. Do not reproduce questionable material in an issue or PR. The repository
holds one workbook, the macro-free template `templates/NSFR_Template.xlsx`,
with layout only and no data; its numerical fixtures are the neutral synthetic FX-0001
and FX-0002, drawn from the synthetic demo of the non-admitted prototype.
