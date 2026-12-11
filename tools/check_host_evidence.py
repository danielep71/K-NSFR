#!/usr/bin/env python3
"""Validate the host evidence records in tests/evidence/ against Git history.

This Source Code Form is subject to the terms of the Mozilla Public
License, v. 2.0. If a copy of the MPL was not distributed with this
file, You can obtain one at https://mozilla.org/MPL/2.0/.

A record states what one run on the supported host did with one exact commit
(docs/validation/HOST_EVIDENCE.md). This checker reads each record and
rejects one that is not bound to its candidate: an unknown or unreachable
commit, one outside the published main or release history, a dirty worktree, a fingerprint that differs from the commit's files,
an unsupported host, an inconsistent or non-finite summary, a result that the
steps do not support, or a machine detail that must not be published. With
--candidate SHA it also requires a PASS record for that commit, and reports a
missing or stale one. Read-only; it never runs Excel.

The records of the synchronization round trip, in tests/evidence/sync/, are
bound the same way: to a published commit, the supported host and the
fingerprints of the template, the manifest and the files it lists, with
checks and a result that agree and the documented self-test output in a
passing log.

The records of the registered fixtures run on the supported host, in
tests/evidence/fixtures/, are bound the same way, to the fingerprints of the
template, the manifest and its files, the fixture workbook writer and every
fixture file. Each lists every fixture registered at the candidate with its
steps and the values the engine wrote; the checker compares those values
with the fixture's expected result again, so a comparison step that claims
PASS must hold.

The records of the operation run, in tests/evidence/operation/, carry the
fingerprints of a fixture record. They give the four cases of the operation
and cleanup rule on one fixture workbook: success, a primary error, a failed
restore and both. The checker derives each case's result again from the
returned text and the settings before and after the run.
"""

from __future__ import annotations

import argparse
import csv
import datetime as dt
import hashlib
import io
import json
import re
import subprocess
import sys
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

EVIDENCE = Path("tests/evidence")
SCHEMA = "k-nsfr-host-evidence/1"
HARNESS_DIR = "tests/core/"
CONFIG = (".gitattributes",)
VBA_SUFFIXES = (".bas", ".cls", ".frm")
EXPECTED_SOURCE = "tests/README.md"

PASS, FAIL, NOT_RUN = "PASS", "FAIL", "NOT_RUN"
STEPS = ("import", "compile", "run", "cleanup")
KEYS = {"schema", "candidate_sha", "recorded_on", "worktree_clean", "host", "fingerprints",
        "steps", "result", "output", "reason"}
REQUIRED = KEYS - {"output", "reason"}
HOST_KEYS = {"os", "excel", "bitness"}

SYNC_EVIDENCE = EVIDENCE / "sync"
SYNC_SCHEMA = "k-nsfr-sync-evidence/1"
TEMPLATE = "templates/NSFR_Template.xlsx"
MANIFEST = "src/manifest.txt"
SYNC_CHECKS = ("import_1", "import_2", "compile", "self_test", "export", "round_trip",
               "layout", "backup")
SYNC_KEYS = {"schema", "candidate_sha", "recorded_on", "worktree_clean", "host",
             "fingerprints", "checks", "result", "log", "reason"}
SYNC_REQUIRED = SYNC_KEYS - {"reason"}

FIXTURE_EVIDENCE = EVIDENCE / "fixtures"
FIXTURE_SCHEMA = "k-nsfr-fixture-evidence/1"
FIXTURES_DIR = "tests/fixtures/"
FIXTURE_TOOLS = ("tools/build_template.py", "tools/build_fixture_workbook.py")
FIXTURE_STEPS = ("build", "import", "compile", "run", "compare", "cleanup")
FIXTURE_KEYS = {"schema", "candidate_sha", "recorded_on", "worktree_clean", "host",
                "fingerprints", "fixtures", "result", "reason"}
FIXTURE_REQUIRED = FIXTURE_KEYS - {"reason"}
FIXTURE_ENTRY_KEYS = {"fixture_id", "folder", "steps", "observed", "result", "reason"}
OBSERVED_KEYS = {"outcome", "available_stable_funding", "required_stable_funding", "ratio",
                 "accepted", "rejected", "unbooked"}
# The run's own line: a valid reference run without errors or warnings.
OPERATION_EVIDENCE = EVIDENCE / "operation"
OPERATION_SCHEMA = "k-nsfr-operation-evidence/1"
OPERATION_STEPS = ("build", "import", "compile", "cleanup")
OPERATION_KEYS = {"schema", "candidate_sha", "recorded_on", "worktree_clean", "host",
                  "fingerprints", "fixture", "steps", "cases", "result", "reason"}
OPERATION_REQUIRED = OPERATION_KEYS - {"reason"}
CASE_KEYS = {"case", "before", "returned", "after", "result", "reason"}
STATE_KEYS = {"calculation", "enable_events", "screen_updating"}
# The settings the script sets before each case; BeginOperation changes all three.
BEFORE = {"calculation": "semiautomatic", "enable_events": True, "screen_updating": True}
# The fault the script sets leaves EnableEvents as BeginOperation set it.
NOT_RESTORED = {**BEFORE, "enable_events": False}
RESTORE_NOTE = " | settings not restored: EnableEvents"
MISSING_PROFILE = (r"^FAIL: Workbook name 'profile_id' is missing: rebuild the template\. "
                   r"\(-?\d+\)")
# Each case: the pattern of the returned text and the settings after the run.
OPERATION_CASES = {
    "success": (r"^OK: VALID \| REFERENCE \| errors 0, warnings 0 \|(?!.*settings not restored).*$",
                BEFORE),
    "failed_restore": (r"^OK: VALID \| REFERENCE \| errors 0, warnings 0 \|"
                       r"(?:(?!settings not restored).)*" + re.escape(RESTORE_NOTE) + "$", NOT_RESTORED),
    "primary_error": (MISSING_PROFILE + "$", BEFORE),
    "primary_error_failed_restore": (MISSING_PROFILE + re.escape(RESTORE_NOTE) + "$", NOT_RESTORED),
}
CLEAN_RUN = re.compile(r"^OK: VALID \| REFERENCE \| errors 0, warnings 0 \|")

SHA = re.compile(r"^[0-9a-f]{40}$")
WINDOWS_DETAILS = re.compile(r"\b\d{2}H\d\b.*\bOS build \d+\.\d+\b")
SHA256 = re.compile(r"^[0-9a-f]{64}$")
CASE = re.compile(r"^([A-Z0-9-]{1,32}) (PASS|FAIL|SKIPPED|MISSING)(?: .*)?$")
COUNT_NAMES = ("declared", "executed", "passed", "failed", "skipped", "missing",
               "undeclared", "cleanup_failed", "problems")
COUNTS = re.compile(r"^COUNTS " + " ".join(rf"{name}=(\S+)" for name in COUNT_NAMES) + "$")
# Details that identify a person or a machine never belong in a public record.
PRIVATE = (
    (re.compile(r"[A-Za-z]:\\+(?:Users|Documents and Settings)\\", re.I), "a user folder path"),
    (re.compile(r"(?:^|[\s(\"'])/(?:Users|home)/", re.I), "a user folder path"),
    (re.compile(r"\\\\[A-Za-z0-9._-]+\\"), "a network share path"),
    (re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"), "an e-mail address"),
    (re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b"), "an IP address"),
)


def git(*args: str, root: Path) -> bytes:
    return subprocess.check_output(["git", *args], cwd=root, stderr=subprocess.DEVNULL)


def git_ok(*args: str, root: Path) -> bool:
    return subprocess.run(["git", *args], cwd=root, capture_output=True).returncode == 0


def strings(value: Any) -> list[str]:
    if isinstance(value, str):
        return [value]
    if isinstance(value, Mapping):
        return [s for item in value.values() for s in strings(item)]
    if isinstance(value, list):
        return [s for item in value for s in strings(item)]
    return []


def expected_fingerprints(sha: str, root: Path) -> dict[str, str]:
    """The SHA-256 of the bytes stored in Git (LF), never of a CRLF checkout."""
    names = git("ls-tree", "-r", "--name-only", sha, "--", HARNESS_DIR, *CONFIG,
                root=root).decode().split()
    modules = [n for n in names if n.startswith(HARNESS_DIR) and n.endswith(VBA_SUFFIXES)]
    return {name: hashlib.sha256(git("cat-file", "blob", f"{sha}:{name}", root=root)).hexdigest()
            for name in [*modules, *[n for n in CONFIG if n in names]]}


def expected_sync_fingerprints(sha: str, root: Path) -> dict[str, str]:
    """The template, the manifest and every file it lists, as stored in Git."""
    names = set(git("ls-tree", "-r", "--name-only", sha, root=root).decode().split())
    if MANIFEST not in names:
        return {}
    listed = [line.split()[1] for line in git("show", f"{sha}:{MANIFEST}", root=root)
              .decode().splitlines() if line.strip() and not line.startswith("#")
              and len(line.split()) == 2]
    files = [TEMPLATE, MANIFEST, *listed, *CONFIG]
    return {name: hashlib.sha256(git("cat-file", "blob", f"{sha}:{name}", root=root)).hexdigest()
            for name in files if name in names}


def expected_fixture_fingerprints(sha: str, root: Path) -> dict[str, str]:
    """The synchronized workbook, the fixture writer and every fixture file, as stored in Git."""
    base = expected_sync_fingerprints(sha, root)
    if not base:
        return {}
    names = git("ls-tree", "-r", "--name-only", sha, root=root).decode().split()
    files = [*FIXTURE_TOOLS, *sorted(n for n in names if n.startswith(FIXTURES_DIR))]
    return {**base, **{name: hashlib.sha256(git("cat-file", "blob", f"{sha}:{name}", root=root))
                       .hexdigest() for name in files if name in names}}


def registered_fixtures(sha: str, root: Path) -> dict[str, dict[str, Any]]:
    """Each fixture folder at the candidate with its fixture.json and its position count."""
    names = git("ls-tree", "-r", "--name-only", sha, "--", FIXTURES_DIR, root=root).decode().split()
    fixtures = {}
    for name in names:
        if not name.endswith("/fixture.json"):
            continue
        folder = name.rsplit("/", 1)[0]
        fixture = json.loads(git("show", f"{sha}:{name}", root=root))
        inputs = fixture.get("inputs", {}) if isinstance(fixture, dict) else {}
        try:
            text = git("show", f"{sha}:{folder}/{inputs.get('positions', '')}", root=root).decode()
            positions = len(list(csv.DictReader(io.StringIO(text))))
        except subprocess.CalledProcessError:
            positions = -1
        fixtures[folder] = {"fixture": fixture, "positions": positions}
    return fixtures


def expected_output(sha: str, root: Path) -> list[str] | None:
    """The self-test summary that tests/README.md documents at the candidate."""
    try:
        text = git("show", f"{sha}:{EXPECTED_SOURCE}", root=root).decode()
    except subprocess.CalledProcessError:
        return None
    match = re.search(r"the self-test prints:\s*```text\n(.*?)\n```", text, re.S)
    return match.group(1).split("\n") if match else None


def summary_findings(output: Sequence[str]) -> list[str]:
    """Counts that are not finite non-negative integers, or that contradict the lines."""
    counts_lines = [line for line in output if line.startswith("COUNTS ")]
    if len(counts_lines) != 1:
        return [f"output: expected one COUNTS line, found {len(counts_lines)}"]
    match = COUNTS.match(counts_lines[0])
    if not match:
        return ["output: the COUNTS line does not list the nine counts in order"]
    if not all(value.isdigit() and value.isascii() for value in match.groups()):
        return ["output: every count must be a finite non-negative integer"]
    n = dict(zip(COUNT_NAMES, (int(v) for v in match.groups()), strict=True))
    # The case lines come after SUITE and before the cleanup, problem and count lines.
    end = next(i for i, line in enumerate(output)
               if line.startswith(("CLEANUP FAILED ", "PROBLEM ", "COUNTS ")))
    body = output[1:end] if output[0].startswith("SUITE ") else output[:end]
    cases = [m.group(2) for m in map(CASE.match, body) if m]
    if len(cases) != len(body):
        findings_head = [f"output: {len(body) - len(cases)} case lines are not 'ID OUTCOME'"]
    else:
        findings_head = []
    tally = {outcome: cases.count(outcome) for outcome in ("PASS", "FAIL", "SKIPPED", "MISSING")}
    findings = findings_head
    expected = {
        "declared": len(cases),
        "passed": tally["PASS"], "failed": tally["FAIL"],
        "skipped": tally["SKIPPED"], "missing": tally["MISSING"],
        "executed": n["passed"] + n["failed"],
        "cleanup_failed": sum(line.startswith("CLEANUP FAILED ") for line in output),
        "problems": sum(line.startswith("PROBLEM ") for line in output),
    }
    for name, value in expected.items():
        if n[name] != value:
            findings.append(f"output: {name}={n[name]} but the lines give {value}")
    passed = (n["declared"] > 0 and n["passed"] == n["declared"]
              and n["cleanup_failed"] == 0 and n["problems"] == 0)
    result = output[-1] if output else ""
    if result not in ("RESULT PASS", "RESULT FAIL"):
        findings.append("output: the last line must be RESULT PASS or RESULT FAIL")
    elif (result == "RESULT PASS") != passed:
        findings.append(f"output: {result} contradicts the counts")
    return findings


def step_findings(record: Mapping[str, Any]) -> list[str]:
    steps = record.get("steps")
    if not isinstance(steps, Mapping) or set(steps) != set(STEPS) or any(
            steps[s] not in (PASS, FAIL, NOT_RUN) for s in STEPS):
        return [f"steps: must give {', '.join(STEPS)}, each PASS, FAIL or NOT_RUN"]
    findings = []
    for before, after in zip(STEPS, STEPS[1:3], strict=False):
        if steps[before] != PASS and steps[after] != NOT_RUN:
            findings.append(f"steps: {after} is {steps[after]} although {before} is {steps[before]}")
    if steps["import"] == NOT_RUN and steps["cleanup"] != NOT_RUN:
        findings.append("steps: cleanup cannot run without an import")
    values = set(steps.values())
    result = PASS if values == {PASS} else FAIL if FAIL in values else NOT_RUN
    if record.get("result") != result:
        findings.append(f"result: the steps give {result}, the record says {record.get('result')}")
    if result != PASS and not str(record.get("reason", "")).strip():
        findings.append("reason: required when a step failed or did not run")
    return findings


def output_findings(record: Mapping[str, Any], expected: list[str] | None) -> list[str]:
    run = (record.get("steps") or {}).get("run") if isinstance(record.get("steps"), Mapping) else None
    output = record.get("output")
    if run == NOT_RUN:
        return [] if output is None else ["output: given although the run did not happen"]
    if not isinstance(output, list) or not all(isinstance(s, str) for s in output):
        return ["output: the complete Immediate-window output is required, one string per line"]
    if not output:
        # A run stopped by a runtime error returns no summary at all.
        return [] if run == FAIL else ["output: a passing run prints the self-test summary"]
    if expected is None:
        return [f"output: no documented self-test output in {EXPECTED_SOURCE} at the candidate"]
    if run == PASS and output != expected:
        return [f"output: differs from the self-test output documented in {EXPECTED_SOURCE}"]
    if run == FAIL and output == expected:
        return ["output: equals the documented passing output, so the run did not fail"]
    return summary_findings(output) if run == PASS or any(s.startswith("COUNTS ")
                                                           for s in output) else []


def host_findings(host: Any) -> list[str]:
    if not isinstance(host, Mapping) or set(host) != HOST_KEYS or not all(
            isinstance(host[k], str) and host[k].strip() for k in HOST_KEYS):
        return [f"host: must give exactly {sorted(HOST_KEYS)} as text"]
    findings = []
    if not host["os"].startswith("Windows 11"):
        findings.append("host: os must be Windows 11, the supported host")
    elif not WINDOWS_DETAILS.search(host["os"]):
        findings.append("host: os must give the Windows version and OS build, "
                        "as Settings > System > About shows them (24H2, OS build 26100.2314)")
    if "Microsoft 365" not in host["excel"] or not re.search(r"Version \S+ \(Build [\d.]+",
                                                              host["excel"]):
        findings.append("host: excel must be Microsoft 365 with its version and build, "
                        "as the recorder writes them")
    if host["bitness"] != "64-bit":
        findings.append("host: bitness must be 64-bit, the supported host")
    return findings


def published_candidate(sha: str, root: Path) -> bool:
    """Only published main/release ancestry survives task-PR squash integration."""
    refs = git("for-each-ref", "--format=%(refname)",
               "refs/remotes/origin/main", "refs/remotes/origin/release/", root=root)
    names = refs.decode().splitlines()
    return any(git_ok("merge-base", "--is-ancestor", sha, ref, root=root)
               for ref in names if ref == "refs/remotes/origin/main"
               or ref.startswith("refs/remotes/origin/release/"))


def candidate_findings(record: Mapping[str, Any], name: str, root: Path,
                       today: dt.date) -> tuple[list[str], str | None]:
    sha = record.get("candidate_sha")
    if not isinstance(sha, str) or not SHA.match(sha):
        return ["candidate_sha: must be a full 40-character lower-case SHA"], None
    findings = []
    if name != f"{sha}.json":
        findings.append(f"file name must be {sha}.json")
    if not git_ok("cat-file", "-e", f"{sha}^{{commit}}", root=root):
        return findings + [f"candidate_sha: commit {sha} is not in this clone; "
                           "fetch the full history"], None
    if not git_ok("merge-base", "--is-ancestor", sha, "HEAD", root=root):
        findings.append(f"candidate_sha: {sha} is not an ancestor of HEAD; test a commit of "
                        "the release branch or main, never one that a squash merge discards")
    if not published_candidate(sha, root):
        findings.append(f"candidate_sha: {sha} is not in published main/release history; "
                        "fetch origin main and release branches, then test a published commit")
    recorded = record.get("recorded_on")
    committed = dt.date.fromisoformat(git("show", "-s", "--format=%cs", sha, root=root)
                                      .decode().strip())
    try:
        day = dt.date.fromisoformat(str(recorded))
    except ValueError:
        findings.append("recorded_on: must be an ISO date YYYY-MM-DD")
    else:
        if not committed <= day <= today:
            findings.append(f"recorded_on: {day} must fall between the commit date "
                            f"{committed} and today")
    return findings, sha


def load(path: Path) -> tuple[dict[str, Any] | None, list[str]]:
    try:
        record = json.loads(path.read_text(encoding="utf-8"))
    except (ValueError, UnicodeDecodeError) as error:
        return None, [f"not valid UTF-8 JSON: {error}"]
    if not isinstance(record, dict):
        return None, ["must be a JSON object"]
    return record, []


def envelope_findings(record: Mapping[str, Any], keys: set[str], required: set[str],
                      schema: str) -> list[str]:
    """Fields, schema, clean worktree, host and private details: common to both records."""
    findings = []
    if set(record) - keys:
        findings.append(f"unknown fields {sorted(set(record) - keys)}")
    if required - set(record):
        return findings + [f"missing fields {sorted(required - set(record))}"]
    if record["schema"] != schema:
        findings.append(f"schema: must be {schema}")
    if record["worktree_clean"] is not True:
        findings.append("worktree_clean: the modules must come from a clean checkout")
    for text in strings(record):
        for pattern, label in PRIVATE:
            if pattern.search(text):
                findings.append(f"contains {label}; remove machine and personal details")
    return findings + host_findings(record["host"])


def fingerprint_findings(fingerprints: Any, expected: Mapping[str, str], sha: str) -> list[str]:
    if not isinstance(fingerprints, Mapping) or set(fingerprints) != set(expected):
        return [f"fingerprints: must cover exactly {sorted(expected)}"]
    findings = []
    for name, digest in sorted(fingerprints.items()):
        if not isinstance(digest, str) or not SHA256.match(digest.lower()):
            findings.append(f"fingerprints: {name} is not a SHA-256")
        elif digest.lower() != expected[name]:
            findings.append(f"fingerprints: {name} differs from the file at {sha[:12]}")
    return findings


def record_findings(path: Path, root: Path, today: dt.date) -> list[str]:
    record, findings = load(path)
    if record is None:
        return findings
    findings = envelope_findings(record, KEYS, REQUIRED, SCHEMA)
    if REQUIRED - set(record):
        return findings
    findings += step_findings(record)
    more, sha = candidate_findings(record, path.name, root, today)
    findings += more
    if sha is None:
        return findings
    findings += fingerprint_findings(record["fingerprints"], expected_fingerprints(sha, root), sha)
    return findings + output_findings(record, expected_output(sha, root))


def check_findings(record: Mapping[str, Any]) -> list[str]:
    checks = record.get("checks")
    if not isinstance(checks, Mapping) or set(checks) != set(SYNC_CHECKS) or any(
            checks[c] not in (PASS, FAIL, NOT_RUN) for c in SYNC_CHECKS):
        return [f"checks: must give {', '.join(SYNC_CHECKS)}, each PASS, FAIL or NOT_RUN"]
    findings = []
    if (checks["compile"] == PASS) == (checks["self_test"] == NOT_RUN):
        findings.append("checks: the self-test runs exactly when the project compiles")
    values = set(checks.values())
    result = PASS if values == {PASS} else FAIL if FAIL in values else NOT_RUN
    if record.get("result") != result:
        findings.append(f"result: the checks give {result}, the record says {record.get('result')}")
    if result != PASS and not str(record.get("reason", "")).strip():
        findings.append("reason: required when a check failed or did not run")
    return findings


def log_findings(record: Mapping[str, Any], expected: list[str] | None) -> list[str]:
    log = record.get("log")
    if not isinstance(log, list) or not all(isinstance(s, str) for s in log):
        return ["log: the run's log is required, one string per line"]
    checks = record.get("checks")
    if not isinstance(checks, Mapping) or checks.get("self_test") != PASS:
        return []
    if expected is None:
        return [f"log: no documented self-test output in {EXPECTED_SOURCE} at the candidate"]
    if not any(log[i:i + len(expected)] == expected for i in range(len(log))):
        return [f"log: a passing self-test must print the output documented in {EXPECTED_SOURCE}"]
    return []


def sync_record_findings(path: Path, root: Path, today: dt.date) -> list[str]:
    record, findings = load(path)
    if record is None:
        return findings
    findings = envelope_findings(record, SYNC_KEYS, SYNC_REQUIRED, SYNC_SCHEMA)
    if SYNC_REQUIRED - set(record):
        return findings
    findings += check_findings(record)
    more, sha = candidate_findings(record, path.name, root, today)
    findings += more
    if sha is None:
        return findings
    expected = expected_sync_fingerprints(sha, root)
    if not expected:
        return findings + [f"candidate_sha: {sha[:12]} has no {MANIFEST}"]
    findings += fingerprint_findings(record["fingerprints"], expected, sha)
    return findings + log_findings(record, expected_output(sha, root))


def comparison_problems(observed: Mapping[str, Any], registered: Mapping[str, Any]) -> list[str]:
    """Why the values the engine wrote differ from the fixture's expected result."""
    expected = registered["fixture"].get("expected", {})
    if expected.get("status") != "ok" or expected.get("diagnostics"):
        return ["only a fixture expected ok without diagnostics can be compared"]
    problems = []
    if not CLEAN_RUN.match(str(observed["outcome"])):
        problems.append(f"the run reported {observed['outcome']!r}")
    for key in ("available_stable_funding", "required_stable_funding", "ratio"):
        if observed[key] != expected.get(key):
            problems.append(f"{key} {observed[key]!r}, expected {expected.get(key)!r}")
    counts = (observed["accepted"], observed["rejected"], observed["unbooked"])
    if counts != (registered["positions"], 0, 0):
        problems.append(f"accepted, rejected, not booked {list(counts)}, expected "
                        f"{[registered['positions'], 0, 0]}")
    return problems


def fixture_step_findings(entry: Mapping[str, Any], where: str) -> list[str]:
    steps = entry.get("steps")
    if not isinstance(steps, Mapping) or set(steps) != set(FIXTURE_STEPS) or any(
            steps[s] not in (PASS, FAIL, NOT_RUN) for s in FIXTURE_STEPS):
        return [f"{where}: steps must give {', '.join(FIXTURE_STEPS)}, each PASS, FAIL or NOT_RUN"]
    findings = []
    chain = FIXTURE_STEPS[:-1]
    for before, after in zip(chain, chain[1:], strict=False):
        if steps[before] != PASS and steps[after] != NOT_RUN:
            findings.append(f"{where}: {after} is {steps[after]} although {before} is "
                            f"{steps[before]}")
    if (steps["build"] == PASS) == (steps["cleanup"] == NOT_RUN):
        findings.append(f"{where}: cleanup runs exactly when the workbook was built")
    values = set(steps.values())
    result = PASS if values == {PASS} else FAIL if FAIL in values else NOT_RUN
    if entry.get("result") != result:
        findings.append(f"{where}: the steps give {result}, the entry says {entry.get('result')}")
    if result != PASS and not str(entry.get("reason", "")).strip():
        findings.append(f"{where}: reason required when a step failed or did not run")
    return findings


def observed_findings(entry: Mapping[str, Any], registered: Mapping[str, Any],
                      where: str) -> list[str]:
    steps = entry["steps"]
    observed = entry.get("observed")
    if steps["run"] != PASS:
        return [] if observed is None else [f"{where}: observed given although the run did not pass"]
    if not isinstance(observed, Mapping) or set(observed) != OBSERVED_KEYS:
        return [f"{where}: observed must give exactly {sorted(OBSERVED_KEYS)}"]
    if not all(isinstance(observed[k], str) for k in ("outcome", "available_stable_funding",
                                                      "required_stable_funding", "ratio")) or \
            not all(isinstance(observed[k], int) and not isinstance(observed[k], bool)
                    and observed[k] >= 0 for k in ("accepted", "rejected", "unbooked")):
        return [f"{where}: observed values must be text, and the counts non-negative integers"]
    problems = comparison_problems(observed, registered)
    if steps["compare"] == PASS and problems:
        return [f"{where}: compare is PASS but {problem}" for problem in problems]
    if steps["compare"] == FAIL and not problems:
        return [f"{where}: compare is FAIL but the observed values equal the expected result"]
    return []


def fixture_entries_findings(record: Mapping[str, Any], sha: str, root: Path) -> list[str]:
    entries = record.get("fixtures")
    registered = registered_fixtures(sha, root)
    if not isinstance(entries, list) or not all(isinstance(e, Mapping) for e in entries):
        return ["fixtures: must be a list of one entry per registered fixture"]
    folders = [e.get("folder") for e in entries]
    if sorted(map(str, folders)) != sorted(registered):
        return [f"fixtures: must list each fixture registered at {sha[:12]} once: "
                f"{sorted(registered)}"]
    findings = []
    for entry in entries:
        folder = str(entry["folder"])
        where = f"fixtures: {folder}"
        if set(entry) - FIXTURE_ENTRY_KEYS or {"fixture_id", "folder", "steps", "result"} - set(entry):
            findings.append(f"{where}: fields must be among {sorted(FIXTURE_ENTRY_KEYS)}, with "
                            "fixture_id, folder, steps and result")
            continue
        if entry["fixture_id"] != registered[folder]["fixture"].get("fixture_id"):
            findings.append(f"{where}: fixture_id must be "
                            f"{registered[folder]['fixture'].get('fixture_id')}")
        more = fixture_step_findings(entry, where)
        findings += more
        if not any("steps must give" in f for f in more):
            findings += observed_findings(entry, registered[folder], where)
    results = {e.get("result") for e in entries}
    result = PASS if results == {PASS} else FAIL if FAIL in results else NOT_RUN
    if record.get("result") != result:
        findings.append(f"result: the fixtures give {result}, the record says {record.get('result')}")
    if result != PASS and not str(record.get("reason", "")).strip():
        findings.append("reason: required when a fixture failed or did not run")
    return findings


def fixture_record_findings(path: Path, root: Path, today: dt.date) -> list[str]:
    record, findings = load(path)
    if record is None:
        return findings
    findings = envelope_findings(record, FIXTURE_KEYS, FIXTURE_REQUIRED, FIXTURE_SCHEMA)
    if FIXTURE_REQUIRED - set(record):
        return findings
    more, sha = candidate_findings(record, path.name, root, today)
    findings += more
    if sha is None:
        return findings
    expected = expected_fixture_fingerprints(sha, root)
    if not expected:
        return findings + [f"candidate_sha: {sha[:12]} has no {MANIFEST}"]
    findings += fingerprint_findings(record["fingerprints"], expected, sha)
    return findings + fixture_entries_findings(record, sha, root)


def operation_step_findings(steps: Any) -> list[str]:
    if not isinstance(steps, Mapping) or set(steps) != set(OPERATION_STEPS) or any(
            steps[s] not in (PASS, FAIL, NOT_RUN) for s in OPERATION_STEPS):
        return [f"steps: must give {', '.join(OPERATION_STEPS)}, each PASS, FAIL or NOT_RUN"]
    findings = []
    chain = OPERATION_STEPS[:-1]
    for before, after in zip(chain, chain[1:], strict=False):
        if steps[before] != PASS and steps[after] != NOT_RUN:
            findings.append(f"steps: {after} is {steps[after]} although {before} is {steps[before]}")
    if (steps["build"] == PASS) == (steps["cleanup"] == NOT_RUN):
        findings.append("steps: cleanup runs exactly when the workbook was built")
    return findings


def state_valid(state: Any) -> bool:
    return (isinstance(state, Mapping) and set(state) == STATE_KEYS
            and isinstance(state["calculation"], str)
            and isinstance(state["enable_events"], bool)
            and isinstance(state["screen_updating"], bool))


def operation_case_findings(entry: Mapping[str, Any], name: str, compiled: bool) -> list[str]:
    where = f"cases: {name}"
    if set(entry) - CASE_KEYS or {"case", "result"} - set(entry):
        return [f"{where}: fields must be among {sorted(CASE_KEYS)}, with case and result"]
    result = entry["result"]
    if result not in (PASS, FAIL, NOT_RUN):
        return [f"{where}: result must be PASS, FAIL or NOT_RUN"]
    observed = {"before", "returned", "after"} & set(entry)
    if result == NOT_RUN:
        findings = [] if not observed else [f"{where}: a case not run gives no before, returned or after"]
        if not str(entry.get("reason", "")).strip():
            findings.append(f"{where}: reason required when the case did not run")
        return findings
    if not compiled:
        return [f"{where}: is {result} although the project did not compile"]
    if observed != {"before", "returned", "after"}:
        return [f"{where}: a case that ran gives before, returned and after"]
    if not (state_valid(entry["before"]) and state_valid(entry["after"])
            and isinstance(entry["returned"], str)):
        return [f"{where}: before and after must give calculation as text and enable_events and "
                "screen_updating as true or false, and returned must be text"]
    pattern, after = OPERATION_CASES[name]
    problems = []
    if dict(entry["before"]) != BEFORE:
        problems.append(f"the settings before the run were {dict(entry['before'])}, expected {BEFORE}")
    if not re.match(pattern, entry["returned"]):
        problems.append(f"the run returned {entry['returned']!r}")
    if dict(entry["after"]) != after:
        problems.append(f"the settings after the run were {dict(entry['after'])}, expected {after}")
    if result == PASS and problems:
        return [f"{where}: PASS but {problem}" for problem in problems]
    if result == FAIL and not problems:
        return [f"{where}: FAIL but the returned text and the settings are the expected ones"]
    if result == FAIL and not str(entry.get("reason", "")).strip():
        return [f"{where}: reason required when the case failed"]
    return []


def operation_record_findings(path: Path, root: Path, today: dt.date) -> list[str]:
    record, findings = load(path)
    if record is None:
        return findings
    findings = envelope_findings(record, OPERATION_KEYS, OPERATION_REQUIRED, OPERATION_SCHEMA)
    if OPERATION_REQUIRED - set(record):
        return findings
    more, sha = candidate_findings(record, path.name, root, today)
    findings += more
    if sha is None:
        return findings
    expected = expected_fixture_fingerprints(sha, root)
    if not expected:
        return findings + [f"candidate_sha: {sha[:12]} has no {MANIFEST}"]
    findings += fingerprint_findings(record["fingerprints"], expected, sha)
    if record["fixture"] not in registered_fixtures(sha, root):
        findings.append(f"fixture: must be a fixture folder registered at {sha[:12]}")
    steps = record["steps"]
    more = operation_step_findings(steps)
    findings += more
    cases = record["cases"]
    if not isinstance(cases, list) or not all(isinstance(c, Mapping) for c in cases) or \
            [c.get("case") for c in cases] != list(OPERATION_CASES):
        return findings + [f"cases: must list {', '.join(OPERATION_CASES)}, in this order"]
    if more:
        return findings
    for entry in cases:
        findings += operation_case_findings(entry, entry["case"], steps["compile"] == PASS)
    values = set(steps.values()) | {c.get("result") for c in cases}
    result = PASS if values == {PASS} else FAIL if FAIL in values else NOT_RUN
    if record["result"] != result:
        findings.append(f"result: the steps and cases give {result}, the record says {record['result']}")
    if result != PASS and not str(record.get("reason", "")).strip():
        findings.append("reason: required when a step or a case did not pass")
    return findings


def check(root: Path, candidate: str | None = None,
          today: dt.date | None = None) -> tuple[int, list[str]]:
    """The number of records and every finding; with a candidate, its own as well."""
    today = today or dt.date.today()
    paths = sorted((root / EVIDENCE).glob("*.json"))
    sync_paths = sorted((root / SYNC_EVIDENCE).glob("*.json"))
    findings = [f"{path.relative_to(root).as_posix()}: {finding}"
                for path in paths for finding in record_findings(path, root, today)]
    findings += [f"{path.relative_to(root).as_posix()}: {finding}"
                 for path in sync_paths for finding in sync_record_findings(path, root, today)]
    fixture_paths = sorted((root / FIXTURE_EVIDENCE).glob("*.json"))
    findings += [f"{path.relative_to(root).as_posix()}: {finding}"
                 for path in fixture_paths for finding in fixture_record_findings(path, root, today)]
    operation_paths = sorted((root / OPERATION_EVIDENCE).glob("*.json"))
    findings += [f"{path.relative_to(root).as_posix()}: {finding}"
                 for path in operation_paths
                 for finding in operation_record_findings(path, root, today)]
    if candidate is not None:
        own = root / EVIDENCE / f"{candidate}.json"
        if not own.exists():
            kind = "stale: records exist only for other commits" if paths else "missing"
            findings.append(f"candidate {candidate}: no host evidence ({kind})")
        else:
            try:
                result = json.loads(own.read_text(encoding="utf-8")).get("result")
            except (ValueError, AttributeError):
                result = None
            if result != PASS:
                findings.append(f"candidate {candidate}: its host evidence is not PASS")
    return len(paths) + len(sync_paths) + len(fixture_paths) + len(operation_paths), findings


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Validate the host evidence records.")
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument("--candidate", help="also require a PASS record for this full SHA")
    parser.add_argument("--inventory", action="store_true",
                        help="print the fingerprints that a record of --candidate must give")
    kind = parser.add_mutually_exclusive_group()
    kind.add_argument("--sync", action="store_true",
                      help="with --inventory, those of a synchronization record")
    kind.add_argument("--fixtures", action="store_true",
                      help="with --inventory, those of a fixture or an operation record")
    args = parser.parse_args(argv)
    if args.inventory:
        if not args.candidate:
            parser.error("--inventory needs --candidate")
        inventory = (expected_sync_fingerprints if args.sync else
                     expected_fixture_fingerprints if args.fixtures else expected_fingerprints)
        print(json.dumps(inventory(args.candidate, args.root), indent=2))
        return 0
    count, findings = check(args.root, args.candidate)
    for finding in findings:
        print(finding)
    print(f"host-evidence: {'FAIL' if findings else 'PASS'} "
          f"({count} records, {len(findings)} findings)")
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())
