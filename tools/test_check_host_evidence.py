"""Tests of check_host_evidence.py against a temporary Git repository."""

from __future__ import annotations

import copy
import datetime as dt
import hashlib
import io
import json
import re
import tempfile
import unittest
from pathlib import Path
from typing import Any
from unittest import mock

import check_host_evidence as he
from check_source_control import git

EXPECTED = ["SUITE HARNESS-SELF-TEST", "H-001 PASS", "H-002 PASS",
            "COUNTS declared=2 executed=2 passed=2 failed=0 skipped=0 missing=0 "
            "undeclared=0 cleanup_failed=0 problems=0", "RESULT PASS"]
FAILED = ["SUITE HARNESS-SELF-TEST", "H-001 PASS", "H-002 FAIL line 3 differs",
          "COUNTS declared=2 executed=2 passed=1 failed=1 skipped=0 missing=0 "
          "undeclared=0 cleanup_failed=0 problems=0", "RESULT FAIL"]
MODULE = b"Attribute VB_Name = \"Test_Example\"\nOption Explicit\n"
ATTRIBUTES = b"* text=auto eol=lf\n*.bas text eol=crlf\n"
TODAY = dt.date(2099, 1, 1)
TEMPLATE = b"PK\x03\x04 not a real workbook"
FIXTURE = {"fixture_id": "FX-9001", "inputs": {"positions": "positions.csv"},
           "expected": {"status": "ok", "available_stable_funding": "150.00000000",
                        "required_stable_funding": "75.50000000", "ratio": "1.986755",
                        "diagnostics": []}}
POSITIONS = b"record_id,amount\nr-1,100\nr-2,151\n"


class HostEvidenceTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        git("init", "-q", cwd=self.root)
        git("config", "user.name", "Fixture", cwd=self.root)
        git("config", "user.email", "fixture@example.invalid", cwd=self.root)
        self.write("tests/core/Test_Example.bas", MODULE)
        self.write(".gitattributes", ATTRIBUTES)
        readme = ("# Harness\n\nWhen the harness behaves as documented, the self-test prints:\n\n"
                  "```text\n" + "\n".join(EXPECTED) + "\n```\n")
        self.write("tests/README.md", readme.encode())
        git("add", "-A", cwd=self.root)
        git("commit", "-qm", "fixture", cwd=self.root)
        self.sha = git("rev-parse", "HEAD", cwd=self.root).decode().strip()
        git("update-ref", "refs/remotes/origin/main", self.sha, cwd=self.root)

    def write(self, name: str, data: bytes) -> None:
        path = self.root / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_bytes(data)

    def record(self) -> dict[str, Any]:
        return {
            "schema": he.SCHEMA,
            "candidate_sha": self.sha,
            "recorded_on": "2098-12-31",
            "worktree_clean": True,
            "host": {"os": "Windows 11 Pro 24H2, OS build 26100.2314",
                     "excel": "Microsoft 365 Apps for enterprise, Version 2410 "
                              "(Build 18129.20158 Click-to-Run)",
                     "bitness": "64-bit"},
            "fingerprints": {
                "tests/core/Test_Example.bas": hashlib.sha256(MODULE).hexdigest(),
                ".gitattributes": hashlib.sha256(ATTRIBUTES).hexdigest()},
            "steps": {"import": "PASS", "compile": "PASS", "run": "PASS", "cleanup": "PASS"},
            "result": "PASS",
            "output": list(EXPECTED),
        }

    def findings(self, record: dict[str, Any], name: str | None = None,
                 candidate: str | None = None) -> list[str]:
        self.write(f"tests/evidence/{name or self.sha + '.json'}",
                   json.dumps(record).encode())
        return he.check(self.root, candidate, TODAY)[1]

    def assertFinding(self, fragment: str, record: dict[str, Any], **kwargs: Any) -> None:
        findings = self.findings(record, **kwargs)
        self.assertTrue(any(fragment in f for f in findings),
                        f"no finding containing {fragment!r} in {findings}")

    def test_a_valid_pass_record(self) -> None:
        self.assertEqual(self.findings(self.record(), candidate=self.sha), [])

    def test_no_record_passes_but_a_candidate_needs_one(self) -> None:
        self.assertEqual(he.check(self.root, None, TODAY), (0, []))
        self.assertEqual(he.check(self.root, self.sha, TODAY)[1],
                         [f"candidate {self.sha}: no host evidence (missing)"])

    def test_a_record_for_another_commit_is_stale(self) -> None:
        self.findings(self.record())
        other = "f" * 40
        self.assertIn(f"candidate {other}: no host evidence (stale: records exist only for "
                      "other commits)", he.check(self.root, other, TODAY)[1])

    def test_a_failed_record_does_not_certify_the_candidate(self) -> None:
        record = self.record()
        record.update(steps={**record["steps"], "run": "FAIL"}, result="FAIL",
                      output=FAILED, reason="H-002 failed")
        self.assertEqual(self.findings(record), [])
        self.assertIn(f"candidate {self.sha}: its host evidence is not PASS",
                      self.findings(record, candidate=self.sha))

    def test_a_run_stopped_by_an_error_has_empty_output(self) -> None:
        record = self.record()
        record.update(steps={**record["steps"], "run": "FAIL"}, result="FAIL", output=[],
                      reason="Run-time error 9: Subscript out of range")
        self.assertEqual(self.findings(record), [])
        record = self.record()
        record["output"] = []
        self.assertFinding("output: a passing run prints the self-test summary", record)

    def test_not_run_needs_a_reason_and_no_output(self) -> None:
        record = self.record()
        del record["output"]
        record.update(steps=dict.fromkeys(he.STEPS, "NOT_RUN"), result="NOT_RUN",
                      reason="No supported host available")
        self.assertEqual(self.findings(record), [])
        del record["reason"]
        self.assertFinding("reason: required", record)
        record.update(reason="x", output=EXPECTED)
        self.assertFinding("output: given although the run did not happen", record)

    def test_the_result_must_follow_the_steps(self) -> None:
        record = self.record()
        record["steps"]["cleanup"] = "FAIL"
        self.assertFinding("result: the steps give FAIL", record)
        record = self.record()
        record["steps"].update(compile="FAIL")
        record.update(result="FAIL", reason="compile error")
        self.assertFinding("steps: run is PASS although compile is FAIL", record)

    def test_an_unknown_or_unreachable_candidate_is_rejected(self) -> None:
        record = self.record()
        record["candidate_sha"] = "a" * 40
        self.assertFinding("is not in this clone", record, name="a" * 40 + ".json")
        record["candidate_sha"] = self.sha[:12]
        self.assertFinding("must be a full 40-character", record)
        git("checkout", "-q", "--orphan", "other", cwd=self.root)
        git("commit", "-qm", "unrelated", cwd=self.root)
        self.assertFinding("is not an ancestor of HEAD", self.record())

    def test_task_evidence_fails_in_synthetic_merge_and_after_squash(self) -> None:
        base = self.sha
        git("checkout", "-qb", "task", cwd=self.root)
        self.write("task.txt", b"task change\n")
        git("add", "task.txt", cwd=self.root)
        git("commit", "-qm", "task", cwd=self.root)
        self.sha = git("rev-parse", "HEAD", cwd=self.root).decode().strip()
        task_record = self.record()
        git("checkout", "-qb", "synthetic", base, cwd=self.root)
        git("merge", "--no-ff", "-qm", "synthetic merge", "task", cwd=self.root)
        self.assertFinding("not in published main/release history", task_record)
        (self.root / he.EVIDENCE / f"{self.sha}.json").unlink()
        git("checkout", "-qb", "release/0.1.0", base, cwd=self.root)
        git("merge", "--squash", "task", cwd=self.root)
        git("commit", "-qm", "squash task", cwd=self.root)
        git("update-ref", "refs/remotes/origin/release/0.1.0", "HEAD", cwd=self.root)
        self.assertFinding("not an ancestor of HEAD", task_record)
        (self.root / he.EVIDENCE / f"{self.sha}.json").unlink()
        self.sha = base
        self.assertEqual(self.findings(self.record()), [])
        self.sha = git("rev-parse", "HEAD", cwd=self.root).decode().strip()
        self.assertEqual(self.findings(self.record()), [])

    def test_local_or_task_refs_do_not_replace_published_history(self) -> None:
        git("update-ref", "-d", "refs/remotes/origin/main", cwd=self.root)
        git("update-ref", "refs/heads/main", self.sha, cwd=self.root)
        git("update-ref", "refs/remotes/origin/task", self.sha, cwd=self.root)
        git("update-ref", "refs/remotes/origin/main-extra", self.sha, cwd=self.root)
        self.assertFinding("not in published main/release history", self.record())

    def test_the_file_name_binds_the_candidate(self) -> None:
        self.assertFinding("file name must be", self.record(), name="evidence.json")

    def test_a_dirty_worktree_is_rejected(self) -> None:
        record = self.record()
        record["worktree_clean"] = False
        self.assertFinding("worktree_clean", record)

    def test_fingerprints_must_match_the_committed_files(self) -> None:
        record = self.record()
        record["fingerprints"][".gitattributes"] = "0" * 64
        self.assertFinding("fingerprints: .gitattributes differs", record)
        record = self.record()
        # The digest is of the bytes stored in Git, not of the CRLF checkout.
        record["fingerprints"]["tests/core/Test_Example.bas"] = hashlib.sha256(
            MODULE.replace(b"\n", b"\r\n")).hexdigest()
        self.assertFinding("fingerprints: tests/core/Test_Example.bas differs", record)
        record = self.record()
        del record["fingerprints"][".gitattributes"]
        self.assertFinding("fingerprints: must cover exactly", record)

    def test_the_host_must_be_the_supported_one(self) -> None:
        for key, value, fragment in (("bitness", "32-bit", "bitness must be 64-bit"),
                                     ("os", "Windows 10 Pro", "os must be Windows 11"),
                                     ("os", "Windows 11", "the Windows version and OS build"),
                                     ("os", "Windows 11 Pro 24H2", "the Windows version and OS build"),
                                     ("os", "Windows 11 Pro, OS build 26100.2314",
                                      "the Windows version and OS build"),
                                     ("excel", "Microsoft 365", "with its version and build")):
            with self.subTest(key=key):
                record = self.record()
                record["host"][key] = value
                self.assertFinding(fragment, record)

    def test_a_pass_output_must_equal_the_documented_output(self) -> None:
        record = self.record()
        record["output"] = EXPECTED[:-1] + ["RESULT FAIL"]
        self.assertFinding("output: differs from the self-test output", record)
        del record["output"]
        self.assertFinding("output: the complete Immediate-window output is required", record)

    def test_counts_must_be_finite_and_consistent(self) -> None:
        cases = {
            "declared=nan": "finite non-negative integer",
            "declared=-1": "finite non-negative integer",
            "declared=3": "declared=3 but the lines give 2",
            "executed=1": "executed=1 but the lines give 2",
        }
        for replace, fragment in cases.items():
            with self.subTest(replace=replace):
                output = copy.copy(FAILED)
                name = replace.split("=")[0]
                output[3] = " ".join(replace if part.startswith(name + "=") else part
                                     for part in output[3].split())
                self.assertTrue(any(fragment in f for f in he.summary_findings(output)),
                                he.summary_findings(output))
        self.assertIn("output: RESULT PASS contradicts the counts",
                      he.summary_findings(FAILED[:-1] + ["RESULT PASS"]))
        self.assertEqual(he.summary_findings(EXPECTED), [])

    def test_private_machine_details_are_rejected(self) -> None:
        for text, fragment in ((r"Imported from C:\Users\someone\src", "user folder path"),
                               ("see /home/someone/k", "user folder path"),
                               (r"\\fileserver\share", "network share path"),
                               ("ask someone@example.com", "e-mail address"),
                               ("host 192.168.1.10", "IP address")):
            with self.subTest(fragment=fragment):
                record = self.record()
                record.update(steps={**record["steps"], "cleanup": "FAIL"}, result="FAIL",
                              reason=text)
                self.assertFinding(fragment, record)

    def test_unknown_fields_and_dates(self) -> None:
        record = self.record()
        record["machine_name"] = "WORKSTATION"
        self.assertFinding("unknown fields ['machine_name']", record)
        record = self.record()
        record["recorded_on"] = "2000-01-01"
        self.assertFinding("recorded_on: 2000-01-01 must fall between", record)

    def test_the_branch_verifier_runs_the_candidate_recorder_in_a_worktree(self) -> None:
        script = (Path(__file__).resolve().parent / "host" / "Verify-NSFR-Branch.ps1").read_text(
            encoding="ascii")
        for needed in ("'worktree', 'add', '--detach', $checkout, $sha",
                       "worktree remove --force $checkout",
                       "Join-Path $checkout 'tools\\host\\Record-HostEvidence.ps1'",
                       "tests\\evidence\\$sha.json",
                       "[Parameter(Mandatory)][string]$Branch",
                       "$exitCode -ne 0", "if ($result -ne 'PASS') { exit 1 }"):
            self.assertIn(needed, script)
        # Like the recorder, the verifier never changes Trust Center settings.
        for forbidden in ("AccessVBOM", "Set-ItemProperty", "New-ItemProperty", "Remove-ItemProperty",
                          "AutomationSecurity"):
            self.assertNotIn(forbidden, script)

    def test_the_sync_round_trip_script_uses_the_template_and_the_manifest(self) -> None:
        script = (Path(__file__).resolve().parent / "host" / "Test-NSFR-Sync.ps1").read_text(
            encoding="ascii")
        for needed in ("templates\\NSFR_Template.xlsx", "src\\host\\NSFR_Host_Sync.bas",
                       "NSFR_Host_Sync", ".SyncImport", ".SyncExport", "'status', '--porcelain'",
                       "'checkout', '--', '.'", "Write-Host \"Reason: $($record.reason)\"",
                       "if ($result -ne 'PASS' -or $validationCode -ne 0) { exit 1 }"):
            self.assertIn(needed, script)
        # It never changes Trust Center or macro settings.
        for forbidden in ("AccessVBOM", "Set-ItemProperty", "New-ItemProperty", "Remove-ItemProperty",
                          "AutomationSecurity"):
            self.assertNotIn(forbidden, script)

    def test_the_recording_script_writes_the_record_the_gate_reads(self) -> None:
        script = (Path(__file__).resolve().parent / "host" / "Record-HostEvidence.ps1").read_text(
            encoding="ascii")
        self.assertIn(f"$Schema = '{he.SCHEMA}'", script)
        for key in sorted(he.KEYS - {"output", "reason"}):
            self.assertRegex(script, rf"\n\s+{key}\s+=", key)
        self.assertIn("$record.output", script)
        self.assertIn("$record.reason", script)
        steps = "[ordered]@{ " + "; ".join(f"{s} = 'NOT_RUN'" for s in he.STEPS) + " }"
        self.assertIn(steps, script)
        self.assertIn("ConvertTo-Json -InputObject $record", script)
        self.assertIn("New-Object Text.UTF8Encoding $false", script)  # no BOM
        # The script never changes Trust Center settings.
        for forbidden in ("AccessVBOM", "Set-ItemProperty", "New-ItemProperty", "Remove-ItemProperty",
                          "AutomationSecurity"):
            self.assertNotIn(forbidden, script)

    def test_the_inventory_prints_the_expected_fingerprints(self) -> None:
        with mock.patch("sys.stdout", new_callable=io.StringIO) as stdout:
            code = he.main(["--root", str(self.root), "--candidate", self.sha, "--inventory"])
        self.assertEqual((code, json.loads(stdout.getvalue())),
                         (0, self.record()["fingerprints"]))

    def sync_record(self) -> dict[str, Any]:
        """Commit a template and a manifest, then a passing synchronization record."""
        manifest = b"# manifest\nTest_Example tests/core/Test_Example.bas\n"
        self.write("templates/NSFR_Template.xlsx", TEMPLATE)
        self.write("src/manifest.txt", manifest)
        git("add", "-A", cwd=self.root)
        git("commit", "-qm", "sync fixture", cwd=self.root)
        self.sha = git("rev-parse", "HEAD", cwd=self.root).decode().strip()
        git("update-ref", "refs/remotes/origin/main", self.sha, cwd=self.root)
        record = self.record()
        for key in ("steps", "output"):
            del record[key]
        record.update(schema=he.SYNC_SCHEMA, checks=dict.fromkeys(he.SYNC_CHECKS, "PASS"),
                      log=["SyncImport 1", "RESULT PASS", "Self-test", *EXPECTED],
                      fingerprints={
                          "templates/NSFR_Template.xlsx": hashlib.sha256(TEMPLATE).hexdigest(),
                          "src/manifest.txt": hashlib.sha256(manifest).hexdigest(),
                          "tests/core/Test_Example.bas": hashlib.sha256(MODULE).hexdigest(),
                          ".gitattributes": hashlib.sha256(ATTRIBUTES).hexdigest()})
        return record

    def sync_findings(self, record: dict[str, Any]) -> list[str]:
        self.write(f"tests/evidence/sync/{record['candidate_sha']}.json", json.dumps(record).encode())
        return he.check(self.root, None, TODAY)[1]

    def assertSyncFinding(self, fragment: str, record: dict[str, Any]) -> None:
        findings = self.sync_findings(record)
        self.assertTrue(any(fragment in f for f in findings),
                        f"no finding containing {fragment!r} in {findings}")

    def test_a_valid_sync_record(self) -> None:
        record = self.sync_record()
        self.assertEqual(self.sync_findings(record), [])
        self.assertEqual(he.check(self.root, None, TODAY)[0], 1)

    def test_a_sync_record_binds_the_template_manifest_and_listed_files(self) -> None:
        base = self.sync_record()
        record = copy.deepcopy(base)
        record["fingerprints"]["templates/NSFR_Template.xlsx"] = "0" * 64
        self.assertSyncFinding("fingerprints: templates/NSFR_Template.xlsx differs", record)
        record = copy.deepcopy(base)
        del record["fingerprints"]["src/manifest.txt"]
        self.assertSyncFinding("fingerprints: must cover exactly", record)

    def test_sync_checks_and_result_must_agree(self) -> None:
        base = self.sync_record()
        record = copy.deepcopy(base)
        record["checks"]["layout"] = "FAIL"
        self.assertSyncFinding("result: the checks give FAIL", record)
        record["result"] = "FAIL"
        self.assertSyncFinding("reason: required", record)
        record = copy.deepcopy(base)
        record["checks"].update(compile="FAIL", self_test="PASS")
        record.update(result="FAIL", reason="compile error")
        self.assertSyncFinding("the self-test runs exactly when the project compiles", record)
        record = copy.deepcopy(base)
        record["checks"] = {"import": "PASS"}
        self.assertSyncFinding("checks: must give", record)

    def test_a_passing_sync_log_holds_the_documented_self_test(self) -> None:
        base = self.sync_record()
        record = copy.deepcopy(base)
        record["log"] = ["SyncImport 1", "RESULT PASS"]
        self.assertSyncFinding("log: a passing self-test must print", record)
        record = copy.deepcopy(base)
        record["checks"].update(compile="FAIL", self_test="NOT_RUN")
        record.update(result="FAIL", reason="compile error", log=["Compile failed"])
        self.assertEqual(self.sync_findings(record), [])

    def test_a_sync_record_is_bound_to_published_history_and_host(self) -> None:
        base = self.sync_record()
        record = copy.deepcopy(base)
        record["host"]["bitness"] = "32-bit"
        record["log"].append("BACKUP C:\\Users\\someone\\After.backup.xlsm")
        findings = self.sync_findings(record)
        self.assertTrue(any("bitness must be 64-bit" in f for f in findings), findings)
        self.assertTrue(any("a user folder path" in f for f in findings), findings)
        record = copy.deepcopy(base)
        record["schema"] = he.SCHEMA
        self.assertSyncFinding("schema: must be k-nsfr-sync-evidence/1", record)

    def test_the_sync_inventory_prints_the_expected_fingerprints(self) -> None:
        record = self.sync_record()
        with mock.patch("sys.stdout", new_callable=io.StringIO) as stdout:
            code = he.main(["--root", str(self.root), "--candidate", self.sha, "--inventory",
                            "--sync"])
        self.assertEqual((code, json.loads(stdout.getvalue())), (0, record["fingerprints"]))

    def test_the_sync_script_writes_the_record_the_gate_reads(self) -> None:
        script = (Path(__file__).resolve().parent / "host" / "Test-NSFR-Sync.ps1").read_text(
            encoding="ascii")
        self.assertIn(f"$Schema = '{he.SYNC_SCHEMA}'", script)
        for key in sorted(he.SYNC_KEYS - {"reason"}):
            self.assertRegex(script, rf"\n\s+{key}\s+=", key)
        self.assertIn("$record.reason", script)
        for name in he.SYNC_CHECKS:
            self.assertRegex(script, rf"\b{name} = 'NOT_RUN'")
        self.assertIn("tests\\evidence\\sync\\$sha.json", script)
        self.assertIn("ConvertTo-Json -InputObject $record", script)
        self.assertIn("New-Object Text.UTF8Encoding $false", script)

    def fixture_record(self) -> dict[str, Any]:
        """Commit the synchronized files, the fixture writer and one fixture, then a passing record."""
        record = self.sync_record()
        files = {"tools/build_template.py": b"# template writer\n",
                 "tools/build_fixture_workbook.py": b"# fixture writer\n",
                 "tests/fixtures/example/fixture.json": json.dumps(FIXTURE).encode(),
                 "tests/fixtures/example/positions.csv": POSITIONS}
        for name, data in files.items():
            self.write(name, data)
        git("add", "-A", cwd=self.root)
        git("commit", "-qm", "fixture files", cwd=self.root)
        self.sha = git("rev-parse", "HEAD", cwd=self.root).decode().strip()
        git("update-ref", "refs/remotes/origin/main", self.sha, cwd=self.root)
        del record["checks"], record["log"]
        record["fingerprints"].update({name: hashlib.sha256(data).hexdigest()
                                       for name, data in files.items()})
        record.update(schema=he.FIXTURE_SCHEMA, candidate_sha=self.sha, fixtures=[{
            "fixture_id": "FX-9001", "folder": "tests/fixtures/example",
            "steps": dict.fromkeys(he.FIXTURE_STEPS, "PASS"),
            "observed": {"outcome": "OK: VALID | REFERENCE | errors 0, warnings 0 | no bank figures",
                         "available_stable_funding": "150.00000000",
                         "required_stable_funding": "75.50000000", "ratio": "1.986755",
                         "accepted": 2, "rejected": 0, "unbooked": 0},
            "result": "PASS"}])
        return record

    def fixture_findings(self, record: dict[str, Any]) -> list[str]:
        self.write(f"tests/evidence/fixtures/{record['candidate_sha']}.json", json.dumps(record).encode())
        return he.check(self.root, None, TODAY)[1]

    def assertFixtureFinding(self, fragment: str, record: dict[str, Any]) -> None:
        findings = self.fixture_findings(record)
        self.assertTrue(any(fragment in f for f in findings),
                        f"no finding containing {fragment!r} in {findings}")

    def test_a_valid_fixture_record(self) -> None:
        record = self.fixture_record()
        self.assertEqual(self.fixture_findings(record), [])
        self.assertEqual(he.check(self.root, None, TODAY)[0], 1)

    def test_a_fixture_record_binds_the_writer_and_the_fixture_files(self) -> None:
        base = self.fixture_record()
        record = copy.deepcopy(base)
        record["fingerprints"]["tests/fixtures/example/positions.csv"] = "0" * 64
        self.assertFixtureFinding("fingerprints: tests/fixtures/example/positions.csv differs", record)
        record = copy.deepcopy(base)
        del record["fingerprints"]["tools/build_fixture_workbook.py"]
        self.assertFixtureFinding("fingerprints: must cover exactly", record)

    def test_a_fixture_record_lists_every_registered_fixture_once(self) -> None:
        base = self.fixture_record()
        record = copy.deepcopy(base)
        record["fixtures"] = []
        record.update(result="NOT_RUN", reason="none")
        self.assertFixtureFinding("fixtures: must list each fixture registered", record)
        record = copy.deepcopy(base)
        record["fixtures"][0]["fixture_id"] = "FX-0001"
        self.assertFixtureFinding("fixture_id must be FX-9001", record)
        record = copy.deepcopy(base)
        record["fixtures"][0]["comment"] = "extra"
        self.assertFixtureFinding("fields must be among", record)

    def test_fixture_steps_results_and_reasons_must_agree(self) -> None:
        base = self.fixture_record()
        record = copy.deepcopy(base)
        entry = record["fixtures"][0]
        entry["steps"].update(compile="FAIL", run="PASS")
        self.assertFixtureFinding("run is PASS although compile is FAIL", record)
        record = copy.deepcopy(base)
        entry = record["fixtures"][0]
        entry["steps"].update(build="FAIL", **{s: "NOT_RUN" for s in he.FIXTURE_STEPS[1:]})
        del entry["observed"]
        entry["result"] = "FAIL"
        record["result"] = "FAIL"
        findings = self.fixture_findings(record)
        self.assertTrue(any("reason required when a step failed" in f for f in findings), findings)
        self.assertTrue(any("reason: required when a fixture failed" in f for f in findings), findings)
        entry.update(reason="build: refused")
        record.update(reason="A fixture did not pass: FX-9001.")
        self.assertEqual(self.fixture_findings(record), [])
        entry["steps"]["cleanup"] = "PASS"
        self.assertFixtureFinding("cleanup runs exactly when the workbook was built", record)
        record = copy.deepcopy(base)
        record["result"] = "FAIL"
        self.assertFixtureFinding("result: the fixtures give PASS", record)

    def test_a_passing_comparison_must_hold_against_the_fixture(self) -> None:
        base = self.fixture_record()
        for key, value, fragment in (
                ("required_stable_funding", "75.50000001", "required_stable_funding '75.50000001'"),
                ("ratio", "1.986756", "ratio '1.986756'"),
                ("accepted", 1, "accepted, rejected, not booked [1, 0, 0]"),
                ("outcome", "OK: VALID | WHAT-IF | errors 0, warnings 0 | no bank figures",
                 "the run reported")):
            record = copy.deepcopy(base)
            record["fixtures"][0]["observed"][key] = value
            self.assertFixtureFinding(f"compare is PASS but {fragment}", record)
        record = copy.deepcopy(base)
        entry = record["fixtures"][0]
        entry["steps"]["compare"] = "FAIL"
        entry.update(result="FAIL", reason="compare: claimed")
        record.update(result="FAIL", reason="A fixture did not pass: FX-9001.")
        self.assertFixtureFinding("compare is FAIL but the observed values equal", record)

    def test_observed_values_follow_the_run(self) -> None:
        base = self.fixture_record()
        record = copy.deepcopy(base)
        entry = record["fixtures"][0]
        entry["steps"].update(run="FAIL", compare="NOT_RUN")
        entry.update(result="FAIL", reason="run: FAIL: macro not found (1004)")
        record.update(result="FAIL", reason="A fixture did not pass: FX-9001.")
        self.assertFixtureFinding("observed given although the run did not pass", record)
        del entry["observed"]
        self.assertEqual(self.fixture_findings(record), [])
        record = copy.deepcopy(base)
        del record["fixtures"][0]["observed"]["unbooked"]
        self.assertFixtureFinding("observed must give exactly", record)
        record = copy.deepcopy(base)
        record["fixtures"][0]["observed"]["ratio"] = 1.986755
        self.assertFixtureFinding("observed values must be text", record)

    def test_the_fixture_inventory_prints_the_expected_fingerprints(self) -> None:
        record = self.fixture_record()
        with mock.patch("sys.stdout", new_callable=io.StringIO) as stdout:
            code = he.main(["--root", str(self.root), "--candidate", self.sha, "--inventory",
                            "--fixtures"])
        self.assertEqual((code, json.loads(stdout.getvalue())), (0, record["fingerprints"]))

    def test_the_fixture_script_writes_the_record_the_gate_reads(self) -> None:
        script = (Path(__file__).resolve().parent / "host" / "Test-NSFR-Fixtures.ps1").read_text(
            encoding="ascii")
        self.assertIn(f"$Schema = '{he.FIXTURE_SCHEMA}'", script)
        for key in sorted(he.FIXTURE_KEYS - {"reason"}):
            self.assertRegex(script, rf"\n\s+{key}\s+=", key)
        self.assertIn("$record.reason", script)
        self.assertIn("[ordered]@{ build = 'NOT_RUN'; import = 'NOT_RUN'; compile = 'NOT_RUN';", script)
        self.assertIn("run = 'NOT_RUN'; compare = 'NOT_RUN'; cleanup = 'NOT_RUN' }", script)
        for key in sorted(he.OBSERVED_KEYS):
            self.assertRegex(script, rf"\n\s+{key}\s+=", key)
        self.assertIn(he.CLEAN_RUN.pattern, script)
        for needed in ("tests\\evidence\\fixtures\\$sha.json", "tools/build_fixture_workbook.py",
                       "src\\manifest.txt", "NSFR_Host_Main.RunNSFR_Silent", "'resValues'",
                       "ConvertTo-Json -InputObject $record", "New-Object Text.UTF8Encoding $false",
                       "$workbook.Close($false)",
                       "if ($result -ne 'PASS' -or $validation.Code -ne 0) { exit 1 }"):
            self.assertIn(needed, script)
        # It never changes Trust Center or macro settings.
        for forbidden in ("AccessVBOM", "Set-ItemProperty", "New-ItemProperty", "Remove-ItemProperty",
                          "AutomationSecurity"):
            self.assertNotIn(forbidden, script)

    def operation_record(self) -> dict[str, Any]:
        """A passing operation record over the files of a fixture record."""
        record = self.fixture_record()
        del record["fixtures"]
        before = dict(he.BEFORE)
        not_restored = dict(he.NOT_RESTORED)
        clean = "OK: VALID | REFERENCE | errors 0, warnings 0 | no bank figures"
        missing = ("FAIL: Workbook name 'profile_id' is missing: rebuild the template. "
                   "(-2147219403)")
        returned = {"success": (clean, before),
                    "failed_restore": (clean + he.RESTORE_NOTE, not_restored),
                    "primary_error": (missing, before),
                    "primary_error_failed_restore": (missing + he.RESTORE_NOTE, not_restored)}
        record.update(schema=he.OPERATION_SCHEMA, fixture="tests/fixtures/example",
                      steps=dict.fromkeys(he.OPERATION_STEPS, "PASS"),
                      cases=[{"case": name, "before": dict(before), "returned": text,
                              "after": dict(after), "result": "PASS"}
                             for name, (text, after) in returned.items()])
        return record

    def operation_findings(self, record: dict[str, Any]) -> list[str]:
        self.write(f"tests/evidence/operation/{record['candidate_sha']}.json",
                   json.dumps(record).encode())
        return he.check(self.root, None, TODAY)[1]

    def assertOperationFinding(self, fragment: str, record: dict[str, Any]) -> None:
        findings = self.operation_findings(record)
        self.assertTrue(any(fragment in f for f in findings),
                        f"no finding containing {fragment!r} in {findings}")

    def test_a_valid_operation_record(self) -> None:
        record = self.operation_record()
        self.assertEqual(self.operation_findings(record), [])
        self.assertEqual(he.check(self.root, None, TODAY)[0], 1)

    def test_an_operation_record_binds_the_files_of_a_fixture_record(self) -> None:
        base = self.operation_record()
        record = copy.deepcopy(base)
        record["fingerprints"]["tests/fixtures/example/positions.csv"] = "0" * 64
        self.assertOperationFinding("fingerprints: tests/fixtures/example/positions.csv differs",
                                    record)
        record = copy.deepcopy(base)
        record["fixture"] = "tests/fixtures/other"
        self.assertOperationFinding("fixture: must be a fixture folder registered", record)
        record = copy.deepcopy(base)
        record["candidate_sha"] = "0" * 40
        self.assertOperationFinding("is not in this clone", record)

    def test_operation_cases_are_the_four_in_order(self) -> None:
        base = self.operation_record()
        record = copy.deepcopy(base)
        record["cases"].reverse()
        self.assertOperationFinding("cases: must list success, failed_restore", record)
        record = copy.deepcopy(base)
        del record["cases"][1]
        self.assertOperationFinding("cases: must list", record)
        record = copy.deepcopy(base)
        record["cases"][0]["comment"] = "extra"
        self.assertOperationFinding("fields must be among", record)

    def test_a_passing_case_must_hold_against_the_rule(self) -> None:
        base = self.operation_record()
        for index, key, value, fragment in (
                (0, "returned", "OK: VALID | REFERENCE | errors 0, warnings 0 | no bank figures"
                                + he.RESTORE_NOTE, "the run returned"),
                (1, "returned", "OK: VALID | REFERENCE | errors 0, warnings 0 | no bank figures",
                 "the run returned"),
                (2, "returned", "FAIL: something else (5)", "the run returned"),
                (3, "returned", "FAIL: Workbook name 'profile_id' is missing: rebuild the template. "
                                "(-2147219403)", "the run returned"),
                (0, "after", {**he.BEFORE, "calculation": "manual"}, "the settings after the run"),
                (1, "after", dict(he.BEFORE), "the settings after the run"),
                (2, "before", {**he.BEFORE, "calculation": "automatic"},
                 "the settings before the run")):
            record = copy.deepcopy(base)
            record["cases"][index][key] = value
            self.assertOperationFinding(f"{list(he.OPERATION_CASES)[index]}: PASS but {fragment}",
                                        record)
        record = copy.deepcopy(base)
        record["cases"][0]["after"] = {"calculation": -4105, "enable_events": True,
                                       "screen_updating": True}
        self.assertOperationFinding("must give calculation as text", record)

    def test_operation_steps_cases_results_and_reasons_must_agree(self) -> None:
        base = self.operation_record()
        record = copy.deepcopy(base)
        record["cases"][1].update(result="FAIL")
        record.update(result="FAIL", reason="claimed")
        self.assertOperationFinding("FAIL but the returned text and the settings are the expected",
                                    record)
        record = copy.deepcopy(base)
        record["cases"][1].update(returned="OK: VALID | REFERENCE | errors 0, warnings 0 |",
                                  result="FAIL")
        record.update(result="FAIL", reason="Cases that did not pass: failed_restore.")
        self.assertOperationFinding("reason required when the case failed", record)
        record["cases"][1]["reason"] = "the run returned the wrong text"
        self.assertEqual(self.operation_findings(record), [])
        record["result"] = "PASS"
        self.assertOperationFinding("result: the steps and cases give FAIL", record)
        record = copy.deepcopy(base)
        record["steps"].update(compile="FAIL")
        record.update(result="FAIL", reason="compile: the project does not compile.")
        self.assertOperationFinding("is PASS although the project did not compile", record)
        record["cases"] = [{"case": name, "result": "NOT_RUN", "reason": "not compiled"}
                           for name in he.OPERATION_CASES]
        self.assertEqual(self.operation_findings(record), [])
        record["cases"][0]["returned"] = "OK"
        self.assertOperationFinding("a case not run gives no before, returned or after", record)
        record = copy.deepcopy(base)
        record["steps"].update(build="FAIL", compile="PASS")
        self.assertOperationFinding("import is PASS although build is FAIL", record)

    def test_the_operation_script_writes_the_record_the_gate_reads(self) -> None:
        script = (Path(__file__).resolve().parent / "host" / "Test-NSFR-Operation.ps1").read_text(
            encoding="ascii")
        self.assertIn(f"$Schema = '{he.OPERATION_SCHEMA}'", script)
        for key in sorted(he.OPERATION_KEYS - {"reason"}):
            self.assertRegex(script, rf"\n\s+{key}\s+=", key)
        self.assertIn("$record.reason", script)
        self.assertIn("[ordered]@{ build = 'NOT_RUN'; import = 'NOT_RUN'; compile = 'NOT_RUN'; "
                      "cleanup = 'NOT_RUN' }", script)
        for name in he.OPERATION_CASES:
            self.assertRegex(script, rf"\n\s+{name}\s+= @{{", name)
        self.assertIn("$Before = [ordered]@{ calculation = 'semiautomatic'; enable_events = $true; "
                      "screen_updating = $true }", script)
        self.assertIn("$NotRestored = [ordered]@{ calculation = 'semiautomatic'; "
                      "enable_events = $false; screen_updating = $true }", script)
        self.assertIn("$RestoreNote = \" | settings not restored: $FaultSetting\"", script)
        self.assertIn("$FaultSetting = 'EnableEvents'", script)
        self.assertIn(he.MISSING_PROFILE, script)
        self.assertIn(he.CLEAN_RUN.pattern, script)
        for needed in ("tests\\evidence\\operation\\$sha.json", "tools/build_fixture_workbook.py",
                       "$Fixture = 'tests/fixtures/prototype-demo'", "src\\manifest.txt",
                       "NSFR_Host_Main.RunNSFR_Silent", "NSFR_Host_Main.SetRestoreFault",
                       "$MissingName = 'profile_id'", "$excel.Calculation = 2",
                       "$excel.Calculation = -4105", "ConvertTo-Json -InputObject $record",
                       "New-Object Text.UTF8Encoding $false", "$workbook.Close($false)",
                       "if ($result -ne 'PASS' -or $validation.Code -ne 0) { exit 1 }"):
            self.assertIn(needed, script)
        # It never changes Trust Center or macro settings.
        for forbidden in ("AccessVBOM", "Set-ItemProperty", "New-ItemProperty", "Remove-ItemProperty",
                          "AutomationSecurity"):
            self.assertNotIn(forbidden, script)

    def test_the_host_module_offers_the_restore_fault_the_script_sets(self) -> None:
        source = (Path(__file__).resolve().parents[1] / "src" / "host" / "NSFR_Host_Main.bas").read_text(
            encoding="ascii")
        self.assertIn("Public Function SetRestoreFault(", source)
        self.assertIn('Case "EnableEvents"', source)
        self.assertIn('"OK: the next restore of " & SettingName & " fails"', source)
        self.assertIn('Failed = Failed & ", EnableEvents"', source)
        self.assertIn('" | settings not restored: "', source)
        self.assertIn("is missing: rebuild the template.", source)
    def test_no_host_script_assigns_a_variable_under_two_spellings(self) -> None:
        # PowerShell ignores the case of a variable name: $entry overwrites $Entry.
        for script in sorted((Path(__file__).resolve().parent / "host").glob("*.ps1")):
            text = script.read_text(encoding="ascii")
            assigned = (re.findall(r"\$(?:script:)?(\w+)\s*\+?=(?!=)", text)
                        + re.findall(r"foreach \(\$(\w+) in", text))
            spellings: dict[str, set[str]] = {}
            for name in assigned:
                spellings.setdefault(name.lower(), set()).add(name)
            self.assertEqual({k: v for k, v in spellings.items() if len(v) > 1}, {}, script.name)

    def test_the_repository_records_pass(self) -> None:
        root = Path(__file__).resolve().parents[1]
        self.assertEqual(he.check(root)[1], [])


if __name__ == "__main__":
    unittest.main()
