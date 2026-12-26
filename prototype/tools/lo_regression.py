"""Headless regression of the K-NSFR prototype in LibreOffice (VBA compatibility mode).

Not a substitute for Excel: LibreOffice runs the exported VBA with
`Option VBASupport 1`, which is close to, but not, the VBE. It is the check
that runs without Excel: it loads templates/NSFR_Template.xlsx, inserts the
modules of the repository's src/ into the document's Basic library and runs these cases:

1. demo      NSFR_Host_Main.RunNSFR_Silent on the demo, after a stale
             value is left on Checks below any earlier limit; Results, C80,
             C81, PositionCalc and Reconciliation against
             tests/derivations/prototype/demo.expected.json, every
             TestCatalogue row PASS, all positions accepted and the stale
             value cleared;
2. invalid   the demo with one position given an unknown category: the run
             must be INVALID, its totals withheld, and the bank checks run;
3. csv       ImportBankCsvFrom on a CSV written from the demo bank cells in
             the export format, plus three lines with malformed amounts
             that must be skipped and named, then a run: the same
             headline as case 1;
4. defect    the demo bank figures with a memo-row factor removed and a
             non-numeric C 84.00 NSFR: a FACTOR MISSING line, an ERROR and
             a WARNING;
5. stopped   the demo with an unsupported profile: the run must stop, and
             Checks must name the profile;
6. range     the demo with an amount of 1E+23, beyond the sums the Decimal
             range allows: the run must stop with NSFR-E023 on Checks;
7. unbooked  the demo with the applied factor of the derivative row
             C 80.00 1.7.1 removed: the run must be INVALID, every position
             accepted and one derivative row counted as not booked;
8. fixture   every registered fixture of tests/fixtures/, written into the
             template by tools/build_fixture_workbook.py: the run must be
             VALID with no error or warning, every position accepted, and
             the totals and ratio equal to the fixture's expected result.
Three separate unit cases: scan checks that the import keeps a worksheet error
value as "ERROR"; import checks that both imports report a failure as
"FAIL: <description> (<number>)", that ImportBankWorkbookFrom closes a bank
workbook it opened, and that it reads a bank workbook the user has open and
leaves it open; restore checks that SetRestoreFault refuses an unknown
setting, that a run after a fault on EnableEvents succeeds and names the
setting not restored, that the next run restores everything, and that a run
stopped by a missing workbook name returns its error alone, then with the
setting not restored after another fault.

Harness-only shims, applied to an in-memory copy of the source, never to the
files: a class module loses its `VERSION`/`BEGIN`/`END` export block, gains
`Option ClassModule` and is registered as a class; LibreOffice Basic has no
Decimal, so `CDec` becomes `CDbl` and the exact comparisons of
`ToleranceResult` and `FactorResult` allow a Double's rounding (1E-12
relative): this regression checks the logic, Excel checks the exact
arithmetic; `Attribute VB_*` lines are dropped, `vbObjectError + n` constants are
replaced by their value, `Option Private Module` is removed and
`Debug.Print` is dropped.

Usage: python tools/lo_regression.py [--keep DIR] [--bank-workbook PATH]
--bank-workbook additionally empties Positions, imports a bank's reporting
workbook through ImportBankWorkbookFrom and runs the bank-only checks on it
(case 4, printed, not compared); its data never leave the temporary copy.
Needs LibreOffice (soffice), its Python UNO bridge and openpyxl.
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from typing import Any

import openpyxl  # type: ignore[import-untyped,import-not-found,unused-ignore]
import uno  # type: ignore[import-not-found,unused-ignore]
from com.sun.star.beans import PropertyValue  # type: ignore[import-not-found,unused-ignore]
from com.sun.star.script import ModuleInfo  # type: ignore[import-not-found,unused-ignore]

ROOT = Path(__file__).resolve().parents[1]
# The admitted modules are in the repository's src/ (#137), in the order LibreOffice needs.
REPO = ROOT.parent
MODULES = ["src/core/NSFR_Core_Config.bas", "src/core/NSFR_Core_Util.bas", "src/core/NSFR_Core_Engine.bas",
           "src/core/NSFR_Core_Reconcile.bas", "src/core/NSFR_Core_Import.bas", "src/api/CRunRequest.cls",
           "src/api/CRunResult.cls", "src/api/NSFR_API_Functions.bas", "src/host/NSFR_Host_Main.bas"]
DER = ROOT / "tests/derivations/prototype"
EXPECTED = json.loads((DER / "demo.expected.json").read_text())
BANK = json.loads((DER / "demo-bank-cells.json").read_text())
POSITIONS = len(json.loads((DER / "demo-positions.json").read_text())["positions"])
FIXTURES = sorted(p.parent for p in (REPO / "tests/fixtures").glob("*/fixture.json"))
sys.path.insert(0, str(REPO / "tools"))
import build_fixture_workbook  # type: ignore[import-not-found,unused-ignore]  # noqa: E402


def prop(name: str, value: Any) -> Any:
    p = PropertyValue()
    p.Name, p.Value = name, value
    return p


def shim(source: str) -> str:
    lines = source.replace("\r\n", "\n").split("\n")
    header = ""
    if lines and lines[0] == "VERSION 1.0 CLASS":
        lines = lines[lines.index("END") + 1:]
        header = "Option ClassModule\n"
    source = header + "\n".join(line for line in lines if not line.startswith("Attribute VB_"))
    source = re.sub(r"vbObjectError \+ (\d+)", lambda m: str(-2147221504 + int(m.group(1))), source)
    source = source.replace("Option Private Module", "")
    source = re.sub(r"^\s*Debug\.Print .*$", "", source, flags=re.M)
    # LibreOffice Basic has no Decimal: CDec becomes CDbl, and an exact comparison allows the
    # rounding of a Double (1E-12 relative), which Decimal in Excel does not need.
    source = source.replace("CDec(", "CDbl(")
    for tolerance, base in (("AbsTolerance", " * (Abs(BaseValue) + 1)"), ("FactorTolerance", "")):
        source = source.replace(f"If Abs(Difference) <= {tolerance} Then",
                                f"If Abs(Difference) <= {tolerance} + 0.000000000001{base} Then")
    return "Option VBASupport 1\n" + source


class Office:
    def __init__(self) -> None:
        self.port = 2003
        self.profile = Path(tempfile.mkdtemp(prefix="knsfr_lo_"))
        self.proc = subprocess.Popen(["soffice", "--headless", "--invisible", "--norestore", "--nologo",
                                      f"--accept=socket,host=localhost,port={self.port};urp;",
                                      f"-env:UserInstallation={self.profile.as_uri()}"],
                                     stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        for _ in range(120):
            try:
                self.ctx = resolver.resolve(f"uno:socket,host=localhost,port={self.port};urp;"
                                            "StarOffice.ComponentContext")
                break
            except Exception:
                time.sleep(0.5)
        else:
            raise RuntimeError("LibreOffice did not start")
        self.desktop = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", self.ctx)

    def open(self, path: Path, extra_module: str = "") -> Any:
        doc = self.desktop.loadComponentFromURL(uno.systemPathToFileUrl(str(path)), "_blank", 0,
                                                (prop("Hidden", True), prop("MacroExecutionMode", 4)))
        lib = doc.BasicLibraries.getByName("Standard") if doc.BasicLibraries.hasByName("Standard") \
            else doc.BasicLibraries.createLibrary("Standard")
        for module in MODULES:
            source = (REPO / module).read_text(encoding="ascii")
            name = re.search(r'Attribute VB_Name = "([^"]+)"', source)
            assert name is not None, module
            if module.endswith(".cls"):
                info = ModuleInfo()
                info.ModuleType = uno.getConstantByName("com.sun.star.script.ModuleType.CLASS")
                lib.insertModuleInfo(name.group(1), info)
            lib.insertByName(name.group(1), shim(source))
        lib.insertByName("TEST_LO", "Option VBASupport 1\n" + extra_module)
        return doc

    def call(self, doc: Any, proc: str, *args: Any) -> str:
        script = doc.getScriptProvider().getScript(
            f"vnd.sun.star.script:Standard.TEST_LO.{proc}?language=Basic&location=document")
        return str(script.invoke(tuple(args), (), ())[0])

    def save(self, doc: Any, out: Path) -> None:
        doc.calculateAll()
        doc.storeToURL(uno.systemPathToFileUrl(str(out)), (prop("FilterName", "Calc Office Open XML"),))
        doc.close(True)

    def close(self) -> None:
        try:
            self.desktop.terminate()
        except Exception:
            pass
        self.proc.wait(timeout=60)


DRIVER = """Option Explicit
Public Function RunEngine() As String
    RunEngine = NSFR_Host_Main.RunNSFR_Silent()
End Function
Public Function BreakPosition() As String
    ThisComponent.Sheets.getByName("Positions").getCellRangeByName("K8").setString("NOT_A_CATEGORY")
    BreakPosition = "ok"
End Function
Public Function BreakRange() As String
    ThisComponent.Sheets.getByName("Positions").getCellRangeByName("G8").setValue(1E+23)
    BreakRange = "ok"
End Function
Public Function BreakProfile() As String
    ThisComponent.NamedRanges.getByName("profile_id").getReferredCells().setString("other-profile")
    BreakProfile = "ok"
End Function
Public Function ImportCsv(ByVal Path As String) As String
    ImportCsv = NSFR_Host_Main.ImportBankCsvFrom(Path)
End Function
Public Function ScanErrorValue() As String
    Dim V(1 To 4, 1 To 6) As Variant
    Dim Cells() As Variant
    Dim N As Long
    Dim P As String
    Dim T As String
    Dim Item As Variant
    V(1, 2) = "C 81.00 - NSFR - AVAILABLE STABLE FUNDING"
    V(2, 5) = "0010"
    V(2, 6) = "0100"
    V(3, 2) = "0150"
    V(3, 5) = 16102549
    V(3, 6) = CVErr(2042)
    T = NSFR_Core_Import.TemplateOfSheet(V)
    NSFR_Core_Import.ScanTemplateSheet V, T, "test", Cells, N, P
    Item = Cells(2)
    ScanErrorValue = T & "|" & N & "|" & Item(4) & "|" & P
End Function
Public Function InjectBankDefect() As String
    Dim Sh As Object
    Dim r As Long
    Dim Hits As Long
    Sh = ThisComponent.Sheets.getByName("BankCells")
    For r = 10 To 600
        If Sh.getCellByPosition(2, r).getString() = "C 81.00" And Sh.getCellByPosition(3, r).getString() = "0150" _
           And Sh.getCellByPosition(4, r).getString() = "0010" Then
            Sh.getCellByPosition(5, r).setValue(16102549)
            Hits = Hits + 1
        End If
        If Sh.getCellByPosition(2, r).getString() = "C 81.00" And Sh.getCellByPosition(3, r).getString() = "0150" _
           And Sh.getCellByPosition(4, r).getString() = "0070" Then
            Sh.getCellByPosition(5, r).setFormula("")
            Hits = Hits + 1
        End If
        If Sh.getCellByPosition(2, r).getString() = "C 84.00" And Sh.getCellByPosition(3, r).getString() = "0220" _
           And Sh.getCellByPosition(4, r).getString() = "0040" Then
            Sh.getCellByPosition(5, r).setString("#N/A")
            Hits = Hits + 1
        End If
    Next r
    InjectBankDefect = CStr(Hits)
End Function
Public Function BreakDerivativeRow() As String
    Dim Sh As Object
    Dim r As Long
    Dim Hits As Long
    Sh = ThisComponent.Sheets.getByName("Params")
    For r = 12 To 400
        If Sh.getCellByPosition(2, r).getString() = "C 80.00" And Sh.getCellByPosition(4, r).getString() = "1.7.1" Then
            Sh.getCellByPosition(13, r).setFormula("")
            Hits = Hits + 1
        End If
    Next r
    BreakDerivativeRow = CStr(Hits)
End Function
Public Function MarkStale() As String
    ThisComponent.Sheets.getByName("Checks").getCellRangeByName("C25000").setString("STALE")
    MarkStale = "ok"
End Function
Public Function ClearPositions() As String
    ThisComponent.Sheets.getByName("Positions").getCellRangeByName("C6:P5005").clearContents(7)
    ThisComponent.Sheets.getByName("Derivatives").getCellRangeByName("C6:J5005").clearContents(7)
    ClearPositions = "ok"
End Function
Public Function ImportBook(ByVal Path As String) As String
    ImportBook = NSFR_Host_Main.ImportBankWorkbookFrom(Path)
End Function
Public Function SetFault(ByVal Setting As String) As String
    SetFault = NSFR_Host_Main.SetRestoreFault(Setting)
End Function
Public Function DropProfile() As String
    ThisComponent.NamedRanges.removeByName("profile_id")
    DropProfile = "ok"
End Function
"""


def near(a: Any, b: float) -> bool:
    return isinstance(a, (int, float)) and abs(a - b) <= 1e-6 * max(1.0, abs(b))


def check_demo(out: Path) -> list[str]:
    wb = openpyxl.load_workbook(out, data_only=True)
    problems: list[str] = []
    res = wb["Results"]
    if res["D6"].value != EXPECTED["status"]:
        problems.append(f"status {res['D6'].value!r}")
    for cell, key in (("D10", "ASF"), ("D11", "RSF"), ("D12", "NSFR")):
        if not near(res[cell].value, EXPECTED[key]):
            problems.append(f"{key}: {res[cell].value!r} expected {EXPECTED[key]!r}")
    if (res["D13"].value, res["D14"].value, res["D15"].value) != (POSITIONS, 0, 0):
        problems.append(f"accepted, rejected, not booked {(res['D13'].value, res['D14'].value, res['D15'].value)!r}")
    if wb["Checks"]["C25000"].value is not None:
        problems.append(f"stale Checks value left: {wb['Checks']['C25000'].value!r}")
    tc = wb["TestCatalogue"]
    fails = [f"{tc.cell(r, 3).value} {tc.cell(r, 4).value}: expected {tc.cell(r, 5).value!r}, got "
             f"{tc.cell(r, 6).value!r}" for r in range(7, tc.max_row + 1)
             if tc.cell(r, 7).value not in ("PASS", None)]
    problems += fails
    print("   TestCatalogue:", tc["D4"].value)
    return problems


def exact(got: Any, text: str) -> bool:
    """A number equal to the fixture's decimal text, within a Double's rounding (1E-12 relative)."""
    return isinstance(got, (int, float)) and abs(got - float(text)) <= 1e-12 * max(1.0, abs(float(text)))


def check_fixture(out: Path, fixture: Any) -> list[str]:
    """Status, totals, ratio and counts of a fixture run against its expected result."""
    expected = fixture.fixture["expected"]
    wb = openpyxl.load_workbook(out, data_only=True)
    res = wb["Results"]
    problems = []
    if expected["status"] != "ok" or expected["diagnostics"]:
        return [f"expected status {expected['status']!r}: only an ok fixture without diagnostics runs here"]
    if res["D6"].value != "VALID" or res["D7"].value != "REFERENCE":
        problems.append(f"status {res['D6'].value!r}, run class {res['D7'].value!r}, expected VALID REFERENCE")
    for cell, key in (("D10", "available_stable_funding"), ("D11", "required_stable_funding"), ("D12", "ratio")):
        if not exact(res[cell].value, expected[key]):
            problems.append(f"{key}: {res[cell].value!r} expected {expected[key]}")
    counts = (res["D13"].value, res["D14"].value, res["D15"].value)
    if counts != (len(fixture.positions), 0, 0):
        problems.append(f"accepted, rejected, not booked {counts!r}, expected {(len(fixture.positions), 0, 0)!r}")
    found = [str(c.value) for row in wb["Checks"].iter_rows(min_row=6) for c in row[2:3]
             if c.value in ("ERROR", "WARNING")]
    if found:
        problems.append(f"{len(found)} error or warning diagnostic(s) on Checks")
    return problems


def check_invalid(out: Path) -> list[str]:
    wb = openpyxl.load_workbook(out, data_only=True)
    res, rc = wb["Results"], wb["Reconciliation"]
    problems = []
    if not str(res["D6"].value).startswith("INVALID"):
        problems.append(f"status {res['D6'].value!r}, expected INVALID")
    if res["D12"].value != "WITHHELD":
        problems.append(f"NSFR {res['D12'].value!r}, expected WITHHELD")
    if rc["I9"].value is not None:
        problems.append("benchmark level written although the run is INVALID")
    if not near(rc["K6"].value, EXPECTED["headline"]["reported"][2]):
        problems.append(f"reported NSFR {rc['K6'].value!r}")
    if rc["I18"].value != 0:
        problems.append(f"AMOUNT lines {rc['I18'].value!r}, expected none")
    pc = wb["PositionCalc"]
    if not str(pc["N8"].value).startswith("REJECTED"):
        problems.append(f"PositionCalc row 8 status {pc['N8'].value!r}")
    return problems


def check_defect(out: Path) -> list[str]:
    wb = openpyxl.load_workbook(out, data_only=True)
    rc, ck = wb["Reconciliation"], wb["Checks"]
    problems = []
    missing = [(rc.cell(r, 4).value, rc.cell(r, 5).value) for r in range(23, rc.max_row + 1)
               if rc.cell(r, 3).value == "FACTOR" and rc.cell(r, 13).value == "MISSING"]
    if ("C 81.00", "0150") not in missing:
        problems.append(f"no FACTOR MISSING line for C 81.00 r0150: {missing}")
    msgs = [(ck.cell(r, 3).value, ck.cell(r, 6).value) for r in range(6, ck.max_row + 1) if ck.cell(r, 3).value]
    if not any(sev == "ERROR" and ref and "r0220" in ref for sev, ref in msgs):
        problems.append("no ERROR for the non-numeric C 84.00 NSFR")
    if not any(sev == "WARNING" and ref and "r0220" in ref for sev, ref in msgs):
        problems.append("no WARNING on the reported level")
    return problems


MALFORMED = ("1.2.3", "1-2", "E")  # amounts the import must reject whole (#226)


def write_csv(path: Path) -> None:
    lines = ["RowColumn_Index,Suffix,Amount"]
    for tpl, row, col, val in BANK["cells"]:
        lines.append(f"{tpl} c{col} r{row},a,{val!r}")
    lines += [f"C 80.00 c0010 r999{n},a,{amount}" for n, amount in enumerate(MALFORMED)]
    path.write_text("\r\n".join(lines) + "\r\n")


def check_import(text: str) -> list[str]:
    """The malformed amounts are skipped and named, never read in part."""
    problems = [] if f"{len(MALFORMED)} line(s) skipped" in text else [f"import: {text!r}"]
    first = len(BANK["cells"]) + 2
    for n, amount in enumerate(MALFORMED):
        if f"line {first + n}: amount '{amount}' is not a number" not in text:
            problems.append(f"import: line {first + n} ({amount}) not reported")
    return problems


def check_csv(out: Path) -> list[str]:
    wb = openpyxl.load_workbook(out, data_only=True)
    rc = wb["Reconciliation"]
    problems = []
    for li, lvl in enumerate(["reported", "reperformed", "restated", "benchmark"]):
        for ci in range(3):
            got = rc.cell(6 + li, 9 + ci).value
            if not near(got, EXPECTED["headline"][lvl][ci]):
                problems.append(f"{lvl} {'ASF RSF NSFR'.split()[ci]}: {got!r}")
    src = wb["BankCells"]["G11"].value
    if not str(src).endswith("line 2"):
        problems.append(f"BankCells source {src!r}, expected the CSV line")
    return problems


def check_stopped(out: Path) -> list[str]:
    """An unsupported profile stops the run: no benchmark, no replicas, one error on Checks."""
    wb = openpyxl.load_workbook(out, data_only=True)
    found = [str(c.value) for row in wb["Checks"].iter_rows() for c in row if c.value is not None]
    if not any("other-profile" in text for text in found):
        return ["Checks does not report the unsupported profile"]
    return []


def check_range(out: Path) -> list[str]:
    """An amount beyond the Decimal range stops the run with NSFR-E023 on Checks."""
    wb = openpyxl.load_workbook(out, data_only=True)
    found = [str(c.value) for row in wb["Checks"].iter_rows() for c in row if c.value is not None]
    return [] if any("NSFR-E023" in text for text in found) else ["Checks does not report NSFR-E023"]


FAIL_TEXT = re.compile(r"^FAIL: .+ \(-?\d+\)$", re.S)


def write_bank_book(path: Path) -> None:
    """A bank workbook with one C 81.00 sheet holding one figure."""
    wb = openpyxl.Workbook()
    sh = wb.active
    sh.title = "C 81.00"
    sh["B1"] = "C 81.00 - NSFR - AVAILABLE STABLE FUNDING"
    sh["E2"], sh["F2"], sh["B3"], sh["E3"] = "0010", "0100", "0150", 16102549
    wb.save(path)


def is_open(office: Office, path: Path) -> bool:
    url = uno.systemPathToFileUrl(str(path))
    components = office.desktop.getComponents().createEnumeration()
    while components.hasMoreElements():
        if getattr(components.nextElement(), "URL", "") == url:
            return True
    return False


def check_imports(office: Office, template: Path, work: Path) -> list[str]:
    """Failure texts of both imports, and a bank workbook closed only if the import opened it."""
    problems = []
    doc = office.open(template, DRIVER)
    for label, text in (("missing CSV", office.call(doc, "ImportCsv", str(work / "missing.csv"))),
                        ("this workbook", office.call(doc, "ImportBook", str(template)))):
        print(f"[import] {label}:", text.splitlines()[0])
        if not FAIL_TEXT.match(text):
            problems.append(f"{label}: {text!r} is not 'FAIL: <description> (<number>)'")
    book = work / "bank-book.xlsx"
    write_bank_book(book)
    text = office.call(doc, "ImportBook", str(book))
    print("[import] closed workbook:", text.splitlines()[0])
    if not text.startswith("OK: 1 bank figures"):
        problems.append(f"closed workbook: {text!r}")
    if is_open(office, book):
        problems.append("the import left open a workbook it opened")
    bank = office.desktop.loadComponentFromURL(uno.systemPathToFileUrl(str(book)), "_blank", 0,
                                               (prop("Hidden", True),))
    text = office.call(doc, "ImportBook", str(book))
    print("[import] open workbook:", " / ".join(text.splitlines()[:2]))
    if not text.startswith("OK: 1 bank figures") or "left open" not in text:
        problems.append(f"open workbook: {text!r}")
    if not is_open(office, book):
        problems.append("the import closed a workbook the user had open")
    else:
        bank.close(True)
    doc.close(True)
    return problems


RESTORE_NOTE = " | settings not restored: EnableEvents"
MISSING_PROFILE = re.compile(r"^FAIL: Workbook name 'profile_id' is missing: rebuild the template\. \(-?\d+\)")


def check_restore(office: Office, template: Path) -> list[str]:
    """A failed restore is named after a run that succeeded or failed, and the fault fires once."""
    doc = office.open(template, DRIVER)
    steps = (("unknown setting", "SetFault", "Unknown", lambda s: s == "FAIL: unknown setting 'Unknown'"),
             ("fault", "SetFault", "EnableEvents", lambda s: s == "OK: the next restore of EnableEvents fails"),
             ("run, failed restore", "RunEngine", None,
              lambda s: s.startswith("OK: VALID | REFERENCE") and s.endswith(RESTORE_NOTE)),
             ("run after the fault", "RunEngine", None,
              lambda s: s.startswith("OK: VALID | REFERENCE") and "settings not restored" not in s),
             ("missing name", "DropProfile", None, lambda s: s == "ok"),
             ("run, primary error", "RunEngine", None,
              lambda s: bool(MISSING_PROFILE.match(s)) and "settings not restored" not in s),
             ("fault again", "SetFault", "EnableEvents", lambda s: s.startswith("OK: the next restore")),
             ("run, primary error and failed restore", "RunEngine", None,
              lambda s: bool(MISSING_PROFILE.match(s)) and s.endswith(RESTORE_NOTE)))
    problems = []
    for label, proc, arg, accept in steps:
        text = office.call(doc, proc, *(() if arg is None else (arg,)))
        print(f"[restore] {label}:", text)
        if not accept(text):
            problems.append(f"{label}: {text!r}")
    doc.close(True)
    return problems


def check_unbooked(out: Path) -> list[str]:
    """A derivative row without a factor is counted apart from the positions, which are all accepted."""
    wb = openpyxl.load_workbook(out, data_only=True)
    res = wb["Results"]
    problems = []
    if not str(res["D6"].value).startswith("INVALID: 0 position(s) rejected, 1 derivative row(s) not booked"):
        problems.append(f"status {res['D6'].value!r}")
    if res["D12"].value != "WITHHELD":
        problems.append(f"NSFR {res['D12'].value!r}, expected WITHHELD")
    if (res["D13"].value, res["D14"].value, res["D15"].value) != (POSITIONS, 0, 1):
        problems.append(f"accepted, rejected, not booked {(res['D13'].value, res['D14'].value, res['D15'].value)!r}"
                        f", expected {(POSITIONS, 0, 1)!r}")
    found = [str(c.value) for row in wb["Checks"].iter_rows() for c in row if c.value is not None]
    if not any("No applied factor for the derivative row" in text for text in found):
        problems.append("Checks does not report the derivative row")
    return problems


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--keep", type=Path, help="directory to keep the calculated workbooks in")
    ap.add_argument("--bank-workbook", type=Path, help="also import and reconcile this bank workbook")
    args = ap.parse_args()
    work = Path(tempfile.mkdtemp(prefix="knsfr_"))
    # A copy, so that LibreOffice's lock file never lands next to the template.
    template = work / "template.xlsx"
    shutil.copy(ROOT / "templates/NSFR_Template.xlsx", template)
    office = Office()
    failed = False
    try:
        doc = office.open(template, DRIVER)
        scan = office.call(doc, "ScanErrorValue")
        doc.close(True)
        print("[scan] TemplateOfSheet|cells|value of an error cell|problem:", scan)
        if scan != "C 81.00|2|ERROR|":
            print("[scan] FAIL: expected 'C 81.00|2|ERROR|'")
            failed = True
        else:
            print("[scan] PASS")
        problems = check_imports(office, template, work)
        print("[import]", "PASS" if not problems else f"FAIL ({len(problems)})")
        for p in problems:
            print("    ", p)
        failed |= bool(problems)
        problems = check_restore(office, template)
        print("[restore]", "PASS" if not problems else f"FAIL ({len(problems)})")
        for p in problems:
            print("    ", p)
        failed |= bool(problems)
        cases = [("demo", "MarkStale"), ("invalid", "BreakPosition"), ("csv", "csv"), ("defect", "InjectBankDefect"),
                 ("stopped", "BreakProfile"), ("range", "BreakRange"), ("unbooked", "BreakDerivativeRow")]
        for case, step in cases:
            doc = office.open(template, DRIVER)
            if step in ("MarkStale", "BreakPosition", "InjectBankDefect", "BreakProfile", "BreakRange",
                        "BreakDerivativeRow"):
                print(f"[{case}] {step}:", office.call(doc, step))
            if step == "csv":
                csv = work / "bank-export.csv"
                write_csv(csv)
                imported = office.call(doc, "ImportCsv", str(csv))
                print(f"[{case}] import:", (imported.splitlines() or [repr(imported)])[0])
            outcome = office.call(doc, "RunEngine")
            print(f"[{case}] run:", outcome)
            out = work / f"{case}.xlsx"
            office.save(doc, out)
            problems = {"demo": check_demo, "invalid": check_invalid, "csv": check_csv,
                        "defect": check_defect, "stopped": check_stopped, "range": check_range,
                        "unbooked": check_unbooked}[case](out)
            if step == "csv":
                problems += check_import(imported)
            if not outcome.startswith("OK") or (case in ("stopped", "range")) != (": STOPPED" in outcome):
                problems.insert(0, outcome)
            print(f"[{case}]", "PASS" if not problems else f"FAIL ({len(problems)})")
            for p in problems[:25]:
                print("    ", p)
            failed |= bool(problems)
        for folder in FIXTURES:
            case = f"fixture {folder.name}"
            book = work / f"fixture-{folder.name}.xlsx"
            fixture = build_fixture_workbook.build(folder, book)
            doc = office.open(book, DRIVER)
            outcome = office.call(doc, "RunEngine")
            print(f"[{case}] {fixture.fixture['fixture_id']} run:", outcome)
            office.save(doc, book)
            problems = check_fixture(book, fixture)
            if not outcome.startswith("OK"):
                problems.insert(0, outcome)
            print(f"[{case}]", "PASS" if not problems else f"FAIL ({len(problems)})")
            for p in problems:
                print("    ", p)
            failed |= bool(problems)
        if args.bank_workbook:
            doc = office.open(template, DRIVER)
            office.call(doc, "ClearPositions")
            print("[bank] import:", office.call(doc, "ImportBook", str(args.bank_workbook.resolve())))
            print("[bank] run:", office.call(doc, "RunEngine"))
            office.save(doc, work / "bank.xlsx")
            print("[bank] saved", work / "bank.xlsx")
    finally:
        office.close()
    if args.keep:
        args.keep.mkdir(parents=True, exist_ok=True)
        for f in work.glob("*.xlsx"):
            shutil.copy(f, args.keep / f.name)
    print("REGRESSION", "FAIL" if failed else "PASS")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
