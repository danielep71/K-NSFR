Attribute VB_Name = "NSFR_Host_Main"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: NSFR_Host_Main
'------------------------------------------------------------------------------
' PURPOSE
'   Workbook glue of the prototype: the macros of the sheet buttons. It
'   reads Params, Positions and BankCells into arrays, calls NSFR_API_Run
'   and writes Results, C80, C81, PositionCalc, Reconciliation and Checks;
'   it imports a bank's figures from its reporting workbook or CSV export
'
' WHY THIS EXISTS
'   NSFR_API_Run and the core work on arrays only; this module is the host
'   adapter that moves values between the workbook and those arrays
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - the button macros: RunNSFR, ImportBankWorkbook, ImportBankCsv,
'       ClearOutputs, ClearBankCells
'     - their silent variants for the regression harness: RunNSFR_Silent,
'       ImportBankWorkbookFrom, ImportBankCsvFrom
'     - SetRestoreFault, which makes the next restore of one setting fail,
'       for the host evidence of a failed restore
'
' ERROR POLICY
'   A narrow On Error handler per public macro captures the primary error,
'   restores the application state, then reports it (MsgBox, or the
'   returned text of a silent variant)
'
' DEPENDENCIES
'   NSFR_API_Functions with CRunRequest and CRunResult; NSFR_Core_Config
'   for the layout; NSFR_Core_Util and NSFR_Core_Import for conversion and
'   parsing. Workbook names created by tools/build_template.py locate every
'   table (hdr*) and setting
'
' NOTES
'   Workbook buttons and tools/lo_regression.py call the public procedures
'   by name. The cleanup in each error handler cannot fail by construction
'   (a file or workbook is closed only once the procedure has opened it;
'   EndOperation reports a setting it could not restore instead of
'   raising): LibreOffice Basic, which runs
'   the regression, does not suppress an error raised inside an active
'   handler, even under On Error Resume Next
'
' PUBLIC SURFACE
'   Buttons: RunNSFR, ImportBankWorkbook, ImportBankCsv, ClearOutputs,
'   ClearBankCells. Silent variants for the regression harness:
'   RunNSFR_Silent, ImportBankWorkbookFrom, ImportBankCsvFrom. For the host
'   evidence only: SetRestoreFault
'
' STATE OWNERSHIP
'   Changes ScreenUpdating, Calculation and EnableEvents during an
'   operation and restores the captured values on success and failure;
'   leaves the output sheets unprotected (PROTOTYPE.md, Departures). Keeps
'   the restore fault that SetRestoreFault sets until the restore it fails
'
' COMPATIBILITY
'   Excel VBA7, 64-bit, Windows. No references beyond the defaults
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const APP_TITLE             As String = "K-NSFR"                'Title of every message box

    'Error numbers - every host failure
    Private Const ERR_HOST              As Long = vbObjectError + 2101      'A host operation failed

    'Sheet names
    Private Const SH_RESULTS            As String = "Results"               'Headline and C 84.00 values
    Private Const SH_POSCALC            As String = "PositionCalc"          'Per-position calculation
    Private Const SH_RECON              As String = "Reconciliation"        'Reconciliation lines
    Private Const SH_CHECKS             As String = "Checks"                'Diagnostics list
    Private Const SH_BANK               As String = "BankCells"             'Bank figures

    'Positions table of the contract (Positions sheet), column order
    Private Const PT_RECORD_ID          As Long = 1                         'record_id
    Private Const PT_DESCRIPTION        As Long = 4                         'description
    Private Const PT_AMOUNT             As Long = 5                         'amount
    Private Const PT_CURRENCY           As Long = 6                         'currency
    Private Const PT_MATURITY_DATE      As Long = 8                         'maturity_date
    Private Const PT_CATEGORY           As Long = 9                         'category
    Private Const PT_ENCUMBERED         As Long = 10                        'encumbered: true or false
    Private Const PT_ENCUMBRANCE_END    As Long = 11                        'encumbrance_end_date
    Private Const PT_SOURCE_RECORD      As Long = 14                        'source_record
    Private Const PT_COLUMNS            As Long = 14                        'Width of the positions table

    'Derivatives table of the contract (Derivatives sheet), column order
    Private Const DT_NETTING_SET_ID     As Long = 1                         'netting_set_id
    Private Const DT_DESCRIPTION        As Long = 2                         'description
    Private Const DT_CURRENCY           As Long = 3                         'currency
    Private Const DT_POSITIVE_FV        As Long = 4                         'positive_fair_value; 5 to 7 follow
    Private Const DT_SOURCE_RECORD      As Long = 8                         'source_record
    Private Const DT_COLUMNS            As Long = 8                         'Width of the derivatives table

    'Settings RestoreSetting restores
    Private Const RS_CALCULATION        As Long = 1                         'Calculation
    Private Const RS_EVENTS             As Long = 2                         'EnableEvents
    Private Const RS_SCREEN             As Long = 3                         'ScreenUpdating
    Private Const RS_RECALCULATE        As Long = 4                         'Application.Calculate

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    'Application settings captured by BeginOperation for EndOperation
    Private mSavedScreen                As Boolean                          'Captured ScreenUpdating
    Private mSavedEvents                As Boolean                          'Captured EnableEvents
    Private mSavedCalc                  As Long                             'Captured Calculation
    Private mStateCaptured              As Boolean                          'Settings captured and not yet restored

    'Restore fault set by SetRestoreFault for the host evidence
    Private mRestoreFault               As Long                             'Setting whose next restore fails; 0 for none


'
'------------------------------------------------------------------------------
'
'                                   BUTTONS
'
'------------------------------------------------------------------------------
'

Public Sub RunNSFR()

'
'------------------------------------------------------------------------------
'                       RUN THE BENCHMARK AND REPORT IT
'------------------------------------------------------------------------------
' PURPOSE
'   Button "Run benchmark": run and report the outcome
'
' WHY THIS EXISTS
'   The button needs a message box; the run itself is RunNSFR_Silent, which
'   the regression harness calls without one
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs RunNSFR_Silent, then shows its summary as information when it
'   starts with "OK:", or the whole text as a warning otherwise
'
' ERROR POLICY
'   No handler: RunNSFR_Silent returns host errors as text, which this
'   shows
'
' DEPENDENCIES
'   RunNSFR_Silent
'
' NOTES
'   None
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.RunNSFR"

    Dim Outcome                 As String       'Result text

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run the benchmark without messages
        Outcome = RunNSFR_Silent()

'------------------------------------------------------------------------------
' REPORT THE OUTCOME
'------------------------------------------------------------------------------
    'Show the summary of a completed run, or the failure
        If Left$(Outcome, 3) = "OK:" Then
            MsgBox Mid$(Outcome, 5), vbInformation, APP_TITLE
        Else
            MsgBox Outcome, vbExclamation, APP_TITLE
        End If

End Sub

Public Function RunNSFR_Silent() As String

'
'------------------------------------------------------------------------------
'                   RUN THE BENCHMARK AND WRITE THE OUTPUTS
'------------------------------------------------------------------------------
' PURPOSE
'   Run the benchmark and the reconciliation, write every output sheet and
'   return the outcome as text
'
' WHY THIS EXISTS
'   The button and the regression harness share one run; this variant
'   shows no message box
'
' INPUTS
'   None; reads the Params tables, Positions, BankCells and the named
'   settings of the workbook
'
' RETURNS
'   "OK: <summary>" when the run completed (its status may still be INVALID
'   or STOPPED, as Results shows); "FAIL: <error>" when a host error
'   stopped it
'
' BEHAVIOR
'   Reads the input tables and the bank settings, calls NSFR_API_Run,
'   clears the output sheets and writes Results. Unless the status starts
'   with STOPPED, also writes C80 and C81 (figures only when VALID),
'   PositionCalc when there are positions and Reconciliation when the bank
'   figures are usable. Checks is written whenever there are diagnostics
'
' ERROR POLICY
'   Contained: a host error is captured, the application settings are
'   restored, and the error is returned as "FAIL: <description> (<number>)"
'
' DEPENDENCIES
'   BeginOperation, EndOperation, ReadTable, NamedCell, CRunRequest,
'   NSFR_API_Run, CRunResult,
'   ClearOutputSheets, WriteResults, WriteTemplates, WriteBlock,
'   WriteReconciliation, ListToMatrix, CountSeverity, TextOf
'
' NOTES
'   Called by tools/lo_regression.py as NSFR_Host_Main.RunNSFR_Silent
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.RunNSFR_Silent"

    Dim Factors()               As Variant      'Params factor table
    Dim Categories()            As Variant      'Params category table
    Dim Summary()               As Variant      'Params summary map
    Dim Positions()             As Variant      'Positions
    Dim BankCells()             As Variant      'Bank figures
    Dim FactorRows              As Long         'Rows of Factors
    Dim CategoryRows            As Long         'Rows of Categories
    Dim SummaryRows             As Long         'Rows of Summary
    Dim PositionRows            As Long         'Rows of Positions
    Dim BankRows                As Long         'Rows of BankCells
    Dim RowAmounts()            As Variant      'Benchmark amount per row and bucket
    Dim RowStable()             As Variant      'Benchmark stable funding per row and bucket
    Dim PositionOut()           As Variant      'PositionCalc rows
    Dim SummaryOut()            As Variant      'C 84.00 values
    Dim Totals()                As Variant      'ASF, RSF, NSFR
    Dim Counts()                As Long         'Accepted, rejected, overrides, unbooked derivative rows
    Dim RunClass                As String       'REFERENCE or WHAT-IF
    Dim Lines                   As Variant      'Reconciliation lines
    Dim LineCount               As Long         'Number of reconciliation lines
    Dim Headline                As Variant      'Attribution
    Dim HasBank                 As Boolean      'Bank figures usable
    Dim Diag()                  As Variant      'Diagnostics list
    Dim DiagCount               As Long         'Number of diagnostics
    Dim Status                  As String       'Run status
    Dim Request                 As CRunRequest  'Typed request of NSFR_API_Run
    Dim Result                  As CRunResult   'Typed result of NSFR_API_Run
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description
    Dim RestoreNote             As String       'Settings EndOperation could not restore

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Contain every host error in the returned text
        On Error GoTo ErrorHandler
    'Switch off screen updating, events and automatic calculation
        BeginOperation

'------------------------------------------------------------------------------
' READ THE INPUTS
'------------------------------------------------------------------------------
    'Read the Params tables, which end at their first blank row
        FactorRows = ReadTable("hdrFactors", FC_COLUMNS, Factors, True)
        CategoryRows = ReadTable("hdrCategories", CC_COLUMNS, Categories, True)
        SummaryRows = ReadTable("hdrSummary", SC_COLUMNS, Summary, True)
    'Read the positions and the derivatives as the engine's position rows, then the bank figures
        PositionRows = ReadPositions(Positions)
        BankRows = ReadTable("hdrBankCells", BC_COLUMNS, BankCells, False)

'------------------------------------------------------------------------------
' BUILD THE REQUEST
'------------------------------------------------------------------------------
    'Create the request with the profile and the reporting date
        Set Request = New CRunRequest
        Request.ProfileId = TextOf(NamedCell("profile_id").Value)
        Request.AsOfDate = NamedCell("as_of_date").Value
    'Add the Params tables
        Request.FactorTable = Factors
        Request.FactorRows = FactorRows
        Request.CategoryTable = Categories
        Request.CategoryRows = CategoryRows
        Request.SummaryMap = Summary
        Request.SummaryRows = SummaryRows
    'Add the positions and the bank figures
        Request.Positions = Positions
        Request.PositionRows = PositionRows
        Request.BankCells = BankCells
        Request.BankCellRows = BankRows
    'Add the bank amount unit and the tolerances
        Request.BankAmountUnit = NamedCell("bank_amount_unit").Value
        Request.BankAbsTolerance = NamedCell("bank_abs_tolerance").Value
        Request.BankRelTolerance = NamedCell("bank_rel_tolerance").Value
        Request.BankFactorTolerance = NamedCell("bank_factor_tolerance").Value

'------------------------------------------------------------------------------
' RUN THE ENGINE
'------------------------------------------------------------------------------
    'Validate, calculate and reconcile
        Set Result = NSFR_API_Run(Request)
    'Take the status, the class and the counts
        Status = Result.Status
        RunClass = Result.RunClass
        ReDim Counts(1 To 4)
        Counts(1) = Result.AcceptedCount
        Counts(2) = Result.RejectedCount
        Counts(3) = Result.OverrideCount
        Counts(4) = Result.UnbookedDerivativeRows
    'Take the benchmark totals
        ReDim Totals(1 To 3)
        Totals(1) = Result.AvailableStableFunding
        Totals(2) = Result.RequiredStableFunding
        Totals(3) = Result.Ratio
    'Take the outputs per row, position and summary row
        RowAmounts = Result.RowAmounts
        RowStable = Result.RowStable
        PositionOut = Result.PositionLines
        SummaryOut = Result.SummaryValues
    'Take the bank reconciliation and the diagnostics
        HasBank = Result.HasBankReconciliation
        Lines = Result.BankLines
        LineCount = Result.BankLineCount
        Headline = Result.BankHeadline
        Diag = Result.Diagnostics
        DiagCount = Result.DiagnosticCount

'------------------------------------------------------------------------------
' WRITE THE OUTPUTS
'------------------------------------------------------------------------------
    'Replace the previous outputs with the headline of this run
        ClearOutputSheets
        WriteResults Status, RunClass, Totals, Counts, Summary, SummaryOut, SummaryRows, DiagCount, Diag
    'Write the replicas, the positions and the reconciliation unless the run stopped
        If Left$(Status, Len(STATUS_STOPPED)) <> STATUS_STOPPED Then
            WriteTemplates Factors, FactorRows, RowAmounts, RowStable, (Status = STATUS_VALID)
            If PositionRows > 0 Then WriteBlock SH_POSCALC, "hdrPositionCalc", PositionOut, PositionRows, _
                                                PO_COLUMNS
            If HasBank Then WriteReconciliation Lines, LineCount, Headline
        End If
    'Write the diagnostics
        If DiagCount > 0 Then WriteBlock SH_CHECKS, "hdrChecks", ListToMatrix(Diag, DiagCount, DG_COLUMNS), _
                                         DiagCount, DG_COLUMNS

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Summarize the run
        RunNSFR_Silent = "OK: " & Status & " | " & RunClass & " | errors " _
                         & CountSeverity(Diag, DiagCount, SEV_ERROR) _
                         & ", warnings " & CountSeverity(Diag, DiagCount, SEV_WARNING) _
                         & IIf(HasBank, " | reconciliation lines " & LineCount, " | no bank figures")

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Restore the application settings and report any not restored
        RunNSFR_Silent = RunNSFR_Silent & EndOperation()
    'Release the request and the result
        Set Request = Nothing
        Set Result = Nothing
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Suppress cleanup errors
        On Error Resume Next
    'Restore the application settings and release the request and the result
        RestoreNote = EndOperation()
        Set Request = Nothing
        Set Result = Nothing
    'Restore normal error handling
        On Error GoTo 0
    'Return the error instead of the summary
        RunNSFR_Silent = "FAIL: " & ErrorDescription & " (" & ErrorNumber & ")" & RestoreNote

End Function

Public Sub ClearOutputs()

'
'------------------------------------------------------------------------------
'                           CLEAR THE OUTPUT SHEETS
'------------------------------------------------------------------------------
' PURPOSE
'   Button "Clear outputs": empty every output sheet
'
' WHY THIS EXISTS
'   Lets the user remove the results of a previous run before the next one
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Switches off screen updating, events and automatic calculation, clears
'   the output areas, then restores the settings
'
' ERROR POLICY
'   Contained: a host error is captured, the settings are restored and the
'   error is shown in a message box as "<description> (<number>)"
'
' DEPENDENCIES
'   BeginOperation, ClearOutputSheets, EndOperation
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.ClearOutputs"

    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description
    Dim RestoreNote             As String       'Settings EndOperation could not restore

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Contain every host error
        On Error GoTo ErrorHandler
    'Switch off screen updating, events and automatic calculation
        BeginOperation

'------------------------------------------------------------------------------
' CLEAR THE OUTPUTS
'------------------------------------------------------------------------------
    'Empty every output area
        ClearOutputSheets

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Restore the application settings and report any not restored
        RestoreNote = EndOperation()
        If Len(RestoreNote) > 0 Then MsgBox "Outputs cleared" & RestoreNote, vbExclamation, APP_TITLE
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Suppress cleanup errors
        On Error Resume Next
    'Restore the application settings
        RestoreNote = EndOperation()
    'Restore normal error handling
        On Error GoTo 0
    'Show the error
        MsgBox "Clear stopped: " & ErrorDescription & " (" & ErrorNumber & ")" & RestoreNote, vbExclamation, APP_TITLE

End Sub

Public Sub ClearBankCells()

'
'------------------------------------------------------------------------------
'                            CLEAR THE BANK FIGURES
'------------------------------------------------------------------------------
' PURPOSE
'   Button "Clear bank figures": empty the BankCells table
'
' WHY THIS EXISTS
'   Lets the user remove a bank's figures before entering or importing
'   others
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Asks for confirmation, then clears the rows below the BankCells header
'
' ERROR POLICY
'   No handler: errors, such as a missing workbook name, propagate to Excel
'
' DEPENDENCIES
'   NamedCell, ClearBelow
'
' NOTES
'   None
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CONFIRM
'------------------------------------------------------------------------------
    'Stop unless the user confirms
        If MsgBox("Clear every bank figure on BankCells?", vbYesNo + vbQuestion, APP_TITLE) <> vbYes Then Exit Sub

'------------------------------------------------------------------------------
' CLEAR THE TABLE
'------------------------------------------------------------------------------
    'Clear the rows below the header
        ClearBelow NamedCell("hdrBankCells"), BC_COLUMNS

End Sub

'
'------------------------------------------------------------------------------
'
'                                    IMPORT
'
'------------------------------------------------------------------------------
'

Public Sub ImportBankWorkbook()

'
'------------------------------------------------------------------------------
'                       IMPORT A BANK REPORTING WORKBOOK
'------------------------------------------------------------------------------
' PURPOSE
'   Button "Import bank workbook": ask for the bank's reporting workbook and
'   import its C 80.00, C 81.00 and C 84.00 sheets
'
' WHY THIS EXISTS
'   The button needs a file dialog and a message box; the import itself is
'   ImportBankWorkbookFrom, which the regression harness calls without them
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the file dialog; does nothing when it is cancelled; otherwise
'   imports the chosen workbook and shows the outcome
'
' ERROR POLICY
'   No handler: ImportBankWorkbookFrom returns its errors as text, which
'   ReportImport shows
'
' DEPENDENCIES
'   Application.GetOpenFilename, ImportBankWorkbookFrom, ReportImport
'
' NOTES
'   None
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.ImportBankWorkbook"

    Dim Path                    As Variant      'Chosen file, or False

'------------------------------------------------------------------------------
' CHOOSE THE FILE
'------------------------------------------------------------------------------
    'Ask for the workbook; stop when the dialog is cancelled
        Path = Application.GetOpenFilename("Excel workbooks (*.xls*),*.xls*", , "Bank NSFR reporting workbook")
        If VarType(Path) = vbBoolean Then Exit Sub

'------------------------------------------------------------------------------
' IMPORT
'------------------------------------------------------------------------------
    'Import the workbook and show the outcome
        ReportImport ImportBankWorkbookFrom(CStr(Path))

End Sub

Public Sub ImportBankCsv()

'
'------------------------------------------------------------------------------
'                           IMPORT A BANK CSV EXPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Button "Import bank CSV": ask for a CSV export
'   (RowColumn_Index,Suffix,Amount) and import it
'
' WHY THIS EXISTS
'   The button needs a file dialog and a message box; the import itself is
'   ImportBankCsvFrom, which the regression harness calls without them
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the file dialog; does nothing when it is cancelled; otherwise
'   imports the chosen file and shows the outcome
'
' ERROR POLICY
'   No handler: ImportBankCsvFrom returns its errors as text, which
'   ReportImport shows
'
' DEPENDENCIES
'   Application.GetOpenFilename, ImportBankCsvFrom, ReportImport
'
' NOTES
'   None
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.ImportBankCsv"

    Dim Path                    As Variant      'Chosen file, or False

'------------------------------------------------------------------------------
' CHOOSE THE FILE
'------------------------------------------------------------------------------
    'Ask for the CSV file; stop when the dialog is cancelled
        Path = Application.GetOpenFilename("CSV files (*.csv),*.csv", , "Bank NSFR CSV export")
        If VarType(Path) = vbBoolean Then Exit Sub

'------------------------------------------------------------------------------
' IMPORT
'------------------------------------------------------------------------------
    'Import the file and show the outcome
        ReportImport ImportBankCsvFrom(CStr(Path))

End Sub

Public Function ImportBankWorkbookFrom( _
    ByVal Path As String) As String
'
'------------------------------------------------------------------------------
'                   IMPORT THE TEMPLATE SHEETS OF A WORKBOOK
'------------------------------------------------------------------------------
' PURPOSE
'   Open a workbook read-only, read every visible sheet titled C 80.00,
'   C 81.00 or C 84.00 and replace BankCells with its figures
'
' WHY THIS EXISTS
'   A bank's figures usually come from its own reporting workbook; this
'   variant shows no dialog or message box, so the regression harness can
'   call it
'
' INPUTS
'   Path
'     Full path of the bank's reporting workbook; not this workbook
'
' RETURNS
'   "OK: <count> bank figures imported from <path>" followed by one line per
'   sheet read or skipped, or "FAIL: <description> (<number>)"
'
' BEHAVIOR
'   Rejects this workbook. Reads the bank workbook as it is when the user
'   has it open, otherwise opens it read-only. Scans each visible sheet
'   whose template is C 80.00, C 81.00 or C 84.00; a second sheet of the
'   same template is skipped, and C 82.00 / C 83.00 sheets (simplified
'   NSFR) are reported as not imported. Closes the workbook without saving
'   only if it opened it, then replaces the BankCells rows with the figures
'   read
'
' ERROR POLICY
'   Contained: raises ERR_HOST internally for this workbook or when no
'   figure is found; any error closes the bank workbook if the import
'   opened it, restores the application settings and is returned as
'   "FAIL: <description> (<number>)"
'
' DEPENDENCIES
'   BeginOperation, EndOperation, BookPath, SheetValues, TemplateOfSheet,
'   ScanTemplateSheet, ReplaceBankCells
'
' NOTES
'   Called by tools/lo_regression.py as
'   NSFR_Host_Main.ImportBankWorkbookFrom
'
' STATE OWNERSHIP
'   Opens and closes the bank workbook without saving; a workbook the user
'   already has open is read as it is, unsaved changes included, and left
'   open. Restores the application settings
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.ImportBankWorkbookFrom"

    Dim Book                    As Workbook     'Bank workbook
    Dim Candidate               As Workbook     'An open workbook
    Dim OpenedHere              As Boolean      'The import opened the bank workbook
    Dim Sheet                   As Worksheet    'One of its sheets
    Dim Values()                As Variant      'Sheet values from A1
    Dim Cells()                 As Variant      'Imported rows
    Dim CellCount               As Long         'Number of imported rows
    Dim TemplateCode            As String       'Template of a sheet
    Dim Problem                 As String       'Why a sheet could not be read
    Dim Report                  As String       'Per-sheet counts
    Dim CellsRead               As Long         'Cells read from a sheet
    Dim Seen                    As String       'Templates already imported
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description
    Dim RestoreNote             As String       'Settings EndOperation could not restore

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Contain every error in the returned text
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject this workbook
        If StrComp(Path, BookPath(ThisWorkbook), vbTextCompare) = 0 Then
            Err.Raise ERR_HOST, PROC_NAME, _
                "Choose the bank's workbook, not this one."
        End If

'------------------------------------------------------------------------------
' OPEN THE WORKBOOK
'------------------------------------------------------------------------------
    'Switch off screen updating, events and automatic calculation
        BeginOperation
    'Read the bank workbook as it is if the user has it open
        For Each Candidate In Workbooks
            If StrComp(BookPath(Candidate), Path, vbTextCompare) = 0 Then Set Book = Candidate
        Next Candidate
    'Otherwise open it read-only, without updating its links
        If Book Is Nothing Then
            Set Book = Workbooks.Open(Filename:=Path, ReadOnly:=True, UpdateLinks:=0)
            OpenedHere = True
        Else
            Report = vbLf & "Read from the open workbook, unsaved changes included; left open"
        End If

'------------------------------------------------------------------------------
' READ THE TEMPLATE SHEETS
'------------------------------------------------------------------------------
    'Scan each visible sheet of a supported template, once per template
        For Each Sheet In Book.Worksheets
            If Sheet.Visible = xlSheetVisible Then
                SheetValues Sheet, Values
                TemplateCode = TemplateOfSheet(Values)
                Select Case TemplateCode
                    Case TEMPLATE_RSF, TEMPLATE_ASF, TEMPLATE_SUMMARY
                        If InStr(1, Seen, "|" & TemplateCode, vbBinaryCompare) > 0 Then
                            Report = Report & vbLf & Sheet.Name & ": " & TemplateCode _
                                     & " already read, skipped"
                        Else
                            CellsRead = ScanTemplateSheet(Values, TemplateCode, Book.Name & "!" & Sheet.Name, _
                                                          Cells, CellCount, Problem)
                            If Len(Problem) > 0 Then
                                Report = Report & vbLf & Sheet.Name & ": " & Problem
                            Else
                                Report = Report & vbLf & Sheet.Name & ": " & TemplateCode _
                                         & ", " & CellsRead & " cells"
                                Seen = Seen & "|" & TemplateCode
                            End If
                        End If
                    Case "C 82.00", "C 83.00"
                        Report = Report & vbLf & Sheet.Name & ": " & TemplateCode _
                                 & " (simplified NSFR) not imported"
                    Case Else
                        'No action for other sheets
                End Select
            End If
        Next Sheet

'------------------------------------------------------------------------------
' CLOSE THE WORKBOOK
'------------------------------------------------------------------------------
    'Close the bank workbook without saving, only if the import opened it
        If OpenedHere Then Book.Close SaveChanges:=False
        Set Book = Nothing

'------------------------------------------------------------------------------
' STORE THE FIGURES
'------------------------------------------------------------------------------
    'Fail when no figure was found
        If CellCount = 0 Then
            Err.Raise ERR_HOST, PROC_NAME, _
                "No C 80.00, C 81.00 or C 84.00 figures found." & Report
        End If
    'Replace the BankCells rows
        ReplaceBankCells Cells, CellCount

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Report the count and the per-sheet lines
        ImportBankWorkbookFrom = "OK: " & CellCount & " bank figures imported from " & Path & Report

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Restore the application settings and report any not restored
        ImportBankWorkbookFrom = ImportBankWorkbookFrom & EndOperation()
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Suppress cleanup errors
        On Error Resume Next
    'Close the bank workbook if the import opened it, then restore the application settings
        If OpenedHere And Not Book Is Nothing Then Book.Close SaveChanges:=False
        Set Book = Nothing
        RestoreNote = EndOperation()
    'Restore normal error handling
        On Error GoTo 0
    'Return the error instead of the summary
        ImportBankWorkbookFrom = "FAIL: " & ErrorDescription & " (" & ErrorNumber & ")" & RestoreNote

End Function

Public Function ImportBankCsvFrom( _
    ByVal Path As String) As String
'
'------------------------------------------------------------------------------
'                             IMPORT A CSV EXPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Read a CSV export (RowColumn_Index,Suffix,Amount) and replace BankCells
'   with its figures
'
' WHY THIS EXISTS
'   A bank may provide its figures as a CSV export instead of a workbook;
'   this variant shows no dialog or message box, so the regression harness
'   can call it
'
' INPUTS
'   Path
'     Full path of the CSV file
'
' RETURNS
'   "OK: ..." or "FAIL: <description> (<number>)"; malformed lines are
'   counted and the first five named
'
' BEHAVIOR
'   Reads the file line by line; each line ParseCsvLine accepts becomes a
'   BankCells row whose source is the file name and line number; a line
'   rejected with a problem is counted as skipped. Then replaces the
'   BankCells rows with the rows read
'
' ERROR POLICY
'   Contained: raises ERR_HOST internally when no figure is found; any
'   error closes the file, restores the application settings and is
'   returned as "FAIL: <description> (<number>)"
'
' DEPENDENCIES
'   BeginOperation, EndOperation, ParseCsvLine, NewRow, ListAdd,
'   ReplaceBankCells; VBA file statements
'
' NOTES
'   Called by tools/lo_regression.py as NSFR_Host_Main.ImportBankCsvFrom
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.ImportBankCsvFrom"

    Dim FileNumber              As Integer      'File number
    Dim FileOpen                As Boolean      'The file is open
    Dim LineText                As String       'One line
    Dim LineNumber              As Long         'Number of the line read
    Dim Cells()                 As Variant      'Imported rows
    Dim CellCount               As Long         'Number of imported rows
    Dim RowItem                 As Variant      'BankCells row
    Dim TemplateCode            As String       'Template of the line
    Dim RowCode                 As String       'Row code of the line
    Dim ColumnCode              As String       'Column code of the line
    Dim Value                   As Variant      'Amount of the line
    Dim Problem                 As String       'Why the line was rejected
    Dim Bad                     As Long         'Malformed lines
    Dim BadText                 As String       'First malformed lines
    Dim ErrorNumber             As Long         'Captured error number
    Dim ErrorDescription        As String       'Captured error description
    Dim RestoreNote             As String       'Settings EndOperation could not restore

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Contain every error in the returned text
        On Error GoTo ErrorHandler
    'Switch off screen updating, events and automatic calculation
        BeginOperation

'------------------------------------------------------------------------------
' READ THE FILE
'------------------------------------------------------------------------------
    'Open the file
        FileNumber = FreeFile
        Open Path For Input As #FileNumber
        FileOpen = True
    'Keep each accepted line as a BankCells row; count and name the malformed ones
        Do While Not EOF(FileNumber)
            Line Input #FileNumber, LineText
            LineNumber = LineNumber + 1
            If ParseCsvLine(LineText, TemplateCode, RowCode, ColumnCode, Value, Problem) Then
                RowItem = NewRow(BC_COLUMNS)
                RowItem(BC_TEMPLATE) = TemplateCode
                RowItem(BC_ROW) = RowCode
                RowItem(BC_COLUMN) = ColumnCode
                RowItem(BC_VALUE) = Value
                RowItem(BC_SOURCE) = Dir$(Path) & " line " & LineNumber
                ListAdd Cells, CellCount, RowItem
            ElseIf Len(Problem) > 0 Then
                Bad = Bad + 1
                If Bad <= 5 Then BadText = BadText & vbLf & "line " & LineNumber & ": " & Problem
            End If
        Loop
    'Close the file
        Close #FileNumber
        FileOpen = False

'------------------------------------------------------------------------------
' STORE THE FIGURES
'------------------------------------------------------------------------------
    'Fail when no figure was found
        If CellCount = 0 Then Err.Raise ERR_HOST, PROC_NAME, "No figures found in " & Path & BadText
    'Replace the BankCells rows
        ReplaceBankCells Cells, CellCount

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Report the count and the skipped lines
        ImportBankCsvFrom = "OK: " & CellCount & " bank figures imported from " & Path _
                            & IIf(Bad > 0, vbLf & Bad & " line(s) skipped:" & BadText, "")

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Restore the application settings and report any not restored
        ImportBankCsvFrom = ImportBankCsvFrom & EndOperation()
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error number
        ErrorNumber = Err.Number
    'Capture the error description
        ErrorDescription = Err.Description
    'Suppress cleanup errors
        On Error Resume Next
    'Close the file if it is still open, then restore the application settings
        If FileOpen Then Close #FileNumber
        RestoreNote = EndOperation()
    'Restore normal error handling
        On Error GoTo 0
    'Return the error instead of the summary
        ImportBankCsvFrom = "FAIL: " & ErrorDescription & " (" & ErrorNumber & ")" & RestoreNote

End Function

Private Function ReadPositions( _
    ByRef Positions() As Variant) As Long
'
'------------------------------------------------------------------------------
'                    READ THE POSITIONS AND THE DERIVATIVES
'------------------------------------------------------------------------------
' PURPOSE
'   The contract's positions and derivatives tables, as the engine's
'   position rows
'
' WHY THIS EXISTS
'   The workbook follows the contract's layout; NSFR_API_Run takes the
'   column order of NSFR_Core_Config, with each derivative input as a row
'   of its category
'
' INPUTS
'   Positions
'     Output (1 To rows, 1 To PC_COLUMNS): one row per position, then one
'     per derivative amount; one blank row when there is none
'
' RETURNS
'   The number of rows
'
' BEHAVIOR
'   Maps each position: record_id, description, category, amount,
'   currency and maturity_date; encumbrance_end_date when encumbered is
'   true (the text "true" when the date is blank, which the engine
'   rejects); source_record as the comment. Then gives each non-blank
'   amount of a netting set its own row: positive_fair_value as
'   DRV_FV_ASSET, negative_fair_value as DRV_FV_LIAB,
'   variation_margin_received as DRV_VM_RECEIVED and
'   variation_margin_posted as DRV_VM_POSTED, with the ID "<netting set>
'   <field>"
'
' ERROR POLICY
'   No handler: errors propagate to the caller. A value is copied as it is;
'   the engine validates it
'
' DEPENDENCIES
'   ReadTable; NSFR_Core_Util: NewRow, ListAdd, ListToMatrix, IsBlankValue,
'   TextOf
'
' NOTES
'   side, item_type, maturity_kind, counterparty_type and transaction_type
'   are not read: the prototype classifies by category only
'
' REFERENCE
'   CONTRACTS.md, positions and derivatives tables (contract 2.1.0)
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.ReadPositions"

    Dim Records()               As Variant      'Positions table
    Dim RecordRows              As Long         'Rows of Records
    Dim Sets()                  As Variant      'Derivatives table
    Dim SetRows                 As Long         'Rows of Sets
    Dim Items()                 As Variant      'Engine rows collected
    Dim ItemCount               As Long         'Number of engine rows
    Dim RowItem                 As Variant      'One engine row
    Dim RowIndex                As Long         'Row of a table
    Dim FieldIndex              As Long         'Amount field of a netting set, 1-4

'------------------------------------------------------------------------------
' READ THE TABLES
'------------------------------------------------------------------------------
    'Read the positions and the netting sets, blank rows skipped
        RecordRows = ReadTable("hdrPositions", PT_COLUMNS, Records, False)
        SetRows = ReadTable("hdrDerivatives", DT_COLUMNS, Sets, False)

'------------------------------------------------------------------------------
' MAP THE POSITIONS
'------------------------------------------------------------------------------
    'Copy the fields the engine uses into its column order
        For RowIndex = 1 To RecordRows
            RowItem = NewRow(PC_COLUMNS)
            RowItem(PC_ID) = Records(RowIndex, PT_RECORD_ID)
            RowItem(PC_DESCRIPTION) = Records(RowIndex, PT_DESCRIPTION)
            RowItem(PC_CATEGORY) = Records(RowIndex, PT_CATEGORY)
            RowItem(PC_AMOUNT) = Records(RowIndex, PT_AMOUNT)
            RowItem(PC_CURRENCY) = Records(RowIndex, PT_CURRENCY)
            RowItem(PC_MATURITY) = Records(RowIndex, PT_MATURITY_DATE)
            If LCase$(TextOf(Records(RowIndex, PT_ENCUMBERED))) = "true" Then
                If IsBlankValue(Records(RowIndex, PT_ENCUMBRANCE_END)) Then
                    RowItem(PC_ENCUMBERED) = "true"
                Else
                    RowItem(PC_ENCUMBERED) = Records(RowIndex, PT_ENCUMBRANCE_END)
                End If
            End If
            RowItem(PC_COMMENT) = Records(RowIndex, PT_SOURCE_RECORD)
            ListAdd Items, ItemCount, RowItem
        Next RowIndex

'------------------------------------------------------------------------------
' MAP THE DERIVATIVES
'------------------------------------------------------------------------------
    'Give each non-blank amount of a netting set a row of its derivative category
        For RowIndex = 1 To SetRows
            For FieldIndex = 1 To 4
                If Not IsBlankValue(Sets(RowIndex, DT_POSITIVE_FV + FieldIndex - 1)) Then
                    RowItem = NewRow(PC_COLUMNS)
                    RowItem(PC_ID) = TextOf(Sets(RowIndex, DT_NETTING_SET_ID)) & " " & _
                        Choose(FieldIndex, "positive_fair_value", "negative_fair_value", _
                        "variation_margin_received", "variation_margin_posted")
                    RowItem(PC_DESCRIPTION) = Sets(RowIndex, DT_DESCRIPTION)
                    RowItem(PC_CATEGORY) = Choose(FieldIndex, DRV_FV_ASSET, DRV_FV_LIAB, DRV_VM_RECEIVED, _
                        DRV_VM_POSTED)
                    RowItem(PC_AMOUNT) = Sets(RowIndex, DT_POSITIVE_FV + FieldIndex - 1)
                    RowItem(PC_CURRENCY) = Sets(RowIndex, DT_CURRENCY)
                    RowItem(PC_COMMENT) = Sets(RowIndex, DT_SOURCE_RECORD)
                    ListAdd Items, ItemCount, RowItem
                End If
            Next FieldIndex
        Next RowIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the rows, one blank row when there is none
        Positions = ListToMatrix(Items, ItemCount, PC_COLUMNS)
        ReadPositions = ItemCount

End Function

Private Sub ReportImport( _
    ByVal Outcome As String)
'
'------------------------------------------------------------------------------
'                        SHOW THE OUTCOME OF AN IMPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Show the outcome of an import
'
' INPUTS
'   Outcome
'     The text an import returned: "OK: ..." or "FAIL: ..."
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Show the summary with the next step, or the failure
        If Left$(Outcome, 3) = "OK:" Then
            MsgBox Mid$(Outcome, 5) & vbLf & vbLf & "Press Run benchmark to reconcile.", _
                   vbInformation, APP_TITLE
        Else
            MsgBox Outcome, vbExclamation, APP_TITLE
        End If

End Sub

Private Sub ReplaceBankCells( _
    ByRef Cells() As Variant, _
    ByVal CellCount As Long)
'
'------------------------------------------------------------------------------
'                           REPLACE THE BANK FIGURES
'------------------------------------------------------------------------------
' PURPOSE
'   Replace the rows of the BankCells table
'
' INPUTS
'   Cells
'     The imported rows, as a list
'
'   CellCount
'     Number of rows in Cells
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.ReplaceBankCells"

    Dim Header                  As Range        'Header cell of the table

'------------------------------------------------------------------------------
' REPLACE THE ROWS
'------------------------------------------------------------------------------
    'Clear the table, then write the rows below its header
        Set Header = NamedCell("hdrBankCells")
        ClearBelow Header, BC_COLUMNS
        Header.Offset(1, 0).Resize(CellCount, BC_COLUMNS).Value = ListToMatrix(Cells, CellCount, BC_COLUMNS)

End Sub

Private Sub SheetValues( _
    ByVal Sheet As Worksheet, _
    ByRef Values() As Variant)
'
'------------------------------------------------------------------------------
'                          READ THE VALUES OF A SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Values of a sheet from A1 to the end of its used range, as a 1-based
'   2-D array (at least 1 x 1)
'
' INPUTS
'   Sheet
'     The sheet to read
'
'   Values
'     Output: its values
'
' NOTES
'   The range read is at least A1:B2, so Range.Value always returns an
'   array
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.SheetValues"

    Dim LastRow                 As Long         'Last row read
    Dim LastColumn              As Long         'Last column read
    Dim Block                   As Variant      'Range values

'------------------------------------------------------------------------------
' LOCATE THE RANGE
'------------------------------------------------------------------------------
    'Find the end of the used range, at least row 2 and column 2
        LastRow = Sheet.UsedRange.Row + Sheet.UsedRange.Rows.Count - 1
        LastColumn = Sheet.UsedRange.Column + Sheet.UsedRange.Columns.Count - 1
        If LastRow < 2 Then LastRow = 2
        If LastColumn < 2 Then LastColumn = 2

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read the values from A1
        Block = Sheet.Range(Sheet.Cells(1, 1), Sheet.Cells(LastRow, LastColumn)).Value
        Values = Block

End Sub

'
'------------------------------------------------------------------------------
'
'                                   READING
'
'------------------------------------------------------------------------------
'

Private Function NamedCell( _
    ByVal NameText As String) As Range
'
'------------------------------------------------------------------------------
'                       FIND THE CELL OF A WORKBOOK NAME
'------------------------------------------------------------------------------
' PURPOSE
'   The cell a workbook name refers to
'
' INPUTS
'   NameText
'     The workbook name
'
' ERROR POLICY
'   Raises ERR_HOST naming the missing name
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.NamedCell"

    Dim Item                    As Name         'A workbook name
    Dim Found                   As Range        'Referenced cell

'------------------------------------------------------------------------------
' FIND THE CELL
'------------------------------------------------------------------------------
    'Look the name up among the workbook names, so that a missing name raises nothing here
        For Each Item In ThisWorkbook.Names
            If StrComp(Item.Name, NameText, vbTextCompare) = 0 Then
                Set Found = Item.RefersToRange
                Exit For
            End If
        Next Item
    'Fail on a missing name
        If Found Is Nothing Then
            Err.Raise ERR_HOST, PROC_NAME, _
                "Workbook name '" & NameText & "' is missing: rebuild the template."
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the cell
        Set NamedCell = Found

End Function

Private Function ReadTable( _
    ByVal HeaderName As String, _
    ByVal Columns As Long, _
    ByRef Data() As Variant, _
    ByVal StopAtBlank As Boolean) As Long
'
'------------------------------------------------------------------------------
'                           READ THE ROWS OF A TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Rows of the table below a header cell
'
' WHY THIS EXISTS
'   The input tables have no fixed length; Params stacks several tables on
'   one sheet, separated by blank rows
'
' INPUTS
'   HeaderName
'     Workbook name of the header cell (first column)
'
'   Columns
'     Number of columns of the table
'
'   Data
'     Output: the rows kept
'
'   StopAtBlank
'     True: the table ends at its first entirely blank row (Params, where
'     tables are stacked). False: blank rows are dropped and reading goes on
'     to the end of the used range
'
' RETURNS
'   Row count; Data (1 To Max(count,1), 1 To Columns)
'
' BEHAVIOR
'   Reads the block from the row below the header to the last used row of
'   the sheet, finds the rows that belong to the table, then copies the
'   rows that are not entirely blank
'
' ERROR POLICY
'   No handler: NamedCell raises ERR_HOST for a missing name; other errors
'   propagate
'
' DEPENDENCIES
'   NamedCell, IsBlankValue
'
' NOTES
'   None
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.ReadTable"

    Dim Header                  As Range        'Header cell (first column)
    Dim Sheet                   As Worksheet    'Table sheet
    Dim LastRow                 As Long         'Last used row of the sheet
    Dim Block                   As Variant      'Raw values
    Dim Count                   As Long         'Rows kept
    Dim LastUsed                As Long         'Last row of Block that belongs to the table
    Dim Blank                   As Boolean      'Row entirely blank
    Dim RowIndex                As Long         'Row of Block
    Dim ColumnIndex             As Long         'Column of Block

'------------------------------------------------------------------------------
' LOCATE THE TABLE
'------------------------------------------------------------------------------
    'Find the header and the last used row of its sheet
        Set Header = NamedCell(HeaderName)
        Set Sheet = Header.Worksheet
        LastRow = Sheet.UsedRange.Row + Sheet.UsedRange.Rows.Count - 1
    'Return an empty table when nothing is below the header
        ReDim Data(1 To 1, 1 To Columns)
        If LastRow <= Header.Row Then Exit Function

'------------------------------------------------------------------------------
' READ THE BLOCK
'------------------------------------------------------------------------------
    'Read the values below the header
        Block = Sheet.Range(Header.Offset(1, 0), Sheet.Cells(LastRow, Header.Column + Columns - 1)).Value
        If Not IsArray(Block) Then
            Exit Function
        End If

'------------------------------------------------------------------------------
' COUNT THE ROWS
'------------------------------------------------------------------------------
    'Count the non-blank rows up to the end of the table
        For RowIndex = 1 To UBound(Block, 1)
            Blank = True
            For ColumnIndex = 1 To Columns
                If Not IsBlankValue(Block(RowIndex, ColumnIndex)) Then
                    Blank = False
                    Exit For
                End If
            Next ColumnIndex
            If Blank And StopAtBlank Then
                LastUsed = RowIndex - 1
                Exit For
            End If
            If Not Blank Then Count = Count + 1
            LastUsed = RowIndex
        Next RowIndex
        If Count = 0 Then Exit Function

'------------------------------------------------------------------------------
' COPY THE ROWS
'------------------------------------------------------------------------------
    'Copy the non-blank rows of the table
        ReDim Data(1 To Count, 1 To Columns)
        Count = 0
        For RowIndex = 1 To LastUsed
            Blank = True
            For ColumnIndex = 1 To Columns
                If Not IsBlankValue(Block(RowIndex, ColumnIndex)) Then
                    Blank = False
                    Exit For
                End If
            Next ColumnIndex
            If Not Blank Then
                Count = Count + 1
                For ColumnIndex = 1 To Columns
                    Data(Count, ColumnIndex) = Block(RowIndex, ColumnIndex)
                Next ColumnIndex
            End If
        Next RowIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the row count
        ReadTable = Count

End Function

'
'------------------------------------------------------------------------------
'
'                                   WRITING
'
'------------------------------------------------------------------------------
'

Private Sub ClearOutputSheets()

'
'------------------------------------------------------------------------------
'                            EMPTY THE OUTPUT AREAS
'------------------------------------------------------------------------------
' PURPOSE
'   Empty the output areas of every output sheet
'
' BEHAVIOR
'   Clears the PositionCalc, Reconciliation and Checks tables, the C 84.00
'   lines of Results and the rows of C80 and C81, each from three columns
'   left of its value anchor, and the value areas of Results and
'   Reconciliation, then writes the "no results yet" texts
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CLEAR THE TABLES
'------------------------------------------------------------------------------
    'Clear the rows below the output headers
        ClearBelow NamedCell("hdrPositionCalc"), PO_COLUMNS
        ClearBelow NamedCell("hdrRecon"), RL_COLUMNS
        ClearBelow NamedCell("hdrChecks"), DG_COLUMNS
    'Clear the C 84.00 lines and the replica rows, labels included
        ClearBelow NamedCell("resSummaryValues").Offset(-1, -3), 7
        ClearBelow NamedCell("rsfValues").Offset(-1, -3), 16
        ClearBelow NamedCell("asfValues").Offset(-1, -3), 13

'------------------------------------------------------------------------------
' CLEAR THE VALUE AREAS
'------------------------------------------------------------------------------
    'Clear the headline of Results and the attribution
        NamedCell("resValues").ClearContents
        NamedCell("recHeadline").ClearContents
    'Say that there are no results yet
        NamedCell("recStatus").Value = "No reconciliation yet: enter or import bank figures on BankCells, then run."
        NamedCell("resRunInfo").Value = "No results yet: press Run benchmark."

End Sub

Private Function BookPath( _
    ByVal Book As Workbook) As String
'
'------------------------------------------------------------------------------
'                           FULL PATH OF A WORKBOOK
'------------------------------------------------------------------------------
' PURPOSE
'   The full path of a workbook, built from its folder and its name
'
' NOTES
'   Not FullName: LibreOffice Basic, which runs the regression, returns
'   only the file name there. For a saved workbook in Excel both agree
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Join the folder and the name
        BookPath = Book.Path & Application.PathSeparator & Book.Name

End Function

Private Function WithSheet( _
    ByVal SheetName As String) As Worksheet
'
'------------------------------------------------------------------------------
'                             GET AN OUTPUT SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   An output sheet of this workbook
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sheet of that name
        Set WithSheet = ThisWorkbook.Worksheets(SheetName)

End Function

Private Sub ClearBelow( _
    ByVal Header As Range, _
    ByVal Columns As Long)
'
'------------------------------------------------------------------------------
'                        CLEAR A TABLE BELOW ITS HEADER
'------------------------------------------------------------------------------
' PURPOSE
'   Clear the contents of a table below its header
'
' NOTES
'   Clears down to the last used row of the sheet, so no stale row of an
'   earlier, longer run is left
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.ClearBelow"

    Dim Sheet                   As Worksheet    'Sheet of the table
    Dim LastRow                 As Long         'Last used row of the sheet

'------------------------------------------------------------------------------
' CLEAR
'------------------------------------------------------------------------------
    'Find the last used row of the sheet
        Set Sheet = Header.Worksheet
        LastRow = Sheet.UsedRange.Row + Sheet.UsedRange.Rows.Count - 1
    'Clear every row from below the header to the last used row
        If LastRow > Header.Row Then
            Sheet.Range(Header.Offset(1, 0), Sheet.Cells(LastRow, Header.Column + Columns - 1)).ClearContents
        End If

End Sub

Private Sub WriteBlock( _
    ByVal SheetName As String, _
    ByVal HeaderName As String, _
    ByVal Block As Variant, _
    ByVal Rows As Long, _
    ByVal Columns As Long)
'
'------------------------------------------------------------------------------
'                         WRITE A BLOCK BELOW A HEADER
'------------------------------------------------------------------------------
' PURPOSE
'   Write a 2-D array below a table header
'
' INPUTS
'   Rows, Columns
'     Size of Block; nothing is written when Rows is below 1
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.WriteBlock"

    Dim Header                  As Range        'Header cell of the table

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Skip an empty block
        If Rows < 1 Then Exit Sub
    'Write the block below the header
        Set Header = NamedCell(HeaderName)
        WithSheet(SheetName).Range(Header.Offset(1, 0), Header.Offset(Rows, Columns - 1)).Value = Block

End Sub

Private Sub WriteResults( _
    ByVal Status As String, _
    ByVal RunClass As String, _
    ByRef Totals() As Variant, _
    ByRef Counts() As Long, _
    ByRef Summary() As Variant, _
    ByRef SummaryOut() As Variant, _
    ByVal SummaryRows As Long, _
    ByVal DiagCount As Long, _
    ByRef Diag() As Variant)
'
'------------------------------------------------------------------------------
'                           WRITE THE RESULTS SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Headline cells and the C 84.00 values of Results
'
' WHY THIS EXISTS
'   Results is the first sheet the user reads after a run
'
' INPUTS
'   Status, RunClass
'     Run status and class from NSFR_API_Run
'
'   Totals
'     ASF, RSF and NSFR
'
'   Counts
'     Accepted and rejected positions, overrides and derivative rows not
'     booked
'
'   Summary, SummaryOut, SummaryRows
'     The C 84.00 summary map, its values and their row count
'
'   DiagCount, Diag
'     The diagnostics, counted by severity in the run information
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes the ten headline values; the totals only when the status is
'   VALID, WITHHELD otherwise. Writes the row, ID and item of each C 84.00
'   line from resSummaryValues on, as text, and its values only when VALID,
'   then the run information line with the time and the diagnostic counts
'
' ERROR POLICY
'   No handler: errors propagate to the caller
'
' DEPENDENCIES
'   WithSheet, NamedCell, CountSeverity
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.WriteResults"

    Dim Sheet                   As Worksheet    'Results sheet
    Dim Values(1 To 10, 1 To 1) As Variant      'Headline column
    Dim SummaryBlock()          As Variant      'C 84.00 values
    Dim Labels()                As Variant      'C 84.00 row, ID and item
    Dim Anchor                  As Range        'First value cell of C 84.00
    Dim RowIndex                As Long         'Row of SummaryOut
    Dim ColumnIndex             As Long         'Column of SummaryOut

'------------------------------------------------------------------------------
' WRITE THE HEADLINE
'------------------------------------------------------------------------------
    'Status, class, as-of date and reporting entity
        Set Sheet = WithSheet(SH_RESULTS)
        Values(1, 1) = Status
        Values(2, 1) = RunClass
        Values(3, 1) = NamedCell("as_of_date").Value
        Values(4, 1) = NamedCell("reporting_entity_id").Value
    'Totals only for a valid run
        If Status = STATUS_VALID Then
            Values(5, 1) = Totals(1)
            Values(6, 1) = Totals(2)
            Values(7, 1) = Totals(3)
        Else
            Values(5, 1) = "WITHHELD"
            Values(6, 1) = "WITHHELD"
            Values(7, 1) = "WITHHELD"
        End If
    'Position and derivative row counts
        If UBound(Counts) >= 4 Then
            Values(8, 1) = Counts(1)
            Values(9, 1) = Counts(2)
            Values(10, 1) = Counts(4)
        End If
        NamedCell("resValues").Value = Values

'------------------------------------------------------------------------------
' WRITE THE C 84.00 VALUES
'------------------------------------------------------------------------------
    'Write the row, ID and item of each line, the codes as text
        Set Anchor = NamedCell("resSummaryValues")
        If SummaryRows > 0 Then
            ReDim Labels(1 To SummaryRows, 1 To 3)
            For RowIndex = 1 To SummaryRows
                Labels(RowIndex, 1) = TextOf(Summary(RowIndex, SC_ROW))
                Labels(RowIndex, 2) = TextOf(Summary(RowIndex, SC_ID))
                Labels(RowIndex, 3) = Summary(RowIndex, SC_ITEM)
            Next RowIndex
            Anchor.Offset(0, -3).Resize(SummaryRows, 2).NumberFormat = "@"
            Anchor.Offset(0, -3).Resize(SummaryRows, 3).Value = Labels
        End If
    'Copy the four value columns of a valid run
        If Status = STATUS_VALID And SummaryRows > 0 Then
            ReDim SummaryBlock(1 To SummaryRows, 1 To 4)
            For RowIndex = 1 To SummaryRows
                For ColumnIndex = 1 To 4
                    SummaryBlock(RowIndex, ColumnIndex) = SummaryOut(RowIndex, ColumnIndex)
                Next ColumnIndex
            Next RowIndex
            Anchor.Resize(SummaryRows, 4).Value = SummaryBlock
        End If

'------------------------------------------------------------------------------
' WRITE THE RUN INFORMATION
'------------------------------------------------------------------------------
    'Time, status, class and diagnostic counts
        NamedCell("resRunInfo").Value = "Run " & Format$(Now, "yyyy-mm-dd hh:nn") & ": " & Status _
                                        & ", " & RunClass & "; " _
                                        & CountSeverity(Diag, DiagCount, SEV_ERROR) & " error(s), " _
                                        & CountSeverity(Diag, DiagCount, SEV_WARNING) & " warning(s) on Checks."

End Sub

Private Sub WriteTemplates( _
    ByRef Factors() As Variant, _
    ByVal FactorRows As Long, _
    ByRef RowAmounts() As Variant, _
    ByRef RowStable() As Variant, _
    ByVal WithFigures As Boolean)
'
'------------------------------------------------------------------------------
'                        FILL THE C80 AND C81 REPLICAS
'------------------------------------------------------------------------------
' PURPOSE
'   Fill the C80 and C81 replicas: row, ID and item of each row of the
'   template, amounts, regulatory and applied factors (effective where the
'   cell holds an amount) and stable funding
'
' WHY THIS EXISTS
'   The replicas show the benchmark in the layout of the reporting
'   templates
'
' INPUTS
'   Factors, FactorRows
'     The factor table and its row count
'
'   RowAmounts, RowStable
'     Benchmark amount and stable funding per factor row and bucket
'
'   WithFigures
'     False writes the factors only (totals withheld)
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For C80 (4 buckets) then C81 (3 buckets), and for each row of the
'   template in factor table order: writes its row code and ID as text,
'   its item indented by its depth, the regulatory and applied
'   factors; with figures, also the amounts of the amount cells, the
'   effective factor where the amount is not zero (not for aggregate rows)
'   and the row's stable funding
'
' ERROR POLICY
'   No handler: errors propagate to the caller
'
' DEPENDENCIES
'   NamedCell, FactorValue, HasBucket, TextOf
'
' NOTES
'   rsfValues and asfValues name the first value cell; the row, ID and
'   item sit in the three columns to its left
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.WriteTemplates"

    Dim Area                    As Range        'First value cell of the replica
    Dim Labels()                As Variant      'Row, ID and item written
    Dim Block()                 As Variant      'Values written
    Dim RowCount                As Long         'Rows of the template
    Dim TemplateCode            As String       'Template of the replica
    Dim Buckets                 As Long         'Amount buckets of the template
    Dim FactorRow               As Long         'Row of the factor table
    Dim Stable                  As Variant      'Row stable funding
    Dim Present                 As Boolean      'Factor present for the bucket
    Dim Factor                  As Variant      'One factor
    Dim TemplateIndex           As Long         '1 for C80, 2 for C81
    Dim RowIndex                As Long         'Row of the replica, from 1
    Dim BucketIndex             As Long         'Amount bucket

'------------------------------------------------------------------------------
' FILL THE REPLICAS
'------------------------------------------------------------------------------
    'Fill each replica with the rows of its template, in factor table order
        For TemplateIndex = 1 To 2
            If TemplateIndex = 1 Then
                Set Area = NamedCell("rsfValues")
                TemplateCode = TEMPLATE_RSF
                Buckets = 4
            Else
                Set Area = NamedCell("asfValues")
                TemplateCode = TEMPLATE_ASF
                Buckets = 3
            End If
            'Count the rows of the template
            RowCount = 0
            For FactorRow = 1 To FactorRows
                If TextOf(Factors(FactorRow, FC_TEMPLATE)) = TemplateCode Then RowCount = RowCount + 1
            Next FactorRow
            If RowCount > 0 Then
                ReDim Labels(1 To RowCount, 1 To 3)
                ReDim Block(1 To RowCount, 1 To 3 * Buckets + 1)
                RowIndex = 0
                For FactorRow = 1 To FactorRows
                    If TextOf(Factors(FactorRow, FC_TEMPLATE)) = TemplateCode Then
                        RowIndex = RowIndex + 1
                        'Label the row, its item indented by its depth
                        Labels(RowIndex, 1) = TextOf(Factors(FactorRow, FC_ROW))
                        Labels(RowIndex, 2) = TextOf(Factors(FactorRow, FC_ID))
                        Labels(RowIndex, 3) = Space$(3 * (Len(Labels(RowIndex, 2)) - _
                            Len(Replace(Labels(RowIndex, 2), ".", "")))) & TextOf(Factors(FactorRow, FC_ITEM))
                        Stable = CDec(0)
                        For BucketIndex = 1 To Buckets
                            Factor = FactorValue(Factors, FactorRow, FC_REG, BucketIndex, Present)
                            If Present Then Block(RowIndex, Buckets + BucketIndex) = Factor
                            Factor = FactorValue(Factors, FactorRow, FC_APPLIED, BucketIndex, Present)
                            If Present Then Block(RowIndex, 2 * Buckets + BucketIndex) = Factor
                            If WithFigures Then
                                If HasBucket(TextOf(Factors(FactorRow, FC_AMOUNT_CELLS)), BucketIndex) Then
                                    Block(RowIndex, BucketIndex) = RowAmounts(FactorRow, BucketIndex)
                                End If
                                If RowAmounts(FactorRow, BucketIndex) <> 0 _
                                   And TextOf(Factors(FactorRow, FC_KIND)) <> KIND_AGG Then
                                    Block(RowIndex, 2 * Buckets + BucketIndex) = _
                                        RowStable(FactorRow, BucketIndex) / RowAmounts(FactorRow, BucketIndex)
                                End If
                                Stable = Stable + RowStable(FactorRow, BucketIndex)
                            End If
                        Next BucketIndex
                        If WithFigures Then Block(RowIndex, 3 * Buckets + 1) = Stable
                    End If
                Next FactorRow
                'Write the codes as text, then the items and the values
                Area.Offset(0, -3).Resize(RowCount, 2).NumberFormat = "@"
                Area.Offset(0, -3).Resize(RowCount, 3).Value = Labels
                Area.Resize(RowCount, 3 * Buckets + 1).Value = Block
            End If
        Next TemplateIndex

End Sub

Private Sub WriteReconciliation( _
    ByVal Lines As Variant, _
    ByVal LineCount As Long, _
    ByVal Headline As Variant)
'
'------------------------------------------------------------------------------
'                        WRITE THE RECONCILIATION SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Attribution block and lines of Reconciliation
'
' INPUTS
'   Lines, LineCount
'     The reconciliation lines and their count
'
'   Headline
'     The attribution block
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.WriteReconciliation"

    Dim Sheet                   As Worksheet    'Reconciliation sheet

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Write the attribution and the status line
        Set Sheet = WithSheet(SH_RECON)
        NamedCell("recHeadline").Value = Headline
        NamedCell("recStatus").Value = "Reconciliation " & Format$(Now, "yyyy-mm-dd hh:nn") & ": " _
                                       & LineCount & " line(s); filter Result for DIFF and MISSING."
    'Write the lines
        If LineCount > 0 Then WriteBlock SH_RECON, "hdrRecon", Lines, LineCount, RL_COLUMNS

End Sub

'
'------------------------------------------------------------------------------
'
'                              APPLICATION STATE
'
'------------------------------------------------------------------------------
'

Public Function SetRestoreFault( _
    ByVal SettingName As String) As String
'
'------------------------------------------------------------------------------
'                   MAKE THE NEXT RESTORE OF A SETTING FAIL
'------------------------------------------------------------------------------
' PURPOSE
'   Make the next restore of one application setting fail, or clear that
'   fault
'
' WHY THIS EXISTS
'   Excel does not refuse a restore on demand, so the host evidence of a
'   failed restore (VBA_HOUSE_STYLE.md, operation and cleanup) needs a fault
'   that the operations report like a real one
'
' INPUTS
'   SettingName
'     Calculation, EnableEvents, ScreenUpdating or recalculation, as
'     EndOperation names them; an empty text clears the fault
'
' RETURNS
'   "OK: the next restore of <setting> fails" or "OK: no restore fault";
'   "FAIL: unknown setting '<name>'" for any other name, which leaves the
'   fault as it was
'
' BEHAVIOR
'   Sets the fault that RestoreSetting raises once, at the next restore of
'   that setting by any operation, and then clears
'
' ERROR POLICY
'   Raises nothing: an unknown name is returned as a failure
'
' DEPENDENCIES
'   RestoreSetting
'
' NOTES
'   No button calls it: tools/host/Test-NSFR-Operation.ps1 and
'   prototype/tools/lo_regression.py do. A failed restore leaves the setting
'   as the operation set it, and the operation's result names it
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.SetRestoreFault"

    Dim Setting                 As Long         'Setting of the name; 0 for none or unknown

'------------------------------------------------------------------------------
' FIND THE SETTING
'------------------------------------------------------------------------------
    'Take the setting of the name EndOperation reports
        Select Case SettingName
            Case "Calculation"
                Setting = RS_CALCULATION
            Case "EnableEvents"
                Setting = RS_EVENTS
            Case "ScreenUpdating"
                Setting = RS_SCREEN
            Case "recalculation"
                Setting = RS_RECALCULATE
            Case Else
                Setting = 0
        End Select

'------------------------------------------------------------------------------
' SET THE FAULT
'------------------------------------------------------------------------------
    'Set the fault, or clear it for an empty name
        If Setting > 0 Then
            mRestoreFault = Setting
            SetRestoreFault = "OK: the next restore of " & SettingName & " fails"
        ElseIf Len(SettingName) = 0 Then
            mRestoreFault = 0
            SetRestoreFault = "OK: no restore fault"
        Else
            SetRestoreFault = "FAIL: unknown setting '" & SettingName & "'"
        End If

End Function

Private Sub BeginOperation()

'
'------------------------------------------------------------------------------
'                      SWITCH OFF SCREEN AND CALCULATION
'------------------------------------------------------------------------------
' PURPOSE
'   Capture and switch off screen updating, events and automatic
'   calculation
'
' NOTES
'   EndOperation restores the captured settings
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CAPTURE THE SETTINGS
'------------------------------------------------------------------------------
    'Keep the current settings for EndOperation
        mSavedScreen = Application.ScreenUpdating
        mSavedEvents = Application.EnableEvents
        mSavedCalc = Application.Calculation
        mStateCaptured = True

'------------------------------------------------------------------------------
' SWITCH OFF
'------------------------------------------------------------------------------
    'Switch off screen updating, events and automatic calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual

End Sub

Private Function EndOperation() As String

'
'------------------------------------------------------------------------------
'                        RESTORE SCREEN AND CALCULATION
'------------------------------------------------------------------------------
' PURPOSE
'   Restore the captured settings, each independently, and recalculate
'
' RETURNS
'   An empty text when every setting is restored; otherwise
'   " | settings not restored: " and the settings that failed, for the
'   caller to append to its result
'
' ERROR POLICY
'   Contained: RestoreSetting attempts each restore even if another fails
'   and reports a failure instead of raising; does nothing when no settings
'   are captured
'
' DEPENDENCIES
'   RestoreSetting
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Failed                  As String       'Settings not restored, comma-led

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'Do nothing unless BeginOperation captured the settings
        If Not mStateCaptured Then Exit Function
    'Attempt each restore even if another fails, then recalculate
        If Not RestoreSetting(RS_CALCULATION) Then Failed = Failed & ", Calculation"
        If Not RestoreSetting(RS_EVENTS) Then Failed = Failed & ", EnableEvents"
        If Not RestoreSetting(RS_SCREEN) Then Failed = Failed & ", ScreenUpdating"
        If Not RestoreSetting(RS_RECALCULATE) Then Failed = Failed & ", recalculation"
    'Mark the settings as restored
        mStateCaptured = False

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Name the settings that failed
        If Len(Failed) > 0 Then EndOperation = " | settings not restored: " & Mid$(Failed, 3)

End Function

Private Function RestoreSetting( _
    ByVal Setting As Long) As Boolean
'
'------------------------------------------------------------------------------
'                       RESTORE ONE APPLICATION SETTING
'------------------------------------------------------------------------------
' PURPOSE
'   Restore one captured setting, or recalculate
'
' WHY THIS EXISTS
'   Each restore needs its own handler, so that one failure neither stops
'   the others nor needs On Error Resume Next outside an error handler
'
' INPUTS
'   Setting
'     RS_CALCULATION, RS_EVENTS, RS_SCREEN or RS_RECALCULATE
'
' RETURNS
'   True when the setting is restored
'
' BEHAVIOR
'   Writes the value BeginOperation captured, or recalculates. Fails
'   instead, once, when SetRestoreFault named the setting
'
' ERROR POLICY
'   Contained: a failure returns False for EndOperation to report
'
' DEPENDENCIES
'   The settings captured by BeginOperation; the restore fault of
'   SetRestoreFault
'
' NOTES
'   The fault is cleared when it fails a restore, so it never reaches a
'   later operation
'
' UPDATED
'   2026-12-11
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Host_Main.RestoreSetting"

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Contain a failed restore
        On Error GoTo ErrorHandler

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'Fail once on the setting SetRestoreFault named, for the host evidence
        If Setting = mRestoreFault Then
            mRestoreFault = 0
            Err.Raise ERR_HOST, PROC_NAME, "Restore fault set by SetRestoreFault"
        End If
    'Restore the setting named by the caller
        Select Case Setting
            Case RS_CALCULATION
                Application.Calculation = mSavedCalc
            Case RS_EVENTS
                Application.EnableEvents = mSavedEvents
            Case RS_SCREEN
                Application.ScreenUpdating = mSavedScreen
            Case RS_RECALCULATE
                Application.Calculate
            Case Else
                Err.Raise ERR_HOST, PROC_NAME, "Unknown setting " & Setting
        End Select

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Report the restore
        RestoreSetting = True
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
ErrorHandler:
    'Report the failed restore
        RestoreSetting = False

End Function
