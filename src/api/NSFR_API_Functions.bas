Attribute VB_Name = "NSFR_API_Functions"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: NSFR_API_Functions
'------------------------------------------------------------------------------
' PURPOSE
'   The prototype's calculation entry point, NSFR_API_Run: validates the
'   request (profile, reporting date, Params tables, bank settings), runs
'   the benchmark on the positions and reconciles the bank's figures
'
' WHY THIS EXISTS
'   The host calls one function for a whole run, with a typed request and a
'   typed result; the core modules work on arrays only
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - NSFR_API_Run: validation, benchmark and reconciliation of one
'       request
'     - ValidateCategories: the checks of the category table
'
' ERROR POLICY
'   No On Error. An invalid request returns STOPPED with diagnostics; an
'   invalid position returns INVALID and withholds the benchmark totals.
'   Unexpected runtime errors propagate to the host
'
' DEPENDENCIES
'   CRunRequest, CRunResult, NSFR_Core_Config, NSFR_Core_Util,
'   NSFR_Core_Engine, NSFR_Core_Reconcile
'
' NOTES
'   Excel VBA7, 64-bit; no references beyond the defaults
'
' PUBLIC SURFACE
'   NSFR_API_Run takes a CRunRequest and returns a CRunResult (#135,
'   ADR-014). The tables in the request are 1-based 2-D arrays in the
'   column order of NSFR_Core_Config
'
' STATE OWNERSHIP
'   None: no module state, no workbook access. The request is read only:
'   its arrays are copied into a run-local snapshot
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------


'
'------------------------------------------------------------------------------
'
'                                     RUN
'
'------------------------------------------------------------------------------
'

Public Function NSFR_API_Run(ByVal Request As CRunRequest) As CRunResult

'
'------------------------------------------------------------------------------
'                VALIDATE, CALCULATE AND RECONCILE ONE REQUEST
'------------------------------------------------------------------------------
' PURPOSE
'   Validates, calculates and reconciles one request
'
' WHY THIS EXISTS
'   The host and the regression run call one entry point for a whole run
'
' INPUTS
'   Request
'     The run: ProfileId (must be PROFILE_ID, eu-crr-standard), AsOfDate
'     (an Excel date or yyyy-mm-dd text), the factor table, the category
'     table and the summary map of Params, the positions and the bank's
'     figures (each may hold no rows), with their row counts, and the bank
'     settings: bank_amount_unit (units, thousands or millions, required
'     with bank figures) and tolerances of 0 or more
'
' RETURNS
'   A CRunResult. Status is VALID, NO POSITIONS, INVALID: ... or
'   STOPPED: ...; the totals are Empty unless VALID; WhatIf and RunClass
'   say whether an applied factor differs from the regulatory one or a
'   position overrides its factor; the row, position and summary outputs
'   are those of CalculateBenchmark and ComputeSummary; the bank lines and
'   headline are those of ReconcileBank, left Empty when no bank figure is
'   usable; Diagnostics lists every diagnostic of the run
'
' BEHAVIOR
'   Steps:
'     - copies the request's arrays into a run-local snapshot
'     - validates the profile, the reporting date, the Params tables and
'       the bank settings; any error stops the run (STOPPED)
'     - without positions, returns NO POSITIONS with empty outputs
'     - otherwise calculates the benchmark; a rejected position or a zero
'       RSF gives INVALID and empty benchmark outputs
'     - sets the counts, and WHAT-IF when an applied factor differs from
'       the regulatory one or a position overrides its factor
'     - reconciles the bank's figures when there are any
'     - returns every output in a new CRunResult
'
' ERROR POLICY
'   No On Error. Request and position problems are reported as
'   diagnostics and in the status; unexpected runtime errors propagate
'
' DEPENDENCIES
'   CRunRequest, CRunResult. NSFR_Core_Util: AddDiagnostic, DateOf,
'   NumberOf. NSFR_Core_Engine: ValidateFactorTable, CalculateBenchmark,
'   ComputeSummary. NSFR_Core_Reconcile: ReconcileBank.
'   ValidateCategories, NewResult
'
' NOTES
'   The outputs of the calculation are those of CalculateBenchmark and
'   ReconcileBank. Before #135 the request and the outputs were 2-D arrays
'   and ByRef arguments; the calculation is unchanged
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_API_Functions.NSFR_API_Run"

    Dim Factors()               As Variant      'Snapshot: factor table
    Dim FactorRows              As Long         'Rows of Factors
    Dim Categories()            As Variant      'Snapshot: category table
    Dim CategoryRows            As Long         'Rows of Categories
    Dim Summary()               As Variant      'Snapshot: summary map
    Dim SummaryRows             As Long         'Rows of Summary
    Dim Positions()             As Variant      'Snapshot: positions
    Dim PositionRows            As Long         'Rows of Positions
    Dim BankCells()             As Variant      'Snapshot: bank figures
    Dim BankRows                As Long         'Rows of BankCells
    Dim BankSettings(1 To 4)    As Variant      'Snapshot: bank amount unit and tolerances
    Dim RowAmounts()            As Variant      'Benchmark amount per row and bucket
    Dim RowStable()             As Variant      'Benchmark stable funding per row and bucket
    Dim PositionOut()           As Variant      'PositionCalc rows
    Dim SummaryOut()            As Variant      'C 84.00 values
    Dim Totals()                As Variant      'ASF, RSF, NSFR of the benchmark
    Dim Counts()                As Long         'Accepted, rejected, overrides, unbooked derivative rows
    Dim RunClass                As String       'REFERENCE or WHAT-IF
    Dim Lines                   As Variant      'Reconciliation lines
    Dim LineCount               As Long         'Number of reconciliation lines
    Dim Headline                As Variant      'Attribution
    Dim HasBankFigures          As Boolean      'A bank figure is usable
    Dim Diag()                  As Variant      'Diagnostics list
    Dim DiagCount               As Long         'Number of diagnostics
    Dim ReportingDate           As Date         'As-of date
    Dim Valid                   As Boolean      'Conversion outcome
    Dim Errors                  As Long         'Request errors
    Dim WhatIfCount             As Long         'Applied factors differing from the regulatory ones
    Dim Accepted                As Long         'Positions accepted
    Dim Rejected                As Long         'Positions rejected
    Dim Unbooked                As Long         'Derivative rows not booked
    Dim Overrides               As Long         'Positions with a factor override
    Dim Settings(1 To 4)        As Variant      'Bank settings, converted
    Dim TotalAmt()              As Variant      'Benchmark amount per row
    Dim TotalVal()              As Variant      'Benchmark stable funding per row
    Dim TotalAsf                As Variant      'Benchmark ASF
    Dim TotalRsf                As Variant      'Benchmark RSF
    Dim Status                  As String       'Run status
    Dim HasBenchmark            As Boolean      'Benchmark totals usable
    Dim LoopIndex               As Long         'Bank setting, then row of the factor table
    Dim BucketIndex             As Long         'Maturity bucket
    Dim AmountSum               As Variant      'Sum of the absolute amounts, for the range check
    Dim Value                   As Variant      'One amount or bank figure
    Dim Scaling                 As Long         'BANK_CELL_* of a bank cell
    Dim InRange                 As Boolean      'The ratio is within the Decimal range

'------------------------------------------------------------------------------
' COPY THE REQUEST
'------------------------------------------------------------------------------
    'Copy the Params tables into the run-local snapshot
        Factors = Request.FactorTable
        FactorRows = Request.FactorRows
        Categories = Request.CategoryTable
        CategoryRows = Request.CategoryRows
        Summary = Request.SummaryMap
        SummaryRows = Request.SummaryRows
    'Copy the positions and the bank figures
        Positions = Request.Positions
        PositionRows = Request.PositionRows
        BankCells = Request.BankCells
        BankRows = Request.BankCellRows
    'Copy the amount scale and the tolerances
        BankSettings(1) = Request.BankAmountUnit
        BankSettings(2) = Request.BankAbsTolerance
        BankSettings(3) = Request.BankRelTolerance
        BankSettings(4) = Request.BankFactorTolerance

'------------------------------------------------------------------------------
' RESET OUTPUTS
'------------------------------------------------------------------------------
    'Start from empty totals and counts, a reference run and no bank figures
        ReDim Totals(1 To 3)
        ReDim Counts(1 To 4)
        RunClass = CLASS_REFERENCE
        LineCount = 0
        HasBankFigures = False

'------------------------------------------------------------------------------
' VALIDATE THE REQUEST
'------------------------------------------------------------------------------
    'Require the supported profile
        If Request.ProfileId <> PROFILE_ID Then
            AddDiagnostic Diag, DiagCount, SEV_ERROR, "Params", 0, "profile_id", _
                "Profile '" & Request.ProfileId & "' is not supported: the prototype runs " & PROFILE_ID & " only."
            Errors = Errors + 1
        End If
    'Require a reporting date
        ReportingDate = DateOf(Request.AsOfDate, Valid)
        If Not Valid Then
            AddDiagnostic Diag, DiagCount, SEV_ERROR, "Params", 0, "as_of_date", _
                "The as-of date is blank or not a date."
            Errors = Errors + 1
        End If
    'Require the Params tables, then validate them
        If FactorRows = 0 Or CategoryRows = 0 Or SummaryRows = 0 Then
            AddDiagnostic Diag, DiagCount, SEV_ERROR, "Params", 0, "Tables", _
                "The factor table, the category table and the summary map must not be empty."
            Errors = Errors + 1
        Else
            Errors = Errors + ValidateFactorTable(Factors, FactorRows, Diag, DiagCount, WhatIfCount)
            Errors = Errors + ValidateCategories(Factors, FactorRows, Categories, CategoryRows, _
                Diag, DiagCount)
        End If
    'Convert the bank amount unit to its scale; blank is allowed only without bank figures
        Select Case LCase$(TextOf(BankSettings(1)))
            Case "units"
                Settings(1) = CDec(1)
            Case "thousands"
                Settings(1) = CDec(1000)
            Case "millions"
                Settings(1) = CDec(1000000)
            Case ""
                Settings(1) = CDec(1)
                If BankRows > 0 Then
                    AddDiagnostic Diag, DiagCount, SEV_ERROR, "BankCells", 0, "bank_amount_unit", _
                        "Required with bank figures: units, thousands or millions."
                    Errors = Errors + 1
                End If
            Case Else
                Settings(1) = CDec(1)
                AddDiagnostic Diag, DiagCount, SEV_ERROR, "BankCells", 0, "bank_amount_unit", _
                    "Must be units, thousands or millions, not '" & TextOf(BankSettings(1)) & "'."
                Errors = Errors + 1
        End Select
    'Convert the tolerances: 0 or more; a blank tolerance is 0, an exact comparison
        For LoopIndex = 2 To 4
            If IsBlankValue(BankSettings(LoopIndex)) Then
                Settings(LoopIndex) = CDec(0)
                Valid = True
            Else
                Settings(LoopIndex) = NumberOf(BankSettings(LoopIndex), Valid)
            End If
            If Not Valid Or Settings(LoopIndex) < 0 Then
                AddDiagnostic Diag, DiagCount, SEV_ERROR, "BankCells", 0, _
                    Choose(LoopIndex - 1, "bank_abs_tolerance", "bank_rel_tolerance", _
                    "bank_factor_tolerance"), _
                    "Setting must be a number of 0 or more, or blank."
                Errors = Errors + 1
            End If
        Next LoopIndex
    'Reject amounts whose sum could take a total or the ratio beyond the Decimal range
        AmountSum = CDec(0)
        InRange = True
        For LoopIndex = 1 To PositionRows
            If IsBeyondDecimal(Positions(LoopIndex, PC_AMOUNT)) Then
                InRange = False
            Else
                Value = NumberOf(Positions(LoopIndex, PC_AMOUNT), Valid)
                If Valid Then InRange = AddWithin(AmountSum, Value, AmountLimit())
            End If
            If Not InRange Then Exit For
        Next LoopIndex
        If InRange And Settings(1) > 0 Then
            For LoopIndex = 1 To BankRows
                Scaling = BankCellScaling(TextOf(BankCells(LoopIndex, BC_TEMPLATE)), _
                    TextOf(BankCells(LoopIndex, BC_COLUMN)))
                If Scaling = BANK_CELL_UNUSED Then
                    'A cell the reconciliation does not read does not count
                ElseIf IsBeyondDecimal(BankCells(LoopIndex, BC_VALUE)) Then
                    InRange = False
                Else
                    Value = NumberOf(BankCells(LoopIndex, BC_VALUE), Valid)
                    If Not Valid Then
                        'A value that is not a number is reported by the reconciliation
                    ElseIf Scaling = BANK_CELL_UNSCALED Then
                        'A factor or ratio multiplies amounts: keep it within the headroom
                        InRange = (Abs(Value) <= CDec(RANGE_HEADROOM))
                    ElseIf Settings(1) > 1 And Abs(Value) > AmountLimit() / Settings(1) Then
                        'Scale only a product that cannot leave the range: a scale of
                        'less than 1 never enlarges a figure
                        InRange = False
                    Else
                        InRange = AddWithin(AmountSum, Value * Settings(1), AmountLimit())
                    End If
                End If
                If Not InRange Then Exit For
            Next LoopIndex
        End If
        If Not InRange Then
            AddDiagnostic Diag, DiagCount, SEV_ERROR, "Positions", 0, "Amounts", _
                "The amounts sum beyond the numeric range: a total or the ratio would exceed the " & _
                "Decimal range (NSFR-E023)."
            Errors = Errors + 1
        End If
    'Stop the run on any request error
        If Errors > 0 Then
            Set NSFR_API_Run = NewResult(STATUS_STOPPED & ": " & Errors & _
                " input error(s) on Params or BankCells", RunClass, Totals, Counts, RowAmounts, _
                RowStable, PositionOut, SummaryOut, False, Lines, LineCount, Headline, Diag, DiagCount)
            Exit Function
        End If

'------------------------------------------------------------------------------
' CALCULATE THE BENCHMARK
'------------------------------------------------------------------------------
    'Without positions, return empty outputs; otherwise calculate and total
        If PositionRows = 0 Then
            Status = "NO POSITIONS"
            RowAmounts = DecimalZeros(FactorRows, BUCKET_COUNT)
            RowStable = DecimalZeros(FactorRows, BUCKET_COUNT)
            ReDim PositionOut(1 To 1, 1 To PO_COLUMNS)
            ReDim SummaryOut(1 To SummaryRows, 1 To 4)
        Else
            If CalculateBenchmark(Factors, FactorRows, Categories, CategoryRows, Positions, _
                PositionRows, ReportingDate, RowAmounts, RowStable, PositionOut, Diag, DiagCount, _
                Accepted, Rejected, Unbooked, Overrides) Then
                'Total each row over its buckets
                TotalAmt = DecimalZeros(FactorRows, 0)
                TotalVal = DecimalZeros(FactorRows, 0)
                For LoopIndex = 1 To FactorRows
                    For BucketIndex = 1 To BUCKET_COUNT
                        TotalAmt(LoopIndex) = TotalAmt(LoopIndex) + _
                            RowAmounts(LoopIndex, BucketIndex)
                        TotalVal(LoopIndex) = TotalVal(LoopIndex) + _
                            RowStable(LoopIndex, BucketIndex)
                    Next BucketIndex
                Next LoopIndex
                'Compute the summary and the totals, unless the RSF is zero
                If ComputeSummary(Factors, FactorRows, Summary, SummaryRows, TotalAmt, TotalVal, _
                    SummaryOut, TotalAsf, TotalRsf) Then
                    'Report the totals with eight decimals and the ratio rounded once
                    Totals(3) = ExactRatio(TotalAsf, TotalRsf, InRange)
                    If InRange Then
                        Status = STATUS_VALID
                        HasBenchmark = True
                        Totals(1) = Round(TotalAsf, FUNDING_PLACES)
                        Totals(2) = Round(TotalRsf, FUNDING_PLACES)
                    Else
                        Totals(3) = Empty
                        Status = STATUS_INVALID & ": the ratio exceeds the numeric range"
                        AddDiagnostic Diag, DiagCount, SEV_ERROR, "Positions", 0, "NSFR", _
                            "The ratio would exceed the Decimal range (NSFR-E023)."
                    End If
                Else
                    Status = STATUS_INVALID & ": required stable funding is zero"
                    AddDiagnostic Diag, DiagCount, SEV_ERROR, "Positions", 0, "RSF", _
                        "Required stable funding is zero: the NSFR is not defined."
                End If
            Else
                Status = STATUS_INVALID & ": " & Rejected & " position(s) rejected"
                If Unbooked > 0 Then Status = Status & ", " & Unbooked & " derivative row(s) not booked"
                Status = Status & ", totals withheld"
                ReDim SummaryOut(1 To SummaryRows, 1 To 4)
            End If
            'Withhold the benchmark outputs without usable totals
            If Not HasBenchmark Then
                RowAmounts = DecimalZeros(FactorRows, BUCKET_COUNT)
                RowStable = DecimalZeros(FactorRows, BUCKET_COUNT)
                ReDim SummaryOut(1 To SummaryRows, 1 To 4)
            End If
        End If

'------------------------------------------------------------------------------
' CLASSIFY THE RUN
'------------------------------------------------------------------------------
    'Report the position counts
        Counts(1) = Accepted
        Counts(2) = Rejected
        Counts(3) = Overrides
        Counts(4) = Unbooked
    'Mark a run with changed factors or overrides as what-if
        If WhatIfCount > 0 Or Overrides > 0 Then RunClass = CLASS_WHATIF

'------------------------------------------------------------------------------
' RECONCILE THE BANK FIGURES
'------------------------------------------------------------------------------
    'Reconcile only when the bank's figures are given
        If BankRows > 0 Then
            HasBankFigures = ReconcileBank(Factors, FactorRows, Summary, SummaryRows, BankCells, _
                BankRows, Settings(1), Settings(2), Settings(3), Settings(4), HasBenchmark, _
                RowAmounts, RowStable, TotalAsf, TotalRsf, Lines, LineCount, _
                Headline, Diag, DiagCount)
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the status and every output of the run
        Set NSFR_API_Run = NewResult(Status, RunClass, Totals, Counts, RowAmounts, RowStable, _
            PositionOut, SummaryOut, HasBankFigures, Lines, LineCount, Headline, Diag, DiagCount)

End Function

Private Function ValidateCategories( _
    ByRef Factors() As Variant, _
    ByVal FactorRows As Long, _
    ByRef Categories() As Variant, _
    ByVal CategoryRows As Long, _
    ByRef Diag() As Variant, _
    ByRef DiagCount As Long) As Long
'
'------------------------------------------------------------------------------
'                         VALIDATE THE CATEGORY TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Checks that every category is unique, has a known bucket rule and maps
'   to rows of the factor table
'
' WHY THIS EXISTS
'   A position is classified through its category; a faulty category would
'   misplace every position that uses it
'
' INPUTS
'   Factors, FactorRows
'     The factor table and its number of rows, read only
'
'   Categories, CategoryRows
'     The category table and its number of rows, read only
'
'   Diag, DiagCount
'     The diagnostic list, appended to here
'
' RETURNS
'   Number of errors, each reported as a diagnostic
'
' BEHAVIOR
'   For each category:
'     - a blank code, or a code already listed above, is an error
'     - RULE_DERIVATIVE needs no row mapping
'     - RULE_MATURITY, RULE_HQLA, RULE_FIXED1 and RULE_FIXED3 need a row ID
'       in each mapping column from CC_ROW_UNENCUMBERED to before CC_MEMO;
'       each row ID given, CC_MEMO included, must be a row of the
'       category's template in the factor table
'     - any other rule is an error
'
' ERROR POLICY
'   No On Error; problems are reported as diagnostics
'
' DEPENDENCIES
'   NSFR_Core_Util: TextOf, FindRow1, FindRow2, AddDiagnostic.
'   NSFR_Core_Config: the CC_ and FC_ columns and the RULE_ codes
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
    Const PROC_NAME             As String = "NSFR_API_Functions.ValidateCategories"

    Dim Code                    As String       'Category code
    Dim Rule                    As String       'Bucket rule
    Dim TemplateCode            As String       'Category template
    Dim RowId                   As String       'Mapped row ID
    Dim Column                  As Long         'Mapping column
    Dim CategoryIndex           As Long         'Row of the category table

'------------------------------------------------------------------------------
' CHECK EACH CATEGORY
'------------------------------------------------------------------------------
    'Check the code, then the rule and its row mapping
        For CategoryIndex = 1 To CategoryRows
            Code = TextOf(Categories(CategoryIndex, CC_CODE))
            Rule = TextOf(Categories(CategoryIndex, CC_RULE))
            TemplateCode = TextOf(Categories(CategoryIndex, CC_TEMPLATE))
            'Reject a blank or repeated code
            If Len(Code) = 0 Then
                AddDiagnostic Diag, DiagCount, SEV_ERROR, "Params", CategoryIndex, "Categories", _
                    "Category code is blank."
                ValidateCategories = ValidateCategories + 1
            ElseIf FindRow1(Categories, CategoryIndex - 1, CC_CODE, Code) > 0 Then
                AddDiagnostic Diag, DiagCount, SEV_ERROR, "Params", CategoryIndex, Code, _
                    "Category listed twice."
                ValidateCategories = ValidateCategories + 1
            End If
            'Check the row mapping that the rule needs
            Select Case Rule
                Case RULE_DERIVATIVE
                    'No row mapping to check for the derivative rule
                Case RULE_MATURITY, RULE_HQLA, RULE_FIXED1, RULE_FIXED3
                    For Column = CC_ROW_UNENCUMBERED To CC_MEMO
                        RowId = TextOf(Categories(CategoryIndex, Column))
                        If Len(RowId) = 0 And Column < CC_MEMO Then
                            AddDiagnostic Diag, DiagCount, SEV_ERROR, "Params", CategoryIndex, Code, _
                                "Row ID missing in the category mapping."
                            ValidateCategories = ValidateCategories + 1
                        ElseIf Len(RowId) > 0 Then
                            If FindRow2(Factors, FactorRows, FC_TEMPLATE, TemplateCode, FC_ID, _
                                RowId) = 0 Then
                                AddDiagnostic Diag, DiagCount, SEV_ERROR, "Params", CategoryIndex, Code, _
                                    "Row " & TemplateCode & " " & RowId & " is not in the factor table."
                                ValidateCategories = ValidateCategories + 1
                            End If
                        End If
                    Next Column
                Case Else
                    AddDiagnostic Diag, DiagCount, SEV_ERROR, "Params", CategoryIndex, Code, _
                        "Unknown bucket rule '" & Rule & "'."
                    ValidateCategories = ValidateCategories + 1
            End Select
        Next CategoryIndex

End Function

Private Function NewResult( _
    ByVal Status As String, _
    ByVal RunClass As String, _
    ByRef Totals() As Variant, _
    ByRef Counts() As Long, _
    ByRef RowAmounts() As Variant, _
    ByRef RowStable() As Variant, _
    ByRef PositionOut() As Variant, _
    ByRef SummaryOut() As Variant, _
    ByVal HasBankFigures As Boolean, _
    ByVal Lines As Variant, _
    ByVal LineCount As Long, _
    ByVal Headline As Variant, _
    ByRef Diag() As Variant, _
    ByVal DiagCount As Long) As CRunResult
'
'------------------------------------------------------------------------------
'                          BUILD THE RESULT OF A RUN
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a new CRunResult that holds the outputs of one run
'
' WHY THIS EXISTS
'   NSFR_API_Run returns its result on two paths: a stopped request and a
'   completed run
'
' INPUTS
'   Status
'     The run status
'
'   RunClass
'     REFERENCE or WHAT-IF
'
'   Totals
'     (1 To 3): ASF, RSF and NSFR of the benchmark, Empty unless VALID
'
'   Counts
'     (1 To 4): positions accepted, rejected, with a factor override;
'     derivative rows not booked
'
'   RowAmounts
'     The benchmark amount per factor row and bucket
'
'   RowStable
'     The benchmark stable funding per factor row and bucket
'
'   PositionOut
'     The PositionCalc rows
'
'   SummaryOut
'     The C 84.00 values
'
'   HasBankFigures
'     True when a bank figure is usable
'
'   Lines
'     The reconciliation lines
'
'   LineCount
'     The number of reconciliation lines
'
'   Headline
'     The attribution
'
'   Diag
'     The diagnostic list
'
'   DiagCount
'     The number of diagnostics
'
' RETURNS
'   The new CRunResult
'
' BEHAVIOR
'   Copies every input into the member of the same meaning; WhatIf is True
'   when RunClass is CLASS_WHATIF
'
' ERROR POLICY
'   No On Error; it copies values only
'
' DEPENDENCIES
'   CRunResult, NSFR_Core_Config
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
    Const PROC_NAME             As String = "NSFR_API_Functions.NewResult"

    Dim Result                  As CRunResult   'The result being built

'------------------------------------------------------------------------------
' BUILD THE RESULT
'------------------------------------------------------------------------------
    'Create the result
        Set Result = New CRunResult
    'Copy the status and the class of the run
        Result.Status = Status
        Result.RunClass = RunClass
        Result.WhatIf = (RunClass = CLASS_WHATIF)
    'Copy the benchmark totals
        Result.AvailableStableFunding = Totals(1)
        Result.RequiredStableFunding = Totals(2)
        Result.Ratio = Totals(3)
    'Copy the position counts
        Result.AcceptedCount = Counts(1)
        Result.RejectedCount = Counts(2)
        Result.OverrideCount = Counts(3)
        Result.UnbookedDerivativeRows = Counts(4)
    'Copy the outputs per row, position and summary row
        Result.RowAmounts = RowAmounts
        Result.RowStable = RowStable
        Result.PositionLines = PositionOut
        Result.SummaryValues = SummaryOut
    'Copy the bank reconciliation
        Result.HasBankReconciliation = HasBankFigures
        Result.BankLines = Lines
        Result.BankLineCount = LineCount
        Result.BankHeadline = Headline
    'Copy the diagnostics
        Result.Diagnostics = Diag
        Result.DiagnosticCount = DiagCount

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the result
        Set NewResult = Result

End Function
