VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CRunResult"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

'
'------------------------------------------------------------------------------
' CLASS: CRunResult
'------------------------------------------------------------------------------
' PURPOSE
'   The typed result of NSFR_API_Run: the status, the what-if flag, the
'   benchmark totals, the outputs per row and position, the bank
'   reconciliation and the diagnostics
'
' WHY THIS EXISTS
'   The API returns one typed result instead of ByRef arguments (#135,
'   ADR-014). Member names follow contract 2.0.0 where it has the field
'
' INPUTS
'   None at class level
'
' RETURNS
'   Nothing at class level
'
' BEHAVIOR
'   Holds values only. NSFR_API_Run fills every member; the host reads
'   them
'
' ERROR POLICY
'   None: no procedures
'
' DEPENDENCIES
'   None
'
' NOTES
'   Members are public variables, as in CRunRequest. Arrays are held in
'   Variants; the host copies them into typed arrays before writing them.
'   Excel VBA7, 64-bit
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PUBLIC MEMBERS
'------------------------------------------------------------------------------
    Public Status                   As String   'VALID, NO POSITIONS, INVALID: ... or STOPPED: ...
    Public WhatIf                   As Boolean  'what_if: an applied factor differs or a position overrides one
    Public RunClass                 As String   'REFERENCE or WHAT-IF, as the Results sheet shows it

    Public AvailableStableFunding   As Variant  'available_stable_funding: Empty unless VALID
    Public RequiredStableFunding    As Variant  'required_stable_funding: Empty unless VALID
    Public Ratio                    As Variant  'ratio: Empty unless VALID

    Public AcceptedCount            As Long     'Positions accepted
    Public RejectedCount            As Long     'Positions rejected
    Public OverrideCount            As Long     'Positions with a factor override
    Public UnbookedDerivativeRows   As Long     'Derivative rows the factor table cannot book

    Public RowAmounts               As Variant  'Decimal (factor row, bucket): benchmark amounts
    Public RowStable                As Variant  'Decimal (factor row, bucket): benchmark stable funding
    Public PositionLines            As Variant  'PositionCalc rows (position, PO_COLUMNS)
    Public SummaryValues            As Variant  'C 84.00 values (summary row, 4)

    Public HasBankReconciliation    As Boolean  'bank_reconciliation: True when a bank figure is usable
    Public BankLines                As Variant  'The reconciliation lines; Empty without bank figures
    Public BankLineCount            As Long     'Number of reconciliation lines
    Public BankHeadline             As Variant  'The four levels and their effects

    Public Diagnostics              As Variant  'diagnostics: the list of AddDiagnostic entries
    Public DiagnosticCount          As Long     'Number of diagnostics
