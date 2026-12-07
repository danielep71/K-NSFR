VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CRunRequest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False

Option Explicit

'
'------------------------------------------------------------------------------
' CLASS: CRunRequest
'------------------------------------------------------------------------------
' PURPOSE
'   The typed request of NSFR_API_Run: the run identity, the parameter
'   set tables, the positions, the bank's figures and the bank settings
'
' WHY THIS EXISTS
'   The API takes one typed request instead of 2-D arrays and ByRef
'   arguments (#135, ADR-014). Member names follow contract 2.0.0 where
'   it has the field
'
' INPUTS
'   None at class level
'
' RETURNS
'   Nothing at class level
'
' BEHAVIOR
'   Holds values only. The host fills the members; NSFR_API_Run copies
'   them into a run-local snapshot and never changes them
'
' ERROR POLICY
'   None: no procedures
'
' DEPENDENCIES
'   None
'
' NOTES
'   Members are public variables, not properties: LibreOffice Basic, which
'   runs tools/lo_regression.py, has no indexed Property Let. The tables
'   keep the prototype's column order of NSFR_Core_Config; the host maps
'   the contract's positions and derivatives into it. Excel VBA7, 64-bit
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PUBLIC MEMBERS
'------------------------------------------------------------------------------
    Public ProfileId            As String   'profile_id: must be eu-crr-standard
    Public AsOfDate             As Variant  'as_of_date: an Excel date or yyyy-mm-dd text

    Public FactorTable          As Variant  'Parameter set: the factor table, a 1-based 2-D array
    Public FactorRows           As Long     'Rows of FactorTable
    Public CategoryTable        As Variant  'Parameter set: the category table, a 1-based 2-D array
    Public CategoryRows         As Long     'Rows of CategoryTable
    Public SummaryMap           As Variant  'Parameter set: the C 84.00 map, a 1-based 2-D array
    Public SummaryRows          As Long     'Rows of SummaryMap

    Public Positions            As Variant  'positions: a 1-based 2-D array, one blank row when empty
    Public PositionRows         As Long     'Rows of Positions
    Public BankCells            As Variant  'bank_cells: a 1-based 2-D array, one blank row when empty
    Public BankCellRows         As Long     'Rows of BankCells

    Public BankAmountUnit       As Variant  'bank_amount_unit: units, thousands or millions; blank without bank cells
    Public BankAbsTolerance     As Variant  'bank_abs_tolerance (>= 0)
    Public BankRelTolerance     As Variant  'bank_rel_tolerance (>= 0)
    Public BankFactorTolerance  As Variant  'bank_factor_tolerance (>= 0)
