Attribute VB_Name = "NSFR_Core_Util"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: NSFR_Core_Util
'------------------------------------------------------------------------------
' PURPOSE
'   Pure helpers of the prototype: value conversion of worksheet values,
'   residual-maturity buckets, table look-ups, growable lists and the
'   tolerance test of the reconciliation
'
' WHY THIS EXISTS
'   The engine, the import, the reconciliation and the API share these
'   conversions and list operations, so each rule is written once
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - value conversion: TextOf, IsBlankValue, NumberOf, IsBeyondDecimal,
'       DecimalOfText, DateOf, IsAllDigits, IsCode4
'     - buckets: MaturityBucket, BucketCode, BucketFromCode, HasBucket,
'       IdDepth
'     - look-ups: FindRow2, FindRow1
'     - lists: ListAdd, ListToMatrix, NewRow, AddDiagnostic, CountSeverity
'     - Decimal arithmetic: DecimalZeros, DecimalMax, AmountLimit,
'       AddWithin, ExactRatio
'     - comparison: RelativeDifference, ToleranceResult, FactorResult,
'       FormatAmount
'
' ERROR POLICY
'   No On Error. A value that cannot be converted is reported through the
'   Valid output argument, never turned into zero
'
' DEPENDENCIES
'   NSFR_Core_Config for the bucket letters and the diagnostic columns
'
' NOTES
'   Excel VBA7, 64-bit; no references beyond the defaults. Amounts,
'   factors, totals and ratios are Decimal values held in Variants
'   (ADR-010)
'
' PUBLIC SURFACE
'   None outside this VBA project (Option Private Module)
'
' STATE OWNERSHIP
'   None: every procedure depends only on its arguments
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------


'
'------------------------------------------------------------------------------
'
'                               VALUE CONVERSION
'
'------------------------------------------------------------------------------
'

Public Function TextOf( _
    ByVal Value As Variant) As String
'
'------------------------------------------------------------------------------
'                          TEXT OF A WORKSHEET VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the trimmed text of a worksheet value
'
' WHY THIS EXISTS
'   A cell value can be Empty, Null, an error value or an array; callers
'   need one text form that never fails on these
'
' INPUTS
'   Value
'     A cell value
'
' RETURNS
'   The trimmed text; vbNullString for Empty, Null, an error value or an
'   array
'
' BEHAVIOR
'   Returns vbNullString for Empty, Null, an error value or an array;
'   otherwise converts Value with CStr and trims it
'
' ERROR POLICY
'   No On Error; the cases above never raise
'
' DEPENDENCIES
'   VBA library only
'
' NOTES
'   None
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Give no text for a value without one, else the trimmed text
        If IsError(Value) Or IsNull(Value) Or IsEmpty(Value) Then
            TextOf = vbNullString
        ElseIf IsArray(Value) Then
            TextOf = vbNullString
        Else
            TextOf = Trim$(CStr(Value))
        End If

End Function

Public Function IsBlankValue( _
    ByVal Value As Variant) As Boolean
'
'------------------------------------------------------------------------------
'                         TELL A BLANK WORKSHEET VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   True for Empty, Null or text that is empty once trimmed
'
' WHY THIS EXISTS
'   A blank input and an unusable input are reported differently, so an
'   error value must not count as blank
'
' INPUTS
'   Value
'     A cell value
'
' RETURNS
'   True for Empty, Null or text that is empty once trimmed; False for an
'   error value and for any other value
'
' BEHAVIOR
'   Tests, in order: an error value, Empty or Null, then text
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   VBA library only
'
' NOTES
'   An error value is not blank: it is an unusable input
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Classify the value
        If IsError(Value) Then
            IsBlankValue = False
        ElseIf IsEmpty(Value) Or IsNull(Value) Then
            IsBlankValue = True
        ElseIf VarType(Value) = vbString Then
            IsBlankValue = (Len(Trim$(Value)) = 0)
        Else
            IsBlankValue = False
        End If

End Function

Public Function NumberOf( _
    ByVal Value As Variant, _
    ByRef Valid As Boolean) As Variant
'
'------------------------------------------------------------------------------
'                         NUMBER OF A WORKSHEET VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the numeric value of a worksheet value
'
' WHY THIS EXISTS
'   Text, even if it looks numeric, is rejected so that the result never
'   depends on the locale
'
' INPUTS
'   Value
'     A cell value. Only numeric types are accepted
'
'   Valid
'     Output: True when Value is numeric
'
' RETURNS
'   The number as a Decimal; a Decimal 0 with Valid = False when Value is
'   not numeric or beyond the Decimal range (IsBeyondDecimal)
'
' BEHAVIOR
'   Resets the outputs, rejects an error value or an array, then converts
'   the numeric variant types (Double, Single, Integer, Long, Currency,
'   Decimal, Byte) with CDec, which keeps the 15 significant digits of a
'   worksheet Double and never reads the locale; a value beyond the
'   Decimal range is rejected before CDec could overflow
'
' ERROR POLICY
'   No On Error; an unusable value is reported through Valid
'
' DEPENDENCIES
'   IsBeyondDecimal
'
' NOTES
'   None
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESET OUTPUTS
'------------------------------------------------------------------------------
    'Start from an invalid zero
        Valid = False
        NumberOf = CDec(0)

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject an error value or an array
        If IsError(Value) Or IsArray(Value) Then Exit Function

'------------------------------------------------------------------------------
' CONVERT
'------------------------------------------------------------------------------
    'Accept the numeric types only
        Select Case VarType(Value)
            Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
                If Not IsBeyondDecimal(Value) Then
                    NumberOf = CDec(Value)
                    Valid = True
                End If
            Case Else
                'No action for other values
        End Select

End Function

Public Function IsBeyondDecimal( _
    ByVal Value As Variant) As Boolean
'
'------------------------------------------------------------------------------
'                      A NUMBER BEYOND THE DECIMAL RANGE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when Value is a number whose magnitude CDec cannot hold
'
' WHY THIS EXISTS
'   A worksheet Double such as 1E+30 makes CDec raise Overflow; the range
'   is tested first so that such a value is reported, never raised
'
' INPUTS
'   Value
'     A cell value
'
' RETURNS
'   True for a numeric value whose absolute value reaches the largest
'   Decimal; False otherwise, also for a non-numeric value
'
' BEHAVIOR
'   Compares the absolute value, as a Double, with DECIMAL_MAX_TEXT
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   NSFR_Core_Config: DECIMAL_MAX_TEXT
'
' NOTES
'   A Double cannot hold the largest Decimal exactly; a value at that
'   magnitude is treated as beyond the range
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Test the magnitude of a numeric value only
        Select Case VarType(Value)
            Case vbDouble, vbSingle, vbCurrency, vbDecimal
                IsBeyondDecimal = (Abs(CDbl(Value)) >= CDbl(DECIMAL_MAX_TEXT))
            Case Else
                IsBeyondDecimal = False
        End Select

End Function

Public Function DecimalOfText( _
    ByVal Text As String, _
    ByRef Valid As Boolean) As Variant
'
'------------------------------------------------------------------------------
'                     DECIMAL OF A NUMBER WRITTEN AS TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the exact Decimal value of a number written with a decimal
'   point: an optional sign, digits, an optional fraction and an optional
'   exponent, such as -123.45 or 1.5E6
'
' WHY THIS EXISTS
'   Val reads only a leading prefix of a malformed number, and CDec of text
'   follows the system locale; an imported figure must be read exactly or
'   rejected
'
' INPUTS
'   Text
'     The number, without grouping separators or spaces inside
'
'   Valid
'     Output: True when Text is a well-formed number within the Decimal
'     range
'
' RETURNS
'   The value, a Decimal; a Decimal 0 with Valid = False when Text is
'   malformed or out of range
'
' BEHAVIOR
'   Steps:
'     - reads the sign, the digits before and after the point and the
'       exponent, rejecting any other character or an empty part
'     - builds the digits as a whole Decimal, checking the range before
'       every step, then shifts the point by the fraction and the exponent
'
' ERROR POLICY
'   No On Error; a malformed or out-of-range number is reported through
'   Valid, never read in part
'
' DEPENDENCIES
'   DecimalMax
'
' NOTES
'   Leading and trailing spaces are ignored. At most 28 digits after the
'   point are kept exactly; more are rejected
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Core_Util.DecimalOfText"

    Dim Largest                 As Variant      'The largest Decimal
    Dim Value                   As Variant      'Digits read so far, as a whole number
    Dim Negative                As Boolean      'A minus sign was read
    Dim Digits                  As Long         'Digits read before the exponent
    Dim Shift                   As Long         'Power of ten to apply: exponent minus fraction digits
    Dim Exponent                As Long         'Exponent read
    Dim ExponentDigits          As Long         'Digits of the exponent
    Dim ExponentNegative        As Boolean      'The exponent has a minus sign
    Dim Part                    As Long         'Part being read: 1 whole, 2 fraction, 3 exponent
    Dim Position                As Long         'Position in Text
    Dim Character               As String       'Character at Position
    Dim Digit                   As Long         'Value of a digit

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start from an invalid zero
        Valid = False
        DecimalOfText = CDec(0)
        Largest = DecimalMax()
        Value = CDec(0)
        Part = 1
        Text = Trim$(Text)
        If Len(Text) = 0 Then Exit Function

'------------------------------------------------------------------------------
' READ THE CHARACTERS
'------------------------------------------------------------------------------
    'Read an optional sign
        Position = 1
        Character = Left$(Text, 1)
        If Character = "-" Or Character = "+" Then
            Negative = (Character = "-")
            Position = 2
        End If
    'Read the digits, the point and the exponent
        Do While Position <= Len(Text)
            Character = Mid$(Text, Position, 1)
            If Character >= "0" And Character <= "9" Then
                Digit = Asc(Character) - Asc("0")
                If Part = 3 Then
                    If ExponentDigits >= 4 Then Exit Function
                    Exponent = Exponent * 10 + Digit
                    ExponentDigits = ExponentDigits + 1
                Else
                    If Value > (Largest - CDec(Digit)) / CDec(10) Then Exit Function
                    Value = Value * CDec(10) + CDec(Digit)
                    Digits = Digits + 1
                    If Part = 2 Then Shift = Shift - 1
                End If
            ElseIf Character = "." And Part = 1 And Digits > 0 Then
                Part = 2
            ElseIf (Character = "E" Or Character = "e") And Part < 3 And Digits > 0 Then
                If Part = 2 And Shift = 0 Then Exit Function
                Part = 3
                Character = Mid$(Text, Position + 1, 1)
                If Character = "-" Or Character = "+" Then
                    ExponentNegative = (Character = "-")
                    Position = Position + 1
                End If
            Else
                Exit Function
            End If
            Position = Position + 1
        Loop
    'Reject a number without digits, a point without fraction digits or an
    'exponent without digits
        If Digits = 0 Then Exit Function
        If Part = 2 And Shift = 0 Then Exit Function
        If Part = 3 And ExponentDigits = 0 Then Exit Function

'------------------------------------------------------------------------------
' SHIFT THE POINT
'------------------------------------------------------------------------------
    'Apply the exponent and the fraction digits as one power of ten
        Shift = Shift + IIf(ExponentNegative, -Exponent, Exponent)
        Do While Shift > 0
            If Value > Largest / CDec(10) Then Exit Function
            Value = Value * CDec(10)
            Shift = Shift - 1
        Loop
        If Shift < -28 Then Exit Function
        Do While Shift < 0
            Value = Value / CDec(10)
            Shift = Shift + 1
        Loop

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the signed value
        DecimalOfText = IIf(Negative, -Value, Value)
        Valid = True

End Function

Public Function DateOf( _
    ByVal Value As Variant, _
    ByRef Valid As Boolean) As Date
'
'------------------------------------------------------------------------------
'                          DATE OF A WORKSHEET VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the date of a worksheet value: an Excel date, a positive date
'   serial or text in the form yyyy-mm-dd
'
' WHY THIS EXISTS
'   Dates reach the prototype as Excel dates, serial numbers or ISO text;
'   other text is rejected rather than parsed in the locale
'
' INPUTS
'   Value
'     A cell value
'
'   Valid
'     Output: True when Value is one of the accepted forms
'
' RETURNS
'   The date, without a time part; Valid = False when Value is none of the
'   accepted forms
'
' BEHAVIOR
'   Rejects an error value or an array, then:
'     - a Date: its whole day
'     - a number from 1 to below 2958466: the whole day of that serial
'     - text of 10 characters yyyy-mm-dd with digits in each part, a month
'       of 1 to 12 and a day of 1 to 31: the date, valid only when the
'       day exists in that month
'
' ERROR POLICY
'   No On Error; an unusable value is reported through Valid
'
' DEPENDENCIES
'   IsAllDigits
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
    Const PROC_NAME             As String = "NSFR_Core_Util.DateOf"

    Dim Text                    As String       'Value as text
    Dim YearPart                As Long         'yyyy
    Dim MonthPart               As Long         'mm
    Dim DayPart                 As Long         'dd

'------------------------------------------------------------------------------
' RESET OUTPUTS
'------------------------------------------------------------------------------
    'Start from an invalid result
        Valid = False

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject an error value or an array
        If IsError(Value) Or IsArray(Value) Then Exit Function

'------------------------------------------------------------------------------
' CONVERT
'------------------------------------------------------------------------------
    'Convert by variant type
        Select Case VarType(Value)
            Case vbDate
                DateOf = Int(CDbl(Value))
                Valid = True
            Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency
                If CDbl(Value) >= 1 And CDbl(Value) < 2958466 Then
                    DateOf = CDate(Int(CDbl(Value)))
                    Valid = True
                End If
            Case vbString
                Text = Trim$(Value)
                If Len(Text) = 10 And Mid$(Text, 5, 1) = "-" _
                    And Mid$(Text, 8, 1) = "-" Then
                    If IsAllDigits(Left$(Text, 4)) And IsAllDigits(Mid$(Text, 6, 2)) _
                        And IsAllDigits(Right$(Text, 2)) Then
                        YearPart = CLng(Left$(Text, 4))
                        MonthPart = CLng(Mid$(Text, 6, 2))
                        DayPart = CLng(Right$(Text, 2))
                        'Keep a day that exists in the month: DateSerial rolls an overflow over
                        If MonthPart >= 1 And MonthPart <= 12 And DayPart >= 1 And DayPart <= 31 Then
                            DateOf = DateSerial(YearPart, MonthPart, DayPart)
                            Valid = (Day(DateOf) = DayPart)
                        End If
                    End If
                End If
            Case Else
                'No action for other values
        End Select

End Function

Public Function IsAllDigits( _
    ByVal Text As String) As Boolean
'
'------------------------------------------------------------------------------
'                          TELL A TEXT OF DIGITS ONLY
'------------------------------------------------------------------------------
' PURPOSE
'   True when Text is not empty and holds the digits 0-9 only
'
' WHY THIS EXISTS
'   Codes and date parts are checked character by character, without a
'   locale-dependent numeric conversion
'
' INPUTS
'   Text
'     The text to test
'
' RETURNS
'   True when Text is not empty and every character is 0 to 9; False
'   otherwise
'
' BEHAVIOR
'   Returns False at the first character outside 0 to 9
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   VBA library only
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
    Const PROC_NAME             As String = "NSFR_Core_Util.IsAllDigits"

    Dim CharIndex               As Long         'Position in Text

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject empty text
        If Len(Text) = 0 Then Exit Function

'------------------------------------------------------------------------------
' TEST EACH CHARACTER
'------------------------------------------------------------------------------
    'Stop at the first character that is not a digit
        For CharIndex = 1 To Len(Text)
            If Mid$(Text, CharIndex, 1) < "0" Or _
                Mid$(Text, CharIndex, 1) > "9" Then Exit Function
        Next CharIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Every character is a digit
        IsAllDigits = True

End Function

Public Function IsCode4( _
    ByVal Value As Variant) As Boolean
'
'------------------------------------------------------------------------------
'                            TELL A FOUR-DIGIT CODE
'------------------------------------------------------------------------------
' PURPOSE
'   True for a four-digit row or column code held as text, such as "0010"
'
' WHY THIS EXISTS
'   The reporting templates hold their row and column codes in this form
'
' INPUTS
'   Value
'     A cell value
'
' RETURNS
'   True when Value is text of four digits once trimmed; False otherwise,
'   also for a number
'
' BEHAVIOR
'   Rejects any value that is not text, then tests the trimmed text
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   IsAllDigits
'
' NOTES
'   None
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Accept text only
        If VarType(Value) <> vbString Then Exit Function
    'Require four digits once trimmed
        IsCode4 = (Len(Trim$(Value)) = 4 And IsAllDigits(Trim$(Value)))

End Function

'
'------------------------------------------------------------------------------
'
'                                   BUCKETS
'
'------------------------------------------------------------------------------
'

Public Function MaturityBucket( _
    ByVal ReportingDate As Date, _
    ByVal EndDate As Date) As Long
'
'------------------------------------------------------------------------------
'                      RESIDUAL-MATURITY BUCKET OF A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the residual-maturity bucket of a date
'
' WHY THIS EXISTS
'   Positions and encumbrances are assigned to the maturity buckets of the
'   templates by one rule
'
' INPUTS
'   ReportingDate
'     The as-of date
'
'   EndDate
'     Maturity date, or the date until which an asset is encumbered
'
' RETURNS
'   BUCKET_LT6M when EndDate is before the reporting date plus 6 calendar
'   months, BUCKET_6M1Y when before plus 12 months, otherwise BUCKET_GE1Y
'
' BEHAVIOR
'   Compares EndDate with ReportingDate plus 6, then plus 12 months
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   NSFR_Core_Config: BUCKET_LT6M, BUCKET_6M1Y, BUCKET_GE1Y
'
' NOTES
'   Months are calendar months with the day clamped to the month's end
'   (DateAdd).
'   Reference: PROTOTYPE.md, Maturity and encumbrance; S-01 Article 428q
'   for the residual maturity and Articles 428k to 428o and 428r to 428ah
'   for the bands, as verified in #132
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Pick the first bucket whose limit EndDate falls before
        If EndDate < DateAdd("m", 6, ReportingDate) Then
            MaturityBucket = BUCKET_LT6M
        ElseIf EndDate < DateAdd("m", 12, ReportingDate) Then
            MaturityBucket = BUCKET_6M1Y
        Else
            MaturityBucket = BUCKET_GE1Y
        End If

End Function

Public Function BucketCode( _
    ByVal Bucket As Long) As String
'
'------------------------------------------------------------------------------
'                           DISPLAY CODE OF A BUCKET
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the display code of a bucket: <6M, 6M-1Y, >=1Y or HQLA
'
' WHY THIS EXISTS
'   Outputs and messages show buckets by code rather than by number
'
' INPUTS
'   Bucket
'     A bucket number of NSFR_Core_Config
'
' RETURNS
'   The code; vbNullString for any other number
'
' BEHAVIOR
'   Maps each bucket constant to its code
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   NSFR_Core_Config: BUCKET_LT6M, BUCKET_6M1Y, BUCKET_GE1Y, BUCKET_HQLA
'
' NOTES
'   None
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Map the bucket to its code
        Select Case Bucket
            Case BUCKET_LT6M
                BucketCode = "<6M"
            Case BUCKET_6M1Y
                BucketCode = "6M-1Y"
            Case BUCKET_GE1Y
                BucketCode = ">=1Y"
            Case BUCKET_HQLA
                BucketCode = "HQLA"
            Case Else
                'No action for other values
        End Select

End Function

Public Function BucketFromCode( _
    ByVal Code As String) As Long
'
'------------------------------------------------------------------------------
'                          BUCKET OF AN OVERRIDE CODE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the maturity bucket of an override code
'
' WHY THIS EXISTS
'   A position can name its bucket by code instead of by maturity date
'
' INPUTS
'   Code
'     <6M, 6M-1Y or >=1Y; case and spaces are ignored
'
' RETURNS
'   The bucket; 0 when the code is not <6M, 6M-1Y or >=1Y
'
' BEHAVIOR
'   Trims the code, removes its spaces, upper-cases it and maps it
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   NSFR_Core_Config: BUCKET_LT6M, BUCKET_6M1Y, BUCKET_GE1Y
'
' NOTES
'   None
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Map the normalized code to its bucket, any other code to 0
        Select Case UCase$(Replace(Trim$(Code), " ", vbNullString))
            Case "<6M"
                BucketFromCode = BUCKET_LT6M
            Case "6M-1Y"
                BucketFromCode = BUCKET_6M1Y
            Case ">=1Y"
                BucketFromCode = BUCKET_GE1Y
            Case Else
                BucketFromCode = 0
        End Select

End Function

Public Function HasBucket( _
    ByVal Cells As String, _
    ByVal Bucket As Long) As Boolean
'
'------------------------------------------------------------------------------
'                       TELL A BUCKET OF A TEMPLATE ROW
'------------------------------------------------------------------------------
' PURPOSE
'   True when the cell list of a template row (e.g. "123H") holds the
'   bucket
'
' WHY THIS EXISTS
'   Not every template row has a cell in every bucket
'
' INPUTS
'   Cells
'     The cell letters of the row, from BUCKET_LETTERS
'
'   Bucket
'     A bucket number from 1 to BUCKET_COUNT
'
' RETURNS
'   True when Cells holds the bucket's letter; False otherwise, also for a
'   bucket out of range
'
' BEHAVIOR
'   Looks up the bucket's letter in BUCKET_LETTERS and searches Cells for
'   it, case-sensitively
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   NSFR_Core_Config: BUCKET_COUNT, BUCKET_LETTERS
'
' NOTES
'   None
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Reject a bucket out of range
        If Bucket < 1 Or Bucket > BUCKET_COUNT Then Exit Function

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Search the row's cells for the bucket's letter
        HasBucket = (InStr(1, Cells, Mid$(BUCKET_LETTERS, Bucket, 1), vbBinaryCompare) > 0)

End Function

Public Function IdDepth( _
    ByVal RowId As String) As Long
'
'------------------------------------------------------------------------------
'                              DEPTH OF A ROW ID
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of dots in a hierarchical row ID: 0 for "1", 3 for
'   "1.1.1.1"
'
' WHY THIS EXISTS
'   The depth of a row in the template hierarchy follows from its ID
'
' INPUTS
'   RowId
'     A hierarchical row ID
'
' RETURNS
'   The number of dots in RowId
'
' BEHAVIOR
'   Compares the length of RowId with and without its dots
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   VBA library only
'
' NOTES
'   None
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Count the dots
        IdDepth = Len(RowId) - Len(Replace(RowId, ".", vbNullString))

End Function

'
'------------------------------------------------------------------------------
'
'                                   LOOK-UPS
'
'------------------------------------------------------------------------------
'

Public Function FindRow2( _
    ByRef Table() As Variant, _
    ByVal Rows As Long, _
    ByVal Column1 As Long, _
    ByVal Value1 As String, _
    ByVal Column2 As Long, _
    ByVal Value2 As String) As Long
'
'------------------------------------------------------------------------------
'                            FIND A ROW BY TWO KEYS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the first row of a 2-D table whose two key columns equal the
'   given texts
'
' WHY THIS EXISTS
'   Parameter tables are keyed by two columns, such as template and row ID
'
' INPUTS
'   Table
'     1-based 2-D array, read only
'
'   Rows
'     Rows to search, from row 1
'
'   Column1
'     Column of the first key
'
'   Value1
'     Text of the first key
'
'   Column2
'     Column of the second key
'
'   Value2
'     Text of the second key
'
' RETURNS
'   The row index, or 0
'
' BEHAVIOR
'   Compares the trimmed text of each key cell (TextOf) with the given
'   text, case-sensitively, and stops at the first match
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   TextOf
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
    Const PROC_NAME             As String = "NSFR_Core_Util.FindRow2"

    Dim RowIndex                As Long         'Row of Table

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
    'Return the first row whose two keys match
        For RowIndex = 1 To Rows
            If TextOf(Table(RowIndex, Column1)) = Value1 Then
                If TextOf(Table(RowIndex, Column2)) = Value2 Then
                    FindRow2 = RowIndex
                    Exit Function
                End If
            End If
        Next RowIndex

End Function

Public Function FindRow1( _
    ByRef Table() As Variant, _
    ByVal Rows As Long, _
    ByVal Column1 As Long, _
    ByVal Value1 As String) As Long
'
'------------------------------------------------------------------------------
'                            FIND A ROW BY ONE KEY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the first row of a 2-D table whose key column equals the text
'
' WHY THIS EXISTS
'   Look-ups and duplicate checks on tables keyed by one column
'
' INPUTS
'   Table
'     1-based 2-D array, read only
'
'   Rows
'     Rows to search, from row 1
'
'   Column1
'     Column of the key
'
'   Value1
'     Text of the key
'
' RETURNS
'   The row index, or 0
'
' BEHAVIOR
'   Compares the trimmed text of each key cell (TextOf) with the given
'   text, case-sensitively, and stops at the first match
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   TextOf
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
    Const PROC_NAME             As String = "NSFR_Core_Util.FindRow1"

    Dim RowIndex                As Long         'Row of Table

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
    'Return the first row whose key matches
        For RowIndex = 1 To Rows
            If TextOf(Table(RowIndex, Column1)) = Value1 Then
                FindRow1 = RowIndex
                Exit Function
            End If
        Next RowIndex

End Function

'
'------------------------------------------------------------------------------
'
'                                    LISTS
'
'------------------------------------------------------------------------------
'

Public Sub ListAdd( _
    ByRef List() As Variant, _
    ByRef Count As Long, _
    ByVal Item As Variant)
'
'------------------------------------------------------------------------------
'                           APPEND AN ITEM TO A LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Appends an item, usually a 1-based 1-D array holding one output row,
'   to a growable list
'
' WHY THIS EXISTS
'   Output rows are collected before their number is known
'
' INPUTS
'   List
'     1-based 1-D array, grown here by doubling
'
'   Count
'     Number of items held, incremented here
'
'   Item
'     The item to append
'
' RETURNS
'   Nothing; updates List and Count
'
' BEHAVIOR
'   Sizes an empty list to 16 items and doubles a full one, then stores
'   Item after the last one
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   VBA library only
'
' NOTES
'   None
'
' UPDATED
'   2026-11-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' GROW THE LIST
'------------------------------------------------------------------------------
    'Size an empty list, or double a full one
        If Count = 0 Then
            ReDim List(1 To 16)
        ElseIf Count >= UBound(List) Then
            ReDim Preserve List(1 To 2 * UBound(List))
        End If

'------------------------------------------------------------------------------
' APPEND THE ITEM
'------------------------------------------------------------------------------
    'Store the item after the last one
        Count = Count + 1
        List(Count) = Item

End Sub

Public Function ListToMatrix( _
    ByRef List() As Variant, _
    ByVal Count As Long, _
    ByVal Columns As Long) As Variant
'
'------------------------------------------------------------------------------
'                          COPY A LIST INTO A MATRIX
'------------------------------------------------------------------------------
' PURPOSE
'   Copies a list of row arrays into a 1-based 2-D array, ready for one
'   write to a range
'
' WHY THIS EXISTS
'   A range is written in one operation from a 2-D array
'
' INPUTS
'   List
'     The list of 1-based row arrays, read only
'
'   Count
'     Number of items held
'
'   Columns
'     Columns of the result; each row array has at least this many items
'
' RETURNS
'   Array(1 To Max(Count,1), 1 To Columns); an empty list gives one empty
'   row
'
' BEHAVIOR
'   Sizes the result, then copies each row array into its row
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   VBA library only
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
    Const PROC_NAME             As String = "NSFR_Core_Util.ListToMatrix"

    Dim Matrix()                As Variant      'Result
    Dim RowItem                 As Variant      'One list item
    Dim RowIndex                As Long         'Row of Matrix, item of List
    Dim ColumnIndex             As Long         'Column of Matrix

'------------------------------------------------------------------------------
' FILL THE MATRIX
'------------------------------------------------------------------------------
    'Give one empty row for an empty list, else copy each item
        If Count < 1 Then
            ReDim Matrix(1 To 1, 1 To Columns)
        Else
            ReDim Matrix(1 To Count, 1 To Columns)
            For RowIndex = 1 To Count
                RowItem = List(RowIndex)
                For ColumnIndex = 1 To Columns
                    Matrix(RowIndex, ColumnIndex) = RowItem(ColumnIndex)
                Next ColumnIndex
            Next RowIndex
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the matrix
        ListToMatrix = Matrix

End Function

Public Function NewRow( _
    ByVal Columns As Long) As Variant
'
'------------------------------------------------------------------------------
'                             CREATE AN EMPTY ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a 1-based 1-D array of Columns empty values
'
' WHY THIS EXISTS
'   Output rows are built field by field before they join a list
'
' INPUTS
'   Columns
'     Number of values
'
' RETURNS
'   Array(1 To Columns) of Empty values
'
' BEHAVIOR
'   Sizes a new array and returns it
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   VBA library only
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
    Const PROC_NAME             As String = "NSFR_Core_Util.NewRow"

    Dim RowItem()               As Variant      'Result

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Size the row and return it
        ReDim RowItem(1 To Columns)
        NewRow = RowItem

End Function

Public Sub AddDiagnostic( _
    ByRef List() As Variant, _
    ByRef Count As Long, _
    ByVal Severity As String, _
    ByVal SheetName As String, _
    ByVal TableRow As Long, _
    ByVal Reference As String, _
    ByVal Message As String)
'
'------------------------------------------------------------------------------
'                             APPEND A DIAGNOSTIC
'------------------------------------------------------------------------------
' PURPOSE
'   Appends one diagnostic (severity, sheet, row, reference, message) to a
'   list
'
' WHY THIS EXISTS
'   Every module reports its findings as rows of one diagnostic table
'
' INPUTS
'   List
'     The diagnostic list, grown by ListAdd
'
'   Count
'     Number of diagnostics held, incremented here
'
'   Severity
'     Severity text of NSFR_Core_Config
'
'   SheetName
'     Sheet the message concerns
'
'   TableRow
'     Row of the input table (1 = first data row), or 0 when the message
'     concerns no single row
'
'   Reference
'     Field, code or key the message concerns
'
'   Message
'     The message text
'
' RETURNS
'   Nothing; updates List and Count
'
' BEHAVIOR
'   Builds a row of DG_COLUMNS values, leaves the row column empty when
'   TableRow is 0, and appends it
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   NewRow, ListAdd; NSFR_Core_Config: DG_COLUMNS and the DG_ columns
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
    Const PROC_NAME             As String = "NSFR_Core_Util.AddDiagnostic"

    Dim RowItem                 As Variant      'Diagnostic row

'------------------------------------------------------------------------------
' BUILD THE ROW
'------------------------------------------------------------------------------
    'Fill the diagnostic fields, leaving the row empty when there is none
        RowItem = NewRow(DG_COLUMNS)
        RowItem(DG_SEVERITY) = Severity
        RowItem(DG_SHEET) = SheetName
        If TableRow > 0 Then RowItem(DG_ROW) = TableRow
        RowItem(DG_REFERENCE) = Reference
        RowItem(DG_MESSAGE) = Message

'------------------------------------------------------------------------------
' APPEND THE ROW
'------------------------------------------------------------------------------
    'Add the row to the list
        ListAdd List, Count, RowItem

End Sub

Public Function CountSeverity( _
    ByRef List() As Variant, _
    ByVal Count As Long, _
    ByVal Severity As String) As Long
'
'------------------------------------------------------------------------------
'                      COUNT DIAGNOSTICS OF ONE SEVERITY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of diagnostics of one severity
'
' WHY THIS EXISTS
'   Run outcomes depend on how many errors and warnings were reported
'
' INPUTS
'   List
'     The diagnostic list, read only
'
'   Count
'     Number of diagnostics held
'
'   Severity
'     Severity text to count
'
' RETURNS
'   The number of diagnostics whose severity equals Severity
'
' BEHAVIOR
'   Compares the severity field of each diagnostic, case-sensitively
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   NSFR_Core_Config: DG_SEVERITY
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
    Const PROC_NAME             As String = "NSFR_Core_Util.CountSeverity"

    Dim RowItem                 As Variant      'One diagnostic
    Dim ItemIndex               As Long         'Item of List

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'Count the diagnostics of the severity
        For ItemIndex = 1 To Count
            RowItem = List(ItemIndex)
            If RowItem(DG_SEVERITY) = Severity Then CountSeverity = CountSeverity + 1
        Next ItemIndex

End Function

'
'------------------------------------------------------------------------------
'
'                              DECIMAL ARITHMETIC
'
'------------------------------------------------------------------------------
'

Public Function DecimalZeros( _
    ByVal Rows As Long, _
    ByVal Columns As Long) As Variant
'
'------------------------------------------------------------------------------
'                           A GRID OF DECIMAL ZEROS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a 1-based array of Decimal zeros: a vector when Columns is 0,
'   else a grid
'
' WHY THIS EXISTS
'   A Variant array starts Empty; amounts and stable funding start at a
'   Decimal 0 so that every sum stays a Decimal and every cell is written
'
' INPUTS
'   Rows
'     The number of rows, 1 or more
'
'   Columns
'     The number of columns; 0 for a vector
'
' RETURNS
'   The array, in a Variant
'
' BEHAVIOR
'   Sizes the array and sets every element to CDec(0)
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   VBA library only
'
' NOTES
'   None
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Core_Util.DecimalZeros"

    Dim Grid()                  As Variant      'The array being built
    Dim RowIndex                As Long         'Row
    Dim ColumnIndex             As Long         'Column

'------------------------------------------------------------------------------
' BUILD THE ARRAY
'------------------------------------------------------------------------------
    'Size a vector or a grid and set every element to a Decimal zero
        If Columns = 0 Then
            ReDim Grid(1 To Rows)
            For RowIndex = 1 To Rows
                Grid(RowIndex) = CDec(0)
            Next RowIndex
        Else
            ReDim Grid(1 To Rows, 1 To Columns)
            For RowIndex = 1 To Rows
                For ColumnIndex = 1 To Columns
                    Grid(RowIndex, ColumnIndex) = CDec(0)
                Next ColumnIndex
            Next RowIndex
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the array
        DecimalZeros = Grid

End Function

Public Function DecimalMax() As Variant

'
'------------------------------------------------------------------------------
'                             THE LARGEST DECIMAL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the largest VBA Decimal, 79,228,162,514,264,337,593,543,950,335
'
' WHY THIS EXISTS
'   The range checks compare sums with the Decimal range before they are
'   formed, so that an input is rejected instead of overflowing
'
' INPUTS
'   None
'
' RETURNS
'   The largest Decimal
'
' BEHAVIOR
'   Converts DECIMAL_MAX_TEXT, which holds digits only, with CDec
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   NSFR_Core_Config: DECIMAL_MAX_TEXT
'
' NOTES
'   A digits-only text converts the same in every locale
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Convert the digits
        DecimalMax = CDec(DECIMAL_MAX_TEXT)

End Function

Public Function AmountLimit() As Variant

'
'------------------------------------------------------------------------------
'                          THE LARGEST SUM OF AMOUNTS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the largest sum of absolute amounts that a run accepts: the
'   largest Decimal divided by RANGE_HEADROOM
'
' WHY THIS EXISTS
'   Below this sum no total, weighted amount or scaled ratio numerator of
'   the run can exceed the Decimal range, so none is ever rounded
'
' INPUTS
'   None
'
' RETURNS
'   The limit, a Decimal
'
' BEHAVIOR
'   Divides DecimalMax by RANGE_HEADROOM
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   DecimalMax; NSFR_Core_Config: RANGE_HEADROOM
'
' NOTES
'   Factors are at most 1, and every total adds each amount at most a few
'   times, so the headroom of six digits leaves the totals and the ratio
'   numerator, scaled by 10 ^ RATIO_PLACES, within the range
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Divide the largest Decimal by the headroom
        AmountLimit = DecimalMax() / CDec(RANGE_HEADROOM)

End Function

Public Function AddWithin( _
    ByRef Total As Variant, _
    ByVal Addend As Variant, _
    ByVal Limit As Variant) As Boolean
'
'------------------------------------------------------------------------------
'                     ADD AN ABSOLUTE VALUE WITHIN A LIMIT
'------------------------------------------------------------------------------
' PURPOSE
'   Adds the absolute value of Addend to Total when the sum stays within
'   Limit, and reports whether it did
'
' WHY THIS EXISTS
'   The range check sums the absolute amounts of a run without ever
'   forming a sum beyond the Decimal range
'
' INPUTS
'   Total
'     The running sum of absolute values, updated in place
'
'   Addend
'     The value to add
'
'   Limit
'     The largest sum allowed
'
' RETURNS
'   True when the sum stays within Limit; False, with Total unchanged,
'   when it would exceed it
'
' BEHAVIOR
'   Compares |Addend| with Limit - Total before adding
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   VBA library only
'
' NOTES
'   None
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Add only when the sum stays within the limit
        If Abs(Addend) <= Limit - Total Then
            Total = Total + Abs(Addend)
            AddWithin = True
        End If

End Function

Public Function ExactRatio( _
    ByVal Numerator As Variant, _
    ByVal Denominator As Variant, _
    ByRef InRange As Boolean) As Variant
'
'------------------------------------------------------------------------------
'                  RATIO ROUNDED ONCE FROM THE EXACT QUOTIENT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Numerator / Denominator rounded half-even to RATIO_PLACES
'   decimals, from the exact quotient
'
' WHY THIS EXISTS
'   A Decimal division keeps 28 significant digits; rounding that quotient
'   again could differ from rounding the exact one (double rounding). The
'   validation rules require the exact quotient rounded once
'
' INPUTS
'   Numerator
'     The numerator, a Decimal of 0 or more
'
'   Denominator
'     The denominator, a Decimal
'
'   InRange
'     Output: False when the computation would exceed the Decimal range
'
' RETURNS
'   The rounded ratio, a Decimal; Empty when a figure is Empty, the
'   numerator is negative, the denominator is not above 0, the quotient
'   is out of range, or it cannot be rounded exactly
'
' BEHAVIOR
'   Steps:
'     - scales both figures by the same power of ten until both are whole
'       numbers, and the numerator by 10 ^ RATIO_PLACES more, checking
'       the range before every multiplication
'     - when they fit, takes the integer quotient and corrects it by the
'       remainder, so that it is exact whatever the Decimal division
'       rounded, then rounds half-even: up when twice the remainder
'       exceeds the denominator, or equals it and the quotient is odd
'     - when they do not fit (figures with many decimals), rounds the
'       28-digit quotient with Round, half-even, which equals the
'       rounding of the exact quotient unless the quotient lies within
'       its own error of a tie; that case is reported out of range
'
' ERROR POLICY
'   No On Error: the range is checked before each step
'
' DEPENDENCIES
'   DecimalMax; NSFR_Core_Config: RATIO_PLACES
'
' NOTES
'   Every product and remainder is a whole number below the largest
'   Decimal, so Decimal holds it exactly
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Core_Util.ExactRatio"

    Dim Largest                 As Variant      'The largest Decimal
    Dim Top                     As Variant      'Numerator, scaled to a whole number
    Dim Bottom                  As Variant      'Denominator, scaled to a whole number
    Dim Quotient                As Variant      'Integer quotient
    Dim Remainder               As Variant      'Remainder of the integer division
    Dim ScaleStep               As Long         'Scaling step
    Dim Exact                   As Boolean      'Both figures scale to whole numbers within the range
    Dim Quick                   As Variant      'The 28-digit Decimal quotient
    Dim Scaled                  As Variant      'Quick in units of 10 ^ -RATIO_PLACES
    Dim Band                    As Variant      'Possible error of Scaled, near a tie

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Leave the result Empty when the ratio is not defined
        InRange = True
        If IsEmpty(Numerator) Or IsEmpty(Denominator) Then Exit Function
        If Numerator < 0 Or Denominator <= 0 Then Exit Function

'------------------------------------------------------------------------------
' SCALE TO WHOLE NUMBERS
'------------------------------------------------------------------------------
    'Multiply both figures by ten until both are whole, while Decimal holds them
        Largest = DecimalMax()
        Top = CDec(Numerator)
        Bottom = CDec(Denominator)
        Exact = True
        Do While Exact And (Top <> Fix(Top) Or Bottom <> Fix(Bottom))
            If Top > Largest / CDec(10) Or Bottom > Largest / CDec(10) Then
                Exact = False
            Else
                Top = Top * CDec(10)
                Bottom = Bottom * CDec(10)
            End If
        Loop
    'Scale the numerator by the decimals of the ratio, while Decimal holds it
        For ScaleStep = 1 To RATIO_PLACES
            If Exact Then
                If Top > Largest / CDec(10) Then
                    Exact = False
                Else
                    Top = Top * CDec(10)
                End If
            End If
        Next ScaleStep
    'Keep room for the remainder correction below
        If Exact Then
            If Top > Largest - Bottom Then Exact = False
        End If

'------------------------------------------------------------------------------
' DIVIDE EXACTLY
'------------------------------------------------------------------------------
    'Take the integer quotient, correct it by the remainder and round half-even
        If Exact Then
            Quotient = Fix(Top / Bottom)
            Remainder = Top - Quotient * Bottom
            If Remainder < 0 Then
                Quotient = Quotient - 1
                Remainder = Remainder + Bottom
            ElseIf Remainder >= Bottom Then
                Quotient = Quotient + 1
                Remainder = Remainder - Bottom
            End If
            If Remainder * 2 > Bottom Then
                Quotient = Quotient + 1
            ElseIf Remainder * 2 = Bottom And Quotient <> Fix(Quotient / 2) * 2 Then
                Quotient = Quotient + 1
            End If
            ExactRatio = Quotient / CDec(10 ^ RATIO_PLACES)
            Exit Function
        End If

'------------------------------------------------------------------------------
' ROUND A QUOTIENT FAR FROM A TIE
'------------------------------------------------------------------------------
    'Reject a quotient that Decimal cannot hold
        If Denominator < 1 Then
            If Numerator > Largest * Denominator Then
                InRange = False
                Exit Function
            End If
        End If
        Quick = CDec(Numerator) / CDec(Denominator)
        If Quick > Largest / CDec(10 ^ RATIO_PLACES) Then
            InRange = False
            Exit Function
        End If
    'Round the 28-digit quotient, unless it lies so near a tie that its last
    'digit could decide the rounding: that case is reported out of range
        Scaled = Quick * CDec(10 ^ RATIO_PLACES)
        Band = Scaled / CDec(10 ^ 12) / CDec(10 ^ 12) / CDec(10) + CDec(1) / CDec(10 ^ 12) / CDec(10 ^ 12)
        If Abs(Scaled - Fix(Scaled) - CDec(0.5)) <= Band Then
            InRange = False
            Exit Function
        End If
        ExactRatio = Round(Quick, RATIO_PLACES)

End Function

'
'------------------------------------------------------------------------------
'
'                                  COMPARISON
'
'------------------------------------------------------------------------------
'

Public Function ToleranceResult( _
    ByVal Difference As Variant, _
    ByVal BaseValue As Variant, _
    ByVal AbsTolerance As Variant, _
    ByVal RelTolerance As Variant) As String
'
'------------------------------------------------------------------------------
'                   TEST A DIFFERENCE AGAINST THE TOLERANCES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns MATCH when a difference is within the absolute or the relative
'   tolerance, else DIFF
'
' WHY THIS EXISTS
'   The reconciliation compares the bank's figures with the benchmark by
'   one tolerance test; a zero tolerance makes the comparison exact
'
' INPUTS
'   Difference
'     The difference between the two figures
'
'   BaseValue
'     The figure the relative tolerance applies to
'
'   AbsTolerance
'     The absolute tolerance; 0 for an exact comparison
'
'   RelTolerance
'     The relative tolerance; 0 for an exact comparison
'
' RETURNS
'   RESULT_MATCH when |Difference| <= AbsTolerance, or when BaseValue is
'   not 0 and |Difference| / |BaseValue| <= RelTolerance; else RESULT_DIFF
'
' BEHAVIOR
'   Tests the absolute tolerance first, then the relative one when
'   BaseValue is not 0; a relative difference beyond the Decimal range is
'   a DIFF
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   RelativeDifference; NSFR_Core_Config: RESULT_MATCH, RESULT_DIFF
'
' NOTES
'   None
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "NSFR_Core_Util.ToleranceResult"

    Dim Relative                As Variant      'Difference relative to the base value
    Dim InRange                 As Boolean      'The relative difference is within the Decimal range

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Match within the absolute tolerance, else within the relative one
        If Abs(Difference) <= AbsTolerance Then
            ToleranceResult = RESULT_MATCH
        ElseIf BaseValue <> 0 Then
            Relative = RelativeDifference(Difference, BaseValue, InRange)
            If InRange And Abs(Relative) <= RelTolerance Then
                ToleranceResult = RESULT_MATCH
            Else
                ToleranceResult = RESULT_DIFF
            End If
        Else
            ToleranceResult = RESULT_DIFF
        End If

End Function

Public Function RelativeDifference( _
    ByVal Difference As Variant, _
    ByVal BaseValue As Variant, _
    ByRef InRange As Boolean) As Variant
'
'------------------------------------------------------------------------------
'                     DIFFERENCE RELATIVE TO A BASE VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Difference / |BaseValue| when the quotient is within the
'   Decimal range
'
' WHY THIS EXISTS
'   A tiny base value can make the quotient exceed the Decimal range; the
'   range is tested before the division so that it never overflows
'
' INPUTS
'   Difference
'     The difference, a Decimal
'
'   BaseValue
'     The base value, a Decimal other than 0
'
'   InRange
'     Output: False when the quotient would exceed the Decimal range
'
' RETURNS
'   The relative difference, a Decimal; Empty with InRange = False when it
'   is out of range
'
' BEHAVIOR
'   Divides when |BaseValue| is 1 or more, or when |Difference| is at most
'   the largest Decimal times |BaseValue|
'
' ERROR POLICY
'   No On Error: the range is tested before the division
'
' DEPENDENCIES
'   DecimalMax
'
' NOTES
'   The caller passes a non-zero BaseValue
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Divide only when the quotient stays within the range
        If Abs(BaseValue) >= 1 Then
            InRange = True
        Else
            InRange = (Abs(Difference) <= DecimalMax() * Abs(BaseValue))
        End If
        If InRange Then RelativeDifference = Difference / Abs(BaseValue)

End Function

Public Function FactorResult( _
    ByVal Difference As Variant, _
    ByVal FactorTolerance As Variant) As String
'
'------------------------------------------------------------------------------
'                           TEST A FACTOR DIFFERENCE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns MATCH when a difference between factors or ratios is within the
'   factor tolerance, else DIFF
'
' WHY THIS EXISTS
'   Factors and ratios are compared by an absolute tolerance only; a zero
'   tolerance makes the comparison exact
'
' INPUTS
'   Difference
'     The difference between the two factors or ratios
'
'   FactorTolerance
'     The absolute tolerance; 0 for an exact comparison
'
' RETURNS
'   RESULT_MATCH when |Difference| <= FactorTolerance, else RESULT_DIFF
'
' BEHAVIOR
'   Compares the absolute difference with the tolerance
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   NSFR_Core_Config: RESULT_MATCH, RESULT_DIFF
'
' NOTES
'   None
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Match within the factor tolerance
        If Abs(Difference) <= FactorTolerance Then
            FactorResult = RESULT_MATCH
        Else
            FactorResult = RESULT_DIFF
        End If

End Function

Public Function FormatAmount( _
    ByVal Amount As Variant) As String
'
'------------------------------------------------------------------------------
'                        FORMAT AN AMOUNT FOR MESSAGES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns an amount as text with thousands separators and no decimals,
'   for messages
'
' WHY THIS EXISTS
'   Messages show amounts in one readable form
'
' INPUTS
'   Amount
'     The amount
'
' RETURNS
'   The amount formatted with "#,##0"
'
' BEHAVIOR
'   Formats the amount with Format$
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   VBA library only
'
' NOTES
'   None
'
' UPDATED
'   2026-12-01
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Format the amount
        FormatAmount = Format$(Amount, "#,##0")

End Function
