Attribute VB_Name = "modFormulas"
Option Explicit

'  +=============================================================+
'  |   I  L  L  X  L   --   The Illest Excel Add-In             |
'  |   50+ Shortcuts  .  Zero Cost  .  All ILL                   |
'  |   github.com/bzilles015                                     |
'  +=============================================================+

'==============================================================================
' Module: modFormulas (Mxx)
' Purpose:
'   Formula insertion tools for financial modeling - CAGR, % change,
'   equals left, growth rates, and aggregation shortcuts.
'
'   Picked cells can be on another sheet or workbook - RefFrom adds the
'   sheet name so the formula points at the right place. Numbers are written
'   with "." decimals (NumText) so formulas work on any regional setting.
'
' Default shortcuts (see the active preset):
'   M01 - InsertCAGR              Ctrl+Alt+Shift+C
'   M02 - InsertPercentChange     Ctrl+Alt+Shift+V
'   M03 - EqualsLeft              Ctrl+Alt+L
'   M04 - ApplyGrowthRate         Ctrl+Alt+Shift+G
'   M05 - InsertQuickSum          Ctrl+Alt+=
'   M06 - InsertQuickAverage      Ctrl+Alt+Shift+=
'==============================================================================

'------------------------------------------------------------------------------
' M01 - InsertCAGR  (Ctrl+Alt+Shift+C)
'     Inserts a CAGR formula: (End/Begin)^(1/n) - 1
'     Prompts for beginning value, ending value, and number of periods.
'     n = end year MINUS start year (2023 -> 2026 = 3 periods, not 4).
'------------------------------------------------------------------------------
Sub InsertCAGR()
    If TypeName(Selection) <> "Range" Then Exit Sub
    If Selection.Cells.CountLarge <> 1 Then
        UiNote "CAGR: select the one cell where the formula goes", True
        Exit Sub
    End If

    Dim host As Range, beginCell As Variant, endCell As Variant, periods As Variant
    Set host = Selection

    StoreIt beginCell, UiPick("Select the BEGINNING value cell:", "CAGR - Beginning Value", 8)
    If Not IsObject(beginCell) Then Exit Sub                          ' cancelled
    StoreIt endCell, UiPick("Select the ENDING value cell:", "CAGR - Ending Value", 8)
    If Not IsObject(endCell) Then Exit Sub

    periods = UiPick("Number of periods (= end year minus start year)" & vbCrLf & _
                     "e.g. 2023 to 2026 = 3 periods, NOT 4", "CAGR Periods", 1, 5)
    If VarType(periods) = vbBoolean Then Exit Sub                     ' cancelled
    If periods <= 0 Then
        UiMsg "Periods must be greater than 0.", vbExclamation
        Exit Sub
    End If

    BeginMacroWithUndo host
    ' Formula: (End/Begin)^(1/n) - 1, shown as 0 if a value is missing or zero
    host.Formula = "=IFERROR((" & RefFrom(host, endCell.Cells(1, 1)) & "/" & _
                   RefFrom(host, beginCell.Cells(1, 1)) & ")^(1/" & NumText(periods) & ")-1,0)"
    host.NumberFormat = "0.0%"

    LogAction "InsertCAGR", host.Address(False, False)
    RegisterUndo "Insert CAGR"
End Sub

' Store a UiPick result as-is: a Range stays a Range, False stays False.
' (Passing it in as an argument is what keeps the Range from being read as a value.)
Private Sub StoreIt(ByRef dst As Variant, ByVal v As Variant)
    If IsObject(v) Then Set dst = v Else dst = v
End Sub

'------------------------------------------------------------------------------
' M02 - InsertPercentChange  (Ctrl+Alt+Shift+V)
'     Formula: (Current - Base) / ABS(Base). Which two columns (PctPair):
'       1) Variance block - the cell on the left is a $ / delta column
'          (=F6-G6 or =G6-F6): compare those same two columns. The base is
'          the earlier year when both have year headers that differ
'          (2024 | 2025 | delta | %), otherwise the column nearest the delta
'          (Forecast | Budget | delta | %  ->  base = Budget).
'       2) Otherwise the two nearest data columns to the left: Current, then
'          Base. Hidden columns and columns with no numbers or formulas at
'          all (spacers, label columns) are skipped.
'     Checked against 2,482 hand-written % formulas in 9 of Bruce's models
'     (11-30): this rule picks the same columns in every one; the old
'     "1 left / 2 left" matched 511.
'------------------------------------------------------------------------------
Sub InsertPercentChange()
    If TypeName(Selection) <> "Range" Then Exit Sub
    Dim tgt As Range, c As Range, cur As Range, base As Range, spacers As Object
    Set tgt = WriteCells(Selection)                             ' whole columns: used rows only
    If tgt Is Nothing Then Exit Sub
    If Not ConfirmBig(tgt, "% Change") Then Exit Sub
    BeginMacroWithUndo tgt
    Set spacers = CreateObject("Scripting.Dictionary")          ' column -> spacer? (asked once)

    Application.ScreenUpdating = False
    For Each c In tgt.Cells
        If PctPair(c, cur, base, spacers) Then
            ' ABS in the denominator keeps the sign right when the base is negative
            c.Formula = "=IFERROR((" & cur.Address(False, False) & "-" & base.Address(False, False) & _
                        ")/ABS(" & base.Address(False, False) & "),0)"
            c.NumberFormat = cfgPctFormats(0)          ' first preset [PercentFormats]
        End If
    Next c
    Application.ScreenUpdating = True

    LogAction "InsertPctChg", tgt.Address(False, False)
    RegisterUndo "Insert % Change"
End Sub

' The two cells a % change in c compares (see M02). False = nothing to compare.
Private Function PctPair(ByVal c As Range, ByRef cur As Range, ByRef base As Range, _
                         ByVal spacers As Object) As Boolean
    Dim a As Range, b As Range, ya As Long, yb As Long, ra As Long, rb As Long
    If DeltaPair(c, a, b) Then                      ' a, b: the delta's two cells, a further left
        ya = YearAbove(a, ra): yb = YearAbove(b, rb)
        If ya > 0 And yb > 0 And ya <> yb And ra = rb Then   ' both from one header row
            If ya < yb Then Set base = a: Set cur = b Else Set base = b: Set cur = a
        Else
            Set base = b: Set cur = a               ' base = the one nearest the delta
        End If
    Else
        Set cur = DataCellLeft(c, spacers)
        If cur Is Nothing Then Exit Function
        Set base = DataCellLeft(cur, spacers)
        If base Is Nothing Then Exit Function
    End If
    PctPair = True
End Function

' Is the cell left of c a "=X-Y" of two cells in the same row, left of it?
Private Function DeltaPair(ByVal c As Range, ByRef a As Range, ByRef b As Range) As Boolean
    Dim d As Range, f As String, parts() As String, x As Range, y As Range
    If c.Column < 4 Then Exit Function
    Set d = c.Offset(0, -1)
    If Not d.HasFormula Then Exit Function
    f = Replace(Replace(Replace(Mid$(d.Formula, 2), " ", ""), "(", ""), ")", "")
    parts = Split(f, "-")
    If UBound(parts) <> 1 Then Exit Function
    On Error Resume Next                            ' not plain cell references
    Set x = c.Worksheet.Range(parts(0)): Set y = c.Worksheet.Range(parts(1))
    On Error GoTo 0
    If x Is Nothing Or y Is Nothing Then Exit Function
    If x.Cells.CountLarge <> 1 Or y.Cells.CountLarge <> 1 Then Exit Function
    If x.Row <> c.Row Or y.Row <> c.Row Then Exit Function
    If x.Column >= d.Column Or y.Column >= d.Column Or x.Column = y.Column Then Exit Function
    If x.Column < y.Column Then Set a = x: Set b = y Else Set a = y: Set b = x
    DeltaPair = True
End Function

' Nearest cell to the left of c whose column holds data (not hidden, and
' has at least one number or formula). Nothing if there is none.
Private Function DataCellLeft(ByVal c As Range, ByVal spacers As Object) As Range
    Dim col As Long
    For col = c.Column - 1 To 1 Step -1
        If Not spacers.Exists(col) Then spacers(col) = IsSpacerColumn(c.Worksheet.Columns(col))
        If Not spacers(col) Then Set DataCellLeft = c.Worksheet.Cells(c.Row, col): Exit Function
    Next col
End Function

Private Function IsSpacerColumn(ByVal colRng As Range) As Boolean
    Dim f As Range
    If colRng.EntireColumn.Hidden Then IsSpacerColumn = True: Exit Function
    If Application.WorksheetFunction.Count(colRng) > 0 Then Exit Function
    On Error Resume Next                            ' no formulas -> error
    Set f = colRng.SpecialCells(xlCellTypeFormulas)
    IsSpacerColumn = (f Is Nothing)
End Function

' The year in the header above c (2025, "FY25", "2025B", "Q1 '25"), or 0;
' atRow = the row it was found in. Looks up to 60 rows up, first one wins.
Public Function YearAbove(ByVal c As Range, Optional ByRef atRow As Long) As Long
    Dim r As Long, v As Variant, s As String, i As Long
    For r = c.Row - 1 To Application.Max(1, c.Row - 60) Step -1
        v = c.Worksheet.Cells(r, c.Column).Value2
        If VarType(v) = vbDouble Then
            If v >= 1990 And v <= 2100 And v = Int(v) Then YearAbove = CLng(v): atRow = r: Exit Function
        ElseIf VarType(v) = vbString Then
            s = UCase$(v)
            For i = 1 To Len(s) - 3                 ' 4-digit year 19xx / 20xx
                If Mid$(s, i, 4) Like "20##" Or Mid$(s, i, 4) Like "19##" Then
                    If Not (Mid$(s, IIf(i > 1, i - 1, 1), 1) Like "#" And i > 1) Then
                        If Not Mid$(s, i + 4, 1) Like "#" Then YearAbove = CLng(Mid$(s, i, 4)): atRow = r: Exit Function
                    End If
                End If
            Next i
            i = InStr(s, "FY"): If i = 0 Then i = InStr(s, "'")
            If i > 0 Then
                s = Mid$(s, i + IIf(Mid$(s, i, 1) = "'", 1, 2), 2)
                If s Like "##" Then YearAbove = 2000 + CLng(s): atRow = r: Exit Function
            End If
        End If
    Next r
End Function

'------------------------------------------------------------------------------
' M03 - EqualsLeft  (Ctrl+Alt+L)
'     Links each selected cell to the cell directly on its left.
'     e.g. select D5:G5 -> D5=C5, E5=D5, F5=E5, G5=F5
'------------------------------------------------------------------------------
Sub EqualsLeft()
    If TypeName(Selection) <> "Range" Then Exit Sub
    Dim tgt As Range, c As Range
    Set tgt = WriteCells(Selection)                             ' whole columns: used rows only
    If tgt Is Nothing Then Exit Sub
    If Not ConfirmBig(tgt, "Equals Left") Then Exit Sub
    BeginMacroWithUndo tgt

    Application.ScreenUpdating = False
    For Each c In tgt.Cells
        If c.Column > 1 Then c.Formula = "=" & c.Offset(0, -1).Address(False, False)
    Next c
    Application.ScreenUpdating = True

    LogAction "EqualsLeft", tgt.Address(False, False)
    RegisterUndo "Equals Left"
End Sub

'------------------------------------------------------------------------------
' M04 - ApplyGrowthRate  (Ctrl+Alt+Shift+G)
'     Inserts formula: =LEFT * (1 + rate). LEFT = the nearest data column on
'     the left, skipping hidden and spacer / label columns (see M02).
'     Type a rate (0.05 or 5%) or click the cell that holds it (locked with $,
'     sheet name added if it's on another sheet).
'------------------------------------------------------------------------------
Sub ApplyGrowthRate()
    If TypeName(Selection) <> "Range" Then Exit Sub
    Dim tgt As Range, c As Range, rate As Variant, rateStr As String, prev As Range, spacers As Object
    Set tgt = WriteCells(Selection)                             ' whole columns: used rows only
    If tgt Is Nothing Then Exit Sub
    If Not ConfirmBig(tgt, "Growth Rate") Then Exit Sub
    Set spacers = CreateObject("Scripting.Dictionary")

    StoreIt rate, UiPick("Enter growth rate (as decimal, e.g., 0.05 for 5%):" & vbCrLf & _
                         "Or click the cell that holds the rate", "Growth Rate", 1 + 8, "0.05")
    If IsObject(rate) Then
        rateStr = RefFrom(tgt, rate.Cells(1, 1), True)          ' locked, sheet-qualified
    ElseIf VarType(rate) = vbBoolean Then
        Exit Sub                                                ' cancelled
    Else
        rateStr = NumText(CDbl(rate))
    End If

    BeginMacroWithUndo tgt
    Application.ScreenUpdating = False
    For Each c In tgt.Cells
        If c.Column > 1 Then
            ' grows the nearest data column on the left (skips hidden / spacer
            ' columns); a run of selected cells still chains left to right
            If c.Column > tgt.Column Then Set prev = c.Offset(0, -1) Else Set prev = DataCellLeft(c, spacers)
            If Not prev Is Nothing Then c.Formula = "=" & prev.Address(False, False) & "*(1+" & rateStr & ")"
        End If
    Next c
    Application.ScreenUpdating = True

    LogAction "GrowthRate", tgt.Address(False, False)
    RegisterUndo "Apply Growth Rate"
End Sub

'------------------------------------------------------------------------------
' M05 - InsertQuickSum  (Ctrl+Alt+=)
' M06 - InsertQuickAverage  (Ctrl+Alt+Shift+=)
'     Select the destination cell, then pick the range (any sheet).
'------------------------------------------------------------------------------
Sub InsertQuickSum()
    InsertQuickFunction "SUM", "Quick SUM"
End Sub

Sub InsertQuickAverage()
    InsertQuickFunction "AVERAGE", "Quick Average"
End Sub

Private Sub InsertQuickFunction(ByVal fn As String, ByVal title As String)
    If TypeName(Selection) <> "Range" Then Exit Sub
    If Selection.Cells.CountLarge <> 1 Then
        UiNote "Quick " & fn & ": select the one cell where the formula goes", True
        Exit Sub
    End If

    Dim host As Range, src As Variant
    Set host = Selection
    StoreIt src, UiPick("Select range to " & fn & ":", title, 8)
    If Not IsObject(src) Then Exit Sub                                ' cancelled

    BeginMacroWithUndo host
    host.Formula = "=" & fn & "(" & RefFrom(host, src) & ")"
    LogAction "Quick" & fn, host.Address(False, False)
    RegisterUndo title
End Sub
