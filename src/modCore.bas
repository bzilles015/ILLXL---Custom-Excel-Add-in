Attribute VB_Name = "modCore"

Option Explicit

'  +=============================================================+
'  |   I  L  L  X  L   --   The Illest Excel Add-In             |
'  |   50+ Shortcuts  .  Zero Cost  .  All ILL                   |
'  |   github.com/bzilles015                                     |
'  +=============================================================+


'==============================================================================
' Module: modCore (Cxx)
' Purpose: small shared commands and helpers (logging, reference conversion,
'   go-to-next, style cleanup). the edit lifecycle and undo are modUndo, formula writes modRewrite, Performance Mode is modPerf,
'   the Cycle engine is modCycle.
'
' Public entry points:
'   C04 - LogAction
'   C05 - MakeRefsAbsolute         C06 - MakeRefsRelative
'   C07 - GoToNextBlank            C08 - GoToNextError
'   C09 - BreakExternalLinksInSelection  (retired - commented out)
'   C12 - RemoveUnusedStyles
'   C13 - ToggleErrorChecking
'   C14 - IsNumberCell (helper)    C15 - SpecialCellsIn (helper)
' (C01-C03 BeginMacroWithUndo / RegisterUndo / UndoLastAction are in modUndo;
'  C10-C11 PerformanceModeOn / Off are in modPerf.)
'==============================================================================

'==== Constants ====
Public Const ILLXL_VERSION As String = "dev"           ' stamped by build.ps1 (-Version)


'------------------------------------------------------------------------------
' Auto_Close - Cleanup when the add-in unloads or Excel closes
'------------------------------------------------------------------------------
Sub Auto_Close()
    If IsPerfMode() Then PerformanceModeOff     ' never leave Excel in manual calc
    UnbindAllKeys                           ' give Excel its own shortcuts back
End Sub

'------------------------------------------------------------------------------
' C04 - LogAction - note what a command touched in its usage.csv row
'     (modUi Q07). It used to write to a hidden sheet in the add-in, which
'     was never saved, so the history vanished when Excel closed.
'------------------------------------------------------------------------------
Sub LogAction(ByVal actionName As String, ByVal Target As String)
    UsageNote actionName & " " & Target
End Sub

'------------------------------------------------------------------------------
' C05 - MakeRefsAbsolute  (Ctrl+Alt+Shift+A)   A1 -> $A$1
' C06 - MakeRefsRelative  (Ctrl+Alt+Shift+R)   $A$1 -> A1
'     Formula cells only. Excel can't convert formulas over 255 characters -
'     those are skipped and counted, the rest still convert.
'------------------------------------------------------------------------------
Sub MakeRefsAbsolute()
    ConvertRefs xlAbsolute, "Make Refs Absolute"
End Sub

Sub MakeRefsRelative()
    ConvertRefs xlRelative, "Make Refs Relative"
End Sub

Private Sub ConvertRefs(ByVal toType As XlReferenceType, ByVal undoName As String)
    If TypeName(Selection) <> "Range" Then Exit Sub
    Dim formulas As Range, c As Range, f As Variant, skipped As Long
    Set formulas = SpecialCellsIn(Selection, xlCellTypeFormulas)
    If formulas Is Nothing Then Exit Sub
    BeginEdit formulas
    For Each c In formulas.Cells
        f = ""
        On Error Resume Next
        f = Application.ConvertFormula(FormulaOf(c), xlA1, xlA1, toType)
        On Error GoTo 0
        If VarType(f) <> vbString Then                  ' Excel returns an error value
            skipped = skipped + 1
        ElseIf Len(f) = 0 Then
            skipped = skipped + 1
        ElseIf f <> FormulaOf(c) Then
            SetFormula c, CStr(f)
        End If
    Next c
    EndEdit undoName, undoName
    If skipped > 0 Then UiNote undoName & ": done, but " & skipped & " formula(s) over 255 characters were left as they were", True
End Sub

'------------------------------------------------------------------------------
' C07 - GoToNextBlank  (Ctrl+Alt+Shift+N)
' C08 - GoToNextError  (Ctrl+Alt+Shift+E)
'     Jump to the next blank / error cell after the active cell, row by row,
'     wrapping to the top. With a range selected it searches that range and
'     keeps it selected (so you can keep pressing); with one cell selected it
'     searches the whole used area of the sheet.
'------------------------------------------------------------------------------
Sub GoToNextBlank()
    If TypeName(Selection) <> "Range" Then Exit Sub
    JumpToNext SpecialCellsIn(SearchArea(), xlCellTypeBlanks)
End Sub

Sub GoToNextError()
    If TypeName(Selection) <> "Range" Then Exit Sub
    Dim f As Range, k As Range
    Set f = SpecialCellsIn(SearchArea(), xlCellTypeFormulas, xlErrors)   ' #REF! from formulas
    Set k = SpecialCellsIn(SearchArea(), xlCellTypeConstants, xlErrors)  ' typed #N/A
    If f Is Nothing Then
        Set f = k
    ElseIf Not k Is Nothing Then
        Set f = Union(f, k)
    End If
    JumpToNext f
End Sub

Private Function SearchArea() As Range
    If Selection.Cells.CountLarge = 1 Then Set SearchArea = ActiveSheet.UsedRange Else Set SearchArea = Selection
End Function

' First target after the active cell (row by row), else the first one overall
Private Sub JumpToNext(ByVal targets As Range)
    Dim a As Range, c As Range, best As Range, first As Range, r0 As Long, c0 As Long
    If targets Is Nothing Then Beep: Exit Sub
    r0 = ActiveCell.Row: c0 = ActiveCell.Column
    For Each a In targets.Areas
        For Each c In a.Cells
            If IsBefore(c, first) Then Set first = c
            If c.Row > r0 Or (c.Row = r0 And c.Column > c0) Then
                If IsBefore(c, best) Then Set best = c
            End If
        Next c
    Next a
    If best Is Nothing Then Set best = first                 ' wrap to the top
    If Selection.Cells.CountLarge = 1 Then best.Select Else best.Activate
End Sub

Private Function IsBefore(ByVal c As Range, ByVal other As Range) As Boolean
    If other Is Nothing Then IsBefore = True: Exit Function
    IsBefore = (c.Row < other.Row) Or (c.Row = other.Row And c.Column < other.Column)
End Function

'------------------------------------------------------------------------------
' C09 - BreakExternalLinksInSelection  (retired)
'     Treated any "[" as an external link, so table formulas such as
'     =SUM(tblSales[Amount]) were turned into values. Not used - kept for
'     reference. Data > Edit Links > Break Link does this safely.
'------------------------------------------------------------------------------
'Sub BreakExternalLinksInSelection()
'    If TypeName(Selection) <> "Range" Then Exit Sub
'    BeginMacroWithUndo
'    Dim c As Range, f As String
'    For Each c In Selection.Cells
'        If c.HasFormula Then
'            f = c.Formula
'            If InStr(1, f, "[", vbTextCompare) > 0 Or InStr(1, f, "http", vbTextCompare) > 0 Then
'                c.Value = c.Value
'            End If
'        End If
'    Next c
'    LogAction "BreakExtLinks", Selection.Address(False, False)
'    RegisterUndo "Break External Links"
'End Sub

'------------------------------------------------------------------------------
' C12 - RemoveUnusedStyles
'     Workbook cleanup - deletes custom cell styles that no cell uses.
'     Built-in styles and any style in use are kept. Asks first.
'------------------------------------------------------------------------------
Sub RemoveUnusedStyles()
    If ActiveWorkbook Is Nothing Then Exit Sub
    Dim used As Object, ws As Worksheet, i As Long, removeCount As Long, sty As Style, locked As String

    ' Excel refuses to delete ANY style while a sheet in the workbook is protected
    For Each ws In ActiveWorkbook.Worksheets
        If ws.ProtectContents Then locked = locked & vbCrLf & "   " & ws.Name
    Next ws
    If Len(locked) > 0 Then
        UiMsg "Excel can't delete styles while these sheets are protected:" & locked & vbCrLf & vbCrLf & _
              "Unprotect them (Review > Unprotect Sheet), run Clean Up Styles, then protect them again.", vbExclamation
        Exit Sub
    End If

    If UiMsg("Delete custom cell styles that no cell in '" & ActiveWorkbook.Name & _
             "' uses?" & vbCrLf & "Built-in styles and styles in use are kept.", _
             vbOKCancel + vbQuestion) <> vbOK Then Exit Sub

    Set used = CreateObject("Scripting.Dictionary")
    used.CompareMode = vbTextCompare

    ' 1) Collect every style actually applied to a cell
    For Each ws In ActiveWorkbook.Worksheets
        Application.StatusBar = "ILLXL: scanning styles on " & ws.Name & "..."
        CollectStyles ws.UsedRange, used
    Next ws

    ' 2) Delete the custom ones nobody uses (backwards - the collection shrinks)
    On Error Resume Next
    For i = ActiveWorkbook.Styles.count To 1 Step -1
        Set sty = ActiveWorkbook.Styles(i)
        If Not sty.BuiltIn Then
            If Not used.Exists(sty.Name) Then
                sty.Delete
                If Err.Number = 0 Then removeCount = removeCount + 1
                Err.Clear
            End If
        End If
    Next i
    On Error GoTo 0

    UiNote "Clean Up Styles: removed " & Format$(removeCount, "#,##0") & " unused custom styles"
    LogAction "RemoveStyles", CStr(removeCount)
End Sub

' Splits the range in half until each piece has one style - fast on big
' sheets because most of a model is a single style (Normal).
Private Sub CollectStyles(ByVal rng As Range, ByVal used As Object)
    Dim half As Long
    If TypeName(rng.Style) = "Style" Then                ' mixed styles = Nothing/Null in VBA
        used(rng.Style.Name) = True
    ElseIf rng.Rows.count > 1 Then
        half = rng.Rows.count \ 2
        CollectStyles rng.Resize(half), used
        CollectStyles rng.Offset(half).Resize(rng.Rows.count - half), used
    Else
        half = rng.Columns.count \ 2
        CollectStyles rng.Resize(, half), used
        CollectStyles rng.Offset(, half).Resize(, rng.Columns.count - half), used
    End If
End Sub

'------------------------------------------------------------------------------
' C13 - ToggleErrorChecking     Ctrl+Alt+Shift+K
'     Remove green triangles when you need a presentation ready
'------------------------------------------------------------------------------
Sub ToggleErrorChecking()
    With Application.ErrorCheckingOptions
        .BackgroundChecking = Not .BackgroundChecking
        FlashStatus IIf(.BackgroundChecking, "ILLXL: error checking ON", "ILLXL: error checking OFF")
    End With
End Sub

'------------------------------------------------------------------------------
' C14 - IsNumberCell
'     True only for real numbers - blanks, text and dates return False.
'     (VBA's IsNumeric says True for a blank cell, which turned blanks into 0.)
'------------------------------------------------------------------------------
Public Function IsNumberCell(ByVal c As Range) As Boolean
    Select Case VarType(c.Value)
        Case vbDouble, vbCurrency, vbInteger, vbLong, vbSingle, vbDecimal
            IsNumberCell = True
    End Select
End Function

'------------------------------------------------------------------------------
' C15 - SpecialCellsIn
'     SpecialCells kept inside rng. Excel's SpecialCells on a SINGLE cell
'     searches the whole sheet - this trims the result back to rng.
'     Returns Nothing when no cells match.
'------------------------------------------------------------------------------
Public Function SpecialCellsIn(ByVal rng As Range, ByVal cellType As XlCellType, _
                               Optional ByVal valueType As Variant) As Range
    Dim hit As Range
    On Error Resume Next
    If IsMissing(valueType) Then
        Set hit = rng.SpecialCells(cellType)
    Else
        Set hit = rng.SpecialCells(cellType, valueType)
    End If
    On Error GoTo 0
    If Not hit Is Nothing Then Set SpecialCellsIn = Intersect(rng, hit)
End Function

