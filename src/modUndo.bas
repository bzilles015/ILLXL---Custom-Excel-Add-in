Attribute VB_Name = "modUndo"

Option Explicit

'==============================================================================
' Module: modUndo
' Purpose: the life of an edit. A command that changes cells does:
'     If Not BeginEdit(cellsItWillWrite) Then Exit Sub
'     ...the edit...
'     EndEdit "Undo name", "LogName"
' BeginEdit snapshots, EndEdit wires Ctrl+Z, and RunCmd calls RollbackEdit
' when a command fails in between.
'==============================================================================

'==== Constants ====
Private Const MAX_UNDO_CELLS As Long = 5000
Private Const UNDO_SHEET As String = "_Undo"           ' scratch sheet inside the add-in

'------------------------------------------------------------------------------
' Undo Buffer
'   Contents (value or formula) are kept per cell in UndoBuffer.
'   Formatting (fill, font, borders, number format, alignment, CF) is kept
'   as a copy of the range on the add-in's hidden _Undo sheet.
'   The buffer remembers its own sheet, so Ctrl+Z still lands on the right
'   sheet after you switch tabs.
'------------------------------------------------------------------------------
Private Type CellState
    Row          As Long
    Col          As Long
    Value        As Variant
    Formula      As String
    SpillChild   As Boolean      ' cell filled by a dynamic-array spill - leave empty on undo
End Type
Private UndoBuffer()    As CellState
Private UndoBufferCount As Long
Private UndoReady       As Boolean          ' True only when the buffer matches the last action
Private UndoSheet       As Object           ' Worksheet (or Chart sheet) the buffer belongs to
Private UndoRange       As Range            ' captured cells (all areas); Nothing = tab only
Private UndoHasFormats  As Boolean          ' False on filtered sheets (Excel copies visible rows only)
Private UndoRules       As Long             ' conditional formatting rules on the range
Private UndoWidths(1 To 2) As Double       ' only Build Bridge widens blank columns
Private UndoTabNone     As Boolean          ' tab had no color before the action
Private UndoTabColor    As Long
Private EditOpen        As Boolean          ' snapshot taken, command not finished yet
Private ScreenWas       As Boolean          ' ScreenUpdating before BeginEdit
Private FailNext        As Boolean          ' tests: make the next EndEdit fail

'------------------------------------------------------------------------------
' Start an edit. writes = the cells the command will change; leave it out when
' that is the whole selection. False = nothing to edit (a shape is selected).
'------------------------------------------------------------------------------
Public Function BeginEdit(Optional ByVal writes As Range) As Boolean
    If writes Is Nothing Then
        If TypeName(Selection) <> "Range" Then Exit Function
    End If
    BeginMacroWithUndo writes
    ResetRefused
    ScreenWas = Application.ScreenUpdating
    Application.ScreenUpdating = False
    BeginEdit = True
End Function

' Finish an edit: screen back on, usage log ("" = none), Ctrl+Z, and a note
' when Excel refused some formula writes.
Public Sub EndEdit(ByVal undoName As String, Optional ByVal logName As String = "", _
                   Optional ByVal logTarget As String = "")
    If FailNext Then FailNext = False: Err.Raise vbObjectError + 715, , "Test failure"
    Application.ScreenUpdating = ScreenWas
    If Len(logName) > 0 Then
        If Len(logTarget) = 0 And TypeName(Selection) = "Range" Then logTarget = Selection.Address(False, False)
        LogAction logName, logTarget
    End If
    RegisterUndo undoName
    ReportRefused undoName
End Sub

' A command failed: put its cells back. True = something was restored.
Public Function RollbackEdit() As Boolean
    If Not EditOpen Then Exit Function
    EditOpen = False
    If UndoRange Is Nothing Then Exit Function
    UndoLastAction
    RollbackEdit = True
End Function

' RunCmd: forget a snapshot left open by an earlier command
Public Sub ForgetEdit()
    EditOpen = False
End Sub

Public Sub TestFailNextEdit()
    FailNext = True
End Sub

'------------------------------------------------------------------------------
' C01 - BeginMacroWithUndo
'     Snapshot the cells a macro is about to change. Defaults to the
'     selection; pass Target when a macro writes outside it (e.g. headers).
'     Also remembers the sheet tab color. Over MAX_UNDO_CELLS: no snapshot,
'     and RegisterUndo then skips, so Ctrl+Z can never replay an old action.
'------------------------------------------------------------------------------
Sub BeginMacroWithUndo(Optional ByVal Target As Range)
    EnsureSettings                                  ' presets loaded (e.g. after a VBA reset)
    UndoReady = False                               ' disarm any older snapshot
    EditOpen = False
    UndoBufferCount = 0
    Set UndoRange = Nothing
    UndoWidths(1) = 0
    UndoWidths(2) = 0

    On Error GoTo Fail
    Set UndoSheet = ActiveSheet
    UndoTabNone = (UndoSheet.Tab.ColorIndex = xlColorIndexNone)
    If Not UndoTabNone Then UndoTabColor = UndoSheet.Tab.Color

    If Target Is Nothing Then
        If TypeName(Selection) = "Range" Then Set Target = Selection
    End If
    If Not Target Is Nothing Then
        If Target.Cells.CountLarge > MAX_UNDO_CELLS Then
            FlashStatus "ILLXL: over " & Format$(MAX_UNDO_CELLS, "#,##0") & " cells - this action can't be undone with Ctrl+Z."
            Exit Sub
        End If
        Set UndoSheet = Target.Worksheet

        UndoRules = Target.FormatConditions.Count

        '-- 1) Formatting: copy each area to the same address on _Undo
        '      (skipped on filtered sheets - contents are still undone)
        Dim scratch As Worksheet, area As Range, c As Range
        Set scratch = ThisWorkbook.Worksheets(UNDO_SHEET)
        scratch.Cells.Clear
        UndoHasFormats = Not UndoSheet.FilterMode
        If UndoHasFormats Then
            For Each area In Target.Areas
                area.Copy Destination:=scratch.Range(area.Address)
            Next area
            scratch.Cells.ClearContents             ' keep the formats, drop copied formulas
        End If

        '-- 2) Contents: formula or value for every cell. Read a whole area at a time
        '      (one COM call, not five per cell); spill children need a per-cell
        '      look only when the range touches a spill at all.
        Dim anySpill As Boolean, ar As Range, nr As Long, nc As Long, r As Long, k As Long
        Dim vals As Variant, fmls As Variant, hf As Variant, isF() As Boolean, anyF As Boolean
        On Error Resume Next                        ' HasSpill needs Excel 365
        Dim sp As Variant
        sp = Target.HasSpill                        ' Null = some cells spill, some don't
        If Err.Number = 0 Then anySpill = IsNull(sp) Or (sp = True)
        On Error GoTo Fail
        ReDim UndoBuffer(1 To CLng(Target.Cells.CountLarge))
        For Each area In Target.Areas
            nr = area.Rows.Count: nc = area.Columns.Count
            vals = AreaArray(area.Value2, nr, nc)
            hf = area.HasFormula
            ReDim isF(1 To nr, 1 To nc)
            anyF = False
            If IsNull(hf) Then                      ' mixed: mark just the formula cells
                Dim fc As Range
                Set fc = Nothing
                On Error Resume Next
                Set fc = area.SpecialCells(xlCellTypeFormulas)
                On Error GoTo Fail
                If Not fc Is Nothing Then
                    For Each ar In fc.Areas
                        For Each c In ar.Cells
                            isF(c.Row - area.Row + 1, c.Column - area.Column + 1) = True
                        Next c
                    Next ar
                    anyF = True
                End If
            ElseIf hf Then
                For r = 1 To nr: For k = 1 To nc: isF(r, k) = True: Next k: Next r
                anyF = True
            End If
            If anyF Then fmls = AreaArray(AreaFormulas(area), nr, nc)
            For r = 1 To nr
                For k = 1 To nc
                    UndoBufferCount = UndoBufferCount + 1
                    With UndoBuffer(UndoBufferCount)
                        .Row = area.Row + r - 1
                        .Col = area.Column + k - 1
                        If anySpill Then .SpillChild = IsSpillChild(UndoSheet.Cells(.Row, .Col))
                        If isF(r, k) Then
                            .Formula = CStr(fmls(r, k))
                        Else
                            .Formula = ""
                            .Value = vals(r, k)
                        End If
                    End With
                Next k
            Next r
        Next area
        Set UndoRange = Target
    End If

    UndoReady = True
    EditOpen = True
    Exit Sub
Fail:
    UndoReady = False
    UndoBufferCount = 0
End Sub

'------------------------------------------------------------------------------
Public Function BeginBridgeUndo(ByVal target As Range) As Boolean
    BeginMacroWithUndo target
    BeginBridgeUndo = UndoReady And UndoHasFormats
    If Not BeginBridgeUndo Then UndoReady = False
End Function

Public Sub WidenBridgeColumn(ByVal position As Long, ByVal minWidth As Double)
    With UndoRange.Columns(position).EntireColumn
        If .ColumnWidth >= minWidth Then Exit Sub
        If Application.CountA(.Cells) <> 0 Then Exit Sub
        UndoWidths(position) = .ColumnWidth
        .ColumnWidth = minWidth
    End With
End Sub

' C02 - RegisterUndo
'     Wires Ctrl+Z to UndoLastAction - only when a fresh snapshot exists.
'------------------------------------------------------------------------------
Sub RegisterUndo(ByVal MacroName As String)
    EditOpen = False
    If Not UndoReady Then Exit Sub
    Application.OnUndo "Undo " & MacroName, _
        "'" & ThisWorkbook.Name & "'!UndoLastAction"
End Sub

'------------------------------------------------------------------------------
' C03 - UndoLastAction
'     Puts back formatting, then contents, then the tab color.
'------------------------------------------------------------------------------
Sub UndoLastAction()
    If Not UndoReady Then Exit Sub
    UndoReady = False                               ' one undo per snapshot
    EditOpen = False

    Dim scratch As Worksheet, area As Range, c As Range, i As Long
    On Error GoTo Gone
    Dim probe As String: probe = UndoSheet.Name     ' errors if the workbook was closed
    On Error GoTo 0
    Dim previousScreen As Boolean
    previousScreen = Application.ScreenUpdating
    Application.ScreenUpdating = False

    If Not UndoRange Is Nothing Then
        '-- 1) Formatting back (this also empties the cells)
        Set scratch = ThisWorkbook.Worksheets(UNDO_SHEET)
        On Error Resume Next                        ' e.g. part of a legacy array formula
        If UndoHasFormats Then
            ' Copy Destination keeps rules the command added, so clear them first
            If UndoRange.FormatConditions.Count <> UndoRules Then UndoRange.FormatConditions.Delete
            For Each area In UndoRange.Areas
                scratch.Range(area.Address).Copy Destination:=area
            Next area
        End If

        For i = 1 To 2
            If UndoWidths(i) > 0 Then UndoRange.Columns(i).EntireColumn.ColumnWidth = UndoWidths(i)
        Next i

        '-- 2) Contents back: one write per area, then check what came back; any cell
        '      that didn't (or an area with spill children) goes one cell at a time
        Dim pos As Long, n As Long
        For Each area In UndoRange.Areas
            n = area.Rows.Count * area.Columns.Count
            If Not RestoreAreaFast(area, pos) Then
                For i = pos + 1 To pos + n: RestoreCell i: Next i
            End If
            pos = pos + n
        Next area
        On Error GoTo 0
    End If

    '-- 3) Tab color back
    On Error Resume Next
    If UndoTabNone Then
        UndoSheet.Tab.ColorIndex = xlColorIndexNone
    Else
        UndoSheet.Tab.Color = UndoTabColor
    End If
    Application.ScreenUpdating = previousScreen
    On Error GoTo 0

    ThisWorkbook.Worksheets(UNDO_SHEET).Cells.Clear
    UndoBufferCount = 0
    Exit Sub
Gone:
    UiNote "Nothing to undo - the sheet from the last ILLXL action is closed", True
End Sub

'--- Undo helpers -------------------------------------------------------------
' Put one area's contents back with a single write. False = nothing was written
' (spill children inside, or Excel refused the write): do the area cell by cell.
Private Function RestoreAreaFast(ByVal area As Range, ByVal pos As Long) As Boolean
    Dim nr As Long, nc As Long, r As Long, k As Long, i As Long
    nr = area.Rows.Count: nc = area.Columns.Count
    For i = pos + 1 To pos + nr * nc
        If UndoBuffer(i).SpillChild Then Exit Function
    Next i

    Dim w() As Variant, needFix() As Boolean
    ReDim w(1 To nr, 1 To nc): ReDim needFix(1 To nr, 1 To nc)
    For r = 1 To nr
        For k = 1 To nc
            With UndoBuffer(pos + (r - 1) * nc + k)
                If Len(.Formula) > 0 Then
                    w(r, k) = .Formula
                ElseIf IsEmpty(.Value) Then
                    ' stays empty
                ElseIf IsError(.Value) Then
                    needFix(r, k) = True
                ElseIf VarType(.Value) = vbString Then
                    If Left$(.Value, 1) = "=" Then needFix(r, k) = True Else w(r, k) = .Value
                Else
                    w(r, k) = .Value
                End If
            End With
        Next k
    Next r

    On Error GoTo Refused
    area.Formula2 = w
    On Error GoTo 0

    Dim gv As Variant, gf As Variant
    gv = AreaArray(area.Value2, nr, nc)
    gf = AreaArray(AreaFormulas(area), nr, nc)
    For r = 1 To nr
        For k = 1 To nc
            With UndoBuffer(pos + (r - 1) * nc + k)
                If Len(.Formula) > 0 Then
                    If CStr(gf(r, k)) <> .Formula Then needFix(r, k) = True
                ElseIf Not IsEmpty(.Value) And Not needFix(r, k) Then
                    If VarType(gv(r, k)) <> VarType(.Value) Then
                        needFix(r, k) = True               ' "00123" became a number, a date, ...
                    ElseIf IsError(gv(r, k)) Then
                        needFix(r, k) = True
                    ElseIf VarType(.Value) = vbString Then
                        If StrComp(gv(r, k), .Value, vbBinaryCompare) <> 0 Then needFix(r, k) = True
                    ElseIf gv(r, k) <> .Value Then
                        needFix(r, k) = True
                    End If
                End If
            End With
        Next k
    Next r
    For r = 1 To nr
        For k = 1 To nc
            If needFix(r, k) Then RestoreCell pos + (r - 1) * nc + k
        Next k
    Next r
    RestoreAreaFast = True
    Exit Function
Refused:
    Err.Clear
End Function

' One cell of the buffer, the slow way (also what the fast write falls back to)
Private Sub RestoreCell(ByVal i As Long)
    Dim c As Range
    On Error Resume Next                            ' e.g. part of a legacy array formula
    With UndoBuffer(i)
        Set c = UndoSheet.Cells(.Row, .Col)
        If .SpillChild Then
            ' leave empty so the parent formula can spill again
        ElseIf Len(.Formula) > 0 Then
            SetFormula c, .Formula
        ElseIf IsEmpty(.Value) Then
            If Not UndoHasFormats Then c.ClearContents  ' (the format copy already emptied it)
        Else
            c.Value2 = .Value
            ' text that looks like a number ("00123") must stay text
            If VarType(.Value) = vbString And VarType(c.Value2) <> vbString Then
                c.Value2 = "'" & .Value
            End If
        End If
    End With
End Sub

' A one-cell Range returns a scalar, not an array: make both shapes the same
Private Function AreaArray(ByVal v As Variant, ByVal nr As Long, ByVal nc As Long) As Variant
    If Not IsArray(v) Then
        Dim one(1 To 1, 1 To 1) As Variant
        one(1, 1) = v
        AreaArray = one
    Else
        AreaArray = v
    End If
End Function

Private Function AreaFormulas(ByVal area As Range) As Variant
    On Error Resume Next
    AreaFormulas = area.Formula2                    ' keeps dynamic arrays intact (365)
    If Err.Number <> 0 Then Err.Clear: AreaFormulas = area.Formula   ' older Excel
End Function

Private Function IsSpillChild(ByVal c As Range) As Boolean
    On Error Resume Next                            ' HasSpill needs Excel 365
    If c.HasSpill Then IsSpillChild = (c.SpillParent.Address <> c.Address)
End Function
