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
    Address      As String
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

        '-- 2) Contents: formula or value for every cell
        ReDim UndoBuffer(1 To CLng(Target.Cells.CountLarge))
        For Each c In Target.Cells
            UndoBufferCount = UndoBufferCount + 1
            With UndoBuffer(UndoBufferCount)
                .Address = c.Address
                .SpillChild = IsSpillChild(c)
                If c.HasFormula Then
                    .Formula = FormulaOf(c)
                Else
                    .Formula = ""
                    .Value = c.Value2
                End If
            End With
        Next c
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

        '-- 2) Contents back
        For i = 1 To UndoBufferCount
            With UndoBuffer(i)
                Set c = UndoSheet.Range(.Address)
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
        Next i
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
Private Function IsSpillChild(ByVal c As Range) As Boolean
    On Error Resume Next                            ' HasSpill needs Excel 365
    If c.HasSpill Then IsSpillChild = (c.SpillParent.Address <> c.Address)
End Function
