Attribute VB_Name = "modSheets"

Option Explicit

'==============================================================================
' Module: modSheets (Wxx) - workbook helpers
'
'   W01 - UnhideAll                 every hidden sheet, row and column in the
'                                   workbook (filters are cleared so filtered
'                                   rows show too). Protected sheets are skipped.
'   W02 - ToggleGridlinesAll        gridlines off on every sheet (on again if
'                                   this sheet's are already off)
'   W03 - CopyCellAddress           '[Book.xlsx]Sheet'!A1 to the clipboard,
'                                   for review notes
'
'   None of these go through ILLXL's Ctrl+Z (they change no cell values).
'
'   (No "remove unused number formats": Excel already drops every custom
'   format nothing uses each time it saves - tested 12-01.)
'==============================================================================

'==== clipboard (W03) ====
Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal dst As LongPtr, ByVal src As LongPtr, ByVal n As LongPtr)

Private LastCopied As String                ' what W03 put on the clipboard (tests read it)

'==============================================================================
' W01 - UnhideAll
'==============================================================================
Sub UnhideAll()
    Dim wb As Workbook, sh As Object, ws As Worksheet, nSheets As Long, nVery As Long
    Dim nRows As Long, nCols As Long, nOn As Long, nFilt As Long, locked As String, msg As String
    Dim r As Long, c As Long

    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    Application.ScreenUpdating = False

    If wb.ProtectStructure Then
        locked = "workbook structure"
    Else
        For Each sh In wb.Sheets
            If sh.Visible <> xlSheetVisible Then
                If sh.Visible = xlSheetVeryHidden Then nVery = nVery + 1
                sh.Visible = xlSheetVisible
                nSheets = nSheets + 1
            End If
        Next sh
    End If

    For Each ws In wb.Worksheets
        If ws.ProtectContents Then
            locked = locked & IIf(Len(locked) > 0, ", ", "") & ws.Name
        Else
            If ws.FilterMode Then ws.ShowAllData: nFilt = nFilt + 1
            r = HiddenCount(ws.Columns(1)): c = HiddenCount(ws.Rows(1))
            If r > 0 Then ws.Rows.Hidden = False
            If c > 0 Then ws.Columns.Hidden = False
            If r + c > 0 Then nOn = nOn + 1
            nRows = nRows + r: nCols = nCols + c
        End If
    Next ws
    Application.ScreenUpdating = True

    If nSheets + nRows + nCols + nFilt = 0 Then
        msg = "Unhide All: nothing hidden"
    Else
        msg = "Unhide All: " & nSheets & " sheet" & IIf(nSheets = 1, "", "s")
        If nVery > 0 Then msg = msg & " (" & nVery & " very hidden)"
        msg = msg & ", " & Format$(nRows, "#,##0") & " rows, " & Format$(nCols, "#,##0") & " columns"
        If nOn > 0 Then msg = msg & " on " & nOn & " sheet" & IIf(nOn = 1, "", "s")
        If nFilt > 0 Then msg = msg & ", " & nFilt & " filter" & IIf(nFilt = 1, "", "s") & " cleared"
    End If
    If Len(locked) > 0 Then msg = msg & "   Protected, skipped: " & locked
    UiNote msg, (nSheets + nRows + nCols + nFilt = 0)
    LogAction "UnhideAll", nSheets & "/" & nRows & "/" & nCols
End Sub

' Hidden cells in one full row / column of the sheet
Private Function HiddenCount(ByVal line As Range) As Long
    Dim vis As Range
    On Error Resume Next                            ' everything hidden = no visible cells
    Set vis = line.SpecialCells(xlCellTypeVisible)
    On Error GoTo 0
    If vis Is Nothing Then HiddenCount = line.Cells.Count Else HiddenCount = line.Cells.Count - vis.Cells.Count
End Function

'==============================================================================
' W02 - ToggleGridlinesAll
'==============================================================================
Sub ToggleGridlinesAll()
    Dim win As Window, sv As Object, turnOn As Boolean, n As Long
    Set win = ActiveWindow
    If win Is Nothing Then Exit Sub
    ' on or off: this sheet decides - or the first worksheet when a chart sheet is showing
    If TypeName(ActiveSheet) = "Worksheet" Then
        turnOn = Not win.DisplayGridlines
    Else
        For Each sv In win.SheetViews
            If TypeName(sv) = "WorksheetView" Then turnOn = Not sv.DisplayGridlines: Exit For
        Next sv
    End If
    For Each sv In win.SheetViews
        If TypeName(sv) = "WorksheetView" Then sv.DisplayGridlines = turnOn: n = n + 1
    Next sv
    UiNote "Gridlines " & IIf(turnOn, "on", "off") & " on all " & n & " sheets"
    LogAction "Gridlines", IIf(turnOn, "on", "off")
End Sub

'==============================================================================
' W03 - CopyCellAddress
'==============================================================================
Sub CopyCellAddress()
    Dim s As String
    If TypeName(Selection) <> "Range" Then Exit Sub
    s = Selection.Address(False, False, xlA1, True)  ' [Book.xlsx]Sheet1!A1 (quoted when needed)
    LastCopied = s
    If Not UiTesting Then SetClipboardText s
    UiNote "Copied: " & s
    LogAction "CopyAddress", s
End Sub

Public Function LastCopiedAddress() As String
    LastCopiedAddress = LastCopied
End Function

Private Sub SetClipboardText(ByVal s As String)
    Dim h As LongPtr, p As LongPtr, bytes As Long
    bytes = (Len(s) + 1) * 2
    h = GlobalAlloc(&H42, bytes)                    ' moveable + zeroed (ends in a null)
    If h = 0 Then Exit Sub
    p = GlobalLock(h)
    CopyMemory p, StrPtr(s), Len(s) * 2
    GlobalUnlock h
    If OpenClipboard(0) = 0 Then GlobalFree h: Exit Sub
    EmptyClipboard
    If SetClipboardData(13, h) = 0 Then GlobalFree h       ' 13 = CF_UNICODETEXT; Windows owns h after this
    CloseClipboard
End Sub
