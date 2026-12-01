Attribute VB_Name = "modReview"

Option Explicit

'==============================================================================
' Module: modReview (Vxx) - reviewing and sending a model
'
'   V01 - DistinctFormulas   a report sheet "ILLXL Formulas": each sheet's
'                            formulas grouped by pattern (the same formula
'                            copied across is ONE pattern), with how many
'                            cells use it and where. 20,000 formulas become
'                            a few hundred lines to read. Patterns used once
'                            and patterns with a typed-in number are flagged.
'   V02 - PrepareToShare     before a model leaves the building: lists what
'                            it will change (gridlines, comments / notes,
'                            personal info, every sheet to A1) and what you
'                            should check (hidden sheets, links, error cells,
'                            ILLXL report sheets), then does it - optionally
'                            saving a values-only copy next to the file.
'==============================================================================

Private Const FORMULAS_SHEET As String = "ILLXL Formulas"
Private Const SCAN_ROWS As Long = 5000          ' formulas are read this many rows at a time
Private Const WHERE_MAX As Long = 6             ' cell addresses listed per pattern

'==============================================================================
' V01 - DistinctFormulas
'==============================================================================
Sub DistinctFormulas()
    Dim wb As Workbook, ws As Worksheet, pats As Collection
    Dim nForm As Long, nPat As Long, nOnce As Long, nHard As Long, t As Double

    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    t = Timer
    Set pats = New Collection                       ' Array(sheet, count, first cell, its formula, where)
    For Each ws In wb.Worksheets
        If Left$(ws.Name, 6) <> "ILLXL " Then
            Application.StatusBar = "ILLXL: reading formulas on " & ws.Name & "..."
            nForm = nForm + ScanSheet(ws, pats)
        End If
    Next ws
    Application.StatusBar = False
    If nForm = 0 Then UiNote "Distinct formulas: no formulas in " & wb.Name, True: Exit Sub

    WriteFormulasReport wb, pats, nForm, nPat, nOnce, nHard
    UiNote "Distinct formulas: " & Format$(nForm, "#,##0") & " formulas = " & Format$(nPat, "#,##0") & _
           " patterns (" & Format$(nOnce, "#,##0") & " used once, " & Format$(nHard, "#,##0") & " with a typed-in number)  " & _
           Format$(Timer - t, "0.0") & "s"
    LogAction "DistinctFormulas", nForm & " -> " & nPat
End Sub

' Adds this sheet's patterns (in reading order: by first row, then column). Returns the formula count.
Private Function ScanSheet(ByVal ws As Worksheet, ByVal pats As Collection) As Long
    Dim f As Range, ar As Range, blk As Range, v As Variant, idx As Object, cell As Range
    Dim r0 As Long, h As Long, r As Long, c As Long, s As String, k As Long, n As Long, i As Long
    Dim cnt() As Long, firstA() As String, firstF() As String, where() As String, pos() As Double, ord() As Long

    Set f = SpecialCellsIn(ws.UsedRange, xlCellTypeFormulas)
    If f Is Nothing Then Exit Function
    Set idx = CreateObject("Scripting.Dictionary")
    ReDim cnt(1 To 64): ReDim firstA(1 To 64): ReDim firstF(1 To 64): ReDim where(1 To 64): ReDim pos(1 To 64)
    For Each ar In f.Areas
        For r0 = 1 To ar.Rows.Count Step SCAN_ROWS
            h = ar.Rows.Count - r0 + 1
            If h > SCAN_ROWS Then h = SCAN_ROWS
            Set blk = ar.Rows(r0).Resize(h)
            If blk.Cells.CountLarge = 1 Then
                ReDim v(1 To 1, 1 To 1): v(1, 1) = blk.FormulaR1C1
            Else
                v = blk.FormulaR1C1
            End If
            For r = 1 To UBound(v, 1)
                For c = 1 To UBound(v, 2)
                    s = v(r, c)
                    ScanSheet = ScanSheet + 1
                    If idx.Exists(s) Then
                        k = idx(s)
                        cnt(k) = cnt(k) + 1
                        If cnt(k) <= WHERE_MAX Then
                            where(k) = where(k) & ", " & blk.Cells(r, c).Address(False, False)
                        ElseIf cnt(k) = WHERE_MAX + 1 Then
                            where(k) = where(k) & ", ..."
                        End If
                    Else
                        n = n + 1
                        If n > UBound(cnt) Then
                            ReDim Preserve cnt(1 To 2 * n): ReDim Preserve firstA(1 To 2 * n): ReDim Preserve firstF(1 To 2 * n)
                            ReDim Preserve where(1 To 2 * n): ReDim Preserve pos(1 To 2 * n)
                        End If
                        Set cell = blk.Cells(r, c)
                        idx.Add s, n
                        cnt(n) = 1
                        firstA(n) = cell.Address(False, False)
                        firstF(n) = cell.Formula
                        where(n) = firstA(n)
                        pos(n) = CDbl(cell.Row) * 20000 + cell.Column
                    End If
                Next c
            Next r
        Next r0
    Next ar

    ' areas can come in any order: sort the patterns by their first cell
    ReDim ord(1 To n)
    For i = 1 To n: ord(i) = i: Next i
    SortByKey ord, pos, 1, n
    For i = 1 To n
        k = ord(i)
        pats.Add Array(ws.Name, cnt(k), firstA(k), firstF(k), where(k))
    Next i
End Function

' Quicksort of the index list ord by key(ord(i))
Private Sub SortByKey(ByRef ord() As Long, ByRef key() As Double, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, p As Double, t As Long
    If lo >= hi Then Exit Sub
    i = lo: j = hi: p = key(ord((lo + hi) \ 2))
    Do While i <= j
        Do While key(ord(i)) < p: i = i + 1: Loop
        Do While key(ord(j)) > p: j = j - 1: Loop
        If i <= j Then t = ord(i): ord(i) = ord(j): ord(j) = t: i = i + 1: j = j - 1
    Loop
    SortByKey ord, key, lo, j
    SortByKey ord, key, i, hi
End Sub

Private Sub WriteFormulasReport(ByVal wb As Workbook, ByVal pats As Collection, ByVal nForm As Long, _
                                ByRef nPat As Long, ByRef nOnce As Long, ByRef nHard As Long)
    Dim rep As Worksheet, out() As Variant, p As Variant, r As Long, flag As String, cnt As Object

    ' a pattern used once is only odd when its sheet has repeating patterns
    Set cnt = CreateObject("Scripting.Dictionary")
    For Each p In pats
        If p(1) > 1 Then cnt(p(0)) = True
    Next p

    nPat = pats.Count
    ReDim out(1 To nPat, 1 To 6)
    For Each p In pats
        r = r + 1
        flag = ""
        If p(1) = 1 And cnt.Exists(p(0)) Then flag = "Used once": nOnce = nOnce + 1
        If HasTypedNumber(CStr(p(3))) Then
            flag = flag & IIf(Len(flag) > 0, ", ", "") & "Typed-in number": nHard = nHard + 1
        End If
        out(r, 1) = "'" & p(0)
        out(r, 2) = "=HYPERLINK(""#'" & Replace(p(0), "'", "''") & "'!" & p(2) & """,""" & p(2) & """)"
        out(r, 3) = p(1)
        out(r, 4) = flag
        out(r, 5) = "'" & Left$(p(3), 2000)
        out(r, 6) = "'" & p(4)
    Next p

    Application.ScreenUpdating = False
    Set rep = SheetIn(wb, FORMULAS_SHEET)
    If rep Is Nothing Then
        Set rep = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        rep.Name = FORMULAS_SHEET
    Else
        rep.AutoFilterMode = False
        rep.Cells.Clear
    End If
    rep.Range("A1").Value = "Distinct formulas in " & wb.Name
    rep.Range("A1").Font.Size = 14: rep.Range("A1").Font.Bold = True
    rep.Range("A2").Value = Format$(nForm, "#,##0") & " formulas = " & Format$(nPat, "#,##0") & " patterns   (" & _
        Format$(nOnce, "#,##0") & " used once, " & Format$(nHard, "#,##0") & " with a typed-in number)   -   built by ILLXL " & Format$(Now, "m/d/yyyy h:mm")
    rep.Range("A4:F4").Value = Array("Sheet", "First cell", "Cells", "Flag", "Formula (first cell)", "Where")
    StyleHeaderRow rep.Range("A4:F4")
    rep.Range("A5").Resize(nPat, 6).Formula = out
    rep.Columns("A:D").AutoFit: rep.Columns("E").ColumnWidth = 70: rep.Columns("F").ColumnWidth = 40
    rep.Range("C5").Resize(nPat).NumberFormat = "#,##0"
    rep.Range("A4").Resize(nPat + 1, 6).AutoFilter
    rep.Activate
    rep.Range("A5").Select
    On Error Resume Next
    ActiveWindow.FreezePanes = False: ActiveWindow.FreezePanes = True
    On Error GoTo 0
    rep.Range("A1").Select
    Application.ScreenUpdating = True
End Sub

'==============================================================================
' V02 - PrepareToShare
'==============================================================================
Sub PrepareToShare()
    Dim wb As Workbook, ws As Worksheet, sh As Object, sv As Object, msg As String, chk As String
    Dim nGrid As Long, nNotes As Long, author As String, hidden As String, nHidden As Long
    Dim files As Variant, nErr As Long, firstErr As String, ours As String, e As Range
    Dim ans As VbMsgBoxResult, canCopy As Boolean, copyPath As String, done As String

    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub

    '---- look -----------------------------------------------------------------
    For Each sv In ActiveWindow.SheetViews
        If TypeName(sv) = "WorksheetView" Then
            If sv.DisplayGridlines Then nGrid = nGrid + 1
        End If
    Next sv
    For Each ws In wb.Worksheets
        nNotes = nNotes + NoteCount(ws)
        Set e = SpecialCellsIn(ws.UsedRange, xlCellTypeFormulas, xlErrors)
        If Not e Is Nothing Then
            If nErr = 0 Then firstErr = ws.Name & "!" & e.Cells(1, 1).Address(False, False)
            nErr = nErr + e.Cells.Count
        End If
        If Left$(ws.Name, 6) = "ILLXL " Then ours = ours & IIf(Len(ours) > 0, ", ", "") & ws.Name
    Next ws
    For Each sh In wb.Sheets
        If sh.Visible <> xlSheetVisible Then
            nHidden = nHidden + 1
            If nHidden <= 5 Then hidden = hidden & IIf(nHidden > 1, ", ", "") & sh.Name & IIf(sh.Visible = xlSheetVeryHidden, " (very hidden)", "")
        End If
    Next sh
    If nHidden > 5 Then hidden = hidden & " +" & (nHidden - 5) & " more"
    files = ExternalLinkFiles(wb)
    On Error Resume Next
    author = wb.BuiltinDocumentProperties("Author")
    If Len(author) = 0 Then author = wb.BuiltinDocumentProperties("Last Author")
    On Error GoTo 0
    canCopy = Len(wb.Path) > 0

    '---- ask ------------------------------------------------------------------
    msg = "Prepare '" & wb.Name & "' to share" & vbCrLf & vbCrLf & "Will change:" & vbCrLf
    If nGrid > 0 Then msg = msg & "   - Gridlines off on " & nGrid & " sheet" & IIf(nGrid = 1, "", "s") & vbCrLf
    If nNotes > 0 Then msg = msg & "   - Delete " & nNotes & " comment" & IIf(nNotes = 1, "", "s") & " / note" & IIf(nNotes = 1, "", "s") & vbCrLf
    msg = msg & "   - Remove personal info when saved" & IIf(Len(author) > 0, " (author: " & author & ")", "") & vbCrLf & _
                "   - Calculate, then every sheet to its first cell, first sheet shown" & vbCrLf
    If nHidden > 0 Then chk = chk & "   - " & nHidden & " hidden sheet" & IIf(nHidden = 1, "", "s") & ": " & hidden & vbCrLf
    If Not IsEmpty(files) Then chk = chk & "   - Links to " & (UBound(files) + 1) & " other file" & IIf(UBound(files) = 0, "", "s") & " (External Links lists them)" & vbCrLf
    If nErr > 0 Then chk = chk & "   - " & nErr & " error cell" & IIf(nErr = 1, "", "s") & " (#REF!, #DIV/0! ...) - first: " & firstErr & vbCrLf
    If Len(ours) > 0 Then chk = chk & "   - ILLXL report sheets still in the file: " & ours & vbCrLf
    If Len(chk) > 0 Then msg = msg & vbCrLf & "Check yourself (not changed):" & vbCrLf & chk
    msg = msg & vbCrLf & "Ctrl+Z can't undo this - save first if unsure." & vbCrLf & vbCrLf & _
          "Yes  =  do it" & vbCrLf
    If canCopy Then
        msg = msg & "No  =  do it, and save a values-only copy (no formulas, no links) next to the file" & vbCrLf
    Else
        msg = msg & "No  =  (values-only copy: save the workbook first)" & vbCrLf
    End If
    msg = msg & "Cancel  =  nothing"
    ans = UiMsg(msg, vbYesNoCancel + vbQuestion)
    If ans <> vbYes And ans <> vbNo Then Exit Sub
    If ans = vbNo And Not canCopy Then Exit Sub

    '---- do -------------------------------------------------------------------
    Application.ScreenUpdating = False
    For Each sv In ActiveWindow.SheetViews
        If TypeName(sv) = "WorksheetView" Then sv.DisplayGridlines = False
    Next sv
    For Each ws In wb.Worksheets
        If NoteCount(ws) > 0 Then DeleteNotes ws
    Next ws
    On Error Resume Next
    wb.RemovePersonalInformation = True
    On Error GoTo 0
    Application.Calculate
    SendReady
    Application.ScreenUpdating = True
    done = "Prepare to Share: done"
    If nNotes > 0 Then done = done & ", " & nNotes & " comments / notes deleted"

    If ans = vbNo Then
        copyPath = SaveValuesCopy(wb)
        If Len(copyPath) > 0 Then done = done & ", values-only copy: " & copyPath Else done = done & ", values-only copy FAILED"
    End If
    If Len(chk) > 0 Then done = done & "   (still to check: see the list it showed)"
    UiNote done & "  - save to keep it"
    LogAction "PrepareToShare", IIf(ans = vbNo, "with values copy", "")
End Sub

Private Function NoteCount(ByVal ws As Worksheet) As Long
    On Error Resume Next
    NoteCount = ws.Comments.Count
    NoteCount = NoteCount + ws.CommentsThreaded.Count      ' Excel 365 threaded comments
End Function

Private Sub DeleteNotes(ByVal ws As Worksheet)
    Dim i As Long
    On Error Resume Next
    If ws.ProtectContents Then Exit Sub
    For i = ws.CommentsThreaded.Count To 1 Step -1
        ws.CommentsThreaded(i).Delete
    Next i
    ws.Cells.ClearComments
End Sub

' "<book> - values.xlsx" next to the file: every formula replaced by its value,
' links broken. The open workbook is not changed. Returns the path, "" = failed.
Private Function SaveValuesCopy(ByVal wb As Workbook) As String
    Dim base As String, tmp As String, outPath As String, cp As Workbook, ws As Worksheet
    Dim ev As Boolean, links As Variant, i As Long, sh As Object

    base = wb.Name
    If InStrRev(base, ".") > 0 Then base = Left$(base, InStrRev(base, ".") - 1)
    outPath = wb.Path & Application.PathSeparator & base & " - values.xlsx"
    tmp = Environ$("TEMP") & "\illxl_values_" & Format$(Now, "hhnnss") & Mid$(wb.Name, InStrRev(wb.Name, "."))

    ev = Application.EnableEvents
    On Error GoTo Failed
    wb.SaveCopyAs tmp
    Application.EnableEvents = False
    Set cp = Workbooks.Open(tmp, UpdateLinks:=0, AddToMru:=False)
    For Each ws In cp.Worksheets
        If Not ws.ProtectContents Then
            ws.Activate
            ' Copy + paste values: keeps text as text ("1/2" stays "1/2") and spills / arrays whole
            ws.UsedRange.Copy
            ws.UsedRange.PasteSpecial xlPasteValues
            Application.CutCopyMode = False
        End If
    Next ws
    links = cp.LinkSources(xlExcelLinks)
    If Not IsEmpty(links) Then
        For i = LBound(links) To UBound(links)
            cp.BreakLink links(i), xlLinkTypeExcelLinks
        Next i
    End If
    For Each sh In cp.Sheets
        If TypeName(sh) = "Worksheet" Then sh.Activate: sh.Range("A1").Select: Exit For
    Next sh
    Application.DisplayAlerts = False
    cp.SaveAs outPath, 51                           ' .xlsx = no macros
    Application.DisplayAlerts = True
    cp.Close False
    Application.EnableEvents = ev
    Kill tmp
    wb.Activate
    SaveValuesCopy = outPath
    Exit Function
Failed:
    Application.DisplayAlerts = True
    Application.EnableEvents = ev
    On Error Resume Next
    If Not cp Is Nothing Then cp.Close False
    Kill tmp
    wb.Activate
End Function
