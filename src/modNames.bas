Attribute VB_Name = "modNames"

Option Explicit

'==============================================================================
' Module: modNames (Nxx)
' Purpose:
'   N01 - CleanUpNames   find and delete junk range names, however many there
'                        are (workbooks with 50,000+ names that the Name
'                        Manager can't cope with included)
'
'   1) Every name is checked for use: cell formulas, other names in use,
'      conditional formats, data validation, chart series, shapes and form
'      controls, hyperlinks, pivot table sources and macros (when Excel lets
'      ILLXL read the VBA project). A name used only by an unused name is
'      unused too.
'   2) Every name is listed on a sheet "ILLXL Names": status, Refers To and
'      where it is first used.
'   3) You choose: delete all unused names, only the broken (#REF!) and
'      external-link ones, or nothing.
'   Names in use are never deleted, and neither are names Excel and its
'   features rely on (Print_Area, filters, slicers, Solver, query tables).
'   Deleting can't be undone with Ctrl+Z - the list keeps every Refers To.
'
'   Excel slows down badly deleting names from a workbook that has tens of
'   thousands (3,000 = 0.3s, 15,000 = 19s, 30,000 = 45s+). Past 5,000 to
'   delete, ILLXL writes "<book> - names to delete.txt" instead, and
'   tools\strip-names.py removes them from a copy of the file's XML in seconds.
'==============================================================================

Private Const NAMES_SHEET As String = "ILLXL Names"
Private Const SCAN_ROWS As Long = 5000          ' formulas are read this many rows at a time
Private Const MAX_DV_CELLS As Long = 100000     ' data-validation cells checked per sheet
Private Const EXCEL_DELETE_MAX As Long = 5000   ' more than this to delete: write a delete list instead

' kinds
Private Const K_BUILTIN As Long = 0
Private Const K_USED As Long = 1
Private Const K_BROKEN As Long = 2
Private Const K_EXTERNAL As Long = 3
Private Const K_HIDDEN As Long = 4
Private Const K_UNUSED As Long = 5

'==== one entry per name (index 1..NmCount) ====
Private NmCount  As Long
Private NmObj()  As Name
Private NmBare() As String          ' "Revenue"
Private NmScope() As String         ' sheet name for sheet-level names, "" = workbook
Private NmRef()  As String          ' Refers To
Private NmVis()  As Boolean
Private NmUsed() As Boolean
Private NmWhere() As String         ' first place it is used
Private NmKind() As Long
Private NmIdx    As Object          ' "scope!bare" -> index
Private NmByBare As Object          ' "bare" -> "i,j,k" (every scope)
Private NmQueue  As Collection      ' newly used names whose Refers To still needs scanning
Private NmVbaOk  As Boolean         ' macros were readable
Private NmTimes  As String          ' seconds per step, for tuning (NamesTimings)

'==============================================================================
' N01 - CleanUpNames
'==============================================================================
Sub CleanUpNames()
    Dim errNo As Long, errSrc As String, errDesc As String
    On Error GoTo Done
    CleanUpNamesRun
Done:
    errNo = Err.Number: errSrc = Err.Source: errDesc = Err.Description
    On Error GoTo 0
    ReleaseNames                                    ' holding Name objects of a closed workbook crashes Excel
    If errNo <> 0 Then Err.Raise errNo, errSrc, errDesc
End Sub

Private Sub ReleaseNames()
    Erase NmObj
    Set NmIdx = Nothing: Set NmByBare = Nothing: Set NmQueue = Nothing
End Sub

Private Sub CleanUpNamesRun()
    Dim wb As Workbook, i As Long, t As Double, ans As VbMsgBoxResult, mode As Long
    Dim cnt(0 To 5) As Long, nUnused As Long, nBad As Long, msg As String
    Dim nDel As Long, nRefused As Long, res() As String, rep As Worksheet

    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    If wb.Names.Count = 0 Then UiNote "Names: none in " & wb.Name, True: Exit Sub
    t = Timer

    LoadNames wb
    NmTimes = "load " & Format$(Timer - t, "0.0")
    FindUses wb
    NmTimes = NmTimes & " scan " & Format$(Timer - t, "0.0")
    For i = 1 To NmCount
        NmKind(i) = KindOf(i)
        cnt(NmKind(i)) = cnt(NmKind(i)) + 1
    Next i
    nUnused = cnt(K_BROKEN) + cnt(K_EXTERNAL) + cnt(K_HIDDEN) + cnt(K_UNUSED)
    nBad = cnt(K_BROKEN) + cnt(K_EXTERNAL)
    Set rep = BuildReport(wb, cnt)
    NmTimes = NmTimes & " list " & Format$(Timer - t, "0.0")
    LogAction "CleanNames", NmCount & " names, " & nUnused & " unused"

    If nUnused = 0 Then
        Application.StatusBar = False
        UiNote "Names: all " & Format$(NmCount, "#,##0") & " in use - listed on '" & NAMES_SHEET & "'"
        Exit Sub
    End If

    msg = "Names in " & wb.Name & ": " & Format$(NmCount, "#,##0") & "   (checked in " & Format$(Timer - t, "0.0") & "s)" & vbCrLf & vbCrLf & _
          "   In use:  " & Format$(cnt(K_USED), "#,##0") & "  (kept)" & vbCrLf & _
          "   Excel built-in:  " & Format$(cnt(K_BUILTIN), "#,##0") & "  (kept)" & vbCrLf & _
          "   Unused:  " & Format$(nUnused, "#,##0") & vbCrLf & _
          "        broken (#REF!):  " & Format$(cnt(K_BROKEN), "#,##0") & vbCrLf & _
          "        external links:  " & Format$(cnt(K_EXTERNAL), "#,##0") & vbCrLf & _
          "        hidden:  " & Format$(cnt(K_HIDDEN), "#,##0") & vbCrLf & _
          "        other:  " & Format$(cnt(K_UNUSED), "#,##0") & vbCrLf & vbCrLf & _
          "Every name is listed on sheet '" & NAMES_SHEET & "'. Ctrl+Z can't bring deleted names back (save first)." & vbCrLf
    If Not NmVbaOk Then msg = msg & "Macros weren't checked (no access to the VBA project) - a name only a macro uses looks unused." & vbCrLf
    msg = msg & "Other files that link to this workbook's names aren't checked." & vbCrLf & vbCrLf & _
          "Yes  =  delete all " & Format$(nUnused, "#,##0") & " unused names" & vbCrLf & _
          "No  =  delete only the broken and external ones (" & Format$(nBad, "#,##0") & ")" & vbCrLf & _
          "Cancel  =  delete nothing"
    ans = UiMsg(msg, vbYesNoCancel + vbQuestion)
    If ans = vbYes Then
        mode = 1
    ElseIf ans = vbNo Then
        mode = 2
    Else
        UiNote "Names: nothing deleted - the list is on '" & NAMES_SHEET & "'"
        Exit Sub
    End If

    If CountToDelete(mode) > EXCEL_DELETE_MAX Then
        WriteDeleteList wb, mode, rep
        Exit Sub
    End If
    DeleteNames mode, nDel, nRefused, res
    NmTimes = NmTimes & " delete " & Format$(Timer - t, "0.0")
    WriteResults rep, res
    msg = "Names: deleted " & Format$(nDel, "#,##0")
    If nRefused > 0 Then msg = msg & ", Excel refused " & Format$(nRefused, "#,##0") & " (see Result column)"
    UiNote msg & " - " & Format$(NmCount - nDel, "#,##0") & " left"
    LogAction "CleanNames", "deleted " & nDel & ", refused " & nRefused
End Sub

'------------------------------------------------------------------------------
' Read every name once
'------------------------------------------------------------------------------
Private Sub LoadNames(ByVal wb As Workbook)
    Dim nm As Name, n As Long, i As Long, full As String, p As Long, k As String

    n = wb.Names.Count
    NmCount = 0
    ReDim NmObj(1 To n): ReDim NmBare(1 To n): ReDim NmScope(1 To n): ReDim NmRef(1 To n)
    ReDim NmVis(1 To n): ReDim NmUsed(1 To n): ReDim NmWhere(1 To n): ReDim NmKind(1 To n)
    Set NmIdx = CreateObject("Scripting.Dictionary"): NmIdx.CompareMode = vbTextCompare
    Set NmByBare = CreateObject("Scripting.Dictionary"): NmByBare.CompareMode = vbTextCompare
    Set NmQueue = New Collection

    On Error Resume Next                            ' a damaged name can refuse any property
    For Each nm In wb.Names
        i = i + 1
        If i > n Then Exit For
        Set NmObj(i) = nm
        full = "": full = nm.Name
        p = InStrRev(full, "!")
        NmBare(i) = Mid$(full, p + 1)
        If TypeName(nm.Parent) = "Worksheet" Then NmScope(i) = nm.Parent.Name
        NmRef(i) = "": NmRef(i) = nm.RefersTo
        NmVis(i) = True: NmVis(i) = nm.Visible
        k = NmScope(i) & "!" & NmBare(i)
        If Not NmIdx.Exists(k) Then NmIdx.Add k, i
        If NmByBare.Exists(NmBare(i)) Then NmByBare(NmBare(i)) = NmByBare(NmBare(i)) & "," & i Else NmByBare.Add NmBare(i), CStr(i)
        If IsReservedName(NmBare(i), NmRef(i)) Then
            NmUsed(i) = True: NmWhere(i) = "(Excel)"
            NmQueue.Add i                           ' what a print area points at is in use
        End If
        If i Mod 2000 = 0 Then Application.StatusBar = "ILLXL: reading names " & Format$(i, "#,##0") & " of " & Format$(n, "#,##0")
    Next nm
    On Error GoTo 0
    NmCount = i
    If NmCount > n Then NmCount = n
End Sub

' Names Excel or its features create and look up by themselves
Private Function IsReservedName(ByVal bare As String, ByVal ref As String) As Boolean
    Dim b As String
    b = LCase$(bare)
    Select Case b
        Case "print_area", "print_titles", "_filterdatabase", "criteria", "extract", "database", _
             "consolidate_area", "sheet_title", "auto_open", "auto_close", "auto_activate", "auto_deactivate", "recorder"
            IsReservedName = True
    End Select
    If Left$(b, 3) = "_xl" Or Left$(b, 7) = "solver_" Or Left$(b, 13) = "externaldata_" Then IsReservedName = True
    If ref = "=#N/A" Then                           ' slicers and timelines keep a placeholder name
        If Left$(b, 7) = "slicer_" Or Left$(b, 9) = "timeline_" Or Left$(b, 15) = "nativetimeline_" Then IsReservedName = True
    End If
End Function

Private Function KindOf(ByVal i As Long) As Long
    If NmWhere(i) = "(Excel)" Then
        KindOf = K_BUILTIN
    ElseIf NmUsed(i) Then
        KindOf = K_USED
    ElseIf InStr(NmRef(i), "#REF!") > 0 Then
        KindOf = K_BROKEN
    ElseIf IsExternalRef(NmRef(i)) Then
        KindOf = K_EXTERNAL
    ElseIf Not NmVis(i) Then
        KindOf = K_HIDDEN
    Else
        KindOf = K_UNUSED
    End If
End Function

' ='C:\x\[Book.xlsx]Sheet1'!$A$1   =[1]Sheet1!$A$1   ='[Book.xlsx]Sheet1'!$A$1
' (a table reference like Table1[Col] has no "!" after its "]")
Private Function IsExternalRef(ByVal ref As String) As Boolean
    Dim p As Long
    p = InStr(ref, "]")
    If p > 0 Then IsExternalRef = (InStr(p, ref, "!") > 0)
End Function

'------------------------------------------------------------------------------
' Find where each name is used
'------------------------------------------------------------------------------
Private Sub FindUses(ByVal wb As Workbook)
    Dim ws As Worksheet, ch As Chart, i As Long, pc As Object, s As String, comp As Object, cm As Object

    For Each ws In wb.Worksheets
        If ws.Name <> NAMES_SHEET Then
            Application.StatusBar = "ILLXL: checking names - " & ws.Name
            ScanCells ws
            ScanSheetExtras ws
        End If
    Next ws

    On Error Resume Next
    For Each ch In wb.Charts
        ScanChart ch, ""
    Next ch
    For Each pc In wb.PivotCaches
        s = "": s = CStr(pc.SourceData)
        ScanText s, "", "pivot table source", True
    Next pc

    ' macros: Range("Revenue") is in a string, so strings are read too
    NmVbaOk = False
    Err.Clear
    i = wb.VBProject.VBComponents.Count
    If Err.Number = 0 Then
        NmVbaOk = True
        For Each comp In wb.VBProject.VBComponents
            Set cm = comp.CodeModule
            If cm.CountOfLines > 0 Then ScanText cm.Lines(1, cm.CountOfLines), "*", "macro " & comp.Name, False
        Next comp
    End If
    Err.Clear
    On Error GoTo 0

    ' a name in use makes the names it refers to in use too
    Do While NmQueue.Count > 0
        i = NmQueue(1): NmQueue.Remove 1
        ScanText NmRef(i), NmScope(i), "name " & NmBare(i), True
    Loop
End Sub

' Each distinct formula on the sheet once (a model is mostly copies of a few)
Private Sub ScanCells(ByVal ws As Worksheet)
    Dim f As Range, ar As Range, blk As Range, v As Variant, seen As Object
    Dim r0 As Long, h As Long, r As Long, c As Long, s As String

    Set f = SpecialCellsIn(ws.UsedRange, xlCellTypeFormulas)
    If f Is Nothing Then Exit Sub
    Set seen = CreateObject("Scripting.Dictionary")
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
                    If Not seen.Exists(s) Then
                        seen.Add s, True
                        ScanText s, ws.Name, ws.Name & "!" & blk.Cells(r, c).Address(False, False), True
                    End If
                Next c
            Next r
        Next r0
    Next ar
End Sub

Private Sub ScanSheetExtras(ByVal ws As Worksheet)
    Dim fc As Object, dv As Range, c As Range, co As ChartObject, shp As Shape, hl As Hyperlink
    Dim seen As Object, s As String, n As Long

    On Error Resume Next                            ' each object type refuses some properties
    For Each fc In ws.Cells.FormatConditions
        s = "": s = fc.Formula1: ScanText s, ws.Name, ws.Name & " conditional format", True
        s = "": s = fc.Formula2: ScanText s, ws.Name, ws.Name & " conditional format", True
    Next fc

    Set dv = Nothing
    Set dv = ws.Cells.SpecialCells(xlCellTypeAllValidation)
    If Not dv Is Nothing Then
        Set seen = CreateObject("Scripting.Dictionary")
        For Each c In dv.Cells
            s = "": s = c.Validation.Formula1
            If Len(s) > 0 And Not seen.Exists(s) Then seen.Add s, True: ScanText s, ws.Name, ws.Name & "!" & c.Address(False, False) & " data validation", True
            s = "": s = c.Validation.Formula2
            If Len(s) > 0 And Not seen.Exists(s) Then seen.Add s, True: ScanText s, ws.Name, ws.Name & "!" & c.Address(False, False) & " data validation", True
            n = n + 1
            If n >= MAX_DV_CELLS Then Exit For
        Next c
    End If

    For Each co In ws.ChartObjects
        ScanChart co.Chart, ws.Name
    Next co
    For Each shp In ws.Shapes
        s = "": s = shp.DrawingObject.Formula: ScanText s, ws.Name, ws.Name & " shape " & shp.Name, True
        s = "": s = shp.ControlFormat.LinkedCell: ScanText s, ws.Name, ws.Name & " control " & shp.Name, True
        s = "": s = shp.ControlFormat.ListFillRange: ScanText s, ws.Name, ws.Name & " control " & shp.Name, True
    Next shp
    For Each hl In ws.Hyperlinks
        s = "": s = hl.SubAddress: ScanText s, ws.Name, ws.Name & " hyperlink", True
    Next hl
    On Error GoTo 0
End Sub

Private Sub ScanChart(ByVal ch As Chart, ByVal ctx As String)
    Dim se As Object, s As String
    On Error Resume Next
    For Each se In ch.SeriesCollection
        s = "": s = se.Formula
        ScanText s, ctx, "chart " & ch.Parent.Name, True
    Next se
End Sub

'------------------------------------------------------------------------------
' ScanText - mark every name a formula (or macro) mentions
'     ctx = sheet the text lives on (a bare name means that sheet's own name
'     first, then the workbook's), "*" = any sheet. Quoted sheet names,
'     [table / external] brackets and, when skipStrings, "strings" are not
'     names. Sheet!Name and 'My Sheet'!Name pick that sheet's name.
'------------------------------------------------------------------------------
Private Sub ScanText(ByVal s As String, ByVal ctx As String, ByVal where As String, ByVal skipStrings As Boolean)
    Dim i As Long, j As Long, L As Long, ch As String, tok As String, qual As String, ext As Boolean, depth As Long

    L = Len(s)
    i = 1
    Do While i <= L
        ch = Mid$(s, i, 1)
        If ch = """" And skipStrings Then
            j = i + 1
            Do While j <= L
                If Mid$(s, j, 1) = """" Then
                    If Mid$(s, j + 1, 1) = """" Then j = j + 2 Else Exit Do
                Else
                    j = j + 1
                End If
            Loop
            i = j + 1: qual = "": ext = False
        ElseIf ch = "'" And skipStrings Then        ' 'Sheet name'!  or  'C:\x\[Book.xlsx]Sheet'!
            j = i + 1
            Do While j <= L
                If Mid$(s, j, 1) = "'" Then
                    If Mid$(s, j + 1, 1) = "'" Then j = j + 2 Else Exit Do
                Else
                    j = j + 1
                End If
            Loop
            tok = Replace(Mid$(s, i + 1, j - i - 1), "''", "'")
            i = j + 1
            If Mid$(s, i, 1) = "!" Then
                If InStr(tok, "]") > 0 Then qual = "#ext" Else qual = tok
                i = i + 1
            Else
                qual = ""
            End If
            ext = False
        ElseIf ch = "[" Then                        ' table columns, R1C1 offsets, [1] = another file
            depth = 0: j = i
            Do While j <= L
                If Mid$(s, j, 1) = "[" Then depth = depth + 1
                If Mid$(s, j, 1) = "]" Then
                    depth = depth - 1
                    If depth = 0 Then Exit Do
                End If
                j = j + 1
            Loop
            i = j + 1: ext = True
        ElseIf IsIdStart(ch) Then
            j = i + 1
            Do While j <= L
                If Not IsIdChar(Mid$(s, j, 1)) Then Exit Do
                j = j + 1
            Loop
            tok = Mid$(s, i, j - i)
            i = j
            If Mid$(s, i, 1) = "!" Then             ' Sheet1!...
                If ext Then qual = "#ext" Else qual = tok
                i = i + 1
            Else
                If qual <> "#ext" Then MarkName tok, ctx, qual, where
                qual = ""
            End If
            ext = False
        Else
            qual = "": ext = False
            i = i + 1
        End If
    Loop
End Sub

Private Function IsIdStart(ByVal ch As String) As Boolean
    Select Case AscW(ch)
        Case 65 To 90, 97 To 122, 95, 92: IsIdStart = True     ' A-Z a-z _ \
        Case Is > 127: IsIdStart = True
    End Select
End Function

Private Function IsIdChar(ByVal ch As String) As Boolean
    Select Case AscW(ch)
        Case 65 To 90, 97 To 122, 95, 92, 48 To 57, 46, 63: IsIdChar = True   ' + 0-9 . ?
        Case Is > 127: IsIdChar = True
    End Select
End Function

Private Sub MarkName(ByVal tok As String, ByVal ctx As String, ByVal qual As String, ByVal where As String)
    Dim k As String, ids As Variant, x As Variant
    If ctx = "*" Then                               ' macros: every name with this spelling
        If Not NmByBare.Exists(tok) Then Exit Sub
        ids = Split(NmByBare(tok), ",")
        For Each x In ids
            MarkUsed CLng(x), where
        Next x
        Exit Sub
    End If
    If Len(qual) > 0 Then k = qual & "!" & tok Else k = ctx & "!" & tok
    If Not NmIdx.Exists(k) Then
        k = "!" & tok
        If Not NmIdx.Exists(k) Then Exit Sub
    End If
    MarkUsed NmIdx(k), where
End Sub

Private Sub MarkUsed(ByVal i As Long, ByVal where As String)
    If NmUsed(i) Then Exit Sub
    NmUsed(i) = True
    NmWhere(i) = where
    NmQueue.Add i
End Sub

'------------------------------------------------------------------------------
' The list: unused first (broken, external, hidden, other), then in use
'------------------------------------------------------------------------------
Private Function BuildReport(ByVal wb As Workbook, ByRef cnt() As Long) As Worksheet
    Dim rep As Worksheet, out() As Variant, order As Variant, k As Variant, i As Long, r As Long, ref As String

    Application.StatusBar = "ILLXL: writing the names list..."
    Application.ScreenUpdating = False
    Set rep = SheetIn(wb, NAMES_SHEET)
    If rep Is Nothing Then
        Set rep = wb.Worksheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        rep.Name = NAMES_SHEET
    Else
        rep.AutoFilterMode = False
        rep.Cells.Clear
    End If

    ReDim out(1 To NmCount, 1 To 7)
    order = Array(K_BROKEN, K_EXTERNAL, K_HIDDEN, K_UNUSED, K_USED, K_BUILTIN)
    For Each k In order
        For i = 1 To NmCount
            If NmKind(i) = k Then
                r = r + 1
                out(r, 1) = "'" & NmBare(i)
                out(r, 2) = IIf(Len(NmScope(i)) > 0, "'" & NmScope(i), "Workbook")
                out(r, 3) = StatusText(i)
                ref = NmRef(i)
                If Len(ref) > 1000 Then ref = Left$(ref, 1000) & "..."
                out(r, 4) = "'" & ref
                out(r, 5) = IIf(NmVis(i), "", "hidden")
                out(r, 6) = "'" & NmWhere(i)
            End If
        Next i
    Next k
    rep.Range("A1").Value = "Range names in " & wb.Name
    rep.Range("A1").Font.Size = 14: rep.Range("A1").Font.Bold = True
    rep.Range("A2").Value = Format$(NmCount, "#,##0") & " names: " & Format$(cnt(K_USED), "#,##0") & " in use, " & _
        Format$(cnt(K_BROKEN) + cnt(K_EXTERNAL) + cnt(K_HIDDEN) + cnt(K_UNUSED), "#,##0") & " unused, " & _
        Format$(cnt(K_BUILTIN), "#,##0") & " Excel built-in   -   built by ILLXL " & Format$(Now, "m/d/yyyy h:mm")
    rep.Range("A4:G4").Value = Array("Name", "Scope", "Status", "Refers to", "Hidden", "First used at", "Result")
    StyleHeaderRow rep.Range("A4:G4")
    rep.Range("A5").Resize(NmCount, 7).Value = out
    rep.Columns("A:C").AutoFit: rep.Columns("D").ColumnWidth = 60: rep.Columns("E").ColumnWidth = 8
    rep.Columns("F").ColumnWidth = 30: rep.Columns("G").ColumnWidth = 20
    rep.Range("A4").Resize(NmCount + 1, 7).AutoFilter
    rep.Activate
    rep.Range("A5").Select
    On Error Resume Next
    ActiveWindow.FreezePanes = False: ActiveWindow.FreezePanes = True
    On Error GoTo 0
    rep.Range("A1").Select
    Application.ScreenUpdating = True
    Set BuildReport = rep
End Function

Private Function StatusText(ByVal i As Long) As String
    Select Case NmKind(i)
        Case K_BUILTIN:  StatusText = "Excel built-in (kept)"
        Case K_USED
            StatusText = "In use"
            If InStr(NmRef(i), "#REF!") > 0 Then
                StatusText = "In use - broken (#REF!)"
            ElseIf IsExternalRef(NmRef(i)) Then
                StatusText = "In use - external link"
            End If
        Case K_BROKEN:   StatusText = "Unused - broken (#REF!)"
        Case K_EXTERNAL: StatusText = "Unused - external link"
        Case K_HIDDEN:   StatusText = "Unused - hidden"
        Case Else:       StatusText = "Unused"
    End Select
End Function

'------------------------------------------------------------------------------
' Delete: mode 1 = every unused name, 2 = broken + external only
'------------------------------------------------------------------------------
Private Sub DeleteNames(ByVal mode As Long, ByRef nDel As Long, ByRef nRefused As Long, ByRef res() As String)
    Dim i As Long, k As Long, total As Long, calc As Long, ev As Boolean

    ReDim res(1 To NmCount)
    For i = 1 To NmCount
        If WillDelete(i, mode) Then total = total + 1
    Next i
    calc = Application.Calculation
    ev = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    For i = NmCount To 1 Step -1                    ' from the end (measured faster than from the start)
        If WillDelete(i, mode) Then
            k = k + 1
            Err.Clear
            NmObj(i).Delete
            If Err.Number <> 0 Then                 ' some damaged hidden names only go once visible
                Err.Clear
                NmObj(i).Visible = True
                Err.Clear
                NmObj(i).Delete
            End If
            If Err.Number = 0 Then
                res(i) = "Deleted": nDel = nDel + 1
            Else
                res(i) = "Excel refused: " & Err.Description: nRefused = nRefused + 1
            End If
            If k Mod 1000 = 0 Then Application.StatusBar = "ILLXL: deleting names " & Format$(k, "#,##0") & " of " & Format$(total, "#,##0")
        End If
    Next i
    Err.Clear
    On Error GoTo 0

    Application.Calculation = calc
    Application.EnableEvents = ev
    Application.ScreenUpdating = True
    Application.StatusBar = False
End Sub

Private Function CountToDelete(ByVal mode As Long) As Long
    Dim i As Long
    For i = 1 To NmCount
        If WillDelete(i, mode) Then CountToDelete = CountToDelete + 1
    Next i
End Function

' Too many for Excel: "<book> - names to delete.txt" next to the workbook
' (UTF-8, one name per line: sheet <tab> name; sheet empty = workbook name)
Private Sub WriteDeleteList(ByVal wb As Workbook, ByVal mode As Long, ByVal rep As Worksheet)
    Dim folder As String, base As String, path As String, txt As String, i As Long, n As Long
    Dim res() As String, st As Object, cmd As String

    folder = wb.Path
    If Len(folder) = 0 Then folder = Environ$("TEMP")
    base = wb.Name
    If InStrRev(base, ".") > 0 Then base = Left$(base, InStrRev(base, ".") - 1)
    path = folder & Application.PathSeparator & base & " - names to delete.txt"

    ReDim res(1 To NmCount)
    For i = 1 To NmCount
        If WillDelete(i, mode) Then
            txt = txt & NmScope(i) & vbTab & NmBare(i) & vbLf
            res(i) = "In delete list": n = n + 1
        End If
    Next i
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.WriteText txt
    st.SaveToFile path, 2                           ' 2 = overwrite
    st.Close
    WriteResults rep, res

    cmd = "python strip-names.py """ & wb.FullName & """"
    rep.Range("A3").Value = "'Delete list: " & path & "   -   then run:  " & cmd
    LogAction "CleanNames", "delete list " & n
    UiMsg Format$(n, "#,##0") & " names to delete - too many for Excel to delete quickly (past " & _
          Format$(EXCEL_DELETE_MAX, "#,##0") & " it takes minutes), so nothing was deleted here." & vbCrLf & vbCrLf & _
          "The list is saved as:" & vbCrLf & "   " & path & vbCrLf & vbCrLf & _
          "Save and close the workbook, then run (in the ILLXL tools folder):" & vbCrLf & "   " & cmd & vbCrLf & _
          "It writes a cleaned copy (" & base & " - names cleaned) in seconds and leaves the original alone." & vbCrLf & _
          "Or give the list to AI to remove those names from xl/workbook.xml." & vbCrLf & vbCrLf & _
          "The command is also on sheet '" & NAMES_SHEET & "', cell A3.", vbInformation
End Sub

Private Function WillDelete(ByVal i As Long, ByVal mode As Long) As Boolean
    Select Case NmKind(i)
        Case K_BROKEN, K_EXTERNAL: WillDelete = True
        Case K_HIDDEN, K_UNUSED:   WillDelete = (mode = 1)
    End Select
End Function

' Result column, in the list's row order
Private Sub WriteResults(ByVal rep As Worksheet, ByRef res() As String)
    Dim out() As Variant, i As Long, r As Long, order As Variant, k As Variant
    ReDim out(1 To NmCount, 1 To 1)
    order = Array(K_BROKEN, K_EXTERNAL, K_HIDDEN, K_UNUSED, K_USED, K_BUILTIN)
    For Each k In order
        For i = 1 To NmCount
            If NmKind(i) = k Then r = r + 1: out(r, 1) = res(i)
        Next i
    Next k
    rep.Range("G5").Resize(NmCount, 1).Value = out
End Sub

' Test hook: how many names were found in use by the last scan
Public Function NamesUsedCount() As Long
    Dim i As Long
    For i = 1 To NmCount
        If NmUsed(i) And NmWhere(i) <> "(Excel)" Then NamesUsedCount = NamesUsedCount + 1
    Next i
End Function

Public Function NamesTimings() As String
    NamesTimings = NmTimes
End Function

' Test hook: the workbook's names (filter names left out), comma-separated
Public Function NamesLeftText(ByVal wb As Workbook) As String
    Dim nm As Name
    For Each nm In wb.Names
        If Not nm.Name Like "*_FilterDatabase" Then NamesLeftText = NamesLeftText & IIf(Len(NamesLeftText) > 0, ",", "") & nm.Name
    Next nm
End Function
