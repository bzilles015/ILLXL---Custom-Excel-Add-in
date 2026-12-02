Attribute VB_Name = "modTrace"
Option Explicit

'==============================================================================
' Module: modTrace (Xxx) - Pro Precedents / Dependents
'
'   X01 - TracePrecedents   (Ctrl+Alt+[)  every input to the active cell
'   X02 - TraceDependents   (Ctrl+Alt+])  every cell that uses it
'
'   Both open the trace window (frmTrace): a list with each reference's
'   value and formula. Up / Down jump the sheet there as you go, Enter stays,
'   Esc goes back to where you started, Right traces into the selected cell,
'   Left comes back out, Tab flips between precedents and dependents.
'
'   No trace arrows, nothing selected or changed while the list is built:
'     precedents  the formula is read token by token (strings, array
'                 constants and function names skipped) and each reference
'                 is resolved by Excel itself (Worksheet.Evaluate), so names,
'                 tables, other sheets and open workbooks all work. References
'                 into closed files are listed but can't be visited.
'     dependents  same sheet: Range.DirectDependents. Other sheets and open
'                 files: Excel's own off-sheet Trace Dependents arrow, followed
'                 link by link (selection put back after). Where Excel won't
'                 draw arrows (protected sheet), every formula that mentions
'                 this sheet, or a name covering the cell, is read instead.
'   INDIRECT / OFFSET built from text can't be traced (Excel can't either).
'==============================================================================

Public Const TRACE_MAX As Long = 500            ' rows in one list
Private Const DEP_SECONDS As Double = 8         ' dependents search time limit
Private Const OFF_SHEET_MAX As Long = 300       ' other-sheet rows, so this sheet's still fit

' One list row = Array(label, value text, formula text, Range or Nothing, sort key, note)
Public Const TI_LABEL As Long = 0
Public Const TI_VALUE As Long = 1
Public Const TI_FORMULA As Long = 2
Public Const TI_RANGE As Long = 3
Public Const TI_SORT As Long = 4
Public Const TI_NOTE As Long = 5

Private LastTrace As String                     ' test hook: what the last trace listed
Private TraceStopped As Boolean                 ' dependents search hit the time limit

'==============================================================================
' X01 / X02 - entry points
'==============================================================================
Sub TracePrecedents()
    OpenTrace False
End Sub

Sub TraceDependents()
    OpenTrace True
End Sub

Private Sub OpenTrace(ByVal deps As Boolean)
    Dim c As Range, items As Collection, f As frmTrace, what As String
    If TypeName(Selection) <> "Range" Then Exit Sub
    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    Set c = ActiveCell
    If c Is Nothing Then Exit Sub

    If deps Then
        Application.StatusBar = "ILLXL: looking for every cell that uses " & c.Address(False, False) & "..."
        Set items = DependentItems(c)
        Application.StatusBar = False
        what = "dependents"
    Else
        If Not c.HasFormula Then
            UiNote "Trace Precedents: " & c.Address(False, False) & " has no formula (it's an input) - try Trace Dependents", True
            LastTrace = "": Exit Sub
        End If
        Set items = PrecedentItems(c)
        what = "precedents"
    End If
    LastTrace = ItemsText(items)
    If items.Count = 0 Then
        If deps Then
            UiNote "Trace Dependents: nothing in this workbook uses " & c.Address(False, False), True
        Else
            UiNote "Trace Precedents: no cell references in " & c.Address(False, False) & " (constants only)", True
        End If
        Exit Sub
    End If
    LogAction IIf(deps, "TraceDependents", "TracePrecedents"), items.Count
    If UiTesting Then Exit Sub                      ' tests read LastTrace; the window has its own probe

    Set f = New frmTrace
    f.Start c, deps
    f.Show                                          ' modal; Enter / Esc hide it
    f.Finish
    Unload f
End Sub

'==============================================================================
' PRECEDENTS
'==============================================================================
Public Function PrecedentItems(ByVal c As Range) As Collection
    Dim out As New Collection, seen As Object, tok As Variant, r As Range, v As Variant
    Dim f As String, key As String, nm As String, lab As String
    Set PrecedentItems = out
    If Not c.HasFormula Then Exit Function
    Set seen = CreateObject("Scripting.Dictionary"): seen.CompareMode = vbTextCompare
    f = CellFormula(c)

    For Each tok In FormulaRefs(f)
        Set r = ResolveRef(CStr(tok), c, v)
        If Not r Is Nothing Then
            key = RangeKey(r)
            If Not seen.Exists(key) Then
                seen.Add key, True
                lab = ShortAddress(r, c)
                If Not LooksLikeAddress(CStr(tok)) Then lab = CStr(tok) & "  (" & lab & ")"
                out.Add RangeItem(r, lab, out.Count)
            End If
        ElseIf IsName(CStr(tok), c) Then            ' a name holding a constant: =0.05
            key = "name|" & tok
            If Not seen.Exists(key) Then
                seen.Add key, True
                out.Add Array(CStr(tok), ValueText(v), NameFormula(CStr(tok), c), Nothing, out.Count, "name")
            End If
        ElseIf InStr(tok, "]") > 0 Or InStr(tok, "!") > 0 Then
            key = "ext|" & tok                      ' closed file, 3D reference, broken sheet
            If Not seen.Exists(key) Then
                seen.Add key, True
                If InStr(tok, "]") > 0 Then nm = "file not open" Else nm = "can't follow"
                If (IsEmpty(v) Or IsError(v)) And nm = "file not open" Then v = ClosedFileValue(CStr(tok))
                If IsEmpty(v) Or IsError(v) Then lab = "(" & nm & ")" Else lab = ValueText(v)
                out.Add Array(CStr(tok), lab, "", Nothing, out.Count, nm)
            End If
        End If
        If out.Count >= TRACE_MAX Then Exit For
    Next tok
    If InStr(1, f, "#REF!", vbTextCompare) > 0 Then
        out.Add Array("#REF!", "(broken reference)", "", Nothing, out.Count, "broken")
    End If
End Function

' Formula2 where it exists (no implicit-intersection @ added)
Public Function CellFormula(ByVal c As Range) As String
    On Error Resume Next
    CellFormula = c.Formula2
    If Err.Number <> 0 Then Err.Clear: CellFormula = c.Formula
End Function

'------------------------------------------------------------------------------
' FormulaRefs - the reference-like tokens of a formula, in order
'     "=SUM(B2:B9)*Inputs!$C$5+'My Sheet'!A1+Rate+Table1[Sales]"
'       -> B2:B9, Inputs!$C$5, 'My Sheet'!A1, Rate, Table1[Sales]
'     Skips "strings", {array constants}, error literals (#N/A) and
'     function names (anything followed by "("). Numbers, TRUE / FALSE are dropped.
'------------------------------------------------------------------------------
Public Function FormulaRefs(ByVal f As String) As Collection
    Dim out As New Collection, i As Long, j As Long, L As Long, ch As String, st As Long, tok As String
    Set FormulaRefs = out
    L = Len(f): i = 1
    If Left$(f, 1) = "=" Then i = 2
    Do While i <= L
        ch = Mid$(f, i, 1)
        If ch = """" Then
            i = SkipQuoted(f, i, """")
        ElseIf ch = "{" Then
            j = InStr(i, f, "}")
            If j = 0 Then i = L + 1 Else i = j + 1
        ElseIf ch = "#" Then                                ' #N/A, #REF!, #DIV/0! ...
            i = i + 1
            Do While i <= L
                If Not Mid$(f, i, 1) Like "[A-Za-z0-9/!?]" Then Exit Do
                i = i + 1
            Loop
        ElseIf IsRefStart(ch) Then
            st = i
            i = ReadRef(f, i)
            tok = Mid$(f, st, i - st)
            If Mid$(f, i, 1) = "(" Then
                ' function name: LET / LAMBDA / SUM ... skip; but keep A1 of A1:INDEX(...)
                j = InStrRev(tok, ":")
                If j > 1 Then
                    If IsCandidate(Left$(tok, j - 1)) Then out.Add Left$(tok, j - 1)
                End If
            ElseIf IsCandidate(tok) Then
                out.Add tok
            End If
            If i = st Then i = i + 1                        ' never stall
        Else
            i = i + 1
        End If
    Loop
End Function

' One reference: [qualifier!]ref[:ref], with 'quoted sheets', [brackets] and a spill #
Private Function ReadRef(ByVal f As String, ByVal i As Long) As Long
    Dim ch As String, L As Long
    L = Len(f)
    Do While i <= L
        ch = Mid$(f, i, 1)
        If ch = "'" Then
            i = SkipQuoted(f, i, "'")
        ElseIf ch = "[" Then
            i = SkipBrackets(f, i)
        ElseIf IsRefChar(ch) Then
            i = i + 1
        ElseIf ch = "!" Or ch = ":" Then
            If i < L And IsRefStart(Mid$(f, i + 1, 1)) Then i = i + 1 Else Exit Do
        ElseIf ch = "#" Then                                ' A1# (spill)
            If i > 1 And Mid$(f, i - 1, 1) Like "[0-9]" And Not Mid$(f, i + 1, 1) Like "[A-Za-z]" Then i = i + 1
            Exit Do
        Else
            Exit Do
        End If
    Loop
    ReadRef = i
End Function

Private Function SkipQuoted(ByVal f As String, ByVal i As Long, ByVal q As String) As Long
    Dim L As Long
    L = Len(f): i = i + 1
    Do While i <= L
        If Mid$(f, i, 1) = q Then
            If Mid$(f, i + 1, 1) = q Then i = i + 2 Else Exit Do
        Else
            i = i + 1
        End If
    Loop
    SkipQuoted = i + 1
End Function

Private Function SkipBrackets(ByVal f As String, ByVal i As Long) As Long
    Dim depth As Long, L As Long, ch As String
    L = Len(f)
    Do While i <= L
        ch = Mid$(f, i, 1)
        If ch = "[" Then depth = depth + 1
        If ch = "]" Then
            depth = depth - 1
            If depth = 0 Then Exit Do
        End If
        i = i + 1
    Loop
    SkipBrackets = i + 1
End Function

Private Function IsRefStart(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function
    Select Case AscW(ch)
        Case 65 To 90, 97 To 122, 95, 92, 36, 39, 91, 48 To 57: IsRefStart = True   ' letters _ \ $ ' [ digits
        Case Is > 127: IsRefStart = True
    End Select
End Function

Private Function IsRefChar(ByVal ch As String) As Boolean
    Select Case AscW(ch)
        Case 65 To 90, 97 To 122, 95, 92, 36, 48 To 57, 46, 63: IsRefChar = True   ' + $ 0-9 . ?
        Case Is > 127: IsRefChar = True
    End Select
End Function

Private Function IsCandidate(ByVal tok As String) As Boolean
    If Len(tok) = 0 Then Exit Function
    If IsNumeric(tok) Then Exit Function                    ' 5, 1.05
    Select Case UCase$(tok)
        Case "TRUE", "FALSE": Exit Function
    End Select
    If tok Like "#*[Ee]" Then Exit Function                 ' 1E of 1E+03
    IsCandidate = True
End Function

'------------------------------------------------------------------------------
' ResolveRef - the range a token points at, from the formula cell's point of
'     view (Nothing if it isn't a range; v then holds a name's constant value)
'------------------------------------------------------------------------------
Public Function ResolveRef(ByVal tok As String, ByVal home As Range, ByRef v As Variant) As Range
    Dim x As Variant, t2 As String, lo As Object
    v = Empty
    On Error Resume Next
    x = Empty
    Set x = home.Worksheet.Evaluate(tok)
    If Err.Number <> 0 Then Err.Clear: x = home.Worksheet.Evaluate(tok)
    If TypeName(x) = "Range" Then Set ResolveRef = x: Exit Function

    ' table "this row":  Table1[@Sales]  [@[Unit Price]]  Table1[[#This Row],[Sales]]
    If InStr(tok, "[@") > 0 Or InStr(1, tok, "#This Row", vbTextCompare) > 0 Then
        t2 = Replace(tok, "[@[", "[[")
        t2 = Replace(t2, "[@", "[")
        t2 = Replace(t2, "[#This Row],", "", , , vbTextCompare)
        If Left$(t2, 1) = "[" Then
            Set lo = home.ListObject
            If Not lo Is Nothing Then t2 = lo.Name & t2
        End If
        Err.Clear
        Set x = Nothing
        Set x = home.Worksheet.Evaluate(t2)
        If TypeName(x) = "Range" Then
            Set ResolveRef = Intersect(x, x.Worksheet.Rows(home.Row))
            If Not ResolveRef Is Nothing Then Exit Function
        End If
    End If

    ' not a range: give back the value (a name's constant =0.05, or what Excel
    ' remembers from a closed file)
    If Not IsObject(x) Then v = x
End Function

' One cell in a closed file, read from disk: 'C:\x\[Book.xlsx]Sheet'!$A$1
Private Function ClosedFileValue(ByVal tok As String) As Variant
    Dim p As Long, addr As String, r1c1 As String
    ClosedFileValue = Empty
    p = InStrRev(tok, "!")
    If p = 0 Or Left$(tok, 1) <> "'" Then Exit Function         ' needs the full path
    addr = Mid$(tok, p + 1)
    If InStr(addr, ":") > 0 Or Not LooksLikeAddress(addr) Then Exit Function
    On Error Resume Next
    r1c1 = Application.ConvertFormula(addr, xlA1, xlR1C1, xlAbsolute)
    If Err.Number <> 0 Or Len(r1c1) = 0 Then Exit Function
    ClosedFileValue = Application.ExecuteExcel4Macro(Left$(tok, p) & r1c1)
    If Err.Number <> 0 Then ClosedFileValue = Empty
End Function

Private Function IsName(ByVal tok As String, ByVal home As Range) As Boolean
    Dim n As Object
    On Error Resume Next
    Set n = home.Worksheet.Names(tok)
    If n Is Nothing Then Set n = home.Worksheet.Parent.Names(tok)
    IsName = Not n Is Nothing
End Function

Private Function NameFormula(ByVal tok As String, ByVal home As Range) As String
    Dim n As Object
    On Error Resume Next
    Set n = home.Worksheet.Names(tok)
    If n Is Nothing Then Set n = home.Worksheet.Parent.Names(tok)
    If Not n Is Nothing Then NameFormula = n.RefersTo
End Function

' A1, $B$2, B2:C9, A:A, 1:5, Sheet1!A1 ... (not names / tables)
Public Function LooksLikeAddress(ByVal tok As String) As Boolean
    Dim p As Variant, s As String
    s = tok
    If InStr(s, "!") > 0 Then s = Mid$(s, InStrRev(s, "!") + 1)
    s = Replace(s, "$", "")
    If Right$(s, 1) = "#" Then s = Left$(s, Len(s) - 1)
    If Len(s) = 0 Then Exit Function
    For Each p In Split(s, ":")
        If Not (p Like "[A-Za-z]#*" Or p Like "[A-Za-z][A-Za-z]#*" Or p Like "[A-Za-z][A-Za-z][A-Za-z]#*" _
                Or p Like "[A-Za-z]" Or p Like "[A-Za-z][A-Za-z]" Or p Like "[A-Za-z][A-Za-z][A-Za-z]" _
                Or (IsNumeric(p) And Len(p) > 0)) Then Exit Function
        If p Like "*[A-Za-z]*#*[A-Za-z]*" Then Exit Function    ' FY2026A
    Next p
    LooksLikeAddress = True
End Function

'==============================================================================
' DEPENDENTS
'==============================================================================
Public Function DependentItems(ByVal c As Range) As Collection
    Dim out As New Collection, seen As Object, dd As Range, a As Range, cell As Range
    Dim ws As Worksheet, home As Worksheet, needles As Collection, n As Variant
    Dim t0 As Double, nm As Variant
    Set DependentItems = out
    Set seen = CreateObject("Scripting.Dictionary"): seen.CompareMode = vbTextCompare
    Set home = c.Worksheet
    TraceStopped = False
    t0 = Timer

    ' 1. other sheets / open files: Excel's own dependency tree (the off-sheet
    '    Trace Dependents arrow). If Excel won't draw arrows (protected sheet),
    '    read every formula that mentions this sheet or a name covering the cell.
    Dim nArrows As Long
    If Not ArrowDependents(c, out, seen, nArrows, OFF_SHEET_MAX) Then
        Set needles = New Collection
        needles.Add home.Name & "!"                         ' Inputs!A1
        needles.Add Replace(home.Name, "'", "''") & "'!"    ' 'My Inputs'!A1
        For Each nm In NamesCovering(c)
            needles.Add nm
        Next nm
        For Each ws In home.Parent.Worksheets
            If out.Count >= OFF_SHEET_MAX Then Exit For
            If Not ws Is home Then ScanSheetFor ws, needles, c, out, seen, t0
            If TraceStopped Then Exit For
        Next ws
    End If

    ' 2. same sheet (follows names too)
    On Error Resume Next
    Set dd = c.DirectDependents
    On Error GoTo 0
    If Not dd Is Nothing Then
        For Each a In dd.Areas
            For Each cell In a.Cells
                AddDependent out, seen, cell, c
                If out.Count >= TRACE_MAX Then Exit For
            Next cell
            If out.Count >= TRACE_MAX Then Exit For
        Next a
    End If

    SortItems out
End Function

Private Sub ScanSheetFor(ByVal ws As Worksheet, ByVal needles As Collection, ByVal target As Range, _
                         ByVal out As Collection, ByVal seen As Object, ByVal t0 As Double)
    Dim fr As Range, a As Range, arr As Variant, r As Long, col As Long, s As String, n As Variant, hit As Boolean
    On Error Resume Next
    Set fr = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
    On Error GoTo 0
    If fr Is Nothing Then Exit Sub
    Dim d As Long, cell As Range
    For Each a In fr.Areas
        If a.Cells.CountLarge = 1 Then
            arr = Array(CellFormula(a))
            d = Decide(CStr(arr(0)), ws, needles, target)
            If d = -1 Then d = IIf(FormulaUses(CStr(arr(0)), a, target), 1, 0)
            If d = 1 Then AddDependent out, seen, a, target
        Else
            arr = a.Formula
            For r = 1 To UBound(arr, 1)
                For col = 1 To UBound(arr, 2)
                    s = arr(r, col)
                    d = Decide(s, ws, needles, target)
                    If d <> 0 Then
                        Set cell = a.Cells(r, col)              ' only now: Range objects are slow
                        If d = -1 Then d = IIf(FormulaUses(s, cell, target), 1, 0)
                        If d = 1 Then
                            AddDependent out, seen, cell, target
                            If out.Count >= TRACE_MAX Then Exit Sub
                        End If
                    End If
                Next col
            Next r
        End If
        If Timer - t0 > DEP_SECONDS Or Timer < t0 Then TraceStopped = True: Exit Sub
        If out.Count >= TRACE_MAX Then Exit Sub
    Next a
End Sub

' 1 = this formula uses target, 0 = it doesn't, -1 = check it properly
'   needles(1), (2) = Sheet!  'Sheet'!   the rest = names covering target
Private Function Decide(ByVal s As String, ByVal ws As Worksheet, ByVal needles As Collection, ByVal target As Range) As Long
    Dim i As Long
    If Left$(s, 1) <> "=" Then Exit Function
    For i = 3 To needles.Count
        If InStr(1, s, needles(i), vbTextCompare) > 0 Then Decide = -1: Exit Function
    Next i
    If ws Is target.Worksheet Then Exit Function          ' same sheet: DirectDependents did it
    Decide = SheetRefScan(s, target)
    If Decide = 1 And InStr(s, """") > 0 Then Decide = -1 ' could be inside "text": check properly
End Function

' Every  Sheet!ref  /  'Sheet'!ref  in the text, checked against target without Excel
Private Function SheetRefScan(ByVal s As String, ByVal target As Range) As Long
    Dim needle As Variant, pos As Long, st As Long, j As Long, L As Long, prev As String, addr As String
    Dim nm As String, r As Long
    nm = target.Worksheet.Name
    L = Len(s)
    For Each needle In Array(nm & "!", "'" & Replace(nm, "'", "''") & "'!")
        pos = InStr(1, s, needle, vbTextCompare)
        Do While pos > 0
            If pos > 1 Then prev = Mid$(s, pos - 1, 1) Else prev = ""
            If Left$(needle, 1) <> "'" And (IsRefChar(prev) Or prev = "'") Then
                ' part of a longer sheet name (MyInputs!) - not ours
            ElseIf prev = ":" Or prev = "]" Then
                SheetRefScan = -1: Exit Function             ' 3D or another file
            Else
                st = pos + Len(needle): j = st
                Do While j <= L
                    If Not Mid$(s, j, 1) Like "[A-Za-z0-9$:]" Then Exit Do
                    j = j + 1
                Loop
                addr = Mid$(s, st, j - st)
                If Right$(addr, 1) = ":" Then addr = Left$(addr, Len(addr) - 1)
                If Len(addr) = 0 Or Not LooksLikeAddress(addr) Or Mid$(s, j, 1) = "#" Or Mid$(s, j, 1) = "[" Or Mid$(s, j, 1) = "(" Then
                    SheetRefScan = -1: Exit Function         ' a name, table or function after it
                End If
                r = QuickHit(nm & "!" & addr, target.Worksheet, target)
                If r <> 0 Then SheetRefScan = r: Exit Function
            End If
            pos = InStr(pos + 1, s, needle, vbTextCompare)
        Loop
    Next needle
End Function

' Does cell f's formula point at (or over) target?
Private Function FormulaUses(ByVal ftext As String, ByVal f As Range, ByVal target As Range) As Boolean
    Dim tok As Variant, r As Range, v As Variant, quick As Long
    For Each tok In FormulaRefs(ftext)
        quick = QuickHit(CStr(tok), f.Worksheet, target)
        If quick = 1 Then FormulaUses = True: Exit Function
        If quick = -1 Then                                  ' a name, table, 3D ...: ask Excel
            Set r = ResolveRef(CStr(tok), f, v)
            If Not r Is Nothing Then
                If r.Worksheet Is target.Worksheet Then
                    If Not Intersect(r, target) Is Nothing Then FormulaUses = True: Exit Function
                End If
            End If
        End If
    Next tok
End Function

' Plain references worked out from the text alone (100x faster than Evaluate):
'   1 = covers target, 0 = doesn't, -1 = can't tell (name, table, other file...)
Private Function QuickHit(ByVal tok As String, ByVal fromSheet As Worksheet, ByVal target As Range) As Long
    Dim p As Long, qual As String, addr As String, parts As Variant
    Dim r1 As Long, c1 As Long, r2 As Long, c2 As Long
    QuickHit = -1
    p = InStrRev(tok, "!")
    If p > 0 Then
        qual = Left$(tok, p - 1): addr = Mid$(tok, p + 1)
        If Left$(qual, 1) = "'" And Right$(qual, 1) = "'" Then qual = Replace(Mid$(qual, 2, Len(qual) - 2), "''", "'")
        If InStr(qual, "[") > 0 Or InStr(qual, ":") > 0 Then Exit Function     ' other file / 3D
    Else
        qual = fromSheet.Name: addr = tok
    End If
    If Not LooksLikeAddress(addr) Or Right$(addr, 1) = "#" Then Exit Function   ' name / table / spill
    If StrComp(qual, target.Worksheet.Name, vbTextCompare) <> 0 Then QuickHit = 0: Exit Function
    If Not fromSheet.Parent Is target.Worksheet.Parent And p = 0 Then QuickHit = 0: Exit Function

    parts = Split(Replace(addr, "$", ""), ":")
    If Not PartBounds(CStr(parts(0)), r1, c1, r2, c2) Then Exit Function
    If UBound(parts) = 1 Then
        Dim r3 As Long, c3 As Long, r4 As Long, c4 As Long
        If Not PartBounds(CStr(parts(1)), r3, c3, r4, c4) Then Exit Function
        If r3 < r1 Then r1 = r3
        If c3 < c1 Then c1 = c3
        If r4 > r2 Then r2 = r4
        If c4 > c2 Then c2 = c4
    End If
    If target.Row + target.Rows.Count - 1 >= r1 And target.Row <= r2 And _
       target.Column + target.Columns.Count - 1 >= c1 And target.Column <= c2 Then QuickHit = 1 Else QuickHit = 0
End Function

' "B7" -> rows 7-7, cols 2-2;  "B" -> all rows;  "7" -> all columns
Private Function PartBounds(ByVal s As String, r1 As Long, c1 As Long, r2 As Long, c2 As Long) As Boolean
    Dim i As Long, letters As String, digits As String, col As Long
    For i = 1 To Len(s)
        If Mid$(s, i, 1) Like "[A-Za-z]" Then letters = letters & Mid$(s, i, 1) Else digits = Mid$(s, i): Exit For
    Next i
    If Len(digits) > 0 And Not IsNumeric(digits) Then Exit Function
    If Len(letters) > 0 Then
        For i = 1 To Len(letters)
            col = col * 26 + (Asc(UCase$(Mid$(letters, i, 1))) - 64)
        Next i
        c1 = col: c2 = col
    Else
        c1 = 1: c2 = 16384
    End If
    If Len(digits) > 0 Then r1 = CLng(digits): r2 = r1 Else r1 = 1: r2 = 1048576
    PartBounds = True
End Function

' Names (workbook or sheet level) whose range covers the cell
Private Function NamesCovering(ByVal c As Range) As Collection
    Dim out As New Collection, n As Object, r As Range, nm As String
    Set NamesCovering = out
    If c.Worksheet.Parent.Names.Count > 2000 Then Exit Function    ' junk-name workbooks: skip
    For Each n In c.Worksheet.Parent.Names
        Set r = Nothing
        On Error Resume Next
        Set r = n.RefersToRange
        On Error GoTo 0
        If Not r Is Nothing Then
            If r.Worksheet Is c.Worksheet Then
                If Not Intersect(r, c) Is Nothing Then
                    nm = n.Name
                    If InStr(nm, "!") > 0 Then nm = Mid$(nm, InStrRev(nm, "!") + 1)
                    If Not LCase$(nm) Like "_xlfn.*" And Not LCase$(nm) Like "*_filterdatabase" Then out.Add nm
                End If
            End If
        End If
    Next n
End Function

Private Sub AddDependent(ByVal out As Collection, ByVal seen As Object, ByVal cell As Range, ByVal home As Range)
    Dim key As String
    key = RangeKey(cell)
    If seen.Exists(key) Then Exit Sub
    If cell.Address = home.Address And cell.Worksheet Is home.Worksheet Then Exit Sub
    seen.Add key, True
    out.Add RangeItem(cell, ShortAddress(cell, home), SheetPos(cell, home) * 1E+12 + CDbl(cell.Row) * 20000# + cell.Column)
End Sub

' This sheet first, then the others in tab order
Private Function SheetPos(ByVal r As Range, ByVal home As Range) As Double
    On Error Resume Next
    If r.Worksheet Is home.Worksheet Then SheetPos = 0 Else SheetPos = r.Worksheet.Index
End Function

'------------------------------------------------------------------------------
' Off-sheet dependents from Excel's own dependency tree: Trace Dependents
' arrows, followed with NavigateArrow (selection and arrows put back after).
' Returns False if Excel wouldn't draw them (protected sheet ...).
'------------------------------------------------------------------------------
Public Function ArrowDependents(ByVal c As Range, ByVal out As Collection, ByVal seen As Object, ByRef nArrows As Long, _
                                ByVal maxCount As Long) As Boolean
    Dim win As Window, sh As Object, sel As Object, act As Range, sr As Long, sc As Long
    Dim arrow As Long, link As Long, r As Range, su As Boolean, t0 As Double
    Set win = ActiveWindow: Set sh = ActiveSheet: Set sel = Selection: Set act = ActiveCell
    sr = win.ScrollRow: sc = win.ScrollColumn
    su = Application.ScreenUpdating
    Application.ScreenUpdating = False
    t0 = Timer
    On Error GoTo Failed
    c.Worksheet.Activate
    c.Worksheet.ClearArrows
    c.ShowDependents
    ' Excel numbers the off-sheet arrow (the little sheet icon) first; each of
    ' its links is one cell on another sheet or in another open file. Same-sheet
    ' arrows come after it - DirectDependents already has those.
    arrow = 1
    For link = 1 To 1000000
        Set r = Nothing
        On Error Resume Next
        Set r = c.NavigateArrow(False, arrow, link)
        On Error GoTo Failed
        If r Is Nothing Then Exit For                                   ' past the last link
        If r.Worksheet Is c.Worksheet Then Exit For                     ' no off-sheet arrow
        nArrows = nArrows + 1
        AddDependent out, seen, r, c
        If out.Count >= maxCount Then Exit For
        If Timer - t0 > DEP_SECONDS Or Timer < t0 Then TraceStopped = True: Exit For
    Next link
    ArrowDependents = True
CleanUp:
    On Error Resume Next
    c.Worksheet.ClearArrows
    win.Activate: sh.Activate
    win.ScrollRow = sr: win.ScrollColumn = sc
    sel.Select: act.Activate
    Application.ScreenUpdating = su
    Exit Function
Failed:
    Resume CleanUp                                  ' leave error mode first, then tidy up
End Function

Public Function ArrowProbe(ByVal sheetName As String, ByVal addr As String) As String
    Dim out As New Collection, seen As Object, n As Long, ok As Boolean
    Set seen = CreateObject("Scripting.Dictionary")
    ok = ArrowDependents(ActiveWorkbook.Worksheets(sheetName).Range(addr), out, seen, n, TRACE_MAX)
    ArrowProbe = ok & " arrows=" & n & " | " & ItemsText(out)
End Function

'==============================================================================
' ITEMS
'==============================================================================
Public Function RangeItem(ByVal r As Range, ByVal lab As String, ByVal sortKey As Double) As Variant
    Dim fx As String, note As String
    If r.Cells.CountLarge = 1 Then
        If r.HasFormula Then
            fx = CellFormula(r)
        ElseIf Not IsEmpty(r.Value2) Then
            fx = "input"
        End If
    End If
    If r.Worksheet.Visible <> xlSheetVisible Then note = "hidden sheet"
    RangeItem = Array(lab, RangeValueText(r), fx, r, sortKey, note)
End Function

Public Function RangeValueText(ByVal r As Range) As String
    Dim n As Double, s As Double
    On Error Resume Next
    n = r.Cells.CountLarge
    If n = 1 Then
        RangeValueText = CellText(r)
    Else
        s = Application.WorksheetFunction.Sum(r)
        If Err.Number <> 0 Then Err.Clear: RangeValueText = Format$(n, "#,##0") & " cells": Exit Function
        RangeValueText = Format$(n, "#,##0") & " cells, sum " & NumText(s)
    End If
End Function

Private Function CellText(ByVal c As Range) As String
    Dim t As String, v As Variant
    t = c.Text
    v = c.Value2
    If IsError(v) Then CellText = t: Exit Function
    If Len(t) > 0 And t Like "*#*" And Replace(t, "#", "") = "" Then t = ""     ' column too narrow
    If Len(t) = 0 And Not IsEmpty(v) Then t = ValueText(v)
    CellText = t
End Function

Private Function ValueText(ByVal v As Variant) As String
    If IsError(v) Then ValueText = "#error": Exit Function
    If IsArray(v) Then ValueText = "(several values)": Exit Function
    If VarType(v) = vbDouble Or VarType(v) = vbCurrency Or VarType(v) = vbLong Or VarType(v) = vbInteger Then
        ValueText = NumText(CDbl(v))
    Else
        ValueText = CStr(v)
    End If
End Function

Private Function NumText(ByVal d As Double) As String
    If d = Int(d) Then NumText = Format$(d, "#,##0") Else NumText = Format$(d, "#,##0.0###")
End Function

' A1 on the same sheet, Sheet!A1 on another, [Book]Sheet!A1 in another file
Public Function ShortAddress(ByVal r As Range, ByVal home As Range) As String
    Dim a As String, sh As String
    a = r.Address(False, False)
    If r.Worksheet Is home.Worksheet Then ShortAddress = a: Exit Function
    sh = r.Worksheet.Name
    If Not r.Worksheet.Parent Is home.Worksheet.Parent Then
        ShortAddress = "[" & r.Worksheet.Parent.Name & "]" & sh & "!" & a
        Exit Function
    End If
    If sh Like "*[!A-Za-z0-9_.]*" Or sh Like "#*" Then sh = "'" & Replace(sh, "'", "''") & "'"
    ShortAddress = sh & "!" & a
End Function

Private Function RangeKey(ByVal r As Range) As String
    RangeKey = r.Worksheet.Parent.Name & "|" & r.Worksheet.Name & "|" & r.Address
End Function

Private Sub SortItems(ByVal items As Collection)
    Dim arr() As Variant, n As Long, i As Long, j As Long, t As Variant
    n = items.Count
    If n < 2 Then Exit Sub
    ReDim arr(1 To n)
    For i = 1 To n: arr(i) = items(i): Next i
    For i = 2 To n                                  ' insertion sort (n <= 500)
        t = arr(i): j = i - 1
        Do While j >= 1
            If arr(j)(TI_SORT) <= t(TI_SORT) Then Exit Do
            arr(j + 1) = arr(j): j = j - 1
        Loop
        arr(j + 1) = t
    Next i
    For i = n To 1 Step -1: items.Remove i: Next i
    For i = 1 To n: items.Add arr(i): Next i
End Sub

' Cells of a multi-cell range, as list rows (trace into a range)
Public Function RangeCellItems(ByVal r As Range, ByVal home As Range) As Collection
    Dim out As New Collection, cell As Range
    Set RangeCellItems = out
    For Each cell In r.Cells
        If Not IsEmpty(cell.Value2) Or cell.HasFormula Then
            out.Add RangeItem(cell, ShortAddress(cell, home), out.Count)
        End If
        If out.Count >= TRACE_MAX Then Exit For
    Next cell
End Function

Public Function TraceWasCut() As Boolean
    TraceWasCut = TraceStopped
End Function

'==============================================================================
' TEST HOOKS
'==============================================================================
Public Function ItemsText(ByVal items As Collection) As String
    Dim it As Variant
    For Each it In items
        If Len(ItemsText) > 0 Then ItemsText = ItemsText & " ; "
        ItemsText = ItemsText & it(TI_LABEL) & " = " & it(TI_VALUE)
    Next it
End Function

Public Function LastTraceText() As String
    LastTraceText = LastTrace
End Function

' What a trace of a cell would list, without running the command
Public Function TraceProbe(ByVal sheetName As String, ByVal addr As String, ByVal deps As Boolean) As String
    Dim c As Range
    Set c = ActiveWorkbook.Worksheets(sheetName).Range(addr)
    If deps Then TraceProbe = ItemsText(DependentItems(c)) Else TraceProbe = ItemsText(PrecedentItems(c))
End Function

Public Function FormulaRefsText(ByVal f As String) As String
    Dim t As Variant
    For Each t In FormulaRefs(f)
        If Len(FormulaRefsText) > 0 Then FormulaRefsText = FormulaRefsText & " | "
        FormulaRefsText = FormulaRefsText & t
    Next t
End Function

' Open the window without blocking (screenshots). "__close" closes it.
Public Sub DemoTrace(ByVal sheetName As String, ByVal addr As String, ByVal deps As Boolean, ByVal keys As String)
    Dim f As Object, k As Variant
    For Each f In VBA.UserForms: Unload f: Next f
    If sheetName = "__close" Then Exit Sub
    Application.Goto ActiveWorkbook.Worksheets(sheetName).Range(addr)
    Set f = New frmTrace
    f.Start ActiveCell, deps
    For Each k In Split(keys, ",")
        If Len(Trim$(k)) > 0 Then f.PressKey Trim$(k)
    Next k
    f.Show vbModeless
End Sub

' Drive the trace window without showing it: keys = "down,down,right,tab,enter"
Public Function TraceFormProbe(ByVal sheetName As String, ByVal addr As String, ByVal deps As Boolean, ByVal keys As String) As String
    Dim f As frmTrace, k As Variant
    Application.Goto ActiveWorkbook.Worksheets(sheetName).Range(addr)
    Set f = New frmTrace
    f.Start ActiveCell, deps
    For Each k In Split(keys, ",")
        If Len(Trim$(k)) > 0 Then f.PressKey Trim$(k)
    Next k
    TraceFormProbe = f.ProbeState
    f.Finish
    Unload f
End Function
