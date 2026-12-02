Option Explicit

'  +=============================================================+
'  |   I  L  L  X  L   --   The Illest Excel Add-In             |
'  |   50+ Shortcuts  .  Zero Cost  .  All ILL                   |
'  |   github.com/bzilles015                                     |
'  +=============================================================+

'==============================================================================
' Form: frmTrace  (Trace Precedents Ctrl+Alt+[ / Trace Dependents Ctrl+Alt+])
' Purpose:
'   The list of a cell's precedents (or dependents) with each one's value and
'   formula. Moving through the list jumps the sheet there, so you see each
'   input in place; Esc puts everything back the way it was.
'
'   Keys:  Up / Down / PgUp / PgDn   move (the sheet follows)
'          Enter      stay at the selected cell (F5 + Enter goes back)
'          Esc        back to where you started
'          Right      trace into the selected cell (or list a range's cells)
'          Left       back out one level
'          Tab        switch precedents / dependents
'          typing     filters the list
'
'   The lists come from modTrace (PrecedentItems / DependentItems); this
'   window only shows them and moves around. Controls are created in code
'   (like frmPalette); events arrive through clsUiEvents.
'==============================================================================

Private Const FW As Single = 640        ' inside width
Private Const FH As Single = 404        ' inside height
Private Const PAD As Single = 12

Private cBg As Long, cText As Long, cMuted As Long, cLine As Long, cAccent As Long

Private Hooks    As Collection          ' keeps every clsUiEvents alive
Private lblTitle As MSForms.Label
Private lblCell  As MSForms.Label
Private lblCrumb As MSForms.Label
Private lblNote  As MSForms.Label
Private txtQ     As MSForms.TextBox
Private lst      As MSForms.ListBox
Private Busy     As Boolean

' Levels: each = Array(cell or range, kind "pre" / "dep" / "cells", items, list index)
Private Levels   As Collection
Private Items    As Collection          ' items of the top level
Private View()   As Long                ' list row -> item number (after the filter)
Private Rows     As Long

' Where the user started (Esc comes back here)
Private oWin As Window, oSheet As Object, oSel As Object, oCell As Range
Private oRow As Long, oCol As Long

Public Result As String                 ' "go" / "esc"
Public TargetR As Range                 ' where Enter landed

'==============================================================================
' OPEN / CLOSE
'==============================================================================
Private Sub UserForm_Initialize()
    cBg = RGB(255, 255, 255): cText = RGB(17, 24, 39)
    cMuted = RGB(107, 114, 128): cLine = RGB(209, 213, 219): cAccent = RGB(29, 78, 216)
    Set Hooks = New Collection
    Set Levels = New Collection
    Result = "esc"

    Me.Caption = "ILLXL - Trace"
    Me.BackColor = cBg
    Me.Width = FW + 12: Me.Height = FH + 29
    Me.Font.Name = "Segoe UI": Me.Font.Size = 9

    Set lblTitle = NewLabel("", PAD, PAD, FW - 2 * PAD, 18, cText)
    lblTitle.Font.Size = 11: lblTitle.Font.Bold = True
    Set lblCell = NewLabel("", PAD, PAD + 20, FW - 2 * PAD, 28, cMuted)
    Set lblCrumb = NewLabel("", PAD, PAD + 48, FW - 2 * PAD, 14, cAccent)

    Set txtQ = Me.Controls.Add("Forms.TextBox.1")
    With txtQ
        .Left = PAD: .Top = PAD + 66: .Width = 200: .Height = 20
        .SpecialEffect = fmSpecialEffectFlat: .BorderStyle = fmBorderStyleSingle: .BorderColor = cLine
        .Font.Name = "Segoe UI": .Font.Size = 9.5: .ForeColor = cText
    End With
    Hook txtQ, "txtQ"
    NewLabel "type to filter", PAD + 208, PAD + 69, 120, 14, cMuted

    With NewLabel("Reference", PAD + 6, PAD + 94, 186, 14, cMuted): .Font.Bold = True: End With
    With NewLabel("Value", PAD + 198, PAD + 94, 114, 14, cMuted): .Font.Bold = True: End With
    With NewLabel("Formula", PAD + 318, PAD + 94, 200, 14, cMuted): .Font.Bold = True: End With

    Set lst = Me.Controls.Add("Forms.ListBox.1")
    With lst
        .Left = PAD: .Top = PAD + 110: .Width = FW - 2 * PAD: .Height = 234
        .SpecialEffect = fmSpecialEffectFlat: .BorderStyle = fmBorderStyleSingle: .BorderColor = cLine
        .Font.Name = "Segoe UI": .Font.Size = 9.5: .ForeColor = cText
        .ColumnCount = 3: .ColumnWidths = "190 pt;118 pt;290 pt"
    End With
    Hook lst, "lst"

    Set lblNote = NewLabel("", PAD, PAD + 348, FW - 2 * PAD, 14, cMuted)
    NewLabel "Up / Down  move (the sheet follows)     Enter  stay there     Esc  back to start" & vbLf & _
             "Right  trace into     Left  back out     Tab  precedents / dependents", _
             PAD, FH - 30, FW - 2 * PAD, 28, cMuted
End Sub

Private Sub UserForm_Activate()
    Me.Width = FW + (Me.Width - Me.InsideWidth)
    Me.Height = FH + (Me.Height - Me.InsideHeight)
    txtQ.SetFocus
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Result = "esc": Me.Hide
End Sub

Private Function NewLabel(ByVal caption As String, ByVal l As Single, ByVal t As Single, _
                          ByVal w As Single, ByVal h As Single, ByVal fore As Long) As MSForms.Label
    Dim c As MSForms.Label
    Set c = Me.Controls.Add("Forms.Label.1")
    With c
        .Caption = caption: .Left = l: .Top = t: .Width = w: .Height = h
        .Font.Name = "Segoe UI": .Font.Size = 9: .ForeColor = fore
        .WordWrap = True: .BackStyle = fmBackStyleTransparent
    End With
    Set NewLabel = c
End Function

Private Sub Hook(ByVal c As Object, ByVal id As String)
    Dim h As New clsUiEvents
    Set h.Owner = Me: h.Id = id
    Select Case TypeName(c)
        Case "ListBox": Set h.Lst = c
        Case "TextBox": Set h.Txt = c
    End Select
    Hooks.Add h
End Sub

'==============================================================================
' START / FINISH  (called by modTrace.OpenTrace)
'==============================================================================
Public Sub Start(ByVal c As Range, ByVal deps As Boolean)
    Set oWin = ActiveWindow
    Set oSheet = ActiveSheet
    Set oSel = Selection
    Set oCell = ActiveCell
    oRow = oWin.ScrollRow: oCol = oWin.ScrollColumn
    PushLevel c, IIf(deps, "dep", "pre")
End Sub

' After the window closes: stay at the pick (with Excel's Go To history
' pointing back at the start), or put everything back.
Public Sub Finish()
    Application.ScreenUpdating = False
    RestoreStart
    If Result = "go" And Not TargetR Is Nothing Then
        On Error Resume Next
        Application.Goto TargetR                        ' F5 + Enter now returns to the start
        BringIntoView TargetR
        On Error GoTo 0
        Application.ScreenUpdating = True
        UiNote "Trace: at " & ShortAddress(TargetR, oCell) & "   (F5 + Enter goes back to " & oCell.Address(False, False) & ")"
    Else
        Application.ScreenUpdating = True
    End If
End Sub

Private Sub RestoreStart()
    On Error Resume Next
    oWin.Activate
    oSheet.Activate
    oWin.ScrollRow = oRow: oWin.ScrollColumn = oCol
    oSel.Select
    oCell.Activate
End Sub

'==============================================================================
' LEVELS
'==============================================================================
Private Sub PushLevel(ByVal target As Range, ByVal kind As String)
    Dim its As Collection
    Application.StatusBar = "ILLXL: tracing " & target.Address(False, False) & "..."
    Select Case kind
        Case "pre":   Set its = PrecedentItems(target)
        Case "dep":   Set its = DependentItems(target)
        Case "cells": Set its = RangeCellItems(target, oCell)
    End Select
    Application.StatusBar = False
    If Levels.Count > 0 Then SaveIndex
    Levels.Add Array(target, kind, its, 0)
    ShowLevel
    If kind = "dep" And TraceWasCut() Then lblNote.Caption = "Big workbook: stopped searching other sheets after a few seconds; the list may be incomplete."
End Sub

Private Sub SaveIndex()
    Dim lv As Variant
    lv = Levels(Levels.Count)
    lv(3) = lst.ListIndex
    Levels.Remove Levels.Count
    Levels.Add lv
End Sub

Private Sub ShowLevel()
    Dim lv As Variant, target As Range, kind As String, s As String, i As Long
    lv = Levels(Levels.Count)
    Set target = lv(0): kind = lv(1): Set Items = lv(2)

    Select Case kind
        Case "pre":   s = "Precedents of "
        Case "dep":   s = "Dependents of "
        Case "cells": s = "Cells in "
    End Select
    lblTitle.Caption = s & ShortAddress(target, oCell) & "   (" & Items.Count & IIf(Items.Count >= TRACE_MAX, "+", "") & ")"

    If target.Cells.CountLarge = 1 Then
        If target.HasFormula Then s = CellFormula(target) Else s = "input"
        lblCell.Caption = Left$(s, 220) & IIf(Len(s) > 220, "...", "") & "     = " & RangeValueText(target)
    Else
        lblCell.Caption = RangeValueText(target)
    End If

    s = ""
    For i = 1 To Levels.Count
        If i > 1 Then s = s & "  >  "
        s = s & ShortAddress(Levels(i)(0), oCell)
    Next i
    lblCrumb.Caption = IIf(Levels.Count > 1, s, "")
    lblNote.Caption = ""
    If Items.Count = 0 Then
        Select Case kind
            Case "pre":   lblNote.Caption = "No cell references here (an input, or constants only). Tab shows what uses it."
            Case "dep":   lblNote.Caption = "Nothing in this workbook uses this cell. Tab shows its precedents."
            Case "cells": lblNote.Caption = "Every cell in this range is empty."
        End Select
    End If

    Busy = True: txtQ.Text = "": Busy = False
    Fill ""
    If Rows > 0 Then
        i = lv(3)
        If i < 0 Or i > Rows - 1 Then i = 0
        Busy = True: lst.ListIndex = i: Busy = False
        Preview
    End If
End Sub

Private Sub Fill(ByVal q As String)
    Dim i As Long, n As Long, it As Variant, grid() As String, lab As String
    q = LCase$(Trim$(q))
    Busy = True
    lst.Clear
    Rows = 0
    If Items.Count > 0 Then
        ReDim View(0 To Items.Count - 1)
        ReDim grid(0 To Items.Count - 1, 0 To 2)
        For i = 1 To Items.Count
            it = Items(i)
            If Len(q) = 0 Or InStr(1, it(TI_LABEL) & " " & it(TI_FORMULA), q, vbTextCompare) > 0 Then
                lab = it(TI_LABEL)
                If Len(it(TI_NOTE)) > 0 And it(TI_NOTE) <> "name" Then lab = lab & "  (" & it(TI_NOTE) & ")"
                grid(n, 0) = lab: grid(n, 1) = it(TI_VALUE): grid(n, 2) = it(TI_FORMULA)
                View(n) = i
                n = n + 1
            End If
        Next i
        Rows = n
        If n > 0 Then
            Dim g2() As String, r As Long, col As Long
            ReDim g2(0 To n - 1, 0 To 2)
            For r = 0 To n - 1
                For col = 0 To 2: g2(r, col) = grid(r, col): Next col
            Next r
            lst.List = g2
            lst.ListIndex = 0
        End If
    End If
    Busy = False
End Sub

'==============================================================================
' EVENTS  (called by clsUiEvents)
'==============================================================================
Public Sub OnUi(ByVal id As String, ByVal evt As String)
    If Busy Then Exit Sub
    Select Case id
        Case "txtQ"
            Fill txtQ.Text
            Preview
        Case "lst"
            If evt = "DblClick" Then PressKey "enter" Else Preview
    End Select
End Sub

Public Sub OnKeyDown(ByVal id As String, ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Dim k As String
    Select Case KeyCode
        Case vbKeyReturn:   k = "enter"
        Case vbKeyEscape:   k = "esc"
        Case vbKeyUp:       k = "up"
        Case vbKeyDown:     k = "down"
        Case vbKeyPageUp:   k = "pgup"
        Case vbKeyPageDown: k = "pgdn"
        Case vbKeyRight:    k = "right"
        Case vbKeyLeft:     k = "left"
        Case vbKeyTab:      k = "tab"
        Case Else:          Exit Sub
    End Select
    KeyCode = 0
    PressKey k
    If id = "lst" Then txtQ.SetFocus                    ' keep typing going to the filter
End Sub

Public Sub OnHover(ByVal id As String)
End Sub

' One key, by name (the tests drive the window through this)
Public Sub PressKey(ByVal k As String)
    Select Case LCase$(k)
        Case "down": MoveBy 1
        Case "up":   MoveBy -1
        Case "pgdn": MoveBy 10
        Case "pgup": MoveBy -10
        Case "enter": GoSelected
        Case "esc":   Result = "esc": Set TargetR = Nothing: Me.Hide
        Case "right": TraceInto
        Case "left":  BackOut
        Case "tab":   SwitchMode
        Case Else
            If Left$(k, 7) = "filter:" Then txtQ.Text = Mid$(k, 8)
    End Select
End Sub

'==============================================================================
' ACTIONS
'==============================================================================
Private Function Current() As Variant
    If Rows = 0 Or lst.ListIndex < 0 Then Current = Empty: Exit Function
    Current = Items(View(lst.ListIndex))
End Function

Private Function CurrentRange() As Range
    Dim it As Variant
    it = Current()
    If IsEmpty(it) Then Exit Function
    If IsObject(it(TI_RANGE)) Then
        If Not it(TI_RANGE) Is Nothing Then Set CurrentRange = it(TI_RANGE)
    End If
End Function

Private Sub MoveBy(ByVal delta As Long)
    Dim i As Long
    If Rows = 0 Then Exit Sub
    i = lst.ListIndex + delta
    If i < 0 Then i = 0
    If i > Rows - 1 Then i = Rows - 1
    Busy = True: lst.ListIndex = i: Busy = False
    Preview
End Sub

' Jump the sheet to the selected item (the window stays open)
Private Sub Preview()
    Dim r As Range, it As Variant
    it = Current()
    If IsEmpty(it) Then Exit Sub
    Set r = CurrentRange()
    If r Is Nothing Then lblNote.Caption = Explain(it): Exit Sub
    If r.Worksheet.Visible <> xlSheetVisible Then lblNote.Caption = "On a hidden sheet (" & r.Worksheet.Name & "): Unhide All to visit it.": Exit Sub
    lblNote.Caption = ""
    On Error Resume Next
    Application.Goto r
    BringIntoView r
End Sub

Private Function Explain(ByVal it As Variant) As String
    Select Case it(TI_NOTE)
        Case "file not open": Explain = "In another file that isn't open. Open it to follow this link."
        Case "name":          Explain = "A name holding a value, not a cell: " & it(TI_FORMULA)
        Case "broken":        Explain = "The formula has a #REF! - a reference that was deleted."
        Case Else:            Explain = "Excel can't go to this reference (3D or unknown sheet)."
    End Select
End Function

Private Sub GoSelected()
    Dim r As Range
    Set r = CurrentRange()
    If r Is Nothing Then Beep: Exit Sub
    If r.Worksheet.Visible <> xlSheetVisible Then Beep: Exit Sub
    Set TargetR = r
    Result = "go"
    Me.Hide
End Sub

Private Sub TraceInto()
    Dim r As Range, kind As String
    Set r = CurrentRange()
    If r Is Nothing Then Beep: Exit Sub
    kind = Levels(Levels.Count)(1)
    If r.Cells.CountLarge > 1 Then
        PushLevel r, "cells"
    ElseIf kind = "dep" Then
        PushLevel r, "dep"
    ElseIf r.HasFormula Then
        PushLevel r, "pre"
    Else
        lblNote.Caption = r.Address(False, False) & " is an input - nothing further back. Tab shows what uses it."
        Beep
    End If
End Sub

Private Sub BackOut()
    If Levels.Count <= 1 Then Beep: Exit Sub
    Levels.Remove Levels.Count
    ShowLevel
End Sub

Private Sub SwitchMode()
    Dim lv As Variant, target As Range, kind As String
    lv = Levels(Levels.Count)
    Set target = lv(0): kind = lv(1)
    If kind = "cells" Then Beep: Exit Sub
    Levels.Remove Levels.Count
    PushLevel target, IIf(kind = "pre", "dep", "pre")
End Sub

Private Sub BringIntoView(ByVal r As Range)
    Dim vr As Range
    On Error Resume Next
    Set vr = ActiveWindow.VisibleRange
    If vr Is Nothing Then Exit Sub
    If Intersect(vr, r.Cells(1, 1)) Is Nothing Then
        ActiveWindow.ScrollRow = Application.Max(1, r.Row - 4)
        ActiveWindow.ScrollColumn = Application.Max(1, r.Column - 2)
    End If
End Sub

'==============================================================================
' TEST HOOK - the window's state as text
'   title | crumb | selected row label | active cell after the keys | result
'==============================================================================
Public Function ProbeState() As String
    Dim it As Variant, sel As String
    it = Current()
    If Not IsEmpty(it) Then sel = it(TI_LABEL)
    ProbeState = lblTitle.Caption & " | " & lblCrumb.Caption & " | " & sel & " | " & _
                 ActiveSheet.Name & "!" & ActiveCell.Address(False, False) & " | " & Result & " | " & lblNote.Caption
End Function
