Option Explicit

'  +=============================================================+
'  |   I  L  L  X  L   --   The Illest Excel Add-In             |
'  |   50+ Shortcuts  .  Zero Cost  .  All ILL                   |
'  |   github.com/bzilles015                                     |
'  +=============================================================+

'==============================================================================
' Form: frmPalette  (Ctrl+Alt+Shift+Q)
' Purpose:
'   Command search. Type part of a command's name, press Enter, it runs.
'   Every row shows the command's group and its shortcut in the active
'   preset, so the keys get learned along the way. With nothing typed, the
'   commands run from here most recently come first.
'
'   Keys:  Enter run   Up / Down / PgUp / PgDn move   Esc close.  A click runs.
'
'   The window only picks - ShowCommandPalette (modUi) hides it, then runs
'   the pick through RunCmd like any other key press, so commands that ask
'   for a cell (CAGR, Quick SUM) work normally.
'
'   Controls are created in code (like frmSettings); events arrive through
'   clsUiEvents and land in OnUi / OnKeyDown.
'==============================================================================

Private Const FW As Single = 460        ' inside width
Private Const FH As Single = 318        ' inside height
Private Const PAD As Single = 12
Private Const MAX_RECENT As Long = 6

Private cBg As Long, cText As Long, cMuted As Long, cLine As Long

Private Hooks   As Collection           ' keeps every clsUiEvents alive
Private txtQ    As MSForms.TextBox
Private lst     As MSForms.ListBox
Private lblDesc As MSForms.Label
Private Busy    As Boolean              ' True while filling the list (ignore its Click)
Private Macros  As Variant              ' macro name per list row
Private Rows    As Long

Public Chosen As String                 ' macro picked ("" = closed without a pick)

'==============================================================================
' OPEN / CLOSE
'==============================================================================
Private Sub UserForm_Initialize()
    cBg = RGB(255, 255, 255): cText = RGB(17, 24, 39)
    cMuted = RGB(107, 114, 128): cLine = RGB(209, 213, 219)
    Set Hooks = New Collection

    Me.Caption = "ILLXL - Commands"
    Me.BackColor = cBg
    Me.Width = FW + 12: Me.Height = FH + 29
    Me.Font.Name = "Segoe UI": Me.Font.Size = 9

    Set txtQ = Me.Controls.Add("Forms.TextBox.1")
    With txtQ
        .Left = PAD: .Top = PAD: .Width = FW - 2 * PAD: .Height = 24
        .SpecialEffect = fmSpecialEffectFlat: .BorderStyle = fmBorderStyleSingle: .BorderColor = cLine
        .Font.Name = "Segoe UI": .Font.Size = 11: .ForeColor = cText
    End With
    Hook txtQ, "txtQ"

    Set lst = Me.Controls.Add("Forms.ListBox.1")
    With lst
        .Left = PAD: .Top = PAD + 32: .Width = FW - 2 * PAD: .Height = 222
        .SpecialEffect = fmSpecialEffectFlat: .BorderStyle = fmBorderStyleSingle: .BorderColor = cLine
        .Font.Name = "Segoe UI": .Font.Size = 9.5: .ForeColor = cText
        .ColumnCount = 3: .ColumnWidths = "236 pt;84 pt;98 pt"
    End With
    Hook lst, "lstCmds"

    Set lblDesc = NewLabel("", PAD, PAD + 262, FW - 2 * PAD, 28, cText)
    NewLabel "Enter  run        Up / Down  move        Esc  close", PAD, FH - 22, FW - 2 * PAD, 14, cMuted

    Fill ""
End Sub

' InsideWidth is only reliable once the window exists (same as frmSettings)
Private Sub UserForm_Activate()
    Me.Width = FW + (Me.Width - Me.InsideWidth)
    Me.Height = FH + (Me.Height - Me.InsideHeight)
    txtQ.SetFocus
End Sub

' The X button just hides it, so ShowCommandPalette can still read Chosen
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True: Chosen = "": Me.Hide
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
' EVENTS  (called by clsUiEvents)
'==============================================================================
Public Sub OnUi(ByVal id As String, ByVal evt As String)
    If Busy Then Exit Sub
    Select Case id
        Case "txtQ":    Fill txtQ.Text
        Case "lstCmds": RunSelected                     ' a click runs it
    End Select
End Sub

Public Sub OnKeyDown(ByVal id As String, ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If id <> "txtQ" Then Exit Sub
    Select Case KeyCode
        Case vbKeyReturn:   KeyCode = 0: RunSelected
        Case vbKeyEscape:   KeyCode = 0: Chosen = "": Me.Hide
        Case vbKeyUp:       KeyCode = 0: MoveBy -1
        Case vbKeyDown:     KeyCode = 0: MoveBy 1
        Case vbKeyPageUp:   KeyCode = 0: MoveBy -10
        Case vbKeyPageDown: KeyCode = 0: MoveBy 10
    End Select
End Sub

Public Sub OnHover(ByVal id As String)                  ' clsUiEvents calls this for labels
End Sub

Private Sub RunSelected()
    If lst.ListIndex < 0 Or Rows = 0 Then Exit Sub
    Chosen = Macros(lst.ListIndex)
    Me.Hide                                             ' ShowCommandPalette runs it
End Sub

Private Sub MoveBy(ByVal delta As Long)
    Dim i As Long
    If Rows = 0 Then Exit Sub
    i = lst.ListIndex + delta
    If i < 0 Then i = 0
    If i > Rows - 1 Then i = Rows - 1
    Busy = True: lst.ListIndex = i: Busy = False
    ShowDesc
End Sub

Private Sub ShowDesc()
    If lst.ListIndex < 0 Or Rows = 0 Then lblDesc.Caption = "": Exit Sub
    lblDesc.Caption = CommandInfo(Macros(lst.ListIndex))(2)
End Sub

'==============================================================================
' FILTER + RANK
'==============================================================================
Private Sub Fill(ByVal q As String)
    Dim names As Variant, keys As Object, recent As Variant
    Dim m() As String, sc() As Long, n As Long, i As Long, j As Long
    Dim s As Long, info As Variant, tm As String, ts As Long

    names = CommandNames()
    Set keys = KeyAssignments()
    recent = RecentCommands()
    ReDim m(0 To UBound(names)): ReDim sc(0 To UBound(names))
    q = LCase$(Trim$(q))

    For i = 0 To UBound(names)
        If names(i) <> "ShowCommandPalette" Then
            info = CommandInfo(names(i))
            s = MatchScore(q, info, names(i))
            If s >= 0 Then
                j = RecentPos(recent, names(i))
                If j >= 0 Then s = s + IIf(Len(q) = 0, 1000 - j, 3)   ' recent first
                m(n) = names(i): sc(n) = s: n = n + 1
            End If
        End If
    Next i

    ' stable insertion sort, best score first (ties keep catalog order)
    For i = 1 To n - 1
        tm = m(i): ts = sc(i): j = i - 1
        Do While j >= 0
            If sc(j) >= ts Then Exit Do
            m(j + 1) = m(j): sc(j + 1) = sc(j): j = j - 1
        Loop
        m(j + 1) = tm: sc(j + 1) = ts
    Next i

    Busy = True
    lst.Clear
    Rows = n
    If n > 0 Then
        Dim grid() As String
        ReDim grid(0 To n - 1, 0 To 2)
        ReDim Preserve m(0 To n - 1)
        For i = 0 To n - 1
            info = CommandInfo(m(i))
            grid(i, 0) = info(1): grid(i, 1) = info(0)
            If keys.Exists(m(i)) Then grid(i, 2) = keys(m(i))
        Next i
        lst.List = grid
        lst.ListIndex = 0
        Macros = m
    Else
        Macros = Array()
    End If
    Busy = False
    ShowDesc
End Sub

' -1 = no match. Every typed word must appear somewhere; where it appears
' decides the score (start of the name > start of a word > anywhere in the
' name > group / macro name > description).
Private Function MatchScore(ByVal q As String, ByVal info As Variant, ByVal macro As String) As Long
    Dim w As Variant, lab As String, other As String, desc As String
    If Len(q) = 0 Then Exit Function
    lab = LCase$(info(1)): other = LCase$(info(0) & " " & macro): desc = LCase$(info(2))
    For Each w In Split(q, " ")
        If Len(w) > 0 Then
            If Left$(lab, Len(w)) = w Then
                MatchScore = MatchScore + 30
            ElseIf InStr(1, lab, " " & w) > 0 Or InStr(1, lab, "/" & w) > 0 Or InStr(1, lab, "(" & w) > 0 Then
                MatchScore = MatchScore + 20
            ElseIf InStr(1, lab, w) > 0 Then
                MatchScore = MatchScore + 10
            ElseIf InStr(1, other, w) > 0 Then
                MatchScore = MatchScore + 5
            ElseIf InStr(1, desc, w) > 0 Then
                MatchScore = MatchScore + 2
            Else
                MatchScore = -1: Exit Function
            End If
        End If
    Next w
End Function

Private Function RecentPos(ByVal recent As Variant, ByVal macro As String) As Long
    Dim i As Long
    RecentPos = -1
    For i = 0 To UBound(recent)
        If StrComp(recent(i), macro, vbTextCompare) = 0 Then RecentPos = i: Exit Function
    Next i
End Function

'==============================================================================
' TEST HOOK - top results for a search, without showing the window
'==============================================================================
Public Function Probe(ByVal q As String) As String
    Dim i As Long
    Fill q
    For i = 0 To Rows - 1
        If i > 0 Then Probe = Probe & ","
        Probe = Probe & Macros(i)
        If i = 4 Then Exit For
    Next i
End Function

' Type into the search box (screenshots)
Public Sub SetQuery(ByVal q As String)
    txtQ.Text = q                                       ' Change event refills the list
End Sub

Public Function ProbeKeyAt(ByVal row As Long) As String
    If row < Rows Then ProbeKeyAt = lst.List(row, 2)
End Function

Public Function MaxRecent() As Long
    MaxRecent = MAX_RECENT
End Function
