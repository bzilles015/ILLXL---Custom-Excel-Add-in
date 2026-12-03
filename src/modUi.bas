Attribute VB_Name = "modUi"

Option Explicit

'  +=============================================================+
'  |   I  L  L  X  L   --   The Illest Excel Add-In             |
'  |   50+ Shortcuts  .  Zero Cost  .  All ILL                   |
'  |   github.com/bzilles015                                     |
'  +=============================================================+

'==============================================================================
' Module: modUi (Qxx)
' Purpose:
'   1) RunCmd - the ONE way every shortcut, ribbon button and gallery runs a
'      command. A single error handler means a failure never drops you into
'      the VBA Debug/End dialog: Excel is put back to normal and you get a
'      plain-English message instead.
'   2) Every message box and prompt in ILLXL goes through Ui* here, so the
'      automated tests can answer them (UiTestMode) instead of a person.
'   3) Small shared guards: WorkCells (skip the empty part of a whole-column
'      selection) and ConfirmBig (ask before writing to a huge selection).
'
' Public entry points:
'   Q01 - RunCmd                    Q02 - UiMsg / UiInput / UiPick / UiNote
'   Q06 - ShowCommandPalette (command search) + recent commands
'   Q03 - UiOpenFile / UiSaveFile   Q04 - WorkCells / ConfirmBig / RefFrom
'   Q05 - UiTestMode (tests)        Q07 - usage log (usage.csv)
'==============================================================================

Public Const BIG_SELECTION As Long = 50000       ' ask before writing more cells than this

'==== Test mode: scripted answers instead of dialogs ====
Private TestMode  As Boolean
Private Answers   As Collection                  ' next answers, in order
Private Shown     As String                      ' every message "shown" in test mode
Private LastErr   As String                      ' last error RunCmd caught
Private Picked    As Variant                     ' UiPick result holder (see Keep)
Private LastCmd   As String                      ' last command RunCmd started

'==== Usage log (Q07): one CSV row per command in %APPDATA%\ILLXL\usage.csv ====
Private Const USAGE_MAX_BYTES As Long = 1000000  ' ~10,000 rows, then usage.csv -> usage.old.csv
Private UsageFor  As String                      ' log path the on/off flag was read for
Private UsageOn   As Boolean
Private UseStep   As String                      ' cycle step the command landed on ("3/6")
Private UseDetail As String                      ' what the command noted (LogAction)
Private UsePopups As Long                        ' dialogs shown while it ran
Private UsePopup1 As String                      ' the first one's text
Private UseDepth  As Long                        ' >0 = running inside another command

'------------------------------------------------------------------------------
' Q01 - RunCmd - run one ILLXL command safely
'     Errors anywhere inside the command land here (VBA hands an unhandled
'     error up to the nearest handler). Unknown names are reported too.
'------------------------------------------------------------------------------
Public Sub RunCmd(ByVal cmd As String)
    Dim t0 As Double, cells As Double, via As String
    On Error GoTo Failed
    If UseDepth > 0 Then via = LastCmd               ' e.g. picked in Command Search
    UsageStart t0, cells
    UseDepth = UseDepth + 1
    LastErr = ""
    LastCmd = cmd                                    ' tests check a key press reached the right command
    Select Case cmd
        '---- Core / Settings
        Case "ShowSettings":                  ShowSettings
        Case "ShowCommandPalette":            ShowCommandPalette
        Case "TogglePerformanceMode":         TogglePerformanceMode
        Case "PerfSave":                      PerfSave           ' Ctrl+S / Shift+F12 while Performance Mode is on
        Case "PerfSaveAs":                    PerfSaveAs         ' F12 while Performance Mode is on
        Case "MakeRefsAbsolute":              MakeRefsAbsolute
        Case "MakeRefsRelative":              MakeRefsRelative
        Case "GoToNextBlank":                 GoToNextBlank
        Case "GoToNextError":                 GoToNextError
        Case "ToggleErrorChecking":           ToggleErrorChecking
        Case "RemoveUnusedStyles":            RemoveUnusedStyles
        '---- Formats
        Case "CycleNumberFormat":             CycleNumberFormat
        Case "CycleDateFormat":               CycleDateFormat
        Case "CycleCurrencyFormat":           CycleCurrencyFormat
        Case "CyclePercentFormat":            CyclePercentFormat
        Case "CycleOtherNumbers":             CycleOtherNumbers
        Case "IncreaseDecimal":               IncreaseDecimal
        Case "DecreaseDecimal":               DecreaseDecimal
        Case "ScaleUp":                       ScaleUp
        Case "ScaleDown":                     ScaleDown
        Case "ToggleSign":                    ToggleSign
        Case "DivideByHundred":               DivideByHundred
        Case "MultiplyByHundred":             MultiplyByHundred
        '---- Formulas
        Case "InsertCAGR":                    InsertCAGR
        Case "InsertPercentChange":           InsertPercentChange
        Case "EqualsLeft":                    EqualsLeft
        Case "ApplyGrowthRate":               ApplyGrowthRate
        Case "InsertQuickSum":                InsertQuickSum
        Case "InsertQuickAverage":            InsertQuickAverage
        '---- Styles
        Case "AutoColorSelection":            AutoColorSelection
        Case "CycleFont":                     CycleFont
        Case "CycleFill":                     CycleFill
        Case "CycleTextCase":                 CycleTextCase
        Case "CycleFontColor":                CycleFontColor
        Case "IncreaseFontSize":              IncreaseFontSize
        Case "DecreaseFontSize":              DecreaseFontSize
        Case "IndentIn":                      IndentIn
        Case "IndentOut":                     IndentOut
        Case "CenterAcrossSelection":         CenterAcrossSelection
        Case "InsertStaticNow":               InsertStaticNow
        Case "CycleInputStyle":               CycleInputStyle
        Case "CycleHeaderStyle":              CycleHeaderStyle
        Case "InsertHeadersFromPrompt":       InsertHeadersFromPrompt
        Case "InsertVarianceHeaders":         InsertVarianceHeaders
        Case "ApplyZeroCheckCF":              ApplyZeroCheckCF
        Case "ClearZeroCheckCF":              ClearZeroCheckCF
        Case "CycleTabColor":                 CycleTabColor
        Case "ApplyInputNexcess":             ApplyInputNexcess
        Case "ApplyInputWarm":               ApplyInputWarm
        Case "ApplyInputBanker":              ApplyInputBanker
        Case "ApplyInputGray":                ApplyInputGray
        Case "ApplyInputPeach":               ApplyInputPeach
        Case "ApplyInputOverride":            ApplyInputOverride
        '---- Borders
        Case "BorderTop":                     BorderTop
        Case "BorderBottom":                  BorderBottom
        Case "BorderLeft":                    BorderLeft
        Case "BorderRight":                   BorderRight
        Case "BordersOutlineInside":          BordersOutlineInside
        Case "ApplySumBar":                   ApplySumBar
        Case "ApplyDoubleSumBar":             ApplyDoubleSumBar
        '---- Unit tags
        Case "CycleUnitTag_Value_Uniform":    CycleUnitTag_Value_Uniform
        Case "CycleUnitTag_Duration_Uniform": CycleUnitTag_Duration_Uniform
        Case "CycleUnitTag_Rate_Uniform":     CycleUnitTag_Rate_Uniform
        Case "RemoveUnitTag":                 RemoveUnitTag
        '---- Model tools
        Case "AuditHardcodes":                AuditHardcodes
        Case "AuditInconsistent":             AuditInconsistent
        Case "AuditExternalLinks":            AuditExternalLinks
        Case "FindMergedCells":               FindMergedCells
        Case "FixMergedCells":                FixMergedCells
        Case "CleanUpNames":                  CleanUpNames
        Case "TracePrecedents":               TracePrecedents
        Case "TraceDependents":               TraceDependents
        Case "DistinctFormulas":              DistinctFormulas
        Case "PrepareToShare":                PrepareToShare
        Case "UnhideAll":                     UnhideAll
        Case "ToggleGridlinesAll":            ToggleGridlinesAll
        Case "CopyCellAddress":               CopyCellAddress
        Case "SendReady":                     SendReady
        Case "ToggleIfError":                 ToggleIfError
        Case "ToggleRound":                   ToggleRound
        Case "BuildSheetIndex":               BuildSheetIndex
        Case "CheckForUpdates":               CheckForUpdates
        '---- Undo (Ctrl+Z after an ILLXL command)
        Case "UndoLastAction":                UndoLastAction
        Case Else
            If cmd Like "pick:*:*" Then                 ' ribbon gallery: "pick:galNum:2"
                GalleryPick Split(cmd, ":")(1), CLng(Split(cmd, ":")(2))
            Else
                Err.Raise vbObjectError + 513, , "'" & cmd & "' is not an ILLXL command."
            End If
    End Select
    UseDepth = UseDepth - 1
    UsageWrite cmd, cells, t0, via, ""
    Exit Sub

Failed:
    Dim msg As String
    msg = FriendlyError(Err.Number, Err.Description)
    On Error Resume Next
    Application.ScreenUpdating = True                ' never leave the screen frozen
    Application.Cursor = xlDefault
    On Error GoTo 0
    LastErr = cmd & ": " & msg
    UiMsg IIf(cmd Like "pick:*", "That ribbon choice", "'" & CommandInfo(cmd)(1) & "'") & _
          " couldn't finish." & vbCrLf & vbCrLf & msg, vbExclamation
    UseDepth = UseDepth - 1
    UsageWrite cmd, cells, t0, via, msg
End Sub

' Plain-English versions of the errors people actually hit
Private Function FriendlyError(ByVal num As Long, ByVal desc As String) As String
    On Error Resume Next
    If num = 1004 And TypeName(ActiveSheet) = "Worksheet" Then     ' Excel refused a change...
        If ActiveSheet.ProtectContents Then                          ' ...because of protection
            FriendlyError = "This sheet is protected. Unprotect it first (Review > Unprotect Sheet)."
            Exit Function
        End If
    End If
    Select Case num
        Case 1004: FriendlyError = "Excel refused the change: " & desc
        Case 7, 14: FriendlyError = "Out of memory - try a smaller selection, or turn on Performance Mode."
        Case Else:  FriendlyError = desc & "  (error " & num & ")"
    End Select
End Function

'------------------------------------------------------------------------------
' Q02 - Messages and prompts
'------------------------------------------------------------------------------
Public Function UiMsg(ByVal text As String, Optional ByVal buttons As VbMsgBoxStyle = vbInformation) As VbMsgBoxResult
    UsagePopup text
    If TestMode Then                                 ' default = the "go ahead" button
        Shown = Shown & text & vbLf
        UiMsg = NextAnswer(IIf((buttons And 7) <= vbOKCancel, vbOK, vbYes))
    Else
        UiMsg = MsgBox(text, buttons, "ILLXL")
    End If
End Function

' A message that needs no answer goes to the status bar instead of a box
' (with a beep when the command did nothing, so it isn't missed).
Public Sub UiNote(ByVal text As String, Optional ByVal withBeep As Boolean = False)
    If withBeep And Not TestMode Then Beep
    FlashStatus "ILLXL  " & text
End Sub

' Plain text box. Returns "" when canceled.
Public Function UiInput(ByVal prompt As String, ByVal title As String, Optional ByVal default As String = "") As String
    UsagePopup prompt
    If TestMode Then
        Shown = Shown & prompt & vbLf
        Dim a As Variant
        a = NextAnswer(default)
        If VarType(a) = vbBoolean Then UiInput = "" Else UiInput = CStr(a)   ' "cancel" -> ""
    Else
        UiInput = InputBox(prompt, "ILLXL - " & title, default)
    End If
End Function

' Excel's InputBox: kind 1 = number, 8 = cell/range, 9 = number OR range.
' Returns a Double, a Range, or False when canceled. In test mode a range
' answer is an address on the active sheet ("B2", "Sheet2!A1:A5").
Public Function UiPick(ByVal prompt As String, ByVal title As String, ByVal kind As Long, _
                       Optional ByVal default As Variant) As Variant
    Dim a As Variant
    UsagePopup prompt
    If TestMode Then
        Shown = Shown & prompt & vbLf
        a = NextAnswer(False)
        If VarType(a) = vbBoolean Then UiPick = False: Exit Function
        If IsNumeric(a) And kind <> 8 Then UiPick = CDbl(a): Exit Function
        If InStr(a, "!") > 0 Then
            Set UiPick = ActiveWorkbook.Worksheets(Replace(Split(a, "!")(0), "'", "")).Range(Split(a, "!")(1))
        Else
            Set UiPick = ActiveSheet.Range(a)
        End If
        Exit Function
    End If
    ' Passing the result straight into a Variant argument keeps it as-is - a
    ' Range stays a Range (a plain assignment would read its value instead).
    Keep Application.InputBox(prompt, "ILLXL - " & title, default, Type:=kind)
    If IsObject(Picked) Then
        Set UiPick = Picked
    ElseIf IsEmpty(Picked) Then
        UiPick = False
    Else
        UiPick = Picked                              ' a number, or False = canceled
    End If
End Function

Private Sub Keep(ByVal v As Variant)
    If IsObject(v) Then Set Picked = v Else Picked = v
End Sub

'------------------------------------------------------------------------------
' Q02b - CycleStatus - where a cycle landed, in the status bar
'     "ILLXL  Number format 3/5   1,234.6   #,##0.0"
'     step is 0-based; detail is the step's name, format or tag.
'------------------------------------------------------------------------------
Public Sub CycleStatus(ByVal what As String, ByVal stepIndex As Long, ByVal stepCount As Long, _
                       Optional ByVal detail As String = "")
    Dim msg As String
    msg = "ILLXL  " & what & "  " & (stepIndex + 1) & "/" & stepCount
    UseStep = (stepIndex + 1) & "/" & stepCount
    If Len(detail) > 0 Then msg = msg & "   " & detail
    FlashStatus msg
End Sub

' A format step for the status bar: how the active cell's number looks in it,
' then the format code (shortened if long)
Public Function FormatDetail(ByVal fmt As String) As String
    Dim v As Variant, code As String
    code = fmt
    If Len(code) > 45 Then code = Left$(code, 42) & "..."
    On Error Resume Next
    v = ActiveCell.Value2
    If Not IsEmpty(v) And Not IsError(v) And VarType(v) <> vbString And VarType(v) <> vbBoolean Then
        FormatDetail = Trim$(Application.WorksheetFunction.Text(v, fmt))
        If Len(FormatDetail) > 0 Then FormatDetail = FormatDetail & "      " & code: Exit Function
    End If
    FormatDetail = code
End Function

'------------------------------------------------------------------------------
' Q03 - File dialogs (False when canceled)
'------------------------------------------------------------------------------
Public Function UiOpenFile(ByVal filter As String, ByVal title As String) As Variant
    If TestMode Then UiOpenFile = NextAnswer(False) Else UiOpenFile = Application.GetOpenFilename(filter, , title)
End Function

' Folder picker; False when canceled (tests: the queued answer)
Public Function UiPickFolder(ByVal title As String) As Variant
    If TestMode Then
        UiPickFolder = NextAnswer(False)
    Else
        UiPickFolder = False
        With Application.FileDialog(4)              ' 4 = msoFileDialogFolderPicker
            .Title = title
            If .Show = -1 Then UiPickFolder = .SelectedItems(1)
        End With
    End If
End Function

Public Function UiSaveFile(ByVal initial As String, ByVal filter As String, ByVal title As String) As Variant
    If TestMode Then UiSaveFile = NextAnswer(False) Else UiSaveFile = Application.GetSaveAsFilename(initial, filter, , title)
End Function

'------------------------------------------------------------------------------
' Q04 - Shared guards
'------------------------------------------------------------------------------

' The part of rng that can hold anything - a whole-column selection becomes
' just its used rows, so loops stay fast. Nothing when it's all empty.
Public Function WorkCells(ByVal rng As Range) As Range
    Set WorkCells = Intersect(rng, rng.Worksheet.UsedRange)
End Function

' Cells for a formatting loop: the whole selection when it's a normal size;
' for a huge one (whole columns) just the used part, so it stays instant.
Public Function LoopCells(ByVal rng As Range) As Range
    If rng.Cells.CountLarge <= BIG_SELECTION Then Set LoopCells = rng: Exit Function
    Set LoopCells = WorkCells(rng)
    If LoopCells Is Nothing Then Set LoopCells = rng.Cells(1, 1)
End Function

' Cells a "write into every cell" command should fill. A normal selection is
' used as-is; a huge one (whole columns / rows) becomes the used part of the
' sheet - selecting column A means "the rows I have", not a million empty cells.
Public Function WriteCells(ByVal rng As Range) As Range
    If rng.Cells.CountLarge <= BIG_SELECTION Then
        Set WriteCells = rng
    Else                                             ' the sheet's used ROWS, in the selected columns
        Set WriteCells = Intersect(rng, rng.Worksheet.UsedRange.EntireRow)
    End If
End Function

' True if it's OK to write into every cell of rng (asks above BIG_SELECTION)
Public Function ConfirmBig(ByVal rng As Range, ByVal what As String) As Boolean
    If rng.Cells.CountLarge <= BIG_SELECTION Then ConfirmBig = True: Exit Function
    ConfirmBig = (UiMsg(what & " will write to " & Format$(rng.Cells.CountLarge, "#,##0") & _
                        " cells. Continue?", vbOKCancel + vbQuestion) = vbOK)
End Function

' Address of target as seen from a formula in host: adds the sheet (and
' workbook) name when target lives somewhere else.
Public Function RefFrom(ByVal host As Range, ByVal target As Range, Optional ByVal absolute As Boolean = False) As String
    If target.Worksheet.Parent Is host.Worksheet.Parent Then
        RefFrom = target.Address(absolute, absolute)
        If Not target.Worksheet Is host.Worksheet Then RefFrom = "'" & Replace(target.Worksheet.Name, "'", "''") & "'!" & RefFrom
    Else
        RefFrom = target.Address(absolute, absolute, External:=True)
    End If
End Function

' A number as formula text - always "." for decimals, whatever the PC's locale
Public Function NumText(ByVal v As Double) As String
    NumText = Trim$(Str$(v))
    If Left$(NumText, 1) = "." Then NumText = "0" & NumText
    If Left$(NumText, 2) = "-." Then NumText = "-0" & Mid$(NumText, 2)
End Function

'------------------------------------------------------------------------------
' Q06 - ShowCommandPalette  (Ctrl+Alt+Shift+Q)
'     The window only picks; the pick then runs here through RunCmd, after
'     the window is gone - so commands that ask for a cell work normally.
'     Recent picks are kept in settings.ini [Palette] Recent.
'------------------------------------------------------------------------------
Public Sub ShowCommandPalette()
    Dim f As frmPalette, pick As String
    EnsureSettings
    Set f = New frmPalette
    If TestMode Then Unload f: Exit Sub             ' tests: build it, never block on it
    f.Show                                          ' modal; Enter / Esc hide it
    pick = f.Chosen
    Unload f
    If Len(pick) = 0 Then Exit Sub
    RememberCommand pick
    RunCmd pick
End Sub

' Most recent first (an empty array when there are none)
Public Function RecentCommands() As Variant
    Dim s As String
    s = AppSetting("Palette", "Recent", "")
    If Len(s) = 0 Then RecentCommands = Array() Else RecentCommands = Split(s, ",")
End Function

Public Sub RememberCommand(ByVal macro As String)
    Dim old As Variant, out As String, i As Long, n As Long
    old = RecentCommands()
    out = macro: n = 1
    For i = 0 To UBound(old)
        If n >= 6 Then Exit For
        If StrComp(old(i), macro, vbTextCompare) <> 0 And IsCommand(old(i)) Then
            out = out & "," & old(i): n = n + 1
        End If
    Next i
    SetAppSetting "Palette", "Recent", out
End Sub

' Test hook: the top results for a search ("" = recent first), comma-separated
Public Function PaletteProbe(ByVal q As String) As String
    Dim f As frmPalette
    EnsureSettings
    Set f = New frmPalette
    PaletteProbe = f.Probe(q)
    Unload f
End Function

' Test hook - open the window with a search typed, without blocking (screenshots)
Public Sub DemoPalette(ByVal q As String)
    Dim f As Object
    EnsureSettings
    For Each f In VBA.UserForms: Unload f: Next f
    If q = "__close" Then Exit Sub
    Set f = New frmPalette
    f.SetQuery q
    f.Show vbModeless
End Sub

' Test hook: the shortcut shown on row 1 for a search
Public Function PaletteProbeKey(ByVal q As String) As String
    Dim f As frmPalette
    EnsureSettings
    Set f = New frmPalette
    f.Probe q
    PaletteProbeKey = f.ProbeKeyAt(0)
    Unload f
End Function

'------------------------------------------------------------------------------
' Q05 - Test mode
'------------------------------------------------------------------------------
Public Sub UiTestMode(ByVal onOff As Boolean)
    TestMode = onOff
    Set Answers = New Collection
    Shown = ""
End Sub

' Queue the next answer(s). "cancel" = the user cancels.
Public Sub UiAnswer(ByVal a As Variant)
    If Answers Is Nothing Then Set Answers = New Collection
    If VarType(a) = vbString Then
        If LCase$(a) = "cancel" Then a = False
    End If
    Answers.Add a
End Sub

Public Function UiTesting() As Boolean
    UiTesting = TestMode
End Function

Public Function UiShown() As String
    UiShown = "" & Shown
End Function

Public Function UiLastError() As String
    UiLastError = "" & LastErr
End Function

Public Function UiLastCommand() As String
    UiLastCommand = "" & LastCmd
End Function

Public Sub UiResetLastCommand()
    LastCmd = ""
End Sub

Public Function UiIsTest() As Boolean
    UiIsTest = TestMode
End Function

Private Function NextAnswer(ByVal fallback As Variant) As Variant
    If Answers Is Nothing Then NextAnswer = fallback: Exit Function
    If Answers.Count = 0 Then NextAnswer = fallback: Exit Function
    NextAnswer = Answers(1)
    Answers.Remove 1
End Function

'------------------------------------------------------------------------------
' Q07 - Usage log  (%APPDATA%\ILLXL\usage.csv)
'     One row per command: when, which, the cycle step it landed on, how many
'     cells were selected, how long it took, how many dialogs it showed (and
'     the first one's text), the command it ran inside (Command Search) and
'     the address it noted. No cell values, no file or sheet names.
'     Stays on this PC. Off:  [General] UsageLog=0  in settings.ini.
'     tools/usage-report.py turns it into a summary.
'------------------------------------------------------------------------------
Private Sub UsageStart(ByRef t0 As Double, ByRef cells As Double)
    t0 = Timer
    UseStep = "": UseDetail = "": UsePopups = 0: UsePopup1 = ""
    On Error Resume Next
    If TypeName(Selection) = "Range" Then cells = Selection.CountLarge
End Sub

' Commands call this through LogAction to say what they touched
Public Sub UsageNote(ByVal detail As String)
    UseDetail = Left$(detail, 60)
End Sub

Private Sub UsagePopup(ByVal text As String)
    UsePopups = UsePopups + 1
    If UsePopups = 1 Then UsePopup1 = Left$(Replace(Replace(text, vbCr, " "), vbLf, " "), 80)
End Sub

Private Sub UsageWrite(ByVal cmd As String, ByVal cells As Double, ByVal t0 As Double, _
                       ByVal via As String, ByVal errText As String)
    Dim path As String, f As Integer, ms As Double, fresh As Boolean
    On Error GoTo Done                              ' logging never breaks a command
    path = UsageLogPath()
    If path <> UsageFor Then                        ' read the switch once per settings folder
        UsageFor = path
        UsageOn = (AppSetting("General", "UsageLog", "1") <> "0")
    End If
    If Not UsageOn Then GoTo Done
    If Len(Dir$(Left$(path, InStrRev(path, "\")), vbDirectory)) = 0 Then GoTo Done   ' no settings folder yet
    If Len(Dir$(path)) > 0 Then
        If FileLen(path) > USAGE_MAX_BYTES Then
            Dim old As String
            old = Left$(path, Len(path) - 4) & ".old.csv"
            If Len(Dir$(old)) > 0 Then Kill old
            Name path As old
            fresh = True
        End If
    Else
        fresh = True
    End If
    ms = (Timer - t0) * 1000#
    If ms < 0 Then ms = ms + 86400000#              ' ran past midnight
    f = FreeFile
    Open path For Append As #f
    If fresh Then Print #f, "timestamp,command,step,cells,ms,popups,first_popup,via,detail,error"
    Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss") & "," & Csv(cmd) & "," & Csv(UseStep) & "," & _
              cells & "," & Round(ms) & "," & UsePopups & "," & Csv(UsePopup1) & "," & _
              Csv(via) & "," & Csv(UseDetail) & "," & Csv(Left$(errText, 80))
Done:
    On Error Resume Next
    If f > 0 Then Close #f
    UseStep = "": UseDetail = "": UsePopups = 0: UsePopup1 = ""
End Sub

Private Function Csv(ByVal s As String) As String
    If InStr(s, ",") + InStr(s, """") + InStr(s, vbLf) + InStr(s, vbCr) > 0 Then
        Csv = """" & Replace(Replace(Replace(s, """", """"""), vbCr, " "), vbLf, " ") & """"
    Else
        Csv = s
    End If
End Function

' Re-read [General] UsageLog on the next command (after settings.ini changes)
Public Sub UsageLogReset()
    UsageFor = ""
End Sub
