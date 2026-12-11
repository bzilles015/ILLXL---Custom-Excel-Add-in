Attribute VB_Name = "modSettings"

Option Explicit

'  +=============================================================+
'  |   I  L  L  X  L   --   The Illest Excel Add-In             |
'  |   50+ Shortcuts  .  Zero Cost  .  All ILL                   |
'  |   github.com/bzilles015                                     |
'  +=============================================================+

'==============================================================================
' Module: modSettings (Pxx)
' Purpose:
'   Presets. Every cycle list, color convention and shortcut key lives in a
'   plain-text preset file instead of being hard-coded in the macros.
'
'   Files (UTF-8, editable in Notepad, easy to share):
'     %APPDATA%\ILLXL\presets\<Name>.ini   up to MAX_PRESETS (10) of them
'     %APPDATA%\ILLXL\settings.ini         remembers the active preset
'
'   The shipped presets (Classic, Investment Banking, Corporate FP&A; plus Company
'   in the Company build) are also stored on the
'   add-in's hidden _Presets sheet. They are written to disk on first run,
'   and the FIRST shipped preset (the edition's default - Company or Classic
'   Home) is the fallback for anything a preset
'   leaves out or gets wrong - so a broken file can never break a shortcut.
'
'   Macros read the cfg* variables below (loaded once, fast per keystroke).
'   This module is the loaded view of the active preset. Where presets live and
'   how they are read and written (files, INI text, import/export) is modPresets.
'
' Public entry points:
'   P01 - LoadSettings / EnsureSettings     P02 - ApplyPreset
'   P03 - PresetNames                       P04 - ShowSettings  (Ctrl+Alt+Shift+S)
'   P05 - ImportPreset                      P06 - OpenPresetFolder
'   P07 - KeyToOnKey                        P08 - KeyAssignments
'==============================================================================

'==== Constants ====
Public Const MAX_PRESETS As Long = 10          ' presets you can keep on disk at once
Public Const CLR_NONE    As Long = -1           ' "none"   (no fill / no tab color)
Public Const CLR_STRIPE  As Long = -2           ' "stripe" (diagonal stripe fill)
Public Const BDR_NONE    As Long = 0            ' border cycle step: no line
Public Const BDR_DOUBLE  As Long = 99           ' border cycle step: double line

'==== Types ====
Public Type ColorItem                   ' Fills, FontColors, TabColors
    Name  As String
    Color As Long                       ' RGB, CLR_NONE or CLR_STRIPE
End Type

Public Type StyleItem                   ' InputStyles (border used) / HeaderStyles
    Name   As String
    Fill   As Long
    Font   As Long
    Border As Long
End Type

'==== Loaded settings (read by the macros) ====
Public cfgNumFormats    As Variant      ' 0-based String arrays, never empty
Public cfgCurFormats    As Variant
Public cfgPctFormats    As Variant
Public cfgDateFormats   As Variant
Public cfgOtherFormats  As Variant
Public cfgStampFormats  As Variant
Public cfgFonts         As Variant
Public cfgBorderSteps   As Variant      ' Long: xlThin, xlMedium, ... BDR_NONE, BDR_DOUBLE
Public cfgTagsValue     As Variant
Public cfgTagsDuration  As Variant
Public cfgTagsRate      As Variant
Public cfgVarianceLabels As Variant
Public cfgHeaderPrompt  As String
Public cfgIfErrorValue  As String      ' ToggleIfError fallback, e.g. 0  ""  NA()
Public cfgRoundDigits   As String      ' ToggleRound digits
Public cfgSendZoom      As String      ' SendReady zoom % ("" = leave each sheet's zoom)

Public cfgFills()        As ColorItem
Public cfgFontColors()   As ColorItem
Public cfgTabColors()    As ColorItem
Public cfgInputStyles()  As StyleItem
Public cfgHeaderStyles() As StyleItem

Public cfgClrHardcode   As Long         ' Auto-Color convention
Public cfgClrFormula    As Long
Public cfgClrSameSheet  As Long
Public cfgClrCrossSheet As Long
Public cfgClrExternal   As Long
Public cfgClrZeroOK     As Long         ' Zero-check CF
Public cfgClrZeroBad    As Long
Public cfgClrMerged     As Long         ' Find Merged Cells highlight
Public cfgHdrInsertFill As Long         ' Insert Headers / Variance Headers
Public cfgHdrInsertFont As Long

Public ActivePreset     As String

'==== Load state ====
Private Loaded       As Boolean
Private Ini          As Object          ' merged settings: section -> (key -> value)
Private BaseIni      As Object          ' first shipped preset (fallback)
Private Warnings     As String          ' problems found while loading, shown once
Private QuietLoad    As Boolean         ' tests: no message boxes

'------------------------------------------------------------------------------
' P01 - LoadSettings
'     First shipped preset (the default) with the catalog's default keys
'     filled in (BaseData), then the active preset on top of it.
'     List sections (1=, 2=, ...) replace the whole list; other sections
'     replace key by key, so new ILLXL settings always get a default.
'------------------------------------------------------------------------------
Public Sub LoadSettings()
    Dim path As String
    Warnings = ""
    EnsurePresetFiles
    MigrateOldPresetNames

    Set BaseIni = BaseData()
    Set Ini = BaseData()

    ActivePreset = ReadActivePreset()
    path = PresetPath(ActivePreset)
    If Len(Dir$(path)) > 0 Then
        OverlayIni Ini, ParseIni(ReadUtf8(path))
    ElseIf StrComp(ActivePreset, BasePreset(), vbTextCompare) <> 0 Then
        AddWarning "Preset '" & ActivePreset & "' was not found - using " & BasePreset() & "."
        ActivePreset = BasePreset()
    End If

    ReadAllSettings
    Loaded = True
    CycleReset

    If Len(Warnings) > 0 And Not QuietLoad Then
        UiMsg "Some settings in preset '" & ActivePreset & "' could not be used." & vbCrLf & _
              "ILLXL defaults were used for these:" & vbCrLf & vbCrLf & Warnings, vbExclamation
    End If
End Sub

Public Sub EnsureSettings()
    If Not Loaded Then LoadSettings
End Sub

Public Function SettingsWarnings() As String
    SettingsWarnings = Warnings
End Function

'------------------------------------------------------------------------------
' P02 - ApplyPreset - switch preset, reload, rebind keys
'------------------------------------------------------------------------------
Public Sub ApplyPreset(ByVal presetName As String)
    SetAppSetting "General", "ActivePreset", presetName
    UnbindAllKeys                                   ' release the old preset's keys first
    LoadSettings
    BindAllKeys
    RefreshRibbon                                   ' tooltips show the new keys
    FlashStatus "ILLXL preset: " & ActivePreset
End Sub

'------------------------------------------------------------------------------
' P04 - ShowSettings  (Ctrl+Alt+Shift+S) - opens the Settings window
'------------------------------------------------------------------------------
Public Sub ShowSettings()
    EnsureSettings
    If UiIsTest() Then                              ' tests: build the window, never block on it
        Dim f As Object
        Set f = New frmSettings
        Unload f
        Exit Sub
    End If
    frmSettings.Show
End Sub

'------------------------------------------------------------------------------
' P07 - KeyToOnKey - "Ctrl+Alt+Shift+M" -> "^%+M"   ("" if not valid)
'------------------------------------------------------------------------------
Public Function KeyToOnKey(ByVal friendly As String) As String
    Dim parts As Variant, i As Long, mods As String, k As String
    Dim useCtrl As Boolean, useAlt As Boolean, useShift As Boolean
    KeyToOnKey = ""                                 ' real empty string (safe for COM callers)
    friendly = Trim$(friendly)
    If Len(friendly) = 0 Then Exit Function
    parts = Split(friendly, "+")
    For i = 0 To UBound(parts) - 1
        Select Case LCase$(Trim$(parts(i)))
            Case "ctrl":  useCtrl = True
            Case "alt":   useAlt = True
            Case "shift": useShift = True
            Case Else:    Exit Function                 ' unknown modifier
        End Select
    Next i
    ' fixed order (^ % +) so "Shift+Alt+X" and "Alt+Shift+X" match
    mods = IIf(useCtrl, "^", "") & IIf(useAlt, "%", "") & IIf(useShift, "+", "")

    k = Trim$(parts(UBound(parts)))
    Select Case LCase$(k)
        Case "up", "down", "left", "right", "backspace", "delete", "insert", "home", "end", _
             "pgup", "pgdn", "enter", "tab", "esc", "scrolllock", "numlock", "capslock", "break"
            k = "{" & UCase$(k) & "}"
        Case Else
            If LCase$(k) Like "f#" Or LCase$(k) Like "f1#" Then
                k = "{" & UCase$(k) & "}"               ' F1..F15
            ElseIf Len(k) <> 1 Then
                Exit Function                           ' unknown key name
            ElseIf InStr("+^%~(){}[]=-_", k) > 0 Then
                k = "{" & k & "}"                       ' characters OnKey needs in braces
            ElseIf k Like "[A-Za-z]" Then
                k = IIf(InStr(mods, "+") > 0, UCase$(k), LCase$(k))
            End If
    End Select
    KeyToOnKey = mods & k
End Function

'------------------------------------------------------------------------------
' P08 - KeyAssignments - [Keys] section: macro name -> friendly key
'       DisabledKeyList - [General] DisabledKeys as OnKey codes
'------------------------------------------------------------------------------
Public Function KeyAssignments() As Object
    EnsureSettings
    If Ini.Exists("Keys") Then Set KeyAssignments = Ini("Keys") Else Set KeyAssignments = NewDict()
End Function

Public Function DisabledKeyList() As Variant
    Dim raw As Variant, i As Long, out As String, code As String
    EnsureSettings
    raw = SplitList(IniValue(Ini, "General", "DisabledKeys", ""))
    For i = 0 To UBound(raw)
        code = KeyToOnKey(raw(i))
        If Len(code) > 0 Then out = out & "|" & code         ' bad ones reported by CheckKeys
    Next i
    If Len(out) = 0 Then DisabledKeyList = Array() Else DisabledKeyList = Split(Mid$(out, 2), "|")
End Function

'------------------------------------------------------------------------------
' Test hook - point ILLXL at a temp folder and silence message boxes
'------------------------------------------------------------------------------
Public Function ActivePresetName() As String
    EnsureSettings
    ActivePresetName = ActivePreset
End Function

Public Sub SetSettingsRoot(ByVal folder As String, Optional ByVal quiet As Boolean = True)
    SettingsRoot = folder
    QuietLoad = quiet
    Loaded = False
End Sub

'==============================================================================
' READING SETTINGS INTO cfg* VARIABLES
'==============================================================================
Private Sub ReadAllSettings()
    cfgNumFormats = FormatList("NumberFormats")
    cfgCurFormats = FormatList("CurrencyFormats")
    cfgPctFormats = FormatList("PercentFormats")
    cfgDateFormats = FormatList("DateFormats")
    cfgOtherFormats = FormatList("OtherFormats")
    cfgStampFormats = FormatList("TimestampFormats")
    cfgFonts = TextList("Fonts")

    ColorList "Fills", True, cfgFills
    ColorList "FontColors", False, cfgFontColors
    ColorList "TabColors", True, cfgTabColors
    StyleList "InputStyles", cfgInputStyles
    StyleList "HeaderStyles", cfgHeaderStyles

    cfgClrHardcode = ColorSetting("AutoColor", "Hardcode")
    cfgClrFormula = ColorSetting("AutoColor", "Formula")
    cfgClrSameSheet = ColorSetting("AutoColor", "SameSheetLink")
    cfgClrCrossSheet = ColorSetting("AutoColor", "CrossSheetLink")
    cfgClrExternal = ColorSetting("AutoColor", "ExternalLink")
    cfgClrZeroOK = ColorSetting("ZeroCheck", "Zero")
    cfgClrZeroBad = ColorSetting("ZeroCheck", "NonZero")
    cfgClrMerged = ColorSetting("MergedCells", "Highlight")
    cfgHdrInsertFill = ColorSetting("Headers", "InsertFill")
    cfgHdrInsertFont = ColorSetting("Headers", "InsertFont")

    cfgHeaderPrompt = IniValue(Ini, "Headers", "PromptDefault", "")
    cfgIfErrorValue = IniValue(Ini, "Formulas", "IfErrorValue", "0")
    If Len(cfgIfErrorValue) = 0 Then cfgIfErrorValue = "0"
    cfgRoundDigits = IniValue(Ini, "Formulas", "RoundDigits", "0")
    If Not IsNumeric(cfgRoundDigits) Then AddWarning "[Formulas] RoundDigits=" & cfgRoundDigits: cfgRoundDigits = "0"
    cfgSendZoom = IniValue(Ini, "General", "SendReadyZoom", "")
    If Len(cfgSendZoom) > 0 Then
        If Not IsNumeric(cfgSendZoom) Then
            AddWarning "[General] SendReadyZoom=" & cfgSendZoom: cfgSendZoom = ""
        ElseIf CLng(cfgSendZoom) < 10 Or CLng(cfgSendZoom) > 400 Then
            AddWarning "[General] SendReadyZoom must be 10-400": cfgSendZoom = ""
        End If
    End If
    cfgVarianceLabels = SplitSetting("Headers", "VarianceLabels")
    cfgTagsValue = SplitSetting("UnitTags", "Value")
    cfgTagsDuration = SplitSetting("UnitTags", "Duration")
    cfgTagsRate = SplitSetting("UnitTags", "Rate")
    cfgBorderSteps = BorderSteps()
    CheckKeys
End Sub

'--- [Keys] / DisabledKeys sanity check: report problems, never fail -------------
Private Sub CheckKeys()
    Dim seen As Object, macro As Variant, code As String, k As Variant
    Set seen = NewDict()
    For Each k In SplitList(IniValue(Ini, "General", "DisabledKeys", ""))
        If Len(KeyToOnKey(k)) = 0 Then AddWarning "[General] DisabledKeys: '" & k & "' is not a key"
    Next k
    If Not Ini.Exists("Keys") Then Exit Sub
    For Each macro In Ini("Keys").Keys
        code = KeyToOnKey(Ini("Keys")(macro))
        If Not IsCommand(macro) Then
            AddWarning "[Keys] " & macro & ": no such ILLXL command"
        ElseIf Len(Ini("Keys")(macro)) > 0 And Len(code) = 0 Then
            AddWarning "[Keys] " & macro & "=" & Ini("Keys")(macro) & ": key not recognized"
        ElseIf Len(code) > 0 Then
            If seen.Exists(code) Then
                AddWarning "[Keys] " & Ini("Keys")(macro) & " is used by both " & seen(code) & _
                           " and " & macro & " (" & macro & " wins)"
            End If
            seen(code) = macro
        End If
    Next macro
End Sub

'--- Number formats: drops any format Excel rejects ----------------------------
Private Function FormatList(ByVal sec As String) As Variant
    Dim items As Variant, i As Long, out As String, probe As Range
    Set probe = ThisWorkbook.Worksheets(PRESET_SHEET).Range("Z1")
    items = ListValues(Ini, sec)
    For i = 0 To UBound(items)
        On Error Resume Next
        probe.NumberFormat = items(i)
        If Err.Number = 0 Then
            out = out & vbLf & items(i)
        Else
            AddWarning "[" & sec & "] " & (i + 1) & "=" & items(i)
        End If
        On Error GoTo 0
    Next i
    probe.NumberFormat = "General"
    If Len(out) = 0 Then FormatList = ListValues(BaseIni, sec) Else FormatList = Split(Mid$(out, 2), vbLf)
End Function

Private Function TextList(ByVal sec As String) As Variant
    TextList = ListValues(Ini, sec)
    If UBound(TextList) < 0 Then TextList = ListValues(BaseIni, sec)
End Function

'--- "Name | #color" lists ------------------------------------------------------
'     Bad lines are skipped (and reported). A list with nothing usable falls
'     back to the shipped list.
Private Sub ColorList(ByVal sec As String, ByVal allowNone As Boolean, ByRef out() As ColorItem, _
                      Optional ByVal src As Object = Nothing)
    Dim items As Variant, parts As Variant, i As Long, n As Long, clr As Long
    If src Is Nothing Then Set src = Ini
    items = ListValues(src, sec)
    If UBound(items) >= 0 Then
        ReDim out(0 To UBound(items))
        For i = 0 To UBound(items)
            parts = SplitPipe(items(i))
            If ParseColor(parts(UBound(parts)), allowNone, clr) Then
                out(n).Name = Trim$(parts(0)): out(n).Color = clr
                n = n + 1
            Else
                AddWarning "[" & sec & "] " & (i + 1) & "=" & items(i)
            End If
        Next i
    End If
    If n > 0 Then
        ReDim Preserve out(0 To n - 1)
    ElseIf Not src Is BaseIni Then
        ColorList sec, allowNone, out, BaseIni
    Else
        ReDim out(0 To 0): out(0).Name = "Black": out(0).Color = 0
    End If
End Sub

'--- "Name | fill | font | border" lists -------------------------------------
'     Border is optional (black if left out).
Private Sub StyleList(ByVal sec As String, ByRef out() As StyleItem, Optional ByVal src As Object = Nothing)
    Dim items As Variant, parts As Variant, i As Long, n As Long, f1 As Long, f2 As Long, f3 As Long
    If src Is Nothing Then Set src = Ini
    items = ListValues(src, sec)
    If UBound(items) >= 0 Then
        ReDim out(0 To UBound(items))
        For i = 0 To UBound(items)
            parts = SplitPipe(items(i) & " | | |")                 ' pad missing columns
            If ParseColor(parts(1), False, f1) And ParseColor(parts(2), False, f2) Then
                If Not ParseColor(parts(3), False, f3) Then f3 = 0
                out(n).Name = Trim$(parts(0)): out(n).Fill = f1: out(n).Font = f2: out(n).Border = f3
                n = n + 1
            Else
                AddWarning "[" & sec & "] " & (i + 1) & "=" & items(i)
            End If
        Next i
    End If
    If n > 0 Then
        ReDim Preserve out(0 To n - 1)
    ElseIf Not src Is BaseIni Then
        StyleList sec, out, BaseIni
    Else
        ReDim out(0 To 0): out(0).Name = "Plain": out(0).Fill = RGB(255, 255, 255)
    End If
End Sub

'--- Single color: preset value, else shipped value -----------------------------
Private Function ColorSetting(ByVal sec As String, ByVal key As String) As Long
    Dim v As String
    v = IniValue(Ini, sec, key, "")
    If ParseColor(v, False, ColorSetting) Then Exit Function
    If Len(v) > 0 Then AddWarning "[" & sec & "] " & key & "=" & v
    Call ParseColor(IniValue(BaseIni, sec, key, "#000000"), False, ColorSetting)
End Function

'--- Comma list: preset value, else shipped value --------------------------------
Private Function SplitSetting(ByVal sec As String, ByVal key As String) As Variant
    SplitSetting = SplitList(IniValue(Ini, sec, key, ""))
    If UBound(SplitSetting) < 0 Then SplitSetting = SplitList(IniValue(BaseIni, sec, key, ""))
End Function

'--- Border cycle steps -> Excel weights -----------------------------------------
Private Function BorderSteps() As Variant
    Dim raw As Variant, i As Long, out() As Variant, n As Long, w As Long, ok As Boolean
    raw = SplitSetting("Borders", "CycleSteps")
    ReDim out(0 To UBound(raw))
    For i = 0 To UBound(raw)
        ok = True
        Select Case LCase$(raw(i))
            Case "thin":     w = xlThin
            Case "medium":   w = xlMedium
            Case "thick":    w = xlThick
            Case "hairline": w = xlHairline
            Case "none":     w = BDR_NONE
            Case "double":   w = BDR_DOUBLE
            Case Else:       ok = False: AddWarning "[Borders] CycleSteps: " & raw(i)
        End Select
        If ok Then out(n) = w: n = n + 1
    Next i
    If n = 0 Then BorderSteps = Array(xlThin, BDR_NONE, xlMedium, xlHairline): Exit Function
    ReDim Preserve out(0 To n - 1)
    BorderSteps = out
End Function

Public Function IniValue(ByVal src As Object, ByVal sec As String, ByVal key As String, _
                          ByVal fallback As String) As String
    IniValue = fallback
    If src.Exists(sec) Then
        If src(sec).Exists(key) Then IniValue = src(sec)(key)
    End If
End Function

'==============================================================================
' SMALL HELPERS
'==============================================================================

' "#RRGGBB" -> RGB Long. Also "none" / "stripe" when allowed. False if invalid.
Public Function ParseColor(ByVal s As String, ByVal allowNone As Boolean, ByRef clr As Long) As Boolean
    s = Trim$(s)
    Select Case LCase$(s)
        Case "none":   If allowNone Then clr = CLR_NONE: ParseColor = True
        Case "stripe": If allowNone Then clr = CLR_STRIPE: ParseColor = True
        Case Else
            If Len(s) = 7 And s Like "[#][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f]" Then
                clr = RGB(CLng("&H" & Mid$(s, 2, 2)), CLng("&H" & Mid$(s, 4, 2)), CLng("&H" & Mid$(s, 6, 2)))
                ParseColor = True
            End If
    End Select
End Function

Private Function SplitPipe(ByVal s As String) As Variant
    SplitPipe = Split(s, "|")
End Function

' "a, b ,c" -> Array("a","b","c")   ("" -> empty array)
Private Function SplitList(ByVal s As String) As Variant
    Dim parts As Variant, i As Long
    If Len(Trim$(s)) = 0 Then SplitList = Array(): Exit Function
    parts = Split(s, ",")
    For i = 0 To UBound(parts): parts(i) = Trim$(parts(i)): Next i
    SplitList = parts
End Function

Private Sub AddWarning(ByVal msg As String)
    If Len(Warnings) < 1500 Then Warnings = Warnings & "  - " & msg & vbCrLf
End Sub

