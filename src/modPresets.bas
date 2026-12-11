Attribute VB_Name = "modPresets"

Option Explicit

'==============================================================================
' Module: modPresets
' Preset store: preset files on disk, the INI text format, import/export, app settings.
' modSettings is the loaded view of one preset (the cfg* values the macros read);
' this module is where presets live and how they are read and written.
'==============================================================================

Public Const PRESET_SHEET As String = "_Presets"      ' shipped presets, on the add-in's hidden sheet
Public SettingsRoot As String          ' override for tests (blank = %APPDATA%\ILLXL)


'------------------------------------------------------------------------------
' P03 - PresetNames - preset files on disk (0-based array, may be empty)
'------------------------------------------------------------------------------
Public Function PresetNames() As Variant
    Dim f As String, names As String
    EnsurePresetFiles
    f = Dir$(PresetDir() & "\*.ini")
    Do While Len(f) > 0
        names = names & "|" & Left$(f, Len(f) - 4)
        f = Dir$
    Loop
    If Len(names) = 0 Then PresetNames = Array() Else PresetNames = Split(Mid$(names, 2), "|")
End Function

'------------------------------------------------------------------------------
' P05 - ImportPreset - copy a shared .ini into the presets folder
'     Uses the [Info] Name inside the file. At MAX_PRESETS (10), asks which to replace.
'     Returns the imported preset's name ("" if canceled).
'------------------------------------------------------------------------------
Public Function ImportPreset() As String
    Dim src As Variant, txt As String, nm As String, names As Variant, ans As String, i As Long
    ImportPreset = ""
    src = UiOpenFile("ILLXL preset (*.ini),*.ini", "Import ILLXL preset")
    If VarType(src) = vbBoolean Then Exit Function   ' canceled

    txt = ReadUtf8(CStr(src))
    nm = IniValue(ParseIni(txt), "Info", "Name", "")
    If Len(nm) = 0 Then nm = Mid$(src, InStrRev(src, "\") + 1): nm = Left$(nm, Len(nm) - 4)
    nm = SafeName(nm)

    names = PresetNames()
    If Len(Dir$(PresetPath(nm))) > 0 Then
        If UiMsg("Replace your existing preset '" & nm & "'?", vbOKCancel + vbQuestion) <> vbOK Then Exit Function
    ElseIf UBound(names) + 1 >= MAX_PRESETS Then
        Dim msg As String
        msg = "ILLXL keeps up to " & MAX_PRESETS & " presets. Which one should '" & nm & "' replace?" & vbCrLf & vbCrLf
        For i = 0 To UBound(names): msg = msg & "   " & (i + 1) & "   " & names(i) & vbCrLf: Next i
        ans = Trim$(UiInput(msg, "Presets"))
        If Not IsNumeric(ans) Then Exit Function
        i = CLng(ans) - 1
        If i < 0 Or i > UBound(names) Then Exit Function
        DeletePreset names(i)
    End If

    WriteUtf8 PresetPath(nm), txt
    ImportPreset = nm
End Function

'------------------------------------------------------------------------------
' P05b - ImportPresetsFromFolder - add every .ini in a folder (e.g. a client's
'     style pack, or the library\ folder from GitHub). Skips files that are not
'     ILLXL presets and stops at MAX_PRESETS. A preset with the same name is
'     replaced only when replaceSame is True. Returns how many were imported;
'     'report' lists anything skipped and why.
'------------------------------------------------------------------------------
Public Function ImportPresetsFromFolder(ByVal folder As String, ByVal replaceSame As Boolean, _
                                        ByRef report As String) As Long
    Dim files() As String, nFiles As Long, f As String, i As Long
    Dim txt As String, nm As String, n As Long
    EnsurePresetFiles
    If Right$(folder, 1) = "\" Then folder = Left$(folder, Len(folder) - 1)

    ' Collect the file names first: the checks below call Dir$ themselves
    f = Dir$(folder & "\*.ini")
    Do While Len(f) > 0
        ReDim Preserve files(nFiles): files(nFiles) = f: nFiles = nFiles + 1
        f = Dir$
    Loop

    For i = 0 To nFiles - 1
        txt = ReadUtf8(folder & "\" & files(i))
        If InStr(1, txt, "[Info]", vbTextCompare) = 0 Then
            report = report & "  " & files(i) & " - not an ILLXL preset" & vbLf
        Else
            nm = SafeName(IniValue(ParseIni(txt), "Info", "Name", Left$(files(i), Len(files(i)) - 4)))
            If PresetExists(nm) Then
                If replaceSame Then
                    WriteUtf8 PresetPath(nm), txt: n = n + 1
                Else
                    report = report & "  " & nm & " - you already have it" & vbLf
                End If
            ElseIf PresetCount() >= MAX_PRESETS Then
                report = report & "  " & nm & " - limit of " & MAX_PRESETS & " presets reached" & vbLf
            Else
                WriteUtf8 PresetPath(nm), txt: n = n + 1
            End If
        End If
    Next i
    ImportPresetsFromFolder = n
End Function

' Same, with a folder picker and a summary message (the Import Folder button)
Public Function ImportPresetFolder() As Long
    Dim folder As Variant, rep As String, n As Long
    folder = UiPickFolder("Pick the folder that holds the .ini presets")
    If VarType(folder) = vbBoolean Then Exit Function
    n = ImportPresetsFromFolder(CStr(folder), False, rep)
    UiMsg "Imported " & n & " preset" & IIf(n = 1, "", "s") & "." & IIf(Len(rep) > 0, vbLf & vbLf & "Skipped:" & vbLf & rep, ""), vbInformation
    ImportPresetFolder = n
End Function

'------------------------------------------------------------------------------
' P06 - OpenPresetFolder
'------------------------------------------------------------------------------
Public Sub OpenPresetFolder()
    EnsurePresetFiles
    Shell "explorer.exe """ & PresetDir() & """", vbNormalFocus
End Sub

'==============================================================================
' PRESET EDITING  (used by the Settings window - frmSettings)
'==============================================================================
' The window edits a complete in-memory copy of one preset (EditLoad),
' then writes it back as a tidy, commented .ini (EditSave). Saving the
' active preset reloads it and rebinds the keys straight away.
'==============================================================================

' P09 - EditLoad - the preset as a full settings tree (missing parts filled
'       from the default preset), detached from the live settings.
Public Function EditLoad(ByVal presetName As String) As Object
    Dim data As Object
    Set data = BaseData()
    If Len(Dir$(PresetPath(presetName))) > 0 Then OverlayIni data, ParseIni(ReadUtf8(PresetPath(presetName)))
    IniSet data, "Info", "Name", presetName
    Set EditLoad = data
End Function

' P10 - EditSave - write the tree as presets\<name>.ini; reload if it is live
Public Sub EditSave(ByVal presetName As String, ByVal data As Object)
    IniSet data, "Info", "Name", presetName
    WriteUtf8 PresetPath(presetName), PresetToText(data)
    If StrComp(presetName, ActivePreset, vbTextCompare) = 0 Then ApplyPreset presetName
End Sub

' P11 - Preset file management -------------------------------------------------
Public Function PresetExists(ByVal presetName As String) As Boolean
    PresetExists = Len(Dir$(PresetPath(presetName))) > 0
End Function

Public Function IsShippedPreset(ByVal presetName As String) As Boolean
    IsShippedPreset = Len(BuiltInText(presetName)) > 0
End Function

Public Function PresetCount() As Long
    PresetCount = UBound(PresetNames()) + 1
End Function

' Copy a preset under a new name. False if the name is taken or the limit is hit.
Public Function DuplicatePreset(ByVal srcName As String, ByVal newName As String) As Boolean
    Dim data As Object
    newName = SafeName(newName)
    If PresetExists(newName) Or PresetCount() >= MAX_PRESETS Then Exit Function
    Set data = EditLoad(srcName)
    IniSet data, "Info", "Name", newName
    WriteUtf8 PresetPath(newName), PresetToText(data)
    DuplicatePreset = True
End Function

Public Function RenamePreset(ByVal oldName As String, ByVal newName As String) As Boolean
    Dim data As Object, wasActive As Boolean
    newName = SafeName(newName)
    If PresetExists(newName) Or Not PresetExists(oldName) Then Exit Function
    wasActive = (StrComp(oldName, ActivePreset, vbTextCompare) = 0)
    Set data = EditLoad(oldName)
    IniSet data, "Info", "Name", newName
    WriteUtf8 PresetPath(newName), PresetToText(data)
    Kill PresetPath(oldName)
    If wasActive Then ApplyPreset newName
    RenamePreset = True
End Function

' Deleting the active preset switches to the default (or the first one left).
Public Sub DeletePreset(ByVal presetName As String)
    Dim wasActive As Boolean, names As Variant
    If Not PresetExists(presetName) Then Exit Sub
    wasActive = (StrComp(presetName, ActivePreset, vbTextCompare) = 0)
    Kill PresetPath(presetName)
    If wasActive Then
        names = PresetNames()
        If PresetExists(BasePreset()) Then
            ApplyPreset BasePreset()
        ElseIf UBound(names) >= 0 Then
            ApplyPreset names(0)
        Else
            EnsurePresetFiles: ApplyPreset BasePreset()   ' never leave zero presets
        End If
    End If
End Sub

' Put a shipped preset back to how it came with ILLXL
Public Sub ResetPresetToShipped(ByVal presetName As String)
    If Not IsShippedPreset(presetName) Then Exit Sub
    WriteUtf8 PresetPath(presetName), BuiltInText(presetName)
    If StrComp(presetName, ActivePreset, vbTextCompare) = 0 Then ApplyPreset presetName
End Sub

Public Function ExportPreset(ByVal presetName As String) As Boolean
    Dim dest As Variant
    dest = UiSaveFile(presetName & ".ini", "ILLXL preset (*.ini),*.ini", "Export ILLXL preset")
    If VarType(dest) = vbBoolean Then Exit Function
    WriteUtf8 CStr(dest), PresetToText(EditLoad(presetName))
    ExportPreset = True
End Function

' P12 - Small accessors for the window ------------------------------------------
Public Function IniGet(ByVal data As Object, ByVal sec As String, ByVal key As String, _
                       Optional ByVal fallback As String = "") As String
    IniGet = IniValue(data, sec, key, fallback)
End Function

Public Sub IniSet(ByVal data As Object, ByVal sec As String, ByVal key As String, ByVal value As String)
    If Not data.Exists(sec) Then Set data(sec) = NewDict()
    data(sec)(key) = value
End Sub

Public Function SectionList(ByVal data As Object, ByVal sec As String) As Variant
    SectionList = ListValues(data, sec)
End Function

' Replace a numbered list section with items (renumbered 1, 2, 3 ...)
Public Sub SetSectionList(ByVal data As Object, ByVal sec As String, ByVal items As Variant)
    Dim d As Object, i As Long
    Set d = NewDict()
    If IsArray(items) Then
        For i = LBound(items) To UBound(items): d(CStr(i - LBound(items) + 1)) = items(i): Next i
    End If
    Set data(sec) = d
End Sub

Public Function ShippedKey(ByVal macro As String) As String
    ShippedKey = DefaultKey(macro)               ' the catalog's default (modBindings)
End Function

Public Function IsValidFormat(ByVal fmt As String) As Boolean
    Dim probe As Range
    If Len(Trim$(fmt)) = 0 Then Exit Function
    Set probe = ThisWorkbook.Worksheets(PRESET_SHEET).Range("Z1")
    On Error Resume Next
    probe.NumberFormat = fmt
    IsValidFormat = (Err.Number = 0)
    On Error GoTo 0
    probe.NumberFormat = "General"
End Function

Public Function HexToColor(ByVal s As String, ByRef clr As Long, Optional ByVal allowNone As Boolean) As Boolean
    HexToColor = ParseColor(s, allowNone, clr)
End Function

Public Function ColorToHex(ByVal clr As Long) As String
    ColorToHex = "#" & Right$("0" & Hex$(clr And &HFF&), 2) & _
                       Right$("0" & Hex$((clr \ &H100&) And &HFF&), 2) & _
                       Right$("0" & Hex$((clr \ &H10000) And &HFF&), 2)
End Function

' P13 - PresetToText - a settings tree as a tidy, commented .ini -----------------
Public Function PresetToText(ByVal data As Object) As String
    Dim specs As Variant, s As Variant, parts As Variant, out As String, done As Object, sec As Variant
    Set done = NewDict()
    out = "; =============================================================" & vbLf & _
          ";  ILLXL preset  -  edit with Ctrl+Alt+Shift+S (Settings window)" & vbLf & _
          ";  or in Notepad.  Colors are hex #RRGGBB.  Lists run 1, 2, 3" & vbLf & _
          ";  in cycle order.  Anything left out uses the ILLXL defaults." & vbLf & _
          "; =============================================================" & vbLf

    ' Section | note shown above it (canonical order)
    specs = Array("Info|", "General|keys ILLXL switches off because they are hit by accident", _
        "NumberFormats|Ctrl+Shift+1", "CurrencyFormats|Ctrl+Shift+4", "PercentFormats|Ctrl+Shift+5", _
        "DateFormats|Ctrl+Shift+3", "OtherFormats|Ctrl+Shift+8", "TimestampFormats|Ctrl+Shift+N", _
        "Fonts|Ctrl+'", "Fills|Name | #color, none or stripe", "FontColors|Name | #color", _
        "AutoColor|Ctrl+Alt+A", "ZeroCheck|Ctrl+Alt+Shift+Z", "MergedCells|Ctrl+Alt+M highlights them, Ctrl+Alt+U fixes them", _
        "InputStyles|Name | fill | font | dotted border", "HeaderStyles|Name | fill | font  (always bold)", _
        "Headers|Insert Headers / Variance Headers", "TabColors|Name | #color or none", _
        "Borders|thin, none, medium, hairline, thick, double", "Formulas|Wrap IFERROR / ROUND", "UnitTags|comma-separated, in cycle order", _
        "Keys|Ctrl / Alt / Shift + key.  Blank = no shortcut.")
    For Each s In specs
        parts = Split(s, "|", 2)
        If data.Exists(parts(0)) Then
            out = out & SectionText(parts(0), parts(1), data(parts(0)))
            done(parts(0)) = True
        End If
    Next s
    For Each sec In data.Keys                       ' anything unrecognized is kept, not lost
        If Not done.Exists(sec) Then out = out & SectionText(sec, "", data(sec))
    Next sec
    PresetToText = out
End Function

' Plain sections, no preset header (settings.ini)
Private Function PresetBody(ByVal data As Object) As String
    Dim sec As Variant
    For Each sec In data.Keys: PresetBody = PresetBody & SectionText(sec, "", data(sec)): Next sec
End Function

Private Function SectionText(ByVal sec As String, ByVal note As String, ByVal d As Object) As String
    Dim k As Variant, out As String
    out = vbLf
    If Len(note) > 0 Then out = out & "; " & note & vbLf
    out = out & "[" & sec & "]" & vbLf
    For Each k In d.Keys
        out = out & k & "=" & d(k) & vbLf
    Next k
    SectionText = out
End Function

'==============================================================================
' INI PARSING
'==============================================================================

' Text -> Dictionary(section -> Dictionary(key -> value)), case-insensitive.
' Lines starting with ; are notes. Values are everything after the first "=",
' so number formats full of ; and = are safe.
Public Function ParseIni(ByVal text As String) As Object
    Dim result As Object, sec As Object, ln As Variant, s As String, p As Long
    Set result = NewDict()
    text = Replace(Replace(text, ChrW(&HFEFF), ""), vbCrLf, vbLf)
    For Each ln In Split(text, vbLf)
        s = Trim$(ln)
        If Len(s) = 0 Or Left$(s, 1) = ";" Then
            ' blank or note
        ElseIf Left$(s, 1) = "[" And InStr(s, "]") > 2 Then
            Set sec = NewDict()
            Set result(Trim$(Mid$(s, 2, InStr(s, "]") - 2))) = sec
        ElseIf Not sec Is Nothing Then
            p = InStr(s, "=")
            If p > 1 Then sec(Trim$(Left$(s, p - 1))) = Trim$(Mid$(s, p + 1))
        End If
    Next ln
    Set ParseIni = result
End Function

' Lays a preset over the base. Numbered list sections replace the whole list.
Public Sub OverlayIni(ByVal base As Object, ByVal over As Object)
    Dim sec As Variant, k As Variant
    For Each sec In over.Keys
        If Not base.Exists(sec) Or IsListSection(over(sec)) Then
            Set base(sec) = over(sec)
        Else
            For Each k In over(sec).Keys
                base(sec)(k) = over(sec)(k)
            Next k
        End If
    Next sec
End Sub

Private Function IsListSection(ByVal sec As Object) As Boolean
    If sec.Count > 0 Then IsListSection = IsNumeric(sec.Keys()(0))
End Function

' Values of a numbered section in order 1, 2, 3 ... (gaps allowed). 0-based.
Public Function ListValues(ByVal src As Object, ByVal sec As String) As Variant
    Dim d As Object, i As Long, out As String, found As Boolean
    ListValues = Array()
    If Not src.Exists(sec) Then Exit Function
    Set d = src(sec)
    For i = 1 To 99
        If d.Exists(CStr(i)) Then
            If Len(d(CStr(i))) > 0 Then out = out & vbLf & d(CStr(i)): found = True
        End If
    Next i
    If found Then ListValues = Split(Mid$(out, 2), vbLf)
End Function

Public Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
    NewDict.CompareMode = vbTextCompare
End Function

Private Function SafeName(ByVal s As String) As String
    Dim ch As Variant
    For Each ch In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        s = Replace(s, ch, "")
    Next ch
    SafeName = Trim$(s)
    If Len(SafeName) = 0 Then SafeName = "Imported"
End Function

'==============================================================================
' FILES
'==============================================================================
Private Function RootDir() As String
    If Len(SettingsRoot) > 0 Then RootDir = SettingsRoot Else RootDir = Environ$("APPDATA") & "\ILLXL"
End Function

Private Function PresetDir() As String
    PresetDir = RootDir() & "\presets"
End Function

Public Function PresetPath(ByVal presetName As String) As String
    PresetPath = PresetDir() & "\" & presetName & ".ini"
End Function

' First run: create the folders and write the shipped presets.
' (Only when the folder has no presets - a preset you deleted stays deleted.)
Public Sub EnsurePresetFiles()
    Dim ws As Worksheet, c As Long
    On Error Resume Next
    MkDir RootDir()
    MkDir PresetDir()
    On Error GoTo 0
    If Len(Dir$(PresetDir() & "\*.ini")) > 0 Then Exit Sub
    Set ws = ThisWorkbook.Worksheets(PRESET_SHEET)
    For c = 1 To ShippedCount()
        If Len(ws.Cells(1, c).Value) > 0 Then WriteUtf8 PresetPath(ws.Cells(1, c).Value), ws.Cells(2, c).Value
    Next c
End Sub

' How many presets the add-in carries inside itself (filled columns on _Presets)
Private Function ShippedCount() As Long
    ShippedCount = ThisWorkbook.Worksheets(PRESET_SHEET).Cells(1, 256).End(xlToLeft).Column
    If Len(ThisWorkbook.Worksheets(PRESET_SHEET).Cells(1, ShippedCount).Value) = 0 Then ShippedCount = 0
End Function

' Older versions called the default preset "Bruce Home" (and its input style
' "Bruce Input"). Rename the file once so nothing is lost and Reset still works.
Public Sub MigrateOldPresetNames()
    Dim oldP As String, newP As String, txt As String
    oldP = PresetPath("Bruce Home"): newP = PresetPath("Classic")
    If Len(Dir$(oldP)) = 0 Then Exit Sub
    If Len(Dir$(newP)) = 0 Then
        txt = Replace(Replace(ReadUtf8(oldP), "Name=Bruce Home", "Name=Classic"), "Bruce Input", "Warm Input")
        WriteUtf8 newP, txt
    End If
    Kill oldP
    If AppSetting("General", "ActivePreset", "") = "Bruce Home" Then SetAppSetting "General", "ActivePreset", "Classic"
End Sub

' The edition's default preset = first column of the _Presets sheet
' (Company in the Company build, Classic in the public build)
Public Function BasePreset() As String
    BasePreset = ThisWorkbook.Worksheets(PRESET_SHEET).Cells(1, 1).Value
End Function

' Shipped preset text from the _Presets sheet (row 1 = name, row 2 = file text)
' The base every preset is laid over: the first shipped preset, plus the
' catalog's default key (modBindings) for every command the preset leaves out.
' Shipped presets carry no [Keys] - a preset's [Keys] only override defaults.
Public Function BaseData() As Object
    Dim data As Object, m As Variant
    Set data = ParseIni(BuiltInText(BasePreset()))
    If Not data.Exists("Keys") Then Set data("Keys") = NewDict()
    For Each m In DefaultKeyNames()
        If Not data("Keys").Exists(m) Then data("Keys")(m) = DefaultKey(m)
    Next m
    Set BaseData = data
End Function

Private Function BuiltInText(ByVal presetName As String) As String
    Dim ws As Worksheet, c As Long
    Set ws = ThisWorkbook.Worksheets(PRESET_SHEET)
    For c = 1 To ShippedCount()
        If StrComp(ws.Cells(1, c).Value, presetName, vbTextCompare) = 0 Then
            BuiltInText = ws.Cells(2, c).Value
            Exit Function
        End If
    Next c
End Function

Public Function ReadActivePreset() As String
    ReadActivePreset = AppSetting("General", "ActivePreset", BasePreset())
End Function

' settings.ini - ILLXL's own settings (not part of any preset):
'   [General] ActivePreset, CheckForUpdates, UsageLog      [Update] Checked, Latest
Public Function AppSetting(ByVal sec As String, ByVal key As String, ByVal fallback As String) As String
    Dim path As String
    path = RootDir() & "\settings.ini"
    AppSetting = fallback
    If Len(Dir$(path)) > 0 Then AppSetting = IniValue(ParseIni(ReadUtf8(path)), sec, key, fallback)
End Function

Public Sub SetAppSetting(ByVal sec As String, ByVal key As String, ByVal value As String)
    Dim path As String, data As Object
    path = RootDir() & "\settings.ini"
    EnsurePresetFiles                               ' makes sure the folder exists
    If Len(Dir$(path)) > 0 Then Set data = ParseIni(ReadUtf8(path)) Else Set data = NewDict()
    IniSet data, sec, key, value
    WriteUtf8 path, "; ILLXL's own settings - presets live in the presets folder" & vbLf & PresetBody(data)
    UsageLogReset                                   ' UsageLog may have changed
End Sub

' usage.csv - one row per command (modUi Q07)
Public Function UsageLogPath() As String
    UsageLogPath = RootDir() & "\usage.csv"
End Function

Public Function ReadUtf8(ByVal path As String) As String
    With CreateObject("ADODB.Stream")
        .Type = 2: .Charset = "utf-8": .Open
        .LoadFromFile path
        ReadUtf8 = .ReadText
        .Close
    End With
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    With CreateObject("ADODB.Stream")
        .Type = 2: .Charset = "utf-8": .Open
        .WriteText Replace(Replace(text, vbCrLf, vbLf), vbLf, vbCrLf)
        .SaveToFile path, 2                         ' 2 = overwrite
        .Close
    End With
End Sub
