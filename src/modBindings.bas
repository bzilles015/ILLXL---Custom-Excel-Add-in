Attribute VB_Name = "modBindings"

Option Explicit

'  +=============================================================+
'  |   I  L  L  X  L   --   The Illest Excel Add-In             |
'  |   50+ Shortcuts  .  Zero Cost  .  All ILL                   |
'  |   github.com/bzilles015                                     |
'  +=============================================================+

'==============================================================================
' Module: modBindings
' Purpose:
'   Auto-load and bind all keyboard shortcuts for the add-in.
'   This module holds the command catalog - THE list of commands: every macro
'   a key, button or search can run, its group, label, description and default
'   key. The build generates RunCmd's dispatch list (modDispatch) from it and
'   checks the ribbon against it. A preset's [Keys] only override defaults.
'
'   Every key ILLXL takes is remembered, so it can be handed back to Excel
'   when the preset changes or the add-in unloads.
'
' OnKey codes:  ^ = Ctrl   % = Alt   + = Shift   {KEY} = special key
'==============================================================================

Private BoundKeys As Collection                 ' OnKey codes ILLXL currently owns
Private Catalog     As Object                   ' macro -> "Group|Label|Description"
Private DefaultKeys As Object                   ' macro -> default key (commands that have one)
Private Hidden      As Collection               ' HiddenCmd names: dispatched, never listed

'------------------------------------------------------------------------------
' Auto_Open - Runs when the add-in loads
'------------------------------------------------------------------------------
Sub Auto_Open()
    LoadSettings
    BindAllKeys
    ' quiet once-a-day update check, after Excel has finished starting
    Application.OnTime Now + TimeSerial(0, 0, 15), "'" & ThisWorkbook.Name & "'!StartupUpdateCheck"
End Sub

'------------------------------------------------------------------------------
' BindAllKeys - releases old keys, then binds the active preset's keys
'------------------------------------------------------------------------------
Sub BindAllKeys()
    Dim item As Variant
    UnbindAllKeys
    Set BoundKeys = PresetKeyCodes()
    On Error Resume Next
    For Each item In BoundKeys
        If Len(item(1)) = 0 Then
            Application.OnKey item(0), ""                                   ' nuisance key: off
        Else
            Application.OnKey item(0), KeyProcedure(item(1))
        End If
    Next item
    On Error GoTo 0
End Sub

' Every key runs its command through RunCmd (modUi), so an error shows a
' friendly message instead of the VBA Debug dialog. Format (verified):
'   'ILLXL.xlam'!'RunCmd "CycleFill"'
Public Function KeyProcedure(ByVal macro As String) As String
    KeyProcedure = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!'RunCmd """ & macro & """'"
End Function

'------------------------------------------------------------------------------
' UnbindAllKeys - every key ILLXL took goes back to Excel's default
'     (runs from Auto_Close and before a preset switch). If VBA was reset
'     and the list is gone, the active preset's keys are released instead.
'------------------------------------------------------------------------------
Sub UnbindAllKeys()
    Dim item As Variant
    If BoundKeys Is Nothing Then Set BoundKeys = PresetKeyCodes()
    On Error Resume Next
    For Each item In BoundKeys
        Application.OnKey item(0)
    Next item
    On Error GoTo 0
    Set BoundKeys = Nothing
End Sub

'------------------------------------------------------------------------------
' PresetKeyCodes - the active preset's keys as Array(OnKey code, macro)
'     macro "" = nuisance key to switch off. Unknown macros and keys that
'     can't be read are skipped.
'------------------------------------------------------------------------------
Private Function PresetKeyCodes() As Collection
    Dim out As New Collection, keys As Object, macro As Variant, code As String, k As Variant
    EnsureSettings
    For Each k In DisabledKeyList()
        out.Add Array(k, "")
    Next k
    Set keys = KeyAssignments()
    For Each macro In keys.keys
        code = KeyToOnKey(keys(macro))
        If Len(code) > 0 And IsCommand(macro) Then out.Add Array(code, macro)
    Next macro
    Set PresetKeyCodes = out
End Function

'------------------------------------------------------------------------------
' Command catalog - IsCommand / CommandInfo
'------------------------------------------------------------------------------
Public Function IsCommand(ByVal macro As String) As Boolean
    LoadCatalog
    IsCommand = Catalog.Exists(macro)
End Function

' Returns Array(group, label, description) - for the Settings window,
' ribbon tooltips and the shortcut PDF (tools/make-pdf.py reads this list)
Public Function CommandInfo(ByVal macro As String) As Variant
    LoadCatalog
    If Catalog.Exists(macro) Then CommandInfo = Split(Catalog(macro), "|") Else CommandInfo = Array("", macro, "")
End Function

Public Function CommandNames() As Variant
    LoadCatalog
    CommandNames = Catalog.keys
End Function

' The command's default shortcut ("" = none) - the bottom layer under every preset's [Keys]
Public Function DefaultKey(ByVal macro As String) As String
    LoadCatalog
    If DefaultKeys.Exists(macro) Then DefaultKey = DefaultKeys(macro)
End Function

Public Function DefaultKeyNames() As Variant
    LoadCatalog
    DefaultKeyNames = DefaultKeys.keys
End Function

' Test hook: catalog size including hidden commands (must equal the generated DispatchCount)
Public Function CatalogCount() As Long
    LoadCatalog
    CatalogCount = Catalog.Count + Hidden.Count
End Function

Private Sub LoadCatalog()
    If Not Catalog Is Nothing Then Exit Sub
    Set Catalog = CreateObject("Scripting.Dictionary")
    Catalog.CompareMode = vbTextCompare
    Set DefaultKeys = CreateObject("Scripting.Dictionary")
    DefaultKeys.CompareMode = vbTextCompare
    Set Hidden = New Collection

    '==== modSettings / modCore (Cxx) =========================================
    Cmd "ShowSettings", "Core", "ILLXL Settings / Presets", _
        "Open the Settings window: presets, cycles, colors, fonts, tags and shortcut keys.", "Ctrl+Alt+Shift+S"
    Cmd "ShowCommandPalette", "Core", "Command Search", _
        "Type part of a command's name and press Enter to run it. Every command is listed with its shortcut.", "Ctrl+Alt+Shift+Q"
    Cmd "TogglePerformanceMode", "Core", "Toggle Performance Mode", _
        "Manual calc, events and conditional formatting off for heavy formatting. Press again to switch back. Ctrl+S saves with your normal calc setting; turns itself off if the model is closed.", "Ctrl+Alt+Shift+M"
    Cmd "MakeRefsAbsolute", "Core", "Make References Absolute", _
        "Turn A1 into $A$1 in every formula in the selection.", "Ctrl+Alt+Shift+A"
    Cmd "MakeRefsRelative", "Core", "Make References Relative", _
        "Turn $A$1 into A1 in every formula in the selection.", "Ctrl+Alt+Shift+R"
    Cmd "GoToNextBlank", "Core", "Go To Next Blank Cell", _
        "Jump to the next empty cell in the selection.", "Ctrl+Alt+Shift+N"
    Cmd "GoToNextError", "Core", "Go To Next Error Cell", _
        "Jump to the next #REF!, #N/A, #DIV/0! ... in the selection.", "Ctrl+Alt+Shift+E"
    Cmd "ToggleErrorChecking", "Core", "Toggle Error Checking", _
        "Hide or show Excel's green error triangles - for presentation-ready sheets.", "Ctrl+Alt+Shift+K"
    Cmd "RemoveUnusedStyles", "Core", "Remove Unused Cell Styles", _
        "Delete custom cell styles that no cell uses (asks first)."

    '==== modFormatCycles (Fxx) ===============================================
    Cmd "CycleNumberFormat", "Formats", "Cycle Number Format", _
        "Step through the number formats in your preset (e.g. 1,234 -> 1K -> 1.2M).", "Ctrl+Shift+1"
    Cmd "CycleDateFormat", "Formats", "Cycle Date Format", _
        "Step through the date formats in your preset.", "Ctrl+Shift+3"
    Cmd "CycleCurrencyFormat", "Formats", "Cycle Currency Format", _
        "Step through the currency formats in your preset.", "Ctrl+Shift+4"
    Cmd "CyclePercentFormat", "Formats", "Cycle Percent Format", _
        "Step through the percent formats in your preset.", "Ctrl+Shift+5"
    Cmd "CycleOtherNumbers", "Formats", "Cycle Other Formats (A/B/F/Q/x)", _
        "Year tags (2026A / B / F / E), quarters and multiples (12.5x).", "Ctrl+Shift+8"
    Cmd "IncreaseDecimal", "Formats", "Increase Decimals", _
        "One more decimal place - works on custom formats too.", "Ctrl+Shift+."
    Cmd "DecreaseDecimal", "Formats", "Decrease Decimals", _
        "One less decimal place - works on custom formats too.", "Ctrl+Shift+,"
    Cmd "ScaleUp", "Formats", "Divide by 1,000", _
        "Divide numbers by 1,000; formulas become =(...)/1000.", "Alt+Shift+<"
    Cmd "ScaleDown", "Formats", "Multiply by 1,000", _
        "Multiply numbers by 1,000; formulas become =(...)*1000.", "Alt+Shift+>"
    Cmd "ToggleSign", "Formats", "Toggle Sign", _
        "Flip positive <-> negative; formulas are wrapped as =-(...) and unwrapped again.", "Ctrl+Alt+Shift+\"
    Cmd "DivideByHundred", "Formats", "Divide by 100", _
        "Divide by 100 (5 -> 0.05) for entering percentages.", "Ctrl+Alt+2"
    Cmd "MultiplyByHundred", "Formats", "Multiply by 100", _
        "Multiply by 100 (0.05 -> 5).", "Ctrl+Alt+Shift+2"

    '==== modFormulas (Mxx) ===================================================
    Cmd "BuildBridge", "Formulas", "Build Bridge", _
        "Select Forecast then Actual, then choose a blank top-left cell. Enter signed drivers. Other reconciles the difference."
    Cmd "InsertCAGR", "Formulas", "Insert CAGR", _
        "=(End/Begin)^(1/n)-1. Pick the two cells; n = end year minus start year.", "Ctrl+Alt+Shift+C"
    Cmd "InsertPercentChange", "Formulas", "Insert % Change", _
        "=(Current-Prior)/ABS(Prior). Next to a variance column it compares that column's two cells (Forecast vs Budget, or the earlier year as base); otherwise the two nearest data columns, skipping hidden and empty spacer columns.", "Ctrl+Alt+Shift+V"
    Cmd "EqualsLeft", "Formulas", "Equals Left", _
        "Link each selected cell to the cell on its left.", "Ctrl+Alt+L"
    Cmd "ApplyGrowthRate", "Formulas", "Apply Growth Rate", _
        "=Left*(1+rate) across the selection (skips hidden and empty spacer columns). Type a rate or click the cell that holds it.", "Ctrl+Alt+Shift+G"
    Cmd "InsertQuickSum", "Formulas", "Quick SUM", _
        "Pick a range (any sheet) and SUM it into the selected cell.", "Ctrl+Alt+="
    Cmd "InsertQuickAverage", "Formulas", "Quick AVERAGE", _
        "Pick a range (any sheet) and AVERAGE it into the selected cell.", "Ctrl+Alt+Shift+="

    '==== modStyles (Sxx) =====================================================
    Cmd "AutoColorSelection", "Styles", "Auto-Color (inputs / formulas / links)", _
        "Color cells by what they hold: hardcodes, formulas, same-sheet, other-sheet and other-file links (colors from your preset).", "Ctrl+Alt+A"
    Cmd "CycleFont", "Styles", "Cycle Font", _
        "Step through the fonts in your preset.", "Ctrl+'"
    Cmd "CycleFill", "Styles", "Cycle Fill", _
        "Step through the fill colors in your preset.", "Ctrl+Shift+K"
    Cmd "CycleTextCase", "Styles", "Cycle Text Case", _
        "Title Case -> lower case -> UPPER CASE (typed text only, never formulas).", "Ctrl+Alt+Shift+I"
    Cmd "CycleFontColor", "Styles", "Cycle Font Color", _
        "Step through the font colors in your preset.", "Ctrl+Shift+C"
    Cmd "IncreaseFontSize", "Styles", "Increase Font Size", _
        "Font one point bigger (mixed sizes each step from their own size).", "Ctrl+Shift+F"
    Cmd "DecreaseFontSize", "Styles", "Decrease Font Size", _
        "Font one point smaller.", "Ctrl+Shift+G"
    Cmd "IndentIn", "Styles", "Indent In", _
        "Indent one level (left-aligns so the indent shows).", "Ctrl+Alt+."
    Cmd "IndentOut", "Styles", "Indent Out", _
        "Remove one indent level.", "Ctrl+Alt+,"
    Cmd "CenterAcrossSelection", "Styles", "Center Across Selection", _
        "Center across the selected cells without merging them.", "Ctrl+Alt+E"
    Cmd "InsertStaticNow", "Styles", "Insert Timestamp", _
        "Stamp the current date and time as a value; press again for the next format.", "Ctrl+Shift+N"
    Cmd "CycleInputStyle", "Styles", "Cycle Input Style", _
        "Step through the input styles in your preset (fill, font color, dotted border).", "Ctrl+Alt+Shift+U"
    Cmd "CycleHeaderStyle", "Styles", "Cycle Header Style", _
        "Step through the header styles in your preset (fill, font color, bold).", "Ctrl+Alt+Shift+H"
    Cmd "InsertHeadersFromPrompt", "Styles", "Insert Headers", _
        "Type headers like 2024A,2025B,2026E and they fill across, styled.", "Ctrl+Alt+Shift+Y"
    Cmd "InsertVarianceHeaders", "Styles", "Insert Variance Headers", _
        "Insert the variance header labels from your preset, styled.", "Ctrl+Alt+Shift+D"
    Cmd "ApplyZeroCheckCF", "Styles", "Apply Zero-Check", _
        "Green when the cell is 0, red when it isn't - for balance checks.", "Ctrl+Alt+Shift+Z"
    Cmd "ClearZeroCheckCF", "Styles", "Clear Zero-Check", _
        "Remove ILLXL's zero-check formatting from the selection.", "Ctrl+Alt+Shift+X"
    Cmd "CycleTabColor", "Styles", "Cycle Tab Color", _
        "Step the sheet tab through the tab colors in your preset.", "Ctrl+Alt+Shift+W"

    '==== modBorders (Bxx) ====================================================
    Cmd "BorderTop", "Borders", "Cycle Top Border", _
        "Step the top edge through your border cycle (e.g. thin -> none -> medium -> hairline).", "Ctrl+Alt+Shift+Up"
    Cmd "BorderBottom", "Borders", "Cycle Bottom Border", _
        "Step the bottom edge through your border cycle.", "Ctrl+Alt+Shift+Down"
    Cmd "BorderLeft", "Borders", "Cycle Left Border", _
        "Step the left edge through your border cycle.", "Ctrl+Alt+Shift+Left"
    Cmd "BorderRight", "Borders", "Cycle Right Border", _
        "Step the right edge through your border cycle.", "Ctrl+Alt+Shift+Right"
    Cmd "BordersOutlineInside", "Borders", "Outline + Inside Borders", _
        "Medium outline with thin inside lines.", "Ctrl+Alt+Shift+B"
    Cmd "ApplySumBar", "Borders", "Sum Bar", _
        "Thin line above the totals row.", "Ctrl+Alt+-"
    Cmd "ApplyDoubleSumBar", "Borders", "Double Sum Bar", _
        "Thin line above and double line below - for grand totals.", "Ctrl+Alt+_"

    '==== modUnitTags (Uxx) ===================================================
    Cmd "CycleUnitTag_Value_Uniform", "Unit Tags", "Cycle Value Tag", _
        "Add or cycle a value tag: [#] [%] [$] [mln $] ... (FAST standard).", "Ctrl+Alt+Shift+T"
    Cmd "CycleUnitTag_Duration_Uniform", "Unit Tags", "Cycle Duration Tag", _
        "Add or cycle a duration tag: [d] [m] [q] [y].", "Ctrl+Alt+Shift+O"
    Cmd "CycleUnitTag_Rate_Uniform", "Unit Tags", "Cycle Rate Tag", _
        "Add or cycle a rate tag: [%/y] [$/unit] [$/FTE] [$/yr].", "Ctrl+Alt+Shift+P"
    Cmd "RemoveUnitTag", "Unit Tags", "Remove Unit Tag", _
        "Remove the last [...] tag from each selected cell.", "Ctrl+Alt+Shift+Backspace"

    '==== modTools (Txx) =====================================================
    Cmd "TracePrecedents", "Model Tools", "Trace Precedents", _
        "List every input to the active cell with its value and formula. Up / Down jump the sheet there, Enter stays, Esc goes back, Right traces further back, Tab shows dependents.", "Ctrl+Alt+["
    Cmd "TraceDependents", "Model Tools", "Trace Dependents", _
        "List every cell that uses the active cell, on any sheet, with its value and formula. Same keys as Trace Precedents.", "Ctrl+Alt+]"
    Cmd "AuditHardcodes", "Model Tools", "Find Hardcodes in Formulas", _
        "Select every formula with a typed-in number (=A1*1.05). Works on the selection, or the whole sheet when one cell is selected."
    Cmd "AuditInconsistent", "Model Tools", "Find Inconsistent Formulas", _
        "Select formulas that break the pattern of the formulas beside them in their row."
    Cmd "AuditExternalLinks", "Model Tools", "External Link Report", _
        "List every cell and name that links to another file, each with a link to jump to it."
    Cmd "FindMergedCells", "Model Tools", "Find Merged Cells", _
        "Highlight and select every merged area on the sheet (the status bar also counts the other sheets). Press again to put the fills back.", "Ctrl+Alt+M"
    Cmd "FixMergedCells", "Model Tools", "Fix Merged Cells", _
        "Unmerge the highlighted (or selected) merged cells, keep the value, and use Center Across Selection so one-row headers look the same. Ctrl+Z puts them back.", "Ctrl+Alt+U"
    Cmd "CleanUpNames", "Model Tools", "Clean Up Names", _
        "Check every range name for use (formulas, other names, formats, validation, charts, macros), list them all on a sheet, then delete the unused, broken or external ones. Handles workbooks with tens of thousands of names."
    Cmd "UnhideAll", "Model Tools", "Unhide All", _
        "Show every hidden sheet (very hidden too), row and column in the workbook, and clear filters. Protected sheets are skipped."
    Cmd "ToggleGridlinesAll", "Model Tools", "Gridlines On / Off (All Sheets)", _
        "Turn gridlines off on every sheet - or back on when this sheet's are already off."
    Cmd "CopyCellAddress", "Model Tools", "Copy Cell Address", _
        "Copy the selection's full address ('[Book.xlsx]Sheet'!A1) to the clipboard, for review notes."
    Cmd "DistinctFormulas", "Model Tools", "Distinct Formulas Report", _
        "List each sheet's formulas grouped by pattern (a formula copied across counts once), with how many cells use it and where. Patterns used once and typed-in numbers are flagged."
    Cmd "PrepareToShare", "Model Tools", "Prepare to Share", _
        "Before sending: gridlines off, comments / notes deleted, personal info removed, every sheet to A1 - after listing hidden sheets, links and error cells to check. Optionally saves a values-only copy."
    Cmd "SendReady", "Model Tools", "Ready to Send", _
        "Every sheet back to its first cell below the freeze panes (or A1), first sheet shown - before you send a model.", "Ctrl+Alt+Shift+Home"
    Cmd "ToggleIfError", "Model Tools", "Wrap / Unwrap IFERROR", _
        "Wrap the selected formulas in IFERROR(...,0); press again to take it off. The fallback value is in your preset.", "Ctrl+Alt+Shift+F"
    Cmd "ToggleRound", "Model Tools", "Wrap / Unwrap ROUND", _
        "Wrap the selected formulas in ROUND(...,0); press again to take it off. Digits are in your preset."
    Cmd "BuildSheetIndex", "Model Tools", "Sheet Index", _
        "Add (or refresh) a hyperlinked table of contents at the front of the workbook."
    Cmd "CheckForUpdates", "Core", "Check for Updates", _
        "See whether a newer ILLXL is out on GitHub."

    '==== Hidden: run through RunCmd by ILLXL itself, never listed ============
    HiddenCmd "PerfSave"                 ' Ctrl+S / Shift+F12 while Performance Mode is on
    HiddenCmd "PerfSaveAs"               ' F12 while Performance Mode is on
    HiddenCmd "UndoLastAction"           ' Ctrl+Z after an ILLXL command
End Sub

' One catalog line per command. The build reads these lines (tools/catalog.py)
' to write RunCmd's dispatch list, check the ribbon, and make the README / PDF,
' so keep each one in this shape:  Cmd "Macro", "Group", "Label", "Description"[, "Key"]
Private Sub Cmd(ByVal macro As String, ByVal group As String, ByVal label As String, ByVal desc As String, _
                Optional ByVal key As String = "")
    Catalog(macro) = group & "|" & label & "|" & desc
    If Len(key) > 0 Then DefaultKeys(macro) = key
End Sub

Private Sub HiddenCmd(ByVal macro As String)
    Hidden.Add macro
End Sub

'------------------------------------------------------------------------------
' Performance Mode Quick Reference
'
' Turn ON before heavy actions:
'   - Mass formatting, filling/copying big ranges
'   - Applying/removing lots of CF, duplicating sheets
'
' It sets Manual calc, turns off screen updates & events, skips undo/logging.
'
' Turn OFF for review and normal use:
'   - Automatic calc, Ctrl+Z history, logging
'------------------------------------------------------------------------------

