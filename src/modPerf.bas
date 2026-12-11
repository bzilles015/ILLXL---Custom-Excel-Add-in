Attribute VB_Name = "modPerf"

Option Explicit

'==============================================================================
' Module: modPerf
' Purpose: Performance Mode: manual calc, events off, saves while it is on.
'==============================================================================

'==== Constants ====
Private Const PERF_CAPTION As String = "Excel [PERFORMANCE MODE]"
Private Const PERF_REMIND_MIN As Long = 20             ' after this many minutes the status bar says how long

'==== Performance Mode state ====
Private PerfMode As Boolean
Private PerfSaved As Boolean                  ' True once the "before" settings were captured
Private PrevCalc As XlCalculation
Private PrevEnableEvents As Boolean
Private PrevDisplayPageBreaks As Boolean
Private PerfWorkbook As Workbook              ' the model Performance Mode was turned on in
Private CFCalcStates As Collection            ' Array(sheet, EnableFormatConditionsCalculation)
Private PerfStarted As Date                   ' when it was turned on (for the reminder)
Private PerfTickAt As Date                    ' next once-a-minute check (0 = none)
Private PerfKeysBound As Boolean              ' save keys taken (no-events mode)
Private PerfWasSaved As Boolean               ' model's Saved flag at the last check
Private PerfSavedManual As Boolean            ' a save went out in manual calc (no-events mode)
Private PerfSaving As Boolean                 ' ILLXL is saving right now (no re-entry)
Private PerfSaveError As String               ' why the last ILLXL save failed ("" = it didn't)

'------------------------------------------------------------------------------
' C10 - PerformanceModeOn  (Ctrl+Alt+Shift+M)
'     Acts on the ACTIVE workbook (your model), not on the add-in.
'     Manual calc, workbook events off, CF calc off on every sheet of the model.
'     While it's on:
'       - Ctrl+S / F12 / Shift+F12 save with your normal calc setting (Excel
'         stores the calc mode in the file), then it's manual again. A save
'         made any other way (ribbon / toolbar button, AutoSave) can't be
'         caught - Excel reads the calc mode before its save events and
'         ignores calc changes made inside them (tested) - so the
'         once-a-minute check flags it in the status bar instead.
'       - ILLXL commands can still be undone with Ctrl+Z
'       - the status bar shows it (and comes back after other ILLXL messages)
'       - a once-a-minute check (PerfTick) turns it off if the model is
'         closed, and shows how long it's been on after PERF_REMIND_MIN
'       - the ribbon button stays pressed
'------------------------------------------------------------------------------
Sub PerformanceModeOn()
    If ActiveWorkbook Is Nothing Then Exit Sub
    EnsureSettings
    On Error Resume Next
    PrevCalc = Application.Calculation
    PrevEnableEvents = Application.EnableEvents
    PrevDisplayPageBreaks = ActiveWindow.DisplayPageBreaks
    PerfSaved = True

    Application.Calculation = xlCalculationManual
    ActiveWindow.DisplayPageBreaks = False
    ' (no ScreenUpdating here - Excel turns it back on as soon as a macro ends)

    ' CF calc off on every sheet of the model. Each sheet's own setting is kept
    ' with the sheet itself, so a sheet renamed meanwhile is still restored.
    Dim ws As Worksheet
    Set PerfWorkbook = ActiveWorkbook
    Set CFCalcStates = New Collection
    For Each ws In PerfWorkbook.Worksheets
        CFCalcStates.Add Array(ws, ws.EnableFormatConditionsCalculation)
        ws.EnableFormatConditionsCalculation = False
    Next ws

    Application.EnableEvents = False

    ' save keys: calc back to normal for the save itself
    Application.OnKey "^s", KeyProcedure("PerfSave")
    Application.OnKey "{F12}", KeyProcedure("PerfSaveAs")
    Application.OnKey "+{F12}", KeyProcedure("PerfSave")
    PerfKeysBound = True
    PerfWasSaved = PerfWorkbook.Saved
    On Error GoTo 0

    PerfMode = True
    PerfStarted = Now
    PerfSavedManual = False
    SchedulePerfTick

    ' Visual indicator in the Excel title bar (also how Toggle finds us after a VBA reset)
    Application.Caption = PERF_CAPTION
    Application.StatusBar = PerfStatusText()
    RefreshPerfButton
End Sub

'------------------------------------------------------------------------------
' C11 - PerformanceModeOff  (Ctrl+Alt+Shift+M)
'     Safe even after a VBA reset wiped the saved state: falls back to
'     Automatic calc and events ON.
'------------------------------------------------------------------------------
Sub PerformanceModeOff()
    Dim item As Variant
    On Error Resume Next

    ' Restore CF calc on each sheet it was turned off on (closed / deleted sheets are skipped)
    If Not CFCalcStates Is Nothing Then
        For Each item In CFCalcStates
            item(0).EnableFormatConditionsCalculation = item(1)
        Next item
    End If

    If PerfSaved Then
        Application.Calculation = PrevCalc
        Application.EnableEvents = PrevEnableEvents
        ActiveWindow.DisplayPageBreaks = PrevDisplayPageBreaks
    Else
        Application.Calculation = xlCalculationAutomatic
        Application.EnableEvents = True
    End If
    Application.ScreenUpdating = True
    Application.Caption = Empty                     ' back to Excel's normal title
    Application.StatusBar = False

    ' save keys back to Excel, then re-apply the preset in case it uses one of them
    If PerfKeysBound Then
        Application.OnKey "^s"
        Application.OnKey "{F12}"
        Application.OnKey "+{F12}"
        BindAllKeys
    End If

    If PerfTickAt <> 0 Then
        Application.OnTime PerfTickAt, "'" & ThisWorkbook.Name & "'!PerfTick", , False
    End If
    On Error GoTo 0

    Set PerfWorkbook = Nothing
    Set CFCalcStates = Nothing
    PerfSaved = False
    PerfMode = False
    PerfKeysBound = False
    PerfSavedManual = False
    PerfTickAt = 0
    RefreshPerfButton
End Sub

'------------------------------------------------------------------------------
' TogglePerformanceMode - Helper toggle
'     The title-bar check catches the case where VBA was reset while ON.
'------------------------------------------------------------------------------
Sub TogglePerformanceMode()
    If IsPerfMode() Then
        PerformanceModeOff
    Else
        PerformanceModeOn
    End If
End Sub

Public Function IsPerfMode() As Boolean
    IsPerfMode = PerfMode Or Application.Caption = PERF_CAPTION
End Function

' Status bar line while Performance Mode is on (ClearStatus puts it back after a message)
Public Function PerfStatusText() As String
    Dim mins As Long, key As String
    On Error Resume Next
    key = KeyAssignments()("TogglePerformanceMode")
    On Error GoTo 0
    If Len(key) = 0 Then key = "ILLXL tab > Performance Mode"
    mins = DateDiff("n", PerfStarted, Now)
    If PerfSavedManual Then
        PerfStatusText = "ILLXL: the model was SAVED IN MANUAL CALC - press Ctrl+S to save it again with your normal setting.  "
    End If
    PerfStatusText = PerfStatusText & "Performance Mode ON" & IIf(mins >= PERF_REMIND_MIN, " for " & mins & " min", "") & _
                     "  -  calc MANUAL, CF off.  " & key & " to turn off."
    If Not PerfSavedManual Then PerfStatusText = "ILLXL " & PerfStatusText
End Function

'---- Saves while it's on ------------------------------------------------------
' Ctrl+S / Shift+F12 (PerfSave) and F12 (PerfSaveAs)
Sub PerfSave()
    If Not ActiveWorkbook Is Nothing Then PerfSaveBook ActiveWorkbook, False
End Sub

Sub PerfSaveAs()
    If Not ActiveWorkbook Is Nothing Then PerfSaveBook ActiveWorkbook, True
End Sub

Private Sub PerfSaveBook(ByVal wb As Workbook, ByVal asUI As Boolean)
    Dim evts As Boolean, ok As Boolean
    PerfSaving = True
    evts = Application.EnableEvents
    Application.EnableEvents = False                ' our own save doesn't come back to us
    If PerfSaved Then Application.Calculation = PrevCalc Else Application.Calculation = xlCalculationAutomatic
    On Error GoTo Done                              ' e.g. read-only file
    If asUI Or Len(wb.Path) = 0 Then
        wb.Activate
        ok = Application.Dialogs(xlDialogSaveAs).Show   ' Cancel returns False
    Else
        wb.Save
        ok = True
    End If
Done:
    PerfSaveError = ""
    If Err.Number <> 0 Then PerfSaveError = Err.Number & ": " & Err.Description: ok = False
    On Error Resume Next
    If PerfMode Then Application.Calculation = xlCalculationManual
    If ok Then wb.Saved = True                      ' the calc switch alone isn't an unsaved change
    If wb Is PerfWorkbook Then PerfWasSaved = wb.Saved
    Application.EnableEvents = evts
    PerfSaving = False
    If ok Then
        PerfSavedManual = False
        FlashStatus "ILLXL: saved with your normal calc setting - Performance Mode is still on."
    End If
End Sub

Public Function PerfLastSaveError() As String       ' test hook
    PerfLastSaveError = "" & PerfSaveError
End Function

'---- Once-a-minute check ------------------------------------------------------
Private Sub SchedulePerfTick()
    PerfTickAt = Now + TimeSerial(0, 1, 0)
    On Error Resume Next
    Application.OnTime PerfTickAt, "'" & ThisWorkbook.Name & "'!PerfTick"
End Sub

Sub PerfTick()
    Dim nm As String, nowSaved As Boolean
    PerfTickAt = 0
    If Not PerfMode Then Exit Sub

    ' the model was closed -> nothing left to speed up: back to normal
    On Error Resume Next
    nm = PerfWorkbook.Name
    If Err.Number <> 0 Or PerfWorkbook Is Nothing Then
        On Error GoTo 0
        PerformanceModeOff
        FlashStatus "ILLXL: Performance Mode turned off - the workbook it was on for was closed."
        Exit Sub
    End If

    ' a save ILLXL didn't handle (ribbon / toolbar button, AutoSave) went out in manual calc
    nowSaved = PerfWorkbook.Saved
    If nowSaved And Not PerfWasSaved Then PerfSavedManual = True
    PerfWasSaved = nowSaved
    On Error GoTo 0

    If PerfSavedManual Or DateDiff("n", PerfStarted, Now) >= PERF_REMIND_MIN Then
        Application.StatusBar = PerfStatusText()
    End If
    SchedulePerfTick
End Sub

' Ribbon button pressed state (modRibbon); harmless with no ribbon
Private Sub RefreshPerfButton()
    On Error Resume Next
    RefreshRibbonControl "btnPerf"
End Sub

