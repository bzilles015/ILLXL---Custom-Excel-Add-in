Attribute VB_Name = "modCycle"

Option Explicit

'==============================================================================
' Module: modCycle
' Purpose: the "press again for the next step" engine every Cycle command shares
'          (see GLOSSARY: Cycle). It owns each cycle's step position and the
'          address it is running on, so a command only says which step to apply.
'
' Interface (a Cycle command is: start -> apply the step -> finish):
'     ni = CycleStart("Font", count)           which step to apply now (0-based).
'                                              Restarts at step 0 when the selection
'                                              (or `target`) is not the one the last
'                                              press ran on.
'     ni = CycleStart("Font", count, i)        direct pick (ribbon gallery): step i,
'                                              and the next key press carries on at i+1.
'     CycleFinish "Font", "Font", ni, count, detail, "FontCyc" & (ni + 1), "Font Cycle"
'                                              status bar + usage log + Ctrl+Z, in the
'                                              order every command always used.
'     CycleReset                               forget every position (a preset was loaded).
'
' Rules a caller must keep: take the Undo snapshot (BeginMacroWithUndo) before
' CycleStart; kind is any short unique name, one per cycle.
'==============================================================================

Private NextStep As Object          ' kind -> the step the next press applies (0-based)
Private RanOn As Object             ' kind -> the address / name that cycle last ran on
Private PendStep As Object          ' kind -> the step CycleStart handed out, not yet confirmed
Private PendOn As Object            ' kind -> where it was handed out
' (Pend* survive CycleReset: a preset reload in the middle of a command must not break CycleFinish)

Private Sub EnsureState()
    If NextStep Is Nothing Then
        Set NextStep = CreateObject("Scripting.Dictionary")
        Set RanOn = CreateObject("Scripting.Dictionary")
    End If
    If PendStep Is Nothing Then
        Set PendStep = CreateObject("Scripting.Dictionary")
        Set PendOn = CreateObject("Scripting.Dictionary")
    End If
End Sub

Public Sub CycleReset()
    Set NextStep = Nothing
    Set RanOn = Nothing
End Sub

' target: what "the same place" means; blank = the selection's address.
' A press only counts once CycleFinish runs: if applying the step fails, the next
' press tries the same step again. A direct pick (pick >= 0) counts at once.
Public Function CycleStart(ByVal kind As String, ByVal count As Long, _
                           Optional ByVal pick As Long = -1, Optional ByVal target As String = "") As Long
    EnsureState
    If Len(target) = 0 Then target = Selection.Address(False, False)
    Dim stepNo As Long
    If pick >= 0 Then
        stepNo = pick
    ElseIf NextStep.Exists(kind) And RanOn(kind) = target Then
        stepNo = NextStep(kind)
    Else
        stepNo = 0
    End If
    CycleStart = stepNo Mod count
    PendStep(kind) = CycleStart
    PendOn(kind) = target
    If pick >= 0 Then Commit kind
End Function

Private Sub Commit(ByVal kind As String)
    NextStep(kind) = PendStep(kind) + 1
    RanOn(kind) = PendOn(kind)
End Sub

' logName "" = no usage-log line (the tab color cycle never logged one)
Public Sub CycleFinish(ByVal kind As String, ByVal what As String, ByVal ni As Long, ByVal count As Long, _
                       ByVal detail As String, ByVal logName As String, ByVal undoName As String)
    EnsureState
    Commit kind                                      ' the step was applied: the next press moves on
    CycleStatus what, ni, count, detail
    If Len(logName) > 0 Then LogAction logName, CStr(PendOn(kind))
    RegisterUndo undoName
End Sub
