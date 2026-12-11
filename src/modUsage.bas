Attribute VB_Name = "modUsage"

Option Explicit

'==============================================================================
' Module: modUsage
' Purpose: the usage log, one CSV row per command. RunCmd brackets every command
'          with UsageStart / UsageWrite; commands add to the row through
'          UsageNote (via LogAction), UsageStep (CycleStatus) and UsagePopup (UiMsg).
'==============================================================================

'==== State ====
Private Const USAGE_MAX_BYTES As Long = 1000000  ' ~10,000 rows, then usage.csv -> usage.old.csv
Private UsageFor  As String                      ' log path the on/off flag was read for
Private UsageOn   As Boolean
Private UseStep   As String                      ' cycle step the command landed on ("3/6")
Private UseDetail As String                      ' what the command noted (LogAction)
Private UsePopups As Long                        ' dialogs shown while it ran
Private UsePopup1 As String                      ' the first one's text

'------------------------------------------------------------------------------
' Q07 - Usage log  (%APPDATA%\ILLXL\usage.csv)
'     One row per command: when, which, the cycle step it landed on, how many
'     cells were selected, how long it took, how many dialogs it showed (and
'     the first one's text), the command it ran inside (Command Search) and
'     the address it noted. No cell values, no file or sheet names.
'     Stays on this PC. Off:  [General] UsageLog=0  in settings.ini.
'     tools/usage-report.py turns it into a summary.
'------------------------------------------------------------------------------
Public Sub UsageStart(ByRef t0 As Double, ByRef cells As Double)
    t0 = Timer
    UseStep = "": UseDetail = "": UsePopups = 0: UsePopup1 = ""
    On Error Resume Next
    If TypeName(Selection) = "Range" Then cells = Selection.CountLarge
End Sub

' Commands call this through LogAction to say what they touched
Public Sub UsageNote(ByVal detail As String)
    UseDetail = Left$(detail, 60)
End Sub

Public Sub UsagePopup(ByVal text As String)
    UsePopups = UsePopups + 1
    If UsePopups = 1 Then UsePopup1 = Left$(Replace(Replace(text, vbCr, " "), vbLf, " "), 80)
End Sub

Public Sub UsageWrite(ByVal cmd As String, ByVal cells As Double, ByVal t0 As Double, _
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

' The cycle step the running command landed on, e.g. "3/6"
Public Sub UsageStep(ByVal stepText As String)
    UseStep = stepText
End Sub
