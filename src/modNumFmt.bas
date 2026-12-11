Attribute VB_Name = "modNumFmt"

Option Explicit

'==============================================================================
' Module: modNumFmt
' Purpose: pure text work on Excel number-format strings (no cells, no Excel state).
' Interface: AdjustFormatDecimals(fmt, delta) -> the format with one more (delta > 0) or one fewer
'            decimal in every numeric section (only the sign of delta matters); literals and @ sections are left alone.
'==============================================================================

'------------------------------------------------------------------------------
' AdjustFormatDecimals - Split multi-section format by ";" and adjust each
' section independently, then rejoin. This correctly handles formats like:
'   #,##0_);(#,##0);""--"";@
'------------------------------------------------------------------------------
Public Function AdjustFormatDecimals(ByVal fmt As String, ByVal delta As Long) As String
    ' Split on ";" but only outside quoted strings
    Dim sections() As String
    sections = SplitFormatSections(fmt)
    
    Dim i As Long
    For i = 0 To UBound(sections)
        ' Don't touch text/placeholder sections like "--", "@", ""--""
        If Not IsPureLiteralSection(sections(i)) Then
            sections(i) = AdjustSectionDecimalsOne(sections(i), delta)
        End If
    Next i
    
    AdjustFormatDecimals = Join(sections, ";")
End Function

'------------------------------------------------------------------------------
' SplitFormatSections - Split format string by ";" while respecting quoted text
'------------------------------------------------------------------------------
Private Function SplitFormatSections(ByVal fmt As String) As String()
    Dim result(0 To 3) As String
    Dim count As Long, i As Long, ch As String
    Dim inQuote As Boolean, buf As String
    
    count = 0
    inQuote = False
    buf = ""
    
    For i = 1 To Len(fmt)
        ch = Mid$(fmt, i, 1)
        If ch = """" Then
            inQuote = Not inQuote
            buf = buf & ch
        ElseIf ch = ";" And Not inQuote Then
            If count <= 3 Then result(count) = buf
            count = count + 1
            buf = ""
        Else
            buf = buf & ch
        End If
    Next i
    
    If count <= 3 Then result(count) = buf
    
    ' Resize to actual count
    Dim final() As String
    ReDim final(0 To count)
    For i = 0 To count
        final(i) = result(i)
    Next i
    
    SplitFormatSections = final
End Function

'------------------------------------------------------------------------------
' IsPureLiteralSection - Returns True if a section is purely a literal/text
' placeholder with no adjustable digit placeholders (e.g. "@", """--""", "")
'------------------------------------------------------------------------------
Private Function IsPureLiteralSection(ByVal sec As String) As Boolean
    If Len(Trim$(sec)) = 0 Then IsPureLiteralSection = True: Exit Function
    If sec = "@" Then IsPureLiteralSection = True: Exit Function
    ' If it has no 0 or # outside of quotes, it's a literal
    Dim inQ As Boolean, i As Long, ch As String
    For i = 1 To Len(sec)
        ch = Mid$(sec, i, 1)
        If ch = """" Then
            inQ = Not inQ
        ElseIf Not inQ Then
            If ch = "0" Or ch = "#" Then
                IsPureLiteralSection = False
                Exit Function
            End If
        End If
    Next i
    IsPureLiteralSection = True
End Function

'------------------------------------------------------------------------------
' AdjustSectionDecimalsOne - Adjust decimals in a SINGLE section only
'------------------------------------------------------------------------------
Private Function AdjustSectionDecimalsOne(ByVal sec As String, ByVal delta As Long) As String
    Dim lastDigit As Long, dotPos As Long, p As Long, lastDec As Long
    lastDigit = LastDigitIndex(sec)
    If lastDigit = 0 Then
        AdjustSectionDecimalsOne = sec
        Exit Function
    End If
    dotPos = InStrRev(sec, ".", lastDigit)
    If delta > 0 Then
        If dotPos > 0 Then
            AdjustSectionDecimalsOne = Left$(sec, lastDigit) & "0" & Mid$(sec, lastDigit + 1)
        Else
            AdjustSectionDecimalsOne = Left$(sec, lastDigit) & ".0" & Mid$(sec, lastDigit + 1)
        End If
    Else
        If dotPos = 0 Then
            AdjustSectionDecimalsOne = sec
        Else
            p = dotPos + 1
            Do While p <= Len(sec) And (Mid$(sec, p, 1) = "0" Or Mid$(sec, p, 1) = "#")
                lastDec = p
                p = p + 1
            Loop
            If lastDec = 0 Then
                AdjustSectionDecimalsOne = sec
            ElseIf lastDec = dotPos + 1 Then
                AdjustSectionDecimalsOne = Left$(sec, dotPos - 1) & Mid$(sec, dotPos + 2)
            Else
                AdjustSectionDecimalsOne = Left$(sec, lastDec - 1) & Mid$(sec, lastDec + 1)
            End If
        End If
    End If
End Function

Private Function LastDigitIndex(ByVal sec As String) As Long
    Dim p0 As Long, pH As Long
    p0 = InStrRev(sec, "0")
    pH = InStrRev(sec, "#")
    If p0 >= pH Then LastDigitIndex = p0 Else LastDigitIndex = pH
End Function
