Attribute VB_Name = "modRewrite"
Option Explicit

'==============================================================================
' Module: modRewrite
' Purpose: reading and writing over existing formulas (ref conversion, IFERROR /
'   ROUND wrappers, scaling, undo). A write Excel refuses - part of an array
'   formula, say - is counted, and EndEdit tells the user.
'==============================================================================

Private Refused As Long          ' writes Excel refused since BeginEdit

Public Function FormulaOf(ByVal c As Range) As String
    On Error Resume Next
    FormulaOf = c.Formula2                          ' keeps dynamic arrays intact (365)
    If Err.Number <> 0 Then FormulaOf = c.Formula   ' older Excel
End Function

' False = Excel refused. .Formula is only for Excel without Formula2 (error 438):
' after any other refusal it could change what a dynamic array formula means.
Public Function SetFormula(ByVal c As Range, ByVal f As String) As Boolean
    Dim before As String
    before = FormulaOf(c)
    On Error Resume Next
    c.Formula2 = f
    If Err.Number = 438 Then Err.Clear: c.Formula = f
    ' part of an array formula is ignored without an error: check it took
    SetFormula = (Err.Number = 0) And (FormulaOf(c) <> before Or f = before)
    If Not SetFormula Then Refused = Refused + 1
End Function

Public Sub ResetRefused()
    Refused = 0
End Sub

Public Sub ReportRefused(ByVal what As String)
    If Refused = 0 Then Exit Sub
    UiNote what & ": " & Refused & " formula cell(s) Excel wouldn't change were left as they were", True
    Refused = 0
End Sub
