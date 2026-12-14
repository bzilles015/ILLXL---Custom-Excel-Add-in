Attribute VB_Name = "modBridge"
Option Explicit

Private Const DRIVER_COUNT As Long = 10
Private Const HEIGHT As Long = DRIVER_COUNT + 5

' Ctrl-click order determines Forecast and Actual. For a continuous range,
' Excel enumerates left to right or top to bottom. Always show the mapping.
Public Sub BuildBridge()
    Dim picked As Range, forecast As Range, actual As Range, dest As Range, block As Range
    Dim reason As String, oldEvents As Boolean, oldScreen As Boolean, message As String
    If TypeName(ActiveSheet) <> "Worksheet" Then GoTo BadPair
    If TypeName(Selection) <> "Range" Then GoTo BadPair
    Set picked = Selection
    If picked.CountLarge <> 2 Then GoTo BadPair
    Set forecast = picked.Areas(1).Cells(1)
    If picked.Areas.Count = 2 Then
        Set actual = picked.Areas(2).Cells(1)
    Else
        Set actual = picked.Cells(2)
    End If
    If forecast.Address = actual.Address Then GoTo BadPair
    If VarType(forecast.Value2) <> vbDouble Or VarType(actual.Value2) <> vbDouble Then GoTo BadPair

    Set dest = DestinationCell(UiPick("Forecast " & forecast.Address(False, False) & _
        "    Actual " & actual.Address(False, False) & vbCrLf & _
        "Pick one blank top-left cell for the 15-row, 2-column bridge in this workbook.", "Build Bridge", 8))
    If dest Is Nothing Then Exit Sub
    reason = CheckDestination(dest, forecast, block)
    If Len(reason) > 0 Then
        UiMsg reason, vbExclamation
        Exit Sub
    End If
    Application.Goto dest, False
    If Not BeginBridgeUndo(block) Then
        UiMsg "Excel could not save a complete undo snapshot. Choose an unfiltered blank area.", vbExclamation
        Exit Sub
    End If
    oldEvents = Application.EnableEvents
    oldScreen = Application.ScreenUpdating
    On Error GoTo RollBack
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    WidenBridgeColumn 1, 31
    WidenBridgeColumn 2, 18
    WriteBridge block, forecast, actual
    block.Calculate
    If IsError(block.Cells(HEIGHT, 2).Value2) Or IsError(block.Cells(HEIGHT - 2, 2).Value2) Then
        Err.Raise vbObjectError + 714, , "Check the source values and calculation dependencies."
    End If
    Application.Goto block.Cells(3, 1), False
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    RegisterUndo "Build Bridge"
    Exit Sub
RollBack:
    message = Err.Description
    On Error Resume Next
    UndoLastAction
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    On Error GoTo 0
    UiMsg "Could not build the bridge. " & message, vbExclamation
    Exit Sub
BadPair:
    UiMsg "Select two numeric cells on one sheet, Forecast first and Actual second. Use Ctrl-click for nonadjacent cells.", vbInformation
End Sub

' Preserve the Range object and handle a Boolean Cancel without a type error.
Private Function DestinationCell(ByVal answer As Variant) As Range
    If IsObject(answer) Then Set DestinationCell = answer
End Function

Private Function CheckDestination(ByVal dest As Range, ByVal source As Range, ByRef block As Range) As String
    Dim ws As Worksheet, c As Range, tbl As ListObject, pt As PivotTable, nearby As Range
    Set ws = dest.Worksheet
    CheckDestination = "Pick one destination cell in the same workbook."
    If Not ws.Parent Is source.Worksheet.Parent Then Exit Function
    If dest.CountLarge <> 1 Then Exit Function
    CheckDestination = "Choose an unprotected, unfiltered sheet with only one tab selected."
    If ws.ProtectContents Or ws.FilterMode Then Exit Function
    If ActiveWindow.SelectedSheets.Count <> 1 Then Exit Function
    CheckDestination = "Leave room for 15 rows and two columns."
    If dest.Row > ws.Rows.Count - HEIGHT + 1 Or dest.Column >= ws.Columns.Count Then Exit Function
    Set block = dest.Resize(HEIGHT, 2)
    CheckDestination = "Choose a blank area with no existing values, formulas, merged or hidden cells, or conditional formatting."
    If Application.CountA(block) <> 0 Then Exit Function
    If block.FormatConditions.Count > 0 Then Exit Function
    For Each c In block.Cells
        If c.MergeCells Or c.EntireRow.Hidden Or c.EntireColumn.Hidden Then Exit Function
    Next c
    CheckDestination = "Choose a blank area away from Excel tables and PivotTables."
    Set nearby = ws.Range(ws.Cells(Application.Max(1, dest.Row - 1), Application.Max(1, dest.Column - 1)), _
                          ws.Cells(Application.Min(ws.Rows.Count, dest.Row + HEIGHT), Application.Min(ws.Columns.Count, dest.Column + 2)))
    For Each tbl In ws.ListObjects
        If Not Application.Intersect(nearby, tbl.Range) Is Nothing Then Exit Function
    Next tbl
    For Each pt In ws.PivotTables
        If Not Application.Intersect(block, pt.TableRange2) Is Nothing Then Exit Function
    Next pt
    CheckDestination = ""
End Function

Private Function LinkedAmount(ByVal anchor As Range, ByVal src As Range) As String
    Dim addr As String
    addr = RefFrom(anchor, src, True)
    ' Deleted or cleared inputs must not silently become zero.
    LinkedAmount = "=IF(ISNUMBER(" & addr & ")," & addr & ",NA())"
End Function

Private Sub WriteBridge(ByVal block As Range, ByVal forecast As Range, ByVal actual As Range)
    Dim startValue As Range, endValue As Range, remainder As Range, delta As Range
    Dim drivers As Range, colRef As String, firstRef As String, lastRef As String
    Dim arrows As IconSetCondition, formulaColor As FormatCondition
    Set startValue = block.Cells(2, 2)
    Set endValue = block.Cells(HEIGHT - 1, 2)
    Set remainder = block.Cells(HEIGHT - 2, 2)
    Set delta = block.Cells(HEIGHT, 2)
    Set drivers = block.Cells(3, 2).Resize(DRIVER_COUNT, 1)
    colRef = drivers.EntireColumn.Address(False, False)
    firstRef = startValue.Address(False, False)
    lastRef = endValue.Address(False, False)

    With block
        .NumberFormat = "General"
        .Font.Bold = False
        .Font.Italic = False
        .Font.Color = cfgClrFormula
        .Interior.Pattern = xlNone
        .Borders.LineStyle = xlNone
        .WrapText = False
        .IndentLevel = 0
        .Columns(1).HorizontalAlignment = xlLeft
        .Columns(2).HorizontalAlignment = xlRight
        .Cells(1, 1).Value2 = "Variance Bridge"
        StyleHeaderRow .Rows(1)
        .Cells(2, 1).Value2 = "Forecast"
        .Cells(HEIGHT - 2, 1).Value2 = "Other"
        .Cells(HEIGHT - 1, 1).Value2 = "Actual"
        .Cells(HEIGHT, 1).Value2 = "Variance"
        .Cells(3, 1).Resize(DRIVER_COUNT + 1, 1).IndentLevel = 1
        .Rows(2).Font.Bold = True
        .Rows(2).Borders(xlEdgeBottom).Weight = xlThin
        .Rows(HEIGHT - 1).Font.Bold = True
        .Rows(HEIGHT - 1).Borders(xlEdgeTop).Weight = xlThin
        .Rows(HEIGHT).Font.Italic = True
    End With
    startValue.Formula = LinkedAmount(block, forecast)
    endValue.Formula = LinkedAmount(block, actual)
    delta.Formula = "=" & lastRef & "-" & firstRef
    ' INDEX keeps the sum ending immediately above Other, even when inserting
    ' directly above Other. Start at Forecast so deleting every driver works.
    remainder.Formula = "=" & lastRef & "-SUM(" & firstRef & ":INDEX(" & colRef & ",ROW()-1))"
    startValue.NumberFormat = cfgCurFormats(0)
    endValue.NumberFormat = cfgCurFormats(0)
    drivers.Resize(DRIVER_COUNT + 1, 1).NumberFormat = cfgNumFormats(0)
    delta.NumberFormat = cfgNumFormats(0)
    drivers.Font.Color = cfgClrHardcode
    Set formulaColor = drivers.FormatConditions.Add(Type:=xlExpression, _
        Formula1:="=ISFORMULA(" & drivers.Cells(1).Address(False, False) & ")")
    formulaColor.Font.Color = cfgClrFormula
    Set arrows = delta.FormatConditions.AddIconSetCondition
    With arrows
        .IconSet = block.Worksheet.Parent.IconSets(xl3Arrows)
        .ShowIconOnly = False
        .ReverseOrder = False
        With .IconCriteria(2)
            .Type = xlConditionValueNumber
            .Value = 0
            .Operator = xlGreaterEqual
        End With
        With .IconCriteria(3)
            .Type = xlConditionValueNumber
            .Value = 0
            .Operator = xlGreater
        End With
    End With
End Sub
