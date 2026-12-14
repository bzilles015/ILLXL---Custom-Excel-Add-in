# Edit lifecycle and formula rewriting. Dot-sourced by run-tests.ps1.
$book = $xl.Workbooks.Add()
try {
    $ws = $book.Worksheets(1); $ws.Activate()
    [void]$xl.Run($tag + 'UiTestMode', $true)
    $ws.Range("A1:A10").Value2 = 5000

    # Undo covers the cells written, so a whole column with a little data is undoable
    Sel $ws "A:A"; Run "ScaleUp"
    Check "Edit: scale a whole column" ($ws.Range("A10").Value2 -eq 5) $ws.Range("A10").Value2
    Run "UndoLastAction"
    Check "Edit: whole-column scale undone" ($ws.Range("A10").Value2 -eq 5000) $ws.Range("A10").Value2
    Sel $ws "A:A"; Run "IndentIn"; Run "UndoLastAction"
    Check "Edit: whole-column indent undone" ($ws.Range("A10").IndentLevel -eq 0) $ws.Range("A10").IndentLevel

    # A command that fails partway is rolled back
    Sel $ws "A1:A3"; [void]$xl.Run($tag + 'TestFailNextEdit'); Cmd "ScaleUp"
    Check "Edit: failed command rolled back" ($ws.Range("A1").Value2 -eq 5000) $ws.Range("A1").Value2
    Check "Edit: rollback is reported" ((RunV 'UiShown') -match 'put back') (RunV 'UiShown')
    Check "Edit: drawing on after failure" ($xl.ScreenUpdating) ''
    Sel $ws "A1:A3"; Cmd "ScaleUp"
    Check "Edit: next command runs normally" ($ws.Range("A1").Value2 -eq 5) (RunV 'UiLastError')

    # A formula Excel refuses to change is reported, not silently skipped
    $ws.Range("C1:C3").FormulaArray = '=A1:A3*2'
    Sel $ws "C2"; Cmd "ToggleRound"
    Check "Edit: refused formula reported" ([string]$xl.StatusBar -match "wouldn't change") ([string]$xl.StatusBar)
    Check "Edit: array left intact" ($ws.Range("C2").HasArray) $ws.Range("C2").Formula

    # Ref conversion around a spill and a merged cell
    $ws.Range("E1").Formula2 = '=SEQUENCE(3)'; $ws.Range("F1").Formula = '=A1+1'
    $ws.Range("F2:F3").Merge(); $ws.Range("F2").Formula = '=A2+1'
    Sel $ws "E1:F3"; Cmd "MakeRefsAbsolute"
    Check "Edit: refs absolute, merged cell" ($ws.Range("F2").Formula -eq '=$A$2+1') $ws.Range("F2").Formula
    Check "Edit: spill still spills" ($ws.Range("E3").Value2 -eq 3) $ws.Range("E3").Text

    # Zero-check: undo removes the rules it added
    Sel $ws "H1:H3"; Run "ApplyZeroCheckCF"; Run "UndoLastAction"
    Check "Edit: undo removes zero-check rules" ($ws.Range("H1").FormatConditions.Count -eq 0) $ws.Range("H1").FormatConditions.Count
} finally {
    $book.Close($false)
    [void]$xl.Run($tag + 'UiTestMode', $true)
}
