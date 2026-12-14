# Dot-sourced by run-tests.ps1 in its own Excel process with temporary settings.
function Invoke-BridgeCase($sheet, $pair, $target) {
    [void]$xl.Run($tag + 'UiTestMode', $true)
    if ($target) { [void]$xl.Run($tag + 'UiAnswer', $target) }
    Sel $sheet $pair
    Cmd 'BuildBridge'
    $issue = RunV 'UiLastError'
    if ($issue) { throw "$pair to $target failed: $issue" }
}
function Check-BridgeNumber($sheet,$address,[double]$expected) {
    $cell=$sheet.Range($address)
    Check "Bridge: $address = $expected" (($null -ne $cell.Value2) -and ([Math]::Abs([double]$cell.Value2-$expected) -lt 0.000001)) "$($cell.Formula) -> $($cell.Text)"
}
[void]$xl.Run($tag + 'ApplyPreset',$Def)
$bridgeBook=$xl.Workbooks.Add()
try {
    $fromSheet=$bridgeBook.Worksheets(1)
    $fromSheet.Name="O'Brien model"
    $toSheet=$bridgeBook.Worksheets.Add()
    $toSheet.Name='Review'
    $fromSheet.Range('A1').Formula='1000'
    $fromSheet.Range('B1').Formula='=A1+120'
    $fromSheet.Range('F3').Formula='=B1'
    $fromSheet.Range('C4').Interior.Color=123456
    $oldWidth=$fromSheet.Range('C4').ColumnWidth
    $oldValueWidth=$fromSheet.Range('D4').ColumnWidth
    $oldColor=$fromSheet.Range('C4').Interior.Color
    "Bridge entry state before fixture setup: events=$($xl.EnableEvents) screen=$($xl.ScreenUpdating)"
    $xl.EnableEvents=$true
    $xl.ScreenUpdating=$true
    Invoke-BridgeCase $fromSheet 'A1:B1' 'C4'
    Check 'Bridge: events after placement' ($xl.EnableEvents) $xl.EnableEvents
    Check 'Bridge: drawing after placement' ($xl.ScreenUpdating) $xl.ScreenUpdating
    $dialogs=RunV 'UiShown'
    Check 'Bridge: adjacent selection placed' ($fromSheet.Range('C4').Value2 -eq 'Variance Bridge') $dialogs
    if ($fromSheet.Range('C4').Value2 -ne 'Variance Bridge') {throw "Bridge placement: $dialogs"}
    Check 'Bridge: mapping is visible in picker' ($dialogs -match 'Forecast A1.*Actual B1') $dialogs
    Check 'Bridge: correct labels' (($fromSheet.Range('C5').Text -eq 'Forecast') -and ($fromSheet.Range('C16').Text -eq 'Other') -and ($fromSheet.Range('C17').Text -eq 'Actual') -and ($fromSheet.Range('C18').Text -eq 'Variance'))
    Check 'Bridge: first driver ready' ($xl.ActiveCell.Address(0,0) -eq 'C6')
    Check 'Bridge: ten empty rows' ($xl.WorksheetFunction.CountA($fromSheet.Range('C6:D15')) -eq 0)
    Check 'Bridge: preset header' ($fromSheet.Range('C4').Interior.Color -eq (Hex $P.Headers.InsertFill))
    Check 'Bridge: input color' ($fromSheet.Range('D6').Font.Color -eq (Hex $P.AutoColor.Hardcode))
    Check 'Bridge: subtotal and variance styles' ($fromSheet.Range('D5').Font.Bold -and $fromSheet.Range('D17').Font.Bold -and $fromSheet.Range('D18').Font.Italic -and $fromSheet.Range('C6').IndentLevel -eq 1)
    Check 'Bridge: sign arrows' ($fromSheet.Range('D18').FormatConditions.Item(1).Type -eq 6)
    Check 'Bridge: new columns widened' ($fromSheet.Range('C4').ColumnWidth -ge 30)
    Check-BridgeNumber $fromSheet D16 120
    Check-BridgeNumber $fromSheet D18 120
    Run 'UndoLastAction'
    Check 'Bridge: events after undo' ($xl.EnableEvents) $xl.EnableEvents
    Check 'Bridge: drawing after undo' ($xl.ScreenUpdating) $xl.ScreenUpdating
    Check 'Bridge: undo contents' ($xl.WorksheetFunction.CountA($fromSheet.Range('C4:D18')) -eq 0)
    Check 'Bridge: undo original fill' ($fromSheet.Range('C4').Interior.Color -eq $oldColor) "expected $oldColor got $($fromSheet.Range('C4').Interior.Color)"
    Check 'Bridge: undo label width' ($fromSheet.Range('C4').ColumnWidth -eq $oldWidth) "expected $oldWidth got $($fromSheet.Range('C4').ColumnWidth)"
    Check 'Bridge: undo number width' ($fromSheet.Range('D4').ColumnWidth -eq $oldValueWidth) "expected $oldValueWidth got $($fromSheet.Range('D4').ColumnWidth)"
    Check 'Bridge: undo arrow rule' ($fromSheet.Range('D18').FormatConditions.Count -eq 0) $fromSheet.Range('D18').FormatConditions.Count
    Check 'Bridge: undo input rule' ($fromSheet.Range('D6').FormatConditions.Count -eq 0) $fromSheet.Range('D6').FormatConditions.Count
    Check 'Bridge: undo leaves source formulas' ($fromSheet.Range('B1').Formula -eq '=A1+120')
    $toSheet.Range('C22').Formula='Keep me'
    $existingWidth=$toSheet.Range('C22').ColumnWidth
    Invoke-BridgeCase $fromSheet 'A1,F3' 'Review!C4'
    Check 'Bridge: alternate output sheet' ($toSheet.Range('C4').Value2 -eq 'Variance Bridge') (RunV 'UiShown')
    Check 'Bridge: escaped source and absolute address' ($toSheet.Range('D5').Formula.Contains("'O''Brien model'!"+'$A$1')) $toSheet.Range('D5').Formula
    Check 'Bridge: occupied column preserved' (($toSheet.Range('C22').Value2 -eq 'Keep me') -and ($toSheet.Range('C22').ColumnWidth -eq $existingWidth))
    Check-BridgeNumber $toSheet D5 1000
    Check-BridgeNumber $toSheet D17 1120
    $toSheet.Range('D6').Formula='-30'
    $toSheet.Range('D15').Formula='=50+10'
    $xl.Calculate()
    Check-BridgeNumber $toSheet D16 90
    Check 'Bridge: formula driver uses formula color' ($toSheet.Range('D15').DisplayFormat.Font.Color -eq (Hex $P.AutoColor.Formula))
    [void]$toSheet.Rows.Item(16).Insert()
    $toSheet.Range('D16').Formula='90'
    $xl.Calculate()
    Check-BridgeNumber $toSheet D17 0
    Check-BridgeNumber $toSheet D19 120
    $fromSheet.Range('F3').Formula='950'
    $xl.Calculate()
    Check-BridgeNumber $toSheet D17 -170
    Check-BridgeNumber $toSheet D19 -50
    $fromSheet.Range('A1').Formula='950'
    $xl.Calculate()
    Check-BridgeNumber $toSheet D19 0
    [void]$fromSheet.Range('A1').ClearContents()
    $xl.Calculate()
    Check 'Bridge: missing input visible' ($toSheet.Range('D19').Text -match '#N/A') $toSheet.Range('D19').Text
    $fromSheet.Range('A1').Formula='0'
    $xl.Calculate()
    Check-BridgeNumber $toSheet D19 950
    $fromSheet.Range('A2').Formula='text'
    $fromSheet.Range('B2').Formula='=1/0'
    $fromSheet.Range('K7').Formula='=""'
    [void]$fromSheet.Range('P5:Q5').Merge()
    foreach($case in @(
        @('A1','C4','two numeric'),@('A1:B2','C4','two numeric'),@('A1:A2','C4','two numeric'),
        @('B1:B2','C4','two numeric'),@('A1,A3','C4','two numeric'),@('A1:B1','A1','blank area'),
        @('A1:B1','K4','blank area'),@('A1:B1','P4','blank area'),@('A1:B1','XFD1','room'),
        @('A1:B1','C1048570','room'),@('A1:B1','C4:D4','one destination')
    )){
        # Invalid pairs stop before the picker. No range answer is consumed.
        $answer = if ($case[2] -ne 'two numeric') { $case[1] }
        Invoke-BridgeCase $fromSheet $case[0] $answer
        $dialogs=RunV 'UiShown'
        Check "Bridge: reject $($case[0]) to $($case[1])" ($dialogs -match $case[2]) $dialogs
    }
    Invoke-BridgeCase $fromSheet 'A1:B1' 'cancel'
    Check 'Bridge: cancel and invalid targets unchanged' (($null -eq $fromSheet.Range('C4').Value2) -and ($fromSheet.Range('K7').Formula -eq '=""') -and ($fromSheet.Range('B1').Formula -eq '=A1+120'))
    $fromSheet.Protect()
    Invoke-BridgeCase $fromSheet 'A1:B1' 'C4'
    Check 'Bridge: refuses protected output' ((RunV 'UiShown') -match 'unprotected')
    $fromSheet.Unprotect()
    Check 'Bridge: events after all cases' ($xl.EnableEvents) $xl.EnableEvents
    Check 'Bridge: drawing after all cases' ($xl.ScreenUpdating) $xl.ScreenUpdating
} finally {
    $bridgeBook.Close($false)
    [void]$xl.Run($tag + 'UiTestMode', $true)
}
