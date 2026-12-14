# A formula Excel refuses to change is reported, not silently skipped. Runs in its
# own Excel: late in a long session, rounding part of an array formula crashes
# Excel itself (v2.6.0 too). See docs/dev-notes.md, Tests.
param([string]$AddIn)
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
try {
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 1
    $ai = $xl.Workbooks.Open((Resolve-Path $AddIn).Path); $tag = "'" + $ai.Name + "'!"
    $root = Join-Path $env:TEMP ("illxl_arr_" + [guid]::NewGuid().ToString('N').Substring(0, 6))
    [void]$xl.Run($tag + 'SetSettingsRoot', $root, $true)
    [void]$xl.Run($tag + 'UiTestMode', $true)
    $ws = $xl.Workbooks.Add().Worksheets(1)
    $ws.Range("A1:A3").Value2 = 5
    $ws.Range("C1:C3").FormulaArray = '=A1:A3*2'
    [void]$ws.Range("C2").Select()
    [void]$xl.Run($tag + 'RunCmd', 'ToggleRound')
    $status = [string]$xl.StatusBar
    if ($status -match "wouldn't change") { "PASS  Edit: refused formula reported" }
    else { "FAIL  Edit: refused formula reported  $status" }
    if ($ws.Range("C2").HasArray) { "PASS  Edit: array left intact" } else { "FAIL  Edit: array left intact" }
} catch { "FAIL  Edit: array case  $($_.Exception.Message)" }
finally {
    try { $xl.Quit() } catch {}
    if ($root) { Remove-Item $root -Recurse -Force -EA SilentlyContinue }
}
