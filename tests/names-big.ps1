# Clean Up Names on big workbooks, in a fresh hidden Excel (run-tests.ps1 calls this).
#   4,001 names  -> deleted inside Excel
#   30,001 names -> delete list + tools\strip-names.py cleans a copy
param([string]$AddIn = "$PSScriptRoot\..uild\ILLXL - Nexcess.xlam")
$ErrorActionPreference = 'Stop'
$AddIn = (Resolve-Path $AddIn).Path
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 1
$ai = $xl.Workbooks.Open($AddIn); $tag = "'" + $ai.Name + "'!"
$root = Join-Path $env:TEMP ("illxl_test_" + [guid]::NewGuid().ToString('N').Substring(0, 8))
[void]$xl.Run($tag + "SetSettingsRoot", $root, $true)
[void]$xl.Run($tag + "UiTestMode", $true)
function Cmd($c) { [void]$xl.Run($tag + "RunCmd", $c) }
function RunV($m) { $xl.Run($tag + $m) }
function Check($name, $cond, $detail = '') { if ($cond) { "PASS  $name" } else { "FAIL  $name  $detail" } }
try {
    # medium: 4,001 names - deleted inside Excel, quickly
    $big = Join-Path $env:TEMP ("illxl_names_" + [guid]::NewGuid().ToString('N').Substring(0, 6) + ".xlsx")
    & python -I "$PSScriptRoot\make-names-book.py" $big 3000 800 200
    $bw = $xl.Workbooks.Open($big); $bw.Activate()
    [void]$xl.Run($tag + "UiAnswer", 6)
    $sw = [Diagnostics.Stopwatch]::StartNew(); Cmd "CleanUpNames"; $sw.Stop()
    # (no PowerShell loop over Name objects: their late release after the
    #  workbook closes crashes Excel - a test-harness problem, not ILLXL's)
    $left = [string]$xl.Run($tag + "NamesLeftText", $bw)
    Check "Names: 4,001 deleted in Excel, Keep1 kept" ($left -eq "Keep1") ("left: " + $left)
    Check "Names: 4,001 in under 10s"                ($sw.Elapsed.TotalSeconds -lt 10) ("{0:n1}s" -f $sw.Elapsed.TotalSeconds)
    "      (4,001 names: {0:n1}s)" -f $sw.Elapsed.TotalSeconds
    $bw.Close($false); Remove-Item $big -EA SilentlyContinue

    # huge: 30,001 names - too many for Excel, so a delete list + tools\strip-names.py
    $big = Join-Path $env:TEMP ("illxl_names_" + [guid]::NewGuid().ToString('N').Substring(0, 6) + ".xlsx")
    & python -I "$PSScriptRoot\make-names-book.py" $big 20000 8000 2000
    $bw = $xl.Workbooks.Open($big); $bw.Activate()
    [void]$xl.Run($tag + "UiAnswer", 6)
    $sw = [Diagnostics.Stopwatch]::StartNew(); Cmd "CleanUpNames"; $sw.Stop()
    $list = $big -replace '\.xlsx$', ' - names to delete.txt'
    Check "Names: 30,001 - nothing deleted in Excel"  ($bw.Names.Count -ge 30001) $bw.Names.Count
    Check "Names: 30,001 - delete list written"       ((Test-Path $list) -and (@(Get-Content $list -Encoding utf8).Count -eq 30000)) $list
    Check "Names: 30,001 - checked in under 15s"      ($sw.Elapsed.TotalSeconds -lt 15) ("{0:n1}s" -f $sw.Elapsed.TotalSeconds)
    Check "Names: 30,001 - told what to run"          ((RunV "UiShown") -like "*strip-names.py*") 
    "      (30,001 names checked: {0:n1}s)" -f $sw.Elapsed.TotalSeconds
    $bw.Close($false)
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $out = & python -I "$PSScriptRoot\..\tools\strip-names.py" $big 2>&1; $sw.Stop()
    $clean = $big -replace '\.xlsx$', ' - names cleaned.xlsx'
    Check "Names: strip-names removed all 30,000"     ([string]($out -join ' ') -like "*Removed 30,000 of 30,000*") ($out -join ' ')
    $cw = $xl.Workbooks.Open($clean)
    Check "Names: cleaned copy opens, Keep1 only, formula works" (($cw.Names.Count -eq 1) -and ($cw.Worksheets(1).Range("B1").Value2 -eq 10)) "$($cw.Names.Count) names"
    "      (strip-names: {0:n1}s)" -f $sw.Elapsed.TotalSeconds
    $cw.Close($false)
    Remove-Item $big, $list, $clean -EA SilentlyContinue
} catch {
    "ERROR: $($_.Exception.Message)"
} finally {
    try { $xl.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); [GC]::Collect()
    Remove-Item $root -Recurse -Force -EA SilentlyContinue
}
