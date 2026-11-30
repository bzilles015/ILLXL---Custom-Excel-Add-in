# Cross-build check: two builds, same preset -> identical cells.
#   pwsh -File tests\cross-build.ps1 [-A nexcess.xlam] [-B public.xlam]
#
# Each build runs every catalog command (twice, so cycles reach step 2) on its
# own copy of the same fixture sheet, under each preset, and saves an .xlsx.
# tests\compare-books.py then reads the saved files with openpyxl - not through
# Excel or the add-in - and lists every cell whose value, formula, number
# format, font, fill, border or alignment differs.
#
# Presets compared: every preset in presets\*.ini. A preset one build doesn't
# ship is copied into its settings folder from the repo first, so the public
# build is also checked under Nexcess and the Nexcess build under Corporate.
param(
    [string]$A = "$PSScriptRoot\..\build\ILLXL - Nexcess.xlam",
    [string]$B = "$PSScriptRoot\..\build\ILLXL.xlam",
    [string]$Out = (Join-Path $env:TEMP ("illxl_cross_" + [guid]::NewGuid().ToString('N').Substring(0, 6)))
)
$ErrorActionPreference = 'Stop'
$presets = @(Get-ChildItem "$PSScriptRoot\..\presets" -Filter *.ini | ForEach-Object BaseName)
# Not cell work, or not repeatable: windows, network, the clock, session modes
$skip = 'ShowSettings', 'ShowCommandPalette', 'CheckForUpdates', 'TogglePerformanceMode', 'PerfSave',
        'PerfSaveAs', 'InsertStaticNow', 'UndoLastAction', 'BuildSheetIndex', 'SendReady'
New-Item -ItemType Directory -Force $Out | Out-Null

function Fill-Data($ws) {
    $ws.Range("A1:H1").Value2 = [object[]]@('Item', 'Formula', 'Text', 'Date', 'Error', 'Pct', 'Blank', 'Neg')
    for ($r = 2; $r -le 12; $r++) {
        $ws.Cells($r, 1).Value2 = [double]($r * 1234.5); $ws.Cells($r, 2).Formula = "=A$r*2"; $ws.Cells($r, 3).Value2 = "row $r"
        $ws.Cells($r, 6).Value2 = [double]($r / 40); $ws.Cells($r, 8).Value2 = [double](-$r * 10)
    }
    $ws.Range("D2").Value2 = [double]46000; $ws.Range("E2").Formula = '=1/0'
}

function Run-Build([string]$AddIn, [string]$Label) {
    $AddIn = (Resolve-Path $AddIn).Path
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 1
    $root = Join-Path $Out "settings_$Label"
    try {
        $ai = $xl.Workbooks.Open($AddIn); $tag = "'" + $ai.Name + "'!"
        [void]$xl.Run($tag + 'SetSettingsRoot', $root, $true)
        [void]$xl.Run($tag + 'UiTestMode', $true)
        [void]$xl.Run($tag + 'LoadSettings')                       # writes the shipped presets
        $cmds = @($xl.Run($tag + 'CommandNames')) | Where-Object { $skip -notcontains $_ } | Sort-Object
        foreach ($p in $presets) {
            $f = "$root\presets\$p.ini"
            if (-not (Test-Path $f)) { Copy-Item "$PSScriptRoot\..\presets\$p.ini" $f }
            "  [$Label] applying $p"; [void]$xl.Run($tag + 'ApplyPreset', $p)
            $w = $xl.Run($tag + 'SettingsWarnings'); if ($w) { "  [$Label/$p] warnings: $w" }
            $wb = $xl.Workbooks.Add()
            $i = 0
            foreach ($c in $cmds) {
                $i++
                $ws = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets($wb.Worksheets.Count))
                $ws.Name = "c$i"; Fill-Data $ws; $ws.Activate(); [void]$ws.Range('A2:H10').Select()
                [void]$xl.Run($tag + 'UiTestMode', $true)          # fresh answers: every prompt = default
                [void]$xl.Run($tag + 'RunCmd', $c); [void]$xl.Run($tag + 'RunCmd', $c)
                $ws.Range('J1').Value2 = $c                       # label the sheet in the file
            }
            $xl.DisplayAlerts = $false; $wb.Worksheets(1).Delete()
            $wb.SaveAs("$Out\$Label`_$p.xlsx", 51); $wb.Close($false)
        }
        "  $Label : $($cmds.Count) commands x $($presets.Count) presets saved"
    } finally {
        try { $xl.Quit() } catch {}
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    }
}

Run-Build $A 'A'
Run-Build $B 'B'
$bad = 0
foreach ($p in $presets) {
    $r = @(& python -I "$PSScriptRoot\compare-books.py" "$Out\A_$p.xlsx" "$Out\B_$p.xlsx")
    if ($LASTEXITCODE -ne 0) { $bad++ }
    "preset ${p}: $($r[0])"; $r | Select-Object -Skip 1 -First 15 | ForEach-Object { "    $_" }
}
# The comparison must be able to fail: two different presets on one build differ
$null = & python -I "$PSScriptRoot\compare-books.py" "$Out\A_$($presets[0]).xlsx" "$Out\A_$($presets[1]).xlsx"
if ($LASTEXITCODE -eq 0) { $bad++; "comparator self-check FAILED: '$($presets[0])' and '$($presets[1])' look identical" }
else { "comparator self-check: '$($presets[0])' vs '$($presets[1])' on one build differ, as they should" }
if ($bad -eq 0) { Remove-Item $Out -Recurse -Force -EA SilentlyContinue; "`ncross-build: identical under all $($presets.Count) presets" }
else { "`ncross-build: $bad preset(s) differ - files kept in $Out"; exit 1 }
