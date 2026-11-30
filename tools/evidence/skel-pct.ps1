# Run ILLXL's Insert % Change on every emptied % cell of the structure-only
# skeletons and compare the two columns it picks with the authors' columns.
param([string]$AddIn, [string]$Folder)
$ErrorActionPreference = 'Stop'
$targets = Get-Content "$Folder\targets.json" -Raw | ConvertFrom-Json
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 1
try {
    $ai = $xl.Workbooks.Open((Resolve-Path $AddIn).Path); $tag = "'" + $ai.Name + "'!"
    [void]$xl.Run($tag + 'SetSettingsRoot', (Join-Path $env:TEMP ('illxl_skel_' + [guid]::NewGuid().ToString('N').Substring(0, 6))), $true)
    [void]$xl.Run($tag + 'UiTestMode', $true)
    $total = 0; $same = 0; $miss = @()
    foreach ($g in ($targets | Group-Object file)) {
        $wb = $xl.Workbooks.Open((Join-Path $Folder $g.Name)); $n = 0; $ok = 0
        foreach ($t in $g.Group) {
            $ws = $wb.Worksheets.Item($t.sheet); $c = $ws.Cells($t.row, $t.col)
            $ws.Activate(); [void]$c.Select(); [void]$xl.Run($tag + 'RunCmd', 'InsertPercentChange')
            $f = $c.Formula -replace '\$', ''
            $want = "=IFERROR(({0}{2}-{1}{2})/ABS({1}{2}),0)" -f $ws.Cells(1, $t.cur).Address(0, 0, 1).TrimEnd('1'), $ws.Cells(1, $t.base).Address(0, 0, 1).TrimEnd('1'), $t.row
            $n++; if ($f -eq $want) { $ok++ } elseif ($miss.Count -lt 10) { $miss += "  $($g.Name.Substring(0, 24)) $($t.sheet)!$($c.Address(0, 0)): wanted $want got $f" }
        }
        "{0,-62} {1,5} of {2,5}" -f $g.Name, $ok, $n
        $total += $n; $same += $ok; $wb.Close($false)
    }
    "`nILLXL picked the author's two columns in $same of $total real % formulas"
    $miss
} finally { try { $xl.Quit() } catch {} }
