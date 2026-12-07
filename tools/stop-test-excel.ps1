# Close Excel instances left behind by the build and tests - and only those.
#   pwsh -File tools\stop-test-excel.ps1          close them
#   pwsh -File tools\stop-test-excel.ps1 -List    show them, close nothing
#
# build.ps1 and tests\*.ps1 start Excel through COM, which Windows launches as
# EXCEL.EXE /automation -Embedding. When a test hangs on a VBA dialog, or a
# script dies before Quit(), that hidden instance keeps the .xlam it opened
# locked, and the next build fails with "file is being used by another program".
# An Excel you opened yourself never has /automation, so it is never touched.
param([switch]$List)
$ErrorActionPreference = 'Stop'
$hidden = @(Get-CimInstance Win32_Process -Filter "Name='EXCEL.EXE'" |
            Where-Object { $_.CommandLine -match '(?i)[/-]automation\b' })
if (-not $hidden) { 'test Excel: none running'; return }
foreach ($p in $hidden) {
    if ($List) { "test Excel: PID $($p.ProcessId) running"; continue }
    Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue
    "test Excel: closed PID $($p.ProcessId)"
}
if (-not $List) { Start-Sleep -Milliseconds 500 }    # let Windows release the file locks
