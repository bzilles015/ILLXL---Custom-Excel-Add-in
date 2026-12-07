# Build, test and ship ILLXL in one command. Every step that ships something runs on a
# build made from the current source - it can't install or release a stale build.
#
#   pwsh -File tools\ship.ps1 -Install                 build + test + install Nexcess (Excel must be closed;
#                                                      -Edition Public installs the Public build instead)
#   pwsh -File tools\ship.ps1 -Push                    build + test both editions, commit the tested
#                                                      ILLXL.xlam, git push; the pre-push hook then
#                                                      installs and copies to the shared folders
#   pwsh -File tools\ship.ps1 -Install -Push           both
#   pwsh -File tools\ship.ps1 -Release -Notes notes.md GitHub release of the Public build
#   pwsh -File tools\ship.ps1                          build + test only
#
#   -Edition Nexcess|Public|Both   which add-in(s) to build (default Nexcess; -Release adds Public)
#   -Matrix                        also run tests\run-matrix.ps1 (every command x every selection, ~3 min)
#   -Force                         rebuild and retest even if the source hasn't changed
#   -Publish                       run tools\publish-copies.ps1 (what the pre-push hook does)
#
# Steps, in order; the first failure stops everything:
#   1. close Excel instances left behind by earlier builds/tests (tools\stop-test-excel.ps1)
#   2. spelling check (tools\check-spelling.py)
#   3. build each edition into build\ - skipped when build\.tested-<edition> shows this exact
#      source already built and passed (so -Install then -Push builds once, not twice)
#   4. tests\run-tests.ps1 on each build (+ run-matrix with -Matrix)
#   5. copy each tested build to the repo folder (C:\Claude\ILLXL\<name>.xlam, not in git)
#   6. install / publish / push / release, as asked
param(
    [ValidateSet('Nexcess', 'Public', 'Both')] [string]$Edition = 'Nexcess',
    [switch]$Install, [switch]$Push, [switch]$Publish, [switch]$Release,
    [string]$Notes, [switch]$Matrix, [switch]$Force
)
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
Set-Location $repo
$files = @{ Nexcess = 'ILLXL - Nexcess.xlam'; Public = 'ILLXL.xlam' }
$editions = @{ Nexcess = @('Nexcess'); Public = @('Public'); Both = @('Nexcess', 'Public') }[$Edition]
if (($Release -or $Push) -and $editions -notcontains 'Public') { $editions += 'Public' }   # GitHub gets the public build
if ($Release -and -not ($Notes -and (Test-Path $Notes))) { throw "-Release needs -Notes <file> with the release notes" }
if ($Install -and (Get-Process EXCEL -EA SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 })) {
    throw "Close Excel first - it rewrites its add-in list when it exits, which would undo the install."
}
function Step($msg) { "`n== $msg" }

# Everything the build reads: if none of it changed, the last tested build is still current
function Get-Fingerprint {
    $inputs = @(Get-ChildItem src, presets -File) + @(Get-ChildItem assets\icons -File -Recurse) +
              @(Get-Item build.ps1, tools\inject_ribbon.py)
    $lines = $inputs | Sort-Object FullName | ForEach-Object { "$($_.Name) $((Get-FileHash $_.FullName -Algorithm SHA1).Hash)" }
    $sha = [Security.Cryptography.SHA1]::Create()
    [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes(($lines -join "`n")))).Replace('-', '')
}

Step 'leftover test Excel'
& "$PSScriptRoot\stop-test-excel.ps1"

Step 'spelling'
python -I "$PSScriptRoot\check-spelling.py"
if ($LASTEXITCODE -ne 0) { throw "spelling check failed - fix the words above" }

$fp = Get-Fingerprint
foreach ($e in $editions) {
    $out = Join-Path $repo "build\$($files[$e])"
    $marker = Join-Path $repo "build\.tested-$e"
    if (-not $Force -and -not $Matrix -and (Test-Path $out) -and (Test-Path $marker) -and
        ((Get-Content $marker -Raw).Trim() -eq $fp)) {
        Step "$e build: already built and tested from this source - skipped"; continue
    }
    Remove-Item $marker -EA SilentlyContinue
    Step "$e build"
    pwsh -NoProfile -File build.ps1 -Edition $e -Out $out
    if ($LASTEXITCODE -ne 0) { throw "$e build failed" }

    Step "$e tests"
    $log = pwsh -NoProfile -File tests\run-tests.ps1 -AddIn $out 2>&1
    $log | Where-Object { $_ -match '^(FAIL|ERROR)' }
    $sum = ($log | Where-Object { $_ -match '^\d+ passed, \d+ failed' } | Select-Object -Last 1)
    $sum
    if ($sum -notmatch '^\d+ passed, 0 failed') { & "$PSScriptRoot\stop-test-excel.ps1"; throw "$e tests failed" }
    if ($Matrix) {
        Step "$e matrix"
        $log = pwsh -NoProfile -File tests\run-matrix.ps1 -AddIn $out 2>&1
        $log | Where-Object { $_ -match '^(FAIL|ERROR)' }
        $sum = ($log | Where-Object { $_ -match '\d+ passed, \d+ failed' } | Select-Object -Last 1)
        $sum
        if ($sum -notmatch ' 0 failed') { & "$PSScriptRoot\stop-test-excel.ps1"; throw "$e matrix failed" }
    }
    Set-Content $marker $fp -NoNewline
}

# Convenience copies in the repo folder (C:\Claude\ILLXL\<name>.xlam), where Bruce is used to
# finding the add-in. Only a build that passed the tests gets here. Ignored by git (/*.xlam).
foreach ($e in $editions) {
    $out = Join-Path $repo "build\$($files[$e])"; $copy = Join-Path $repo $files[$e]
    if (-not (Test-Path $copy) -or (Get-FileHash $out).Hash -ne (Get-FileHash $copy).Hash) {
        Copy-Item $out $copy -Force; "copy: $($files[$e]) in the repo folder updated"
    }
}

if ($Install) {
    # Excel loads one ILLXL at a time (install.ps1 swaps the entry), so install exactly one
    $e = if ($Edition -eq 'Public') { 'Public' } else { 'Nexcess' }
    Step "install $e"
    pwsh -NoProfile -File install.ps1 -Edition $e
    if ($LASTEXITCODE -ne 0) { throw "install failed" }
}
if ($Publish) {
    Step 'publish copies'
    pwsh -NoProfile -File "$PSScriptRoot\publish-copies.ps1"      # never blocks: warns and goes on
}
if ($Push) {
    # The public build in the repo folder goes to GitHub with the push (just tested above)
    git add -- ILLXL.xlam
    git diff --cached --quiet -- ILLXL.xlam
    if ($LASTEXITCODE -ne 0) {
        git commit -q -m "ILLXL.xlam: latest tested public build" -- ILLXL.xlam
        if ($LASTEXITCODE -ne 0) { throw "couldn't commit ILLXL.xlam" }
        'committed: ILLXL.xlam (latest tested public build)'
    }
    Step 'git push (the pre-push hook re-checks, then installs and copies)'
    git push
    if ($LASTEXITCODE -ne 0) { throw "git push failed" }
}
if ($Release) {
    $ver = [regex]::Match((Get-Content build.ps1 -Raw), "\`$Version = '([\d.]+)'").Groups[1].Value
    Step "GitHub release v$ver"
    # the asset is uploaded straight from build\ (named ILLXL.xlam); the repo keeps no .xlam copy
    gh release create "v$ver" "build\ILLXL.xlam" ILLXL_Shortcut_Reference.pdf --title "ILLXL v$ver" --notes-file $Notes --target main
    if ($LASTEXITCODE -ne 0) { throw "gh release create failed" }
}
"`nship: done"
