# Install the current add-in on this PC and copy it to Bruce's shared folders. Runs on every
# `git push` (.git/hooks/pre-push), or by hand:  pwsh -File tools\publish-copies.ps1
#
#   This PC               ->  installs build\ILLXL.xlam (skipped while Excel is open)
#   Company Google Drive  ->  ...BrucexcelILLXL : the add-in + its shortcut PDF
#   Personal OneDrive     ->  the whole project (tracked files) + the add-in from build\ + the PDF
#                             (anything else already in that folder is left alone)
# The add-in always comes from build\. The pre-push hook builds and tests first, so build\ is current.
# A folder that isn't reachable (drive not mounted) is skipped with a warning;
# it never blocks the push.
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
$company = $null; $onedrive = $null            # set in tools\publish-targets.local.ps1 (not in git)
$localTargets = Join-Path $PSScriptRoot 'publish-targets.local.ps1'; if (Test-Path $localTargets) { . $localTargets }
$build = Join-Path $repo 'build\ILLXL.xlam'
$pdf = Join-Path $repo 'ILLXL_Shortcut_Reference.pdf'

function Put([string]$src, [string]$dst) {
    New-Item -ItemType Directory -Force (Split-Path $dst) | Out-Null
    if ((Test-Path $dst) -and ((Get-FileHash $src).Hash -eq (Get-FileHash $dst).Hash)) { return 0 }
    Copy-Item $src $dst -Force; return 1
}

# This PC: install the build (Excel must be closed - it locks the add-in)
$installed = Join-Path $env:APPDATA 'Microsoft\AddIns\ILLXL.xlam'
if (Get-Process EXCEL -EA SilentlyContinue) {
    "ILLXL copies: WARNING Excel is open - not installed on this PC (close Excel, then run tools\publish-copies.ps1)"
} elseif ((Test-Path $installed) -and ((Get-FileHash $build).Hash -eq (Get-FileHash $installed).Hash)) {
    "ILLXL copies: this PC - already up to date"
} else {
    if (Test-Path $installed) { Copy-Item $installed "$installed.bak" -Force }      # one step back
    Copy-Item $build $installed -Force; Unblock-File $installed
    "ILLXL copies: this PC - installed (previous kept as .xlam.bak)"
}

# Company drive
if ($company -and (Test-Path $company)) {
    $n = 0
    $n += Put $build (Join-Path $company 'ILLXL.xlam')
    $n += Put $pdf (Join-Path $company 'ILLXL_Shortcut_Reference.pdf')
    "ILLXL copies: company drive - $n file(s) updated"
} else { "ILLXL copies: WARNING company drive not reachable, skipped ($company)" }

# Personal OneDrive (folders come from the local targets file)
if ($onedrive -and (Test-Path $onedrive)) {
    $n = 0
    foreach ($f in (git -C $repo ls-files)) {
        $n += Put (Join-Path $repo $f) (Join-Path $onedrive ($f -replace '/', '\'))
    }
    $n += Put $build (Join-Path $onedrive 'ILLXL.xlam')
    $n += Put $pdf (Join-Path $onedrive 'ILLXL_Shortcut_Reference.pdf')
    "ILLXL copies: OneDrive - $n file(s) updated"
} else { "ILLXL copies: WARNING OneDrive folder not reachable, skipped ($onedrive)" }
