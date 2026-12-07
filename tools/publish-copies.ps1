# Install the current add-in on this PC and copy it to Bruce's shared folders. Runs on every
# `git push` (.git/hooks/pre-push), or by hand:  pwsh -File tools\publish-copies.ps1
#
#   This PC               ->  installs build\ILLXL - Nexcess.xlam (skipped while Excel is open)
#   Company Google Drive  ->  ...BrucexcelILLXL : Nexcess add-in + its shortcut PDF
#   Personal OneDrive     ->  the whole project (tracked files) + both add-ins from build\ + both PDFs
#                             (anything else already in that folder is left alone)
# The add-ins always come from build\ - the repo keeps no .xlam of its own. The pre-push hook
# builds and tests both editions first, so build\ is current.
# A folder that isn't reachable (drive not mounted) is skipped with a warning;
# it never blocks the push.
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
$company = $null; $onedrive = $null            # set in tools\publish-targets.local.ps1 (not in git)
$localTargets = Join-Path $PSScriptRoot 'publish-targets.local.ps1'; if (Test-Path $localTargets) { . $localTargets }
$nexBuild = Join-Path $repo 'build\ILLXL - Nexcess.xlam'

function Put([string]$src, [string]$dst) {
    New-Item -ItemType Directory -Force (Split-Path $dst) | Out-Null
    if ((Test-Path $dst) -and ((Get-FileHash $src).Hash -eq (Get-FileHash $dst).Hash)) { return 0 }
    Copy-Item $src $dst -Force; return 1
}

# This PC: install the Nexcess build (Excel must be closed - it locks the add-in)
$installed = Join-Path $env:APPDATA 'Microsoft\AddIns\ILLXL - Nexcess.xlam'
if (Get-Process EXCEL -EA SilentlyContinue) {
    "ILLXL copies: WARNING Excel is open - not installed on this PC (close Excel, then run tools\publish-copies.ps1)"
} elseif ((Test-Path $installed) -and ((Get-FileHash $nexBuild).Hash -eq (Get-FileHash $installed).Hash)) {
    "ILLXL copies: this PC - already up to date"
} else {
    if (Test-Path $installed) { Copy-Item $installed "$installed.bak" -Force }      # one step back
    Copy-Item $nexBuild $installed -Force; Unblock-File $installed
    "ILLXL copies: this PC - installed (previous kept as .xlam.bak)"
}

# Company drive
if ($company -and (Test-Path $company)) {
    $n = 0
    $n += Put $nexBuild (Join-Path $company 'ILLXL - Nexcess.xlam')
    $n += Put (Join-Path $repo 'ILLXL_Shortcut_Reference_Nexcess.pdf') (Join-Path $company 'ILLXL_Shortcut_Reference_Nexcess.pdf')
    "ILLXL copies: company drive - $n file(s) updated"
} else { "ILLXL copies: WARNING company drive not reachable, skipped ($company)" }

# Personal OneDrive (folders come from the local targets file)
if ($onedrive -and (Test-Path $onedrive)) {
    $n = 0
    foreach ($f in (git -C $repo ls-files)) {
        $n += Put (Join-Path $repo $f) (Join-Path $onedrive ($f -replace '/', '\'))
    }
    $n += Put $nexBuild (Join-Path $onedrive 'ILLXL - Nexcess.xlam')
    $pubBuild = Join-Path $repo 'build\ILLXL.xlam'
    if (Test-Path $pubBuild) { $n += Put $pubBuild (Join-Path $onedrive 'ILLXL.xlam') }
    $n += Put (Join-Path $repo 'ILLXL_Shortcut_Reference_Nexcess.pdf') (Join-Path $onedrive 'ILLXL_Shortcut_Reference_Nexcess.pdf')
    "ILLXL copies: OneDrive - $n file(s) updated"
} else { "ILLXL copies: WARNING OneDrive folder not reachable, skipped ($onedrive)" }
