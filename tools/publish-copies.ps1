# Copy the current add-in to Bruce's shared folders. Runs automatically on every
# `git push` (.git/hooks/pre-push), or by hand:  pwsh -File tools\publish-copies.ps1
#
#   Company Google Drive  ->  Nexcess add-in + its shortcut PDF
#   Personal OneDrive     ->  the whole project (tracked files) + both add-ins + both PDFs
#                             (anything else already in that folder is left alone)
# A folder that isn't reachable (drive not mounted) is skipped with a warning;
# it never blocks the push.
$ErrorActionPreference = 'Stop'
$repo = Split-Path $PSScriptRoot -Parent
$company = 'G:\.shortcut-targets-by-id\1no7prFr3aW4MAwZp0Ui6oyBuZs1riAQV\Finance Share\Bruce\Excel'
$onedrive = 'C:\Users\bruceilles\OneDrive\03.) Courses\Financial Modeling\ILLXL - CUSTOM EXCEL ADD-IN'
$nexBuild = Join-Path $repo 'build\ILLXL - Nexcess.xlam'

function Put([string]$src, [string]$dst) {
    New-Item -ItemType Directory -Force (Split-Path $dst) | Out-Null
    if ((Test-Path $dst) -and ((Get-FileHash $src).Hash -eq (Get-FileHash $dst).Hash)) { return 0 }
    Copy-Item $src $dst -Force; return 1
}

# Company drive
if (Test-Path $company) {
    $n = 0
    $n += Put $nexBuild (Join-Path $company 'ILLXL - Nexcess.xlam')
    $n += Put (Join-Path $repo 'ILLXL_Shortcut_Reference_Nexcess.pdf') (Join-Path $company 'ILLXL_Shortcut_Reference_Nexcess.pdf')
    "ILLXL copies: company drive - $n file(s) updated"
} else { "ILLXL copies: WARNING company drive not reachable, skipped ($company)" }

# Personal OneDrive
if (Test-Path $onedrive) {
    $n = 0
    foreach ($f in (git -C $repo ls-files)) {
        $n += Put (Join-Path $repo $f) (Join-Path $onedrive ($f -replace '/', '\'))
    }
    $n += Put $nexBuild (Join-Path $onedrive 'ILLXL - Nexcess.xlam')
    $n += Put (Join-Path $repo 'ILLXL_Shortcut_Reference_Nexcess.pdf') (Join-Path $onedrive 'ILLXL_Shortcut_Reference_Nexcess.pdf')
    "ILLXL copies: OneDrive - $n file(s) updated"
} else { "ILLXL copies: WARNING OneDrive folder not reachable, skipped ($onedrive)" }
