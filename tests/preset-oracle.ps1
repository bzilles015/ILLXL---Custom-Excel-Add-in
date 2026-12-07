# Expected values for the tests, read straight from presets\*.ini in the repo -
# never from the add-in under test. Dot-source it:  . "$PSScriptRoot\preset-oracle.ps1"
#
# Mirrors the documented loading rules (modSettings LoadSettings / BaseData):
#   the default preset (_Presets column 1), with the catalog's default keys under
#   its [Keys], is the base; the active preset is laid
#   over it - list sections (1=, 2=, ...) replace the whole list, other sections
#   replace key by key.

$script:PresetDir = Join-Path $PSScriptRoot "..\presets"

function Read-PresetIni([string]$Name) {
    $ini = [ordered]@{}; $sec = $null
    $text = [IO.File]::ReadAllText((Join-Path $script:PresetDir "$Name.ini"), [Text.Encoding]::UTF8)
    foreach ($raw in ($text -replace "`r`n", "`n").Split("`n")) {
        $s = $raw.Trim()
        if ($s -eq '' -or $s.StartsWith(';')) { continue }
        if ($s.StartsWith('[') -and $s.IndexOf(']') -gt 1) {
            $sec = [ordered]@{}; $ini[$s.Substring(1, $s.IndexOf(']') - 1).Trim()] = $sec; continue
        }
        $p = $s.IndexOf('=')
        if ($sec -ne $null -and $p -gt 0) { $sec[$s.Substring(0, $p).Trim()] = $s.Substring($p + 1).Trim() }
    }
    $ini
}

# Default keys from the command catalog in src\modBindings.bas (read by tools\catalog.py,
# the same reader the build uses) - the bottom layer under every preset's [Keys]
function Get-DefaultKeys {
    if (-not $script:DefaultKeys) {
        $json = python -I (Join-Path $PSScriptRoot "..\tools\catalog.py") keys
        if ($LASTEXITCODE -ne 0) { throw "tools\catalog.py keys failed" }
        $script:DefaultKeys = [ordered]@{}
        foreach ($p in ($json | ConvertFrom-Json).PSObject.Properties) { $script:DefaultKeys[$p.Name] = $p.Value }
    }
    $script:DefaultKeys
}

function Get-Preset([string]$Name, [string]$Default) {
    $base = Read-PresetIni $Default
    $keys = [ordered]@{}
    foreach ($k in (Get-DefaultKeys).GetEnumerator()) { $keys[$k.Key] = $k.Value }
    if ($base.Contains('Keys')) { foreach ($k in $base['Keys'].GetEnumerator()) { $keys[$k.Key] = $k.Value } }
    $base['Keys'] = $keys
    if ($Name -eq $Default) { return $base }
    foreach ($sec in (Read-PresetIni $Name).GetEnumerator()) {
        $isList = $sec.Value.Count -gt 0 -and (@($sec.Value.Keys)[0] -match '^\d+$')
        if (-not $base.Contains($sec.Key) -or $isList) { $base[$sec.Key] = $sec.Value }
        else { foreach ($k in $sec.Value.GetEnumerator()) { $base[$sec.Key][$k.Key] = $k.Value } }
    }
    $base
}

# Numbered list in cycle order (1, 2, 3 ... gaps allowed), 0-based
function Get-List($Preset, [string]$Section) {
    $d = $Preset[$Section]; if ($d -eq $null) { return @() }
    @(1..99 | Where-Object { $d.Contains("$_") -and $d["$_"] -ne '' } | ForEach-Object { $d["$_"] })
}

# Field n of a "Name | #fill | #font" list entry
function Get-Field([string]$Entry, [int]$n) { $Entry.Split('|')[$n].Trim() }

# "#RRGGBB" -> Excel's Color number (BGR)
function ConvertTo-XlColor([string]$Hex) {
    $h = $Hex.TrimStart('#')
    [Convert]::ToInt32($h.Substring(0, 2), 16) + 256 * [Convert]::ToInt32($h.Substring(2, 2), 16) +
        65536 * [Convert]::ToInt32($h.Substring(4, 2), 16)
}

# Preset names shipped in a build, in _Presets order (column 1 = default)
function Get-ShippedPresets($AddInWorkbook) {
    $ps = $AddInWorkbook.Worksheets("_Presets")
    @(1..3 | ForEach-Object { [string]$ps.Cells(1, $_).Value2 } | Where-Object { $_ -ne '' })
}
