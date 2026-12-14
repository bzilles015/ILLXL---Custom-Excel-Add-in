# ILLXL regression tests - runs the built add-in in a hidden Excel instance.
# Usage:  pwsh -File tests\run-tests.ps1
param([string]$AddIn = "$PSScriptRoot\..\build\ILLXL.xlam")
$ErrorActionPreference = 'Stop'
$AddIn = (Resolve-Path $AddIn).Path
$script:pass = 0; $script:fail = 0

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
$xl.AutomationSecurity = 1                       # allow the add-in's macros (our own file)

# Watchdog: if a VBA error dialog freezes THIS hidden Excel, kill only its PID
Add-Type -Namespace W -Name U -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
$xlPid = 0; [void][W.U]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
$dog = Start-Job { param($p) Start-Sleep 400; Stop-Process -Id $p -Force -EA SilentlyContinue } -ArgumentList $xlPid

$ai = $xl.Workbooks.Open($AddIn)
$tag = "'" + $ai.Name + "'!"
function Run($m) { [void]$xl.Run($tag + $m) }
function RunV($m, $a) {
    # a VBA "null string" can't cross COM - treat it as ""
    try { if ($PSBoundParameters.ContainsKey('a')) { $xl.Run($tag + $m, $a) } else { $xl.Run($tag + $m) } }
    catch { if ($_.Exception.Message -match "Parameter 'ptr'") { '' } else { throw } }
}

# Settings go to a throwaway folder - never touches the real %APPDATA%\ILLXL
$root = Join-Path $env:TEMP ("illxl_test_" + [guid]::NewGuid().ToString('N').Substring(0, 8))
[void]$xl.Run($tag + "SetSettingsRoot", $root, $true)
[void]$xl.Run($tag + "UiTestMode", $true)                 # prompts answered by the tests, never shown
function Check($name, $cond, $detail = '') {
    if ($cond) { $script:pass++; "PASS  $name" } else { $script:fail++; "FAIL  $name  $detail" }
}
function Sel($ws, $addr) { $ws.Activate(); [void]$ws.Range($addr).Select() }
$NONE = -4142

# Expected values come from presets\*.ini (the oracle), not from this script, so
# the tests follow whatever the shipped presets say. The default preset is
# _Presets column 1 of the build under test.
. "$PSScriptRoot\preset-oracle.ps1"
$Shipped = Get-ShippedPresets $ai
$Def = $Shipped[0]; $P = Get-Preset $Def $Def
function Pre($name) { Get-Preset $name $Def }
function Hex($h) { ConvertTo-XlColor $h }
"Build under test: default preset '$Def' (ships: $($Shipped -join ', '))"

try {
    # --- Full compile (Debug > Compile). Success grays the menu item out. ------
    $vbe = $xl.VBE; $vbe.ActiveVBProject = $ai.VBProject
    $ctl = $vbe.CommandBars.FindControl(1, 578)
    if ($ctl.Enabled) { $ctl.Execute() }          # a compile error would freeze here -> watchdog
    Check "VBA project compiles" (-not $vbe.CommandBars.FindControl(1, 578).Enabled)

    $wb = $xl.Workbooks.Add(); $wb.Activate()
    while ($wb.Worksheets.Count -lt 2) { [void]$wb.Worksheets.Add() }
    $s1 = $wb.Worksheets(1); $s2 = $wb.Worksheets(2)

    # --- 2) Scale / sign leave blanks and text alone ---------------------------
    $s1.Range("A2").Value2 = 1000; $s1.Range("A3").Value2 = "text"; $s1.Range("A4").Formula = "=A2"
    Sel $s1 "A1:A4"; Run "ScaleUp"
    Check "ScaleUp: blank stays blank"  ($s1.Range("A1").Formula -eq "")
    Check "ScaleUp: number scaled"      ($s1.Range("A2").Value2 -eq 1)
    Check "ScaleUp: text untouched"     ($s1.Range("A3").Value2 -eq "text")
    Check "ScaleUp: formula wrapped"    ($s1.Range("A4").Formula -eq "=(A2)/1000") $s1.Range("A4").Formula
    Run "ToggleSign"
    Check "ToggleSign: blank stays blank" ($s1.Range("A1").Formula -eq "")
    Check "ToggleSign: number flipped"    ($s1.Range("A2").Value2 -eq -1)

    # --- 3) Text case skips formulas; single cell stays single -----------------
    $s1.Range("B1").Value2 = "hello world"; $s1.Range("B2").Formula = '=B1&"x"'; $s1.Range("B3").Value2 = 5
    $s1.Range("Z20").Value2 = "far away"
    Sel $s1 "B1:B3"; Run "CycleTextCase"
    Check "TextCase: text converted"     ($s1.Range("B1").Value2 -eq "Hello World") $s1.Range("B1").Value2
    Check "TextCase: formula kept"       ($s1.Range("B2").HasFormula)
    Sel $s1 "B1"; Run "CycleTextCase"
    Check "TextCase: 1-cell stays local" ($s1.Range("Z20").Value2 -eq "far away") $s1.Range("Z20").Value2

    # --- 4/5) Undo restores formatting, on the right sheet ---------------------
    $s1.Range("C1:C3").Value2 = 7
    Sel $s1 "C1:C3"; Run "CycleFill"; Run "CycleFill"          # yellow
    $filled = $s1.Range("C1").Interior.Color
    Sel $s2 "C1"; Run "UndoLastAction"                          # switched sheets first
    Check "Undo: fill removed on Sheet1" ($s1.Range("C1").Interior.ColorIndex -eq $NONE) $s1.Range("C1").Interior.ColorIndex
    Check "Undo: Sheet2 untouched"       ($s2.Range("C1").Interior.ColorIndex -eq $NONE)
    Check "Undo: values kept"            ($s1.Range("C3").Value2 -eq 7)

    Sel $s1 "C1"; Run "CycleFill"; Run "CycleFill"              # C1 yellow
    Sel $s1 "D1:D6000"; Run "CycleFill"                         # too big to snapshot
    Run "UndoLastAction"
    Check "Undo >5000: older action not replayed" ($s1.Range("C1").Interior.ColorIndex -ne $NONE)

    $s1.Range("E1").Formula2 = "=SEQUENCE(3)"
    Sel $s1 "E1:E3"; Run "CycleFill"; Run "CycleFill"; Run "UndoLastAction"
    Check "Undo: spill formula intact"   ($s1.Range("E1").Formula2 -eq "=SEQUENCE(3)") $s1.Range("E1").Formula2
    Check "Undo: spill still spills"     ($s1.Range("E3").Value2 -eq 3) $s1.Range("E3").Text

    $s1.Range("K1").NumberFormat = "General"; $s1.Range("K1").Value2 = "'00123"
    Sel $s1 "K1"; Run "CycleFill"; Run "UndoLastAction"
    Check "Undo: text '00123' stays text" ($s1.Range("K1").Value2 -is [string]) $s1.Range("K1").Value2

    $s1.Range("M1").Value2 = 5; $s1.Range("M1").Font.Bold = $true
    Sel $s1 "M1"; Run "CycleHeaderStyle"; Run "UndoLastAction"
    Check "Undo: header style reverted"  ($s1.Range("M1").Interior.ColorIndex -eq $NONE)

    Sel $s1 "P1"; Run "InsertVarianceHeaders"; Run "UndoLastAction"
    Check "Undo: variance headers removed (P1:R1)" ($xl.WorksheetFunction.CountA($s1.Range("P1:R1")) -eq 0)

    Sel $s1 "A1"; Run "CycleTabColor"; Run "CycleTabColor"; Run "UndoLastAction"
    Check "Undo: tab color restored"     ($s1.Tab.ColorIndex -eq $NONE) $s1.Tab.ColorIndex

    # --- 9) Font size with mixed sizes -----------------------------------------
    $s1.Range("F1").Value2 = 1; $s1.Range("F2").Value2 = 2
    $s1.Range("F1").Font.Size = 14; $s1.Range("F2").Font.Size = 11
    Sel $s1 "F1:F2"; Run "IncreaseFontSize"
    Check "FontSize mixed: 14->15, 11->12" (($s1.Range("F1").Font.Size -eq 15) -and ($s1.Range("F2").Font.Size -eq 12))

    # --- 1) Auto-color: tables are not external; single cell stays local -------
    $s1.Range("H1").Value2 = "Col"; $s1.Range("H2").Value2 = 1; $s1.Range("H3").Value2 = 2
    $lo = $s1.ListObjects.Add(1, $s1.Range("H1:H3"), $null, 1); $lo.Name = "tblT"
    $s1.Range("G1").Formula = "=SUM(tblT[Col])"
    $s1.Range("G2").Formula = "=" + $s2.Name + "!A1"
    $wb2 = $xl.Workbooks.Add(); $wb.Activate()
    $s1.Range("G3").Formula = "=[" + $wb2.Name + "]Sheet1!A1"
    $s1.Range("Z30").Value2 = 99
    Sel $s1 "G1:G3"; Run "AutoColorSelection"
    $red = 255
    Check "AutoColor: table formula not red" ($s1.Range("G1").Font.Color -ne $red) $s1.Range("G1").Font.Color
    Check "AutoColor: cross-sheet green"     ($s1.Range("G2").Font.Color -eq 32768) $s1.Range("G2").Font.Color
    Check "AutoColor: external red"          ($s1.Range("G3").Font.Color -eq $red) "$($s1.Range('G3').Font.Color) / $($s1.Range('G3').Formula)"
    Sel $s1 "G2"; Run "AutoColorSelection"
    Check "AutoColor: 1-cell stays local"    ($s1.Range("Z30").Font.Color -eq 0) $s1.Range("Z30").Font.Color
    $wb2.Close($false)

    # --- 10) Shape selected: no crash ------------------------------------------
    $shp = $s1.Shapes.AddShape(1, 300, 300, 50, 50); $s1.Activate(); [void]$shp.Select()
    $ok = $true
    foreach ($m in "CycleFill","CycleFont","CycleFontColor","CycleTextCase","CycleDateFormat",
                   "CycleOtherNumbers","IncreaseFontSize","CenterAcrossSelection","InsertStaticNow") {
        try { Run $m } catch { $ok = $false; "      $m -> $($_.Exception.Message)" }
    }
    Check "Shape selected: no errors" $ok

    # --- 6) Performance mode acts on the model ---------------------------------
    $wb.Activate(); Run "TogglePerformanceMode"
    Check "PerfMode ON: model CF calc off" (-not $s1.EnableFormatConditionsCalculation)
    Check "PerfMode ON: manual calc"       ($xl.Calculation -eq -4135)
    Run "TogglePerformanceMode"
    Check "PerfMode OFF: CF calc back on"  ($s1.EnableFormatConditionsCalculation)
    Check "PerfMode OFF: automatic calc"   ($xl.Calculation -eq -4105)

    # a sheet renamed while it's on still gets CF calc back; status bar shows it
    Run "TogglePerformanceMode"; $old = $s2.Name; $s2.Name = "Renamed"
    Check "PerfMode ON: status bar line"   ([string]$xl.StatusBar -like "ILLXL Performance Mode ON*") ([string]$xl.StatusBar)
    Check "PerfMode ON: IsPerfMode"        ([bool](RunV "IsPerfMode"))
    Run "TogglePerformanceMode"; $s2.Name = $old
    Check "PerfMode OFF: renamed sheet CF back on" ($s2.EnableFormatConditionsCalculation)
    Check "PerfMode OFF: status bar cleared" ($xl.StatusBar -eq $false) ([string]$xl.StatusBar)
    Check "PerfMode OFF: not on"           (-not [bool](RunV "IsPerfMode"))

    # Saves while it's on go out in normal calc, then it's manual again
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    function ZipText($f, $entry) {
        $c = "$f.read.zip"; [IO.File]::Copy($f, $c, $true); $z = [IO.Compression.ZipFile]::OpenRead($c)
        try { (New-Object IO.StreamReader(($z.Entries | Where-Object FullName -eq $entry).Open())).ReadToEnd() } finally { $z.Dispose() }
    }
    function NewPerfBook {
        $b = $xl.Workbooks.Add(); $b.Activate()
        $f = Join-Path $env:TEMP ("illxl_perf_" + [guid]::NewGuid().ToString('N').Substring(0, 8) + ".xlsx")
        $b.SaveAs($f, 51); return $b, $f
    }

    # a) Ctrl+S (PerfSave) saves in normal calc, stays marked saved; a save made
    #    another way (ribbon button) is flagged on the next check
    $pwb, $pf = NewPerfBook
    Run "TogglePerformanceMode"
    Check "PerfMode ON: events off"                (-not $xl.EnableEvents)
    $pwb.Worksheets(1).Range("A1").Value2 = 42; [void]$xl.Run($tag + "RunCmd", "PerfSave")
    Check "PerfSave: no error"                     (((RunV "UiLastError") -eq "") -and ((RunV "PerfLastSaveError") -eq "")) ((RunV "UiLastError") + (RunV "PerfLastSaveError"))
    Check "PerfSave: manual again after"           ($xl.Calculation -eq -4135)
    Check "PerfSave: stays marked saved"           ($pwb.Saved)
    Check "PerfSave: status says so"               ([string]$xl.StatusBar -like "*saved with your normal calc*") ([string]$xl.StatusBar)
    Check "PerfSave: file not saved as manual calc" ((ZipText $pf 'xl/workbook.xml') -notmatch 'calcMode="manual"')
    Check "PerfSave: edit is in the saved file"    ((ZipText $pf 'xl/worksheets/sheet1.xml') -match '<v>42</v>')
    Run "PerfTick"
    Check "PerfTick: own save not flagged"         ([string]$xl.StatusBar -notlike "*MANUAL CALC*") ([string]$xl.StatusBar)
    $pwb.Worksheets(1).Range("A2").Value2 = 1; Run "PerfTick"           # tick sees it unsaved...
    $pwb.Save(); Run "PerfTick"                                         # ...then saved behind our back
    Check "PerfTick: unseen save flagged"          ([string]$xl.StatusBar -like "*SAVED IN MANUAL CALC*") ([string]$xl.StatusBar)
    Run "TogglePerformanceMode"
    Check "PerfMode OFF: events back on"           ($xl.EnableEvents)
    $pwb.Close($false)
    Remove-Item "$pf*" -Force -EA SilentlyContinue

    # c) the model is closed while it's on -> the next check turns it off
    $pwb = $xl.Workbooks.Add(); $pwb.Activate()
    Run "TogglePerformanceMode"; $pwb.Close($false); Run "PerfTick"
    Check "PerfTick: model closed -> turned off"   ((-not [bool](RunV "IsPerfMode")) -and $xl.Calculation -eq -4105)

    # d) ILLXL commands can be undone while it's on
    $wb.Activate(); Run "TogglePerformanceMode"
    Sel $s1 "K1"; $before = $s1.Range("K1").Interior.ColorIndex
    Run "CycleFill"; Run "UndoLastAction"
    Check "PerfMode ON: Ctrl+Z undoes an ILLXL command" ($s1.Range("K1").Interior.ColorIndex -eq $before) $s1.Range("K1").Interior.ColorIndex
    Run "TogglePerformanceMode"
    Check "PerfMode OFF: title bar back to normal" ($xl.Caption -notmatch 'PERFORMANCE') $xl.Caption

    # --- 7/8) Load / unload run cleanly ----------------------------------------
    $ok = $true; try { Run "Auto_Open"; Run "Auto_Close" } catch { $ok = $false; $_.Exception.Message }
    Check "Auto_Open / Auto_Close run" $ok

    # =========================== PRESETS ======================================
    $pdir = "$root\presets"
    Check "Presets: every shipped preset written on first run" ((Get-ChildItem $pdir -Filter *.ini).Count -eq $Shipped.Count) (Get-ChildItem $pdir | Out-String)
    $diff = @($Shipped | Where-Object { ([IO.File]::ReadAllText("$pdir\$_.ini") -replace "`r`n", "`n").Trim() -ne
                                        ([IO.File]::ReadAllText("$PresetDir\$_.ini") -replace "`r`n", "`n").Trim() })
    Check "Presets: written files match presets\*.ini in the repo" ($diff.Count -eq 0) ($diff -join ', ')
    Check "Presets: $Def is active by default" ((RunV "ActivePresetName") -eq $Def) (RunV "ActivePresetName")

    # Friendly keys convert to the exact codes the old hard-coded table used
    $expect = @{ 'Ctrl+Alt+Shift+M'='^%+M'; 'Ctrl+Shift+1'='^+1'; 'Ctrl+Shift+.'='^+.'; 'Alt+Shift+<'='%+<';
                 'Ctrl+Alt+Shift+\'='^%+\'; 'Ctrl+Alt+2'='^%2'; 'Ctrl+Alt+L'='^%l'; 'Ctrl+Alt+='='^%{=}';
                 'Ctrl+Alt+Shift+='='^%+{=}'; "Ctrl+'"="^'"; 'Ctrl+Alt+-'='^%{-}'; 'Ctrl+Alt+_'='^%{_}';
                 'Ctrl+Alt+Shift+Up'='^%+{UP}'; 'Ctrl+Alt+Shift+Backspace'='^%+{BACKSPACE}'; 'F1'='{F1}';
                 'ScrollLock'='{SCROLLLOCK}'; 'Shift+Alt+<'='%+<'; 'Ctrl+Banana+X'=''; 'Ctrl+Shift+Enterr'='' }
    $bad = @(); foreach ($k in $expect.Keys) { $got = RunV "KeyToOnKey" $k; if ($got -cne $expect[$k]) { $bad += "$k -> '$got' (want '$($expect[$k])')" } }
    Check "Keys: friendly -> OnKey codes" ($bad.Count -eq 0) ($bad -join '; ')
    Check "Presets: shipped presets load with no warnings" ((RunV "SettingsWarnings") -eq '') (RunV "SettingsWarnings")

    # Default preset: number cycle step 1 / Auto-Color hardcode color
    $s1.Range("S1").Value2 = 1234
    Sel $s1 "S1"; Run "CycleNumberFormat"
    Check "${Def}: number format step 1" ($s1.Range("S1").NumberFormat -eq (Get-List $P NumberFormats)[0]) $s1.Range("S1").NumberFormat
    Check "Status: number format step shown"  ([string]$xl.StatusBar -like "ILLXL  Number Format  1/*1,234*") ([string]$xl.StatusBar)
    Run "CycleNumberFormat"
    Check "Status: next press shows step 2"   ([string]$xl.StatusBar -like "ILLXL  Number Format  2/*") ([string]$xl.StatusBar)
    Run "ClearStatusTimed"                                              # an early timer must not wipe it
    Check "Status: early timer keeps message" ([string]$xl.StatusBar -like "ILLXL  Number Format  2/*") ([string]$xl.StatusBar)
    Run "ClearStatus"
    Run "AutoColorSelection"
    Check "${Def}: hardcode color" ($s1.Range("S1").Font.Color -eq (Hex $P.AutoColor.Hardcode)) $s1.Range("S1").Font.Color

    # Switch to a different preset: its hardcode color and first input style apply
    $Alt = if ($Def -eq 'Classic') { 'Investment Banking' } else { 'Classic' }; $A = Pre $Alt
    [void]$xl.Run($tag + "ApplyPreset", $Alt)
    Sel $s1 "S1"; Run "AutoColorSelection"
    Check "${Alt}: hardcode color" ($s1.Range("S1").Font.Color -eq (Hex $A.AutoColor.Hardcode)) $s1.Range("S1").Font.Color
    Sel $s1 "S2"; Run "CycleInputStyle"
    Check "${Alt}: input style 1 fill" ($s1.Range("S2").Interior.Color -eq (Hex (Get-Field (Get-List $A InputStyles)[0] 1))) $s1.Range("S2").Interior.Color
    Check "Active preset remembered in settings.ini" ((Get-Content "$root\settings.ini" -Raw) -match "ActivePreset=$Alt")

    # Every shipped preset loads clean (catches typos in the .ini files) and its
    # number cycle step 1 matches the file - Banker's keeps its en dash
    foreach ($pn in $Shipped) {
        [void]$xl.Run($tag + "ApplyPreset", $pn)
        Check "Shipped preset '$pn' loads with no warnings" ((RunV "SettingsWarnings") -eq '') (RunV "SettingsWarnings")
        $s1.Range("S5").NumberFormat = "General"; Sel $s1 "S5"; Run "CycleNumberFormat"
        Check "${pn}: number step 1 matches the file" ($s1.Range("S5").NumberFormat -eq (Get-List (Pre $pn) NumberFormats)[0]) $s1.Range("S5").NumberFormat
    }

    # A partial custom preset: its list replaces the default's, everything else falls back
    Set-Content "$pdir\Custom.ini" -Encoding utf8 -Value "[Info]`nName=Custom`n[NumberFormats]`n1=0.00`n2=0.000`n"
    [void]$xl.Run($tag + "ApplyPreset", "Custom")
    Sel $s1 "S3"; $seq = @(); 1..3 | ForEach-Object { Run "CycleNumberFormat"; $seq += $s1.Range("S3").NumberFormat }
    Check "Custom: 2-step cycle wraps" (($seq -join '|') -eq '0.00|0.000|0.00') ($seq -join '|')
    Sel $s1 "S1"; Run "AutoColorSelection"
    Check "Custom: missing sections fall back to $Def" ($s1.Range("S1").Font.Color -eq (Hex $P.AutoColor.Hardcode)) $s1.Range("S1").Font.Color

    # A broken preset: bad lines are skipped + reported, nothing crashes
    Set-Content "$pdir\Broken.ini" -Encoding utf8 -Value ("[Info]`nName=Broken`n[Fills]`n1=Bad | #GGGGGG`n2=Ok | #112233`n" +
        "[NumberFormats]`n1=0.0`"`n2=#,##0`n[Keys]`nCycleFill=Ctrl+Shift+Banana`nNotAMacro=Ctrl+Shift+J`nCycleFont=Ctrl+Shift+C`n")
    [void]$xl.Run($tag + "ApplyPreset", "Broken")
    $w = RunV "SettingsWarnings"
    Check "Broken: bad color reported"        ($w -match 'GGGGGG') $w
    Check "Broken: bad key reported"          ($w -match 'Banana') $w
    Check "Broken: unknown command reported"  ($w -match 'NotAMacro') $w
    Check "Broken: duplicate key reported"    ($w -match 'used by both') $w
    Sel $s1 "S4"; Run "CycleFill"
    Check "Broken: good fill still used"      ($s1.Range("S4").Interior.Color -eq 3351057) $s1.Range("S4").Interior.Color
    Sel $s1 "S4"; Run "CycleNumberFormat"
    Check "Broken: invalid number format skipped" ($s1.Range("S4").NumberFormat -eq '#,##0') $s1.Range("S4").NumberFormat

    [void]$xl.Run($tag + "ApplyPreset", $Def)

    # --- Modules not covered above: formulas, unit tags, borders ---------------
    $s1.Range("U1").Value2 = 100; $s1.Range("V1").Value2 = 110
    Sel $s1 "W1"; Run "InsertPercentChange"
    Check "PctChange: formula + preset % format" (($s1.Range("W1").Value2 -eq 0.1) -and ($s1.Range("W1").NumberFormat -eq (Get-List $P PercentFormats)[0])) "$($s1.Range('W1').Value2) / $($s1.Range('W1').NumberFormat)"
    $s1.Range("U3").Value2 = "Revenue"
    $tags = $P.UnitTags.Value.Split(',')
    Sel $s1 "U3"; Run "CycleUnitTag_Value_Uniform"; Run "CycleUnitTag_Value_Uniform"
    Check "UnitTag: cycles to tag 2 ($($tags[1]))" ($s1.Range("U3").Value2 -eq "Revenue $($tags[1])") $s1.Range("U3").Value2
    Check "Status: unit tag step shown"       (([string]$xl.StatusBar -like "ILLXL  Unit tag  2/*") -and ([string]$xl.StatusBar).EndsWith($tags[1])) ([string]$xl.StatusBar)
    Run "RemoveUnitTag"
    Check "UnitTag: removed" ($s1.Range("U3").Value2 -eq "Revenue") $s1.Range("U3").Value2
    Sel $s1 "U5"; Run "BorderBottom"
    $b1 = $s1.Range("U5").Borders(9).Weight; Run "BorderBottom"; $b2 = $s1.Range("U5").Borders(9).LineStyle; Run "BorderBottom"
    $b3 = $s1.Range("U5").Borders(9).Weight
    Check "Border cycle: thin > none > medium" (($b1 -eq 2) -and ($b2 -eq -4142) -and ($b3 -eq -4138)) "$b1 / $b2 / $b3"
    Check "Status: border step named"         ([string]$xl.StatusBar -like "ILLXL  * border  3/*medium") ([string]$xl.StatusBar)

    # --- Command catalog: one list ----------------------------------------------
    Check "Catalog: dispatch list = catalog"   ((RunV "DispatchCount") -eq (RunV "CatalogCount")) "dispatch $(RunV 'DispatchCount') vs catalog $(RunV 'CatalogCount')"
    Check "Catalog: unknown name not dispatched" (-not [bool]$xl.Run($tag + 'DispatchCmd', 'NoSuchCommand')) ''
    $defaults = python -I "$PSScriptRoot\..\tools\catalog.py" keys | ConvertFrom-Json
    $bad = @($defaults.PSObject.Properties | Where-Object { (RunV "DefaultKey" $_.Name) -ne $_.Value } | ForEach-Object Name)
    Check "Catalog: VBA default keys = build's reading ($(@($defaults.PSObject.Properties).Count))" ($bad.Count -eq 0) ($bad -join ', ')

    # --- Ribbon galleries (the logic behind each dropdown) ----------------------
    $nums = Get-List $P NumberFormats
    Check "Ribbon: number gallery lists every step" ((RunV "GalleryCount" "galNum") -eq $nums.Count) (RunV "GalleryCount" "galNum")
    $xl.Run($tag + "GalleryLabel", "galNum", 0) | ForEach-Object { $lbl = $_ }
    Check "Ribbon: number gallery shows a formatted sample" ($lbl -match '1,234,568') $lbl
    $s1.Range("Y1").Value2 = 1234567
    Sel $s1 "Y1"; [void]$xl.Run($tag + "GalleryPick", "galNum", 2)
    Check "Ribbon: pick applies step 3" ($s1.Range("Y1").NumberFormat -eq $nums[2]) $s1.Range("Y1").NumberFormat
    Run "CycleNumberFormat"
    Check "Ribbon: next key press continues at step 4" ($s1.Range("Y1").NumberFormat -eq $nums[3 % $nums.Count]) $s1.Range("Y1").NumberFormat
    Sel $s1 "Y3"; [void]$xl.Run($tag + "GalleryPick", "galInput", 1)
    Check "Ribbon: input style pick (style 2 fill)" ($s1.Range("Y3").Interior.Color -eq (Hex (Get-Field (Get-List $P InputStyles)[1] 1))) $s1.Range("Y3").Interior.Color
    Run "UndoLastAction"
    Check "Ribbon: gallery pick is undoable" ($s1.Range("Y3").Interior.ColorIndex -eq $NONE)
    Sel $s1 "Y5"; [void]$xl.Run($tag + "GalleryPick", "galTagValue", 2)
    Check "Ribbon: tag pick" ($s1.Range("Y5").Value2 -eq $tags[2]) $s1.Range("Y5").Value2
    $sw = $xl.Run($tag + "GallerySwatchFile", "galFill", 1)
    Check "Ribbon: color swatch drawn" ((Test-Path $sw) -and (Get-Item $sw).Length -gt 2000) $sw
    $sw2 = $xl.Run($tag + "GallerySwatchFile", "galFill", 0)
    Check "Ribbon: 'none' swatch drawn" ($sw2 -match '_none_') $sw2
    $plabels = 0..((RunV "GalleryCount" "galPreset") - 1) | ForEach-Object { $xl.Run($tag + "GalleryLabel", "galPreset", $_) }
    Check "Ribbon: preset gallery marks only the active one" ((@($plabels | Where-Object { $_ -match 'active' }).Count -eq 1) -and
        (@($plabels | Where-Object { $_ -match "^$([regex]::Escape($Def)).*active" }).Count -eq 1)) ($plabels -join ' | ')
    Check "Ribbon: tooltip shows the preset's key" ((RunV "ScreentipFor" "CycleNumberFormat") -match [regex]::Escape($P.Keys.CycleNumberFormat)) (RunV "ScreentipFor" "CycleNumberFormat")

    # --- Settings window: drive every page without showing it ------------------
    $uiRoot = "$root\ui"
    [void]$xl.Run($tag + "SetSettingsRoot", $uiRoot, $true); [void]$xl.Run($tag + "LoadSettings")
    Remove-Item "$uiRoot\presets\Investment Banking.ini"       # room for Duplicate
    $ui = RunV "SettingsUiSelfTest"
    Check "Settings window self-test" ($ui -eq '') $ui
    [void]$xl.Run($tag + "SetSettingsRoot", $root, $true); [void]$xl.Run($tag + "ApplyPreset", $Def)

    # --- Preset library: limit of 10, folder import, old-name migration --------
    $lib = Join-Path $PSScriptRoot '..\presets\library'
    $libFiles = @(Get-ChildItem $lib -Filter *.ini)
    Check "Library ships presets" ($libFiles.Count -ge 9) $libFiles.Count
    $impRoot = Join-Path $env:TEMP ("illxl_imp_" + [guid]::NewGuid().ToString('N').Substring(0, 8))
    [void]$xl.Run($tag + "SetSettingsRoot", $impRoot, $true); [void]$xl.Run($tag + "LoadSettings")
    $before = [int](RunV "PresetCount")
    $res = [string]($xl.Run($tag + "ImportFolderTest", $lib, $false))
    $cnt = [int]($res.Split('|')[0])
    Check "Folder import stops at the limit of 10" (([int](RunV "PresetCount")) -eq 10) ("count=" + (RunV "PresetCount") + " before=$before")
    Check "Folder import reports what it skipped" (($libFiles.Count + $before -gt 10) -eq ($res -match 'limit of 10')) $res
    Check "Importing the same folder again adds nothing" (([string]($xl.Run($tag + "ImportFolderTest", $lib, $false))).StartsWith('0|'))
    Remove-Item "$impRoot\presets\*.ini" -Force; [void]$xl.Run($tag + "LoadSettings")
    foreach ($lf in $libFiles) {                                   # every library preset loads cleanly
        $nm = [IO.Path]::GetFileNameWithoutExtension($lf.Name)
        Copy-Item $lf.FullName "$impRoot\presets\$nm.ini" -Force
        [void]$xl.Run($tag + "ApplyPreset", $nm)
        Check "Library '$nm' loads with no warnings" ((RunV "SettingsWarnings") -eq '' -and (RunV "ActivePresetName") -eq $nm) (RunV "SettingsWarnings")
        Remove-Item "$impRoot\presets\$nm.ini" -Force
    }
    $brandFiles = @(Get-ChildItem (Join-Path $lib 'brands') -Filter *.ini)
    Check "Brand presets ship" ($brandFiles.Count -ge 20) $brandFiles.Count
    foreach ($bf in $brandFiles) {                                 # every brand preset loads cleanly and its header is its first color
        $nm = [IO.Path]::GetFileNameWithoutExtension($bf.Name)
        Copy-Item $bf.FullName "$impRoot\presets\$nm.ini" -Force
        [void]$xl.Run($tag + "ApplyPreset", $nm)
        Check "Brand '$nm' loads with no warnings" ((RunV "SettingsWarnings") -eq '' -and (RunV "ActivePresetName") -eq $nm) (RunV "SettingsWarnings")
        Remove-Item "$impRoot\presets\$nm.ini" -Force
    }
    Remove-Item "$impRoot\presets\*.ini" -Force
    Set-Content "$impRoot\presets\Bruce Home.ini" "[Info]`nName=Bruce Home`n[InputStyles]`n1=Bruce Input | #FFF2CC | #0000FF | #000000" -Encoding UTF8
    Set-Content "$impRoot\settings.ini" "[General]`nActivePreset=Bruce Home" -Encoding UTF8
    [void]$xl.Run($tag + "LoadSettings")
    Check "Old 'Bruce Home' preset is renamed Classic" ((Test-Path "$impRoot\presets\Classic.ini") -and -not (Test-Path "$impRoot\presets\Bruce Home.ini") -and (RunV "ActivePresetName") -eq 'Classic') (RunV "ActivePresetName")
    Check "...and keeps its custom style under the new name" ((Get-Content "$impRoot\presets\Classic.ini" -Raw) -match 'Warm Input')
    Remove-Item $impRoot -Recurse -Force -EA SilentlyContinue
    [void]$xl.Run($tag + "SetSettingsRoot", $root, $true); [void]$xl.Run($tag + "ApplyPreset", $Def)

    Check "Back to ${Def}: no warnings" ((RunV "SettingsWarnings") -eq '') (RunV "SettingsWarnings")

    # =========================== COMMAND SEARCH ===============================
    function Top($q) { ([string](RunV "PaletteProbe" $q)).Split(',')[0] }
    Check "Search: 'sum bar' -> Sum Bar"            ((Top "sum bar") -eq "ApplySumBar") (RunV "PaletteProbe" "sum bar")
    Check "Search: 'cagr' -> Insert CAGR"           ((Top "cagr") -eq "InsertCAGR") (RunV "PaletteProbe" "cagr")
    Check "Search: 'perf' -> Performance Mode"      ((Top "perf") -eq "TogglePerformanceMode") (RunV "PaletteProbe" "perf")
    Check "Search: 'iferror' finds the wrap"        ((Top "iferror") -eq "ToggleIfError") (RunV "PaletteProbe" "iferror")
    Check "Search: two words both must match"       ((Top "border top") -eq "BorderTop") (RunV "PaletteProbe" "border top")
    Check "Search: no match -> empty"               ((RunV "PaletteProbe" "zzqx") -eq "") (RunV "PaletteProbe" "zzqx")
    Check "Search: never lists itself"              ((RunV "PaletteProbe" "command search") -notmatch 'ShowCommandPalette') (RunV "PaletteProbe" "command search")
    Check "Search: shows the preset's shortcut"     ((RunV "PaletteProbeKey" "cagr") -eq $P.Keys.InsertCAGR) (RunV "PaletteProbeKey" "cagr")
    [void]$xl.Run($tag + "RememberCommand", "ApplySumBar"); [void]$xl.Run($tag + "RememberCommand", "InsertCAGR")
    Check "Search: recent first, newest on top"     ((RunV "PaletteProbe" "") -like "InsertCAGR,ApplySumBar,*") (RunV "PaletteProbe" "")
    Check "Search: recent kept in settings.ini"     ((Get-Content "$root\settings.ini" -Raw) -match 'Recent=InsertCAGR,ApplySumBar')
    [void]$xl.Run($tag + "RunCmd", "ShowCommandPalette")
    Check "Search: window opens without error"      ((RunV "UiLastError") -eq "") (RunV "UiLastError")
    Check "Search: $($P.Keys.ShowCommandPalette) bound" ((RunV "ScreentipFor" "ShowCommandPalette") -match [regex]::Escape($P.Keys.ShowCommandPalette)) (RunV "ScreentipFor" "ShowCommandPalette")

    # =========================== USAGE LOG ====================================
    $ulog = "$root\usage.csv"; Remove-Item $ulog -EA SilentlyContinue
    function Cmd($c) { [void]$xl.Run($tag + "RunCmd", $c) }
    $s1.Range("AA1").Value2 = 1234
    Sel $s1 "AA1"; Cmd "CycleNumberFormat"; Cmd "CycleNumberFormat"; Cmd "UndoLastAction"
    [void]$xl.Run($tag + "UiAnswer", "cancel"); Sel $s1 "AA3"; Cmd "InsertCAGR"
    Cmd "NoSuchCommand"
    $u = @(Import-Csv $ulog)
    Check "Usage: one row per command"             ($u.Count -eq 5) ($u | Out-String)
    Check "Usage: columns"                         (((Get-Content $ulog -TotalCount 1) -eq 'timestamp,command,step,cells,ms,popups,first_popup,via,detail,error'))
    Check "Usage: cycle step recorded"             (($u[0].step -like '1/*') -and ($u[1].step -like '2/*')) "$($u[0].step) / $($u[1].step)"
    Check "Usage: cells + detail recorded"         (($u[0].cells -eq '1') -and ($u[0].detail -ne '')) "$($u[0].cells) / $($u[0].detail)"
    Check "Usage: dialog counted with its text"    (($u[3].command -eq 'InsertCAGR') -and ($u[3].popups -eq '1') -and ($u[3].first_popup -like '*BEGINNING*')) ($u[3] | Out-String)
    Check "Usage: error recorded"                  ($u[4].error -like '*not an ILLXL command*') $u[4].error
    $rep = & python -I "$PSScriptRoot\..\tools\usage-report.py" $ulog | Out-String
    Check "Usage report: undo after a cycle counted" ($rep -match 'CycleNumberFormat\s+2\s+1\s') $rep
    [void]$xl.Run($tag + "SetAppSetting", "General", "UsageLog", "0")
    Cmd "CycleNumberFormat"
    Check "Usage: UsageLog=0 turns it off"         (@(Import-Csv $ulog).Count -eq 5)
    [void]$xl.Run($tag + "SetAppSetting", "General", "UsageLog", "1")
    Check "Usage: no hidden log sheet in the add-in" (@($ai.Worksheets | Where-Object Name -eq 'AddInLog').Count -eq 0)

    # =========================== MERGED CELLS =================================
    $hl = Hex $P.MergedCells.Highlight
    $m = $wb.Worksheets.Add(); $m.Name = "Merged"
    $m.Range("B2").Value2 = "Header"; $m.Range("B2:D2").Merge(); $m.Range("B2").HorizontalAlignment = -4108   # one row, centered
    $m.Range("B4").Value2 = [double]5; $m.Range("B4:C6").Merge()                                               # several rows
    $m.Range("F2").Value2 = "Left"; $m.Range("F2:G2").Merge(); $m.Range("F2").HorizontalAlignment = -4131
    $m.Range("F2:G2").Interior.Color = 255                                                                    # red fill
    $m.Range("F4:G4").Merge(); $m.Range("F4:G4").Interior.Color = $hl                                         # already the highlight color
    $s2.Range("H1:I1").Merge()                                                                                # another sheet
    Sel $m "A1"; Cmd "FindMergedCells"
    Check "Merged: every area highlighted"        ((($m.Range("B2").Interior.Color -eq $hl) -and ($m.Range("C5").Interior.Color -eq $hl) -and ($m.Range("G2").Interior.Color -eq $hl)))
    Check "Merged: same-color area gets a stripe" ($m.Range("F4").Interior.Pattern -ne 1) $m.Range("F4").Interior.Pattern
    Check "Merged: all four selected"             ($xl.Selection.Areas.Count -eq 4) $xl.Selection.Address(0, 0)
    Check "Merged: status counts this + other sheets" ([string]$xl.StatusBar -like "*Merged cells: 4 on Merged*Also: $($s2.Name) 1*") ([string]$xl.StatusBar)
    Cmd "FindMergedCells"
    Check "Merged: 2nd press puts the fills back" (($m.Range("B2").Interior.ColorIndex -eq $NONE) -and ($m.Range("F2").Interior.Color -eq 255) -and
                                                   ($m.Range("F4").Interior.Color -eq $hl) -and ($m.Range("F4").Interior.Pattern -eq 1))
    Sel $m "A1"; Cmd "FixMergedCells"
    Check "Merged: Fix with nothing highlighted or selected = no change" ($m.Range("B2").MergeCells) ([string]$xl.StatusBar)
    Cmd "FindMergedCells"; Cmd "FixMergedCells"
    Check "Merged: none left on the sheet"        ($m.UsedRange.MergeCells -eq $false)
    Check "Merged: values kept in the top-left"   (($m.Range("B2").Value2 -eq "Header") -and ($m.Range("B4").Value2 -eq 5) -and ($m.Range("F2").Value2 -eq "Left"))
    Check "Merged: centered one-row -> Center Across Selection" (($m.Range("B2:D2").HorizontalAlignment -eq 7)) $m.Range("B2:D2").HorizontalAlignment
    Check "Merged: left-aligned one-row stays left" ($m.Range("F2").HorizontalAlignment -eq -4131) $m.Range("F2").HorizontalAlignment
    Check "Merged: multi-row area listed"         ([string]$xl.StatusBar -like "*Multi-row*B4:C6*") ([string]$xl.StatusBar)
    Check "Merged: real fills back, not the highlight" (($m.Range("B2").Interior.ColorIndex -eq $NONE) -and ($m.Range("G2").Interior.Color -eq 255))
    Check "Merged: other sheet untouched"         ($s2.Range("H1").MergeCells)
    $fixed = Join-Path $env:TEMP ("illxl_merged_" + [guid]::NewGuid().ToString('N').Substring(0, 6) + ".xlsx")
    $wb.SaveCopyAs($fixed)
    $py = & python -I -c "import openpyxl,sys; wb=openpyxl.load_workbook(sys.argv[1]); print(len(wb['Merged'].merged_cells.ranges), wb['Merged']['B2'].alignment.horizontal)" $fixed
    Check "Merged: saved file (openpyxl) has no merges, centerContinuous" ($py -eq "0 centerContinuous") $py
    Remove-Item $fixed -EA SilentlyContinue
    Run "UndoLastAction"
    Check "Merged: Ctrl+Z merges them again"       (($m.Range("B2").MergeArea.Address(0, 0) -eq "B2:D2") -and ($m.Range("B4").MergeArea.Address(0, 0) -eq "B4:C6"))
    Check "Merged: Ctrl+Z keeps values + fills"    (($m.Range("B2").Value2 -eq "Header") -and ($m.Range("F2").Interior.Color -eq 255))
    $m.Protect(); Sel $m "A1"; Cmd "FindMergedCells"
    Check "Merged: protected sheet - found, not recolored" (([string]$xl.StatusBar -like "*protected*") -and ($m.Range("B2").Interior.ColorIndex -eq $NONE)) ([string]$xl.StatusBar)
    Cmd "FixMergedCells"
    Check "Merged: protected sheet - Fix refuses, nothing changes" ($m.Range("B2").MergeCells -and ((RunV "UiLastError") -eq "")) ([string]$xl.StatusBar)
    $m.Unprotect()

    # =========================== CLEAN UP NAMES ===============================
    $nm = $wb.Worksheets.Add(); $nm.Name = "Nm"
    function AddName($n, $r, $vis = $true) { [void]$wb.Names.Add($n, $r, $vis) }
    function HasName($n) { try { [void]$wb.Names.Item($n); $true } catch { $false } }
    AddName "UsedCell" "=Nm!`$A`$1";   $nm.Range("B1").Formula = "=UsedCell*2"
    AddName "ChainMid" "=Nm!`$A`$3";   AddName "ChainTop" "=ChainMid*1"; $nm.Range("B2").Formula = "=ChainTop"
    AddName "DeadMid"  "=Nm!`$A`$4";   AddName "DeadTop" "=DeadMid*1"
    AddName "InCF"     "=Nm!`$A`$5";   [void]$nm.Range("C1:C3").FormatConditions.Add(2, 0, "=InCF>0")
    AddName "InDV"     "=Nm!`$A`$6:`$A`$7"; $nm.Range("D1").Validation.Add(3, 1, 1, "=InDV")
    AddName "InString" "=Nm!`$A`$8";   $nm.Range("B3").Formula = '="InString"&"x"'
    AddName "BrokenOne" "=#REF!*2"
    AddName "BrokenUsed" "=#REF!";      $nm.Range("B4").Formula = "=IFERROR(BrokenUsed,0)"
    AddName "ExtOne" "='C:\nowhere\[Other.xlsx]Sheet1'!`$A`$1"
    AddName "HiddenOne" "=Nm!`$A`$9" $false
    AddName "Plain" "=Nm!`$A`$10"
    [void]$nm.Names.Add("Local", "=Nm!`$A`$11"); [void]$s2.Names.Add("Local", "=Nm!`$A`$12")
    $nm.Range("B5").Formula = "=Local"
    $nm.PageSetup.PrintArea = "`$A`$1:`$B`$2"
    $before = $wb.Names.Count

    [void]$xl.Run($tag + "UiAnswer", "cancel"); Sel $nm "A1"; Cmd "CleanUpNames"
    $rep = $wb.Worksheets.Item("ILLXL Names")
    function RepStatus($n) { $c = $rep.Columns(1).Find($n, [Type]::Missing, -4163, 1); if ($c) { [string]$c.Offset(0, 2).Value2 } else { '' } }
    Check "Names: Cancel deletes nothing"            ($wb.Names.Count -eq $before + 1) "$($wb.Names.Count) vs $before"
    Check "Names: list has every name"               ([int]$rep.Range("A5").End(-4121).Row - 4 -eq $before) $rep.Range("A5").End(-4121).Row
    Check "Names: used in a cell"                    ((RepStatus "UsedCell") -eq "In use") (RepStatus "UsedCell")
    Check "Names: used through another used name"    ((RepStatus "ChainMid") -eq "In use")
    Check "Names: chain of unused names is unused"   (((RepStatus "DeadTop") -eq "Unused") -and ((RepStatus "DeadMid") -eq "Unused"))
    Check "Names: used in conditional format"        ((RepStatus "InCF") -eq "In use")
    Check "Names: used in data validation"           ((RepStatus "InDV") -eq "In use")
    Check "Names: text in quotes isn't a use"        ((RepStatus "InString") -eq "Unused")
    Check "Names: broken + unused"                   ((RepStatus "BrokenOne") -eq "Unused - broken (#REF!)")
    Check "Names: broken but used is kept"           ((RepStatus "BrokenUsed") -eq "In use - broken (#REF!)")
    Check "Names: external link"                     ((RepStatus "ExtOne") -eq "Unused - external link") (RepStatus "ExtOne")
    Check "Names: hidden"                            ((RepStatus "HiddenOne") -eq "Unused - hidden")
    Check "Names: Print_Area is built-in"            ((RepStatus "Print_Area") -eq "Excel built-in (kept)")
    Check "Names: first-use place recorded"          ([string]$rep.Columns(1).Find("UsedCell").Offset(0, 5).Value2 -eq "Nm!B1")
    Check "Names: 7 found in use"                    ((RunV "NamesUsedCount") -eq 7) (RunV "NamesUsedCount")

    [void]$xl.Run($tag + "UiAnswer", 7); Cmd "CleanUpNames"           # No = broken + external only
    Check "Names: No deletes broken + external"      (-not (HasName "BrokenOne") -and -not (HasName "ExtOne"))
    Check "Names: No keeps the other unused"         ((HasName "Plain") -and (HasName "HiddenOne") -and (HasName "DeadTop"))
    [void]$xl.Run($tag + "UiAnswer", 6); Cmd "CleanUpNames"           # Yes = every unused name
    Check "Names: Yes deletes every unused name"     (-not ((HasName "Plain") -or (HasName "HiddenOne") -or (HasName "DeadTop") -or (HasName "DeadMid") -or (HasName "InString") -or (HasName "$($s2.Name)!Local")))
    Check "Names: names in use survive"              ((HasName "UsedCell") -and (HasName "ChainTop") -and (HasName "ChainMid") -and (HasName "InCF") -and (HasName "InDV") -and (HasName "BrokenUsed") -and (HasName "Nm!Local") -and (HasName "Nm!Print_Area"))
    $rep = $wb.Worksheets.Item("ILLXL Names")
    Check "Names: Result column says Deleted"        ([string]$rep.Range("G5").Value2 -eq "Deleted") $rep.Range("G5").Value2
    Check "Names: formulas still work"               (($nm.Range("B1").Text -ne "#NAME?") -and ($nm.Range("B5").Text -ne "#NAME?"))
    Check "Names: status bar reports"                ([string]$xl.StatusBar -like "*Names: deleted*") ([string]$xl.StatusBar)
    $xl.DisplayAlerts = $false; $rep.Delete()

    # big workbooks run in their own Excel (tests\names-big.ps1), like real use
    foreach ($line in (pwsh -NoProfile -File "$PSScriptRoot\names-big.ps1" -AddIn $AddIn 2>&1)) {
        $line = [string]$line; $line
        if ($line -like "PASS *") { $script:pass++ } elseif ($line -like "FAIL *" -or $line -like "ERROR*") { $script:fail++ }
    }

    # =========================== SHEET HELPERS ================================
    $h1 = $wb.Worksheets.Add(); $h1.Name = "Help1"
    $h2 = $wb.Worksheets.Add(); $h2.Name = "Help2"; $h3 = $wb.Worksheets.Add(); $h3.Name = "Help3"
    $h1.Range("A1:A10").Value2 = 1
    $h1.Range("3:5").EntireRow.Hidden = $true; $h1.Range("C:D").EntireColumn.Hidden = $true
    $h2.Visible = 0; $h3.Visible = 2                                     # hidden, very hidden
    Sel $h1 "A1"; Cmd "UnhideAll"
    Check "Unhide: sheets visible (very hidden too)"  (($h2.Visible -eq -1) -and ($h3.Visible -eq -1)) "$($h2.Visible) $($h3.Visible)"
    Check "Unhide: rows + columns visible"            ((-not $h1.Range("A4").EntireRow.Hidden) -and (-not $h1.Range("C1").EntireColumn.Hidden))
    Check "Unhide: status counts"                     ([string]$xl.StatusBar -like "*Unhide All: 2 sheets (1 very hidden), 3 rows, 2 columns on 1 sheet*") ([string]$xl.StatusBar)
    Cmd "UnhideAll"
    Check "Unhide: again = nothing hidden"            ([string]$xl.StatusBar -like "*nothing hidden*") ([string]$xl.StatusBar)
    $h1.Range("A12").Value2 = "x"; [void]$h1.Range("A1:A12").AutoFilter(1, "x")
    Cmd "UnhideAll"
    Check "Unhide: filter cleared, rows back"         ((-not $h1.FilterMode) -and (-not $h1.Range("A2").EntireRow.Hidden)) ([string]$xl.StatusBar)
    $h1.AutoFilterMode = $false

    Sel $h1 "A1"; $xl.ActiveWindow.DisplayGridlines = $true; Cmd "ToggleGridlinesAll"
    $views = @($xl.ActiveWindow.SheetViews | Where-Object { $_.Sheet.Type -eq -4167 })
    Check "Gridlines: off on every sheet"             (@($views | Where-Object { $_.DisplayGridlines }).Count -eq 0)
    Cmd "ToggleGridlinesAll"
    Check "Gridlines: second press turns them on"     (@($views | Where-Object { -not $_.DisplayGridlines }).Count -eq 0)

    Sel $h1 "B2:C3"; Cmd "CopyCellAddress"
    Check "Copy address: book + sheet + range"        ((RunV "LastCopiedAddress") -eq $h1.Range("B2:C3").Address($false, $false, 1, $true)) (RunV "LastCopiedAddress")
    Check "Copy address: looks like [Book]Help1!B2:C3" ((RunV "LastCopiedAddress") -eq "[$($wb.Name)]Help1!B2:C3") (RunV "LastCopiedAddress")


    # =========================== DISTINCT FORMULAS ============================
    $d = $wb.Worksheets.Add(); $d.Name = "Dist"
    $d.Range("A2:A4").Value2 = [double]1
    $d.Range("B2:F2").Formula = "=A2*2"                  # one pattern, 5 cells
    $d.Range("B3:E3").Formula = "=A3+1"                  # one pattern, 4 cells
    $d.Range("F3").Formula = "=E3*1.05"                  # breaks the row, typed-in number
    Sel $d "A1"; Cmd "DistinctFormulas"
    $fr = $wb.Worksheets.Item("ILLXL Formulas")
    $rows = @(5..($fr.Range("A5").End(-4121).Row) | Where-Object { $fr.Cells($_, 1).Value2 -eq "Dist" })
    function DRow($first) { foreach ($r in $rows) { if ($fr.Cells($r, 2).Text -eq $first) { return $r } }; 0 }
    Check "Distinct: 3 patterns on the sheet"        ($rows.Count -eq 3) $rows.Count
    Check "Distinct: copied-across counted once (5 cells)" ($fr.Cells((DRow "B2"), 3).Value2 -eq 5) $fr.Cells((DRow "B2"), 3).Value2
    Check "Distinct: where lists the cells"          ($fr.Cells((DRow "B3"), 6).Value2 -eq "B3, C3, D3, E3") $fr.Cells((DRow "B3"), 6).Value2
    Check "Distinct: odd one flagged"                ($fr.Cells((DRow "F3"), 4).Value2 -eq "Used once, Typed-in number") $fr.Cells((DRow "F3"), 4).Value2
    Check "Distinct: formula shown"                  ($fr.Cells((DRow "F3"), 5).Value2 -eq "=E3*1.05") $fr.Cells((DRow "F3"), 5).Value2
    Check "Distinct: first cell links to it"         ($fr.Cells((DRow "B2"), 2).Formula -like "=HYPERLINK(`"#'Dist'!B2`"*") $fr.Cells((DRow "B2"), 2).Formula
    Check "Distinct: in reading order"               (((DRow "B2") -lt (DRow "B3")) -and ((DRow "B3") -lt (DRow "F3")))
    Check "Distinct: status bar summary"             ([string]$xl.StatusBar -like "*Distinct formulas: * formulas = * patterns*") ([string]$xl.StatusBar)
    $xl.DisplayAlerts = $false; $fr.Delete()

    # =========================== PREPARE TO SHARE =============================
    $pdir = Join-Path $env:TEMP ("illxl_share_" + [guid]::NewGuid().ToString('N').Substring(0, 6)); [void](New-Item -ItemType Directory $pdir)
    $sw = $xl.Workbooks.Add(); while ($sw.Worksheets.Count -lt 3) { [void]$sw.Worksheets.Add() }
    $sa = $sw.Worksheets(1); $sa.Name = "Model"; $sw.Worksheets(2).Name = "Back"; $sw.Worksheets(3).Name = "Secret"
    $sa.Range("A1").Value2 = [double]10; $sa.Range("B1").Formula = "=A1*3"; $sa.Range("C1").Formula = "=1/0"
    $sa.Range("D1").NumberFormat = "@"; $sa.Range("D1").Value2 = "1/2"
    [void]$sa.Range("A1").AddComment("check this"); $sw.Worksheets(3).Visible = 0
    $sw.SaveAs((Join-Path $pdir "Share Test.xlsx"), 51); $sw.Activate(); Sel $sa "E5"
    foreach ($v in $xl.ActiveWindow.SheetViews) { if ($v.Sheet.Type -eq -4167) { $v.DisplayGridlines = $true } }
    [void]$xl.Run($tag + "UiTestMode", $true); [void]$xl.Run($tag + "UiAnswer", "cancel"); Cmd "PrepareToShare"
    $shown = RunV "UiShown"
    Check "Share: Cancel changes nothing"            (($sa.Comments.Count -eq 1) -and $xl.ActiveWindow.DisplayGridlines)
    Check "Share: lists hidden sheet + error cell"   (($shown -like "*hidden sheet: Secret*") -and ($shown -like "*1 error cell*Model!C1*")) $shown
    Check "Share: says what it will change"          (($shown -like "*Gridlines off on 3 sheets*") -and ($shown -like "*Delete 1 comment / note*")) $shown
    [void]$xl.Run($tag + "UiAnswer", 7); Cmd "PrepareToShare"          # No = do it + values-only copy
    Check "Share: comment deleted"                   ($sa.Comments.Count -eq 0)
    Check "Share: gridlines off everywhere"          (@($xl.ActiveWindow.SheetViews | Where-Object { $_.Sheet.Type -eq -4167 -and $_.DisplayGridlines }).Count -eq 0)
    Check "Share: personal info removed on save"     ($sw.RemovePersonalInformation)
    Check "Share: back to A1"                        ($xl.ActiveSheet.Name -eq "Model" -and $xl.ActiveCell.Address(0, 0) -eq "A1") "$($xl.ActiveSheet.Name)!$($xl.ActiveCell.Address(0,0))"
    Check "Share: hidden sheet left hidden"          ($sw.Worksheets("Secret").Visible -eq 0)
    $vpath = Join-Path $pdir "Share Test - values.xlsx"
    Check "Share: values-only copy saved"            (Test-Path $vpath) ([string]$xl.StatusBar)
    if (Test-Path $vpath) {
        $vw = $xl.Workbooks.Open($vpath); $vs = $vw.Worksheets("Model")
        Check "Share: copy has values, no formulas"  (($vs.Range("B1").Value2 -eq 30) -and (-not $vs.Range("B1").HasFormula) -and (-not $vs.Range("C1").HasFormula)) $vs.Range("B1").Formula
        Check "Share: copy keeps text as text"       ($vs.Range("D1").Value2 -eq "1/2") $vs.Range("D1").Value2
        $vw.Close($false)
    }
    Check "Share: original keeps its formulas"       ($sa.Range("B1").HasFormula)
    $sw.Close($false); Remove-Item $pdir -Recurse -Force -EA SilentlyContinue
    $wb.Activate()

    # ===================== TRACE PRECEDENTS / DEPENDENTS ======================
    $tdir = Join-Path $env:TEMP ("illxl_trace_" + [guid]::NewGuid().ToString('N').Substring(0, 6)); [void](New-Item -ItemType Directory $tdir)
    $te = $xl.Workbooks.Add(); $te.Worksheets(1).Name = "Data"; $te.Worksheets(1).Range("A1").Value2 = [double]42
    $te.SaveAs((Join-Path $tdir "TraceExt.xlsx"), 51); $te.Close($false)
    $tw = $xl.Workbooks.Add(); while ($tw.Worksheets.Count -lt 4) { [void]$tw.Worksheets.Add() }
    $tm = $tw.Worksheets(1); $tm.Name = "Model"; $ti = $tw.Worksheets(2); $ti.Name = "Inputs"
    $td = $tw.Worksheets(3); $td.Name = "My Data"; $th = $tw.Worksheets(4); $th.Name = "Hidden"
    $ti.Range("C5").Value2 = [double]0.05; $ti.Range("A1").Value2 = "x"; $ti.Range("B1").Value2 = [double]7
    [void]$tw.Names.Add("Growth", "=Inputs!`$C`$5"); [void]$tw.Names.Add("TaxRate", "=0.25")
    $td.Range("A1").Value2 = "Amount"; $td.Range("A2").Value2 = [double]10; $td.Range("A3").Value2 = [double]20; $td.Range("B1").Value2 = "Double"
    $tlo = $td.ListObjects.Add(1, $td.Range("A1:B3"), $null, 1); $tlo.Name = "Sales"
    $td.Range("B2").Formula = "=[@Amount]*2"
    $th.Range("A1").Value2 = [double]9; $th.Visible = 0
    $tm.Range("B2").Value2 = [double]1000
    $tf = [ordered]@{
        C2 = '=B2*(1+Growth)';                    D2 = "=C2*(1+Inputs!`$C`$5)+'My Data'!A2"
        E2 = '=SUM(B2:D2)*TaxRate';               F2 = '=IFERROR(VLOOKUP("B2",Inputs!A1:B9,2,FALSE),0)'
        G2 = '=SUM(Sales[Amount])';               H2 = '=Hidden!A1'
        I2 = '=LET(x,B2*2,x+1)';                  K2 = '=SUM(B2:INDEX(D2:D2,1))'
        M2 = "='$tdir\[TraceExt.xlsx]Data'!`$A`$1*2"
    }
    foreach ($k in $tf.Keys) { $tm.Range($k).Formula = $tf[$k] }
    $tw.Activate(); $tm.Activate(); [void]$xl.Run($tag + "UiTestMode", $true)   # fresh dialog log
    function TP($sh, $a, $d) { [string]$xl.Run($tag + "TraceProbe", $sh, $a, $d) }
    Check "Trace: name shows where it points"        ((TP "Model" "C2" $false) -eq "B2 = 1000 ; Growth  (Inputs!C5) = 0.05") (TP "Model" "C2" $false)
    Check "Trace: other sheets, quoted sheet names"  ((TP "Model" "D2" $false) -eq "C2 = 1050 ; Inputs!C5 = 0.05 ; 'My Data'!A2 = 10") (TP "Model" "D2" $false)
    Check "Trace: range summed, name constant"       ((TP "Model" "E2" $false) -eq "B2:D2 = 3 cells, sum 3,162.5 ; TaxRate = 0.25") (TP "Model" "E2" $false)
    Check "Trace: text in quotes is not a reference" ((TP "Model" "F2" $false) -eq "Inputs!A1:B9 = 18 cells, sum 7") (TP "Model" "F2" $false)
    Check "Trace: table column"                      ((TP "Model" "G2" $false) -like "Sales``[Amount``]  ('My Data'!A2:A3) = 2 cells, sum 30") (TP "Model" "G2" $false)
    Check "Trace: table this-row"                    ((TP "My Data" "B2" $false) -like "``[@Amount``]  (A2) = 10") (TP "My Data" "B2" $false)
    Check "Trace: hidden sheet"                      ((TP "Model" "H2" $false) -eq "Hidden!A1 = 9") (TP "Model" "H2" $false)
    Check "Trace: LET variables skipped"             ((TP "Model" "I2" $false) -eq "B2 = 1000") (TP "Model" "I2" $false)
    Check "Trace: A1:INDEX(...) keeps A1"            ((TP "Model" "K2" $false) -eq "B2 = 1000 ; D2 = 1112.5") (TP "Model" "K2" $false)
    Check "Trace: closed file value read from disk"  ((TP "Model" "M2" $false) -like "*TraceExt.xlsx``]Data'!`$A`$1 = 42") (TP "Model" "M2" $false)
    Check "Trace: dependents on the same sheet"      ((TP "Model" "B2" $true) -eq "C2 = 1050 ; E2 = 790.625 ; I2 = 2001 ; K2 = 3162.5") (TP "Model" "B2" $true)
    Check "Trace: dependents via a name + direct"    ((TP "Inputs" "C5" $true) -eq "Model!C2 = 1050 ; Model!D2 = 1112.5") (TP "Inputs" "C5" $true)
    Check "Trace: dependents, this sheet first (+table)" ((TP "My Data" "A2" $true) -eq "B2 = 20 ; Model!D2 = 1112.5 ; Model!G2 = 30") (TP "My Data" "A2" $true)
    Check "Trace: dependents from a hidden sheet"    ((TP "Hidden" "A1" $true) -eq "Model!H2 = 9") (TP "Hidden" "A1" $true)
    $ti.Protect()                                     # Excel won't draw arrows here: reads the formulas instead
    Check "Trace: dependents on a protected sheet"   ((TP "Inputs" "C5" $true) -eq "Model!C2 = 1050 ; Model!D2 = 1112.5") (TP "Inputs" "C5" $true)
    $ti.Unprotect()
    Check "Trace: selection put back after arrows"   ("$($xl.ActiveSheet.Name)!$($xl.ActiveCell.Address(0,0))" -eq "Model!A1") "$($xl.ActiveSheet.Name)!$($xl.ActiveCell.Address(0,0))"
    function TF($a, $keys) { [string]$xl.Run($tag + "TraceFormProbe", "Model", $a, $false, $keys) }
    $s = TF "D2" "down"
    Check "Trace window: Down jumps the sheet there" ($s -like "Precedents of D2   (3) |  | Inputs!C5 | Inputs!C5 | esc*") $s
    $s = TF "D2" "down,esc"
    Check "Trace window: Esc goes back to the start" ("$($xl.ActiveSheet.Name)!$($xl.ActiveCell.Address(0,0))" -eq "Model!D2") "$($xl.ActiveSheet.Name)!$($xl.ActiveCell.Address(0,0))"
    $s = TF "D2" "down,enter"
    Check "Trace window: Enter stays there"          ("$($xl.ActiveSheet.Name)!$($xl.ActiveCell.Address(0,0))" -eq "Inputs!C5") "$($xl.ActiveSheet.Name)!$($xl.ActiveCell.Address(0,0))"
    $s = TF "C2" "down,right"
    Check "Trace window: Right on an input says so"  ($s -like "*C5 is an input*") $s
    $s = TF "D2" "right"
    Check "Trace window: Right traces into C2"       ($s -like "Precedents of C2   (2) | D2  >  C2 | B2 | Model!B2*") $s
    $s = TF "D2" "right,left"
    Check "Trace window: Left comes back out"        ($s -like "Precedents of D2   (3) |  | C2 |*") $s
    $s = TF "D2" "tab"
    Check "Trace window: Tab shows dependents"       ($s -like "Dependents of D2   (2) |  | E2 |*") $s
    $s = TF "E2" "right"
    Check "Trace window: Right on a range lists its cells" ($s -like "Cells in B2:D2   (3) | E2  >  B2:D2 | B2 |*") $s
    $s = TF "E2" "filter:tax"
    Check "Trace window: typing filters"             ($s -like "Precedents of E2   (2) |  | TaxRate |*name holding a value*") $s
    Sel $tm "B2"; Cmd "TracePrecedents"
    Check "Trace: input -> status bar, no window"    ([string]$xl.StatusBar -like "*B2 has no formula*") ([string]$xl.StatusBar)
    Sel $tm "D2"; Cmd "TracePrecedents"
    Check "Trace: command lists the precedents"      ((RunV "LastTraceText") -eq "C2 = 1050 ; Inputs!C5 = 0.05 ; 'My Data'!A2 = 10") (RunV "LastTraceText")
    Sel $tm "Z99"; Cmd "TraceDependents"
    Check "Trace: unused cell -> status bar"         ([string]$xl.StatusBar -like "*nothing in this workbook uses Z99*") ([string]$xl.StatusBar)
    Check "Trace: no error, no dialog"               (((RunV "UiLastError") -eq "") -and ((RunV "UiShown") -eq "")) "$(RunV 'UiLastError') $(RunV 'UiShown')"
    $tw.Close($false); Remove-Item $tdir -Recurse -Force -EA SilentlyContinue
    $wb.Activate()

    # ============ % CHANGE / GROWTH: the layouts found in real models ============
    $pc = $wb.Worksheets.Add(); $pc.Name = "Pct"
    function F($a) { $pc.Range($a).Formula }
    function V($a) { [math]::Round([double]$pc.Range($a).Value2, 6) }
    # Forecast | Budget | delta | %   (same year: base = Budget, the column next to the delta)
    $pc.Range("B3:E3").Value2 = [object[]]@('Forecast', 'Budget', 'Var', '%'); $pc.Range("B4:C4").Value2 = [object[]]@([double]2025, [double]2025)
    $pc.Range("B6").Value2 = [double]110; $pc.Range("C6").Value2 = [double]100; $pc.Range("D6").Formula = "=B6-C6"   # revenue-style delta
    $pc.Range("B7").Value2 = [double]90;  $pc.Range("C7").Value2 = [double]100; $pc.Range("D7").Formula = "=C7-B7"   # cost-style delta
    Sel $pc "E6:E7"; Cmd "InsertPercentChange"
    Check "Pct: Forecast vs Budget block -> base Budget"  ((F "E6") -eq "=IFERROR((B6-C6)/ABS(C6),0)") (F "E6")
    Check "Pct: cost-style delta, same base, same sign"   (((F "E7") -eq "=IFERROR((B7-C7)/ABS(C7),0)") -and ((V "E7") -eq -0.1)) (F "E7")
    # 2024 | 2025 | delta | %   (years differ: base = the earlier year)
    $pc.Range("G4:H4").Value2 = [object[]]@([double]2024, [double]2025)
    $pc.Range("G6").Value2 = [double]100; $pc.Range("H6").Value2 = [double]120; $pc.Range("I6").Formula = "=H6-G6"
    Sel $pc "J6"; Cmd "InsertPercentChange"
    Check "Pct: YoY block -> base = earlier year"          (((F "J6") -eq "=IFERROR((H6-G6)/ABS(G6),0)") -and ((V "J6") -eq 0.2)) (F "J6")
    # data | spacer column | data | %
    $pc.Range("L6").Value2 = [double]100; $pc.Range("N6").Value2 = [double]150
    Sel $pc "O6"; Cmd "InsertPercentChange"
    Check "Pct: skips an empty spacer column"              ((F "O6") -eq "=IFERROR((N6-L6)/ABS(L6),0)") (F "O6")
    # data | label column | data | %
    $pc.Range("Q6").Value2 = [double]100; $pc.Range("R3").Value2 = "note"; $pc.Range("R6").Value2 = "see memo"; $pc.Range("S6").Value2 = [double]130
    Sel $pc "T6"; Cmd "InsertPercentChange"
    Check "Pct: skips a text-only label column"            (((F "T6") -eq "=IFERROR((S6-Q6)/ABS(Q6),0)") -and ((V "T6") -eq 0.3)) (F "T6")
    # data | hidden data | data | %
    $pc.Range("V6").Value2 = [double]100; $pc.Range("W6").Value2 = [double]999; $pc.Range("X6").Value2 = [double]105; $pc.Columns("W").Hidden = $true
    Sel $pc "Y6"; Cmd "InsertPercentChange"
    Check "Pct: skips a hidden column"                     ((F "Y6") -eq "=IFERROR((X6-V6)/ABS(V6),0)") (F "Y6")
    # plain adjacent columns still work as before (most hand-built % in the models)
    $pc.Range("AA6").Value2 = [double]100; $pc.Range("AB6").Value2 = [double]110
    Sel $pc "AC6"; Cmd "InsertPercentChange"
    Check "Pct: adjacent columns unchanged"                ((F "AC6") -eq "=IFERROR((AB6-AA6)/ABS(AA6),0)") (F "AC6")
    # growth: base skips the spacer, a selected run still chains
    $pc.Range("AE6").Value2 = [double]100
    [void]$xl.Run($tag + "UiAnswer", 0.1); Sel $pc "AG6:AH6"; Cmd "ApplyGrowthRate"
    Check "Growth: skips a spacer column for the base"     (((F "AG6") -eq "=AE6*(1+0.1)") -and ((F "AH6") -eq "=AG6*(1+0.1)")) "$(F 'AG6') / $(F 'AH6')"
    $yrs = @("FY25", "Q1 '24", "2026B", "Total") | ForEach-Object { $pc.Range("A1").Value2 = $_; [int]$xl.Run($tag + "YearAbove", $pc.Range("A2")) }
    Check "YearAbove reads FY / quote / 4-digit headers"   (($yrs -join ',') -eq '2025,2024,2026,0') ($yrs -join ',')

    # ================== NOTIFICATIONS: status bar, not a dialog ===================
    $n = $wb.Worksheets.Add(); $n.Name = "Notes"
    $n.Range("A1").Value2 = [double]10; $n.Range("B1").Formula = "=A1*1.05"; $n.Range("B2").Formula = "=A1+A1"
    [void]$xl.Run($tag + "UiTestMode", $true)
    Sel $n "B1:B2"; Cmd "AuditHardcodes"
    Check "Notes: hardcode audit -> status bar"  ([string]$xl.StatusBar -like "ILLXL  Hardcodes in formulas: 1 found - selected*") ([string]$xl.StatusBar)
    Check "Notes: hits still selected"           ($xl.Selection.Address(0, 0) -eq "B1") $xl.Selection.Address(0, 0)
    Sel $n "B2:C2"; Cmd "AuditHardcodes"
    Check "Notes: nothing found -> all clear"    ([string]$xl.StatusBar -like "*Hardcodes in formulas: all clear*") ([string]$xl.StatusBar)
    Sel $n "D1:D2"; Cmd "InsertCAGR"
    Check "Notes: CAGR on 2 cells -> status bar" ([string]$xl.StatusBar -like "*CAGR: select the one cell*") ([string]$xl.StatusBar)
    Check "Notes: none of these opened a dialog" ((RunV "UiShown") -eq "") (RunV "UiShown")
    $last = @(Import-Csv $ulog)[-1]
    Check "Notes: usage log counts no dialog"    (($last.command -eq 'InsertCAGR') -and ($last.popups -eq '0')) ($last | Out-String)

    $wb.Close($false)

    . "$PSScriptRoot/bridge-cases.ps1"
    . "$PSScriptRoot/edit-cases.ps1"
    $arrayLog = @(pwsh -NoProfile -File "$PSScriptRoot/array-case.ps1" -AddIn $AddIn)
    $arrayLog
    $ok = @($arrayLog -match '^PASS').Count
    $script:pass += $ok; $script:fail += 2 - $ok

    # modNumFmt: pure format-string work, no cells involved
    function Adj($f, $d) { $xl.Run($tag + "AdjustFormatDecimals", $f, [int]$d) }
    Check "NumFmt: add decimal"            ((Adj '#,##0' 1) -eq '#,##0.0')
    Check "NumFmt: percent, one step"      ((Adj '0%' 5) -eq '0.0%')
    Check "NumFmt: remove decimal"         ((Adj '#,##0.00' -1) -eq '#,##0.0')
    Check "NumFmt: all sections adjusted"  ((Adj '#,##0_);(#,##0);"--";@' 1) -eq '#,##0.0_);(#,##0.0);"--";@')
    Check "NumFmt: literal section kept"   ((Adj '"n/a"' 1) -eq '"n/a"')
    Check "NumFmt: semicolon in quotes"    ((Adj '0;"a;b"' 1) -eq '0.0;"a;b"')

    # modCycle: position, restart, reset, failed presses (text case = Title > lower > UPPER)
    $wb = $xl.Workbooks.Add(); $wb.Activate()
    $cy = $wb.Worksheets.Add(); $cy.Name = "Cyc"
    $cy.Range("A1").Value2 = "hello world"
    Sel $cy "A1"; Run "CycleTextCase"
    Check "Cycle: first press = step 1"        ($cy.Range("A1").Value2 -eq "Hello World")
    Run "CycleTextCase"
    Check "Cycle: second press = step 2"       ($cy.Range("A1").Value2 -eq "hello world")
    Sel $cy "B1"; Sel $cy "A1"; Run "CycleTextCase"
    Check "Cycle: new selection restarts"      ($cy.Range("A1").Value2 -eq "Hello World")
    $cy.Range("A1").Value2 = "hello world"; Run "CycleTextCase"
    Check "Cycle: same selection continues"    ($cy.Range("A1").Value2 -eq "hello world")
    $cy.Range("A1").Value2 = "hello world"
    [void]$xl.Run($tag + "LoadSettings")
    Run "CycleTextCase"
    Check "Cycle: preset reload restarts"      ($cy.Range("A1").Value2 -eq "Hello World")

    # a press that fails must not use up its step
    $cy.Range("A2").Value2 = "hello world"
    Sel $cy "A2"; $cy.Protect()
    [void](RunV "RunCmd" "CycleTextCase")
    $cy.Unprotect()
    Check "Cycle: failed press changed nothing" ($cy.Range("A2").Value2 -eq "hello world")
    Run "CycleTextCase"
    Check "Cycle: press after a failure retries the same step" ($cy.Range("A2").Value2 -eq "Hello World") $cy.Range("A2").Value2

    # each border edge keeps its own position
    Sel $cy "D4"; Run "BorderTop"; Run "BorderTop"; Run "BorderBottom"
    Check "Cycle: border edges are independent" ($cy.Range("D4").Borders(9).LineStyle -ne $NONE)

    # tab color: the position follows the sheet
    $t1 = $wb.Worksheets.Add(); $t2 = $wb.Worksheets.Add()
    Sel $t1 "A1"; Run "CycleTabColor"; $c1 = "$($t1.Tab.ColorIndex)|$($t1.Tab.Color)"
    Sel $t2 "A1"; Run "CycleTabColor"; $c2 = "$($t2.Tab.ColorIndex)|$($t2.Tab.Color)"
    Check "Cycle: tab color restarts on another sheet" ($c1 -eq $c2) "$c1 vs $c2"
    Run "CycleTabColor"
    Check "Cycle: tab color steps on the same sheet" ("$($t2.Tab.ColorIndex)|$($t2.Tab.Color)" -ne $c2)

    # a ribbon pick sets the position: the next key press carries on after it
    $tab = { param($w) "$($w.Tab.ColorIndex)|$($w.Tab.Color)" }
    Sel $t1 "A1"; [void]$xl.Run($tag + "ApplyTabColorAt", 1); Run "CycleTabColor"; $afterKey = & $tab $t1
    Sel $t2 "A1"; [void]$xl.Run($tag + "ApplyTabColorAt", 2); $step3 = & $tab $t2
    Check "Cycle: key press after a tab color pick = next step" ($afterKey -eq $step3) "$afterKey vs $step3"
    $cy.Range("F1").Value2 = 1
    Sel $cy "F1"; [void]$xl.Run($tag + "ApplyHeaderAt", 0); Run "CycleHeaderStyle"; $h1 = $cy.Range("F1").Interior.Color
    [void]$xl.Run($tag + "ApplyHeaderAt", 1); $h2 = $cy.Range("F1").Interior.Color
    Check "Cycle: key press after a header pick = next step" ($h1 -eq $h2) "$h1 vs $h2"
    Sel $cy "G1"; [void]$xl.Run($tag + "ApplyInputAt", 0); Run "CycleInputStyle"; $i1 = $cy.Range("G1").Interior.Color
    [void]$xl.Run($tag + "ApplyInputAt", 1); $i2 = $cy.Range("G1").Interior.Color
    Check "Cycle: key press after an input pick = next step" ($i1 -eq $i2) "$i1 vs $i2"
    $wb.Close($false)
} catch {
    "ERROR: $($_.Exception.Message)"; $script:fail++
} finally {
    try { $ai.Close($false); $xl.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); $xl = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()   # let Excel exit
    Stop-Job $dog -EA SilentlyContinue; Remove-Job $dog -Force -EA SilentlyContinue
    Remove-Item $root -Recurse -Force -EA SilentlyContinue
}
"`n$($script:pass) passed, $($script:fail) failed"

