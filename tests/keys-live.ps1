# Presses EVERY shortcut in the active preset for real - low-level key presses,
# the same input a physical keyboard sends - in a visible test Excel, and checks
# the right command ran:  key -> OnKey -> RunCmd -> command.
# The test window takes focus for about a minute - don't type while it runs.
param([string]$AddIn = "$PSScriptRoot\..\build\ILLXL.xlam")
$ErrorActionPreference = 'Stop'
Add-Type -Namespace W -Name K -MemberDefinition @'
[DllImport("user32.dll")] public static extern System.IntPtr GetAncestor(System.IntPtr h, uint flags);
[DllImport("user32.dll")] public static extern bool IsWindowVisible(System.IntPtr h);
[DllImport("user32.dll")] public static extern bool SetForegroundWindow(System.IntPtr h);
[DllImport("user32.dll")] public static extern System.IntPtr GetForegroundWindow();
[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);
[DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, System.UIntPtr extra);
'@

# friendly key -> (virtual-key code, needs Shift) on a US keyboard
$VK = @{ 'Up' = 0x26; 'Down' = 0x28; 'Left' = 0x25; 'Right' = 0x27; 'Backspace' = 0x08; 'Delete' = 0x2E; 'Insert' = 0x2D
         'Home' = 0x24; 'End' = 0x23; 'PgUp' = 0x21; 'PgDn' = 0x22; 'Enter' = 0x0D; 'Tab' = 0x09 }
$PUNCT = @{ ';' = @(0xBA, 0); '=' = @(0xBB, 0); ',' = @(0xBC, 0); '-' = @(0xBD, 0); '.' = @(0xBE, 0); '/' = @(0xBF, 0)
            '`' = @(0xC0, 0); '[' = @(0xDB, 0); '\' = @(0xDC, 0); ']' = @(0xDD, 0); "'" = @(0xDE, 0)
            '<' = @(0xBC, 1); '>' = @(0xBE, 1); '_' = @(0xBD, 1); '+' = @(0xBB, 1); ':' = @(0xBA, 1) }
function Press([string]$friendly) {
    $parts = $friendly -split '\+(?=.)'; $key = $parts[-1]; $mods = @($parts | Select-Object -SkipLast 1)
    $shift = $mods -contains 'Shift'
    if ($VK.ContainsKey($key)) { $vk = $VK[$key] }
    elseif ($key -match '^F(\d+)$') { $vk = 0x6F + [int]$matches[1] }
    elseif ($PUNCT.ContainsKey($key)) { $vk = $PUNCT[$key][0]; if ($PUNCT[$key][1]) { $shift = $true } }
    else { $vk = [int][char]$key.ToUpper() }
    $down = @(); if ($mods -contains 'Ctrl') { $down += 0x11 }; if ($mods -contains 'Alt') { $down += 0x12 }; if ($shift) { $down += 0x10 }
    foreach ($m in $down) { [W.K]::keybd_event([byte]$m, 0, 0, [UIntPtr]::Zero) }
    # arrows / Home / End / PgUp / PgDn / Insert / Delete are "extended" keys - without the
    # flag Windows sends the numpad versions, which type digits when Num Lock is on
    $ext = [uint32]$(if ($vk -ge 0x21 -and $vk -le 0x2E) { 1 } else { 0 })
    [W.K]::keybd_event([byte]$vk, 0, $ext, [UIntPtr]::Zero); [W.K]::keybd_event([byte]$vk, 0, ($ext -bor 2), [UIntPtr]::Zero)
    [array]::Reverse($down); foreach ($m in $down) { [W.K]::keybd_event([byte]$m, 0, 2, [UIntPtr]::Zero) }
}
# Re-read the target window after workbook activation. Never send keys to another
# workbook, a dialog, or the terminal. Wait on the same shortcut after a focus loss.
function Get-TestWindow {
    # Excel exposes separate handles for the active workbook and its containing
    # window on some builds. Compare the root, while rejecting other dialogs.
    $appRoot = [W.K]::GetAncestor([IntPtr]$xl.Hwnd,2)
    $bookRoot = [IntPtr]::Zero
    try { $bookRoot = [W.K]::GetAncestor([IntPtr]$wb.Windows.Item(1).Hwnd,2) } catch { }
    $targetRoot = if ($bookRoot -ne [IntPtr]::Zero -and [W.K]::IsWindowVisible($bookRoot)) { $bookRoot } else { $appRoot }
    [uint32]$ownerId=0
    [void][W.K]::GetWindowThreadProcessId($targetRoot,[ref]$ownerId)
    $active = ($xl.ActiveWorkbook.Name -eq $wb.Name -and $xl.ActiveSheet.Name -eq $ws.Name)
    $visible = [W.K]::IsWindowVisible($targetRoot)
    $script:diagnostic = "testPid=$xlPid ownerPid=$ownerId app=$appRoot book=$bookRoot target=$targetRoot active=$active visible=$visible"
    if (!$active -or !$visible -or $ownerId -ne $xlPid) { return [IntPtr]::Zero }
    return $targetRoot
}
function Test-ExcelFocus([IntPtr]$handle) {
    return ($handle -ne [IntPtr]::Zero -and [W.K]::GetForegroundWindow() -eq $handle)
}
function Wait-TestFocus([string]$shortcut) {
    $elapsed=[Diagnostics.Stopwatch]::StartNew()
    $nextInfo=1
    while ($elapsed.Elapsed.TotalSeconds -lt 150) {
        $target=Get-TestWindow
        if (Test-ExcelFocus $target) {
            Start-Sleep -Milliseconds 200
            if ((Get-TestWindow) -eq $target -and (Test-ExcelFocus $target)) {return $target}
        }
        if ($elapsed.Elapsed.TotalSeconds -ge $nextInfo) {
            Write-Host "Waiting for Excel. Click cell B2 in the ILLXL KEY TEST workbook, then leave the keyboard alone. Pending key $shortcut"
            Write-Host "Focus check $script:diagnostic foreground=$([W.K]::GetForegroundWindow())"
            $nextInfo+=20
        }
        Start-Sleep -Milliseconds 250
    }
    throw "No test workbook focus for 150 seconds. Stopped before sending $shortcut. Remaining keys untested."
}

$root = Join-Path $env:TEMP ("illxl_keys_" + [guid]::NewGuid().ToString('N').Substring(0, 6))
$xl = New-Object -ComObject Excel.Application
[uint32]$xlPid = 0; [void][W.K]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
if (!$xlPid) { $xl.Quit(); throw 'Could not identify the new Excel process.' }
$dog = Start-Job { param($p) Start-Sleep 420; Stop-Process -Id $p -Force -EA SilentlyContinue } -ArgumentList $xlPid
$pass = 0; $fail = 0
try {
    $xl.DisplayAlerts = $false; $xl.AutomationSecurity = 1; $xl.Visible = $true
    $ai = $xl.Workbooks.Open((Resolve-Path $AddIn).Path); $tag = "'" + $ai.Name + "'!"
    [void]$xl.Run($tag + 'SetSettingsRoot', $root, $true)
    [void]$xl.Run($tag + 'UiTestMode', $true)
    [void]$xl.Run($tag + 'BindAllKeys')                     # what Auto_Open does at startup
    $keys = $xl.Run($tag + 'KeyAssignments')
    $wb = $xl.Workbooks.Add(); $ws = $wb.Worksheets(1)
    [void]$wb.Activate()
    $xl.Caption = "ILLXL KEY TEST - click B2, then leave the keyboard idle"
    $ws.Range('B1').Formula = 'ILLXL KEY TEST - click B2 once, then leave the keyboard idle'
    $ws.Columns.Item(2).ColumnWidth = 65
    $ws.Range('B1').Font.Bold = $true
    $expected = @($keys.Keys() | Where-Object { $keys.Item($_) }).Count
    if ($expected -lt 1) {throw 'No shortcuts loaded'}
    [void]$ws.Range("B2").Select()
    $target=Get-TestWindow
    if ($target -ne [IntPtr]::Zero) {[void][W.K]::SetForegroundWindow($target)}
    foreach ($macro in @($keys.Keys())) {
        $friendly = $keys.Item($macro); if (-not $friendly) { continue }
        $ws.Activate(); $ws.Range("B2:C3").Value2 = 5; [void]$ws.Range("B2").Select()
        [void]$xl.Run($tag + 'UiTestMode', $true); [void]$xl.Run($tag + 'UiResetLastCommand')
        $xl.StatusBar = "ILLXL KEY TEST   $($pass+$fail+1) / $expected    $friendly"
        do {
            $target=Wait-TestFocus $friendly
            [void]$ws.Range("B2").Select()
        } until ((Get-TestWindow) -eq $target -and (Test-ExcelFocus $target))
        Press $friendly
        Start-Sleep -Milliseconds 400
        $got = $xl.Run($tag + 'UiLastCommand')
        if ($macro -eq 'TogglePerformanceMode' -and $got -eq $macro) { [void]$xl.Run($tag + 'RunCmd', $macro) }   # back off
        if ($got -eq $macro) { $pass++; "ok    $friendly" } else { $fail++; "FAIL  $friendly should run $macro - got '$got'" }
    }
    if ($pass+$fail -ne $expected) { throw "Incomplete live shortcut coverage. Expected $expected." }
    $wb.Close($false)
} catch { "ERROR: $($_.Exception.Message)"; $fail++ }
finally {
    try { [void]$xl.Run($tag + 'UnbindAllKeys') } catch {}
    try { $ai.Close($false) } catch {}
    try { $xl.Quit() } catch {}
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); $xl = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    Stop-Job $dog -EA SilentlyContinue; Remove-Job $dog -Force -EA SilentlyContinue
    Remove-Item $root -Recurse -Force -EA SilentlyContinue
}
"$pass keys reached their command, $fail failed"
