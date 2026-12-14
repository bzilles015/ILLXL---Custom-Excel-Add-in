# Developer notes

What the code and scripts don't tell you. How to build, test and ship is in the
README's *Build From Source* section and the header of `tools/ship.ps1`.

## Build and ship

- Where the add-in lives: `build\` = the latest build, `%APPDATA%\Microsoft\AddIns` = what Excel runs,
  GitHub releases = what people download. The repo folder also holds `ILLXL.xlam`: a copy ship.ps1
  refreshes from `build\` after the tests pass, because that's where Bruce looks for the add-in.
  `ship.ps1 -Push` commits it before pushing, so GitHub has the latest tested build (Bruce wants it
  there; a plain `git push` skips that step). Releases upload `build\ILLXL.xlam` directly.
- There is one build. The separate "ILLXL - Nexcess" edition was retired 12-09: its preset is a plain
  preset now (`presets/private/Nexcess.ini`, gitignored; load it with Settings > Presets > Import
  Folder). Don't put company names in anything that ships.
- Ship with `tools/ship.ps1`, never by hand. It rebuilds from the current source before it installs or
  releases. Installing a hand-copied build once shipped a stale add-in.
- `git push` runs `tools/hooks/pre-push` (wired with `git config core.hooksPath tools/hooks`; set it
  again after a fresh clone). It runs the spelling check, builds and tests the add-in (skipped when
  that source was already tested), then installs it on this PC and copies it to the
  shared folders (`tools/publish-copies.ps1`, targets in the
  gitignored `tools/publish-targets.local.ps1`). Failed checks block the push; the copies never do.
- The installed add-in lives in `%APPDATA%\Microsoft\AddIns`, so Excel never locks `build\`. Installing
  needs Excel closed: Excel rewrites its add-in list when it exits.
- `build.ps1 -Out` must be an absolute path. A relative path lands in Excel's own Documents folder.
- "File is being used by another program" during a build means a hidden test Excel is still running.
  `tools/stop-test-excel.ps1` closes only those (`/automation` on the command line); build.ps1 and
  ship.ps1 call it first. An Excel the user opened is never touched.
- A test started while the build's Excel is still shutting down crashed Excel at Auto_Open; build.ps1
  waits for its Excel to exit.

## Tests

- `tests/run-tests.ps1` and `run-matrix.ps1` always exit 0. Read the last line, `N passed, M failed`.
  `ship.ps1` does this for you.
- Expected values come from the presets (`tests/preset-oracle.ps1`), not from hard-coded defaults.
- `tests/keys-live.ps1` presses real keys in a visible Excel. It's unreliable while someone is using the
  PC (focus gets stolen), so run it only when the user is away and has said go.
- A macro that errors opens a VBA dialog inside the hidden Excel and the test hangs until its watchdog
  fires (400 s run-tests, 900 s run-matrix). Run `tools/stop-test-excel.ps1` instead of waiting.
- Excel itself crashes (RPC unavailable) when a command touches part of a legacy array formula late in a
  long test session, on v2.6.0 and later builds. It passes in a fresh Excel, so `tests/array-case.ps1` runs
  in its own. Cause unknown.
- One matrix run once crashed Excel at MakeRefsAbsolute on a mixed block; two reruns were clean.

## Adding a command

1. Write the macro in the right `src/mod*.bas`.
2. Add one line to the catalog in `modBindings.LoadCatalog`:
   `Cmd "Macro", "Group", "Label", "Description", "Ctrl+Alt+X"` (key optional).
   Something only ILLXL itself runs through RunCmd gets `HiddenCmd "Macro"` instead.
3. Add its control to `src/ribbon.xml` (`tag="Macro"`).

A command that changes cells wraps the edit in `If Not BeginEdit(cellsItWillWrite) Then Exit Sub` ...
`EndEdit "Undo name", "LogName"` (`modUndo`). Pass the cells really written: undo gives up above 5,000.
Put no `Exit Sub` between the two. `RunCmd` rolls the cells back when a command fails in between.
Write over existing formulas with `SetFormula` (`modRewrite`), which counts what Excel refuses.

That's all. The build generates RunCmd's dispatch list (`modDispatch`, never in `src/`) from the
catalog and fails if the ribbon and catalog disagree. Settings, Command Search, the README, the
PDF and run-matrix all read the catalog. Presets don't list keys: a preset's `[Keys]` only
overrides the catalog default (blank = no shortcut).

- Dispatch calls each macro directly, never through `Application.Run`. An error raised inside a
  macro started with `Application.Run` skips the caller's handler, so the VBA Debug dialog
  would replace RunCmd's friendly message (tested 12-07).
- `tools/catalog.py` is the only reader of the catalog. It rejects a `Cmd` line it can't read
  rather than skipping it; keep each line in the shape above.

## Source files

- Where things live: `modCore` (small shared commands), `modUndo` (snapshot + Ctrl+Z), `modPerf` (Performance
  Mode), `modCycle` (the Cycle engine: step position and restart-on-new-selection for every Cycle command),
  `modNumFmt` (pure number-format string work), `modSettings` (the loaded cfg* view of the active preset),
  `modPresets` (preset files, INI text, import/export, app settings), `modUi` (RunCmd, prompts, status bar),
  `modUsage` (usage log), `modTestHooks` (entry points only tests call).
- Adding a Cycle: `ni = CycleStart("Kind", count)`, apply step `ni`, then `CycleFinish` (status bar, usage
  log, Ctrl+Z). A ribbon direct pick is `CycleStart "Kind", count, i`.

- `src/` is the source of truth (UTF-8). build.ps1 converts it to Windows-1252 + CRLF for the VBA editor.
  `code/` and `Old/` are history: don't edit them.
- Text files check out as CRLF (`.gitattributes`). Python that edits them: read with `newline=''` and
  match `\r\n`, or the substring isn't found.
- ILLXL is American English everywhere (code, README, PDF). `tools/check-spelling.py` enforces it.
- README shortcut tables and the shortcut PDF are generated (`tools/make-readme.py`, `tools/make-pdf.py`)
  from `src/modBindings.bas` + `presets/*.ini`. Edit the sources, then regenerate.
- Ribbon: `src/ribbon.xml` is injected after the build by `tools/inject_ribbon.py`; icons are the PNGs in
  `assets/icons/` (drawn 12-14 outside the repo; there is no generator script). The user runs Office in
  dark mode with the ribbon collapsed, so icons must read on dark.

## VBA gotchas

- A line starting `Beep: X` is a label; two of them = "Duplicate declaration in current scope".
- Module-level `Private` variables must come before any procedure.
- `UserForm.InsideWidth` is wrong during Initialize: size the window in Activate.
- Adding hyperlinks while a chart sheet is active crashes Excel.
- imageMso names checked from PowerShell: a valid name fails with E_UNEXPECTED, an invalid one with
  "expected range". GoToSpecial, AutoSumAverage and Font render blank.
- Performance Mode can't catch ribbon / AutoSave / close-prompt saves with Application events (tested
  dead end): Excel reads the calc mode before BeforeSave, ignores Calculation changes inside
  BeforeSave/BeforeClose, ignores a nested Save, and OnTime doesn't fire in a COM-driven instance. So
  Perf Mode keeps events off and rebinds Ctrl+S / F12.
- Excel COM from PowerShell: `cell.Value2 = <number>` can throw "Unable to cast"; set `.Formula` to a string.
