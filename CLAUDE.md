# ILLXL

- Picking work back up (what's in flight, what's next): read `ILLXL_Handoff - START HERE.md` if it exists. It's local only and not in git.
- Build, test, install, push and release with `tools/ship.ps1` (usage in its header). For "install it", run `pwsh -File tools\ship.ps1 -Install`.
- Terms: `GLOSSARY.md`. Read `docs/dev-notes.md` before building, testing or editing `src/`: build locks, test quirks, line endings, VBA gotchas.
- Plans and audits for open work are in `docs/` (`undo-plan.md`, `popup-audit.md`, `shortcut-conflicts.md`); what shipped is in `git log` and the GitHub releases.
