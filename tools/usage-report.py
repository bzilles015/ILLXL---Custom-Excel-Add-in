"""Summarize ILLXL's usage log.

    python -I tools/usage-report.py [path\\to\\usage.csv]
        (default: %APPDATA%\\ILLXL\\usage.csv, plus usage.old.csv if present)

Per command: how often it ran, how often the very next command (within two
minutes) was ILLXL's undo, how often it showed a dialog, median time, and how
many ran from Command Search. Then the dialogs themselves, most frequent first -
the evidence for which popups should become status-bar messages.
"""
import csv
import os
import statistics
import sys
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from pathlib import Path

UNDO = "UndoLastAction"
UNDO_WINDOW = timedelta(minutes=2)


def load(paths):
    rows = []
    for p in paths:
        if p.exists():
            with p.open(newline="", encoding="cp1252", errors="replace") as f:
                rows += list(csv.DictReader(f))
    for r in rows:
        r["t"] = datetime.strptime(r["timestamp"], "%Y-%m-%d %H:%M:%S")
    rows.sort(key=lambda r: r["t"])
    return rows


def report(rows):
    if not rows:
        return "No usage rows yet."
    runs, undone, popped, via, ms, errors = Counter(), Counter(), Counter(), Counter(), defaultdict(list), Counter()
    popups = Counter()
    for i, r in enumerate(rows):
        c = r["command"]
        if c == "ShowCommandPalette":
            continue                                  # counted through 'via' instead
        runs[c] += 1
        ms[c].append(int(r["ms"] or 0))
        if int(r["popups"] or 0) > 0:
            popped[c] += 1
            popups[(c, r["first_popup"])] += 1
        if r["via"]:
            via[c] += 1
        if r["error"]:
            errors[c] += 1
        if c != UNDO:
            nxt = next((n for n in rows[i + 1:] if n["command"] != "ShowCommandPalette"), None)
            if nxt and nxt["command"] == UNDO and nxt["t"] - r["t"] <= UNDO_WINDOW:
                undone[c] += 1

    days = (rows[-1]["t"].date() - rows[0]["t"].date()).days + 1
    out = [f"{len(rows)} rows, {rows[0]['t']:%Y-%m-%d} to {rows[-1]['t']:%Y-%m-%d} ({days} days)", ""]
    out.append(f"{'command':32} {'runs':>5} {'undone':>7} {'dialog':>7} {'search':>7} {'err':>4} {'med ms':>7}")
    for c, n in runs.most_common():
        out.append(f"{c[:32]:32} {n:5} {undone[c]:7} {popped[c]:7} {via[c]:7} {errors[c]:4} "
                   f"{statistics.median(ms[c]):7.0f}")
    out += ["", "Dialogs (command | first text | times):"]
    for (c, text), n in popups.most_common():
        out.append(f"  {n:4}  {c:28} {text}")
    return "\n".join(out)


def main(argv):
    if argv:
        paths = [Path(argv[0])]
    else:
        root = Path(os.environ["APPDATA"]) / "ILLXL"
        paths = [root / "usage.old.csv", root / "usage.csv"]
    print(report(load(paths)))


if __name__ == "__main__":
    main(sys.argv[1:])
