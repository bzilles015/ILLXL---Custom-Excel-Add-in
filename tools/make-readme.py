"""Regenerate the README shortcut tables from the live sources.

    python -I tools/make-readme.py [preset name]      (default: Bruce Home)

Rewrites everything between "## Keyboard Shortcuts" ... the intro paragraph
and the "---" before "## Build From Source" with one table per command group.
Commands, groups and descriptions come from src/modBindings.bas, keys from
presets/<preset>.ini - the same sources as the PDF (make-pdf.py).
"""
import importlib.util
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
spec = importlib.util.spec_from_file_location("makepdf", ROOT / "tools" / "make-pdf.py")
makepdf = importlib.util.module_from_spec(spec)
spec.loader.exec_module(makepdf)


def tables(preset):
    keys = makepdf.read_ini(preset).get("Keys", {})
    cmds = makepdf.catalog()
    out = []
    for g, (title, blurb) in makepdf.GROUP_TITLES.items():
        rows = [c for c in cmds if c["group"] == g]
        if not rows:
            continue
        out += [f"### {title}", f"*{blurb}*", "", "| Shortcut | Command | What it does |", "|---|---|---|"]
        for c in rows:
            k = keys.get(c["macro"], "")
            out.append(f"| {'`' + k + '`' if k else '-'} | **{c['label']}** | {c['desc']} |")
        out.append("")
    return "\n".join(out)


def main(preset="Bruce Home"):
    path = ROOT / "README.md"
    raw = path.read_bytes().decode("utf-8")
    nl = "\r\n" if "\r\n" in raw else "\n"
    text = raw.replace("\r\n", "\n")
    start = text.index("### ", text.index("## Keyboard Shortcuts"))
    end = text.index("---\n\n## Build From Source")
    text = text[:start] + tables(preset) + "\n" + text[end:]
    path.write_bytes(text.replace("\n", nl).encode("utf-8"))
    print(f"README tables regenerated from preset '{preset}'")


if __name__ == "__main__":
    main(*sys.argv[1:2])
