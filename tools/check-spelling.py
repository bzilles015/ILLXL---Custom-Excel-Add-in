"""Fail on British spellings in tracked text files (ILLXL is American English).

    python -I tools/check-spelling.py          exit 1 and list every hit

Checks code, docs, presets and the generators of the README and PDF. URLs are
skipped (a link's spelling belongs to its site). To add a word, add it to WORDS
or to an -ise root in ISE_ROOTS.
"""
import re
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
EXTS = {".bas", ".cls", ".vba", ".ps1", ".py", ".md", ".xml", ".ini", ".txt"}

# realise -> realize, organisation -> organization, ...
ISE_ROOTS = ("real organ summar optim initial custom recogn final normal priorit minim maxim "
             "categor standard visual util author apolog emphas special capital character").split()
# word -> American spelling (listed forms only, so "programme" does not hit "program")
WORDS = {
    "behaviour": "behavior", "behaviours": "behaviors", "colour": "color", "colours": "colors",
    "coloured": "colored", "colouring": "coloring", "centre": "center", "centres": "centers",
    "centred": "centered", "favourite": "favorite", "favourites": "favorites",
    "analyse": "analyze", "analysed": "analyzed", "analysing": "analyzing",
    "modelling": "modeling", "modelled": "modeled", "labelled": "labeled",
    "labelling": "labeling", "cancelled": "canceled", "cancelling": "canceling",
    "travelled": "traveled", "licence": "license", "catalogue": "catalog",
    "grey": "gray", "greyed": "grayed", "programme": "program", "judgement": "judgment",
    "fulfil": "fulfill", "enrol": "enroll", "defence": "defense", "neighbour": "neighbor",
    "honour": "honor", "flavour": "flavor", "artefact": "artifact", "whilst": "while",
}
ISE = re.compile(r"\b(?:%s)is(?:e|ed|es|ing|ation|ations|er|ers)\b" % "|".join(ISE_ROOTS), re.I)
WORD = re.compile(r"\b(?:%s)\b" % "|".join(WORDS), re.I)
URL = re.compile(r"https?://\S+")


def files():
    out = subprocess.run(["git", "-C", str(ROOT), "ls-files", "-z"], capture_output=True, check=True)
    for name in out.stdout.decode("utf-8").split("\0"):
        if name and Path(name).suffix.lower() in EXTS and name != "tools/check-spelling.py":
            yield name


def main():
    hits = 0
    for name in files():
        text = (ROOT / name).read_text(encoding="utf-8", errors="replace")
        for n, line in enumerate(text.splitlines(), 1):
            line = URL.sub("", line)
            for m in list(ISE.finditer(line)) + list(WORD.finditer(line)):
                w = m.group(0)
                fix = WORDS.get(w.lower()) or re.sub("is", "iz", w, count=1, flags=re.I)
                print(f"{name}:{n}: {w} -> {fix}")
                hits += 1
    if hits:
        print(f"\n{hits} British spelling(s). ILLXL uses American English.")
        return 1
    print("spelling: OK (American English)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
