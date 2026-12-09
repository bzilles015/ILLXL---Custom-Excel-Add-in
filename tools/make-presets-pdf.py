"""Build presets/library/ILLXL_Presets_Guide.pdf - how to load presets, the 24 brand presets, and how to
make your own brand preset with any AI:   python -I tools/make-presets-pdf.py
The brand swatches come from presets/library/brands/*.ini, so the PDF can't drift from the files.
Printed to PDF by Microsoft Edge (built into Windows), same as the shortcut reference.
"""
import base64, html, importlib.util, subprocess, sys, tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
spec = importlib.util.spec_from_file_location("makepdf", ROOT / "tools" / "make-pdf.py")
mp = importlib.util.module_from_spec(spec); spec.loader.exec_module(mp)
OUT = ROOT / "presets" / "library" / "ILLXL_Presets_Guide.pdf"

CSS = """
@page { size: Letter; margin: 0.5in; }
* { box-sizing: border-box; }
body { font: 9.6pt/1.45 'Segoe UI', Arial, sans-serif; color: #111827; margin: 0; }
header.run { display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #2563EB;
             padding-bottom: 6px; margin-bottom: 10px; }
header.run img { width: 26px; vertical-align: middle; margin-right: 8px; } header.run b { font-size: 12pt; }
header.run span { color: #6B7280; }
h1 { font-size: 20pt; margin: 4px 0 2px; } h2 { font-size: 13pt; margin: 16px 0 3px; color: #0F172A; }
.sub { color: #6B7280; margin: 0 0 6px; }
ol, ul { margin: 4px 0 6px 20px; padding: 0; } li { margin: 3px 0; }
kbd { display: inline-block; background: #F3F4F6; border: 1px solid #D1D5DB; border-bottom-width: 2px; border-radius: 4px;
      padding: 0 5px; font: 600 8.6pt Consolas, monospace; }
code { font: 8.8pt Consolas, monospace; background: #F3F4F6; padding: 0 3px; border-radius: 3px; }
pre { font: 8.4pt/1.35 Consolas, monospace; background: #F8FAFC; border: 1px solid #E2E8F0; border-radius: 6px;
      padding: 8px 10px; margin: 6px 0; white-space: pre-wrap; }
.note { background: #EFF6FF; border-left: 3px solid #2563EB; padding: 6px 10px; margin: 8px 0; }
.warn { background: #FFF7ED; border-left: 3px solid #EA580C; padding: 6px 10px; margin: 8px 0; }
table { width: 100%; border-collapse: collapse; } td { padding: 3px 6px; border-bottom: 1px solid #E5E7EB; vertical-align: middle; }
.cols { column-count: 2; column-gap: 28px; } .cols table { break-inside: avoid; }
.sw { display: inline-block; width: 26px; height: 13px; border: 1px solid #D1D5DB; border-radius: 3px; margin-right: 2px; vertical-align: middle; }
.page { page-break-before: always; }
.small { font-size: 8.4pt; color: #6B7280; }
"""


def brand_rows():
    rows = []
    for f in sorted((ROOT / "presets" / "library" / "brands").glob("*.ini"), key=lambda p: p.stem.lower()):
        ini = mp.read_ini_path(f)
        fills = [v.split("|")[1].strip() for k, v in ini["HeaderStyles"].items() if k.isdigit()][:4]
        font = ini["Fonts"]["1"]
        chips = "".join(f"<span class='sw' style='background:{html.escape(c)}'></span>" for c in fills)
        rows.append(f"<tr><td><b>{html.escape(f.stem)}</b></td><td>{chips}</td><td class='small'>{html.escape(font)}</td></tr>")
    half = (len(rows) + 1) // 2
    return "".join(f"<table>{''.join(rows[i:i + half])}</table>" for i in (0, half))


def build():
    logo = base64.b64encode((ROOT / "assets" / "logo-256.png").read_bytes()).decode()
    run = (f"<header class='run'><div><img src='data:image/png;base64,{logo}'><b>ILLXL</b> &nbsp;Presets Guide</div>"
           f"<span>github.com/bzilles015</span></header>")
    S = "<kbd>Ctrl</kbd>+<kbd>Alt</kbd>+<kbd>Shift</kbd>+<kbd>S</kbd>"
    body = f"""
    {run}
    <h1>Presets and brand looks</h1>
    <p class="sub">A preset is one plain-text <b>.ini</b> file: every format cycle, color, font, input and header style in one place.
    Switch your whole setup in one click, or make ILLXL look like any company's brand.</p>

    <h2>Load a preset</h2>
    <ol>
      <li>Download the <b>.ini</b> file (or the whole folder) from github.com/bzilles015 &gt; ILLXL &gt; <code>presets/library</code>.</li>
      <li>In Excel press {S} to open ILLXL <b>Settings</b>, then go to <b>Presets</b>.</li>
      <li><b>Import...</b> adds one file. <b>Import Folder...</b> adds every <b>.ini</b> in a folder (the <code>brands</code> folder, for example).</li>
      <li>Pick it from the <b>Preset</b> dropdown on the ILLXL ribbon. Every tooltip and shortcut follows the active preset.</li>
    </ol>
    <div class="note">ILLXL keeps up to <b>10</b> presets at once. If you are at the limit it asks which one to replace.</div>

    <h2>What a brand preset changes</h2>
    <p>Only the look: <b>header colors</b>, <b>input cell colors</b>, <b>tab colors</b> and the <b>font list</b>. Number formats, shortcut keys and the
    finance color coding (black formulas, green and purple links, red file links) stay the same in every preset, so a model
    still reads the same way whatever the brand.</p>

    <h2>24 ready-made brand presets</h2>
    <p class="sub">Folder: <code>presets/library/brands</code>. Swatches show the header colors in each file.</p>
    <div class="cols">{brand_rows()}</div>
    <div class="warn"><b>These are approximations, not official brand packages.</b> The colors come from public palettes, which sometimes disagree,
    and the presets are not made or endorsed by the companies. Fonts are the nearest ones that ship with Windows and Office.
    For exact colors use the company's own brand guidelines.</div>

    <div class="page"></div>{run}
    <h1>Make your own brand preset with AI</h1>
    <p class="sub">Any company, in about a minute, with the AI chat you already use (Claude, ChatGPT, Gemini).</p>
    <ol>
      <li>Get the company's <b>brand guidelines</b>: a PDF, a pasted style guide, or just a list of hex codes.</li>
      <li>Open your favorite AI chat and attach <b>two things</b>: the guidelines and <code>BRAND-TO-PRESET.md</code>
          (it sits next to this PDF in <code>presets/library</code>).</li>
      <li>Say: <i>"Follow BRAND-TO-PRESET.md and make an ILLXL preset for this brand."</i></li>
      <li>Save the answer as <code>&lt;Brand Name&gt;.ini</code> (Notepad is fine, save as UTF-8).</li>
      <li><i>Optional:</i> check it first with <code>python check-preset.py "Brand Name.ini"</code>. It catches bad hex codes, missing
          fields and header text that is hard to read. <code>check-preset.py</code> is in the same folder.</li>
      <li>Excel: {S} &gt; <b>Presets</b> &gt; <b>Import...</b> and pick the file. Done.</li>
    </ol>
    <h2>What the AI does for you</h2>
    <ul>
      <li>Picks the darkest brand color for headers and chooses white or black text so it stays readable (contrast 4.5 or better).</li>
      <li>Makes a light tint of the brand's accent for input cells, with blue text, the finance sign for "typed number".</li>
      <li>Colors the output tab in the brand color and keeps the standard Yellow, Green, Purple, Red and Gray tab meanings.</li>
      <li>Uses the closest font that ships with Windows and Office, and tells you which brand font it replaced.</li>
      <li>Asks for exact hex codes when it cannot read them. If web sources disagree it uses the most common code and says so.</li>
    </ul>
    <h2>What a preset file looks like</h2>
<pre>[Info]
Name=Acme Corp
Description=Acme brand - deep teal headers, sand and coral accents

[HeaderStyles]            ; Name | fill | text color
1=Deep Teal | #0B3C49 | #FFFFFF
2=Coral | #CC4533 | #FFFFFF
3=Sand | #F5EFE6 | #0B3C49

[Headers]
InsertFill=#0B3C49
InsertFont=#FFFFFF

[InputStyles]             ; Name | fill | font | border
1=Acme Input | #F5EFE6 | #0000FF | #000000

[Fonts]
1=Segoe UI
2=Arial</pre>
    <p class="small">A preset only needs the sections you want to change. Anything left out falls back to ILLXL's defaults.</p>
    <div class="note"><b>Tips.</b> Give the AI exact hex codes if you have them. Check the first header color and the input color in Excel
    before sharing the file. Export a finished preset from Settings and send the <b>.ini</b> to a colleague.</div>
    """
    return f"<!doctype html><html><head><meta charset='utf-8'><title>ILLXL Presets Guide</title><style>{CSS}</style></head><body>{body}</body></html>"


def main():
    with tempfile.TemporaryDirectory() as d:
        page = Path(d) / "guide.html"
        page.write_text(build(), encoding="utf-8")
        subprocess.run([mp.EDGE, "--headless", "--disable-gpu", "--no-pdf-header-footer",
                        f"--user-data-dir={Path(d) / 'edge'}", f"--print-to-pdf={OUT}", page.as_uri()],
                       check=True, capture_output=True, timeout=120)
    print(f"PDF: {OUT}  ({OUT.stat().st_size // 1024} KB)")


if __name__ == "__main__":
    main()
