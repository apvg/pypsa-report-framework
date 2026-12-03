"""Quality checks on a built deck. Run after every build; fix every issue or explain it."""
import re
import shutil
import subprocess
from pathlib import Path
from pptx import Presentation
from .config import load_style, load_toml, ROOT

EM = 12700  # EMU per point


def _lines_needed(text, width_emu, size_pt):
    chars = max(1, int(width_emu / EM / (size_pt * 0.5)))
    return sum(max(1, -(-len(p) // chars)) for p in text.split("\n"))


def check(path, study=None):
    """Return a list of issue strings for the deck at path."""
    style = load_style()
    rules = load_toml(ROOT / "style" / "house_rules.toml")
    prs = Presentation(str(path))
    W, H = prs.slide_width, prs.slide_height
    bottom = style["chrome"]["content_bottom"]
    issues = []
    banned = [(re.compile(r["pattern"], re.I), r["why"]) for r in rules.get("banned", [])]
    for n, s in enumerate(prs.slides, 1):
        title = next((sh.text_frame.text for sh in s.shapes if sh.is_placeholder and sh.has_text_frame
                      and sh.placeholder_format.idx == 0), "")
        texts = []
        for sh in s.shapes:
            if sh.left is None:
                continue
            if sh.left < 0 or sh.top < 0 or sh.left + sh.width > W or sh.top + sh.height > H:
                issues.append(f"slide {n}: '{sh.name}' runs off the slide")
            if sh.has_text_frame and sh.text_frame.text.strip():
                txt = sh.text_frame.text
                texts.append(txt)
                if sh.shape_type == 17 and not sh.is_placeholder:   # text box
                    sizes = [r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size]
                    if sizes:
                        need = _lines_needed(txt, sh.width, max(sizes)) * max(sizes) * 1.35 * EM
                        if sh.top + need > 6319956 and sh.top < bottom:
                            issues.append(f"slide {n}: text starting '{txt[:40]}' is likely to run into the footer")
            if sh.has_table:
                t = sh.table
                hgt = sum(r.height for r in t.rows)
                if sh.top + hgt > 6319956:
                    issues.append(f"slide {n}: table runs into the footer")
                for r in t.rows:
                    for c in r.cells:
                        texts.append(c.text)
            if getattr(sh, "has_chart", False) and sh.has_chart:
                if sh.top + sh.height > 6319956:
                    issues.append(f"slide {n}: chart runs into the footer")
        if len(title) > rules.get("limits", {}).get("title_chars", 60):
            issues.append(f"slide {n}: title is {len(title)} characters and may wrap: '{title}'")
        for sh in s.shapes:
            if sh.has_text_frame and sh.top == style["chrome"]["message"][1] and not sh.is_placeholder:
                m = sh.text_frame.text
                if len(m) > rules.get("limits", {}).get("message_chars", 125):
                    issues.append(f"slide {n}: message line is {len(m)} characters and may wrap to a third line")
        blob = "\n".join(texts)
        for rx, why in banned:
            m = rx.search(blob)
            if m:
                issues.append(f"slide {n}: '{m.group(0)}' - {why}")
        if "n/a" in blob and n > 2:
            issues.append(f"slide {n}: contains 'n/a', check that the data is complete")
    return issues


def render(path, dpi=80):
    """Render the deck to PNG files next to it (folder '<deck name> render'). Needs LibreOffice."""
    path = Path(path)
    out = path.parent / (path.stem + " render")
    out.mkdir(exist_ok=True)
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise SystemExit("LibreOffice not found. Open the deck in PowerPoint and check it by eye.")
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out), str(path)],
                   check=True, capture_output=True, timeout=600)
    pdf = out / (path.stem + ".pdf")
    if shutil.which("pdftoppm"):
        subprocess.run(["pdftoppm", "-png", "-r", str(dpi), str(pdf), str(out / "slide")], check=True)
    return out
