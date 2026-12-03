"""One-off tool: derive the clean template from a finished reference deck.

Usage: python tools/make_template.py "<reference deck.pptx>" template/apv_template.pptx
Keeps the slide master, the layouts in use and nine prototype slides.
Only needed again if the house template itself changes.
"""
import sys
from pptx import Presentation

KEEP = {  # role -> 1-based slide number in the reference deck (v20)
    "cover": 1, "disclaimer": 2, "content": 3, "section": 6, "appendix": 79,
    "backmatter_divider": 84, "about_1": 85, "about_2": 86, "end": 87}

def main(src, out):
    prs = Presentation(src)
    ids = list(prs.slides._sldIdLst)
    keep = {n - 1 for n in KEEP.values()}
    for i, sid in enumerate(ids):
        if i in keep:
            continue
        prs.part.drop_rel(sid.rId)
        prs.slides._sldIdLst.remove(sid)
    content = prs.slides[2]
    for sh in list(content.shapes)[5:]:  # leave title, section tag, date, footer, number
        sh._element.getparent().remove(sh._element)
    used = {s.slide_layout.name for s in prs.slides}
    for lay in list(prs.slide_layouts):
        if lay.name not in used:
            prs.slide_layouts.remove(lay)
    prs.save(out)
    print("kept slides:", len(prs.slides), "layouts:", [l.name for l in prs.slide_layouts])

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
