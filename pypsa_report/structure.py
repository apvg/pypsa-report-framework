"""The document structure checklist (structure.md): generate it from the catalogue, read it back."""
import re


def expand(study, catalogue):
    """Expand the catalogue for a study. Returns a list of sections:
    {"key", "title", "tag", "appendix", "divider", "slides": [{"key", "title", "tag", "spec", "ctx"}]}"""
    out = []
    for sec in catalogue["sections"]:
        if sec.get("module") and sec["module"] not in study.modules:
            continue
        rep = sec.get("repeat")
        if rep == "core":
            insts = [(s["id"], {"scenario": s["label"], "sid": s["id"]}) for s in study.core]
        elif rep == "group":
            insts = [(g["id"], {"group": g["label"], "gid": g["id"]}) for g in study.groups
                     if study.variants(g["id"])]
        else:
            insts = [(None, {})]
        for iid, ctx in insts:
            f = dict(ctx, short_title=study.short_title, unit=study.price_unit, n=len(study.scenarios))
            title = sec["title"].format(**dict(f, year=""))
            if len(study.core) == 1 and sec.get("title_single"):
                title = sec["title_single"]
            if rep == "group":
                g = next(g for g in study.groups if g["id"] == iid)
                title = g.get("section_title", title)
            skey = sec["id"] + (":" + iid if iid else "")
            slides = []
            for sl in sec["slides"]:
                years = study.snapshot_years if "{year}" in sl["title"] else [None]
                if sl["id"] == "avg_day_price" and sec["id"] == "compare":
                    years = [None]
                for y in years:
                    ff = dict(f, year=y)
                    slides.append({"key": f"{skey}.{sl['id']}" + (f":{y}" if y else ""),
                                   "title": sl["title"].format(**ff),
                                   "tag": sl.get("tag", sec["tag"]).format(**ff),
                                   "spec": sl, "ctx": dict(ctx, year=y)})
            out.append({"key": skey, "title": title, "tag": sec["tag"].format(**dict(f, year="")),
                        "appendix": sec.get("appendix", False),
                        "divider": sec.get("divider", True), "slides": slides})
    return out


def to_markdown(study, sections):
    L = [f"# Report structure: {study.title}", "",
         "Tick `[x]` what to include and untick `[ ]` what to leave out. Unticking a section",
         "removes all its slides. Slides marked *guided* are built by the AI agent from data",
         "the standard files do not hold, so they need the extra input named beside them.", ""]
    n = 0
    has_hourly = bool(study.raw.get("hourly", {}).get("folder"))
    has_demand = bool(study.raw.get("demand", {}).get("file"))

    def default(sp):
        if "hourly_dispatch" in sp.get("needs", []) and not has_hourly:
            return False
        if "demand" in sp.get("needs", []) and not has_demand:
            return False
        return sp.get("default", True)
    for sec in sections:
        on = any(default(s["spec"]) for s in sec["slides"])
        if sec["divider"] and not sec["appendix"]:
            n += 1
        num = f"{n}. " if sec["divider"] and not sec["appendix"] else ""
        L.append(f"## [{'x' if on else ' '}] {num}{sec['title']} `{sec['key']}`")
        for s in sec["slides"]:
            sp = s["spec"]
            extra = ""
            if sp["builder"] == "guided":
                needs = ", ".join(x.replace("_", " ") for x in sp.get("needs", []))
                extra = f" *(guided, needs: {needs})*"
            elif "hourly_dispatch" in sp.get("needs", []) and not has_hourly:
                extra = " *(needs the hourly export: set [hourly] in study.toml)*"
            elif "demand" in sp.get("needs", []) and not has_demand:
                extra = " *(needs demand statistics: set [demand] file in study.toml)*"
            L.append(f"- [{'x' if default(sp) else ' '}] {s['title']} `{s['key']}`{extra}")
        L.append("")
    return "\n".join(L)


def read_selection(path):
    """Return the set of ticked slide keys in a structure.md file."""
    on, sec_on = set(), True
    for line in open(path, encoding="utf-8"):
        m = re.match(r"^##\s*\[( |x|X)\].*`([^`]+)`", line)
        if m:
            sec_on = m.group(1).lower() == "x"
            continue
        m = re.match(r"^\s*[-*]\s*\[( |x|X)\].*?`([^`]+)`", line)
        if m and sec_on and m.group(1).lower() == "x":
            on.add(m.group(2))
    return on
