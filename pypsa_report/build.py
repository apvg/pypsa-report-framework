"""Build a report: structure.md + study.toml + data -> versioned deck, data workbook, QA report."""
from pathlib import Path
import datetime as dt
import importlib.util
import json
import re
import openpyxl
from .config import load_catalogue, load_style, load_toml
from .deck import Deck
from .structure import expand, read_selection, to_markdown
from .validate import validate
from . import metrics as M

BUILDERS = {}


def slide(key):
    """Register a slide builder under 'section.slide' (catalogue ids)."""
    def deco(fn):
        BUILDERS[key] = fn
        return fn
    return deco


class Context:
    def __init__(self, study, results, style, deck):
        self.study, self.R, self.style, self.deck = study, results, style, deck
        self.auto, self.data = {}, []
        p = study.output_folder / "commentary.toml"
        self.override = load_toml(p) if p.exists() else {}
        self._cache = {}

    def text(self, key, **auto):
        """Auto-drafted text for a slide (message, bullets, note, heading), with any
        override from commentary.toml applied on top."""
        self.auto[key] = auto
        return dict(auto, **self.override.get(key, {}))

    def metric(self, name, sid):
        k = (name, sid)
        if k not in self._cache:
            R = self.R
            fn = {"avg": lambda: M.average_price(R.prices[sid]),
                  "arb": lambda: M.bess_arbitrage(R.prices[sid]),
                  "capture": lambda: M.capture_price(R, sid),
                  "cap": lambda: M.capacity_gw(R, sid),
                  "energy": lambda: M.energy_twh(R, sid),
                  "zero": lambda: M.hours_below(R.prices[sid], self.study.low_price),
                  "capped": lambda: M.hours_at_or_above(R.prices[sid], self.study.price_cap),
                  "cost": lambda: M.unit_cost(R, sid),
                  "reserve": lambda: M.reserve_margin(R, sid)}[name]
            self._cache[k] = fn()
        return self._cache[k]

    def colour(self, sc):
        if sc.get("colour"):
            return sc["colour"]
        base = self.study.scenario(sc["base"]) if sc.get("base") else sc
        if base.get("colour"):
            return base["colour"]
        core = self.study.core
        i = core.index(base)
        pal = self.style["scenario_colours"]
        std = [pal["low"], pal["mid"], pal["high"]] if len(core) == 3 else [pal["mid"]]
        return (std + pal["extra"])[i % (len(std) + len(pal["extra"]))]

    def record(self, key, title, header, rows):
        self.data.append((key, title, header, rows))

    def money(self, v, unit=False):
        if v is None:
            return "n/a"
        return f"{self.study.currency}{v:,.0f}" + (f"/{self.study.price_unit.split('/')[-1]}" if unit else "")


def next_version(study):
    out = study.output_folder
    vs = [int(m.group(1)) for f in out.glob(f"* {study.file_stem} v*.pptx")
          if (m := re.search(r" v(\d+)", f.name))]
    v = max(vs, default=0) + 1
    return v, f"{dt.date.today():%y%m%d} {study.file_stem} v{v}"


def _toml_dump(d):
    L = ["# Auto-drafted text for each slide. To change a slide's wording, copy its block into",
         "# commentary.toml in the same folder, edit it there, and build again.", ""]
    for key, t in d.items():
        L.append(f"[{json.dumps(key)}]")
        for k, v in t.items():
            if v is None:
                continue
            if isinstance(v, list):
                L.append(f"{k} = [")
                for it in v:
                    L.append("  " + (json.dumps(list(it), ensure_ascii=False) if isinstance(it, (list, tuple))
                                     else json.dumps(it, ensure_ascii=False)) + ",")
                L.append("]")
            else:
                L.append(f"{k} = {json.dumps(v, ensure_ascii=False)}")
        L.append("")
    return "\n".join(L)


def build(study, selection=None, log=print):
    from . import slides_core, slides_extra, slides_hourly  # noqa: F401  registers the built-in builders
    style = load_style()
    err, warn, R = validate(study)
    if err:
        raise SystemExit("Data validation failed:\n  " + "\n  ".join(err))
    root = Path(__file__).resolve().parent.parent
    for name in study.modules:                      # optional modules bring their own builders
        mfile = root / "modules" / name / "slides.py"
        if mfile.exists():
            spec = importlib.util.spec_from_file_location(f"module_{name}", mfile)
            mod = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(mod)
    custom = study.output_folder / "custom_slides.py"
    if custom.exists():
        spec = importlib.util.spec_from_file_location("custom_slides", custom)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
    sections = expand(study, load_catalogue())
    sfile = study.output_folder / "structure.md"
    if selection is None:
        if not sfile.exists():
            sfile.write_text(to_markdown(study, sections), encoding="utf-8")
        selection = read_selection(sfile)
    deck = Deck(study, style)
    ctx = Context(study, R, style, deck)
    todo, contents_slide, skipped = [], None, []
    for sec in sections:
        chosen = [s for s in sec["slides"] if s["key"] in selection]
        if not chosen:
            continue
        runnable = []
        for s in chosen:
            base = s["key"].split(":")[0].split(".")[0] + "." + s["spec"]["id"]
            fn = BUILDERS.get(s["key"]) or BUILDERS.get(base)
            if fn:
                runnable.append((s, fn))
            else:
                todo.append(s)
        if not runnable:
            continue
        div = deck.section(sec["title"], appendix=sec["appendix"]) if sec["divider"] else None
        made_any = False
        for s, fn in runnable:
            before = len(deck.built)
            made = fn(ctx, s)
            if made is False:
                del deck.built[before:]
                log(f"skipped {s['key']}: data not available")
                skipped.append(s["key"])
            else:
                made_any = True
                if s["spec"]["id"] == "contents":
                    contents_slide = deck.built[-1][0]
        if not made_any and div is not None:
            deck.remove(div)                # no empty section divider
    deck.fill_all()                         # stretch short slides to the content bottom
    if contents_slide is not None:
        slides_core.fill_contents(ctx, contents_slide)
    v, stem = next_version(study)
    out = study.output_folder / f"{stem} DRAFT.pptx"
    deck.finalize(out)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    used = set()
    for key, title, header, rows in ctx.data:
        name = re.sub(r"[^A-Za-z0-9_ ]", "_", key)[:28]
        i = 1
        while name in used:
            i += 1
            name = name[:26] + f"_{i}"
        used.add(name)
        ws = wb.create_sheet(name)
        ws.append([title])
        ws.append(header)
        for r in rows:
            ws.append(list(r))
    if ctx.data:
        wb.save(study.output_folder / f"{stem} data.xlsx")
    (study.output_folder / "commentary_auto.toml").write_text(_toml_dump(ctx.auto), encoding="utf-8")
    return {"deck": out, "version": v, "warnings": warn, "guided_todo": todo,
            "slides": len(deck.prs.slides), "skipped": skipped}
