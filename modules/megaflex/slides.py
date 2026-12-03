"""Megaflex tariff slides (South Africa only). Registered when "megaflex" is in modules.

Inputs: [megaflex] in study.toml (tariff_file, profiles_file, pv_column, wind_columns)
and the tariff file (default tariff_za_2026.toml in this folder).
"""
import pickle
import sys
from pathlib import Path
import openpyxl
from pypsa_report.build import slide
from pypsa_report.config import load_toml
from pypsa_report.deck import rgb
from pypsa_report.slides_core import new, labels, joinv
from pptx.util import Emu, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE))
import forecast as F  # noqa: E402

f0 = lambda v: f"{v:,.0f}"
PERIOD_COL = {"P": "F05945", "S": "F2C94C", "O": "5EAAA8"}
RATE_LABELS = [("HP", "High season peak"), ("HS", "High season standard"), ("HO", "High season off-peak"),
               ("LP", "Low season peak"), ("LS", "Low season standard"), ("LO", "Low season off-peak")]
TABLE = (320040, 1508760, 9235440, 4389120)


def _profiles(ctx, cfg):
    path = cfg.get("profiles_file")
    if not path:
        return None, None
    path = Path(path)
    cache = ctx.study.output_folder / "_cache" / "megaflex_profiles.pkl"
    stamp = (str(path), path.stat().st_mtime, cfg.get("pv_column"), tuple(cfg.get("wind_columns", [])))
    if cache.exists():
        d = pickle.loads(cache.read_bytes())
        if d["stamp"] == stamp:
            return d["pv"], d["wind"]
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[cfg["profiles_sheet"]] if cfg.get("profiles_sheet") else wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = list(next(it))
    num = lambda v: float(v) if isinstance(v, (int, float)) else 0.0
    pc = head.index(cfg["pv_column"]) if cfg.get("pv_column") in head else None
    wc = [head.index(c) for c in cfg.get("wind_columns", []) if c in head]
    pv, wind = [], []
    for r in it:
        if len(pv) >= 8760 or r[0] is None:
            break
        pv.append(num(r[pc]) if pc is not None else 0.0)
        wind.append(sum(num(r[i]) for i in wc) / len(wc) if wc else 0.0)
    wb.close()
    pv = pv if pc is not None and len(pv) == 8760 else None
    wind = wind if wc and len(wind) == 8760 else None
    cache.parent.mkdir(exist_ok=True)
    cache.write_bytes(pickle.dumps({"stamp": stamp, "pv": pv, "wind": wind}))
    return pv, wind


def mf(ctx):
    """Tariff inputs and the forecast for every core scenario, worked out once per build."""
    if "_megaflex" not in ctx._cache:
        st = ctx.study
        cfg = st.raw.get("megaflex", {})
        tar = load_toml(Path(cfg["tariff_file"]) if cfg.get("tariff_file") else HERE / "tariff_za_2026.toml")
        years = [y for y in st.years if y >= tar["base_year"]]
        m = st.raw["study"].get("main_scenario")
        main = st.scenario(m) if m else st.core[len(st.core) // 2]
        CL = F.clocks(tar, ctx.R.prices[main["id"]], years)
        pv, wind = _profiles(ctx, cfg)
        res = {c["id"]: F.forecast(tar, ctx.R.prices[c["id"]], years, CL, pv, wind) for c in st.core}
        ctx._cache["_megaflex"] = {"tar": tar, "years": years, "main": main, "CL": CL, "res": res,
                                   "has_pv": pv is not None, "has_wind": wind is not None, "cfg": cfg}
    return ctx._cache["_megaflex"]


def _new(ctx, s, t):
    return new(ctx, dict(s, tag=mf(ctx)["tar"]["text"].get("tag", s["tag"])), t)


def _fy(y):
    return f"{y}/{(y + 1) % 100:02d}"


def _text_table(ctx, s, rows, widths, message, note, shade_indented=True):
    t = ctx.text(s["key"], message=message, note=note)
    sl = _new(ctx, s, t)
    tb = ctx.deck.table(sl, TABLE, rows, widths=widths, size=9, aligns=["l"] * len(rows[0]), band=False)
    for ri, row in enumerate(rows):
        if ri and shade_indented and row[0].startswith("  "):
            for ci in range(len(row)):
                c = tb.cell(ri, ci)
                c.fill.solid(); c.fill.fore_color.rgb = rgb(ctx.style["colours"]["table_band"])
                if ci == 0:
                    for r in c.text_frame.paragraphs[0].runs:
                        r.font.bold = False
    if t.get("note"):
        ctx.deck.note(sl, t["note"], (283464, 5980000, 9326880, 230000))
    return sl


@slide("megaflex.method")
def method(ctx, s):
    d = mf(ctx)
    rows = [["Step", "What is applied", "Basis"]] + [[m["step"], m["applied"], m["basis"]] for m in d["tar"]["method"]]
    _text_table(ctx, s, rows, [1.9, 4.5, 2.9],
                "The forecast starts from today's tariff, applies the approved increases, then adds APV's assumptions",
                f"All values in real {d['tar']['base_label']} rand. Tariff years run from 1 April and are matched to the model year in which they start.")


@slide("megaflex.decisions")
def decisions(ctx, s):
    d = mf(ctx)
    if not d["tar"].get("decisions"):
        return False
    rows = [["Date", "Decision", "Effect on Megaflex"]] + [[m["date"], m["decision"], m["effect"]] for m in d["tar"]["decisions"]]
    _text_table(ctx, s, rows, [1.75, 4.4, 3.1], d["tar"]["text"].get("decisions_message", "Regulator decisions that set the tariff"),
                d["tar"]["text"].get("decisions_source"))


@slide("megaflex.baseline")
def baseline(ctx, s):
    d = mf(ctx)
    tar = d["tar"]
    by = tar["base_year"]
    e0 = tar["rates"]
    prev = tar.get("rates_previous_year")
    inc = sorted((int(a), b) for a, b in tar.get("approved_increases", {}).items())
    cols = ([(prev["label"], {k: prev[k] for k in F.K})] if prev else []) + [(tar["base_label"], e0)]
    nom = 1.0
    for y, i in inc:
        nom *= 1 + i
        cols.append((_fy(y), {k: e0[k] * nom for k in F.K}))
    last_y = inc[-1][0] if inc else by
    rl = F.real_factor(tar, last_y)
    avg = lambda e: F.wavg(tar, e)
    t = ctx.text(s["key"], message=f"Approved increases take the flat-load energy charge to R{avg(cols[-1][1]):,.0f}/MWh in {cols[-1][0]}, "
                                   f"which is R{avg(e0) * rl:,.0f}/MWh in {tar['base_label']} rand",
                 heading="What has been decided",
                 bullets=[f"Increase of {100 * i:.2f}% on all charges from 1 April {y}." for y, i in inc]
                 + ["Time-of-use periods and ratios stay as approved.",
                    f"Nothing is decided beyond March {last_y + 1}. The baseline holds the {_fy(last_y)} tariff flat in real terms."],
                 note=tar["text"].get("source"))
    sl = _new(ctx, s, t)
    ctx.deck.bar_chart(sl, (274320, 1536192, 3383280, 2651760), [c[0] for c in cols],
                       [("Energy charge", [avg(c[1]) for c in cols], ctx.style["colours"]["brand_green"])],
                       stacked=False, legend=False, title="Energy charge for a flat load (R/MWh, nominal)", ymin=0, data_labels=True, decimals=0)
    hdr = ["Charge", "Unit"] + [c[0] for c in cols] + [f"{cols[-1][0]} in\n{tar['base_label']} rand"]
    rows = [hdr]
    for k, lab in RATE_LABELS:
        rows.append(["Energy: " + lab.lower(), "R/MWh"] + [f0(c[1][k]) for c in cols] + [f0(e0[k] * rl)])
    rows.append(["Energy: flat-load average", "R/MWh"] + [f0(avg(c[1])) for c in cols] + [f0(avg(e0) * rl)])
    oc = tar.get("other_charges", {})
    if oc:
        pre = [f0(oc["legacy_charge_previous"])] if prev else []
        rows.append(["Legacy charge", "R/MWh"] + pre + [f0(oc["legacy_charge"] * (cols[i][1]["HP"] / e0["HP"])) for i in range(len(pre), len(cols))] + [f0(oc["legacy_charge"] * rl)])
        pre = [f"{oc['capacity_charge_previous']:.2f}"] if prev else []
        rows.append(["Generation capacity charge", "R/kVA/month"] + pre + [f"{oc['capacity_charge'] * (cols[i][1]['HP'] / e0['HP']):.2f}" for i in range(len(pre), len(cols))] + [f"{oc['capacity_charge'] * rl:.2f}"])
    ctx.deck.table(sl, (3794760, 1536192, 5760720, 0), rows, widths=[2.5, 1.0] + [0.8] * len(cols) + [1.0], size=9,
                   aligns=["l", "l"] + ["r"] * (len(cols) + 1), row_height=4300000 // 11)
    ctx.deck.bullets(sl, (283464, 4279392, 3429000, 1600000), t["bullets"], heading=t.get("heading"), size=10)
    if t.get("note"):
        ctx.deck.note(sl, t["note"], (283464, 5990000, 9326880, 230000))
    ctx.record(s["key"], "Megaflex baseline", hdr, rows[1:])


@slide("megaflex.rebalancing")
def rebalancing(ctx, s):
    d = mf(ctx)
    tar = d["tar"]
    reb, oc = tar.get("rebalancing"), tar.get("other_charges", {})
    if not reb or not oc.get("capacity_charge"):
        return False
    ry, cut = reb["year"], reb["energy_cut"]
    rl = F.real_factor(tar, ry - 1)
    g0 = oc["capacity_charge"] * rl
    g1 = g0 / oc["capacity_share_of_proposal"]
    e0 = tar["rates"]
    av = F.wavg(tar, e0) * rl
    t = ctx.text(s["key"], message=f"From {_fy(ry)} the capacity charge rises to about R{g1:,.0f}/kVA/month and energy rates fall {100 * cut:.1f}% in real terms",
                 heading="Why and how",
                 bullets=["Fixed generation costs are recovered almost entirely per kWh today.",
                          f"The capacity charge is at {100 * oc['capacity_share_of_proposal']:.0f}% of the Eskom proposal to {_fy(ry - 1)}.",
                          f"APV assumes the full proposal applies from {_fy(ry)}.",
                          "High load factor customers gain. At low load factors the customer pays more."],
                 note="Supply above 132 kV. Load factor effect assumes a flat consumption profile and notified demand equal to peak demand.")
    sl = _new(ctx, s, t)
    cats = [_fy(y) for y in range(tar["base_year"], ry + 2)]
    vals = [oc["capacity_charge"] * F.real_factor(tar, y) / (oc["capacity_share_of_proposal"] if y >= ry else 1) for y in range(tar["base_year"], ry + 2)]
    ctx.deck.bar_chart(sl, (274320, 1536192, 4023360, 2743200), cats, [("Generation capacity charge", vals, ctx.style["colours"]["brand_green"])],
                       stacked=False, legend=False, title=f"Generation capacity charge (R/kVA/month, {tar['base_label']} rand)", ymin=0,
                       data_labels=True, decimals=1)
    rows = [[f"R/MWh, {tar['base_label']} rand", f"Baseline\n{_fy(ry - 1)}", f"After rebalancing\n{_fy(ry)}", "Change"]]
    for k, lab in RATE_LABELS:
        a = e0[k] * rl
        rows.append([lab, f0(a), f0(a * (1 - cut)), f0(-a * cut)])
    rows.append(["Flat-load average", f0(av), f0(av * (1 - cut)), f0(-av * cut)])
    ctx.deck.table(sl, (4480560, 1536192, 5074920, 2743200), rows, widths=[1.7, 1.2, 1.3, 0.9], size=9)
    dg = (g1 - g0) * 12 / 8.76
    lfs = (1, .7, .4, .3)
    rows2 = [["Net effect by load factor (R/MWh)"] + [f"{100 * x:.0f}%" for x in lfs],
             ["Higher capacity charge"] + [f"+{dg / x:,.0f}" for x in lfs],
             ["Lower energy rates (flat profile)"] + [f"{-av * cut:,.0f}"] * 4,
             ["Net change"] + [f"{dg / x - av * cut:+,.0f}" for x in lfs]]
    ctx.deck.table(sl, (283464, 4434840, 4023360, 1400000), rows2, widths=[2.4, .8, .8, .8, .8], size=9)
    ctx.deck.bullets(sl, (4480560, 4389120, 5074920, 1600000), t["bullets"], heading=t.get("heading"), size=10)
    ctx.deck.note(sl, t["note"], (283464, 6000000, 9326880, 230000))


@slide("megaflex.tou_reviews")
def tou_reviews(ctx, s):
    d = mf(ctx)
    CL = d["CL"]
    revs = [r for r in CL if r and (not d["tar"].get("hold_periods_after") or r <= d["tar"]["hold_periods_after"])][:3]
    if not revs:
        return False
    t = ctx.text(s["key"], message="Midday becomes off-peak at the first review and the peak moves to the evening",
                 heading="Reading the strips",
                 bullets=[f"Each review ranks the 24 hours on {d['main']['label']} prices for the {d['tar'].get('review_lookback_years', 3)} years before it.",
                          "The hour count is unchanged from today's tariff for each day type.",
                          "Saturdays and Sundays follow the same rule."],
                 note="Hour shown is the hour starting. Definitions are held after the last review shown.")
    sl = _new(ctx, s, t)
    X, Y, W, LW = 320040, 1508760, 9235440, 1920240
    cw = (W - LW) // 24
    names = [(0, "Today")] + [(r, f"From {r}") for r in revs]
    nrow = 2 * (1 + len(names))
    tb = sl.shapes.add_table(nrow, 25, Emu(X), Emu(Y), Emu(LW + cw * 24), Emu(320040 * nrow)).table
    tb.columns[0].width = Emu(LW)
    for i in range(24):
        tb.columns[i + 1].width = Emu(cw)
    G = ctx.style["colours"]["brand_green"]

    def cell(c, text, fill, col=None, size=8, align=PP_ALIGN.CENTER):
        c.text = ""
        p = c.text_frame.paragraphs[0]; p.alignment = align
        r = p.add_run(); r.text = text; r.font.size = Pt(size); r.font.bold = True
        if col:
            r.font.color.rgb = rgb(col)
        c.fill.solid(); c.fill.fore_color.rgb = rgb(fill)
        c.margin_left = c.margin_right = Emu(45720); c.margin_top = c.margin_bottom = Emu(18288)
        c.vertical_anchor = MSO_ANCHOR.MIDDLE
    ri = 0
    for sea, lab in (("H", "Weekday, high demand season"), ("L", "Weekday, low demand season")):
        cell(tb.cell(ri, 0), lab, G, "FFFFFF", 9, PP_ALIGN.LEFT)
        for h in range(24):
            cell(tb.cell(ri, h + 1), f"{h:02d}", G, "FFFFFF")
        ri += 1
        for rv, nm in names:
            cell(tb.cell(ri, 0), nm, "FFFFFF", None, 9, PP_ALIGN.LEFT)
            for h, c_ in enumerate(CL[rv][f"{sea}_wd"]):
                cell(tb.cell(ri, h + 1), c_, PERIOD_COL[c_], "FFFFFF" if c_ != "S" else "404040")
            ri += 1
    for r in tb.rows:
        r.height = Emu(320040)
    lx, ly = X, Y + 320040 * nrow + 91440
    for lab, k in (("P  Peak", "P"), ("S  Standard", "S"), ("O  Off-peak", "O")):
        b = sl.shapes.add_shape(1, Emu(lx), Emu(ly), Emu(1280160), Emu(228600))
        b.fill.solid(); b.fill.fore_color.rgb = rgb(PERIOD_COL[k]); b.line.fill.background()
        tf = b.text_frame; tf.margin_top = tf.margin_bottom = 0
        r = tf.paragraphs[0].add_run(); r.text = lab; r.font.size = Pt(9); r.font.bold = True
        r.font.color.rgb = rgb("FFFFFF" if k != "S" else "404040")
        lx += 1371600
    ctx.deck.bullets(sl, (4572000, ly - 45720, 4983480, 1200000), t["bullets"], heading=t.get("heading"), size=10)
    ctx.deck.note(sl, t["note"], (283464, 6000000, 9326880, 230000))
    ctx.record(s["key"], "Time-of-use periods", ["From", "Day type"] + [f"{h:02d}" for h in range(24)],
               [[nm, k] + list(CL[rv][k]) for rv, nm in names for k in sorted(CL[rv])])


@slide("megaflex.energy_cost")
def energy_cost(ctx, s):
    d = mf(ctx)
    tar, ys, core = d["tar"], d["years"], ctx.study.core
    M = d["res"][d["main"]["id"]]
    ref, n = tar["energy_reference_year"], tar.get("energy_average_years", 5)
    fy = [sum(M[k]["model"] for k in range(max(ref, y - n + 1), y + 1)) / len(range(max(ref, y - n + 1), y + 1)) if y >= ref else M[y]["model"] for y in ys]
    add = lambda c, y: d["res"][c["id"]][y]["level"] - d["res"][c["id"]][y]["ereg"]
    first = next((y for y in ys if add(d["main"], y) > 10), None)
    y1 = ys[-1]
    t = ctx.text(s["key"], message=f"The rise in APV prices is passed into the tariff as a {n}-year average: "
                                   f"R{add(d['main'], y1):,.0f}/MWh by {y1} in {d['main']['label']}",
                 heading="How the driver works",
                 bullets=[f"The tariff moves by the rand rise in the {n}-year average of the APV price since {ref}. Cost changes are recovered over several years, not in one step.",
                          "A fall in the average is not passed through.",
                          (f"Before {first} there is almost no change, because APV prices are flat." if first else "APV prices do not rise above the reference year, so nothing is passed through."),
                          f"By {y1} the change is " + joinv(f"R{add(c, y1):,.0f}" for c in core) + f"/MWh in {labels(core)}."],
                 note="Real rand. Years before the reference year are left out of the average.")
    sl = _new(ctx, s, t)
    pal = ctx.style["series_colours"]
    ctx.deck.line_chart(sl, (274320, 1536192, 5852160, 3017520), ys,
                        [("APV average hourly price", [M[y]["model"] for y in ys], ctx.colour(d["main"])),
                         (f"{n}-year average of APV price", fy, ctx.style["colours"]["brand_red"])],
                        title=f"{d['main']['label']}: APV price and {n}-year average (R/MWh)")
    yy = [y for y in ctx.study.table_years if y in ys and y > ref][-8:]
    rows = [["Energy cost change passed into the tariff (R/MWh)"] + [str(y) for y in yy]]
    rows += [[c["label"]] + [f0(add(c, y)) for y in yy] for c in core]
    ctx.deck.table(sl, (320040, 4663440, 9235440, 1000000), rows, widths=[3.2] + [1] * len(yy), size=9)
    ctx.deck.bullets(sl, (6217920, 1621013, 3383280, 3000000), t["bullets"], heading=t.get("heading"), size=10)
    ctx.deck.note(sl, t["note"], (283464, 5990000, 9326880, 230000))
    ctx.record(s["key"], "Energy cost change R/MWh", ["Scenario"] + ys, [[c["label"]] + [round(add(c, y), 1) for y in ys] for c in core])


@slide("megaflex.rates")
def rates(ctx, s):
    d = mf(ctx)
    ys, M = d["years"], d["res"][d["main"]["id"]]
    top = max(M[y][k] for y in ys for k in F.K)
    ymax = (int(top / 1000) + 1) * 1000
    y0, y1 = ys[0], ys[-1]
    t = ctx.text(s["key"], message=f"The flat-load average moves from R{M[y0]['flat']:,.0f}/MWh in {y0} to R{M[y1]['flat']:,.0f}/MWh in {y1} ({d['main']['label']})",
                 note="Period definitions change at each review, so a rate after a review applies to different hours than before it.")
    sl = _new(ctx, dict(s, title=s["title"].replace("{main}", d["main"]["label"])), t)
    col = {"P": "F05945", "S": "E0A800", "O": "5EAAA8"}
    for box, sea, ttl in (((274320, 1508760, 4617720, 3017520), "H", "High demand season (R/MWh)"),
                          ((5010912, 1508760, 4617720, 3017520), "L", "Low demand season (R/MWh)")):
        ctx.deck.line_chart(sl, box, ys, [(nm, [M[y][sea + k] for y in ys], col[k]) for k, nm in (("P", "Peak"), ("S", "Standard"), ("O", "Off-peak"))],
                            title=ttl, ymax=ymax)
    ty = [y for y in ctx.study.table_years if y in ys][-7:]
    rows = [[f"R/MWh, real {d['tar']['base_label']}"] + [str(y) for y in ty]]
    for k, lab in RATE_LABELS + [("flat", "Average for a flat load")]:
        rows.append([lab] + [f0(M[y][k]) for y in ty])
    ctx.deck.table(sl, (320040, 4572000, 9235440, 1380000), rows, widths=[2.4] + [1] * len(ty), size=8)
    ctx.deck.note(sl, t["note"], (283464, 5990000, 9326880, 230000))
    ctx.record(s["key"], "Rates R/MWh", ["Rate"] + ys, [[lab] + [round(M[y][k], 1) for y in ys] for k, lab in RATE_LABELS + [("flat", "Flat load")]])


PERIODS = None


def _periods(d):
    ys, CL = d["years"], d["CL"]
    marks = sorted({d["tar"]["rebalancing"]["year"]} | {r for r in CL if r}) if d["tar"].get("rebalancing") else sorted(r for r in CL if r)
    marks = [m for m in marks if m in ys]
    per, prev = [], ys[1]
    for m in marks:
        if m > prev:
            per.append((f"{prev}-{(m - 1) % 100:02d}" if m - 1 > prev else str(prev), list(range(prev, m))))
        per.append((str(m), [m]))
        prev = m + 1
    if prev <= ys[-1]:
        per.append((f"{prev}-{ys[-1] % 100:02d}" if ys[-1] > prev else str(prev), list(range(prev, ys[-1] + 1))))
    return per


@slide("megaflex.combined")
def combined(ctx, s):
    d = mf(ctx)
    tar, ys, M = d["tar"], d["years"], d["res"][d["main"]["id"]]
    per = _periods(d)[:11]

    def tab(col, title):
        dr = F.drivers(tar, M, col, ys)
        pc = lambda v: "-" if abs(v) < 0.0005 else f"{v * 100:+.1f}%"
        rows = [[title] + [n for n, _ in per]]
        for lab, c in (("Approved increase above inflation", "nersa"), ("Fixed charge rebalancing", "rebal"),
                       ("Time-of-use periods and rate structure", "tou"), ("Energy cost change (APV prices)", "energy"), ("Total change, real", "total")):
            vals = []
            for _, yy in per:
                f = 1.0
                for y in yy:
                    f *= 1 + dr[y][c]
                vals.append(pc(f - 1))
            rows.append([lab] + vals)
        rows.append(["Energy charge at end of period (R/MWh)"] + [f0(dr[yy[-1]]["value"]) for _, yy in per])
        return rows
    t = ctx.text(s["key"], message="From the approved baseline the energy charge moves with three APV drivers: rebalancing, time-of-use reviews and energy cost",
                 note=f"Real {tar['base_label']} rand; add inflation of {100 * tar['inflation']:.1f}% a year for nominal values. Multi-year columns show the compounded change.")
    sl = _new(ctx, s, t)
    w = [3.3] + [1] * len(per)
    tabs = ([("pv", f"{d['main']['label']}: offset by solar")] if d["has_pv"] else []) + [("flat", f"{d['main']['label']}: flat load")]
    y = 1508760
    for col, title in tabs:
        rows = tab(col, title)
        tb = ctx.deck.table(sl, (320040, y, 9235440, 1940000), rows, widths=w, size=8)
        for ri in (5, 6):
            for c in tb.rows[ri].cells:
                for r in c.text_frame.paragraphs[0].runs:
                    r.font.bold = True
        ctx.record(s["key"], title, rows[0], rows[1:])
        y += 2101240
    ctx.deck.note(sl, t["note"], (283464, 5640000 if len(tabs) == 2 else 3600000, 9326880, 230000))


@slide("megaflex.pathways")
def pathways(ctx, s):
    d = mf(ctx)
    ys, core, res = d["years"], ctx.study.core, d["res"]
    A = "chart_text"
    ms = [y for y in (2035, 2040, 2050) if y in ys] or [ys[len(ys) // 2], ys[-1]]
    three = lambda y: joinv(f"R{res[c['id']][y]['flat']:,.0f}" for c in core)
    M = res[d["main"]["id"]]
    y1 = ys[-1]
    lo, hi = min(res[c["id"]][y1]["flat"] for c in core), max(res[c["id"]][y1]["flat"] for c in core)
    t = ctx.text(s["key"], message=f"For a flat load the energy charge is R{M[ms[0]]['flat']:,.0f}/MWh in {ms[0]} and reaches R{lo:,.0f} to R{hi:,.0f}/MWh by {y1}",
                 heading="Reading the chart",
                 bullets=[f"{ys[0]}: R{M[ys[0]]['flat']:,.0f}/MWh. {ys[1]}: R{M[ys[1]]['flat']:,.0f}/MWh after the approved increase."]
                 + [f"{y}: {three(y)}/MWh in {labels(core)}." for y in ms]
                 + ["The tariff stays well above the model price by design: it recovers costs that the marginal price does not.",
                    "The legacy charge and the subsidies are on top of these rates."],
                 note="Model price is the simple average of hourly prices. Decreases in the energy cost average are not passed through. Real rand.")
    sl = _new(ctx, s, t)
    ser = [(f"Tariff: {c['label']}", [res[c["id"]][y]["flat"] for y in ys], ctx.colour(c)) for c in core] + \
          [(f"Model price: {c['label']}", [res[c["id"]][y]["model"] for y in ys], ctx.colour(c), True) for c in core]
    top = sorted(max(x[1]) for x in ser)
    ctx.deck.line_chart(sl, ctx.deck.box(A, "chart"), ys, ser, title="Energy charge for a flat load and model average price (R/MWh)",
                        ymax=(int(top[-1] * 1.1 / 500) + 1) * 500 if top[-1] < 3 * top[len(core) - 1] else (int(top[len(core) - 1] * 1.5 / 500) + 1) * 500)
    ctx.deck.bullets(sl, ctx.deck.box(A, "text"), t["bullets"], heading=t.get("heading"), size=10.5)
    ctx.deck.note(sl, t["note"], (283464, 5990000, 9326880, 230000))
    ctx.record(s["key"], "Energy charge R/MWh", ["Series"] + ys, [[x[0]] + [round(v, 1) for v in x[1]] for x in ser])


@slide("megaflex.offset")
def offset(ctx, s):
    d = mf(ctx)
    if not d["has_pv"]:
        return False
    ys, core, res = d["years"], ctx.study.core, d["res"]
    M = res[d["main"]["id"]]
    revs = [r for r in d["CL"] if r]
    r0 = revs[0] if revs else ys[len(ys) // 2]
    r1 = revs[1] if len(revs) > 1 else r0
    cutp = 100 * (1 - M[r1]["pv"] / M[r0 - 1]["pv"])
    bl = [f"In {ys[0]} a solar plant offsets R{M[ys[0]]['pv']:,.0f}/MWh of energy charge against a flat-load average of R{M[ys[0]]['flat']:,.0f}/MWh.",
          f"After the {r0} review this is R{M[r0]['pv']:,.0f}/MWh, and R{M[r1]['pv']:,.0f}/MWh in {r1}.",
          f"Solar still offsets more under the tariff than it earns in the model: the solar-weighted model price is R{M[r1]['model_pv']:,.0f}/MWh in {r1}."]
    ser = [("Flat load", [M[y]["flat"] for y in ys], ctx.style["colours"]["brand_green"]),
           ("Weighted by solar output", [M[y]["pv"] for y in ys], "E0A800")]
    if d["has_wind"]:
        ser.append(("Weighted by wind output", [M[y]["wind"] for y in ys], ctx.style["colours"]["brand_teal"]))
        bl.append(f"Wind offsets R{M[r1]['wind']:,.0f}/MWh in {r1}, close to the flat-load average.")
    t = ctx.text(s["key"], message=f"Solar output offsets {abs(cutp):.0f}% {'less' if cutp > 0 else 'more'} energy charge after the {r0} and {r1} reviews" + (", and wind keeps its value" if d["has_wind"] else ""),
                 heading="Reading the chart", bullets=bl,
                 note=d["cfg"].get("profiles_note", "Energy charge only, before legacy charge and subsidies. Real rand."))
    sl = _new(ctx, s, t)
    ctx.deck.line_chart(sl, (274320, 1536192, 5303520, 3200400), ys, ser, title=f"{d['main']['label']}: energy charge by profile (R/MWh)")
    ty = [y for y in sorted({ys[0], r0 - 1, r0, r1, 2040, ys[-1]}) if y in ys][:6]
    rows = [[f"R/MWh, real {d['tar']['base_label']}"] + [str(y) for y in ty], [f"Flat load: {d['main']['label']}"] + [f0(M[y]["flat"]) for y in ty]]
    rows += [[f"Solar: {c['label']}"] + [f0(res[c["id"]][y]["pv"]) for y in ty] for c in core]
    if d["has_wind"]:
        rows.append([f"Wind: {d['main']['label']}"] + [f0(M[y]["wind"]) for y in ty])
    ctx.deck.table(sl, (320040, 4846320, 9235440, 1060000), rows, widths=[2.4] + [1] * len(ty), size=8)
    ctx.deck.bullets(sl, (5669280, 1621013, 3931920, 3100000), t["bullets"], heading=t.get("heading"), size=10.5)
    ctx.deck.note(sl, t["note"], (283464, 5990000, 9326880, 230000))
    ctx.record(s["key"], "Offset R/MWh", ["Series"] + ys, [[x[0]] + [round(v, 1) for v in x[1]] for x in ser])
