"""Built-in slides: analytics, reserves, all-scenario tables, conclusions and appendix."""
from .build import slide
from .slides_core import (new, labels, joinv, milestone_years, lines, cap, series_of,
                          techs_present, _three, PV, WIND)
from . import metrics as M

f0 = lambda v: "-" if v is None else f"{v:,.0f}"
low = lambda t: t if any(w.isupper() and len(w) > 1 for w in t.split()) else t.lower()   # keeps PV, BESS, CSP


# ------------------------------------------------------------------ analytics
@slide("analytics.price_range")
def price_range(ctx, s):
    st = ctx.study
    A = "widechart_table_text"
    allp = [sc for sc in st.scenarios if sc["id"] in ctx.R.prices]
    if len(allp) < 2:
        return False                        # a range needs at least two scenarios
    col = ctx.style["series_colours"]
    hi = [max(ctx.metric("avg", sc["id"]).get(y) for sc in allp) for y in st.years]
    lo = [min(ctx.metric("avg", sc["id"]).get(y) for sc in allp) for y in st.years]
    y1 = st.years[-1]
    t = ctx.text(s["key"], message=f"Across all {len(allp)} scenarios the average price in {y1} ranges from {ctx.money(lo[-1])} to {ctx.money(hi[-1], True)}",
                 bullets=[f"{y}: {ctx.money(lo[st.years.index(y)])} to {ctx.money(hi[st.years.index(y)])} per MWh." for y in milestone_years(st)])
    sl = new(ctx, s, t)
    core = st.core
    ser = [(f"Highest of {len(allp)}", hi, col["neutral_dark"], True)] + \
          [(c["label"], series_of(ctx, "avg", c["id"]), ctx.colour(c)) for c in reversed(core)] + \
          [(f"Lowest of {len(allp)}", lo, col["neutral_light"], True)]
    ctx.deck.line_chart(sl, ctx.deck.box(A, "chart"), st.years, ser, title=f"Average price ({st.price_unit})", ymax=cap([x[1] for x in ser]))
    ctx.record(s["key"], "Price range", ["Series"] + st.years, [[x[0]] + list(x[1]) for x in ser])
    ty = st.table_years[-6:]
    rows = [[st.price_unit] + [str(y) for y in ty], ["Highest"] + [f0(hi[st.years.index(y)]) for y in ty]]
    rows += [[c["label"]] + [f0(ctx.metric("avg", c["id"]).get(y)) for y in ty] for c in reversed(core)]
    rows.append(["Lowest"] + [f0(lo[st.years.index(y)]) for y in ty])
    rows.append(["Range"] + [f0(hi[st.years.index(y)] - lo[st.years.index(y)]) for y in ty])
    box = ctx.deck.box(A, "table")
    ctx.deck.table(sl, box, rows, widths=[1.7] + [1] * len(ty), row_height=min(300000, box[3] // len(rows)))
    ctx.deck.bullets(sl, ctx.deck.box(A, "text"), t["bullets"], size=10)


@slide("analytics.zero_cap_hours")
def zero_cap_hours(ctx, s):
    st = ctx.study
    A = "two_charts_text"
    core = st.core
    y1 = st.years[-1]
    z = lambda c, y: f"{ctx.metric('zero', c['id']).get(y, 0):,.0f}"
    bl = [f"Hours below {st.low_price:,.0f} {st.price_unit} in {y}: {_three(ctx, z, y)} in {labels(core)}." for y in milestone_years(st)]
    if st.price_cap:
        k = lambda c, y: f"{ctx.metric('capped', c['id']).get(y, 0):,.0f}"
        bl.append(f"Hours at or above {st.price_cap:,.0f} in {y1}: {_three(ctx, k, y1)}.")
    t = ctx.text(s["key"], message=f"Hours below {st.low_price:,.0f} {st.price_unit} in {y1}: {_three(ctx, z, y1)} in {labels(core)}", bullets=bl)
    sl = new(ctx, s, t)
    lines(ctx, sl, ctx.deck.box(A, "chart1"), core, lambda sc: series_of(ctx, "zero", sc["id"]), title=f"Hours below {st.low_price:,.0f} {st.price_unit}")
    if st.price_cap:
        lines(ctx, sl, ctx.deck.box(A, "chart2"), core, lambda sc: series_of(ctx, "capped", sc["id"]),
              title=f"Hours at or above {st.price_cap:,.0f} {st.price_unit}")
    ctx.deck.bullets(sl, ctx.deck.box(A, "text"), t["bullets"], size=10.5)


def _main(ctx):
    st = ctx.study
    return st.scenario(st.raw["study"].get("main_scenario", st.core[len(st.core) // 2]["id"]))


@slide("analytics.capture_by_tech")
def capture_by_tech(ctx, s):
    st = ctx.study
    A = "widechart_table_text"
    m = _main(ctx)
    capt = ctx.metric("capture", m["id"])
    en = ctx.metric("energy", m["id"])
    kind = {t["name"]: t.get("kind", "generation") for t in st.technologies}
    y1 = st.years[-1]
    techs = [t for t in techs_present(ctx, [m["id"]], "energy") if kind[t] in ("generation", "storage")
             and max(en[t].get(y, 0) for y in st.years) > 1.0]
    cols = ctx.style["technology_colours"]
    best = sorted([t for t in techs if capt[t].get(y1)], key=lambda t: capt[t][y1])
    t = ctx.text(s["key"], message=f"{m['label']}: in {y1} capture prices range from {ctx.money(capt[best[0]][y1])} for {low(best[0])} "
                 f"to {ctx.money(capt[best[-1]][y1])} per MWh for {low(best[-1])}",
                 bullets=[f"{x}: {ctx.money(capt[x].get(y1))} per MWh in {y1}, against an average price of {ctx.money(ctx.metric('avg', m['id']).get(y1))}." for x in (best[0], best[-1])],
                 note="Capture price is the revenue of the technology divided by its energy. Storage is shown at its discharge revenue.")
    sl = new(ctx, s, t)
    ser = [("Average price", series_of(ctx, "avg", m["id"]), "000000", True)] + \
          [(x, [capt[x].get(y) for y in st.years], cols.get(x, "7F7F7F")) for x in techs]
    ctx.deck.line_chart(sl, ctx.deck.box(A, "chart"), st.years, ser, title=f"{m['label']}: capture price ({st.price_unit})",
                        ymax=cap([x[1] for x in ser]))
    ctx.record(s["key"], "Capture price by technology", ["Series"] + st.years, [[x[0]] + list(x[1]) for x in ser])
    ty = st.table_years[-6:]
    rows = [[st.price_unit] + [str(y) for y in ty], ["Average price"] + [f0(ctx.metric("avg", m["id"]).get(y)) for y in ty]]
    rows += [[x] + [f0(capt[x].get(y)) for y in ty] for x in techs]
    box = ctx.deck.box(A, "table")
    ctx.deck.table(sl, box, rows, widths=[1.7] + [1] * len(ty), row_height=min(230000, (box[3] + 1500000) // len(rows)))
    if t.get("note"):
        ctx.deck.note(sl, t["note"])


@slide("analytics.battery_revenue")
def battery_revenue(ctx, s):
    st = ctx.study
    A = "widechart_table_text"
    core = [c for c in st.core if "charge_cost" in ctx.R.links[c["id"]]]
    tech = st.raw["study"].get("battery_technology", "Utility BESS")
    if not core:
        return False

    def net(sid):
        rev = ctx.R.by_tech(sid, "captured_revenue").get(tech, {})
        chg = ctx.R.by_tech(sid, "charge_cost").get(tech, {})
        capm = ctx.R.by_tech(sid, "installed_capacity").get(tech, {})
        return [(1000.0 * (rev.get(y, 0) - abs(chg.get(y, 0))) / capm[y]) if capm.get(y, 0) > 1 else None for y in st.years]
    data = {c["id"]: net(c["id"]) for c in core}
    y1 = st.years[-1]
    v = lambda c, y: f0(data[c["id"]][st.years.index(y)])
    t = ctx.text(s["key"], message=f"{tech} earns a net arbitrage margin of {st.currency}{_three(ctx, v, y1)} thousand per MW in {y1} in {labels(core)}",
                 bullets=[f"{y}: {st.currency}{_three(ctx, v, y)} thousand per MW a year." for y in milestone_years(st)],
                 note=f"Net margin is discharge revenue minus charging cost, divided by installed MW, in thousand {st.currency} per MW a year. Energy arbitrage only.")
    sl = new(ctx, s, t)
    lines(ctx, sl, ctx.deck.box(A, "chart"), core, lambda sc: data[sc["id"]],
          title=f"{tech}: net arbitrage margin ({st.currency} thousand per MW a year)", ymax=cap(list(data.values())))
    ty = st.table_years[-6:]
    rows = [[f"{st.currency} thousand/MW"] + [str(y) for y in ty]]
    rows += [[c["label"]] + [f0(data[c["id"]][st.years.index(y)]) for y in ty] for c in core]
    box = ctx.deck.box(A, "table")
    ctx.deck.table(sl, box, rows, widths=[1.9] + [1] * len(ty), row_height=min(300000, box[3] // len(rows)))
    ctx.deck.bullets(sl, ctx.deck.box(A, "text"), t["bullets"], size=ctx.style["fonts"]["bullet_small"])
    if t.get("note"):
        ctx.deck.note(sl, t["note"])


@slide("analytics.cost_recovery")
def cost_recovery(ctx, s):
    st = ctx.study
    A = "three_charts_table_text"
    m = _main(ctx)
    if "total_cost" not in ctx.R.links[m["id"]]:
        return False
    cost, capt = ctx.metric("cost", m["id"]), ctx.metric("capture", m["id"])
    kind = {t["name"]: t.get("kind", "generation") for t in st.technologies}
    en = ctx.metric("energy", m["id"])
    ms = milestone_years(st)[:3]
    techs = [t for t in techs_present(ctx, [m["id"]], "energy") if kind[t] == "generation"
             and max(en[t].get(y, 0) for y in ms) > 1.0][:6]
    col = ctx.style["series_colours"]
    y1 = ms[-1]
    ok = [t for t in techs if cost[t].get(y1) and capt[t].get(y1) and capt[t][y1] >= cost[t][y1]]
    short = [t for t in techs if cost[t].get(y1) and capt[t].get(y1) and capt[t][y1] < cost[t][y1]]
    t = ctx.text(s["key"], message=f"{m['label']} in {y1}: " + (f"{joinv(ok)} cover their modelled cost" if ok else "no technology covers its modelled cost")
                 + (f"; {joinv(short)} do not" if short else ""),
                 bullets=["Unit cost is the modelled annual cost divided by energy produced. Plants with no fixed cost in the model show variable cost only."])
    sl = new(ctx, s, t, draft_flag="DRAFT: cost basis to confirm")
    for i, y in enumerate(ms):
        ser = [("Unit cost", [cost[x].get(y) for x in techs], col["unit_cost"]),
               ("Capture price", [capt[x].get(y) for x in techs], col["average_price"])]
        ctx.deck.bar_chart(sl, ctx.deck.box(A, f"chart{i + 1}"), techs, ser, stacked=False,
                           title=f"{m['label']} {y} ({st.price_unit})", ymin=0, decimals=0)
        ctx.record(s["key"], f"{y}", ["Series"] + techs, [[n] + v for n, v, _ in ser])
    rows = [[st.price_unit] + [f"{x} {y}" for y in ms for x in ("Cost", "Capture")]]
    for x in techs:
        rows.append([x] + [f0(d[x].get(y)) for y in ms for d in (cost, capt)])
    box = ctx.deck.box(A, "table")
    ctx.deck.table(sl, (box[0], box[1], box[2], 0), rows, widths=[1.8] + [1] * (len(rows[0]) - 1), row_height=min(200000, 1200000 // len(rows)))
    tb = ctx.deck.box(A, "text")
    ctx.deck.bullets(sl, (tb[0], 5692444, tb[2], 424107), t["bullets"], size=9)


# ------------------------------------------------------------------ reserves
@slide("reserves.margin")
def reserves_margin(ctx, s):
    st = ctx.study
    core = st.core
    if ctx.metric("reserve", core[0]["id"]) is None:
        return False
    A = "chart_text"
    rm = {c["id"]: ctx.metric("reserve", c["id"]) for c in core}
    pct = lambda c, y: f"{100 * rm[c['id']][y]['margin']:.0f}%"
    ms = milestone_years(st)
    target = st.reserves.get("target_margin")
    bl = [f"{y}: {_three(ctx, pct, y)} in {labels(core)}, against a peak demand of {rm[core[0]['id']][y]['peak']:,.1f} GW." for y in ms]
    if target is not None:
        for c in core:
            below = [y for y in st.years if y in rm[c["id"]] and rm[c["id"]][y]["margin"] < target]
            bl.append(f"{c['label']}: " + (f"below the {100 * target:.0f}% target from {below[0]}." if below else f"above the {100 * target:.0f}% target in every year."))
    t = ctx.text(s["key"], message=f"Reserve margin in {ms[-1]}: {_three(ctx, pct, ms[-1])} in {labels(core)}",
                 heading="Reading the chart", bullets=bl,
                 note="Reserve margin is firm capacity divided by peak demand, minus one. Firm capacity is installed capacity times the capacity credit of each technology. DSM and unserved energy are not counted.")
    sl = new(ctx, s, t)
    ser = [(c["label"], [100 * rm[c["id"]][y]["margin"] if y in rm[c["id"]] else None for y in st.years], ctx.colour(c)) for c in core]
    if target is not None:
        ser.append(("Target", [100 * target] * len(st.years), ctx.style["series_colours"]["neutral_dark"], True))
    lo = min(v for x in ser for v in x[1] if v is not None)
    ctx.deck.line_chart(sl, ctx.deck.box(A, "chart"), st.years, ser, title="Reserve margin (% of peak demand)",
                        ymin=min(0, int(lo / 10 - 1) * 10))
    ctx.record(s["key"], "Reserve margin %", ["Scenario"] + st.years, [[x[0]] + list(x[1]) for x in ser])
    ctx.deck.bullets(sl, ctx.deck.box(A, "text"), t["bullets"], heading=t.get("heading"))
    if t.get("note"):
        ctx.deck.note(sl, t["note"])


@slide("reserves.firm_capacity")
def reserves_firm(ctx, s):
    st = ctx.study
    core = st.core[:3]
    if ctx.metric("reserve", core[0]["id"]) is None:
        return False
    A = "three_charts_legend"
    a = ctx.style["archetypes"][A]
    rm = {c["id"]: ctx.metric("reserve", c["id"]) for c in core}
    ty = [y for y in st.table_years if y in rm[core[0]["id"]]]
    techs = M.ordered(st, ctx.style, sorted({t for c in core for y in ty for t, v in rm[c["id"]][y]["by_tech"].items() if v > 0.05}))
    cols = ctx.style["technology_colours"]
    y1 = ty[-1]
    firm = lambda c, y: f"{rm[c['id']][y]['firm']:,.0f} GW"
    t = ctx.text(s["key"], message=f"Firm capacity in {y1} is {_three(ctx, firm, y1)} against a peak demand of {rm[core[0]['id']][y1]['peak']:,.0f} GW",
                 note="Bars show firm capacity (installed capacity times capacity credit). Peak demand: "
                      + ", ".join(f"{y} {rm[core[0]['id']][y]['peak']:,.1f} GW" for y in ty) + ". "
                      + st.reserves.get("peak_demand_source", ""))
    sl = new(ctx, s, t)
    top = max(rm[c["id"]][y]["firm"] for c in core for y in ty)
    ymax = (int(top / 10) + 1) * 10
    for i, c in enumerate(core):
        ser = [(x, [rm[c["id"]][y]["by_tech"].get(x, 0) for y in ty], cols.get(x, "7F7F7F")) for x in techs]
        ctx.deck.bar_chart(sl, tuple(a[f"chart{i + 1}"]), ty, ser, stacked=True, legend=False,
                           title=f"{c['label']} (GW firm)", ymax=ymax, ymin=0)
        ctx.record(s["key"], c["label"], ["Technology"] + ty, [[n] + v for n, v, _ in ser] + [["Peak demand"] + [rm[c["id"]][y]["peak"] for y in ty]])
    ctx.deck.legend_strip(sl, tuple(a["legend"]), [(x, cols.get(x, "7F7F7F")) for x in techs], pitch=a["legend_pitch"])
    if t.get("note"):
        ctx.deck.note(sl, t["note"], tuple(a["note"]))


@slide("reserves.scarcity")
def reserves_scarcity(ctx, s):
    st = ctx.study
    A = "two_charts_text"
    core = st.core
    kind = {t["name"]: t.get("kind", "generation") for t in st.technologies}
    ue_t = [t for t, k in kind.items() if k == "unserved"]
    dsm_t = [t for t, k in kind.items() if k == "dsm"]

    def gwh(sid, names):
        e = ctx.metric("energy", sid)
        return [1000.0 * sum(e.get(n, {}).get(y, 0) for n in names) for y in st.years]
    ue = {c["id"]: gwh(c["id"], ue_t) for c in core}
    dsm = {c["id"]: gwh(c["id"], dsm_t) for c in core}
    first = lambda c: next((str(y) for y, v in zip(st.years, ue[c["id"]]) if v > 1), "no year")
    y1 = st.years[-1]
    v = lambda c, y: f"{ue[c['id']][st.years.index(y)]:,.0f} GWh"
    t = ctx.text(s["key"], message=f"Unserved energy in {y1}: {_three(ctx, v, y1)} in {labels(core)}",
                 bullets=[f"Unserved energy first exceeds 1 GWh in " + joinv(first(c) for c in core) + f" in {labels(core)}.",
                          "Some unserved energy is expected in a least-cost plan. It marks the years in which adequacy needs attention.",
                          "DSM is a supply option in the model and is used before load is left unserved."])
    sl = new(ctx, s, t)
    lines(ctx, sl, ctx.deck.box(A, "chart1"), core, lambda sc: ue[sc["id"]], title="Unserved energy (GWh)")
    lines(ctx, sl, ctx.deck.box(A, "chart2"), core, lambda sc: dsm[sc["id"]], title="DSM used (GWh)")
    ctx.deck.bullets(sl, ctx.deck.box(A, "text"), t["bullets"], size=10.5)


# ------------------------------------------------------------------ all scenarios, conclusions
def _all_table(ctx, get, ty):
    rows = [[ctx.study.price_unit] + [str(y) for y in ty]]
    for sc in ctx.study.scenarios:
        vals = [get(sc, y) for y in ty]
        if any(v is not None for v in vals):
            rows.append([sc["label"]] + [f0(v) for v in vals])
    return rows


def _two_tables(ctx, s, parts):
    A = "two_tables"
    st = ctx.study
    ty = st.table_years[-7:]
    t = ctx.text(s["key"], message=None)
    sl = new(ctx, s, t)
    for i, (head, get) in enumerate(parts):
        rows = _all_table(ctx, get, ty)
        ctx.deck.heading(sl, ctx.deck.box(A, f"heading{i + 1}"), f"{head} ({st.price_unit})")
        box = ctx.deck.box(A, f"table{i + 1}")
        ctx.deck.table(sl, box, rows, widths=[1.8] + [1] * len(ty), row_height=min(230000, box[3] // len(rows)))
        ctx.record(s["key"], head, rows[0], rows[1:])


@slide("all.price_tables")
def all_prices(ctx, s):
    has = lambda sc: sc["id"] in ctx.R.prices
    _two_tables(ctx, s, [("Average price", lambda sc, y: ctx.metric("avg", sc["id"]).get(y) if has(sc) else None),
                         ("4-hour BESS arbitrage", lambda sc, y: ctx.metric("arb", sc["id"]).get(y) if has(sc) else None)])


@slide("all.capture_tables")
def all_capture(ctx, s):
    has = lambda sc: sc["id"] in ctx.R.links
    _two_tables(ctx, s, [("Utility PV capture price", lambda sc, y: ctx.metric("capture", sc["id"]).get(PV, {}).get(y) if has(sc) else None),
                         ("Wind capture price", lambda sc, y: ctx.metric("capture", sc["id"]).get(WIND, {}).get(y) if has(sc) else None)])


@slide("all.conclusions")
def conclusions(ctx, s):
    st = ctx.study
    core, y1 = st.core, st.years[-1]
    t = ctx.text(s["key"], bullets=[
        ["Price level. ", f"By {y1} the average price is " + joinv(ctx.money(ctx.metric("avg", c["id"]).get(y1)) for c in core) + f" per MWh in {labels(core)}."],
        ["Solar and wind revenue. ", f"Utility PV captures " + joinv(ctx.money(ctx.metric("capture", c["id"]).get(PV, {}).get(y1)) for c in core)
         + " and wind " + joinv(ctx.money(ctx.metric("capture", c["id"]).get(WIND, {}).get(y1)) for c in core) + f" per MWh in {y1}."],
        ["Storage. ", f"The 4-hour BESS arbitrage is " + joinv(ctx.money(ctx.metric("arb", c["id"]).get(y1)) for c in core) + f" per MWh in {y1}."]])
    sl = new(ctx, s, t)
    ctx.deck.bullets(sl, ctx.deck.box("text_full", "text"), t["bullets"], size=ctx.style["fonts"]["exec_summary"])


@slide("all.open_points")
def open_points(ctx, s):
    t = ctx.text(s["key"], rows=[["Topic", "Open point", "Needed from"], ["", "", ""]])
    sl = new(ctx, s, t)
    box = ctx.deck.box("table_message", "table")
    ctx.deck.table(sl, (box[0], 1280160, box[2], 0), t["rows"], widths=[1.5, 5, 1.5], size=10, aligns=["l"] * 3,
                   row_height=min(420000, 4206237 // len(t["rows"])))


# ------------------------------------------------------------------ appendix
def _appendix(ctx, s, get):
    st = ctx.study
    scs = [sc for sc in st.scenarios if any(get(sc, y) is not None for y in st.years)]
    rows = [["Year"] + [sc["label"] for sc in scs]]
    for y in st.years:
        rows.append([str(y)] + [f0(get(sc, y)) for sc in scs])
    sl = new(ctx, s, {})
    box = ctx.deck.box("table_full", "table")
    ctx.deck.table(sl, box, rows, widths=[0.7] + [1] * len(scs), size=ctx.style["fonts"]["table_dense"],
                   aligns=["c"] + ["r"] * len(scs), row_height=box[3] // len(rows))
    ctx.record(s["key"], s["title"], rows[0], rows[1:])


@slide("appendix.avg_price")
def app_avg(ctx, s):
    _appendix(ctx, s, lambda sc, y: ctx.metric("avg", sc["id"]).get(y) if sc["id"] in ctx.R.prices else None)


@slide("appendix.arbitrage")
def app_arb(ctx, s):
    _appendix(ctx, s, lambda sc, y: ctx.metric("arb", sc["id"]).get(y) if sc["id"] in ctx.R.prices else None)


@slide("appendix.pv_capture")
def app_pv(ctx, s):
    _appendix(ctx, s, lambda sc, y: ctx.metric("capture", sc["id"]).get(PV, {}).get(y) if sc["id"] in ctx.R.links else None)


@slide("appendix.wind_capture")
def app_wind(ctx, s):
    _appendix(ctx, s, lambda sc, y: ctx.metric("capture", sc["id"]).get(WIND, {}).get(y) if sc["id"] in ctx.R.links else None)
