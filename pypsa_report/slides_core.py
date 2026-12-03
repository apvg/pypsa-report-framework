"""Built-in slides: front matter, scenarios, core comparison, per-scenario and variant sections.

Each builder takes (ctx, s): ctx is build.Context, s is the expanded catalogue entry
with s["key"], s["title"], s["tag"] and s["ctx"] (scenario id, group id, year).
A builder returns False if its data is not available.
"""
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_TICK_LABEL_POSITION
from pptx.util import Emu, Pt
from .build import slide
from .deck import rgb
from . import metrics as M

PV, WIND = "Utility PV", "Wind"


def new(ctx, s, t, **kw):
    return ctx.deck.content(s["title"], s["tag"], t.get("message"), slide_id=s["key"], **kw)


def labels(scs):
    names = [x["label"] for x in scs]
    return names[0] if len(names) == 1 else ", ".join(names[:-1]) + " and " + names[-1]


def joinv(vals):
    vals = list(vals)
    return vals[0] if len(vals) == 1 else ", ".join(vals[:-1]) + " and " + vals[-1]


def milestone_years(st):
    return st.milestone_years


def techs_present(ctx, sids, metric):
    seen = {}
    for sid in sids:
        for t, d in ctx.metric(metric, sid).items():
            if any(abs(d.get(y, 0)) > 0.005 for y in ctx.study.years):
                seen[t] = 1
    return M.ordered(ctx.study, ctx.style, list(seen))


def grouped_stack(ctx, sl, box, scs, metric, years, y_title):
    """Stacked columns grouped by year with a gap, scenario labels under the bars."""
    techs = techs_present(ctx, [x["id"] for x in scs], metric)
    cd = CategoryChartData()
    for i, y in enumerate(years):
        c = cd.add_category(str(y))
        for sc in scs:
            c.add_sub_category(sc["label"])
        if i < len(years) - 1:
            cd.add_category(" ").add_sub_category(" ")
    rows = []
    for t in techs:
        vals = []
        for i, y in enumerate(years):
            vals += [round(ctx.metric(metric, sc["id"]).get(t, {}).get(y, 0.0), 2) for sc in scs]
            if i < len(years) - 1:
                vals.append(None)
        cd.add_series(t, vals)
        rows.append([t] + vals)
    x, yy, w, h = box
    d = ctx.deck
    ch = sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Emu(x), Emu(yy), Emu(w), Emu(h), cd).chart
    d._title_legend(ch, None, True)
    ch.plots[0].gap_width = ctx.style["chart"]["gap_width_stacked"]
    ch.plots[0].overlap = 100
    cols = ctx.style["technology_colours"]
    for se in ch.plots[0].series:
        se.format.fill.solid()
        se.format.fill.fore_color.rgb = rgb(cols.get(se.name, "7F7F7F"))
    d._axes(ch, y_title, None, 0)
    hdr = ["Technology"] + [f"{sc['label']} {y}" if True else "" for y in years for sc in scs]
    ctx.record(sl_key(ctx), y_title, hdr, [[r[0]] + [v for v in r[1:] if v is not None] for r in rows])
    return ch


def sl_key(ctx):
    return ctx.deck.built[-1][1]


def year_stack(ctx, sl, box, sid, metric, y_title, legend=True):
    st = ctx.study
    techs = techs_present(ctx, [sid], metric)
    data = ctx.metric(metric, sid)
    cols = ctx.style["technology_colours"]
    series = [(t, [data[t].get(y, 0.0) for y in st.years], cols.get(t, "7F7F7F")) for t in techs]
    ctx.record(sl_key(ctx), y_title, ["Technology"] + st.years, [[n] + [round(v, 3) for v in vals] for n, vals, _ in series])
    return ctx.deck.bar_chart(sl, box, st.years, series, stacked=True, y_title=y_title, legend=legend, decimals=2)


def lines(ctx, sl, box, scs, metric_fn, title=None, legend=True, ymax=None, dashed=lambda sc: False, cats=None):
    st = ctx.study
    cats = cats or st.years
    series = [(sc["label"], metric_fn(sc), ctx.colour(sc), dashed(sc)) for sc in scs]
    ctx.record(sl_key(ctx), title or sl_key(ctx), ["Scenario"] + list(cats),
               [[n] + [None if v is None else round(v, 1) for v in vals] for n, vals, *_ in series])
    return ctx.deck.line_chart(sl, box, cats, series, title=title, legend=legend, ymax=ymax)


def cap(vals, factor=2.5):
    """Axis cap where one line dwarfs the others: None, or a rounded maximum."""
    tops = sorted(max(v for v in s if v is not None) for s in vals if any(x is not None for x in s))
    if len(tops) >= 2 and tops[-1] > factor * tops[-2]:
        step = 500 if tops[-2] > 1000 else 100
        return (int(tops[-2] * 1.25 / step) + 1) * step
    return None


def series_of(ctx, metric, sid, tech=None):
    d = ctx.metric(metric, sid)
    if tech:
        d = d.get(tech, {})
    return [d.get(y) for y in ctx.study.years]


# ------------------------------------------------------------------ front matter
@slide("front.contents")
def contents(ctx, s):
    ctx.deck.content(s["title"], ctx.study.title, None, slide_id=s["key"])


def fill_contents(ctx, sl):
    d = ctx.deck
    a = ctx.style["archetypes"]["contents"]
    rows = [["#", "Section", "Slides"]]
    built = d.built
    for n, title, div in d.sections:
        i = next(k for k, b in enumerate(built) if b[0] is div)
        j = i + 1
        while j < len(built) and not built[j][1].startswith("divider:"):
            j += 1
        rows.append([str(n), title, f"{i + 4} to {j + 2}" if j - i > 2 else f"{i + 4}"])
    x, y, w, h = a["table"]
    d.table(sl, (x, y, w, h), rows, widths=a["col_widths"], size=ctx.style["fonts"]["table_large"],
            aligns=["l", "l", "l"], bold_first_col=False, band=False, row_height=a["row_height"])


@slide("front.exec_summary")
def exec_summary(ctx, s):
    st = ctx.study
    core = st.core
    ms = milestone_years(st)
    items = []
    for y in ms:
        items.append([f"{y}. ", "Average price is " + joinv(ctx.money(ctx.metric("avg", c["id"]).get(y)) for c in core)
                      + f" per MWh in {labels(core)}."])
    items.append(["Solar and wind. ", f"In {ms[-1]} utility PV captures "
                  + joinv(ctx.money(ctx.metric("capture", c["id"]).get(PV, {}).get(ms[-1])) for c in core)
                  + " and wind " + joinv(ctx.money(ctx.metric("capture", c["id"]).get(WIND, {}).get(ms[-1])) for c in core)
                  + f" per MWh in {labels(core)}."])
    items.append(["Storage. ", f"The 4-hour BESS arbitrage in {ms[-1]} is "
                  + joinv(ctx.money(ctx.metric("arb", c["id"]).get(ms[-1])) for c in core) + " per MWh."])
    t = ctx.text(s["key"], bullets=items)
    sl = new(ctx, s, t)
    ctx.deck.bullets(sl, ctx.deck.box("text_full", "text"), t["bullets"], size=ctx.style["fonts"]["exec_summary"])


@slide("front.key_numbers")
def key_numbers(ctx, s):
    st = ctx.study
    core, ms = st.core, milestone_years(st)
    t = ctx.text(s["key"], message=None,
                 note="Capture price is the revenue of the technology divided by its energy. "
                      "4-hour BESS arbitrage is the mean of the 4 most expensive hours minus the mean of the 4 cheapest hours of each day.")
    sl = new(ctx, s, t)
    top = [""] + [c["label"] if i == 0 else "" for c in core for i in range(len(ms))]
    rows = [top, [""] + [str(y) for _ in core for y in ms]]
    f0 = lambda v: "-" if v is None else f"{v:,.0f}"
    f1 = lambda v: f"{v:,.1f}"

    def row(label, fn, fmt=f0):
        rows.append([label] + [fmt(fn(c["id"], y)) for c in core for y in ms])
    u = st.price_unit
    row(f"Average price ({u})", lambda i, y: ctx.metric("avg", i).get(y))
    row(f"Utility PV capture price ({u})", lambda i, y: ctx.metric("capture", i).get(PV, {}).get(y))
    row(f"Wind capture price ({u})", lambda i, y: ctx.metric("capture", i).get(WIND, {}).get(y))
    row(f"4-hour BESS arbitrage ({u})", lambda i, y: ctx.metric("arb", i).get(y))
    row("Installed capacity (GW)", lambda i, y: sum(d.get(y, 0) for d in ctx.metric("cap", i).values()), f1)
    for tech in techs_present(ctx, [c["id"] for c in core], "cap"):
        row(f"  {tech} (GW)", lambda i, y, tech=tech: ctx.metric("cap", i).get(tech, {}).get(y, 0), f1)
    box = ctx.deck.box("table_message", "table")
    rh = min(300000, box[3] // len(rows))
    ctx.deck.table(sl, box, rows, widths=[2.6] + [1] * (len(rows[0]) - 1), size=9, row_height=rh)
    ctx.record(s["key"], "Key numbers", rows[1], rows[2:])
    if t.get("note"):
        ctx.deck.note(sl, t["note"])


# ------------------------------------------------------------------ scenarios
@slide("scenarios.overview")
def scenarios_overview(ctx, s):
    st = ctx.study
    rows = [["Group", "Scenarios", "What changes", "Analysis in this report"],
            ["Core pathways", ", ".join(c["label"] for c in st.core),
             st.raw["study"].get("core_description", "The main pathways. The model optimises the build."),
             "Full: capacity, energy mix and prices"]]
    for g in st.groups:
        rows.append([g["label"], ", ".join(v["label"] for v in st.variants(g["id"])),
                     g.get("description", ""), "Price comparison"])
    t = ctx.text(s["key"], message=(f"{len(st.scenarios)} scenarios: {len(st.core)} core pathway{'s' if len(st.core) > 1 else ''}"
                          + (f" and {len(st.groups)} set{'s' if len(st.groups) > 1 else ''} of variants" if st.groups else "")) if len(st.scenarios) > 1
                 else f"One scenario: {st.core[0]['label']}",
                 heading="Definitions",
                 bullets=[f"Model: PyPSA, hourly resolution, {st.years[0]} to {st.years[-1]}.",
                          f"Prices are the hourly marginal price in {st.price_unit}.",
                          "Average price is the simple average of the hourly price in the year.",
                          "Capture price is the revenue of a technology divided by its energy.",
                          "4-hour BESS arbitrage is the mean of the 4 most expensive hours minus the mean of the 4 cheapest hours of each day, averaged over the year."])
    sl = new(ctx, s, t)
    box = ctx.deck.box("table_text", "table")
    ctx.deck.table(sl, box, rows, widths=[1.3, 1.8, 4.2, 2.4], size=10, aligns=["l"] * 4,
                   row_height=min(box[3] // len(rows), 420000))
    ctx.deck.bullets(sl, ctx.deck.box("table_text", "text"), t["bullets"], heading=t.get("heading"))


# ------------------------------------------------------------------ core comparison
def _three(ctx, fn, y):
    return joinv(fn(c, y) for c in ctx.study.core)


@slide("compare.capacity")
def compare_capacity(ctx, s):
    st = ctx.study
    core, ms = st.core, milestone_years(st)
    tot = lambda c, y: f"{sum(d.get(y, 0) for d in ctx.metric('cap', c['id']).values()):,.0f} GW"
    t = ctx.text(s["key"], message=f"Installed capacity in {ms[-1]}: {_three(ctx, tot, ms[-1])} in {labels(core)}",
                 heading="What changes",
                 bullets=[f"{y}: {_three(ctx, tot, y)} installed in {labels(core)}." for y in ms],
                 note="DSM is shown at its peak use in each year. Unserved energy is not a capacity and is left out.")
    sl = new(ctx, s, t)
    grouped_stack(ctx, sl, ctx.deck.box("chart_text", "chart"), core, "cap", ms, "GW")
    ctx.deck.bullets(sl, ctx.deck.box("chart_text", "text"), t["bullets"], heading=t.get("heading"))
    if t.get("note"):
        ctx.deck.note(sl, t["note"])


@slide("compare.energy")
def compare_energy(ctx, s):
    st = ctx.study
    core, ms = st.core, milestone_years(st)

    def share(c, y, kinds=("Wind", "Utility PV", "Rooftop PV")):
        e = ctx.metric("energy", c["id"])
        kind = {t["name"]: t.get("kind", "generation") for t in st.technologies}
        gen = sum(d.get(y, 0) for t, d in e.items() if kind[t] == "generation")
        return f"{100 * sum(e.get(k, {}).get(y, 0) for k in kinds) / gen:.0f}%" if gen else "n/a"
    t = ctx.text(s["key"], message=f"Wind and solar supply {_three(ctx, share, ms[-1])} of generation in {ms[-1]} in {labels(core)}",
                 heading="What changes",
                 bullets=[f"{y}: wind and solar are {_three(ctx, share, y)} of generation." for y in ms],
                 note="Shares are of generation excluding storage discharge and DSM. Storage is shown at its discharge.")
    sl = new(ctx, s, t)
    grouped_stack(ctx, sl, ctx.deck.box("chart_text", "chart"), core, "energy", ms, "TWh")
    ctx.deck.bullets(sl, ctx.deck.box("chart_text", "text"), t["bullets"], heading=t.get("heading"))
    if t.get("note"):
        ctx.deck.note(sl, t["note"])


def _line_slide(ctx, s, metric, what, heading="Reading the chart"):
    st = ctx.study
    core, ms = st.core, milestone_years(st)
    val = lambda c, y: ctx.money(ctx.metric(metric, c["id"]).get(y))
    t = ctx.text(s["key"], message=f"{what} in {ms[-1]}: {_three(ctx, val, ms[-1])} per MWh in {labels(core)}",
                 heading=heading,
                 bullets=[f"{y}: {_three(ctx, val, y)} per MWh in {labels(core)}." for y in ms])
    sl = new(ctx, s, t)
    data = [series_of(ctx, metric, c["id"]) for c in core]
    lines(ctx, sl, ctx.deck.box("chart_text", "chart"), core, lambda sc: series_of(ctx, metric, sc["id"]),
          title=f"{what} ({st.price_unit})", ymax=cap(data))
    ctx.deck.bullets(sl, ctx.deck.box("chart_text", "text"), t["bullets"], heading=t.get("heading"))
    if t.get("note"):
        ctx.deck.note(sl, t["note"])


@slide("compare.avg_price")
def compare_avg_price(ctx, s):
    _line_slide(ctx, s, "avg", "Average price")


@slide("compare.arbitrage")
def compare_arbitrage(ctx, s):
    _line_slide(ctx, s, "arb", "4-hour BESS arbitrage")


@slide("compare.capture")
def compare_capture(ctx, s):
    st = ctx.study
    core = st.core[:3]
    sc_col = ctx.style["series_colours"]
    ty = [y for y in st.table_years if y >= 2030][:5] or st.table_years[-5:]
    y = ty[-1]
    pv = lambda c, yy: ctx.money(ctx.metric("capture", c["id"]).get(PV, {}).get(yy))
    wd = lambda c, yy: ctx.money(ctx.metric("capture", c["id"]).get(WIND, {}).get(yy))
    t = ctx.text(s["key"], message=f"In {y} utility PV captures {_three(ctx, pv, y)} and wind {_three(ctx, wd, y)} per MWh",
                 bullets=[f"Average price in {y}: " + _three(ctx, lambda c, yy: ctx.money(ctx.metric('avg', c['id']).get(yy)), y)
                          + f" per MWh in {labels(core)}."],
                 note="Capture price is the revenue of the technology divided by its energy, for all utility PV and all wind in the model.")
    sl = new(ctx, s, t)
    A = "three_charts_table_text"
    for i, c in enumerate(core):
        ser = [("Average price", series_of(ctx, "avg", c["id"]), sc_col["average_price"]),
               ("Utility PV capture price", series_of(ctx, "capture", c["id"], PV), sc_col["pv_capture"]),
               ("Wind capture price", series_of(ctx, "capture", c["id"], WIND), sc_col["wind_capture"])]
        ctx.deck.line_chart(sl, ctx.deck.box(A, f"chart{i + 1}"), st.years, ser, title=f"{c['label']} ({st.price_unit})")
        ctx.record(s["key"], c["label"], ["Series"] + st.years, [[n] + v for n, v, _ in ser])
    rows = [[st.price_unit] + [f"{c['label']} {yy}" for c in core for yy in ty]]
    for lab, fn in (("Average price", lambda c, yy: ctx.metric("avg", c["id"]).get(yy)),
                    ("Utility PV capture price", lambda c, yy: ctx.metric("capture", c["id"]).get(PV, {}).get(yy)),
                    ("Wind capture price", lambda c, yy: ctx.metric("capture", c["id"]).get(WIND, {}).get(yy))):
        rows.append([lab] + ["-" if fn(c, yy) is None else f"{fn(c, yy):,.0f}" for c in core for yy in ty])
    ctx.deck.table(sl, ctx.deck.box(A, "table"), rows, widths=[2.4] + [1] * (len(rows[0]) - 1), size=8)
    ctx.deck.bullets(sl, ctx.deck.box(A, "text"), t["bullets"], size=ctx.style["fonts"]["bullet_small"])
    if t.get("note"):
        ctx.deck.note(sl, t["note"])


def _avg_day_rows(ctx, scs, y):
    blocks = [("Night (0-5)", range(0, 6)), ("Morning (6-9)", range(6, 10)), ("Midday (10-15)", range(10, 16)),
              ("Evening (17-21)", range(17, 22))]
    rows = [[f"{ctx.study.price_unit}, {y}"] + [b for b, _ in blocks] + ["Day average"]]
    for sc in scs:
        d = M.average_day(ctx.R.prices[sc["id"]], y)
        rows.append([sc["label"]] + [f"{sum(d[h] for h in hs) / len(hs):,.0f}" for _, hs in blocks] + [f"{sum(d) / 24:,.0f}"])
    return rows


@slide("compare.avg_day_price")
def compare_avg_day(ctx, s):
    st = ctx.study
    core = st.core
    ys = st.snapshot_years[:2]
    A = "two_charts_table_text"
    days = {(c["id"], y): M.average_day(ctx.R.prices[c["id"]], y) for c in core for y in ys}
    lo = lambda c, y: f"{days[(c['id'], y)].index(min(days[(c['id'], y)])):02d}:00"
    t = ctx.text(s["key"], message=f"The cheapest hour of the average day in {ys[-1]} is {_three(ctx, lo, ys[-1])} in {labels(core)}",
                 bullets=[f"{y}: the average day ranges from "
                          + joinv(f"{ctx.money(min(days[(c['id'], y)]))} to {ctx.money(max(days[(c['id'], y)]))}" for c in core)
                          + f" per MWh in {labels(core)}." for y in ys])
    sl = new(ctx, s, t)
    top = max(max(v) for v in days.values())
    ymax = (int(top / 500) + 1) * 500
    for i, y in enumerate(ys):
        lines(ctx, sl, ctx.deck.box(A, f"chart{i + 1}"), core, lambda sc, y=y: days[(sc["id"], y)],
              title=f"{y} ({st.price_unit})", cats=list(range(24)), ymax=ymax)
    rows = _avg_day_rows(ctx, core, ys[0])
    for r in _avg_day_rows(ctx, core, ys[-1])[1:] if len(ys) > 1 else []:
        rows.append([f"{r[0]} {ys[-1]}"] + r[1:])
    if len(ys) > 1:
        for r in rows[1:1 + len(core)]:
            r[0] = f"{r[0]} {ys[0]}"
        rows[0][0] = st.price_unit
    box = ctx.deck.box(A, "table")
    ctx.deck.table(sl, box, rows, widths=[1.6] + [1] * 5, size=8, row_height=min(190000, box[3] // len(rows)))
    tb = ctx.deck.box(A, "text")
    y = max(tb[1], box[1] + 222000 * len(rows) + 60000)
    ctx.deck.bullets(sl, (tb[0], y, tb[2], tb[3]), t["bullets"], size=ctx.style["fonts"]["bullet_small"])


# ------------------------------------------------------------------ per scenario
def _mix_slide(ctx, s, metric, unit, msg_fn, note):
    st = ctx.study
    sid = s["ctx"]["sid"]
    A = "chart_table_text"
    data = ctx.metric(metric, sid)
    techs = techs_present(ctx, [sid], metric)
    ty = st.table_years[-6:]
    y0, y1 = st.years[0], st.years[-1]
    movers = sorted(techs, key=lambda t: abs(data[t].get(y1, 0) - data[t].get(y0, 0)), reverse=True)[:4]
    t = ctx.text(s["key"], message=msg_fn(data, techs),
                 bullets=[f"{m}: {data[m].get(y0, 0):,.1f} {unit} in {y0}, {data[m].get(y1, 0):,.1f} {unit} in {y1}." for m in movers],
                 note=note)
    sl = new(ctx, s, t)
    year_stack(ctx, sl, ctx.deck.box(A, "chart"), sid, metric, unit)
    rows = [[unit] + [str(y) for y in ty]]
    show = sorted(techs, key=lambda t: max(data[t].get(y, 0) for y in ty), reverse=True)[:8]
    for tech in [x for x in techs if x in show]:
        rows.append([tech] + [f"{data[tech].get(y, 0):,.1f}" for y in ty])
    rows.append(["Total"] + [f"{sum(data[t].get(y, 0) for t in techs):,.1f}" for y in ty])
    ctx.deck.table(sl, ctx.deck.box(A, "table"), rows, widths=[2.1] + [1] * len(ty))
    ctx.deck.bullets(sl, ctx.deck.box(A, "text"), t["bullets"], size=ctx.style["fonts"]["bullet_small"])
    if t.get("note"):
        ctx.deck.note(sl, t["note"])


@slide("scenario.capacity")
def scenario_capacity(ctx, s):
    y1 = ctx.study.years[-1]
    lab = s["ctx"]["scenario"]
    _mix_slide(ctx, s, "cap", "GW",
               lambda d, techs: f"{lab}: generation and storage capacity reaches {sum(d[t].get(y1, 0) for t in techs):,.0f} GW by {y1}",
               "DSM is shown at its peak use in each year. The table shows the largest technologies; the total covers all.")


@slide("scenario.energy")
def scenario_energy(ctx, s):
    y1 = ctx.study.years[-1]
    lab = s["ctx"]["scenario"]
    _mix_slide(ctx, s, "energy", "TWh",
               lambda d, techs: f"{lab}: supply is {sum(d[t].get(y1, 0) for t in techs):,.0f} TWh in {y1}",
               "Storage is shown at its discharge. Unserved energy and DSM are shown as supply options.")


@slide("scenario.prices")
def scenario_prices(ctx, s):
    st = ctx.study
    sid, lab = s["ctx"]["sid"], s["ctx"]["scenario"]
    sc_col = ctx.style["series_colours"]
    y1 = st.years[-1]
    A = "two_charts_table"
    avg, arb, capt = ctx.metric("avg", sid), ctx.metric("arb", sid), ctx.metric("capture", sid)
    t = ctx.text(s["key"], message=f"In {y1}: average {ctx.money(avg.get(y1), True)}, utility PV capture {ctx.money(capt.get(PV, {}).get(y1))}, "
                 f"wind capture {ctx.money(capt.get(WIND, {}).get(y1))}, 4-hour BESS arbitrage {ctx.money(arb.get(y1))}",
                 note="Capture price is the revenue of the technology divided by its energy. Night is hours 0 to 5, solar hours 10 to 15, evening 17 to 21.")
    sl = new(ctx, s, t)
    ser = [("Average price", series_of(ctx, "avg", sid), sc_col["average_price"]),
           ("Utility PV capture price", series_of(ctx, "capture", sid, PV), sc_col["pv_capture"]),
           ("Wind capture price", series_of(ctx, "capture", sid, WIND), sc_col["wind_capture"]),
           ("4-hour BESS arbitrage", series_of(ctx, "arb", sid), sc_col["bess_arbitrage"])]
    ctx.deck.line_chart(sl, ctx.deck.box(A, "chart1"), st.years, ser, title="By year", ymax=cap([x[1] for x in ser]))
    ctx.record(s["key"], "By year", ["Series"] + st.years, [[n] + v for n, v, _ in ser])
    ms = milestone_years(st)
    ycol = sc_col["years"]
    dser = [(str(y), M.average_day(ctx.R.prices[sid], y), ycol[i % len(ycol)]) for i, y in enumerate(ms)]
    ctx.deck.line_chart(sl, ctx.deck.box(A, "chart2"), list(range(24)), dser, title="Average day")
    ctx.record(s["key"], "Average day", ["Year"] + list(range(24)), [[n] + [round(x, 1) for x in v] for n, v, _ in dser])
    ty = st.table_years[-6:]
    zero, capped = ctx.metric("zero", sid), (ctx.metric("capped", sid) if st.price_cap else {})
    hdr = [st.price_unit, "Average", "Utility PV capture", "Wind capture", "4-hour BESS arbitrage", "Night", "Solar hours",
           "Evening", f"Hours below {st.low_price:,.0f}"] + ([f"Hours at or above {st.price_cap:,.0f}"] if st.price_cap else [])
    rows = [hdr]
    f = lambda v: "-" if v is None else f"{v:,.0f}"
    for y in ty:
        d = M.average_day(ctx.R.prices[sid], y)
        blk = lambda hs: sum(d[h] for h in hs) / len(hs)
        r = [str(y), f(avg.get(y)), f(capt.get(PV, {}).get(y)), f(capt.get(WIND, {}).get(y)), f(arb.get(y)),
             f(blk(range(0, 6))), f(blk(range(10, 16))), f(blk(range(17, 22))), f(zero.get(y))]
        rows.append(r + ([f(capped.get(y))] if st.price_cap else []))
    ctx.deck.table(sl, ctx.deck.box(A, "table"), rows, widths=[0.8] + [1.2] * (len(hdr) - 1))
    if t.get("note"):
        ctx.deck.note(sl, t["note"])


# ------------------------------------------------------------------ variant groups
def _pairs(ctx, gid):
    st = ctx.study
    out = []
    for c in st.core:
        vs = [v for v in st.variants(gid) if v.get("base") == c["id"]]
        if vs:
            out += [c] + vs
    return out


def _variant_line(ctx, s, metric, what, tech=None):
    st = ctx.study
    gid, glab = s["ctx"]["gid"], s["ctx"]["group"]
    scs = _pairs(ctx, gid)
    A = "widechart_table_text"
    get = lambda sc, y: (ctx.metric(metric, sc["id"]).get(tech, {}) if tech else ctx.metric(metric, sc["id"])).get(y)
    y1 = st.years[-1]
    vs = st.variants(gid)
    diffs = []
    for v in vs:
        a, b = get(v, y1), get(st.scenario(v["base"]), y1)
        if a is not None and b is not None:
            diffs.append(f"{v['label']} is {ctx.money(abs(a - b))} {'above' if a >= b else 'below'} {st.scenario(v['base'])['label']} in {y1}.")
    t = ctx.text(s["key"], message=f"{what} in {y1}: " + joinv(ctx.money(get(v, y1)) for v in vs)
                 + f" per MWh in {labels(vs)}", bullets=diffs,
                 note="Solid lines are the core pathways and dashed lines the variants.")
    sl = new(ctx, s, t)
    data = [[get(sc, y) for y in st.years] for sc in scs]
    lines(ctx, sl, ctx.deck.box(A, "chart"), scs, lambda sc: [get(sc, y) for y in st.years],
          title=f"{what} ({st.price_unit})", dashed=lambda sc: sc.get("role") == "variant", ymax=cap(data))
    ty = st.table_years[-6:]
    rows = [[st.price_unit] + [str(y) for y in ty]]
    for sc in scs:
        rows.append([sc["label"]] + ["-" if get(sc, y) is None else f"{get(sc, y):,.0f}" for y in ty])
    ctx.deck.table(sl, ctx.deck.box(A, "table"), rows, widths=[1.7] + [1] * len(ty))
    ctx.deck.bullets(sl, ctx.deck.box(A, "text"), t["bullets"], size=ctx.style["fonts"]["bullet_small"])
    if t.get("note"):
        ctx.deck.note(sl, t["note"])


@slide("variant.avg_price")
def variant_avg(ctx, s):
    _variant_line(ctx, s, "avg", "Average price")


@slide("variant.arbitrage")
def variant_arb(ctx, s):
    _variant_line(ctx, s, "arb", "4-hour BESS arbitrage")


@slide("variant.capture")
def variant_capture(ctx, s):
    st = ctx.study
    gid, glab = s["ctx"]["gid"], s["ctx"]["group"]
    scs = [x for x in _pairs(ctx, gid) if x["id"] in ctx.R.links]
    if len(scs) < 2:
        return False
    A = "two_charts_table"
    y1 = st.years[-1]
    get = lambda sc, tech, y: ctx.metric("capture", sc["id"]).get(tech, {}).get(y)
    vs = [v for v in st.variants(gid) if v["id"] in ctx.R.links]
    t = ctx.text(s["key"], message=f"In {y1} utility PV captures " + joinv(ctx.money(get(v, PV, y1)) for v in vs)
                 + " and wind " + joinv(ctx.money(get(v, WIND, y1)) for v in vs) + " per MWh",
                 bullets=[f"Order of values: {labels(vs)}."],
                 note="Solid lines are the core pathways and dashed lines the variants. Capture price is revenue divided by energy.")
    sl = new(ctx, s, t)
    for i, tech in enumerate((PV, WIND)):
        data = [[get(sc, tech, y) for y in st.years] for sc in scs]
        lines(ctx, sl, ctx.deck.box(A, f"chart{i + 1}"), scs, lambda sc, tech=tech: [get(sc, tech, y) for y in st.years],
              title=f"{tech} capture price ({st.price_unit})", dashed=lambda sc: sc.get("role") == "variant", ymax=cap(data))
    ty = st.table_years[-5:]
    rows = [[st.price_unit] + [f"PV {y}" for y in ty] + [f"Wind {y}" for y in ty]]
    f = lambda v: "-" if v is None else f"{v:,.0f}"
    for sc in scs:
        rows.append([sc["label"]] + [f(get(sc, PV, y)) for y in ty] + [f(get(sc, WIND, y)) for y in ty])
    box = ctx.deck.box(A, "table")
    ctx.deck.table(sl, box, rows, widths=[1.7] + [1] * (2 * len(ty)), row_height=min(230000, box[3] // len(rows)))
    if t.get("note"):
        ctx.deck.note(sl, t["note"])


@slide("variant.avg_day_price")
def variant_avg_day(ctx, s):
    st = ctx.study
    gid, glab, y = s["ctx"]["gid"], s["ctx"]["group"], s["ctx"]["year"]
    scs = _pairs(ctx, gid)
    A = "chart_table_text"
    days = {sc["id"]: M.average_day(ctx.R.prices[sc["id"]], y) for sc in scs}
    vs = st.variants(gid)
    t = ctx.text(s["key"], message=f"Average day in {y}: "
                 + joinv(f"{ctx.money(min(days[v['id']]))} to {ctx.money(max(days[v['id']]))}" for v in vs) + f" per MWh in {labels(vs)}",
                 bullets=[f"{v['label']}: cheapest hour {days[v['id']].index(min(days[v['id']])):02d}:00, most expensive hour "
                          f"{days[v['id']].index(max(days[v['id']])):02d}:00." for v in vs],
                 note="Solid lines are the core pathways and dashed lines the variants. Hour shown is the hour starting.")
    sl = new(ctx, s, t)
    lines(ctx, sl, ctx.deck.box(A, "chart"), scs, lambda sc: days[sc["id"]], title=f"{y} ({st.price_unit})",
          cats=list(range(24)), dashed=lambda sc: sc.get("role") == "variant", ymax=cap(list(days.values())))
    rows = _avg_day_rows(ctx, scs, y)
    rows = [[r[0], r[1], r[3], r[4], r[5]] for r in rows]
    rows[0] = [str(y), "Night", "Midday", "Evening", "Day avg"]
    box = ctx.deck.box(A, "table")
    ctx.deck.table(sl, box, rows, widths=[1.7, 1, 1, 1, 1], row_height=min(300000, box[3] // len(rows)))
    tb = ctx.deck.box(A, "text")
    ctx.deck.bullets(sl, tb, t["bullets"], size=ctx.style["fonts"]["bullet_small"])
    if t.get("note"):
        ctx.deck.note(sl, t["note"])
