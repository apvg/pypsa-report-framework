"""Built-in slides that use the hourly summary (run "python -m pypsa_report hourly" first).

Dispatch, supply stack, curtailment, price-setting technology, fleet flexing,
operating reserves and inertia. Every builder returns False when the hourly summary
does not hold what it needs, so the slide is skipped and reported.
"""
import copy
from lxml import etree
from .build import slide
from .deck import rgb
from .slides_core import new, labels, joinv, milestone_years, _three
from . import metrics as M
from . import hourly as H

NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
f0 = lambda v: "-" if v is None else f"{v:,.0f}"
HOURS = [f"{h:02d}" for h in range(24)]
HOUR_LABELS = [f"{h:02d}" if h % 3 == 0 else "" for h in range(24)]


def hs(ctx):
    if "_hourly" not in ctx._cache:
        ctx._cache["_hourly"] = H.load(ctx.study)
    return ctx._cache["_hourly"]


def years_of(ctx, sid, wanted=None):
    d = hs(ctx).get(sid, {})
    ys = sorted(int(y) for y in d)
    return [y for y in ys if wanted is None or y in wanted]


def get(ctx, sid, y):
    return hs(ctx).get(sid, {}).get(str(y))


def main_sc(ctx):
    st = ctx.study
    m = st.raw["study"].get("main_scenario")
    return st.scenario(m) if m else st.core[len(st.core) // 2]


def tcol(ctx, t):
    return ctx.style["technology_colours"].get(t, "7F7F7F")


def overlay_lines(chart, n, colour="000000"):
    """Turn the last n series of a column chart into dashed lines on the same axes."""
    plot = chart._chartSpace.find(f".//{{{NS}}}barChart")
    sers = plot.findall(f"{{{NS}}}ser")[-n:]
    line = etree.SubElement(plot.getparent(), f"{{{NS}}}lineChart")
    plot.addnext(line)
    etree.SubElement(line, f"{{{NS}}}grouping").set("val", "standard")
    etree.SubElement(line, f"{{{NS}}}varyColors").set("val", "0")
    for se in sers:
        plot.remove(se)
        for tag in ("invertIfNegative", "spPr"):
            for e in se.findall(f"{{{NS}}}{tag}"):
                se.remove(e)
        sp = etree.fromstring(
            f'<c:spPr xmlns:c="{NS}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            f'<a:ln w="19050" cap="rnd"><a:solidFill><a:srgbClr val="{colour}"/></a:solidFill>'
            f'<a:prstDash val="dash"/><a:round/></a:ln></c:spPr>')
        tx = se.find(f"{{{NS}}}tx")
        tx.addnext(sp)
        mk = etree.fromstring(f'<c:marker xmlns:c="{NS}"><c:symbol val="none"/></c:marker>')
        sp.addnext(mk)
        etree.SubElement(se, f"{{{NS}}}smooth").set("val", "0")
        line.append(se)
    etree.SubElement(line, f"{{{NS}}}marker").set("val", "1")
    for ax in plot.findall(f"{{{NS}}}axId"):
        line.append(copy.deepcopy(ax))


# ------------------------------------------------------------------ dispatch
def _dispatch_panels(ctx, s, panels, t):
    """panels: list of (title, summary entry). Three stacked average-day charts and a legend strip."""
    A = "three_charts_legend"
    a = ctx.style["archetypes"][A]
    techs = M.ordered(ctx.study, ctx.style, sorted({k for _, e in panels for k, v in e["dispatch_day"].items()
                                                    if max(abs(x) for x in v) > 20}))
    sl = new(ctx, s, t)
    top = max(sum(max(e["dispatch_day"].get(k, [0] * 24)[h], 0) for k in techs) for _, e in panels for h in range(24))
    low = min(sum(min(e["dispatch_day"].get(k, [0] * 24)[h], 0) for k in techs) for _, e in panels for h in range(24))
    ymax = (int(top / 5000) + 1) * 5
    ymin = -(int(-low / 5000) + 1) * 5 if low < -50 else 0
    for i, (title, e) in enumerate(panels[:3]):
        ser = [(k, [v / 1000 for v in e["dispatch_day"].get(k, [0] * 24)], tcol(ctx, k)) for k in techs]
        ch = ctx.deck.bar_chart(sl, tuple(a[f"chart{i + 1}"]), HOUR_LABELS, ser, stacked=True, legend=False,
                                title=f"{title} (GW)", ymax=ymax, ymin=ymin, decimals=2)
        ch.plots[0].gap_width = 30
        ctx.record(s["key"], title, ["Technology"] + HOURS, [[n] + [round(v, 2) for v in vals] for n, vals, _ in ser])
    ctx.deck.legend_strip(sl, tuple(a["legend"]), [(k, tcol(ctx, k)) for k in techs], pitch=a["legend_pitch"])
    if t.get("note"):
        ctx.deck.note(sl, t["note"], tuple(a["note"]))


def _midday_evening(e, k):
    d = e["dispatch_day"].get(k, [0] * 24)
    return sum(d[11:14]) / 3000, sum(d[18:21]) / 3000


NOTE_DAY = "Average over all days of the year, by hour of day. Storage charging is shown below zero."


@slide("compare.dispatch")
def compare_dispatch(ctx, s):
    st = ctx.study
    core = st.core[:3]
    y = s["ctx"].get("year") or (st.snapshot_years[0] if st.snapshot_years else None)
    panels = [(c["label"], get(ctx, c["id"], y)) for c in core]
    if not y or any(e is None for _, e in panels):
        return False
    pv = lambda c, yy: f"{sum(_midday_evening(get(ctx, c['id'], yy), k)[0] for k in ('Utility PV', 'Rooftop PV')):,.0f} GW"
    t = ctx.text(s["key"], message=f"Average day in {y}: solar supplies {_three(ctx, pv, y)} at midday in {labels(core)}", note=NOTE_DAY)
    s = dict(s, title=s["title"].replace("{year}", str(y)))
    _dispatch_panels(ctx, s, panels, t)


@slide("scenario.dispatch_years")
def scenario_dispatch(ctx, s):
    st = ctx.study
    sid = s["ctx"]["scenario"]
    ys = years_of(ctx, sid, milestone_years(st))[:3] or years_of(ctx, sid)[:3]
    if not ys:
        return False
    panels = [(str(y), get(ctx, sid, y)) for y in ys]
    inflex = st.raw.get("hourly", {}).get("inflexible_technologies", ["Coal"])[0]
    c = [_midday_evening(e, inflex) for _, e in panels]
    t = ctx.text(s["key"], message=f"{inflex} supplies {c[0][0]:,.0f} GW at midday in {ys[0]} and {c[-1][0]:,.0f} GW in {ys[-1]}",
                 note=NOTE_DAY)
    _dispatch_panels(ctx, s, panels, t)


@slide("scenario.supply_stack")
def supply_stack(ctx, s):
    st = ctx.study
    sid = s["ctx"]["scenario"]
    ys = years_of(ctx, sid, milestone_years(st))[:3] or years_of(ctx, sid)[:3]
    ys = [y for y in ys if y in ctx.R.prices.get(sid, {})]
    if not ys or "stack" not in get(ctx, sid, ys[0]):
        return False
    A = "two_charts_table"
    stk = {y: get(ctx, sid, y)["stack"] for y in ys}
    techs = sorted({k for y in ys for k in stk[y]}, key=lambda k: (max(stk[y].get(k, {}).get("mc", 0) for y in ys), k))
    y1 = ys[-1]
    zero = sum(v["mw"] for v in stk[y1].values() if v["mc"] <= st.low_price) / 1000
    tot = sum(v["mw"] for v in stk[y1].values()) / 1000
    t = ctx.text(s["key"], message=f"By {y1}, {zero:,.0f} GW of the {tot:,.0f} GW of generating capacity has a variable cost below {ctx.money(st.low_price, True)}")
    sl = new(ctx, s, t)
    ser = [(k, [stk[y].get(k, {}).get("mw", 0) / 1000 for y in ys], tcol(ctx, k)) for k in techs]
    ctx.deck.bar_chart(sl, ctx.deck.box(A, "chart1"), ys, ser, stacked=True, title="Capacity in variable-cost order (GW)", ymin=0)
    cols = [ctx.style["series_colours"][k] for k in ("neutral_light", "neutral_dark")] + [ctx.colour(st.scenario(sid))]
    dur = []
    for i, y in enumerate(ys):
        p = sorted(ctx.R.prices[sid][y], reverse=True)
        n = len(p)
        idx = sorted(set(list(range(0, n, max(1, n // 120))) + [n - 1]))
        dur.append((str(y), [100.0 * j / (n - 1) for j in idx], [p[j] for j in idx], cols[-len(ys):][i]))
    top = max(max(stk[y][k]["mc"] for k in stk[y] if stk[y][k]["mc"] < (st.price_cap or 1e9)) for y in ys)
    ctx.deck.xy_chart(sl, ctx.deck.box(A, "chart2"), dur, title=f"Price duration curve ({st.price_unit})",
                      ymax=(int(top * 1.6 / 500) + 1) * 500, xmax=100)
    rows = [[f"Variable cost ({st.price_unit})"] + techs]
    for y in ys:
        rows.append([str(y)] + [f0(stk[y][k]["mc"]) if k in stk[y] else "-" for k in techs])
    box = ctx.deck.box(A, "table")
    ctx.deck.table(sl, box, rows, widths=[2.2] + [1] * len(techs), row_height=min(300000, box[3] // len(rows)))
    ctx.record(s["key"], "Supply stack", ["Technology"] + [f"{y} GW" for y in ys] + [f"{y} variable cost" for y in ys],
               [[k] + [stk[y].get(k, {}).get("mw", 0) / 1000 for y in ys] + [stk[y].get(k, {}).get("mc") for y in ys] for k in techs])


# ------------------------------------------------------------------ analytics
def _common_years(ctx, core):
    ys = None
    for c in core:
        y = set(years_of(ctx, c["id"]))
        ys = y if ys is None else ys & y
    return sorted(ys or [])


@slide("analytics.curtailment")
def curtailment(ctx, s):
    st = ctx.study
    core = st.core
    ys = _common_years(ctx, core)
    if not ys:
        return False
    A = "two_charts_table_text"

    def tot(c, y, k):
        return sum(v[k] for v in get(ctx, c["id"], y)["curtailment"].values())
    share = {c["id"]: [100 * tot(c, y, "curtailed_gwh") / max(tot(c, y, "available_gwh"), 1e-9) for y in ys] for c in core}
    twh = {c["id"]: [tot(c, y, "curtailed_gwh") / 1000 for y in ys] for c in core}
    y1 = ys[-1]
    pc = lambda c, y: f"{share[c['id']][ys.index(y)]:.0f}%"
    m = main_sc(ctx)
    e = get(ctx, m["id"], y1) or get(ctx, core[0]["id"], y1)
    by = sorted(e["curtailment"].items(), key=lambda kv: -kv[1]["curtailed_gwh"])
    hours = [sum(v["by_hour"][h] for v in e["curtailment"].values()) for h in range(24)]
    pk = max(range(24), key=lambda h: hours[h])
    bl = [f"{by[0][0]} carries most of it: {by[0][1]['curtailed_gwh'] / 1000:,.1f} TWh of the {sum(v['curtailed_gwh'] for _, v in by) / 1000:,.1f} TWh curtailed in {m['label']} in {y1}.",
          f"It is a daytime effect. On the average {y1} day in {m['label']} it peaks at {hours[pk] / 1000:,.1f} GW at {pk:02d}:00."]
    t = ctx.text(s["key"], message=f"Curtailment of wind and solar in {y1}: {_three(ctx, pc, y1)} of available output in {labels(core)}",
                 bullets=bl)
    sl = new(ctx, s, t)
    ctx.deck.bar_chart(sl, ctx.deck.box(A, "chart1"), ys, [(c["label"], share[c["id"]], ctx.colour(c)) for c in core],
                       stacked=False, title="Curtailed share of available wind and solar (%)", ymin=0)
    ctx.deck.bar_chart(sl, ctx.deck.box(A, "chart2"), ys, [(c["label"], twh[c["id"]], ctx.colour(c)) for c in core],
                       stacked=False, title="Curtailed energy (TWh)", ymin=0)
    rows = [["Curtailed, TWh (share)"] + [str(y) for y in ys]]
    rows += [[c["label"]] + [f"{twh[c['id']][i]:,.1f} ({share[c['id']][i]:.0f}%)" for i in range(len(ys))] for c in core]
    box = ctx.deck.box(A, "table")
    ctx.deck.table(sl, box, rows, widths=[2] + [1] * len(ys), row_height=min(230000, box[3] // len(rows)))
    ctx.deck.bullets(sl, ctx.deck.box(A, "text"), t["bullets"], size=10)
    ctx.record(s["key"], "Curtailment", ["Scenario", "Measure"] + ys,
               [[c["label"], "share %"] + [round(v, 1) for v in share[c["id"]]] for c in core]
               + [[c["label"], "TWh"] + [round(v, 2) for v in twh[c["id"]]] for c in core])


@slide("analytics.price_setting")
def price_setting(ctx, s):
    st = ctx.study
    m = main_sc(ctx)
    ys = [y for y in years_of(ctx, m["id"]) if get(ctx, m["id"], y).get("price_setting")]
    if not ys:
        return False
    A = "chart_text"
    ps = {y: get(ctx, m["id"], y)["price_setting"] for y in ys}
    groups = sorted({g for y in ys for g in ps[y]}, key=lambda g: -sum(ps[y].get(g, 0) for y in ys))
    pct = lambda g, y: 100.0 * ps[y].get(g, 0) / sum(ps[y].values())
    pal = ctx.style["series_colours"]
    other = {"Storage or other": pal["neutral_light"], "Wind and solar surplus": ctx.style["technology_colours"].get("Utility PV", "F2C14E"),
             "Unserved energy or DSM": ctx.style["technology_colours"].get("Unserved energy", "F05945")}
    g0 = groups[0]
    bl = [f"{g}: " + ", ".join(f"{pct(g, y):.0f}% in {y}" for y in (ys[0], ys[-1])) + "." for g in groups[:4]]
    bl.append("Storage or other covers hours in which no generator is at the margin: the price is the value of stored energy.")
    t = ctx.text(s["key"], message=f"{g0} sets the price in {pct(g0, ys[0]):.0f}% of hours in {ys[0]} and {pct(g0, ys[-1]):.0f}% in {ys[-1]} ({m['label']})",
                 heading="Who sets the price", bullets=bl,
                 note="A technology sets the price when it is part-loaded and the hourly price is within 5% of its variable cost.")
    sl = new(ctx, s, t)
    ser = [(g, [pct(g, y) for y in ys], other.get(g) or tcol(ctx, g)) for g in groups]
    ctx.deck.bar_chart(sl, ctx.deck.box(A, "chart"), ys, ser, stacked=True, title=f"Share of hours by price-setting technology, {m['label']} (%)",
                       ymax=100, ymin=0)
    ctx.deck.bullets(sl, ctx.deck.box(A, "text"), t["bullets"], heading=t.get("heading"))
    if t.get("note"):
        ctx.deck.note(sl, t["note"])
    ctx.record(s["key"], "Price-setting hours", ["Group"] + ys, [[g] + [ps[y].get(g, 0) for y in ys] for g in groups])


@slide("analytics.thermal_flexing")
def thermal_flexing(ctx, s):
    st = ctx.study
    core = st.core
    ys = _common_years(ctx, core)
    tech = st.raw.get("hourly", {}).get("inflexible_technologies", ["Coal"])[0]
    if not ys or any(tech not in get(ctx, c["id"], y)["flex"] for c in core for y in ys):
        return False
    A = "widechart_table_text"
    fx = lambda c, y: get(ctx, c["id"], y)["flex"][tech]
    m = main_sc(ctx)
    y0, y1 = ys[0], ys[-1]
    a, b = fx(m, y0), fx(m, y1)
    bl = [f"{m['label']}: average output falls from {a['mean'] / 1000:,.1f} GW in {y0} to {b['mean'] / 1000:,.1f} GW in {y1}.",
          f"The fleet swings between {b['min'] / 1000:,.1f} and {b['max'] / 1000:,.1f} GW within {y1}, against a minimum stable level of {b['sum_p_min'] / 1000:,.1f} GW.",
          f"Hours at minimum generation in {y1}: " + joinv(f"{fx(c, y1)['hours_at_min']:,.0f}" for c in core) + f" in {labels(core)}."]
    t = ctx.text(s["key"], message=f"{tech} output in {m['label']} averages {a['mean'] / 1000:,.1f} GW in {y0} and {b['mean'] / 1000:,.1f} GW in {y1}",
                 bullets=bl)
    s = dict(s, title=s["title"].replace("Coal", tech))
    sl = new(ctx, s, t)
    pal = ctx.style["series_colours"]
    ser = [(c["label"] + " average", [fx(c, y)["mean"] / 1000 for y in ys], ctx.colour(c)) for c in core]
    ser += [(f"{m['label']} highest hour", [fx(m, y)["max"] / 1000 for y in ys], pal["neutral_dark"], True),
            (f"{m['label']} lowest hour", [fx(m, y)["min"] / 1000 for y in ys], pal["neutral_light"], True)]
    ctx.deck.line_chart(sl, ctx.deck.box(A, "chart"), ys, ser, title=f"{tech} output (GW)", decimals=2)
    rows = [[f"{m['label']}, GW"] + [str(y) for y in ys]]
    for lab, k in (("Installed", "installed"), ("Highest hour", "max"), ("Average", "mean"), ("Lowest hour", "min"), ("Minimum stable level", "sum_p_min")):
        rows.append([lab] + [f"{fx(m, y)[k] / 1000:,.1f}" for y in ys])
    rows.append(["Stations running"] + [str(fx(m, y)["stations"]) for y in ys])
    box = ctx.deck.box(A, "table")
    ctx.deck.table(sl, box, rows, widths=[2.2] + [1] * len(ys), row_height=min(300000, box[3] // len(rows)))
    ctx.deck.bullets(sl, ctx.deck.box(A, "text"), t["bullets"], size=10)
    ctx.record(s["key"], f"{tech} output GW", ["Series"] + ys, [[x[0]] + [round(v, 2) for v in x[1]] for x in ser])


# ------------------------------------------------------------------ reserves
def _req(ctx, sid, ys):
    return [get(ctx, sid, y)["reserve"].get("requirement_mw") for y in ys]


@slide("reserves.requirement")
def reserves_requirement(ctx, s):
    m = main_sc(ctx)
    ys = [y for y in years_of(ctx, m["id"]) if "reserve" in get(ctx, m["id"], y)]
    req = _req(ctx, m["id"], ys) if ys else []
    if not ys or any(v is None for v in req):
        return False
    A = "chart_text"
    rows = get(ctx, m["id"], ys[0])["reserve"].get("requirement_rows") or {}
    bl = [f"The requirement is {req[0]:,.0f} MW in {ys[0]} and {req[-1]:,.0f} MW in {ys[-1]}.",
          ("Reserve products in the model: " + ", ".join(rows) + "." if rows else "The requirement is set in the study configuration, not in the model."),
          "Reserve products that are not listed here are outside the model."]
    t = ctx.text(s["key"], message=f"The reserve requirement is {req[0]:,.0f} MW in {ys[0]} and {req[-1]:,.0f} MW in {ys[-1]}",
                 heading="Key points", bullets=bl,
                 note=ctx.study.raw.get("operating_reserves", {}).get(
                     "requirement_source", "Requirement from the model's reserves.csv." if rows else "Requirement from the study configuration."))
    sl = new(ctx, s, t)
    ctx.deck.line_chart(sl, ctx.deck.box(A, "chart"), ys, [("Requirement", req, ctx.style["colours"]["brand_green"])],
                        title="Reserve requirement (MW)", legend=False)
    ctx.deck.bullets(sl, ctx.deck.box(A, "text"), t["bullets"], heading=t.get("heading"))
    ctx.deck.note(sl, t["note"])
    ctx.record(s["key"], "Reserve requirement MW", ["Year"] + ys, [["Requirement"] + req])


@slide("reserves.operating_reserves")
def reserves_post(ctx, s):
    m = main_sc(ctx)
    ys = [y for y in years_of(ctx, m["id"]) if "reserve" in get(ctx, m["id"], y)]
    if not ys:
        return False
    A = "chart_text"
    rv = {y: get(ctx, m["id"], y)["reserve"] for y in ys}
    techs = M.ordered(ctx.study, ctx.style, sorted({k for y in ys for d in ("up", "down") for k, v in rv[y][d].items() if v > 5}))
    req = _req(ctx, m["id"], ys)
    has_req = all(v is not None for v in req)
    y1 = ys[-1]
    up, dn = rv[y1]["up_total"], rv[y1]["down_total"]
    lead = lambda d: sorted(rv[y1][d].items(), key=lambda kv: -kv[1])[:2]
    bl = [f"Available up reserve averages {up['mean']:,.0f} MW in {y1}; down averages {dn['mean']:,.0f} MW.",
          f"The tightest hour of {y1} has {up['min']:,.0f} MW up and {dn['min']:,.0f} MW down.",
          f"In {y1} " + " and ".join(f"{k} ({v:,.0f} MW)" for k, v in lead("up")) + " lead the up reserve."]
    if has_req:
        su, sd = sum(rv[y]["short_up"] for y in ys), sum(rv[y]["short_down"] for y in ys)
        msg = (f"The dispatch could have held the requirement in every hour ({m['label']})" if su + sd == 0 else
               f"The dispatch is short of the requirement in {su:,.0f} hours up and {sd:,.0f} hours down ({m['label']})")
        bl.insert(1, f"That is {up['mean'] / req[-1]:,.1f} times the {req[-1]:,.0f} MW requirement.")
    else:
        msg = f"The {y1} dispatch leaves {up['mean'] / 1000:,.1f} GW of up reserve and {dn['mean'] / 1000:,.1f} GW of down reserve on average ({m['label']})"
        bl.append("The model holds no reserve requirement, so this is a check after the run, not a constraint in it.")
    t = ctx.text(s["key"], message=msg, heading="What the dispatch could hold", bullets=bl,
                 note="Available = the most each unit could hold given the dispatch. Running units only, within their hourly ramp rate. "
                      "Storage is not limited by its state of charge, so this is an upper bound. Annual average MW.")
    sl = new(ctx, s, t)
    ser = [(k, [rv[y]["up"].get(k, 0) for y in ys], tcol(ctx, k)) for k in techs]
    ser += [(k + " ", [-rv[y]["down"].get(k, 0) for y in ys], tcol(ctx, k)) for k in techs]
    if has_req:
        ser += [("Requirement", req, "000000"), ("Requirement ", [-v for v in req], "000000")]
    ch = ctx.deck.bar_chart(sl, ctx.deck.box(A, "chart"), ys, ser, stacked=True, legend=True,
                            title=f"Available reserve, {m['label']} (MW, up above zero, down below)", decimals=0)
    if has_req:
        overlay_lines(ch, 2)
    _trim_legend(ch, len(techs), [len(ser) - 1] if has_req else [])
    ctx.deck.bullets(sl, ctx.deck.box(A, "text"), t["bullets"], heading=t.get("heading"))
    ctx.deck.note(sl, t["note"])
    ctx.record(s["key"], "Available reserve MW", ["Series"] + ys,
               [[k + " up"] + [rv[y]["up"].get(k, 0) for y in ys] for k in techs]
               + [[k + " down"] + [rv[y]["down"].get(k, 0) for y in ys] for k in techs]
               + ([["Requirement"] + req] if has_req else []))


def _trim_legend(chart, n_tech, extra):
    """Hide the legend entries of the mirrored (down) series."""
    leg = chart._chartSpace.find(f".//{{{NS}}}legend")
    pos = leg.find(f"{{{NS}}}legendPos")
    total = len(chart._chartSpace.findall(f".//{{{NS}}}ser"))
    for i in list(range(n_tech, 2 * n_tech)) + [j for j in extra if j < total]:
        le = etree.Element(f"{{{NS}}}legendEntry")
        etree.SubElement(le, f"{{{NS}}}idx").set("val", str(i))
        etree.SubElement(le, f"{{{NS}}}delete").set("val", "1")
        pos.addnext(le)


@slide("reserves.inertia")
def reserves_inertia(ctx, s):
    st = ctx.study
    core = st.core
    ys = _common_years(ctx, core)
    m = main_sc(ctx)
    if not ys or "inertia" not in get(ctx, m["id"], ys[0]):
        return False
    A = "two_charts_text"
    iv = lambda c, y: get(ctx, c["id"], y)["inertia"]
    techs = M.ordered(st, ctx.style, sorted({k for y in ys for k, v in iv(m, y)["by_tech_mean"].items() if v > 0.05}))
    y0, y1 = ys[0], ys[-1]
    a, b = iv(m, y0), iv(m, y1)
    floor = st.raw.get("inertia", {}).get("floor_gws")
    icfg = st.raw.get("inertia", {})
    Hs = dict(H.DEFAULT_H, **icfg.get("constant_s", {}))
    bl = [f"{m['label']}: average inertia falls from {a['total']['mean']:,.0f} GW.s in {y0} to {b['total']['mean']:,.0f} GW.s in {y1}.",
          f"The lowest hour falls from {a['total']['min']:,.0f} to {b['total']['min']:,.0f} GW.s. Low hours are the midday hours in which solar displaces synchronous plant.",
          "Wind, solar and batteries add no inertia here. Grid-forming inverters or synchronous condensers would be additional."]
    if floor:
        bl.append(f"Hours below the {floor:,.0f} GW.s floor in {y1}: " + joinv(f"{iv(c, y1)['hours_below']:,.0f}" for c in core) + f" in {labels(core)}.")
    t = ctx.text(s["key"], message=f"System inertia in {m['label']} falls from {a['total']['mean']:,.0f} GW.s in {y0} to {b['total']['mean']:,.0f} GW.s in {y1} as synchronous plant retires",
                 bullets=bl,
                 note="Inertia = inertia constant H times the rated MVA of running synchronous plant, estimated from the dispatch at "
                      f"{100 * icfg.get('average_loading', 0.8):.0f}% loading. H in seconds: "
                      + ", ".join(f"{k} {Hs[k]:g}" for k in techs) + ". Assumed values.")
    sl = new(ctx, s, t)
    ser = [(k, [iv(m, y)["by_tech_mean"].get(k, 0) for y in ys], tcol(ctx, k)) for k in techs]
    ctx.deck.bar_chart(sl, ctx.deck.box(A, "chart1"), ys, ser, stacked=True, title=f"Average inertia by technology, {m['label']} (GW.s)", ymin=0)
    lo = [(c["label"], [iv(c, y)["total"]["min"] for y in ys], ctx.colour(c)) for c in core]
    if floor:
        lo.append(("Floor", [floor] * len(ys), ctx.style["series_colours"]["neutral_dark"], True))
    ctx.deck.line_chart(sl, ctx.deck.box(A, "chart2"), ys, lo, title="Inertia in the lowest hour of the year (GW.s)", decimals=1)
    tb = ctx.deck.box(A, "text")
    ctx.deck.bullets(sl, (tb[0], tb[1], tb[2], tb[3] - 250000), t["bullets"], size=10.5)
    ctx.deck.note(sl, t["note"])
    ctx.record(s["key"], "Inertia GW.s", ["Series"] + ys, [[k] + v for k, v, _ in ser] + [[x[0] + " lowest hour"] + x[1] for x in lo])
