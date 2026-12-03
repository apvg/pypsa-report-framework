"""Price and system metrics. Definitions are fixed here so every report uses the same ones.

average price      simple average of the hourly price in the year
capture price      revenue of a technology divided by its energy (links workbook)
4-hour arbitrage   mean of the 4 most expensive hours minus mean of the 4 cheapest
                   hours of each day, averaged over the year
low-price hours    hours with a price below low_price_threshold in study.toml (default 1)
cap-price hours    hours at or above the price cap threshold in study.toml
"""
from statistics import mean


def average_price(prices):
    return {y: mean(v) for y, v in prices.items() if v}


def bess_arbitrage(prices, hours=4):
    out = {}
    for y, v in prices.items():
        spreads = []
        for d in range(len(v) // 24):
            day = sorted(v[d * 24:(d + 1) * 24])
            spreads.append(mean(day[-hours:]) - mean(day[:hours]))
        if spreads:
            out[y] = mean(spreads)
    return out


def hours_below(prices, level=1.0):
    return {y: sum(1 for p in v if p < level) for y, v in prices.items()}


def hours_at_or_above(prices, level):
    return {y: sum(1 for p in v if p >= level) for y, v in prices.items()}


def average_day(prices, year):
    v = prices[year]
    n = len(v) // 24
    return [mean(v[d * 24 + h] for d in range(n)) for h in range(24)]


def duration_curve(prices, year, points=200):
    v = sorted(prices[year], reverse=True)
    step = max(1, len(v) // points)
    idx = list(range(0, len(v), step)) + [len(v) - 1]
    return [100.0 * i / (len(v) - 1) for i in idx], [v[i] for i in idx]


def capture_price(results, sid, techs=None):
    """{tech: {year: price}} = captured revenue (millions) / energy (GWh) * 1000."""
    rev = results.by_tech(sid, "captured_revenue")
    en = results.by_tech(sid, "energy_plan")
    out = {}
    for t in rev:
        if techs and t not in techs:
            continue
        out[t] = {y: (1000.0 * rev[t][y] / en[t][y]) if en.get(t, {}).get(y, 0) > 1e-6 else None
                  for y in rev[t]}
    return out


def unit_cost(results, sid):
    """{tech: {year: cost per MWh}} = total cost (millions) / energy (GWh) * 1000."""
    cost = results.by_tech(sid, "total_cost")
    en = results.by_tech(sid, "energy_plan")
    return {t: {y: (1000.0 * cost[t][y] / en[t][y]) if en.get(t, {}).get(y, 0) > 1e-6 else None
                for y in cost[t]} for t in cost}


def capacity_gw(results, sid):
    """Installed capacity by technology in GW. Unserved energy is left out;
    DSM is shown at its peak use in the year (max_energy sheet)."""
    st = results.study
    kind = {t["name"]: t.get("kind", "generation") for t in st.technologies}
    cap = results.by_tech(sid, "installed_capacity", 1e-3)
    peak = results.by_tech(sid, "max_energy", 1e-3)
    out = {}
    for t, d in cap.items():
        if kind[t] == "unserved":
            continue
        out[t] = peak.get(t, d) if kind[t] == "dsm" else d
    return out


def energy_twh(results, sid):
    return results.by_tech(sid, "energy_plan", 1e-3)


def ordered(study, style, techs):
    """Technologies in the house stacking order, then any others."""
    order = list(style["technology_colours"])
    return [t for t in order if t in techs] + [t for t in techs if t not in order]


def reserve_margin(results, sid):
    """Reserve margin by year. See docs/DATA_CONTRACT.md, section Reserves.

    firm capacity = sum over technologies of installed capacity x capacity credit
    margin        = firm capacity / peak demand - 1
    Returns {year: {"firm": GW, "installed": GW, "peak": GW, "margin": share, "by_tech": {...}}}
    or None when no peak demand is configured.
    """
    st = results.study
    rs = st.reserves
    peak = {int(k): float(v) for k, v in rs.get("peak_demand_mw", {}).items()}
    if not peak:
        return None
    credit = rs.get("capacity_credit", {})
    default = rs.get("default_capacity_credit", 1.0)
    cap = capacity_gw(results, sid)
    kind = {t["name"]: t.get("kind", "generation") for t in st.technologies}
    out = {}
    for y in st.years:
        if y not in peak:
            continue
        bt = {t: d.get(y, 0.0) * credit.get(t, default) for t, d in cap.items() if kind[t] != "dsm"}
        firm = sum(bt.values())
        pk = peak[y] / 1000.0
        out[y] = {"firm": firm, "installed": sum(d.get(y, 0.0) for d in cap.values()),
                  "peak": pk, "margin": firm / pk - 1.0, "by_tech": bt}
    return out
