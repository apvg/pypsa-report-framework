"""Megaflex (WEPS) energy charge forecast linked to the model's hourly prices.

Standard library only. Method: see README.md. Inputs: a tariff file such as
tariff_za_2026.toml, hourly model prices by scenario and year, and (optional) hourly
solar and wind profiles for the offset calculation.
"""
import datetime as dt

K = ["HP", "HS", "HO", "LP", "LS", "LO"]
DAYS = ("wd", "sat", "sun")
_CAL = {}


def cal(tar, y):
    """Season letter, day type and hour of day for each of the 8,760 hours of year y."""
    key = (y, tuple(tar["high_season_months"]))
    if key not in _CAL:
        t0 = dt.datetime(y, 1, 1)
        sea, day, hr = [], [], []
        for i in range(8760):
            t = t0 + dt.timedelta(hours=i)
            sea.append("H" if t.month in tar["high_season_months"] else "L")
            wd = t.weekday()
            day.append("wd" if wd < 5 else ("sat" if wd == 5 else "sun"))
            hr.append(t.hour)
        _CAL[key] = (sea, day, hr)
    return _CAL[key]


def labels(tar, clock, y):
    sea, day, hr = cal(tar, y)
    return [s + clock[f"{s}_{d}"][h] for s, d, h in zip(sea, day, hr)]


def hourly_shape(tar, p, years):
    """Average price by season, day type and hour of day over the given years."""
    out = {}
    for s in "HL":
        for d in DAYS:
            acc = [0.0] * 24
            for y in years:
                sea, day, hr = cal(tar, y)
                tot, n = [0.0] * 24, [0] * 24
                for v, a, b, h in zip(p[y], sea, day, hr):
                    if a == s and b == d:
                        tot[h] += v; n[h] += 1
                acc = [x + (t / k if k else 0.0) for x, t, k in zip(acc, tot, n)]
            out[f"{s}_{d}"] = [x / len(years) for x in acc]
    return out


def derive_clock(tar, p, years):
    """Rank the hours on price, keeping today's number of peak, standard and off-peak hours."""
    c = {}
    for key, v in hourly_shape(tar, p, years).items():
        today = tar["periods"][key]
        npk, nst = today.count("P"), today.count("S")
        order = sorted(range(24), key=lambda h: -v[h])
        lab = ["O"] * 24
        for r, h in enumerate(order):
            lab[h] = "P" if r < npk else ("S" if r < npk + nst else "O")
        c[key] = "".join(lab)
    return c


def period_avg(tar, p, years, clock):
    r = {k: [] for k in K}
    for y in years:
        lab = labels(tar, clock, y)
        s, n = {k: 0.0 for k in K}, {k: 0 for k in K}
        for v, l in zip(p[y], lab):
            s[l] += v; n[l] += 1
        for k in K:
            r[k].append(s[k] / n[k] if n[k] else 0.0)
    return {k: sum(v) / len(v) for k, v in r.items()}


def wavg(tar, rates):
    return sum(rates[k] * tar["hours"][k] for k in K) / sum(tar["hours"].values())


def real_factor(tar, y):
    """Cumulative real change from approved increases up to year y."""
    f = 1.0
    for yy, inc in sorted((int(a), b) for a, b in tar.get("approved_increases", {}).items()):
        if yy <= y:
            f *= (1 + inc) / (1 + tar["inflation"])
    return f


def window(tar, R, years):
    """Model years that inform the review in year R: the years after it when the reviews are
    forward-looking, otherwise the years before it."""
    if tar.get("forward_looking"):
        n = tar.get("review_lookahead_years", 4)
        return [y for y in range(R + 1, R + n + 1) if y in years]
    lb = tar.get("review_lookback_years", 3)
    return [y for y in range(R - lb, R) if y in years]


def clocks(tar, prices_main, years):
    out = {0: dict(tar["periods"])}
    last = None
    for R in tar["review_years"]:
        w = [y for y in window(tar, R, years) if y in prices_main]
        if R > years[-1] or not w:
            continue
        if last and tar.get("hold_periods_after") and R > tar["hold_periods_after"]:
            out[R] = dict(out[last])
        else:
            out[R] = derive_clock(tar, prices_main, w)
            for k, v in tar.get("period_overrides", {}).items():
                yy, key = k.split(".")
                if int(yy) == R:
                    out[R][key] = v
        last = R
    return out


def hourly(tar, rates, clock, y):
    """The energy rate in each of the 8,760 hours of year y."""
    return [rates[l] for l in labels(tar, clock, y)]


def day_profile(vals):
    """Average by hour of day of an 8,760-hour series that starts at 00:00."""
    return [sum(vals[h::24]) / len(vals[h::24]) for h in range(24)]


def forecast(tar, prices, years, CL, pv=None, wind=None):
    """Forecast for one scenario. prices: {year: [8760]}. Returns {year: row dict}.

    Each row holds two views. "No further change" (keys b_*): the approved tariff held flat in
    real terms with today's periods. "APV assumptions" (plain keys): reviews change the
    periods, the rates and the level."""
    E0 = tar["rates"]
    reb = tar.get("rebalancing", {})
    ref = tar["energy_reference_year"]
    fwd = tar.get("forward_looking", False)
    revs = sorted(r for r in CL if r)
    mavg = {y: sum(prices[y]) / len(prices[y]) for y in years}
    cut = lambda y: (1 - reb.get("energy_cut", 0)) if reb and y >= reb["year"] else 1.0
    ereg = {y: wavg(tar, E0) * real_factor(tar, y) * cut(y) for y in years}
    delta, run = {}, 0.0
    if fwd:
        # level steps at each review, by the change in the model price over the years that follow
        ref_years = [y for y in years if ref <= y <= (revs[0] if revs else years[-1])]
        mref_level = sum(mavg[y] for y in ref_years) / len(ref_years)
        for y in years:
            if y in revs:
                w = window(tar, y, years)
                run = max(run, sum(mavg[k] for k in w) / len(w) - mref_level)
            delta[y] = run
    else:
        n = tar.get("energy_average_years", 5)
        ref_years = [ref]
        for y in years:
            if y > ref:
                w = [mavg[k] for k in range(max(ref, y - n + 1), y + 1)]
                run = max(run, sum(w) / len(w) - mavg[ref])
            delta[y] = run
    level = {y: ereg[y] + delta[y] for y in years}
    last = max(years)
    base = {k: E0[k] * real_factor(tar, last) * cut(last) for k in K}
    mref = period_avg(tar, prices, ref_years, CL[0])
    clock, struct, rows = CL[0], dict(E0), {}
    for y in years:
        if y in CL and y != 0:
            clock = CL[y]
            m = period_avg(tar, prices, window(tar, y, years), clock)
            struct = {k: base[k] + m[k] - mref[k] for k in K}
        scale = level[y] / wavg(tar, struct)
        rates = {k: struct[k] * scale for k in K}
        h = hourly(tar, rates, clock, y)
        brates = {k: E0[k] * real_factor(tar, y) for k in K}
        bh = hourly(tar, brates, CL[0], y)
        row = dict(rates, model=mavg[y], level=level[y], ereg=ereg[y], flat=sum(h) / len(h),
                   clock=clock, b_flat=sum(bh) / len(bh), b_rates=brates)
        for nm, prof in (("pv", pv), ("wind", wind)):
            if prof:
                tot = sum(prof)
                row[nm] = sum(a * b for a, b in zip(h, prof)) / tot
                row["b_" + nm] = sum(a * b for a, b in zip(bh, prof)) / tot
                row["model_" + nm] = sum(a * b for a, b in zip(prices[y], prof)) / tot
        rows[y] = row
    return rows


def drivers(tar, rows, col, years):
    """Year-on-year change in a forecast column split into its drivers."""
    reb = tar.get("rebalancing", {})
    out = {}
    for y in years[1:]:
        a, b = rows[y - 1], rows[y]
        tot = b[col] / a[col]
        ners = real_factor(tar, y) / real_factor(tar, y - 1)
        rb = (1 - reb.get("energy_cut", 0)) if reb and y == reb["year"] else 1.0
        en = (b["level"] / b["ereg"]) / (a["level"] / a["ereg"])
        out[y] = {"nersa": ners - 1, "rebal": rb - 1, "energy": en - 1,
                  "tou": tot / (ners * rb * en) - 1, "total": tot - 1, "value": b[col]}
    return out
