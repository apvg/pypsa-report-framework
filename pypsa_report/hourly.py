"""Hourly analysis from the PyPSA CSV exports: dispatch, curtailment, price-setting technology,
fleet flexing, operating reserve headroom and system inertia.

The hourly CSV folders are large (about 30 MB per scenario-year), so this step reads them once
and writes a small summary file, "hourly_summary.json", to the report output folder. The slide
builders only read the summary. Run it where the CSV files are:

    python -m pypsa_report hourly <study.toml>

and copy hourly_summary.json to the output folder if the report is built on another machine.

Expected layout: <hourly folder>/<scenario hourly_folder>/<year>/<subfolder>/ with
links.csv, links-p1.csv and links-p_max_pu.csv (see docs/DATA_CONTRACT.md).

Definitions (all configurable in study.toml, see docs/DATA_CONTRACT.md):
  output            minus p1 of the link (MW delivered); negative when storage charges
  available         p_nom_opt x p_max_pu in the hour
  curtailment       available minus output, for wind and solar technologies
  reserve headroom  available minus output of dispatchable plant and storage. "Online" headroom
                    counts thermal stations that are running and all storage. Storage energy
                    limits are ignored, so this is an upper bound on what storage can sustain.
  inertia           sum of H x online capacity of synchronous plant, in GW.s. Online capacity
                    is output divided by an assumed average loading, capped at available.
"""
import csv
import json
import sys
from pathlib import Path
from .data import Results, tech_of, excluded

csv.field_size_limit(min(sys.maxsize, 2**31 - 1))   # C long is 32-bit on Windows
SUMMARY = "hourly_summary.json"
DEFAULT_H = {"Coal": 4.0, "Nuclear": 5.0, "Gas": 4.0, "Diesel peakers": 3.0, "Hydro": 3.0,
             "Pumped storage": 3.5, "CSP": 3.0, "RMIPPP": 3.0}


def _read_matrix(path, keep):
    """Read an hourly CSV into {column: [values]} for the columns in keep."""
    with open(path, newline="") as fh:
        rd = csv.reader(fh)
        head = next(rd)
        idx = [(i, h) for i, h in enumerate(head) if h in keep]
        out = {h: [] for _, h in idx}
        for row in rd:
            for i, h in idx:
                out[h].append(float(row[i]) if row[i] else 0.0)
    return out


def _pct(vals, q):
    s = sorted(vals)
    return s[min(len(s) - 1, int(q * len(s)))]


def _day(vals):
    n = len(vals) // 24
    return [sum(vals[d * 24 + h] for d in range(n)) / n for h in range(24)]


def read_requirement(folder):
    """Reserve requirement rows from the model's reserves.csv (level_area, value_mw), or {}."""
    for p in (folder / "reserves.csv", folder.parent / "Results_uc" / "reserves.csv",
              folder.parent / "Inputs" / "reserves.csv"):
        if p.exists():
            out = {}
            with open(p, newline="") as fh:
                for r in csv.DictReader(fh):
                    try:
                        out[r["level_area"]] = float(r["value_mw"])
                    except (KeyError, ValueError, TypeError):
                        pass
            return out
    return {}


def hourly_years(study):
    h = study.raw.get("hourly", {})
    ys = h.get("years") or sorted(set(study.table_years) | set(study.snapshot_years)
                                  | set(study.raw["study"].get("milestone_years", [])))
    return [y for y in ys if y in study.years]


def analyse(study, results, sid, year, folder, prices=None):
    st = study
    hcfg = st.raw.get("hourly", {})
    kind = {t["name"]: t.get("kind", "generation") for t in st.technologies}
    wanted = {r["name"]: r for r in results.links[sid]["installed_capacity"]["rows"] if not excluded(st, r)}
    static = {}
    with open(folder / "links.csv", newline="") as fh:
        for r in csv.DictReader(fh):
            if r["name"] in wanted:
                static[r["name"]] = r
    names = [n for n in static if tech_of(st, wanted[n])]
    tech = {n: tech_of(st, wanted[n]) for n in names}
    p1 = _read_matrix(folder / "links-p1.csv", set(names))
    pmx = _read_matrix(folder / "links-p_max_pu.csv", set(names)) if (folder / "links-p_max_pu.csv").exists() else {}
    names = [n for n in names if n in p1]
    T = len(next(iter(p1.values())))
    f = lambda n, k: float(static[n].get(k) or 0)
    pnom = {n: f(n, "p_nom_opt") for n in names}
    out = {n: [-v for v in p1[n]] for n in names}
    avail = {n: ([pnom[n] * v for v in pmx[n]] if n in pmx else [pnom[n] * f(n, "p_max_pu")] * T) for n in names}
    # a link fed by a generator with its own resource profile (for example hybrid PV behind a
    # limited link): the available output is the generator's resource, not the link rating
    gfile = folder / "generators-p_max_pu.csv"
    if gfile.exists() and (folder / "generators.csv").exists():
        gens = {}
        with open(folder / "generators.csv", newline="") as fh:
            for r in csv.DictReader(fh):
                gens[r["name"]] = r
        gpu = _read_matrix(gfile, set(gens))
        at_bus = {}
        for g, prof in gpu.items():
            cap_g = float(gens[g].get("p_nom_opt") or gens[g].get("p_nom") or 0)
            if cap_g > 0 and len(prof) == T:
                cur = at_bus.setdefault(gens[g]["bus"], [0.0] * T)
                for h in range(T):
                    cur[h] += cap_g * prof[h]
        for n in names:
            b0 = static[n].get("bus0")
            if n not in pmx and b0 in at_bus:
                avail[n] = at_bus[b0]
    techs = sorted(set(tech.values()))
    by = lambda series, t: [sum(series[n][h] for n in names if tech[n] == t) for h in range(T)]
    tout = {t: by(out, t) for t in techs}
    res = {"hours": T, "dispatch_day": {t: [round(v, 1) for v in _day(tout[t])] for t in techs},
           "energy_gwh": {t: round(sum(tout[t]) / 1000, 2) for t in techs}}

    # curtailment
    ct = hcfg.get("curtailment_technologies", ["Wind", "Utility PV", "Rooftop PV", "CSP"])
    res["curtailment"] = {}
    for t in ct:
        if t not in techs:
            continue
        av = by(avail, t)
        cur = [max(0.0, a - max(o, 0.0)) for a, o in zip(av, tout[t])]
        res["curtailment"][t] = {"available_gwh": round(sum(av) / 1000, 1),
                                 "dispatched_gwh": round(sum(tout[t]) / 1000, 1),
                                 "curtailed_gwh": round(sum(cur) / 1000, 1),
                                 "by_hour": [round(v, 1) for v in _day(cur)]}

    # fleet flexing
    res["flex"] = {}
    for t in hcfg.get("inflexible_technologies", ["Coal"]):
        if t not in techs:
            continue
        ns = [n for n in names if tech[n] == t and pnom[n] > 1]
        pmin = sum(pnom[n] * max(0.0, f(n, "p_min_pu")) for n in ns)
        o = tout[t]
        res["flex"][t] = {"installed": round(sum(pnom[n] for n in ns)), "stations": len(ns),
                          "min": round(min(o)), "mean": round(sum(o) / T), "max": round(max(o)),
                          "sum_p_min": round(pmin),
                          "hours_at_min": sum(1 for v in o if pmin > 0 and v <= pmin * 1.02),
                          "day": [round(v) for v in _day(o)]}

    # operating reserve: what the dispatch could have held (post-analysis)
    rcfg = st.raw.get("operating_reserves", {})
    rtech = rcfg.get("technologies") or [t for t in techs if kind[t] == "storage" or (
        kind[t] == "generation" and any(f(n, "marginal_cost") > 0 for n in names if tech[n] == t))]
    rtech = [t for t in rtech if t in techs]
    use_ramp = rcfg.get("limit_by_ramp_rate", True)
    up_all, dn_all = [0.0] * T, [0.0] * T
    ub, db = {}, {}
    for t in rtech:
        stor = kind[t] == "storage"
        tu, td = 0.0, 0.0
        for n in [n for n in names if tech[n] == t]:
            a, o, cap_ = avail[n], out[n], pnom[n]
            lo = cap_ * f(n, "p_min_pu")
            ru = cap_ * (f(n, "ramp_limit_up") or 1.0) if use_ramp else cap_
            rd = cap_ * (f(n, "ramp_limit_down") or 1.0) if use_ramp else cap_
            if stor:
                ru = rd = 2 * cap_
            for h in range(T):
                if not stor and o[h] <= 1.0:
                    continue            # a unit that is not running holds no regulating reserve
                u = min(max(0.0, a[h] - o[h]), ru)
                d = min(max(0.0, o[h] - lo), rd)
                up_all[h] += u; dn_all[h] += d
                tu += u; td += d
        ub[t], db[t] = round(tu / T), round(td / T)
    req_rows = read_requirement(folder)
    req = rcfg.get("requirement_mw")
    if isinstance(req, dict):
        req = req.get(str(year))
    if req is None and req_rows:
        req = max(req_rows.values())
    stat = lambda v: {"mean": round(sum(v) / T), "p05": round(_pct(v, 0.05)), "min": round(min(v))}
    res["reserve"] = {"up": ub, "down": db, "up_total": stat(up_all), "down_total": stat(dn_all),
                      "up_day": [round(v) for v in _day(up_all)], "down_day": [round(v) for v in _day(dn_all)],
                      "requirement_mw": req, "requirement_rows": req_rows,
                      "short_up": (sum(1 for v in up_all if v < req - 0.5) if req else None),
                      "short_down": (sum(1 for v in dn_all if v < req - 0.5) if req else None)}

    # supply stack: capacity and marginal cost by technology
    res["stack"] = {}
    for t in techs:
        if kind[t] != "generation":
            continue
        ns = [n for n in names if tech[n] == t and pnom[n] > 1]
        c = sum(pnom[n] for n in ns)
        if c > 1:
            res["stack"][t] = {"mw": round(c), "available_mw": round(sum(sum(avail[n]) for n in ns) / T),
                               "mc": round(sum(pnom[n] * f(n, "marginal_cost") for n in ns) / c, 1)}

    # inertia
    icfg = st.raw.get("inertia", {})
    H = dict(DEFAULT_H, **icfg.get("constant_s", {}))
    loading = icfg.get("average_loading", 0.8)
    floor = icfg.get("floor_gws")
    tot = [0.0] * T
    ib = {}
    for t in techs:
        if H.get(t, 0) <= 0:
            continue
        s = [0.0] * T
        for n in [n for n in names if tech[n] == t]:
            a, o = avail[n], out[n]
            cap_ = pnom[n]
            for h in range(T):
                run = abs(o[h]) if kind[t] == "storage" else max(0.0, o[h])
                if run > 1.0:
                    s[h] += H[t] * min(max(a[h], run), cap_ if cap_ > 0 else run, run / loading) / 1000.0
        ib[t] = round(sum(s) / T, 1)
        tot = [x + y for x, y in zip(tot, s)]
    srt = sorted(tot, reverse=True)
    res["inertia"] = {"by_tech_mean": ib, "total": {"mean": round(sum(tot) / T, 1), "p05": round(_pct(tot, 0.05), 1),
                                                      "min": round(min(tot), 1)},
                      "day": [round(v, 1) for v in _day(tot)],
                      "duration": [round(srt[min(T - 1, int(i * (T - 1) / 50))], 1) for i in range(51)],
                      "hours_below": (sum(1 for v in tot if v < floor) if floor else None)}

    # price-setting technology
    if prices and len(prices) == T:
        pcfg = hcfg.get("price_setting", {})
        tol_pct, tol_abs = pcfg.get("tolerance_pct", 0.05), pcfg.get("tolerance_abs", 10.0)
        cand = [n for n in names if kind[tech[n]] == "generation" and f(n, "marginal_cost") > 0]
        mc = {n: f(n, "marginal_cost") for n in cand}
        scar = [n for n in names if kind[tech[n]] in ("unserved", "dsm")]
        count = {}
        for h in range(T):
            p = prices[h]
            best, bd = None, None
            for n in cand:
                o = out[n][h]
                if o > 1.0 and o < avail[n][h] - 1.0:
                    d = abs(mc[n] - p)
                    if d <= max(tol_abs, tol_pct * p) and (bd is None or d < bd):
                        best, bd = tech[n], d
            if best is None:
                if any(out[n][h] > 1.0 for n in scar):
                    best = "Unserved energy or DSM"
                elif p < st.low_price:
                    best = "Wind and solar surplus"
                else:
                    best = "Storage or other"
            count[best] = count.get(best, 0) + 1
        res["price_setting"] = count
    return res


def run(study, log=print):
    """Read every configured scenario-year and write hourly_summary.json. Returns the summary."""
    hcfg = study.raw.get("hourly", {})
    if not hcfg.get("folder"):
        raise SystemExit("No [hourly] folder in study.toml.")
    root, sub = Path(hcfg["folder"]), hcfg.get("subfolder", "Results_opt")
    R = Results(study)
    path = study.output_folder / SUMMARY
    summary = json.loads(path.read_text()) if path.exists() else {}
    for sc in study.scenarios:
        if not sc.get("hourly_folder") or sc["id"] not in R.links:
            continue
        for y in hourly_years(study):
            folder = root / sc["hourly_folder"] / str(y) / sub
            if not (folder / "links-p1.csv").exists():
                log(f"missing {folder}")
                continue
            stamp = (folder / "links-p1.csv").stat().st_mtime
            old = summary.get(sc["id"], {}).get(str(y))
            if old and old.get("stamp") == stamp and "--force" not in sys.argv:
                continue
            pr = R.prices.get(sc["id"], {}).get(y)
            res = analyse(study, R, sc["id"], y, folder, pr)
            res["stamp"] = stamp
            summary.setdefault(sc["id"], {})[str(y)] = res
            log(f"read {sc['id']} {y}")
            path.write_text(json.dumps(summary))
    return summary


def load(study):
    """The hourly summary for a study, or {} if the hourly step has not been run."""
    p = study.output_folder / SUMMARY
    return json.loads(p.read_text()) if p.exists() else {}
