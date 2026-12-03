"""Check the input data against the data contract before any slide is built.

Run: python -m pypsa_report validate <study.toml>
Errors stop the build. Warnings must be read and either fixed or accepted by the user.
"""
from .data import Results, tech_of, excluded
from . import metrics as M

REQUIRED_SHEETS = ["installed_capacity", "energy_plan", "captured_revenue", "max_energy"]
OPTIONAL_SHEETS = ["total_cost", "charge_cost"]


def validate(study, results=None):
    """Return (errors, warnings, results)."""
    err, warn = [], []
    for sc in study.scenarios:
        for k in ("price_file", "links_file"):
            if sc.get(k) and not study.resolve(sc[k]).exists():
                err.append(f"{sc['id']}: {k} not found: {study.resolve(sc[k])}")
        if sc.get("role") == "core" and not (sc.get("price_file") and sc.get("links_file")):
            err.append(f"{sc['id']}: a core scenario needs both a price_file and a links_file")
        if sc.get("role") == "variant" and sc.get("base") not in [s["id"] for s in study.core]:
            err.append(f"{sc['id']}: base '{sc.get('base')}' is not a core scenario")
    ids = [s["id"] for s in study.scenarios]
    if not study.core:
        err.append('no scenario has role = "core". At least one is needed.')
    if len(set(ids)) != len(ids):
        err.append("scenario ids must be unique")
    m = study.raw["study"].get("main_scenario")
    if m and m not in [s["id"] for s in study.core]:
        err.append(f"main_scenario '{m}' is not a core scenario. Core scenarios: {', '.join(s['id'] for s in study.core)}")
    gids = [g["id"] for g in study.groups]
    for sc in study.scenarios:
        if sc.get("role") == "variant" and sc.get("group") not in gids:
            err.append(f"{sc['id']}: group '{sc.get('group')}' has no [[variant_groups]] entry")
        if sc.get("role") not in ("core", "variant"):
            err.append(f"{sc['id']}: role must be \"core\" or \"variant\"")
    from .config import ROOT
    for name in study.modules:
        if not (ROOT / "modules" / name).is_dir():
            err.append(f"module '{name}' not found in modules/")
    if not study.input_folder.is_dir():
        err.append(f"input_folder not found: {study.input_folder}")
    for key in ("table_years", "snapshot_years", "milestone_years"):
        out = [y for y in study.raw["study"].get(key, []) if y not in study.years]
        if out:
            warn.append(f"{key}: {', '.join(map(str, out))} outside {study.years[0]} to {study.years[-1]}, left out")
    h = study.raw.get("hourly")
    if h:
        from pathlib import Path
        if not Path(h.get("folder", "")).is_dir():
            warn.append(f"[hourly] folder not found: {h.get('folder')}. Slides that need the hourly export will be skipped.")
        elif not (study.output_folder / "hourly_summary.json").exists():
            warn.append('hourly export not read yet. Run "python -m pypsa_report hourly <study.toml>" before building.')
    if err:
        return err, warn, None
    R = results or Results(study)
    span = set(study.years)
    for sc in study.scenarios:
        sid = sc["id"]
        if sid in R.prices:
            pr = R.prices[sid]
            miss = sorted(span - set(pr))
            if miss:
                err.append(f"{sid}: price file has no data for {miss[0]} to {miss[-1]}")
            for y in sorted(span & set(pr)):
                n = len(pr[y])
                if n not in (8760, 8784):
                    err.append(f"{sid} {y}: {n} hourly prices, expected 8760")
                    break
            neg = [y for y in sorted(span & set(pr)) if pr[y] and min(pr[y]) < -1]
            if neg:
                warn.append(f"{sid}: negative prices in {neg[0]}" + (f" to {neg[-1]}" if len(neg) > 1 else ""))
            av = M.average_price({y: pr[y] for y in span & set(pr)})
            ys = sorted(av)
            for a, b in zip(ys, ys[1:]):
                if av[a] > 0 and (av[b] / av[a] > 2.0 or av[b] / av[a] < 0.5):
                    warn.append(f"{sid}: average price moves from {av[a]:,.0f} in {a} to {av[b]:,.0f} in {b}")
        if sid not in R.links:
            continue
        L = R.links[sid]
        for sh in REQUIRED_SHEETS:
            if sh not in L:
                err.append(f"{sid}: links workbook has no '{sh}' sheet")
        for sh in OPTIONAL_SHEETS:
            if sh not in L:
                warn.append(f"{sid}: no '{sh}' sheet, slides that need it will be skipped")
        if any(sh not in L for sh in REQUIRED_SHEETS):
            continue
        un = sorted({r["plant"] or r["name"] for r in L["installed_capacity"]["rows"]
                     if tech_of(study, r) is None and not excluded(study, r)})
        if un:
            err.append(f"{sid}: links not matched to a technology in study.toml: {', '.join(un[:12])}"
                       + (" ..." if len(un) > 12 else ""))
        miss = sorted(span - set(L["installed_capacity"]["years"]))
        if miss:
            err.append(f"{sid}: links workbook has no data for {miss[0]} to {miss[-1]}")
        # unit sanity: implied capacity factor and implied capture price
        cap = R.by_tech(sid, "installed_capacity")
        en = R.by_tech(sid, "energy_plan")
        bad = [t for t in en for y in sorted(span)
               if cap.get(t, {}).get(y, 0) > 1 and en[t].get(y, 0) / (cap[t][y] * 8.76) > 1.05]
        if bad:
            err.append(f"{sid}: energy_plan implies a capacity factor above 100% for "
                       f"{', '.join(sorted(set(bad))[:5])}. The workbook is probably in MWh and single "
                       f"currency units. Add links_units = \"base\" to this scenario in study.toml.")
        cp = M.capture_price(R, sid)
        if sid in R.prices and not bad:
            av = M.average_price(R.prices[sid])
            y = study.years[len(study.years) // 2]
            share = {t: en[t].get(y, 0) / max(1e-9, sum(e.get(y, 0) for e in en.values())) for t in en}
            vals = [v[y] for t, v in cp.items() if v.get(y) and share.get(t, 0) > 0.01]
            if vals and av.get(y) and not (0.05 < (sum(vals) / len(vals)) / av[y] < 20):
                err.append(f"{sid}: capture prices are not on the same scale as the hourly prices "
                           f"in {y}. Check the units of captured_revenue.")
        # artefacts: one link much larger than the rest of the system
        tot = {y: sum(r["values"].get(y, 0) for r in L["installed_capacity"]["rows"]
                      if not excluded(study, r)) for y in span}
        for r in L["installed_capacity"]["rows"]:
            if excluded(study, r):
                continue
            y = max(span)
            if tot[y] and r["values"].get(y, 0) > 0.4 * tot[y]:
                warn.append(f"{sid}: {r['plant'] or r['name']} is {r['values'][y]/1000:,.1f} GW in {y}, "
                            f"more than 40% of the system. Confirm it is not a modelling artefact.")
        kinds = {t["name"]: t.get("kind", "generation") for t in study.technologies}
        ue = [t for t in en if kinds.get(t) == "unserved"]
        for t in ue:
            ys = [y for y in sorted(span) if en[t].get(y, 0) > 0.001 * sum(e.get(y, 0) for e in en.values())]
            if ys:
                warn.append(f"{sid}: unserved energy above 0.1% of supply in {ys[0]}"
                            + (f" to {ys[-1]}" if len(ys) > 1 else ""))
    # variants should carry the same fixed fleet as their base where stated
    for sc in study.by_role("variant"):
        sid, base = sc["id"], sc.get("base")
        if sid in R.links and base in R.links and "installed_capacity" in R.links[sid]:
            a, b = M.capacity_gw(R, sid), M.capacity_gw(R, base)
            y = max(span)
            diff = [f"{t} {a.get(t, {}).get(y, 0):.1f} vs {b.get(t, {}).get(y, 0):.1f} GW"
                    for t in sorted(set(a) | set(b))
                    if abs(a.get(t, {}).get(y, 0) - b.get(t, {}).get(y, 0)) > 0.5]
            if diff:
                warn.append(f"{sid} against {base} in {y}: capacity differs for " + "; ".join(diff)
                            + ". Confirm this is intended.")
    if study.reserves and not study.reserves.get("peak_demand_mw"):
        warn.append("reserves: no peak_demand_mw in study.toml, the reserve margin slides will be skipped")
    return err, warn, R
