"""Build a small deck from made-up data, to check an installation.

Run from the repository root:  python tests/demo.py
Writes everything to work/demo (ignored by git). No real model data is used.
"""
import math
import random
import sys
from pathlib import Path
import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
OUT = ROOT / "work" / "demo"
YEARS = list(range(2026, 2036))
PLANTS = [("Lk1_(B1_Coal-B_A)", "Coal_A", 30000, -1500, 0.65, 450),
          ("Lk2_(B1_Wind-B_A)", "N_Wind_A", 3000, 1500, 0.35, 0),
          ("Lk3_(B1_PV-B_A)", "N_PV_A", 4000, 2000, 0.25, 0),
          ("Lk4_(B_BES1-B_A)", "System_BESS_A", 500, 600, 0.12, 0),
          ("Lk5_(B_Hydro-B_A)", "Hydro_A", 600, 0, 0.4, 0),
          ("Lk6_(B_CUE-B1_CUE)", "CUE", 5000, 0, 0.0, 0),
          ("Lk7_(B_DSM-B1_DSM)", "DSM", 1500, 0, 0.0, 0)]


def prices(speed, seed):
    rnd = random.Random(seed)
    out = {}
    for i, y in enumerate(YEARS):
        level = 600 + 60 * i * (1.4 - speed)
        dip = 40 * i * speed
        out[y] = [max(0.0, level - dip * max(0.0, math.sin((h % 24 - 6) / 12 * math.pi))
                      + (150 if h % 24 in (18, 19, 20) else 0) + rnd.uniform(-20, 20)) for h in range(8760)]
    return out


def write(name, speed, seed):
    pr = prices(speed, seed)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Hour"] + YEARS)
    for h in range(8760):
        ws.append([h + 1] + [round(pr[y][h], 2) for y in YEARS])
    wb.save(OUT / "input" / f"{name} buses_t-marginal_price.xlsx")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    avg = {y: sum(pr[y]) / 8760 for y in YEARS}

    def sheet(title, unit, fn):
        ws = wb.create_sheet(title)
        ws.append([None, title]); ws.append([None, "-- demo"]); ws.append([None, "-- demo"]); ws.append([])
        ws.append(["component", "name", "plant_name", "unit"] + YEARS)
        for p in PLANTS:
            ws.append(["Link", p[0], p[1], unit] + [fn(p, i, y) for i, y in enumerate(YEARS)])
    cap = lambda p, i, y: max(0, p[2] + p[3] * i * speed)
    en = lambda p, i, y: cap(p, i, y) * 8.76 * p[4]
    sheet("installed_capacity", "MW", cap)
    sheet("max_energy", "MW", lambda p, i, y: cap(p, i, y) * (0.3 if p[1] == "DSM" else 0.9))
    sheet("energy_plan", "GWh", en)
    sheet("captured_revenue", "$mill", lambda p, i, y: en(p, i, y) * avg[y] * (0.8 if "PV" in p[1] else 1.0) / 1000)
    sheet("total_cost", "$mill", lambda p, i, y: en(p, i, y) * (p[5] or 400) / 1000)
    sheet("charge_cost", "$mill", lambda p, i, y: en(p, i, y) * avg[y] * 0.5 / 1000 if "BESS" in p[1] else 0)
    wb.save(OUT / "input" / f"{name}_links_parameters_combined.xlsx")


def write_hourly(name, speed, y, pr):
    """A made-up PyPSA CSV export for one scenario and year: the files the hourly reader uses."""
    import csv
    i = YEARS.index(y)
    d = OUT / "hourly" / name / str(y) / "Results_opt"
    d.mkdir(parents=True, exist_ok=True)
    cap = {p[0]: max(0, p[2] + p[3] * i * speed) for p in PLANTS}
    pv_pu = [max(0.0, math.sin((h % 24 - 6) / 12 * math.pi)) * 0.8 for h in range(8760)]
    wind_pu = [0.35 + 0.25 * math.sin(h / 37.0) for h in range(8760)]
    load = [16000 + 4000 * math.sin((h % 24 - 9) / 24 * 2 * math.pi) + (2500 if h % 24 in (18, 19, 20) else 0) for h in range(8760)]
    coal, wind, pv, bess, hydro, cue, dsm = [p[0] for p in PLANTS]
    with open(d / "links.csv", "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["name", "bus0", "bus1", "p_nom_opt", "p_min_pu", "p_max_pu", "marginal_cost",
                    "ramp_limit_up", "ramp_limit_down", "user_name"])
        for p in PLANTS:
            mc = {coal: 450, cue: 6000, dsm: 3000}.get(p[0], 0)
            w.writerow([p[0], "b0", "b1", cap[p[0]], 0.3 if p[0] == coal else (-1.0 if p[0] == bess else 0.0), 1.0, mc,
                        0.2 if p[0] == coal else 1.0, 0.2 if p[0] == coal else 1.0, p[1]])
    out = {p[0]: [] for p in PLANTS}
    for h in range(8760):
        price = pr[h]
        w_ = cap[wind] * wind_pu[h]
        s_ = cap[pv] * pv_pu[h]
        hy = cap[hydro] * 0.4
        b = cap[bess] * (-0.8 if 10 <= h % 24 <= 14 else (0.8 if h % 24 in (18, 19, 20, 21) else 0.0))
        need = load[h] - w_ - hy - b
        c = min(cap[coal] * 0.9, max(cap[coal] * 0.3, need - s_))
        s_used = max(0.0, min(s_, need - c))
        short = max(0.0, need - c - s_used)
        for k, v in ((coal, c), (wind, w_), (pv, s_used), (bess, b), (hydro, hy), (cue, short), (dsm, 0.0)):
            out[k].append(v)
    names = [p[0] for p in PLANTS]
    with open(d / "links-p1.csv", "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["snapshot"] + names)
        for h in range(8760):
            w.writerow([h] + [round(-out[n][h], 2) for n in names])
    with open(d / "links-p_max_pu.csv", "w", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["snapshot", wind, pv, coal])
        for h in range(8760):
            w.writerow([h, round(wind_pu[h], 4), round(pv_pu[h], 4), 0.9])
    (d / "reserves.csv").write_text(f"level_area,value_mw\nL2_System,{800 + 60 * i}\n")


def main():
    (OUT / "input").mkdir(parents=True, exist_ok=True)
    (OUT / "report").mkdir(exist_ok=True)
    for name, speed, seed in (("High", 1.0, 1), ("Low", 0.5, 2), ("High_B", 1.0, 3)):
        write(name, speed, seed)
        if name != "High_B":
            pr = prices(speed, seed)
            for y in (2030, 2035):
                write_hourly(name, speed, y, pr[y])
    tech = "\n".join(f'[[technologies]]\nname = "{n}"\nkind = "{k}"\nmatch = ["{m}"]' for n, k, m in (
        ("Unserved energy", "unserved", "CUE"), ("DSM", "dsm", "DSM"), ("Coal", "generation", "Coal"),
        ("Wind", "generation", "Wind"), ("Utility BESS", "storage", "BESS"), ("Utility PV", "generation", "PV"),
        ("Hydro", "generation", "Hydro")))
    sc = ""
    for sid, role in (("High", "core"), ("Low", "core"), ("High_B", "variant")):
        sc += f'[[scenarios]]\nid = "{sid}"\nlabel = "{sid.replace("_", "-")}"\nrole = "{role}"\n'
        sc += 'group = "B"\nbase = "High"\n' if role == "variant" else f'hourly_folder = "{sid}"\n'
        sc += f'price_file = "{sid} buses_t-marginal_price.xlsx"\nlinks_file = "{sid}_links_parameters_combined.xlsx"\n\n'
    peak = "\n".join(f'"{y}" = {24000 + 150 * i}' for i, y in enumerate(YEARS))
    (OUT / "report" / "study.toml").write_text(f'''[study]
title = "Demo Electricity Market Study"
short_title = "Demo Market Study"
file_stem = "Demo Market Study"
date_label = "Demo"
input_folder = "{(OUT / "input").as_posix()}"
output_folder = "{(OUT / "report").as_posix()}"
currency_symbol = "R"
price_unit = "R/MWh"
first_year = 2026
last_year = 2035
table_years = [2026, 2028, 2030, 2032, 2035]
snapshot_years = [2030, 2035]
milestone_years = [2026, 2030, 2035]
price_cap_threshold = 5000
low_price_threshold = 50

{sc}[[variant_groups]]
id = "B"
label = "Half battery"
section_title = "Half-battery price comparison"
description = "Demo variant."

{tech}

[hourly]
folder = "{(OUT / "hourly").as_posix()}"
years = [2030, 2035]

[inertia.constant_s]
"Coal" = 4.0
"Hydro" = 3.0

[reserves]
default_capacity_credit = 1.0
target_margin = 0.15
[reserves.capacity_credit]
"Wind" = 0.15
"Utility PV" = 0.0
"Utility BESS" = 0.5
[reserves.peak_demand_mw]
{peak}
''', encoding="utf-8")
    from pypsa_report.__main__ import main as cli
    from pypsa_report.build import build
    from pypsa_report.config import Study
    from pypsa_report.qa import check
    study = str(OUT / "report" / "study.toml")
    assert cli(["validate", study]) == 0, "validation errors"
    assert cli(["hourly", study]) == 0
    cli(["structure", study, "--force"])
    res = build(Study(study))
    issues = check(res["deck"], Study(study))
    print(f"built {res['deck']} ({res['slides']} slides)")
    assert not res["skipped"], f"slides skipped: {res['skipped']}"
    assert not issues, f"QA issues: {issues}"
    print("DEMO OK: every ticked slide built, 0 QA issues")


if __name__ == "__main__":
    main()
