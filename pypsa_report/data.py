"""Read the PyPSA reporting outputs described in docs/DATA_CONTRACT.md."""
import pickle
import re
from pathlib import Path
import openpyxl


# Contract units are GWh and millions. Some exports are in MWh and single currency units.
BASE_UNIT_SCALE = {"energy_plan": 1e-3, "delta_energy": 1e-3, "charging_energy": 1e-3,
                   "total_load__": 1e-3, "total_fixed_cost": 1e-6, "total_variable_cost": 1e-6,
                   "total_cost": 1e-6, "captured_revenue": 1e-6, "charge_cost": 1e-6}


def _num(v):
    return float(v) if isinstance(v, (int, float)) else 0.0


def read_links(path):
    """Read a 'links parameters combined' workbook.

    Returns {sheet: {"title": str, "years": [int], "rows": [{"name", "plant", "unit", "values"}]}}.
    Only the first table on each sheet is read. Total rows are skipped.
    """
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {}
    for ws in wb.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        hdr = next((i for i, r in enumerate(rows[:12]) if r and "name" in r), None)
        if hdr is None:
            continue
        h = rows[hdr]
        ycols = [(i, int(v)) for i, v in enumerate(h)
                 if isinstance(v, (int, float)) or (isinstance(v, str) and v.isdigit())]
        ci = {k: h.index(k) for k in ("name", "plant_name", "unit") if k in h}
        recs = []
        for r in rows[hdr + 1:]:
            if not r or r[ci["name"]] is None:
                if recs:
                    break       # blank line ends the first table
                continue
            name = str(r[ci["name"]])
            if name == "Total" or (r[0] is None and "component" in h and name == "Total"):
                continue
            recs.append({"name": name,
                         "plant": str(r[ci["plant_name"]] or "") if "plant_name" in ci else "",
                         "unit": r[ci["unit"]] if "unit" in ci else None,
                         "values": {y: _num(r[i]) for i, y in ycols}})
        out[ws.title] = {"title": str(rows[0][1]) if len(rows[0]) > 1 else "",
                         "years": [y for _, y in ycols], "rows": recs}
    wb.close()
    return out


def read_prices(path):
    """Read an hourly bus marginal price workbook. Returns {year: [8760 prices]}."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    h = next(it)
    ycols = [(i, int(v)) for i, v in enumerate(h) if i > 0 and v is not None and str(v).isdigit()]
    out = {y: [] for _, y in ycols}
    for r in it:
        if r[0] is None:
            continue
        for i, y in ycols:
            v = r[i]
            if isinstance(v, (int, float)):
                out[y].append(float(v))
    wb.close()
    return out


def tech_of(study, row):
    """Technology of a links row, from the [[technologies]] patterns. None if unmatched."""
    key = row["name"] + " " + row["plant"]
    for t in study.technologies:
        if any(re.search(p, key) for p in t["match"]):
            return t["name"]
    return None


def excluded(study, row):
    return row["plant"] in study.exclude or row["name"] in study.exclude


class Results:
    """All scenario data for a study, loaded once and cached next to the report."""

    def __init__(self, study, use_cache=True):
        self.study = study
        self.links, self.prices = {}, {}
        cache_dir = study.output_folder / "_cache"
        for sc in study.scenarios:
            for kind, reader, store in (("links_file", read_links, self.links),
                                        ("price_file", read_prices, self.prices)):
                if not sc.get(kind):
                    continue
                src = study.resolve(sc[kind])
                cf = cache_dir / f"{sc['id']}_{kind}.pkl"
                stamp = (str(src), src.stat().st_mtime, src.stat().st_size)
                if use_cache and cf.exists():
                    saved = pickle.load(open(cf, "rb"))
                    if saved.get("stamp") == stamp:
                        store[sc["id"]] = saved["data"]
                        continue
                store[sc["id"]] = reader(src)
                if use_cache:
                    cache_dir.mkdir(parents=True, exist_ok=True)
                    pickle.dump({"stamp": stamp, "data": store[sc["id"]]}, open(cf, "wb"))

    def by_tech(self, sid, sheet, scale=1.0, kinds=None):
        """Sum a links sheet by technology: {tech: {year: value}}."""
        st = self.study
        kind = {t["name"]: t.get("kind", "generation") for t in st.technologies}
        out = {}
        # sheet_scale in study.toml corrects a sheet whose values are not in the labelled unit
        sc = st.scenario(sid)
        fix = sc.get("sheet_scale", {}).get(sheet, 1.0)
        if sc.get("links_units") == "base":   # workbook written in MWh and currency units
            fix *= BASE_UNIT_SCALE.get(sheet, 1.0)
        for row in self.links[sid][sheet]["rows"]:
            if excluded(st, row):
                continue
            t = tech_of(st, row)
            if t is None or (kinds and kind[t] not in kinds):
                continue
            d = out.setdefault(t, {})
            for y, v in row["values"].items():
                d[y] = d.get(y, 0.0) + v * scale * fix
        return out
