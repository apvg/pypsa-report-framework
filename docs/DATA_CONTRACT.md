# Data contract

The framework reads two kinds of file per scenario, as written by the APV PyPSA reporting
workbook. File names are free: `study.toml` says which file belongs to which scenario.

## 1. Hourly bus marginal price (one workbook per scenario)
- First sheet. Row 1: `Hour`, then one column per year (2026, 2027, ...).
- 8760 rows of hourly prices per year, hour 1 first.
- Values in the study currency per MWh, whatever the label says.
- Years beyond `last_year` in `study.toml` are ignored.

## 2. Links parameters combined (one workbook per scenario)
Each sheet has a title block, then a header row containing `name`, `plant_name`, `unit`
and the years, then one row per link. Only the first table on a sheet is read. `Total` rows
are ignored.

| Sheet | Needed | Unit expected | Used for |
|---|---|---|---|
| `installed_capacity` | yes | MW | capacity charts, reserves |
| `energy_plan` | yes | GWh | energy mix, capture prices |
| `captured_revenue` | yes | millions | capture prices |
| `max_energy` | yes | MW | DSM shown at peak use |
| `total_cost` | optional | millions | cost recovery |
| `charge_cost` | optional | millions | battery net margin |
| `marginal_cost`, `captured_price`, `charging_energy`, `total_load__` | optional | | guided slides |

**Units.** Some exports are in MWh and single currency units instead of GWh and millions,
with the same labels. The validator detects this from the implied capacity factor. Fix it
by adding `links_units = "base"` to that scenario in `study.toml`.

**Technologies.** Each link is assigned to a technology by the `[[technologies]]` patterns
in `study.toml` (regular expressions tested against `name plant_name`, first match wins).
The validator fails if a link is not matched. Modelling artefacts go in `[exclude]`.

## 3. Reserves inputs (in `study.toml`)
- `[reserves.peak_demand_mw]`: system peak demand by year.
- `[reserves.capacity_credit]`: share of installed capacity counted as firm, by technology.
- `target_margin` (optional).
Reserve margin = firm capacity / peak demand - 1. DSM and unserved energy are not counted.

## 4. Hourly export (optional)
The CSV export of the PyPSA network, one folder per scenario and year:
`<hourly folder>/<scenario hourly_folder>/<year>/<subfolder>/`. Files used:

| File | Needed | Used for |
|---|---|---|
| `links.csv` | yes | `p_nom_opt`, `p_min_pu`, `p_max_pu`, `marginal_cost`, `ramp_limit_up/down`, `bus0` |
| `links-p1.csv` | yes | hourly output of each link (output = minus p1) |
| `links-p_max_pu.csv` | if profiles vary | hourly availability of wind, solar and plant on outage |
| `generators.csv`, `generators-p_max_pu.csv` | optional | resource behind a link (for example hybrid PV behind a limited link) |
| `reserves.csv` | optional | reserve requirement (`level_area`, `value_mw`). Empty means no requirement in the model |

Only links that are in the links workbook are read, so transmission and intermediate links
are not double counted. Hourly prices come from the price workbook.

What is calculated (`pypsa_report/hourly.py`, written to `hourly_summary.json`):
- **Average-day dispatch** by technology and hour of day.
- **Curtailment** = available output minus dispatched output, per hour.
- **Fleet flexing**: minimum, average and maximum output, minimum stable level, hours at minimum.
- **Price-setting technology**: the part-loaded generator whose variable cost is within 5%
  (or 10 in price units) of the hourly price. Otherwise unserved energy or DSM if used,
  wind and solar surplus if the price is below the low-price threshold, else storage or other.
- **Supply stack**: capacity and capacity-weighted variable cost by technology.
- **Operating reserve, post-analysis**: the most each unit could have held given the
  dispatch. Up = available minus output, down = output minus minimum stable level. Running
  units only, each limited to its hourly ramp rate. Storage is not limited by state of
  charge, so the result is an upper bound. Compared with the requirement if there is one.
- **Inertia** = H x rated MVA of running synchronous plant, estimated from dispatch at an
  assumed average loading. H by technology is set in `[inertia.constant_s]`. Confirm the
  values for each study.

## 5. Module inputs
- Megaflex (South Africa): tariff file and hourly solar and wind profiles. See
  `modules/megaflex/README.md`.

## What the validator checks
Files exist; 8760 hours for every year; years covered; required sheets; every link matched
to a technology; units (capacity factor above 100%, capture prices on a different scale
from hourly prices); a single link above 40% of the system (artefacts); negative
prices; year-on-year price jumps; unserved energy above 0.1% of supply; capacity
differences between a variant and its base scenario.
