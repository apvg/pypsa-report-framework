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
Operating reserve slides need an hourly export of reserve provision, which is not yet part
of the standard outputs.

## 4. Optional extras for guided slides
- Hourly dispatch by link (`links-p1.csv` per scenario) for dispatch, curtailment,
  price-setting and supply stack slides.
- Tariff inputs for the Megaflex module (see `modules/megaflex/README.md`).

## What the validator checks
Files exist; 8760 hours for every year; years covered; required sheets; every link matched
to a technology; units (capacity factor above 100%, capture prices on a different scale
from hourly prices); a single link above 40% of the system (artefacts); negative
prices; year-on-year price jumps; unserved energy above 0.1% of supply; capacity
differences between a variant and its base scenario.
