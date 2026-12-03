# Megaflex tariff module (South Africa only)

Forecast of Eskom Megaflex (WEPS) energy charges linked to the model's hourly prices.
Enable with `modules = ["megaflex"]` in `study.toml`. Status: **built in**.

- `tariff_za_2026.toml`: every tariff input (rates, hours, periods, approved increases,
  rebalancing, review years) and the text of the method and decisions tables. Update this
  file, or copy it and point `[megaflex] tariff_file` at the copy, when the tariff changes.
- `forecast.py`: the calculation, standard-library Python.
- `slides.py`: ten slides, registered as `megaflex.<id>`.
- `[megaflex]` in `study.toml`: `profiles_file`, `pv_column`, `wind_columns` for the solar
  and wind offset slide. Without profiles that slide is skipped.

## Method (agreed for the 2026 South Africa study)
1. **Start** from the current Megaflex rates (above 132 kV, non-local authority).
2. **NERSA decisions**: apply approved increases; hold flat in real terms afterwards.
3. **APV assumptions** on top of the NERSA baseline, with no further real increase:
   - fixed charge rebalancing: generation capacity charge to 100% of the Eskom proposal,
     energy rates cut to match;
   - time-of-use reviews (2030, 2035, 2040): hours re-ranked on the model's prices for the
     three years before each review, keeping the number of peak, standard and off-peak hours;
   - energy cost change: the average energy rate moves by the rand rise in the five-year
     average model price since the base year. Decreases are not passed through;
   - at each review each rate moves with the model price for its period; between reviews
     all rates move by the same percentage.
4. Report the flat-load energy charge by pathway, and the charge offset by solar and wind.

## Slides (10)
Method; regulator decisions; Megaflex today and after approved increases; fixed charge
rebalancing; time-of-use reviews; energy cost change; rates at each review; assumptions
combined; energy charge by pathway; solar and wind offset.

## Before each use
Check all tariff facts against the current Eskom tariff booklet and NERSA decisions, and
ask the user to confirm the assumptions (rebalancing year, review years, inflation).

## `legacy/`
The scripts used for the 2026 study, kept for reference only.
