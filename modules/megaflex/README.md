# Megaflex tariff module (South Africa only)

Forecast of Eskom Megaflex (WEPS) energy charges linked to the model's hourly prices.
Enable with `modules = ["megaflex"]` in `study.toml`. Status: **built in**.

- `tariff_za_2026.toml`: every tariff input (rates, hours, periods, approved increases,
  rebalancing, review years) and the text of the method and decisions tables. Update this
  file, or copy it and point `[megaflex] tariff_file` at the copy, when the tariff changes.
- `forecast.py`: the calculation, standard-library Python.
- `slides.py`: the slides, registered as `megaflex.<id>`.
- `[megaflex]` in `study.toml`: `profiles_file`, `pv_column`, `wind_columns` for the solar
  and wind offset slide. Without profiles that slide is skipped.

## Method (agreed for the 2026 South Africa study, revised 15 December 2026)
1. **Start** from the current Megaflex rates (above 132 kV, non-local authority).
2. **NERSA decisions**: apply approved increases.
3. **If nothing else changes**: hold that tariff flat in real terms with today's periods, and
   compare it hour by hour with the system marginal price. Show the energy charge a solar
   plant avoids against what the same output earns at the marginal price (the business case
   for solar).
4. **APV assumptions**, with no further real increase and no fixed charge rebalancing
   (add `[rebalancing]` to the tariff file only to test one):
   - reviews in 2030, 2035, 2040 and 2045, forward-looking (`forward_looking = true`): each uses
     the model prices of the four years that follow it, so 2030 uses 2031 to 2034;
   - time-of-use periods re-ranked on those prices, keeping the hour counts;
   - energy cost change: the level moves by the rand change in the model price for those
     years against 2027 to 2030. Decreases are not passed through. Flat between reviews;
   - each rate moves with the model price for its period.
5. **The two views compared**: time-of-use ratios, flat-load charge, and the energy charge
   avoided by solar (revenue at risk against the unchanged-tariff business case).

## Slides (11)
Method; regulator decisions; Megaflex today and after approved increases; no further change:
tariff and marginal price; no further change: the solar business case; time-of-use reviews;
energy cost change; rates at each review; assumptions combined; energy charge by pathway;
two views: time-of-use ratios; two views: solar revenue at risk. (Fixed charge rebalancing
is built only when `[rebalancing]` is set.)

## Before each use
Check all tariff facts against the current Eskom tariff booklet and NERSA decisions, and
ask the user to confirm the assumptions (rebalancing year, review years, inflation).

## `legacy/`
The scripts used for the 2026 study, kept for reference only.
