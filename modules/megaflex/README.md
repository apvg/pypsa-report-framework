# Megaflex tariff module (South Africa only)

Forecast of Eskom Megaflex (WEPS) energy charges linked to the model's hourly prices.
Enable with `modules = ["megaflex"]` in `study.toml`. Status: **guided**. The method and
the original scripts are here; the slides are not yet built by the library.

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

## Slides (12, v20 slides 62 to 73)
Method table; Megaflex today (charges, time-of-use periods); NERSA decisions; NERSA
baseline; fixed charge rebalancing; time-of-use reviews; energy cost change; rates at each
review; assumptions combined; energy charge by pathway; solar and wind offset.

## Inputs to ask the user for
Current tariff rates and hours per period, NERSA decisions, inflation, hourly solar and
wind profiles. Check all tariff facts against the current Eskom tariff booklet.

## `legacy/`
The scripts used for the 2026 study (`fc.py` forecast, `wb4.py` workbook, `mk19.py` and
`mk20.py` slides). They contain hard-coded paths and positions. Use them as a reference for
the calculations, and build the slides with the framework's archetypes.
