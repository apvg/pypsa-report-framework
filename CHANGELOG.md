# Changelog

## 0.2.0 (December 2026)
- Hourly export reader (`python -m pypsa_report hourly`) and built-in slides that use it:
  average-day dispatch (compared and by pathway), supply stack, curtailment, price-setting
  technology, fleet flexing.
- Reserves section rebuilt on the layout of the IRP2025 report: reserves applied, operating
  reserve post-analysis (up and down, by technology, against the requirement) and system
  inertia. The reserve margin, firm capacity and scarcity slides stay available, unticked.
- Megaflex module built in: forecast in standard-library Python, tariff inputs in
  `modules/megaflex/tariff_za_2026.toml`, ten slides. Results match the 2026 study.
- Modules bring their own builders in `modules/<name>/slides.py`.

## 0.1.0 (December 2026)
- First version. Template, style and layouts taken from the South Africa market study v20.
- Built-in slides for prices, capture prices, capacity, energy mix, variants, analytics,
  reserves, all-scenario tables and appendix. Guided entries for hourly-dispatch slides.
- Megaflex module (South Africa) as a guided module with the legacy scripts.
