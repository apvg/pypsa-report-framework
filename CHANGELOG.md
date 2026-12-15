# Changelog

## 0.3.1 (December 2026)
Megaflex module reworked: no fixed charge rebalancing by default; forward-looking reviews
(`forward_looking`, `review_lookahead_years`); new slides for the tariff with no further
change against the marginal price, the solar business case, and the two views compared
(time-of-use ratios, solar revenue at risk). The solar and wind offset slide is replaced.

## 0.3.0 (December 2026)
Layout and content changes from the December 2026 South Africa review:
- Slides fill the page. Text grows to fit its box (`[fit]` in `style/style.toml`), table fonts
  grow where the cells allow, and content is stretched down to the content bottom.
- Side text beside a chart sits in a tinted panel with bold lead-ins.
- New `scenarios.demand` slide (monthly demand, average daily profile, key observations),
  fed by `[demand] file` in `study.toml`.
- Scenarios slide: one row per scenario or variant group with "why it matters" when
  `purpose` is set in `study.toml`.
- Capacity and energy mix comparison slides break the changes down by technology.
- `[analytics] capture_by_tech_exclude` leaves out technologies shown elsewhere.
- Tables with bullets underneath share one column (`Deck.side_table_text`).
- Contents table fills the page, with centred number and slide columns.
- Windows fix: `csv.field_size_limit` no longer overflows in the hourly step.

## 0.2.1 (December 2026)
Fixes from a test on a clean copy (single-scenario, two-scenario, short-horizon and full
studies; Python 3.9 and 3.13):
- Clear messages for a missing or incomplete `study.toml`, an unknown main scenario, variant
  group or module, and a missing input folder, instead of a Python traceback.
- Table, snapshot and milestone years outside the study period are left out with a warning.
- A section whose slides are all skipped no longer leaves an empty divider.
- The checkbox list unticks slides that need the hourly export when none is configured.
- Wording for studies with one scenario; the price range slide needs two scenarios.
- The build reports skipped slides and the true slide count.
- `tests/demo.py` now includes a made-up hourly export and fails if any slide is skipped.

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
