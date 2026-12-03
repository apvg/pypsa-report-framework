# Process review: South Africa market study, November 2026

The reference deck took 20 versions over four working days. This note records what cost
time, and where the framework now deals with it.

| What happened | Cost | Where it is handled now |
|---|---|---|
| Conventions emerged one review at a time: scenario order, currency, storage colours, axis caps, unserved energy and DSM treatment, no run notes, capture prices in rand, snapshot years | About one version each | `docs/HOUSE_RULES.md`, `style/style.toml`, `style/house_rules.toml`, defaults in the builders |
| Structure settled late: 13 edit notes on v13 removed slides that had been built | Rebuilds, wasted slides | Checkbox list (`structure.md`) agreed before the build |
| Data problems found after slides existed: wrong coal fleet in one variant, missing wind, a 50 GW artefact, files not synced, units | Several versions and a model rerun | `validate` before the build; warnings cleared with the user |
| Scope and data changed mid-way (7 to 9 scenarios, new files) | Rebuild | `study.toml` holds scenarios and files; rebuild is one command |
| Each version patched the previous deck with hand-typed positions; scripts were lost | Fragile, not repeatable | Library plus style file in a repository; build from data every time |
| No automatic checks; problems found by eye | Review rounds on layout | `qa` and `render` |
| Commentary mixed with code | Hard to edit wording | `commentary.toml` |

What worked and is kept: native editable charts, versioned files that are never
overwritten, a data workbook beside the deck, agreeing the method before building a new
section, and running heavy hourly analysis where the data lives.
