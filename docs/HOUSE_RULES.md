# House rules

These rules came from review rounds on the South Africa market study. Add to them when a
reviewer gives a rule that should hold for every report.

## Look and layout
- Use the template and the archetypes in `style/style.toml`. Do not move or resize boxes.
- Each content slide has: section tag (top left, capitals), a short title, one bold green
  message line, the content, and at most one small grey note at the foot.
- Titles are short (under 60 characters) so they never wrap. The finding goes in the
  message line, as a full sentence with the key numbers.
- Charts are native PowerPoint charts. Legends at the bottom. Light grey gridlines.
- Tables: green header row with white text, light grey banding, right-aligned numbers.

## Colours
- Technology colours are fixed in `style/style.toml`. Storage must stand out: utility BESS
  magenta, rooftop BESS light pink, pumped storage orange.
- Scenario colours: low-price pathway teal, middle pathway dark green, high-price pathway
  red. A variant uses its base scenario's colour with a dashed line.

## Order and selection
- Scenarios always appear in the order set in `study.toml` (lowest price first).
- Comparison bar charts are grouped by year with a gap, scenario labels under the bars.
- Average-day and dispatch comparisons use the snapshot years (2035 and 2040 by default),
  not a single late year.
- Where one line dwarfs the others, cap the axis so the rest stay readable.
- Give equal weight to the four price metrics: average price, utility PV capture price,
  wind capture price and 4-hour BESS arbitrage.

## Numbers
- Prices in the study currency per MWh. Check the currency: model files may say `$`.
- Capture prices are shown in currency per MWh, never as a share of the average price.
- The daily high-low gap is called the "4-hour BESS arbitrage": mean of the 4 most
  expensive hours minus mean of the 4 cheapest hours of each day, averaged over the year.
- Unserved energy and DSM are shown as supply options in energy and dispatch charts.
  Unserved energy is left out of capacity charts. DSM is shown at its peak use.
- Some unserved energy is expected. Do not present it as an error.
- Excluded modelling artefacts are removed everywhere, with no note.
- Every number in the text must match the data workbook.

## Wording
- Plain consultant English. Full sentences. No jargon the client would not use.
- Say "most expensive", never "dearest".
- No em-dashes and no arrows in slide text.
- No notes about when a scenario was run, rerun, corrected or recomputed.
- State what the data shows. Flag assumptions to confirm with a DRAFT flag on the slide and
  in the open points table, not in the body text.

## Files
- Output name: `YYMMDD <report name> vN DRAFT.pptx`. Never overwrite. Never edit inputs.
- Keep `study.toml`, `structure.md` and `commentary.toml` with the report so it can be rebuilt.
