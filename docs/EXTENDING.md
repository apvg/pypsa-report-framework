# Extending the framework

## A slide for one report only
Create `custom_slides.py` in the report output folder. The build imports it automatically.

```python
from pypsa_report.build import slide
from pypsa_report import metrics as M

@slide("analytics.price_setting")          # key: "<section id>.<slide id>" from the catalogue
def price_setting(ctx, s):
    d = ctx.deck
    t = ctx.text(s["key"], message="Coal sets the price in most hours to 2035",
                 heading="Reading the chart", bullets=["...", "..."])
    sl = d.content(s["title"], s["tag"], t["message"], slide_id=s["key"])
    d.bar_chart(sl, d.box("chart_text", "chart"), years, series, stacked=True, y_title="% of hours")
    d.bullets(sl, d.box("chart_text", "text"), t["bullets"], heading=t["heading"])
```

Rules:
- Take every position from an archetype: `d.box("<archetype>", "<part>")`.
- Use the `Deck` element functions: `content`, `bullets`, `table`, `line_chart`,
  `bar_chart`, `xy_chart`, `legend_strip`, `note`, `heading`, `draft_flag`.
- Wrap the text in `ctx.text(...)` so it can be overridden in `commentary.toml`.
- Call `ctx.record(key, title, header, rows)` so the numbers land in the data workbook.
- Return `False` if the data is not there. The slide is then skipped and reported.
- `ctx.study` is the configuration, `ctx.R` the loaded results (`ctx.R.prices[sid][year]`,
  `ctx.R.links[sid][sheet]`, `ctx.R.by_tech(sid, sheet)`), `ctx.metric(name, sid)` the
  standard metrics, `ctx.colour(scenario)` and `ctx.money(value)` the standard formats.

## A slide or section for every report
1. Add it to `catalogue/catalogue.toml` (copy a neighbouring entry). A new `[[sections]]`
   block appears in the checkbox list straight away. Use `repeat = "core"` or
   `repeat = "group"` for sections that repeat per scenario or per variant group.
2. Write the builder in `pypsa_report/slides_extra.py` (or a new module imported in
   `build.py`) and set `builder = "built-in"`.
3. Put any new definition in `pypsa_report/metrics.py`, so it is computed one way only.
4. Run `python tests/demo.py` and look at the slide.

## A new layout
Only if no archetype fits. Add an `[archetypes.<name>]` block to `style/style.toml` with
boxes as `[x, y, w, h]` in EMU. Stay inside the content area: left 274320, right 9692640,
top 1536192 below a message line, bottom 5990000. Get the template owner's agreement,
because a new layout is a change to the house look.

## A country module
Put it in `modules/<name>/` with a README. Add a `[[sections]]` block with
`module = "<name>"`. It is only offered when `modules = ["<name>"]` is set in `study.toml`.
Put the builders in `modules/<name>/slides.py`: the build imports that file for every
enabled module, so `@slide("<section>.<slide>")` there registers them. Keep facts that
change from year to year (tariff rates, regulator decisions) in a TOML file in the module
folder, not in the code. `modules/megaflex/` is the worked example.

## Changing the house style
Edit `style/style.toml` (colours, fonts, geometry) or replace `template/apv_template.pptx`
using `tools/make_template.py`. Raise the version in `pypsa_report/__init__.py` and note
the change in `CHANGELOG.md`, so decks can be traced to the style they were built with.
