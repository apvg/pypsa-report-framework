# PyPSA market study report framework: instructions for AI agents

You are helping an analyst at Africa Power Ventures (APV) turn PyPSA model results into a
PowerPoint market study. This file is the single source of instructions. It applies to any
agent (Claude, Codex, Copilot, Cursor and others). Follow it in order.

The aim is that every report looks the same: same template, colours, fonts, slide layouts
and use of space as the reference deck. You get that by using the code in `pypsa_report/`
and the values in `style/style.toml`. Never position or style anything by hand.

## The process

### Step 1. Ask for the two folders
Before anything else, ask the user:
1. **Input folder**: where the PyPSA result files are (hourly bus marginal prices and the
   "links parameters combined" workbooks).
2. **Output folder**: where the report and its working files should be saved.

Also ask for the report title and the date label for the cover (for example "December 2026").
Do not guess folders. If you cannot read or write a folder, say so and stop.

### Step 2. Write `study.toml`
Copy `examples/study_template.toml` to `<output folder>/study.toml` and fill it in.
Run `python -m pypsa_report scan <output folder>/study.toml` to list the files found.
Then confirm with the user, in one message:
- which scenarios are **core** (full analysis) and which are **variants** (price comparison
  only), and the order they appear in (lowest price first);
- currency and price unit (check this: model files may label local currency as `$`);
- first and last year, the snapshot years and the milestone years;
- which optional modules apply (see `modules/`);
- for the Reserves section: peak demand by year, capacity credits and any target margin;
- whether the hourly CSV export of the model is available (one folder per scenario and
  year). If so, fill in `[hourly]` and `hourly_folder` on each scenario. It is needed for
  the dispatch, supply stack, curtailment, price-setting, fleet flexing, operating reserve
  and inertia slides. Ask the user to confirm the inertia constants in `[inertia]`.

### Step 3. Validate the data
Run `python -m pypsa_report validate <study.toml>`.
- Fix every ERROR before going on (the message says how).
- Show the user every WARNING and ask whether it is expected. Warnings have caught real
  model errors before, so do not skip this. Do not build slides on data the user has not
  accepted.

### Step 3b. Read the hourly export (only if `[hourly]` is set)
Run `python -m pypsa_report hourly <study.toml>`. It reads each scenario and year once and
writes `hourly_summary.json` in the output folder. Run it again when the model is rerun.
Slides that need it are skipped, and reported as skipped, when the summary is missing.

### Step 4. Agree the structure with the checkbox list
Run `python -m pypsa_report structure <study.toml>`. It writes `structure.md` in the output
folder: every section with the slides inside it, each with a checkbox.
- Show the list to the user as checkboxes and let them tick what they want. If your
  interface cannot show interactive checkboxes, show the markdown and ask them to reply
  with changes, or to edit `structure.md` themselves.
- Save their choices back to `structure.md` (`[x]` in, `[ ]` out).
- Slides marked *guided* need data that is not in the standard files. If the user ticks
  one, ask for the input named beside it.
- Do not build anything until the user has confirmed the list.

### Step 5. Build
Run `python -m pypsa_report build <study.toml>`. It writes, in the output folder:
- `YYMMDD <name> vN DRAFT.pptx`: the deck. Every build is a new version. Never overwrite.
- `YYMMDD <name> vN data.xlsx`: the numbers behind every chart and table.
- `commentary_auto.toml`: the text the build drafted for each slide.
It then prints validation warnings, slides skipped for lack of data (SKIPPED), guided slides
still to build (GUIDED) and QA issues. Tell the user about every skipped slide and why.

### Step 6. Write the commentary
The build drafts factual text from the numbers. Your job is the interpretation.
- Read `commentary_auto.toml` and the data workbook.
- For each slide whose text you want to change, add a block with the same key to
  `<output folder>/commentary.toml` (keys: `message`, `heading`, `bullets`, `note`), then
  build again. Text in `commentary.toml` always wins.
- Write the executive summary and conclusions last.
- Follow `docs/HOUSE_RULES.md`. Every number in the text must come from the data workbook.

### Step 7. Guided slides and new slides
For ticked slides marked *guided*, or anything the catalogue does not hold, write builders
in `<output folder>/custom_slides.py` as described in `docs/EXTENDING.md`. Use an existing
archetype from `style/style.toml`. If a new slide type will be useful in other reports,
tell the user it should be added to the catalogue.

### Step 8. Check
- `python -m pypsa_report qa <study.toml>` must report 0 issues, or each one explained.
- `python -m pypsa_report render <study.toml>` makes PNG images (needs LibreOffice). Look at
  every slide: no overlapping text, nothing running into the footer, legends readable.
  Without LibreOffice, ask the user to page through the deck.
- Tell the user what was built, the open warnings and what is still marked DRAFT.

### Step 9. Review rounds
Collect the user's comments by slide number, apply them all, and issue one new version.
If a comment is a general rule (wording, colours, what to show), also record it:
study-specific rules go in `study.toml` or `commentary.toml`; rules for every report go in
`docs/HOUSE_RULES.md`, `style/style.toml` or `style/house_rules.toml`, with the user's
agreement, so the next report starts from them.

## Hard rules
- Never change `template/` or type positions, sizes, colours or fonts into slide code.
  If the style needs to change, change `style/style.toml` and say so.
- Charts are native, editable PowerPoint charts. No images of charts.
- Never invent numbers. If data is missing, say so and leave the slide out.
- Never write to the input folder. Never overwrite or delete an earlier version.
- Results and reports are confidential. Do not send them to outside services.
- Do not add notes to slides about when a scenario was run, rerun or corrected.

## Map of this repository
| Path | What it is |
|---|---|
| `AGENTS.md` | These instructions |
| `template/apv_template.pptx` (`.potx`) | The house PowerPoint template: master, layouts and fixed slides |
| `style/style.toml` | Colours, fonts and the measured geometry of each slide archetype |
| `style/house_rules.toml` | Wording rules that QA checks automatically |
| `catalogue/catalogue.toml` | Every section and slide type on offer |
| `pypsa_report/` | The library: data loading, metrics, slide builders, validation, QA |
| `examples/` | `study_template.toml` to copy, and the South Africa study as a worked example |
| `modules/` | Optional, country-specific sections (Megaflex: South Africa only) |
| `docs/` | Data contract, house rules, how to extend, process review |
| `tests/` | A demo with made-up data to check an installation |

## Setup
Python 3.9 or later. `pip install -r requirements.txt`. Run commands from the repository
root. LibreOffice is optional and only used for `render`.
