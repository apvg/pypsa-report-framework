# PyPSA report framework

A portable kit for producing APV market study decks from PyPSA results, with the same look,
layout and checks every time. It works with Claude, Codex or any other AI coding agent, and
it also runs by hand from a terminal with plain Python.

## What you get
- **One look.** The APV PowerPoint template, colours, fonts and slide layouts measured from
  the South Africa market study (v20). Charts are native and editable.
- **One process.** The agent asks for the input and output folders, checks the data, then
  shows a checkbox list of sections and slides for you to tick before anything is built.
- **A slide catalogue** that is easy to extend: prices, capture prices, capacity, energy
  mix, variant comparisons, risk and revenue analytics, reserves, appendix tables.
- **Checks.** Data validation before the build and layout and wording checks after it.
- **Versioned output.** Every build is a new `vN DRAFT` file. Nothing is overwritten.

## Using it with an AI agent
1. Get this folder onto the machine or workspace where the agent runs (clone the repository).
2. Start the agent in this folder and say: *"Build a market study report following AGENTS.md."*
3. Answer its questions (folders, scenarios), tick the checkbox list, review the draft.

Claude Code and Codex read `AGENTS.md` / `CLAUDE.md` automatically. In a chat tool without
file access, upload the folder or paste `AGENTS.md` and run the commands yourself.

## Using it by hand
```
pip install -r requirements.txt
copy examples/study_template.toml  <output folder>/study.toml     (then fill it in)
python -m pypsa_report scan      <output folder>/study.toml
python -m pypsa_report validate  <output folder>/study.toml
python -m pypsa_report structure <output folder>/study.toml       (then tick structure.md)
python -m pypsa_report build     <output folder>/study.toml
python -m pypsa_report qa        <output folder>/study.toml
```
Try it first with made-up data: `python tests/demo.py` builds a small deck in `work/demo`.

## What the user edits
| File (in the output folder) | Purpose |
|---|---|
| `study.toml` | Folders, title, scenarios, technologies, years, reserves inputs |
| `structure.md` | The checkbox list of sections and slides |
| `commentary.toml` | Wording for any slide, overriding the drafted text |
| `custom_slides.py` | Extra slides for this report only |

## Guides
- `AGENTS.md`: the process the agent follows
- `docs/DATA_CONTRACT.md`: what the PyPSA files must look like
- `docs/HOUSE_RULES.md`: style and wording rules
- `docs/EXTENDING.md`: adding slides, sections and modules
- `docs/PROCESS_REVIEW.md`: what was learned building the South Africa deck

## Status
Version 0.2. Built-in slides cover the two standard files, the hourly export (average-day
dispatch, supply stack, curtailment, price-setting technology, fleet flexing, operating
reserve post-analysis, inertia) and the Megaflex module for South Africa. Still *guided*:
the data notes slide and the slide of reserve scheduled inside the optimisation, which
needs a model run with reserve constraints.
