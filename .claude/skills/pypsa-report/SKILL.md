---
name: pypsa-report
description: Build an APV market study PowerPoint report from PyPSA model results with the house template, layouts and checks. Use when asked to create or update a market study deck or report from PyPSA outputs.
---

# PyPSA market study report

This skill is a thin wrapper. The full, tool-neutral instructions are in `AGENTS.md` at the
root of the pypsa-report-framework repository. Read that file first and follow it step by step.

Short version:
1. Ask the user for the input folder (PyPSA results) and the output folder (report).
2. Write `study.toml` in the output folder from `examples/study_template.toml`.
3. `python -m pypsa_report validate <study.toml>` and clear the findings with the user.
4. `python -m pypsa_report structure <study.toml>`, then show `structure.md` as a checkbox
   list of sections and slides and wait for the user's selection.
5. `python -m pypsa_report build <study.toml>`, write the commentary, run `qa` and `render`.

Never position or style slide content by hand. All layout comes from `style/style.toml`.
