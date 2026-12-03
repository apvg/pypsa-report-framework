"""Command line: python -m pypsa_report <command> <study.toml>

  scan       list the result files in the input folder and suggest scenario entries
  validate   check the input files against the data contract
  hourly     read the hourly CSV exports and write hourly_summary.json (optional)
  structure  write structure.md (the checkbox list) to the output folder
  build      build the next version of the deck from structure.md
  qa         run the quality checks on a deck
  render     render a deck to PNG images for a visual check (needs LibreOffice)
"""
import sys
from .config import Study, load_catalogue


def main(argv=None):
    a = argv or sys.argv[1:]
    if len(a) < 2:
        print(__doc__)
        return 2
    cmd, study = a[0], Study(a[1])
    study.output_folder.mkdir(parents=True, exist_ok=True)
    if cmd == "scan":
        import re
        files = sorted(p for p in study.input_folder.rglob("*.xls*") if not p.name.startswith("~"))
        prices = [p for p in files if "marginal_price" in p.name]
        links = [p for p in files if "links_parameters" in p.name]
        print(f"{len(prices)} hourly price files, {len(links)} links workbooks in {study.input_folder}")
        for lf in links:
            sid = re.sub(r"[ _]links_parameters.*", "", lf.name)
            pf = [p for p in prices if re.search(rf"\b{re.escape(sid)}(_Opt)?\b", p.name)]
            print(f'\n[[scenarios]]\nid = "{sid}"\nlabel = "{sid.replace("_", " ")}"\nrole = "core"   # or "variant" with group and base'
                  f'\nprice_file = "{pf[-1].relative_to(study.input_folder).as_posix() if pf else "NOT FOUND"}"'
                  f'\nlinks_file = "{lf.relative_to(study.input_folder).as_posix()}"')
        return 0
    if cmd == "validate":
        from .validate import validate
        err, warn, _ = validate(study)
        for e in err:
            print("ERROR  ", e)
        for w in warn:
            print("WARNING", w)
        print(f"{len(err)} errors, {len(warn)} warnings")
        return 1 if err else 0
    if cmd == "hourly":
        from .hourly import run
        s = run(study)
        print("scenario-years in summary:", sum(len(v) for v in s.values()))
        return 0
    if cmd == "structure":
        from .structure import expand, to_markdown
        p = study.output_folder / "structure.md"
        if p.exists() and "--force" not in a:
            print(f"{p} already exists. Edit it, or pass --force to regenerate.")
            return 0
        p.write_text(to_markdown(study, expand(study, load_catalogue())), encoding="utf-8")
        print("wrote", p)
        return 0
    if cmd == "build":
        from .build import build
        from .qa import check
        res = build(study)
        print(f"built {res['deck']} ({res['slides']} slides)")
        for w in res["warnings"]:
            print("WARNING", w)
        for k in res["skipped"]:
            print("SKIPPED", k, "- its data is not available")
        for s in res["guided_todo"]:
            print("GUIDED ", s["key"], "-", s["title"], "| needs:", ", ".join(s["spec"].get("needs", [])))
        issues = check(res["deck"], study)
        for i in issues:
            print("QA     ", i)
        print(f"{len(issues)} QA issues")
        return 0
    if cmd in ("qa", "render"):
        decks = sorted(study.output_folder.glob(f"* {study.file_stem} v*.pptx"), key=lambda p: p.stat().st_mtime)
        deck = a[2] if len(a) > 2 else decks[-1]
        if cmd == "qa":
            from .qa import check
            issues = check(deck, study)
            for i in issues:
                print("QA     ", i)
            print(f"{len(issues)} QA issues")
        else:
            from .qa import render
            print("rendered to", render(deck))
        return 0
    print(__doc__)
    return 2


if __name__ == "__main__":
    sys.exit(main())
