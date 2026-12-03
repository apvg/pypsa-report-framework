"""Load the house style, the slide catalogue and the study configuration."""
from pathlib import Path
try:
    import tomllib
except ModuleNotFoundError:  # Python 3.8 to 3.10
    import tomli as tomllib

ROOT = Path(__file__).resolve().parent.parent


def load_toml(path):
    with open(path, "rb") as fh:
        return tomllib.load(fh)


def load_style(path=None):
    return load_toml(path or ROOT / "style" / "style.toml")


def load_catalogue(path=None):
    return load_toml(path or ROOT / "catalogue" / "catalogue.toml")


class Study:
    """The study configuration (study.toml in the output folder)."""

    def __init__(self, path):
        self.path = Path(path)
        if not self.path.exists():
            raise SystemExit(f"Study file not found: {self.path}. Copy examples/study_template.toml "
                             "to the report output folder as study.toml and fill it in.")
        try:
            self.raw = load_toml(self.path)
        except tomllib.TOMLDecodeError as e:
            raise SystemExit(f"{self.path} is not valid TOML: {e}")
        s = self.raw.get("study", {})
        need = ["title", "date_label", "input_folder", "output_folder", "first_year", "last_year"]
        miss = [k for k in need if k not in s]
        if miss:
            raise SystemExit(f"{self.path}: [study] is missing {', '.join(miss)}. See examples/study_template.toml.")
        self.title = s["title"]
        self.short_title = s.get("short_title", self.title)
        self.date_label = s["date_label"]
        self.file_stem = s.get("file_stem", self.title)
        self.input_folder = Path(s["input_folder"])
        self.output_folder = Path(s["output_folder"])
        self.currency = s.get("currency_symbol", "R")
        self.price_unit = s.get("price_unit", "R/MWh")
        self.years = list(range(s["first_year"], s["last_year"] + 1))
        clip = lambda ys: [y for y in ys if y in self.years]
        self.table_years = clip(s.get("table_years") or []) or self.years[4::5] or self.years[-1:]
        self.snapshot_years = clip(s.get("snapshot_years", [2035, 2040])) or [self.years[len(self.years) // 2]]
        self.milestone_years = clip(s.get("milestone_years") or [2030, 2040, 2050]) or sorted({self.years[0], self.years[-1]})
        self.price_cap = s.get("price_cap_threshold")
        self.low_price = s.get("low_price_threshold", 1)
        self.modules = s.get("modules", [])
        self.scenarios = self.raw.get("scenarios", [])
        self.groups = self.raw.get("variant_groups", [])
        self.technologies = self.raw.get("technologies", [])
        self.exclude = self.raw.get("exclude", {}).get("plant_names", [])
        self.reserves = self.raw.get("reserves", {})

    def by_role(self, role):
        return [s for s in self.scenarios if s.get("role") == role]

    @property
    def core(self):
        return self.by_role("core")

    def variants(self, group_id):
        return [s for s in self.scenarios if s.get("group") == group_id]

    def scenario(self, sid):
        return next(s for s in self.scenarios if s["id"] == sid)

    def resolve(self, rel):
        p = Path(rel)
        return p if p.is_absolute() else self.input_folder / p
