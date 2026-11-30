"""Load config.json and check it, so a mistake gives a clear message."""
import json
from dataclasses import dataclass
from pathlib import Path

TYPES = {"text", "date", "number", "money"}


class ConfigError(Exception):
    pass


@dataclass(frozen=True)
class Column:
    name: str
    type: str
    required: bool = False
    aliases: tuple = ()


@dataclass(frozen=True)
class Config:
    input_folder: Path
    output_file: Path
    day_first: bool
    blank_text: str
    columns: tuple
    summary_rows: str
    summary_date: str
    summary_value: str
    unique_id: str

    @property
    def names(self):
        return [c.name for c in self.columns]

    def header_map(self):
        """Every accepted heading, lower case, pointing to the standard name."""
        found = {}
        for c in self.columns:
            for label in (c.name, *c.aliases):
                key = normal(label)
                if found.get(key, c.name) != c.name:
                    raise ConfigError(f"heading '{label}' is used by two columns")
                found[key] = c.name
        return found


def normal(label):
    return " ".join(str(label).split()).lower()


def load(path):
    path = Path(path).resolve()
    try:
        raw = json.loads(path.read_text(encoding="utf-8-sig"))
        columns = tuple(Column(c["name"], c["type"], bool(c.get("required", False)),
                               tuple(c.get("aliases", ()))) for c in raw["columns"])
        s = raw["summary"]
        cfg = Config(path.parent / raw["input_folder"], path.parent / raw["output_file"],
                     bool(raw.get("day_first", False)), raw.get("blank_text", "Unknown"),
                     columns, s["rows"], s["date"], s["value"], raw["unique_id"])
    except OSError as e:
        raise ConfigError(f"cannot read {path.name}: {e.strerror}") from e
    except json.JSONDecodeError as e:
        raise ConfigError(f"{path.name} is not valid JSON (line {e.lineno})") from e
    except (KeyError, TypeError) as e:
        raise ConfigError(f"{path.name} has a missing or wrong setting: {e}") from e
    kinds = {c.name: c.type for c in columns}
    if set(kinds.values()) - TYPES:
        raise ConfigError(f"column types must be one of {sorted(TYPES)}")
    expected = [(cfg.summary_rows, "text"), (cfg.summary_date, "date"),
                (cfg.summary_value, "money"), (cfg.unique_id, "text")]
    for name, kind in expected:
        if kinds.get(name) != kind:
            raise ConfigError(f"'{name}' must be a column of type {kind}")
    if not next(c for c in columns if c.name == cfg.summary_value).required:
        raise ConfigError(f"'{cfg.summary_value}' must be required, as it is totalled")
    cfg.header_map()
    return cfg
