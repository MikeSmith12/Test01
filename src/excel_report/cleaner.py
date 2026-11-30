"""Clean the rows. Anything doubtful is reported for review, never guessed."""
import datetime as dt
import math
import re
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal

import pandas as pd

from .reader import is_blank

# "NA" is deliberately not here: it can be a real code, such as North America.
BLANK_WORDS = {"n/a", "null", "none", "-", "--"}
TOTAL_WORDS = {"total", "totals", "grand total", "subtotal", "sub total", "sub-total"}
NUMBER = re.compile(r"(\d+|\d{1,3}(,\d{3})+)(\.\d+)?|\.\d+", re.ASCII)
NAMED_MONTHS = ("%d %b %Y", "%d %B %Y", "%d-%b-%Y", "%d-%B-%Y",
                "%b %d, %Y", "%B %d, %Y", "%b %d %Y", "%B %d %Y")


@dataclass
class CleanResult:
    data: pd.DataFrame
    problems: list = field(default_factory=list)
    duplicates: int = 0
    rejected: int = 0


def to_text(value):
    """Order number 1001 may arrive as 1001, 1001.0 or "1001". Make them match."""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    if isinstance(value, dt.datetime) and value.time() == dt.time():
        value = value.date()
    return " ".join(str(value).split())


def missing(value):
    return is_blank(value) or (isinstance(value, str) and value.strip().lower() in BLANK_WORDS)


def to_number(value):
    """Accepts 1234.5, "1,234.50", "$12" and "(12.00)". Returns None if unsure:
    "1.234,50" could be read two ways, so it is not accepted."""
    if isinstance(value, bool):
        return None
    if not isinstance(value, str):
        try:
            number = float(value)
        except (TypeError, ValueError):
            return None
        return number if math.isfinite(number) else None
    text = value.strip()
    negative = False
    if text.startswith("(") and text.endswith(")"):
        negative, text = True, text[1:-1].strip()
    elif text.startswith("-"):
        negative, text = True, text[1:].strip()
    text = text.removeprefix("$").strip()
    if not NUMBER.fullmatch(text):
        return None
    number = float(text.replace(",", ""))
    return -number if negative else number


def to_money(value):
    number = to_number(value)
    if number is None:
        return None
    return float(Decimal(str(number)).quantize(Decimal("0.01"), ROUND_HALF_UP))


def to_date(value, day_first):
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    if not isinstance(value, str):
        return None
    text = " ".join(value.split())
    try:
        return dt.datetime.fromisoformat(text).date() if re.match(r"\d{4}-\d\d-\d\d", text) \
            else _other_date(text, day_first)
    except ValueError:
        return None


def _other_date(text, day_first):
    m = re.fullmatch(r"(\d{1,2})([/.-])(\d{1,2})\2(\d{4})", text, re.ASCII)
    if m:
        # One order for the whole run. Switching per row would silently turn
        # 03/04 into March in one row and April in another.
        first, second, year = int(m[1]), int(m[3]), int(m[4])
        day, month = (first, second) if day_first else (second, first)
        return dt.date(year, month, day)
    m = re.fullmatch(r"(\d{4})/(\d{1,2})/(\d{1,2})", text, re.ASCII)
    if m:
        return dt.date(int(m[1]), int(m[2]), int(m[3]))
    for pattern in NAMED_MONTHS:
        try:
            return dt.datetime.strptime(text, pattern).date()
        except ValueError:
            continue
    return None


def clean_row(row, cfg):
    """Returns (cleaned row or None, list of notes)."""
    out, notes, reject = {}, [], []
    for col in cfg.columns:
        raw = row.get(col.name)
        if missing(raw):
            out[col.name] = cfg.blank_text if col.type == "text" else None
            if col.required:
                reject.append(f"{col.name} is blank")
            elif col.type != "text":
                notes.append(f"{col.name} is blank")
            continue
        if col.type == "text":
            value = to_text(raw)
            # A file's own total row would be counted twice.
            if value.rstrip(":").casefold() in TOTAL_WORDS:
                reject.append(f"looks like a total row ({col.name} is '{value}')")
        elif col.type == "date":
            value = to_date(raw, cfg.day_first)
        else:
            value = to_money(raw) if col.type == "money" else to_number(raw)
        if value is None:
            message = f"{col.name} could not be read: {raw}"
            (reject if col.required else notes).append(message)
        out[col.name] = value
    if reject:
        return None, ["Row left out: " + "; ".join(reject)]
    return out, notes


def clean(read, cfg):
    kept, problems, duplicates, rejected, seen = [], [], 0, 0, {}
    by_id = {}
    for row in read.rows:
        source = (row["_file"], row["_row"])
        out, notes = clean_row(row, cfg)
        shown = " | ".join("" if is_blank(row.get(n)) else str(row.get(n)) for n in cfg.names)
        if out is None:
            rejected += 1
            problems += [(*source, n, shown) for n in notes]
            continue
        # Compared after cleaning, ignoring capitals, so "east" equals "East".
        key = tuple(v.casefold() if isinstance(v, str) else v for v in out.values())
        if key in seen:
            duplicates += 1
            first = seen[key]
            problems.append((*source, f"Duplicate removed: same as {first[0]} row {first[1]}",
                             shown))
            continue
        seen[key] = source
        problems += [(*source, f"Kept, please check: {n}", shown) for n in notes]
        ident = out[cfg.unique_id].casefold()
        if ident in by_id:
            first = by_id[ident]
            problems.append((*source, f"Kept, please check: {cfg.unique_id} also in "
                             f"{first[0]} row {first[1]} with different details", shown))
        else:
            by_id[ident] = source
        kept.append({**out, "Source File": source[0]})
    unify_spelling(kept, cfg)
    frame = pd.DataFrame(kept, columns=[*cfg.names, "Source File"], dtype=object)
    if not frame.empty:
        frame = frame.sort_values(
            [cfg.summary_date, cfg.unique_id], kind="stable",
            key=lambda s: s.map(lambda v: dt.date.max if v is None else v)
            if s.name == cfg.summary_date else s).reset_index(drop=True)
    return CleanResult(frame, problems, duplicates, rejected)


def unify_spelling(rows, cfg):
    """Use one spelling per group ("EAST", "east" -> "East") so totals combine.
    The commonest wins; a tie goes to the first seen."""
    counts = {}
    for row in rows:
        value = row[cfg.summary_rows]
        options = counts.setdefault(value.casefold(), {})
        options[value] = options.get(value, 0) + 1
    for row in rows:
        options = counts[row[cfg.summary_rows].casefold()]
        row[cfg.summary_rows] = max(options, key=options.get)
