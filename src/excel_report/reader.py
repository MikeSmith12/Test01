"""Read every CSV and Excel file. One bad file never stops the others."""
import csv
import io
import logging
from dataclasses import dataclass, field

import pandas as pd

from .config import normal

log = logging.getLogger(__name__)
HANDLED = {".csv", ".xlsx", ".xlsm"}


@dataclass
class ReadResult:
    rows: list = field(default_factory=list)      # {"_file", "_row", column: raw value}
    problems: list = field(default_factory=list)  # (file, row, message, values)
    failed_files: list = field(default_factory=list)
    files: list = field(default_factory=list)     # (file, rows read)
    rows_read: int = 0


class FileProblem(Exception):
    pass


def is_blank(value):
    return value is None or (not isinstance(value, (list, dict)) and pd.isna(value)) \
        or (isinstance(value, str) and not value.strip())


def decode(data):
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise FileProblem("text encoding not recognised")


def csv_tables(path):
    """Uses the csv module so a row with too many or too few cells is noticed
    instead of being shifted into the wrong columns."""
    text = decode(path.read_bytes())
    if "\x00" in text:
        raise FileProblem("this does not look like a CSV file")
    first = text.split("\n", 1)[0]
    delimiter = max(",;\t|", key=first.count)
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter, strict=True)
    try:
        rows, start = [], 1
        for row in reader:
            rows.append((start, row))
            start = reader.line_num + 1
    except csv.Error as e:
        raise FileProblem(f"broken CSV near line {reader.line_num}: {e}") from e
    yield path.name, rows


def excel_tables(path):
    # keep_default_na=False: otherwise a region called "NA" would become blank.
    with pd.ExcelFile(path, engine="openpyxl") as book:
        for sheet in book.sheet_names:
            frame = pd.read_excel(book, sheet_name=sheet, header=None, dtype=object,
                                  keep_default_na=False)
            rows = [(n, list(r)) for n, r in enumerate(frame.itertuples(index=False), 1)]
            label = path.name if len(book.sheet_names) == 1 else f"{path.name} [{sheet}]"
            yield label, rows


def read_table(label, rows, cfg, result):
    rows = [(n, r) for n, r in rows if not all(is_blank(v) for v in r)]
    if not rows:
        return 0
    headers = cfg.header_map()
    names = [headers.get(normal(h)) if not is_blank(h) else None for h in rows[0][1]]
    known = [n for n in names if n]
    repeated = {n for n in known if known.count(n) > 1}
    if repeated:
        raise FileProblem(f"{label}: more than one column for {', '.join(sorted(repeated))}")
    missing = [c.name for c in cfg.columns if c.name not in known]
    if any(c.required and c.name in missing for c in cfg.columns):
        raise FileProblem(f"{label}: missing required column(s): {', '.join(missing)}")
    if missing:
        log.warning("%s has no column for: %s", label, ", ".join(missing))
        result.problems.append((label, "", f"Column not in file: {', '.join(missing)}", ""))
    extra = [str(h) for h, n in zip(rows[0][1], names) if not n and not is_blank(h)]
    if extra:
        log.info("%s: ignoring column(s) %s", label, ", ".join(extra))
    for number, cells in rows[1:]:
        result.rows_read += 1
        if len(cells) != len(names):
            result.problems.append((label, number, "Row left out: wrong number of cells",
                                    " | ".join(map(str, cells))))
            continue
        record = {n: v for n, v in zip(names, cells) if n}
        result.rows.append({"_file": label, "_row": number, **record})
    return len(rows) - 1


def read_all(cfg):
    result = ReadResult()
    if not cfg.input_folder.is_dir():
        raise FileNotFoundError(f"input folder not found: {cfg.input_folder}")
    for path in sorted(cfg.input_folder.iterdir(), key=lambda p: p.name.lower()):
        if not path.is_file() or path.name.startswith(("~$", ".")):  # "~$": open in Excel
            continue
        if path.suffix.lower() not in HANDLED:
            log.warning("%s skipped: only CSV, XLSX and XLSM are read", path.name)
            result.problems.append((path.name, "", "File skipped: type not supported", ""))
            continue
        # Read into a separate result first, so a file that fails part-way
        # through never leaves half its rows behind.
        part = ReadResult()
        try:
            tables = csv_tables(path) if path.suffix.lower() == ".csv" else excel_tables(path)
            count = sum(read_table(label, rows, cfg, part) for label, rows in tables)
        except FileProblem as e:
            message = str(e)
        except Exception as e:  # damaged or password-protected files fail many ways
            message = f"could not be read ({type(e).__name__})"
        else:
            result.rows += part.rows
            result.problems += part.problems
            result.rows_read += part.rows_read
            result.files.append((path.name, count))
            log.info("%s: %d rows", path.name, count)
            continue
        log.error("%s left out: %s", path.name, message)
        result.failed_files.append(path.name)
        result.problems.append((path.name, "", f"FILE LEFT OUT: {message}", ""))
    return result
