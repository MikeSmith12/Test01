"""Read, clean, merge and report.

Exit codes: 0 = success, 1 = no report made, 2 = report made but a file failed.
"""
import argparse
import datetime as dt
import logging
from decimal import Decimal

from .cleaner import clean
from .config import ConfigError, load
from .reader import read_all
from .writer import pivot, write

log = logging.getLogger("excel_report")


def total(values):
    return sum((Decimal(str(v)) for v in values), Decimal(0))


def run(cfg):
    read = read_all(cfg)
    if not read.files:
        log.error("No readable CSV or Excel files in %s", cfg.input_folder)
        return 1
    result = clean(read, cfg)
    misshapen = read.rows_read - len(read.rows)
    kept = len(result.data)
    # Two safety checks. If either fails, no report is written at all.
    if kept + result.duplicates + result.rejected + misshapen != read.rows_read:
        raise AssertionError("row counts do not add up")
    master = total(result.data[cfg.summary_value])
    table = pivot(result.data, cfg)
    summary = Decimal(str(table.loc["Grand Total", "Total"])) if kept else Decimal(0)
    if abs(master - summary) > Decimal("0.005"):
        raise AssertionError("summary total does not match the master data")
    facts = [
        ("Report made (UTC)", dt.datetime.now(dt.UTC).strftime("%Y-%m-%d %H:%M")),
        ("Files read", len(read.files)),
        ("Files that failed", len(read.failed_files)),
        ("Rows read", read.rows_read),
        ("Duplicates removed", result.duplicates),
        ("Rows left out", result.rejected + misshapen),
        ("Rows in Master Data", kept),
        (f"Total {cfg.summary_value} in Master Data", float(master)),
        (f"Total {cfg.summary_value} in Summary", float(summary)),
        ("Dates such as 03/04 read as", "day first" if cfg.day_first else "month first"),
        *((f"Rows in {name}", count) for name, count in read.files),
    ]
    write(cfg.output_file, cfg, result.data, read.problems + result.problems, facts,
          read.failed_files)
    log.info("%d rows read, %d kept, %d duplicates removed, %d left out, total %s",
             read.rows_read, kept, result.duplicates, result.rejected + misshapen, master)
    log.info("Report saved: %s", cfg.output_file)
    return 2 if read.failed_files else 0


def main(argv=None):
    parser = argparse.ArgumentParser(description="Merge Excel and CSV files into one report")
    parser.add_argument("--config", default="config.json")
    args = parser.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)-7s %(message)s",
                        datefmt="%H:%M:%S")
    try:
        return run(load(args.config))
    except (ConfigError, FileNotFoundError) as e:
        log.error("%s", e)
    except PermissionError:
        log.error("Cannot save the report. Is it open in Excel? Close it and try again.")
    except Exception:
        log.exception("Unexpected problem, no report made")
    return 1
