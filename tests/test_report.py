"""Tests use real files in a temporary folder and read the real Excel output."""
import datetime as dt
import json
import shutil
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from excel_report.cleaner import to_date, to_money, to_number, to_text
from excel_report.config import ConfigError, load
from excel_report.main import main

ROOT = Path(__file__).resolve().parents[1]
HEAD = "Order ID,Order Date,Region,Product,Quantity,Amount\n"


class Project:
    def __init__(self, path):
        self.path = path
        shutil.copy(ROOT / "config.json", path)
        self.input = path / "data" / "input"
        self.input.mkdir(parents=True)
        self.output = path / "data" / "output" / "master_report.xlsx"

    def csv(self, name, text, encoding="utf-8"):
        (self.input / name).write_bytes(text.encode(encoding))

    def xlsx(self, name, **sheets):
        book = Workbook()
        book.remove(book.active)
        for title, rows in sheets.items():
            sheet = book.create_sheet(title)
            for row in rows:
                sheet.append(row)
        book.save(self.input / name)

    def setting(self, **changes):
        file = self.path / "config.json"
        file.write_text(json.dumps({**json.loads(file.read_text()), **changes}))

    def run(self):
        return main(["--config", str(self.path / "config.json")])

    def sheet(self, name):
        book = load_workbook(self.output)
        rows = [list(r) for r in book[name].iter_rows(values_only=True)]
        book.close()
        return rows

    def master(self):
        rows = self.sheet("Master Data")
        return [dict(zip(rows[0], r)) for r in rows[1:]]

    def review(self):
        return [r[2] for r in self.sheet("Needs Review")[1:]]

    def info(self):
        return dict(self.sheet("Run Info"))


@pytest.fixture
def project(tmp_path):
    return Project(tmp_path)


# ---- converting values ---------------------------------------------------------

@pytest.mark.parametrize("raw,expected", [
    ("1234.5", 1234.5), ("1,234.50", 1234.5), ("$12", 12), ("-$5.25", -5.25), ("(12.00)", -12),
    (7, 7), (2.675, 2.68), (".5", 0.5), ("1.234,50", None), ("1,23", None), ("pending", None),
    ("1e5", None), (True, None), (float("inf"), None), ("--5", None)])
def test_money(raw, expected):
    assert to_money(raw) == expected


def test_quantity_keeps_decimals():
    assert to_number("2.125") == 2.125


@pytest.mark.parametrize("raw", [
    "2026-03-04", "2026-03-04 10:30:00", "2026-03-04T10:30:00", "03/04/2026", "3/4/2026",
    "4 Mar 2026", "04-Mar-2026", "March 4, 2026", "2026/3/4",
    dt.datetime(2026, 3, 4, 9), dt.date(2026, 3, 4)])
def test_dates_month_first(raw):
    assert to_date(raw, day_first=False) == dt.date(2026, 3, 4)


def test_dates_day_first():
    assert to_date("03/04/2026", day_first=True) == dt.date(2026, 4, 3)


@pytest.mark.parametrize("raw", ["31/08/2026", "2026-02-30", "03/04/26", "soon", 46000])
def test_doubtful_dates_are_not_guessed(raw):
    assert to_date(raw, day_first=False) is None


def test_order_ids_match_across_file_types():
    assert to_text(1001) == to_text(1001.0) == to_text(" 1001 ") == "1001"
    assert to_text("00123") == "00123"


# ---- whole report --------------------------------------------------------------

def test_merges_csv_and_every_excel_sheet(project):
    project.csv("a.csv", HEAD + "1,2026-01-05,East,Lamp,2,10.50\n")
    head = ["Order Number", "Sold On", "Territory", "Product Name", "Units", "Sales"]
    project.xlsx("b.xlsx", One=[head, [2, dt.datetime(2026, 2, 1), "West", "Mug", 1, 4]],
                 Two=[head, [3, dt.datetime(2026, 2, 2), "East", "Mug", 1, 5]], Empty=[])
    assert project.run() == 0
    assert [r["Order ID"] for r in project.master()] == ["1", "2", "3"]
    assert project.info()["Total Amount in Master Data"] == 19.5


def test_summary_matches_data(project):
    project.csv("a.csv", HEAD + "1,2026-01-05,East,Lamp,1,10\n2,2026-02-05,East,Lamp,1,5\n"
                "3,2026-01-09,West,Lamp,1,40.25\n4,,West,Lamp,1,1\n")
    assert project.run() == 0
    assert project.sheet("Summary")[2:6] == [
        ["Region", "2026-01", "2026-02", "No date", "Total"],
        ["West", 40.25, 0, 1, 41.25], ["East", 10, 5, 0, 15], ["Grand Total", 50.25, 5, 1, 56.25]]


def test_chart_exists_and_covers_every_region(project):
    project.csv("a.csv", HEAD + "1,2026-01-05,East,Lamp,1,10\n2,2026-01-05,West,Lamp,1,5\n")
    project.run()
    book = load_workbook(project.output)
    chart = book["Summary"]._charts[0]
    assert chart.series[0].val.numRef.f == "'Summary'!$C$4:$C$5"
    assert chart.series[0].cat.numRef.f == "'Summary'!$A$4:$A$5"


def test_formatting(project):
    project.csv("a.csv", HEAD + "1,2026-01-05,East,Lamp,1,10\n")
    project.run()
    sheet = load_workbook(project.output)["Master Data"]
    assert sheet["A1"].font.bold and sheet.freeze_panes == "A2"
    assert sheet.auto_filter.ref == "A1:G2"
    assert sheet["B2"].number_format == "yyyy-mm-dd" and "0.00" in sheet["F2"].number_format


def test_duplicates_removed_across_files(project):
    project.csv("a.csv", HEAD + "1,2026-01-05,East,Lamp,2,10.50\n")
    project.csv("b.csv", HEAD + '1,"Jan 5, 2026", EAST ,Lamp,2,$10.50\n')
    assert project.run() == 0
    assert len(project.master()) == 1
    assert "Duplicate removed: same as a.csv row 2" in project.review()[0]


def test_same_id_with_different_details_is_kept_and_flagged(project):
    project.csv("a.csv", HEAD + "1,2026-01-05,East,Lamp,2,10\n1,2026-01-05,East,Lamp,2,20\n")
    project.run()
    assert len(project.master()) == 2
    assert "different details" in project.review()[0]


def test_blanks(project):
    project.csv("a.csv", HEAD + "1,,n/a,,,10\n,2026-01-01,East,Lamp,1,5\n3,2026-01-01,East,Lamp,1,\n")
    project.run()
    rows = project.master()
    assert len(rows) == 1
    assert (rows[0]["Region"], rows[0]["Product"]) == ("Unknown", "Unknown")
    assert rows[0]["Quantity"] is None and rows[0]["Order Date"] is None  # never made up as 0
    assert "Row left out: Order ID is blank" in project.review()
    assert "Row left out: Amount is blank" in project.review()


@pytest.mark.parametrize("line", ["Total,,,,,15\n", "x9,,Grand Total,,,15\n", "Subtotal:,,,,,15\n"])
def test_total_rows_in_source_are_not_counted(project, line):
    project.csv("a.csv", HEAD + "1,2026-01-05,East,Lamp,1,15\n" + line)
    project.run()
    assert project.info()["Total Amount in Summary"] == 15
    assert "looks like a total row" in project.review()[0]


def test_region_na_is_not_blank(project):
    project.csv("a.csv", HEAD + "1,2026-01-05,NA,Lamp,1,10\n")
    project.run()
    assert project.master()[0]["Region"] == "NA"


def test_region_spelling_is_combined(project):
    project.csv("a.csv", HEAD + "1,2026-01-05,EAST,A,1,10\n2,2026-01-05,East,A,1,5\n"
                "3,2026-01-05,East,A,1,5\n")
    project.run()
    assert {r["Region"] for r in project.master()} == {"East"}


def test_leading_zeros_kept(project):
    project.csv("a.csv", HEAD + "00123,2026-01-05,East,Lamp,1,10\n")
    project.run()
    assert project.master()[0]["Order ID"] == "00123"


def test_text_is_never_run_as_a_formula(project):
    project.csv("a.csv", HEAD + '1,2026-01-05,East,"=1+1",1,10\n')
    project.run()
    cell = load_workbook(project.output)["Master Data"]["D2"]
    assert (cell.value, cell.data_type) == ("=1+1", "s")


def test_semicolons_and_old_windows_text(project):
    project.csv("a.csv", (HEAD + "1,2026-01-05,East,Café,1,10\n").replace(",", ";"), "cp1252")
    project.run()
    assert project.master()[0]["Product"] == "Café"


def test_row_with_wrong_cell_count_is_reported_not_shifted(project):
    project.csv("a.csv", HEAD + "1,2026-01-05,East,Lamp,1,10\n2,2026-01-05,East,Lamp,1,1,234\n")
    assert project.run() == 0
    assert len(project.master()) == 1
    assert "wrong number of cells" in project.review()[0]


def test_bad_file_does_not_stop_the_others(project):
    project.csv("good.csv", HEAD + "1,2026-01-05,East,Lamp,1,10\n")
    (project.input / "bad.xlsx").write_bytes(b"not really excel")
    project.csv("nohead.csv", "a,b\n1,2\n")
    assert project.run() == 2
    assert len(project.master()) == 1
    assert project.info()["Files that failed"] == 2
    assert project.sheet("Summary")[1][0].startswith("INCOMPLETE")


def test_failure_on_second_sheet_leaves_no_rows_behind(project):
    project.csv("good.csv", HEAD + "9,2026-01-05,East,Lamp,1,10\n")
    project.xlsx("b.xlsx", One=[HEAD.strip().split(","), [1, "2026-01-05", "East", "A", 1, 99]],
                 Two=[["wrong"], [1]])
    assert project.run() == 2
    assert [r["Order ID"] for r in project.master()] == ["9"]


def test_rows_always_add_up(project):
    project.csv("a.csv", HEAD + "1,2026-01-05,East,Lamp,1,10\n1,2026-01-05,East,Lamp,1,10\n"
                "2,x,East,Lamp,1,bad\n3,1\n\n")
    project.run()
    i = project.info()
    assert i["Rows read"] == 4
    assert (i["Rows in Master Data"], i["Duplicates removed"], i["Rows left out"]) == (1, 1, 2)


def test_other_files_ignored(project):
    project.csv("a.csv", HEAD + "1,2026-01-05,East,Lamp,1,10\n")
    (project.input / "~$a.xlsx").write_bytes(b"lock")
    (project.input / "notes.txt").write_text("hi")
    assert project.run() == 0
    assert "type not supported" in project.review()[0]


def test_no_files(project):
    assert project.run() == 1 and not project.output.exists()


def test_every_row_rejected_still_gives_a_report(project):
    project.csv("a.csv", HEAD + "1,2026-01-05,East,Lamp,1,bad\n")
    assert project.run() == 0 and project.master() == []


def test_missing_folder(project):
    shutil.rmtree(project.input)
    assert project.run() == 1


def test_running_twice_gives_the_same_data(project):
    project.csv("a.csv", HEAD + "1,2026-01-05,East,Lamp,1,10\n")
    project.run()
    first = project.master()
    project.run()
    assert project.master() == first
    assert [p.name for p in project.output.parent.iterdir()] == ["master_report.xlsx"]


def test_failed_save_keeps_old_report_and_cleans_up(project, monkeypatch):
    project.csv("a.csv", HEAD + "1,2026-01-05,East,Lamp,1,10\n")
    project.run()
    before = project.output.read_bytes()

    def locked(*_):
        raise PermissionError
    monkeypatch.setattr("excel_report.writer.os.replace", locked)
    assert project.run() == 1
    assert project.output.read_bytes() == before
    assert len(list(project.output.parent.iterdir())) == 1


@pytest.mark.parametrize("change", [
    {"columns": []}, {"unique_id": "Nope"}, {"summary": {}},
    {"summary": {"rows": "Amount", "date": "Order Date", "value": "Amount"}}])
def test_bad_config_is_explained(project, change):
    project.setting(**change)
    with pytest.raises(ConfigError):
        load(project.path / "config.json")
    assert project.run() == 1


def test_sample_data_end_to_end(project, monkeypatch):
    import make_sample_data
    monkeypatch.setattr(make_sample_data, "FOLDER", project.input)
    make_sample_data.main()
    assert project.run() == 0
    i = project.info()
    assert (i["Rows read"], i["Rows in Master Data"], i["Duplicates removed"],
            i["Rows left out"]) == (124, 120, 2, 2)
    assert i["Total Amount in Master Data"] == i["Total Amount in Summary"]
