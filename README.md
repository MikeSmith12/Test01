# Excel report automation

A sample project with made-up data, not client work. It reads every CSV and Excel
file in a folder, cleans and merges them, and makes one formatted Excel report. A
GitHub Actions workflow is included to run it every day.

## Run it (Windows)

    py -3.14 -m venv .venv
    .venv\Scripts\python -m pip install -r requirements.txt
    .venv\Scripts\python run_report.py

Then open `data/output/master_report.xlsx`. To recreate the messy sample files, run
`make_sample_data.py`. To run the tests: `.venv\Scripts\python -m pytest -q`

## The report

| Sheet | Contents |
|---|---|
| Summary | Totals by region and month, with a chart |
| Master Data | Every cleaned row, with its source file |
| Needs Review | Every row removed, left out or doubtful, and why |
| Run Info | Row counts, and proof that the totals agree |

## Cleaning rules

| Found | Action |
|---|---|
| Same row twice, even in different files or date styles | One copy kept, the other listed |
| Same order ID with different details | Both kept and flagged |
| Blank text | Becomes "Unknown" |
| Blank or unreadable date or quantity | Left blank and flagged, never invented |
| Blank or unreadable order ID or amount | Row left out and listed |
| The source file's own "Total" row | Left out, so nothing is counted twice |
| Dates like 03/04/2026 | Month first, or day first with `day_first` in the settings |
| EAST, East, " East " in the summary column | Combined under one spelling |
| A damaged file | Other files still run; report is marked INCOMPLETE |

If row counts or totals do not agree, no report is saved.

## Changing it

Edit `config.json`: folders, date order, column names and accepted alternative
headings. Adding a column needs no code.

## GitHub Actions

`.github/workflows/report.yml` runs the tests on every push. Each day at 06:15 UTC,
or from **Actions > Excel report > Run workflow**, it also makes the report, which
appears under **Artifacts** for 30 days.

- Use a **private** repository for real data: files and reports may be visible otherwise.
- Scheduled runs start from the default branch and can be a little late. GitHub may
  pause them in public repositories that have had no activity for 60 days.
- The run is marked failed if any file could not be read, but its report is still saved.

## Limits

- Reads `.csv`, `.xlsx` and `.xlsm`. Save older `.xls` files as `.xlsx` first.
- Headings must be in the first non-blank row.
- Numbers use a decimal point. "1.234,50" is flagged, not guessed.
- All amounts are treated as one currency.
- Excel formulas are read using the value last saved by Excel.

Exit codes: 0 success, 1 no report, 2 report made but a file failed.
