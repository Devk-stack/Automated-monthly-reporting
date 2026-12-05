# Automated monthly executive reporting: one command, three deliverables

> **[Open the live dashboard](https://devk-stack.github.io/Automated-monthly-reporting/dashboard.html)** · [Excel models](excel/) · [Charts](charts/)

![Key chart](charts/2022_01_01_trend.png)


## The answer
**A single command (`python run_report.py --month 2022-01`) turns a 98 MB raw daily file into a board-ready deck, an Excel workbook and an email summary, so the monthly reporting cycle becomes a re-run instead of a rebuild.**

## Charts

![2022 01 01 trend](charts/2022_01_01_trend.png)

![2022 01 02 continent](charts/2022_01_02_continent.png)

![2022 01 03 top countries](charts/2022_01_03_top_countries.png)

_Interactive dashboard: download `dashboard.html` and open it in any browser (GitHub shows HTML files as code, not as a page)._

## What we found
1. In January 2022, reported COVID-19 deaths were 268,246 (+36% vs prior month) and cases 94,694,159 (+389%); Europe accounted for 39% of deaths.
2. **Watchlist:** 10 countries with 5,000+ cases saw cases at least double vs the prior month.
3. **Highest per-capita deaths:** Trinidad and Tobago, Bulgaria, Georgia.

## What we recommend
- Run the pipeline on day one of each month and review only the watchlist and top-ten lists.
- Schedule it (cron or a scheduled task) once the data feed is automated.
- Extend the same pattern to financial, operational or PMO metrics.

> **Data note:** Counts are as reported and depend on national testing and reporting practices; reporting changes after 2022 make later months less comparable. The surge rule is a simple screen, not a forecast.

> **[Open the live dashboard](https://devk-stack.github.io/Automated-monthly-reporting/dashboard.html)** · [Excel models](excel/) · [Charts](charts/)

![Key chart](charts/2022_01_01_trend.png)

## How we got there
1. DuckDB reads the raw daily file and builds country-month rollups with SQL window logic (prior month, same month last year).
2. Python computes headline KPIs, ranks and the surge watchlist (rule: cases at least double with 5,000+ cases).
3. The same run writes charts, a five-slide deck (python-pptx), an Excel workbook with formulas and native PivotTables, an HTML dashboard and a plain-text summary.

**Data:** Our World in Data COVID-19 daily file (98 MB, ~430k country-days); negative reporting corrections floored at zero

## What is in this folder
| File | Purpose |
|---|---|
| `run_report.py` | The whole pipeline |
| `queries.sql` | SQL |
| `reports/` | Generated decks and summaries for three example months |
| `excel/` | Formula dashboard + native PivotTables |
| `dashboard.html` | Interactive dashboard |
| `charts/` | Generated charts |
| `data/` | Outputs |

## Reproduce
```bash
pip install pandas duckdb matplotlib plotly xlsxwriter python-pptx
python run_report.py --month 2022-01 --full   # add --full for README/Excel/dashboard
python run_report.py --month 2021-07           # deck + summary only
```

## Raw data
Download `owid-covid-data.csv` from https://github.com/owid/covid-19-data/tree/master/public/data and save it next to `run_report.py` as `covid.csv` (98 MB, not stored here).
