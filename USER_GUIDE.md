# Stock Analysis Scripts: User Guide

This folder contains three scripts:

| Script | Purpose | Output |
|---|---|---|
| `stock_screener.py` | Screens public Screener.in lists for penny, growth, value, or industry candidates | Results in the terminal |
| `moneycontrol_analysis.py` | Searches public Moneycontrol quote pages or ranks metrics from a local CSV | Results in the terminal |
| `combined_stock_analyzer.py` | Screens industries or analyzes company names using Screener.in and Moneycontrol | CSV and HTML reports |

## Before you start

Open Terminal and move to the folder containing the scripts:

```bash
cd /Users/srisayi/Documents/newStart
```

For the Anaconda installation used on this computer:

```bash
PYTHON=/opt/anaconda3/bin/python3
```

If Python is available on your `PATH` instead, use:

```bash
PYTHON=python3
```

These scripts need an internet connection to retrieve public Screener.in or Moneycontrol pages. Requests may be rate-limited or some data may be unavailable. The scripts do not access a private Moneycontrol watchlist. Excel company-list files (`.xlsx` or `.xlsm`) require `openpyxl`; install it into the selected Python environment if needed:

```bash
"$PYTHON" -m pip install openpyxl
```

## 1. `stock_screener.py`

Choose a category with `--category`:

```bash
"$PYTHON" stock_screener.py --category growth --limit 10
"$PYTHON" stock_screener.py --category penny --penny-price-cap 50
"$PYTHON" stock_screener.py --category value --min-roce 15 --max-pe 25
"$PYTHON" stock_screener.py --category sectors --min-sector-companies 3
```

Categories:

- `penny`: Screener.in penny-stock candidates under the price cap.
- `growth`: candidates checked for consistent five-year sales and profit growth.
- `value`: candidates filtered by P/E, ROCE, and debt/equity.
- `sectors`: ranks industries using the median five-year sales and profit CAGRs of qualifying growth candidates.

The default minimum market capitalization is ₹500 crore. The default profile-check limit is 50 companies per run; increase it with `--max-company-checks`. Use `--limit` to change how many results are displayed. `--check-ssl` checks HTTPS connectivity without fetching a stock screen:

```bash
"$PYTHON" stock_screener.py --check-ssl
```

For normal screening runs, timestamped CSV and HTML reports are saved under `reports/`. Choose another folder with `--output-dir`:

```bash
"$PYTHON" stock_screener.py --category growth --limit 10 --output-dir my_reports
```

The `sectors` category exports industry-level rankings; the other categories export company-level results. The `--check-ssl` connectivity check does not create reports.

## 2. `moneycontrol_analysis.py`

Search Moneycontrol by company name:

```bash
"$PYTHON" moneycontrol_analysis.py "Motisons Jewel"
```

If the search is ambiguous, the script displays matching companies and their quote-page URLs. Retry with a more specific company name.

Successful company analysis saves timestamped CSV and HTML reports under `reports/`. Use `--output-dir` to change the destination:

```bash
"$PYTHON" moneycontrol_analysis.py "Motisons Jewel" --output-dir my_reports
```

Check whether the public watchlist page can be reached:

```bash
"$PYTHON" moneycontrol_analysis.py --check-access
```

This only checks page accessibility. A reachable page does not mean private watchlist holdings are available.
Access checks are diagnostic and do not create reports.

To rank metrics from a local CSV:

```bash
"$PYTHON" moneycontrol_analysis.py --input-csv company_metrics.csv --limit 10
```

The CSV must include these headers:

```text
symbol,name,market_cap_crore,pe,roce,debt_to_equity,sales_consistent_5y,profit_consistent_5y,sales_cagr_5y,profit_cagr_5y
```

The CSV mode prints a heuristic score out of five and saves timestamped CSV and HTML reports under `reports/` (or the directory specified with `--output-dir`). The reports include all input rows after ranking; `--limit` controls the number printed in the terminal. The combined analyzer's report CSV uses some different header names, so it is not directly compatible with this mode without adjusting the headers.

## 3. `combined_stock_analyzer.py`

### Screen one or more industries

```bash
"$PYTHON" combined_stock_analyzer.py --sector textile consumer --limit 10
"$PYTHON" combined_stock_analyzer.py --sector "Paints" "Auto Parts" --limit 5
```

This mode checks Screener.in growth candidates, matches the requested industries, then attempts Moneycontrol analysis. `--limit` is the maximum number of companies per industry. By default, it requires market capitalization of at least ₹500 crore and checks up to 50 Screener company profiles; adjust these with `--min-market-cap` and `--max-company-checks`.

### Analyze company names directly

Pass one or more names as arguments:

```bash
"$PYTHON" combined_stock_analyzer.py --companies "Kansai Nerolac Paints" "Asian Paints"
```

Or load names from one or more files:

```bash
"$PYTHON" combined_stock_analyzer.py --companies-file companies.csv
"$PYTHON" combined_stock_analyzer.py --companies-file companies.txt
"$PYTHON" combined_stock_analyzer.py --companies-file companies.xlsx
```

Supported file types are `.csv`, `.txt`, `.xlsx`, and `.xlsm`. CSV and Excel files may have a recognized company-name header; otherwise, the first column is used. Text files use one company name per line. Blank lines and lines beginning with `#` are ignored. Duplicate names are removed. Direct-company mode can combine `--companies` and `--companies-file`, but it cannot be combined with `--sector`.

### Reports and options

Both modes write CSV and HTML reports into `reports/` by default. Change the destination with `--output-dir`:

```bash
"$PYTHON" combined_stock_analyzer.py --companies "Asian Paints" --output-dir my_reports
```

`--moneycontrol-delay` controls the wait between Moneycontrol company lookups (default: 2 seconds). To see all available arguments:

```bash
"$PYTHON" combined_stock_analyzer.py --help
```

The HTML report displays missing or unavailable values as `N/A`. Screener profile status and error columns indicate when a company profile could not be resolved or fetched. Some values may not be published by the source.

## General notes

- Verify current prices, financial statements, and risks from company filings before making investment decisions.
- Historical growth and screening scores are not forecasts or buy/sell recommendations.
- Use `--help` on any script for its current command-line options.
