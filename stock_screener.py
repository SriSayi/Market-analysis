#!/usr/bin/env python3
"""Screen public Screener.in lists for penny, growth, value, and sector candidates."""

from __future__ import annotations

import argparse
import csv
import html
import importlib
import importlib.util
import json
import os
import re
import ssl
import statistics
import sys
import time
from datetime import datetime
from html.parser import HTMLParser
from pathlib import Path
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

ca_bundle = os.environ.get("SCREENER_CA_BUNDLE") or os.environ.get("SSL_CERT_FILE")
if ca_bundle:
    HTTPS_CONTEXT = ssl.create_default_context(cafile=ca_bundle)
else:
    try:
        truststore_module = importlib.import_module("truststore")
    except ModuleNotFoundError as error:
        if error.name != "truststore":
            raise
        try:
            certifi_module = importlib.import_module("certifi")
        except ModuleNotFoundError as certifi_error:
            if certifi_error.name != "certifi":
                raise
            HTTPS_CONTEXT = ssl.create_default_context()
        else:
            certifi_where = getattr(certifi_module, "where", None)
            if not callable(certifi_where):
                raise RuntimeError("The installed certifi package does not provide its CA bundle path.")
            HTTPS_CONTEXT = ssl.create_default_context(cafile=certifi_where())
    else:
        truststore_context = getattr(truststore_module, "SSLContext", None)
        if not callable(truststore_context):
            raise RuntimeError("The installed truststore package does not provide SSLContext.")
        HTTPS_CONTEXT = truststore_context(ssl.PROTOCOL_TLS_CLIENT)


BASE_URL = "https://www.screener.in"
USER_AGENT = "StockResearchScreen/1.0 (public pages; respectful access)"
REQUEST_DELAY_SECONDS = 5.0
SCREEN_PAGE_DELAY_SECONDS = 0.5
COMPANY_CACHE_TTL_SECONDS = 24 * 60 * 60
PROFILE_CACHE_VERSION = 2
CACHE_DIR = (
    Path.home() / "Library" / "Caches" / "stock_screener"
    if sys.platform == "darwin"
    else Path.home() / ".cache" / "stock_screener"
)
COMPANY_CACHE_PATH = CACHE_DIR / "company_data.json"
MIN_MARKET_CAP_CRORE = 500.0
SCREEN_PATHS = {
    "penny": "/screens/457197/best-penny-stocks/",
    "growth": "/screens/541146/growth-stocks-for-next-5-years/",
    "value": "/screens/319814/fundamentally-strong-undervalued-stocks/",
}
CATEGORY_LABELS = {
    "penny": "Penny stocks",
    "growth": "Consistent 5-year growth",
    "value": "Undervalued growth candidates",
    "sectors": "Sector growth ranking",
}
STOCK_REPORT_COLUMNS = (
    "rank",
    "name",
    "industry",
    "price",
    "market_cap_crore",
    "sales_cagr_5y_percent",
    "profit_cagr_5y_percent",
    "pe",
    "roce_percent",
    "debt_to_equity",
    "sales_consistent_5y",
    "profit_consistent_5y",
    "company_url",
)
SECTOR_REPORT_COLUMNS = (
    "rank",
    "industry",
    "companies",
    "median_sales_cagr_5y_percent",
    "median_profit_cagr_5y_percent",
    "ranking_basis",
)


class StockListParser(HTMLParser):
    """Read stock rows from a public Screener.in list page."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.rows: list[list[str]] = []
        self._row: list[str] | None = None
        self._cell: list[str] | None = None
        self._company_path: str | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attributes = dict(attrs)
        if tag == "tr" and "data-row-company-id" in attributes:
            self._row = []
        elif tag == "td" and self._row is not None:
            self._cell = []
        elif tag == "a" and self._row is not None and len(self._row) == 1:
            self._company_path = attributes.get("href")

    def handle_data(self, data: str) -> None:
        if self._cell is not None:
            self._cell.append(data)

    def handle_endtag(self, tag: str) -> None:
        if tag == "td" and self._cell is not None and self._row is not None:
            text = " ".join(" ".join(self._cell).split())
            if len(self._row) == 1 and self._company_path:
                text = f"{text}\t{self._company_path}"
            self._row.append(text)
            self._cell = None
            self._company_path = None
        elif tag == "tr" and self._row is not None:
            if self._row:
                self.rows.append(self._row)
            self._row = None


class CompanyDataParser(HTMLParser):
    """Read company ratios, annual sales/profit values, and broad industry."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.years: list[int] = []
        self.financials: dict[str, dict[int, float]] = {}
        self.balance_sheet_dates: list[str] = []
        self.balance_sheet: dict[str, dict[str, float]] = {}
        self.ratios: dict[str, float] = {}
        self.sector = ""
        self._in_top_ratios = False
        self._ratio_row: dict[str, str] | None = None
        self._ratio_capture_field = ""
        self._ratio_capture_depth = 0
        self._ratio_capture_parts: list[str] = []
        self._in_profit_loss = False
        self._in_balance_sheet = False
        self._row: list[str] | None = None
        self._cell: list[str] | None = None
        self._sector_capture = False
        self._sector_text: list[str] = []
        self._sector_priority = 0
        self._current_sector_priority = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attributes = dict(attrs)
        if tag == "ul" and attributes.get("id") == "top-ratios":
            self._in_top_ratios = True
        elif self._in_top_ratios and tag == "li":
            self._ratio_row = {}
        elif self._in_top_ratios and tag == "span" and self._ratio_row is not None:
            classes = set((attributes.get("class") or "").split())
            if self._ratio_capture_depth:
                self._ratio_capture_depth += 1
            elif "name" in classes:
                self._ratio_capture_field = "name"
                self._ratio_capture_depth = 1
                self._ratio_capture_parts = []
            elif "value" in classes:
                self._ratio_capture_field = "value"
                self._ratio_capture_depth = 1
                self._ratio_capture_parts = []

        if tag == "section" and attributes.get("id") == "profit-loss":
            self._in_profit_loss = True
        elif tag == "section" and attributes.get("id") == "balance-sheet":
            self._in_balance_sheet = True
        elif tag == "a" and attributes.get("title") in {"Broad Industry", "Industry"}:
            self._sector_capture = True
            self._sector_text = []
            if attributes.get("title") == "Broad Industry":
                self._current_sector_priority = 2
            else:
                self._current_sector_priority = 1
        elif (self._in_profit_loss or self._in_balance_sheet) and tag == "th":
            date_key = attributes.get("data-date-key", "")
            if self._in_profit_loss:
                match = re.fullmatch(r"(\d{4})-03-31", date_key)
                if match:
                    year = int(match.group(1))
                    if year not in self.years:
                        self.years.append(year)
            elif re.fullmatch(r"\d{4}-\d{2}-\d{2}", date_key):
                if date_key not in self.balance_sheet_dates:
                    self.balance_sheet_dates.append(date_key)
        elif (self._in_profit_loss or self._in_balance_sheet) and tag == "tr":
            self._row = []
        elif (
            (self._in_profit_loss or self._in_balance_sheet)
            and tag == "td"
            and self._row is not None
        ):
            self._cell = []

    def handle_data(self, data: str) -> None:
        if self._ratio_capture_depth:
            self._ratio_capture_parts.append(data)
        if self._sector_capture:
            self._sector_text.append(data)
        if self._cell is not None:
            self._cell.append(data)

    def handle_endtag(self, tag: str) -> None:
        if tag == "span" and self._ratio_capture_depth:
            self._ratio_capture_depth -= 1
            if not self._ratio_capture_depth and self._ratio_row is not None:
                self._ratio_row[self._ratio_capture_field] = " ".join(
                    " ".join(self._ratio_capture_parts).split()
                )
                self._ratio_capture_field = ""
                self._ratio_capture_parts = []
        elif tag == "li" and self._ratio_row is not None:
            self._save_ratio_row(self._ratio_row)
            self._ratio_row = None
        elif tag == "ul" and self._in_top_ratios:
            self._in_top_ratios = False

        if tag == "a" and self._sector_capture:
            sector = " ".join(" ".join(self._sector_text).split())
            if sector and self._current_sector_priority > self._sector_priority:
                self.sector = sector
                self._sector_priority = self._current_sector_priority
            self._sector_capture = False
        elif tag == "td" and self._cell is not None and self._row is not None:
            self._row.append(" ".join(" ".join(self._cell).split()))
            self._cell = None
        elif tag == "tr" and self._row is not None:
            if self._in_profit_loss:
                self._save_financial_row(self._row)
            elif self._in_balance_sheet:
                self._save_balance_sheet_row(self._row)
            self._row = None
        elif tag == "section" and self._in_profit_loss:
            self._in_profit_loss = False
        elif tag == "section" and self._in_balance_sheet:
            self._in_balance_sheet = False

    def _save_financial_row(self, cells: list[str]) -> None:
        if len(cells) < 2:
            return
        label = re.sub(r"\s*\+\s*$", "", cells[0]).strip()
        if label not in {"Sales", "Net Profit"}:
            return
        values: dict[int, float] = {}
        for year, raw_value in zip(self.years, cells[1:]):
            parsed = parse_number(raw_value)
            if parsed is not None:
                values[year] = parsed
        self.financials[label] = values

    def _save_balance_sheet_row(self, cells: list[str]) -> None:
        if len(cells) < 2:
            return
        label = re.sub(r"\s*\+\s*$", "", cells[0]).strip()
        if label not in {"Equity Capital", "Reserves", "Borrowings"}:
            return
        values: dict[str, float] = {}
        for date_key, raw_value in zip(self.balance_sheet_dates, cells[1:]):
            parsed = parse_number(raw_value)
            if parsed is not None:
                values[date_key] = parsed
        self.balance_sheet[label] = values

    def derived_debt_to_equity(self) -> float | None:
        borrowings = self.balance_sheet.get("Borrowings", {})
        equity_capital = self.balance_sheet.get("Equity Capital", {})
        reserves = self.balance_sheet.get("Reserves", {})
        common_dates = borrowings.keys() & equity_capital.keys() & reserves.keys()
        if not common_dates:
            return None
        latest_date = max(common_dates)
        total_equity = equity_capital[latest_date] + reserves[latest_date]
        if total_equity <= 0:
            return None
        return borrowings[latest_date] / total_equity

    def _save_ratio_row(self, row: dict[str, str]) -> None:
        label = re.sub(r"[^a-z0-9]+", " ", row.get("name", "").casefold()).strip()
        ratio_key = {
            "market cap": "market_cap",
            "current price": "price",
            "stock p e": "pe",
            "roce": "roce",
            "debt to equity": "debt_to_equity",
            "debt equity": "debt_to_equity",
        }.get(label)
        if not ratio_key:
            return
        match = re.search(r"[-+]?\d[\d,]*(?:\.\d+)?", row.get("value", ""))
        parsed = parse_number(match.group(0)) if match else None
        if parsed is not None:
            self.ratios[ratio_key] = parsed


class ShareholdingParser(HTMLParser):
    """Read the latest two quarters of promoter and institutional holdings."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.periods: list[str] = []
        self.holdings: dict[str, dict[str, float]] = {}
        self._quarterly_depth = 0
        self._row_key = ""
        self._row_cells: list[str] | None = None
        self._cell: list[str] | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attributes = dict(attrs)
        if tag == "div" and attributes.get("id") == "quarterly-shp":
            self._quarterly_depth = 1
            return
        if not self._quarterly_depth:
            return
        if tag == "div":
            self._quarterly_depth += 1
        elif tag == "th":
            date_key = attributes.get("data-date-key")
            if date_key:
                self.periods.append(date_key)
        elif tag == "tr":
            self._row_key = ""
            self._row_cells = []
        elif tag == "button" and self._row_cells is not None:
            onclick = attributes.get("onclick") or ""
            match = re.search(
                r"showShareholders\(['\"]([^'\"]+)['\"],\s*['\"]quarterly['\"]",
                onclick,
            )
            if match:
                self._row_key = match.group(1)
        elif tag == "td" and self._row_cells is not None:
            self._cell = []

    def handle_data(self, data: str) -> None:
        if self._cell is not None:
            self._cell.append(data)

    def handle_endtag(self, tag: str) -> None:
        if tag == "td" and self._cell is not None and self._row_cells is not None:
            self._row_cells.append(" ".join(" ".join(self._cell).split()))
            self._cell = None
        elif tag == "tr" and self._row_cells is not None:
            if self._row_key in {
                "promoters",
                "foreign_institutions",
                "domestic_institutions",
            }:
                values = [
                    parsed
                    for cell in self._row_cells[1:]
                    if (parsed := parse_number(cell)) is not None
                ]
                if len(values) == len(self.periods):
                    self.holdings[self._row_key] = dict(zip(self.periods, values))
            self._row_key = ""
            self._row_cells = None
        elif tag == "div" and self._quarterly_depth:
            self._quarterly_depth -= 1

    def latest_comparison(self) -> dict[str, Any]:
        periods = sorted(set(self.periods))
        previous = periods[-2] if len(periods) >= 2 else None
        latest = periods[-1] if periods else None
        result: dict[str, Any] = {
            "previous_quarter": previous,
            "latest_quarter": latest,
        }
        for source_key, output_key in (
            ("promoters", "promoter"),
            ("foreign_institutions", "fii"),
            ("domestic_institutions", "dii"),
        ):
            values = self.holdings.get(source_key, {})
            result[f"{output_key}_previous_pct"] = values.get(previous) if previous else None
            result[f"{output_key}_latest_pct"] = values.get(latest) if latest else None
        return result


def parse_number(value: str) -> float | None:
    cleaned = value.strip().replace(",", "").replace("%", "")
    if not cleaned or cleaned in {"-", "—", "–", "NA", "N/A"}:
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def fetch_html(url: str) -> str:
    request = Request(url, headers={"User-Agent": USER_AGENT})
    for attempt in range(2):
        try:
            with urlopen(request, timeout=25, context=HTTPS_CONTEXT) as response:
                final_url = response.geturl()
                if response.status != 200:
                    raise RuntimeError(f"Screener.in returned HTTP {response.status} for {url}")
                if "/register/" in final_url or "/login/" in final_url:
                    raise RuntimeError(
                        "Screener.in requires sign-in for that page. This script uses public screens only."
                    )
                return response.read().decode("utf-8", errors="replace")
        except HTTPError as error:
            if error.code == 429:
                retry_after = error.headers.get("Retry-After", "")
                if attempt == 0:
                    try:
                        wait_seconds = float(retry_after) if retry_after else 5.0
                    except ValueError:
                        wait_seconds = 31.0
                    if wait_seconds <= 30:
                        time.sleep(max(REQUEST_DELAY_SECONDS, wait_seconds))
                        continue
                wait_message = f"; Retry-After: {retry_after}" if retry_after else ""
                raise RuntimeError(
                    f"Screener.in rate-limited the request (HTTP 429) for {url}{wait_message}. "
                    f"Wait before trying again; successful company profiles are cached at "
                    f"{COMPANY_CACHE_PATH} for 24 hours."
                ) from error
            raise RuntimeError(f"Screener.in returned HTTP {error.code} for {url}") from error
        except URLError as error:
            if isinstance(error.reason, ssl.SSLCertVerificationError):
                raise RuntimeError(
                    "TLS certificate verification failed. Install or refresh the CA certificates "
                    "for this Python interpreter, or set SCREENER_CA_BUNDLE to a trusted PEM "
                    "CA bundle. On macOS, python.org Python installs include an "
                    "'Install Certificates.command'."
                ) from error
            raise RuntimeError(f"Could not reach Screener.in: {error.reason}") from error
    raise RuntimeError(f"Screener.in remained unavailable for {url}")


def check_ssl() -> int:
    print(f"Script: {__file__}")
    print(f"Python: {sys.executable}")
    print(f"SCREENER_CA_BUNDLE: {os.environ.get('SCREENER_CA_BUNDLE') or '(unset)'}")
    print(f"SSL_CERT_FILE: {os.environ.get('SSL_CERT_FILE') or '(unset)'}")
    contexts = [("script", HTTPS_CONTEXT), ("Python default", ssl.create_default_context())]

    if importlib.util.find_spec("certifi"):
        certifi_module = importlib.import_module("certifi")
        certifi_where = getattr(certifi_module, "where", None)
        if callable(certifi_where):
            print(f"certifi bundle: {certifi_where()}")
            contexts.append(("certifi", ssl.create_default_context(cafile=certifi_where())))
    else:
        print("certifi: not installed")

    if importlib.util.find_spec("truststore"):
        truststore_module = importlib.import_module("truststore")
        truststore_context = getattr(truststore_module, "SSLContext", None)
        if callable(truststore_context):
            contexts.append(
                ("truststore", truststore_context(ssl.PROTOCOL_TLS_CLIENT))
            )
    else:
        print("truststore: not installed")

    request = Request("https://www.screener.in/", headers={"User-Agent": USER_AGENT})
    for name, context in contexts:
        try:
            with urlopen(request, timeout=15, context=context) as response:
                print(f"{name}: HTTP {response.status}")
        except OSError as error:
            print(f"{name}: {type(error).__name__}: {error}")
    return 0


def fetch_screen(path: str) -> list[dict[str, Any]]:
    first_url = BASE_URL + path
    first_html = fetch_html(first_url)
    match = re.search(r"Showing page \d+ of (\d+)", first_html)
    page_count = int(match.group(1)) if match else 1
    html_pages = [first_html]
    for page in range(2, page_count + 1):
        time.sleep(SCREEN_PAGE_DELAY_SECONDS)
        html_pages.append(fetch_html(f"{first_url}?{urlencode({'page': page})}"))

    stocks: dict[str, dict[str, Any]] = {}
    for html in html_pages:
        page_parser = StockListParser()
        page_parser.feed(html)
        for row in page_parser.rows:
            if len(row) < 11:
                continue
            company_parts = row[1].split("\t", 1)
            if len(company_parts) != 2:
                continue
            path_part = company_parts[1]
            stocks[path_part] = {
                "name": company_parts[0],
                "path": path_part,
                "url": BASE_URL + path_part,
                "price": parse_number(row[2]),
                "pe": parse_number(row[3]),
                "market_cap": parse_number(row[4]),
                "roce": parse_number(row[10]),
                "debt_to_equity": parse_number(row[13]) if len(row) > 13 else None,
            }
    return list(stocks.values())


def search_company_profiles(company_name: str) -> list[dict[str, str]]:
    search_url = f"{BASE_URL}/api/company/search/?{urlencode({'q': company_name})}"
    payload = fetch_html(search_url)
    try:
        results = json.loads(payload)
    except json.JSONDecodeError as error:
        raise RuntimeError("Screener.in returned an unreadable company-search response.") from error
    if not isinstance(results, list):
        raise RuntimeError("Screener.in returned an unexpected company-search response.")

    companies = []
    for result in results:
        if not isinstance(result, dict):
            continue
        name = str(result.get("name") or "").strip()
        path = str(result.get("url") or "").strip()
        if name and path.startswith("/company/") and not path.startswith("//"):
            companies.append(
                {
                    "name": name,
                    "path": path,
                    "url": BASE_URL + path,
                }
            )
    return companies


def latest_five_year_growth(values_by_year: dict[int, float]) -> tuple[bool, float | None]:
    years = sorted(values_by_year)
    if len(years) < 6:
        return False, None
    years = years[-6:]
    values = [values_by_year[year] for year in years]
    if any(later != earlier + 1 for earlier, later in zip(years, years[1:])):
        return False, None
    if values[0] <= 0 or values[-1] <= 0:
        return False, None
    consistent = all(later > earlier for earlier, later in zip(values, values[1:]))
    cagr = ((values[-1] / values[0]) ** (1 / 5) - 1) * 100
    return consistent, cagr


def read_company_cache() -> dict[str, dict[str, Any]]:
    if not COMPANY_CACHE_PATH.exists():
        return {}
    try:
        contents = COMPANY_CACHE_PATH.read_text(encoding="utf-8")
        cache = json.loads(contents)
    except (OSError, json.JSONDecodeError) as error:
        raise RuntimeError(f"Could not read company cache {COMPANY_CACHE_PATH}: {error}") from error
    if not isinstance(cache, dict) or any(
        not isinstance(path, str) or not isinstance(entry, dict)
        for path, entry in cache.items()
    ):
        raise RuntimeError(f"Company cache has an unexpected format: {COMPANY_CACHE_PATH}")
    return cache


def write_company_cache(cache: dict[str, dict[str, Any]]) -> None:
    temporary_path = COMPANY_CACHE_PATH.with_suffix(".tmp")
    try:
        CACHE_DIR.mkdir(parents=True, exist_ok=True)
        temporary_path.write_text(json.dumps(cache), encoding="utf-8")
        temporary_path.replace(COMPANY_CACHE_PATH)
    except OSError as error:
        raise RuntimeError(f"Could not save company cache {COMPANY_CACHE_PATH}: {error}") from error


def load_company_data(
    stock: dict[str, Any],
    cache: dict[str, dict[str, Any]],
    force_refresh: bool = False,
) -> tuple[dict[str, Any], bool]:
    entry = cache.get(stock["path"])
    if entry is not None and not force_refresh:
        fetched_at = entry.get("fetched_at")
        cached_data = entry.get("data")
        if (
            isinstance(fetched_at, (int, float))
            and time.time() - fetched_at <= COMPANY_CACHE_TTL_SECONDS
            and isinstance(cached_data, dict)
            and cached_data.get("profile_parser_version") == PROFILE_CACHE_VERSION
        ):
            return {**stock, **cached_data}, True

    time.sleep(REQUEST_DELAY_SECONDS)
    page_html = fetch_html(stock["url"])
    parser = CompanyDataParser()
    parser.feed(page_html)
    shareholding_parser = ShareholdingParser()
    shareholding_parser.feed(page_html)
    sales_consistent, sales_cagr = latest_five_year_growth(
        parser.financials.get("Sales", {})
    )
    profit_consistent, profit_cagr = latest_five_year_growth(
        parser.financials.get("Net Profit", {})
    )
    debt_to_equity = parser.ratios.get(
        "debt_to_equity", stock.get("debt_to_equity")
    )
    if debt_to_equity is None:
        debt_to_equity = parser.derived_debt_to_equity()
    company_data = {
        **stock,
        **{
            key: parser.ratios.get(key, stock.get(key))
            for key in ("price", "market_cap", "pe", "roce")
        },
        "debt_to_equity": debt_to_equity,
        "sector": parser.sector or "Unknown",
        "sales_consistent": sales_consistent,
        "sales_cagr": sales_cagr,
        "profit_consistent": profit_consistent,
        "profit_cagr": profit_cagr,
        "profile_metrics_parsed": True,
        "profile_parser_version": PROFILE_CACHE_VERSION,
        "shareholding": shareholding_parser.latest_comparison(),
    }
    cache[stock["path"]] = {
        "fetched_at": time.time(),
        "data": {
            key: company_data[key]
            for key in (
                "sector",
                "sales_consistent",
                "sales_cagr",
                "profit_consistent",
                "profit_cagr",
                "price",
                "market_cap",
                "pe",
                "roce",
                "debt_to_equity",
                "profile_metrics_parsed",
                "profile_parser_version",
                "shareholding",
            )
        },
    }
    write_company_cache(cache)
    return company_data, False


def load_candidate_profiles(
    candidates: list[dict[str, Any]], limit: int
) -> list[dict[str, Any]]:
    cache = read_company_cache()
    results = []
    cache_hits = 0
    selected = candidates[:limit]
    for index, stock in enumerate(selected, start=1):
        company_data, from_cache = load_company_data(stock, cache)
        results.append(company_data)
        cache_hits += from_cache
        if not from_cache:
            print(f"Fetched profile {index}/{len(selected)}: {stock['name']}")
    if cache_hits:
        print(f"Reused {cache_hits} company profiles from the 24-hour cache.")
    return results


def report_display_value(value: Any) -> str:
    if value is None or value == "":
        return "N/A"
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, float):
        return f"{value:.2f}"
    return str(value)


def write_reports(
    rows: list[dict[str, Any]],
    columns: tuple[str, ...],
    category: str,
    title: str,
    output_dir: Path,
) -> tuple[Path, Path]:
    timestamp = datetime.now().astimezone().strftime("%Y%m%d_%H%M%S")
    filename = f"screener_{category}_{timestamp}"
    csv_path = output_dir / f"{filename}.csv"
    html_path = output_dir / f"{filename}.html"
    try:
        output_dir.mkdir(parents=True, exist_ok=True)
        with csv_path.open("w", encoding="utf-8-sig", newline="") as file:
            writer = csv.DictWriter(file, fieldnames=columns)
            writer.writeheader()
            writer.writerows(rows)

        headers = "".join(
            f"<th>{html.escape(column.replace('_', ' ').title())}</th>"
            for column in columns
        )
        table_rows = "".join(
            "<tr>"
            + "".join(
                f"<td>{html.escape(report_display_value(row.get(column)))}</td>"
                for column in columns
            )
            + "</tr>"
            for row in rows
        )
        empty_note = (
            '<p class="note">No qualifying results were found for these filters.</p>'
            if not rows
            else ""
        )
        report_html = f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{html.escape(title)}</title>
  <style>
    body {{ font: 14px system-ui, sans-serif; margin: 24px; color: #202124; }}
    .table-wrap {{ overflow-x: auto; }}
    table {{ border-collapse: collapse; min-width: 900px; }}
    th, td {{ border: 1px solid #d5d9de; padding: 7px; text-align: left; }}
    th {{ background: #edf2f7; }}
    tr:nth-child(even) {{ background: #f8fafc; }}
    .note {{ max-width: 900px; line-height: 1.5; }}
  </style>
</head>
<body>
  <h1>{html.escape(title)}</h1>
  <p class="note">Historical screening results are not forecasts or investment recommendations.</p>
  {empty_note}
  <div class="table-wrap">
    <table><thead><tr>{headers}</tr></thead><tbody>{table_rows}</tbody></table>
  </div>
</body>
</html>
"""
        html_path.write_text(report_html, encoding="utf-8")
    except OSError as error:
        raise RuntimeError(f"Could not write reports under {output_dir}: {error}") from error
    return csv_path, html_path


def has_minimum_market_cap(stock: dict[str, Any], minimum: float) -> bool:
    value = stock["market_cap"]
    return value is not None and value >= minimum


def select_candidates(
    category: str,
    stocks: list[dict[str, Any]],
    args: argparse.Namespace,
) -> list[dict[str, Any]]:
    candidates: list[dict[str, Any]] = []
    for stock in stocks:
        if not has_minimum_market_cap(stock, args.min_market_cap):
            continue
        if category == "penny":
            if stock["price"] is None or stock["price"] >= args.penny_price_cap:
                continue
        elif category == "value":
            if stock["pe"] is None or stock["pe"] > args.max_pe:
                continue
            if stock["roce"] is None or stock["roce"] < args.min_roce:
                continue
            if (
                stock["debt_to_equity"] is None
                or stock["debt_to_equity"] > args.max_debt_to_equity
            ):
                continue
        candidates.append(stock)
    return candidates


def print_stock_list(
    category: str,
    stocks: list[dict[str, Any]],
    args: argparse.Namespace,
) -> list[dict[str, Any]]:
    candidates = select_candidates(category, stocks, args)
    if not candidates:
        print("No candidates meet the initial price/market-cap/valuation filters.")
        return []

    profile_candidates = candidates[: args.max_company_checks]
    if len(profile_candidates) < len(candidates):
        print(
            f"Checking the first {len(profile_candidates)} of {len(candidates)} candidates "
            "(ordered as Screener.in lists them). Raise --max-company-checks to scan more."
        )
    else:
        print(f"Checking annual reports for {len(profile_candidates)} candidates...")
    qualified = load_candidate_profiles(profile_candidates, len(profile_candidates))
    qualified = [
        stock
        for stock in qualified
        if stock["sales_consistent"] and stock["profit_consistent"]
    ]
    qualified.sort(
        key=lambda stock: min(stock["sales_cagr"], stock["profit_cagr"]),
        reverse=True,
    )
    qualified = qualified[: args.limit]

    if not qualified:
        print("No candidates had five consecutive annual increases in both sales and net profit.")
        return []

    print(
        f"\n{CATEGORY_LABELS[category]} "
        f"({len(qualified)} shown; market cap >= Rs. {args.min_market_cap:g} Cr)"
    )
    print(
        f"{'Company':27} {'Price':>10} {'MCap Cr':>12} "
        f"{'Sales CAGR':>12} {'Profit CAGR':>13} {'P/E':>8}"
    )
    for stock in qualified:
        price_text = f"{stock['price']:10,.2f}" if stock["price"] is not None else f"{'N/A':>10}"
        pe_text = f"{stock['pe']:8.1f}" if stock["pe"] is not None else f"{'N/A':>8}"
        print(
            f"{stock['name'][:27]:27} "
            f"{price_text} "
            f"{stock['market_cap']:12,.0f} "
            f"{stock['sales_cagr']:11.1f}% "
            f"{stock['profit_cagr']:12.1f}% "
            f"{pe_text}"
        )
        print(f"  {stock['url']}")
    return [
        {
            "rank": rank,
            "name": stock["name"],
            "industry": stock.get("sector"),
            "price": stock.get("price"),
            "market_cap_crore": stock.get("market_cap"),
            "sales_cagr_5y_percent": stock.get("sales_cagr"),
            "profit_cagr_5y_percent": stock.get("profit_cagr"),
            "pe": stock.get("pe"),
            "roce_percent": stock.get("roce"),
            "debt_to_equity": stock.get("debt_to_equity"),
            "sales_consistent_5y": stock.get("sales_consistent"),
            "profit_consistent_5y": stock.get("profit_consistent"),
            "company_url": stock.get("url"),
        }
        for rank, stock in enumerate(qualified, start=1)
    ]


def print_sector_ranking(
    stocks: list[dict[str, Any]], args: argparse.Namespace
) -> list[dict[str, Any]]:
    candidates = select_candidates("growth", stocks, args)
    if not candidates:
        print("No growth-screen stocks met the market-cap filter.")
        return []
    profile_candidates = candidates[: args.max_company_checks]
    if len(profile_candidates) < len(candidates):
        print(
            f"Checking the first {len(profile_candidates)} of {len(candidates)} candidates "
            "(ordered as Screener.in lists them). Raise --max-company-checks to scan more."
        )
    else:
        print(f"Checking annual reports for {len(profile_candidates)} candidates...")
    checked = load_candidate_profiles(profile_candidates, len(profile_candidates))
    qualified = [
        stock for stock in checked if stock["sales_consistent"] and stock["profit_consistent"]
    ]
    sectors: dict[str, list[dict[str, Any]]] = {}
    for stock in qualified:
        sectors.setdefault(stock["sector"], []).append(stock)
    ranking = []
    for sector, members in sectors.items():
        if len(members) < args.min_sector_companies:
            continue
        median_sales = statistics.median(stock["sales_cagr"] for stock in members)
        median_profit = statistics.median(stock["profit_cagr"] for stock in members)
        ranking.append((sector, len(members), median_sales, median_profit))
    ranking.sort(key=lambda item: min(item[2], item[3]), reverse=True)

    print(
        "\nSector candidates (ranked by the lower of median 5-year sales/profit CAGR; "
        "historical data, not a forecast):"
    )
    if not ranking:
        print(
            "No sector met the minimum company count "
            f"({args.min_sector_companies}). Try --min-sector-companies 1."
        )
        return []
    print(f"\n{'Broad industry':30} {'Companies':>10} {'Sales CAGR':>12} {'Profit CAGR':>13}")
    selected_ranking = ranking[: args.limit]
    for sector, count, sales_cagr, profit_cagr in selected_ranking:
        print(f"{sector[:30]:30} {count:10d} {sales_cagr:11.1f}% {profit_cagr:12.1f}%")
    return [
        {
            "rank": rank,
            "industry": sector,
            "companies": count,
            "median_sales_cagr_5y_percent": sales_cagr,
            "median_profit_cagr_5y_percent": profit_cagr,
            "ranking_basis": "Lower of median 5-year sales/profit CAGR",
        }
        for rank, (sector, count, sales_cagr, profit_cagr) in enumerate(
            selected_ranking, start=1
        )
    ]


def main() -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Screen public Screener.in stock lists. Use --category to choose "
            "penny, growth, value, or sector candidates."
        )
    )
    parser.add_argument(
        "--category",
        choices=("penny", "growth", "value", "sectors"),
        help="Category to fetch: penny, growth, value, or sectors",
    )
    parser.add_argument(
        "--check-ssl",
        action="store_true",
        help="Test HTTPS access using the available certificate stores",
    )
    parser.add_argument(
        "--penny-price-cap",
        type=float,
        default=50.0,
        help="Maximum share price in rupees for penny stocks (default: 50)",
    )
    parser.add_argument(
        "--min-market-cap",
        type=float,
        default=MIN_MARKET_CAP_CRORE,
        help="Minimum market cap in Rs. Cr (default: 500)",
    )
    parser.add_argument(
        "--max-pe",
        type=float,
        default=25.0,
        help="Maximum P/E for the value category (default: 25)",
    )
    parser.add_argument(
        "--min-roce",
        type=float,
        default=15.0,
        help="Minimum ROCE percent for the value category (default: 15)",
    )
    parser.add_argument(
        "--max-debt-to-equity",
        type=float,
        default=1.0,
        help="Maximum debt/equity ratio for the value category (default: 1)",
    )
    parser.add_argument(
        "--min-sector-companies",
        type=int,
        default=3,
        help="Minimum qualifying companies to rank an industry (default: 3)",
    )
    parser.add_argument(
        "--max-company-checks",
        type=int,
        default=50,
        help="Maximum annual-report pages to fetch per run (default: 50)",
    )
    parser.add_argument("--limit", type=int, default=20, help="Maximum results to display (default: 20)")
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("reports"),
        help="Directory for CSV and HTML output (default: reports)",
    )
    args = parser.parse_args()

    if args.check_ssl:
        return check_ssl()
    if args.category is None:
        parser.error("--category is required unless --check-ssl is used")

    if (
        args.penny_price_cap <= 0
        or args.min_market_cap < 0
        or args.limit < 1
        or args.max_company_checks < 1
        or args.max_debt_to_equity < 0
    ):
        parser.error(
            "price cap, limit, and --max-company-checks must be positive; "
            "market cap and debt/equity cannot be negative"
        )
    if args.min_sector_companies < 1:
        parser.error("--min-sector-companies must be at least 1")

    category = args.category
    source_category = "growth" if category == "sectors" else category
    source_path = SCREEN_PATHS[source_category]
    try:
        print(f"Fetching public Screener.in {CATEGORY_LABELS[category].lower()} screen...")
        stocks = fetch_screen(source_path)
        print(f"Access successful: read {len(stocks)} stocks from {BASE_URL + source_path}")
    except RuntimeError as error:
        print(f"Screening failed: {error}", file=sys.stderr)
        return 1

    if category == "sectors":
        rows = print_sector_ranking(stocks, args)
        columns = SECTOR_REPORT_COLUMNS
    else:
        rows = print_stock_list(category, stocks, args)
        columns = STOCK_REPORT_COLUMNS
    try:
        csv_path, html_path = write_reports(
            rows,
            columns,
            category,
            f"Screener.in {CATEGORY_LABELS[category]}",
            args.output_dir,
        )
    except RuntimeError as error:
        print(f"Report export failed: {error}", file=sys.stderr)
        return 1
    print(f"CSV report: {csv_path}")
    print(f"HTML report: {html_path}")

    print(
        "\nHistorical filters do not predict future returns. Review each company's "
        "financials and risks before making an investment decision."
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
