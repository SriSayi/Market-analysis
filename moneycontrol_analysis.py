#!/usr/bin/env python3
"""Analyze public Moneycontrol quote pages and optionally rank supplied CSV data."""

from __future__ import annotations

import argparse
import csv
import html
import json
import re
import sys
from datetime import datetime
from html.parser import HTMLParser
from pathlib import Path
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode, urlparse
from urllib.request import Request, urlopen

from stock_screener import HTTPS_CONTEXT


BASE_URL = "https://www.moneycontrol.com"
WATCHLIST_URL = "https://www.moneycontrol.com/watchlist/stocks"
SEARCH_URL = f"{BASE_URL}/mccode/common/autosuggestion_solr.php"
QUOTE_PATH_PREFIX = "/india/stockpricequote/"
USER_AGENT = "StockResearchAnalysis/1.0 (public-page check)"
REQUIRED_COLUMNS = {
    "symbol",
    "name",
    "market_cap_crore",
    "pe",
    "roce",
    "debt_to_equity",
    "sales_consistent_5y",
    "profit_consistent_5y",
    "sales_cagr_5y",
    "profit_cagr_5y",
}
COMPANY_REPORT_COLUMNS = (
    "company",
    "quote_url",
    "analysis_status",
    "insight_number",
    "insight",
)
CSV_REPORT_COLUMNS = (
    "rank",
    "symbol",
    "name",
    "market_cap_crore",
    "pe",
    "roce",
    "debt_to_equity",
    "sales_consistent_5y",
    "profit_consistent_5y",
    "sales_cagr_5y",
    "profit_cagr_5y",
    "score_out_of_5",
    "passed_checks",
)


def report_display_value(value: Any) -> str:
    if value is None or value == "":
        return "N/A"
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, float):
        return f"{value:.2f}"
    return str(value)


def report_slug(value: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", value.casefold()).strip("_")[:60] or "analysis"


def write_reports(
    rows: list[dict[str, Any]],
    columns: tuple[str, ...],
    file_stem: str,
    title: str,
    output_dir: Path,
) -> tuple[Path, Path]:
    timestamp = datetime.now().astimezone().strftime("%Y%m%d_%H%M%S")
    filename = f"moneycontrol_{file_stem}_{timestamp}"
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
            '<p class="note">No report rows were available.</p>' if not rows else ""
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
    table {{ border-collapse: collapse; min-width: 800px; }}
    th, td {{ border: 1px solid #d5d9de; padding: 7px; text-align: left; }}
    th {{ background: #edf2f7; }}
    tr:nth-child(even) {{ background: #f8fafc; }}
    .note {{ max-width: 900px; line-height: 1.5; }}
  </style>
</head>
<body>
  <h1>{html.escape(title)}</h1>
  <p class="note">Public Moneycontrol data and local CSV metrics are informational snapshots,
  not buy/sell recommendations. Verify source data before making decisions.</p>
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


class PublicQuoteTextParser(HTMLParser):
    """Extract readable text from a public quote page."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.text_parts: list[str] = []
        self._ignored_depth = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        _ = attrs
        if tag in {"script", "style", "noscript"}:
            self._ignored_depth += 1
        elif tag in {"br", "div", "li", "p", "td", "th", "tr"} and not self._ignored_depth:
            self.text_parts.append(" ")

    def handle_endtag(self, tag: str) -> None:
        if tag in {"script", "style", "noscript"} and self._ignored_depth:
            self._ignored_depth -= 1
        elif tag in {"br", "div", "li", "p", "td", "th", "tr"} and not self._ignored_depth:
            self.text_parts.append(" ")

    def handle_data(self, data: str) -> None:
        if not self._ignored_depth:
            self.text_parts.append(data)


def fetch_public_page(url: str) -> str:
    request = Request(
        url,
        headers={
            "Accept": "text/html,application/json;q=0.9,*/*;q=0.8",
            "Referer": f"{BASE_URL}/",
        },
    )
    with urlopen(request, timeout=25, context=HTTPS_CONTEXT) as response:
        return response.read().decode("utf-8", errors="replace")


def search_companies(company_name: str) -> list[dict[str, str]]:
    query = urlencode(
        {
            "classic": "true",
            "query": company_name,
            "type": "1",
            "format": "json",
        }
    )
    payload = fetch_public_page(f"{SEARCH_URL}?{query}")
    try:
        response_data = json.loads(payload)
    except json.JSONDecodeError as error:
        raise RuntimeError("Moneycontrol returned an unreadable company-search response.") from error
    if not isinstance(response_data, list):
        raise RuntimeError("Moneycontrol returned an unexpected company-search response.")

    matches = []
    seen_urls = set()
    for item in response_data:
        if not isinstance(item, dict):
            continue
        name = str(item.get("name") or item.get("stock_name") or "").strip()
        quote_url = str(item.get("link_src") or "").strip()
        parsed_url = urlparse(quote_url)
        if (
            not name
            or parsed_url.scheme != "https"
            or parsed_url.netloc != "www.moneycontrol.com"
            or not parsed_url.path.startswith(QUOTE_PATH_PREFIX)
            or quote_url in seen_urls
        ):
            continue
        seen_urls.add(quote_url)
        matches.append({"name": name, "url": quote_url})
    return matches


def normalize_company_name(name: str) -> str:
    return " ".join(re.findall(r"[a-z0-9]+", name.casefold()))


def company_name_prefix_match(query: str, candidate: str) -> bool:
    query_words = normalize_company_name(query).split()
    candidate_words = normalize_company_name(candidate).split()
    return bool(query_words) and len(query_words) <= len(candidate_words) and all(
        candidate_word.startswith(query_word)
        for query_word, candidate_word in zip(query_words, candidate_words)
    )


def choose_company(
    company_name: str, matches: list[dict[str, str]]
) -> tuple[dict[str, str] | None, list[dict[str, str]]]:
    normalized_query = normalize_company_name(company_name)
    exact_matches = [
        match
        for match in matches
        if normalize_company_name(match["name"]) == normalized_query
    ]
    if len(exact_matches) == 1:
        return exact_matches[0], exact_matches
    if exact_matches:
        return None, exact_matches

    partial_matches = [
        match
        for match in matches
        if normalized_query in normalize_company_name(match["name"])
        or normalize_company_name(match["name"]) in normalized_query
    ]
    if len(partial_matches) == 1:
        return partial_matches[0], partial_matches
    if partial_matches:
        return None, partial_matches

    prefix_matches = [
        match
        for match in matches
        if company_name_prefix_match(company_name, match["name"])
    ]
    if len(prefix_matches) == 1:
        return prefix_matches[0], prefix_matches
    return None, prefix_matches or matches


def extract_insights(text: str) -> list[str]:
    insights = []
    patterns = (
        (
            "Moneycontrol Stock Score",
            r"\bStock Score\s+(\d{1,3})\s*/\s*100\b",
            lambda match: f"{match.group(1)}/100",
        ),
        (
            "MC Essentials",
            r"\bMC Essentials\s+(\d{1,3})%\s+Pass\b",
            lambda match: f"{match.group(1)}% pass",
        ),
        (
            "52-week range",
            r"\b52 Week Range\s+([\d,]+(?:\.\d+)?)\s+([\d,]+(?:\.\d+)?)\b",
            lambda match: f"Rs. {match.group(1)} to Rs. {match.group(2)}",
        ),
        (
            "Distance from 52-week high",
            r"\bPrice\s+([\d,.]+%)\s+away from 52 week high\b",
            lambda match: match.group(1),
        ),
        (
            "Dividend yield",
            r"\bDividend Yield\s+([+-]?[\d,.]+)",
            lambda match: f"{match.group(1)}%",
        ),
        (
            "TTM EPS",
            r"\bTTM EPS\s+(?:See historical trend\s+)?([+-]?[\d,.]+)\s*"
            r"\(([+-]?[\d,.]+)%\s*YoY\)",
            lambda match: f"Rs. {match.group(1)} ({match.group(2)}% YoY)",
        ),
    )
    for label, pattern, formatter in patterns:
        match = re.search(pattern, text, flags=re.IGNORECASE)
        if match:
            insights.append(f"{label}: {formatter(match)}")

    score_summary = re.search(
        r"\bStock Score\s+\d{1,3}\s*/\s*100\s+(.+?)\s+Get detailed analysis",
        text,
        flags=re.IGNORECASE,
    )
    if score_summary:
        insights.append(f"Moneycontrol summary: {score_summary.group(1).strip()}")

    for label, next_label in (
        ("Strengths", "Weaknesses"),
        ("Weaknesses", "Opportunities"),
        ("Opportunities", "Threats"),
    ):
        match = re.search(
            rf"\b{label}\s*\((\d+)\)\s*(.*?)\s*\b{next_label}\s*\(",
            text,
            flags=re.IGNORECASE,
        )
        if match:
            description = match.group(2).strip()
            if len(description) > 160:
                description = description[:157].rstrip() + "..."
            insight = f"{label}: {match.group(1)}"
            if description:
                insight += f" — {description}"
            insights.append(insight)
    threats = re.search(
        r"\bThreats\s*\((\d+)\)\s*(.*?)\s*\bMC Essentials\b",
        text,
        flags=re.IGNORECASE,
    )
    if threats:
        description = threats.group(2).strip()
        if len(description) > 160:
            description = description[:157].rstrip() + "..."
        insight = f"Threats: {threats.group(1)}"
        if description:
            insight += f" — {description}"
        insights.append(insight)
    return insights


def analyze_company(company_name: str, output_dir: Path) -> int:
    try:
        matches = search_companies(company_name)
    except HTTPError as error:
        print(
            f"Moneycontrol company search failed (HTTP {error.code}); "
            "no results were fetched.",
            file=sys.stderr,
        )
        return 1
    except (URLError, TimeoutError) as error:
        print(f"Could not reach Moneycontrol company search: {error}", file=sys.stderr)
        return 1
    except RuntimeError as error:
        print(f"Company search failed: {error}", file=sys.stderr)
        return 1

    if not matches:
        print(f"No public Moneycontrol quote matches found for {company_name!r}.")
        return 1

    selected, candidates = choose_company(company_name, matches)
    if selected is None:
        print(f"More than one Moneycontrol match for {company_name!r}; choose a company:")
        for candidate in candidates:
            print(f"  {candidate['name']}: {candidate['url']}")
        return 1

    try:
        page_html = fetch_public_page(selected["url"])
    except HTTPError as error:
        print(
            f"Could not fetch the public quote page (HTTP {error.code}): "
            f"{selected['url']}",
            file=sys.stderr,
        )
        return 1
    except (URLError, TimeoutError) as error:
        print(f"Could not fetch the public quote page: {error}", file=sys.stderr)
        return 1

    page_parser = PublicQuoteTextParser()
    page_parser.feed(page_html)
    page_text = " ".join(" ".join(page_parser.text_parts).split())

    print(f"Moneycontrol public analysis: {selected['name']}")
    print(f"Quote page: {selected['url']}")
    insights = extract_insights(page_text)
    if insights:
        print("\nPublic-page snapshot:")
        for insight in insights:
            print(f"  - {insight}")
    else:
        print(
            "\nMoneycontrol did not expose extractable public insights in this response. "
            "Open the quote page to review the available data."
        )
    report_rows = [
        {
            "company": selected["name"],
            "quote_url": selected["url"],
            "analysis_status": "available" if insights else "no_public_insights",
            "insight_number": index,
            "insight": insight,
        }
        for index, insight in enumerate(insights, start=1)
    ]
    if not report_rows:
        report_rows.append(
            {
                "company": selected["name"],
                "quote_url": selected["url"],
                "analysis_status": "no_public_insights",
                "insight_number": None,
                "insight": "",
            }
        )
    try:
        csv_path, html_path = write_reports(
            report_rows,
            COMPANY_REPORT_COLUMNS,
            f"company_{report_slug(selected['name'])}",
            f"Moneycontrol public analysis: {selected['name']}",
            output_dir,
        )
    except RuntimeError as error:
        print(f"Report export failed: {error}", file=sys.stderr)
        return 1
    print(f"CSV report: {csv_path}")
    print(f"HTML report: {html_path}")
    print(
        "\nThis is a snapshot of publicly visible Moneycontrol information, not a "
        "buy/sell recommendation. Quote data may be delayed; verify figures and "
        "financial statements before making decisions."
    )
    return 0


def check_watchlist_access() -> int:
    request = Request(WATCHLIST_URL, headers={"User-Agent": USER_AGENT})
    try:
        with urlopen(request, timeout=25, context=HTTPS_CONTEXT) as response:
            final_url = response.geturl()
            html = response.read().decode("utf-8", errors="replace")
    except HTTPError as error:
        if error.code == 403:
            print(
                "Moneycontrol denied this automated request (HTTP 403); "
                "no watchlist data was fetched.",
                file=sys.stderr,
            )
            return 1
        print(f"Moneycontrol returned HTTP {error.code} for {WATCHLIST_URL}", file=sys.stderr)
        return 1
    except URLError as error:
        print(f"Could not reach Moneycontrol: {error.reason}", file=sys.stderr)
        return 1

    print(f"HTTP {response.status}: {WATCHLIST_URL}")
    print(f"Final URL: {final_url}")
    lower_html = html.lower()
    is_login_page = any(
        marker in lower_html
        for marker in ("hello, login", "log-in or sign-up", "login or sign up")
    )
    if is_login_page or urlparse(final_url).path.rstrip("/") == "/watchlist":
        print(
            "The page is reachable, but the personal watchlist is login-gated; "
            "no anonymous watchlist holdings were available."
        )
        return 0

    print(
        "The page is reachable. Its response did not clearly identify a login wall; "
        "watchlist data availability may depend on your account."
    )
    return 0


def parse_number(value: str, column: str, row_number: int) -> float | None:
    cleaned = value.strip().replace(",", "").replace("%", "")
    if not cleaned or cleaned.upper() in {"NA", "N/A", "-", "—"}:
        return None
    try:
        return float(cleaned)
    except ValueError as error:
        raise ValueError(f"CSV row {row_number}: invalid number in {column!r}: {value!r}") from error


def parse_bool(value: str, column: str, row_number: int) -> bool | None:
    normalized = value.strip().lower()
    if normalized in {"true", "yes", "1"}:
        return True
    if normalized in {"false", "no", "0"}:
        return False
    if normalized in {"", "na", "n/a"}:
        return None
    raise ValueError(f"CSV row {row_number}: expected true/false in {column!r}, got {value!r}")


def load_stocks(csv_path: Path) -> list[dict[str, Any]]:
    try:
        with csv_path.open("r", encoding="utf-8-sig", newline="") as csv_file:
            reader = csv.DictReader(csv_file)
            columns = set(reader.fieldnames or [])
            missing = REQUIRED_COLUMNS - columns
            if missing:
                raise ValueError(
                    "CSV is missing required columns: " + ", ".join(sorted(missing))
                )

            stocks = []
            for row_number, row in enumerate(reader, start=2):
                stocks.append(
                    {
                        "symbol": (row["symbol"] or "").strip(),
                        "name": (row["name"] or "").strip(),
                        "market_cap_crore": parse_number(
                            row["market_cap_crore"], "market_cap_crore", row_number
                        ),
                        "pe": parse_number(row["pe"], "pe", row_number),
                        "roce": parse_number(row["roce"], "roce", row_number),
                        "debt_to_equity": parse_number(
                            row["debt_to_equity"], "debt_to_equity", row_number
                        ),
                        "sales_consistent_5y": parse_bool(
                            row["sales_consistent_5y"], "sales_consistent_5y", row_number
                        ),
                        "profit_consistent_5y": parse_bool(
                            row["profit_consistent_5y"], "profit_consistent_5y", row_number
                        ),
                        "sales_cagr_5y": parse_number(
                            row["sales_cagr_5y"], "sales_cagr_5y", row_number
                        ),
                        "profit_cagr_5y": parse_number(
                            row["profit_cagr_5y"], "profit_cagr_5y", row_number
                        ),
                    }
                )
    except OSError as error:
        raise RuntimeError(f"Could not read CSV {csv_path}: {error}") from error
    except csv.Error as error:
        raise RuntimeError(f"Could not parse CSV {csv_path}: {error}") from error
    return stocks


def score_stock(stock: dict[str, Any]) -> tuple[int, list[str]]:
    checks = {
        "market cap >= ₹500 Cr": stock["market_cap_crore"] is not None
        and stock["market_cap_crore"] >= 500,
        "5-year sales and profit consistency": stock["sales_consistent_5y"] is True
        and stock["profit_consistent_5y"] is True,
        "ROCE >= 15%": stock["roce"] is not None and stock["roce"] >= 15,
        "debt/equity <= 1": stock["debt_to_equity"] is not None
        and stock["debt_to_equity"] <= 1,
        "P/E between 0 and 25": stock["pe"] is not None and 0 < stock["pe"] <= 25,
    }
    return sum(checks.values()), [label for label, passed in checks.items() if passed]


def analyze_csv(csv_path: Path, limit: int, output_dir: Path) -> int:
    source_csv_path = csv_path
    try:
        stocks = load_stocks(csv_path)
    except (RuntimeError, ValueError) as error:
        print(f"Analysis failed: {error}", file=sys.stderr)
        return 1

    for stock in stocks:
        stock["score"], stock["passed_checks"] = score_stock(stock)
    stocks.sort(
        key=lambda stock: (
            stock["score"],
            min(
                stock["sales_cagr_5y"] or 0,
                stock["profit_cagr_5y"] or 0,
            ),
        ),
        reverse=True,
    )

    report_rows = [
        {
            "rank": rank,
            "symbol": stock["symbol"],
            "name": stock["name"],
            "market_cap_crore": stock["market_cap_crore"],
            "pe": stock["pe"],
            "roce": stock["roce"],
            "debt_to_equity": stock["debt_to_equity"],
            "sales_consistent_5y": stock["sales_consistent_5y"],
            "profit_consistent_5y": stock["profit_consistent_5y"],
            "sales_cagr_5y": stock["sales_cagr_5y"],
            "profit_cagr_5y": stock["profit_cagr_5y"],
            "score_out_of_5": stock["score"],
            "passed_checks": "; ".join(stock["passed_checks"]),
        }
        for rank, stock in enumerate(stocks, start=1)
    ]
    try:
        csv_path, html_path = write_reports(
            report_rows,
            CSV_REPORT_COLUMNS,
            f"csv_{report_slug(source_csv_path.stem)}",
            f"Moneycontrol CSV analysis: {source_csv_path.name}",
            output_dir,
        )
    except RuntimeError as error:
        print(f"Report export failed: {error}", file=sys.stderr)
        return 1

    print(
        f"Analyzed {len(stocks)} rows from {source_csv_path} "
        "(heuristic score out of 5)."
    )
    for stock in stocks[:limit]:
        print(
            f"\n{stock['symbol']} — {stock['name']}: "
            f"{stock['score']}/5 checks passed"
        )
        print(
            f"  5y sales CAGR: {stock['sales_cagr_5y']}; "
            f"5y profit CAGR: {stock['profit_cagr_5y']}"
        )
        print(
            "  Passed: "
            + (", ".join(stock["passed_checks"]) if stock["passed_checks"] else "none")
        )
    print(f"CSV report: {csv_path}")
    print(f"HTML report: {html_path}")
    print(
        "\nThis is a transparent research-priority score, not a buy/sell recommendation. "
        "It analyzes the supplied CSV; it does not read a private Moneycontrol watchlist."
    )
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Search Moneycontrol by company name, check watchlist access, or rank "
            "stock metrics from a local CSV."
        )
    )
    parser.add_argument(
        "company",
        nargs="*",
        help="Company name to find and analyze from its public Moneycontrol quote page",
    )
    parser.add_argument(
        "--check-access",
        action="store_true",
        help="Check whether the public Moneycontrol watchlist page is accessible",
    )
    parser.add_argument(
        "--input-csv",
        type=Path,
        help=(
            "Analyze a CSV with symbol, name, market_cap_crore, pe, roce, "
            "debt_to_equity, sales_consistent_5y, profit_consistent_5y, "
            "sales_cagr_5y, and profit_cagr_5y columns"
        ),
    )
    parser.add_argument("--limit", type=int, default=20, help="Maximum rows to display (default: 20)")
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("reports"),
        help="Directory for CSV and HTML output (default: reports)",
    )
    args = parser.parse_args()
    if args.limit < 1:
        parser.error("--limit must be at least 1")
    company_name = " ".join(args.company).strip()
    if company_name and args.input_csv is not None:
        parser.error("provide a company name or --input-csv, not both")
    if company_name and args.check_access:
        parser.error("provide a company name or --check-access, not both")
    if company_name:
        return analyze_company(company_name, args.output_dir)

    should_check_access = args.check_access or args.input_csv is None
    result = check_watchlist_access() if should_check_access else 0
    if result:
        return result
    if args.input_csv is not None:
        return analyze_csv(args.input_csv, args.limit, args.output_dir)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
