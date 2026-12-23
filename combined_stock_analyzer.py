#!/usr/bin/env python3
"""Screen growth stocks by industry or analyze directly supplied company names."""

from __future__ import annotations

import argparse
import csv
import html
import importlib
import re
import sys
import time
from datetime import datetime
from html.parser import HTMLParser
from pathlib import Path
from typing import Any
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode, urlsplit
from zipfile import BadZipFile

import moneycontrol_analysis as moneycontrol
import stock_screener as screener


REPORT_COLUMNS = (
    "screener_profile_status",
    "screener_profile_error",
    "rank",
    "company",
    "screener_industry",
    "growth_rank_basis",
    "screener_company_url",
    "price_rs",
    "market_cap_crore",
    "pe",
    "roce_percent",
    "debt_to_equity",
    "sales_consistent_5y",
    "profit_consistent_5y",
    "sales_cagr_5y_percent",
    "profit_cagr_5y_percent",
    "financial_health_flags",
    "shareholding_status",
    "shareholding_previous_quarter",
    "shareholding_latest_quarter",
    "promoter_previous_pct",
    "promoter_latest_pct",
    "promoter_change_pp",
    "promoter_trend",
    "fii_previous_pct",
    "fii_latest_pct",
    "fii_change_pp",
    "fii_trend",
    "dii_previous_pct",
    "dii_latest_pct",
    "dii_change_pp",
    "dii_trend",
    "shareholding_error",
    "moneycontrol_status",
    "moneycontrol_company",
    "moneycontrol_quote_url",
    "stock_vitals_status",
    "stock_vitals_detail_url",
    "stock_vitals_altman_z_score",
    "stock_vitals_altman_z_score_description",
    "stock_vitals_dupont_score",
    "stock_vitals_dupont_score_description",
    "stock_vitals_graham_number",
    "stock_vitals_graham_number_description",
    "stock_vitals_ohlson_o_score",
    "stock_vitals_ohlson_o_score_description",
    "stock_vitals_error",
    "moneycontrol_sector",
    "moneycontrol_industry",
    "sector_classification_note",
    "order_book_reference",
    "moneycontrol_stock_score",
    "mc_essentials",
    "range_52_week",
    "distance_from_52_week_high",
    "dividend_yield",
    "ttm_eps",
    "moneycontrol_summary",
    "strengths",
    "weaknesses",
    "opportunities",
    "threats",
    "error",
)

STOCK_VITAL_COLUMNS = {
    "stock_vitals_status",
    "stock_vitals_detail_url",
    "stock_vitals_altman_z_score",
    "stock_vitals_altman_z_score_description",
    "stock_vitals_dupont_score",
    "stock_vitals_dupont_score_description",
    "stock_vitals_graham_number",
    "stock_vitals_graham_number_description",
    "stock_vitals_ohlson_o_score",
    "stock_vitals_ohlson_o_score_description",
    "stock_vitals_error",
}

INSIGHT_COLUMNS = {
    "Moneycontrol Stock Score": "moneycontrol_stock_score",
    "MC Essentials": "mc_essentials",
    "52-week range": "range_52_week",
    "Distance from 52-week high": "distance_from_52_week_high",
    "Dividend yield": "dividend_yield",
    "TTM EPS": "ttm_eps",
    "Moneycontrol summary": "moneycontrol_summary",
    "Strengths": "strengths",
    "Weaknesses": "weaknesses",
    "Opportunities": "opportunities",
    "Threats": "threats",
}


COMPANY_NAME_HEADERS = {
    "company",
    "company name",
    "company names",
    "company_name",
    "name",
    "stock",
    "stock name",
    "stock_name",
    "security",
}


def company_name_column(header: tuple[Any, ...] | list[Any]) -> int | None:
    for index, value in enumerate(header):
        normalized = re.sub(r"[^a-z0-9_]+", " ", str(value or "").casefold()).strip()
        if normalized in COMPANY_NAME_HEADERS:
            return index
    return None


def names_from_rows(rows: list[tuple[Any, ...] | list[Any]]) -> list[str]:
    if not rows:
        return []
    column = company_name_column(rows[0])
    start_index = 1 if column is not None else 0
    selected_column = column if column is not None else 0
    names = []
    for row in rows[start_index:]:
        if selected_column < len(row) and row[selected_column] is not None:
            name = " ".join(str(row[selected_column]).split())
            if name:
                names.append(name)
    return names


def read_company_names_file(file_path: Path) -> list[str]:
    path = file_path.expanduser()
    if not path.is_file():
        raise RuntimeError(f"Company list file does not exist: {path}")

    suffix = path.suffix.casefold()
    try:
        if suffix == ".csv":
            with path.open(encoding="utf-8-sig", newline="") as file:
                sample = file.read(4096)
                file.seek(0)
                try:
                    dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
                except csv.Error:
                    dialect = csv.excel
                rows = list(csv.reader(file, dialect))
            names = names_from_rows(rows)
        elif suffix == ".txt":
            with path.open(encoding="utf-8-sig") as file:
                names = [
                    " ".join(line.split())
                    for line in file
                    if line.strip() and not line.lstrip().startswith("#")
                ]
            if names and company_name_column([names[0]]) is not None:
                names = names[1:]
        elif suffix in {".xlsx", ".xlsm"}:
            try:
                openpyxl_module = importlib.import_module("openpyxl")
            except ModuleNotFoundError as error:
                if error.name != "openpyxl":
                    raise
                raise RuntimeError(
                    "Reading Excel files requires openpyxl; install it in the Python environment."
                ) from error
            load_workbook = getattr(openpyxl_module, "load_workbook", None)
            if not callable(load_workbook):
                raise RuntimeError("The installed openpyxl package has no load_workbook function.")
            exception_module = importlib.import_module("openpyxl.utils.exceptions")
            invalid_file_exception = getattr(exception_module, "InvalidFileException", ValueError)
            try:
                workbook = load_workbook(path, read_only=True, data_only=True)
            except (BadZipFile, OSError, ValueError, invalid_file_exception) as error:
                raise RuntimeError(
                    f"Could not read Excel company list {path}: {error}"
                ) from error
            try:
                worksheet = workbook.worksheets[0]
                names = names_from_rows(list(worksheet.iter_rows(values_only=True)))
            finally:
                workbook.close()
        elif suffix == ".xls":
            raise RuntimeError(
                f"Legacy .xls files are not supported; save {path.name} as .xlsx."
            )
        else:
            raise RuntimeError(
                f"Unsupported company list file type {suffix or '(no extension)'}. "
                "Use .csv, .txt, .xlsx, or .xlsm."
            )
    except (OSError, UnicodeError, csv.Error, BadZipFile, ValueError) as error:
        raise RuntimeError(f"Could not read company list file {path}: {error}") from error

    if not names:
        raise RuntimeError(f"No company names were found in {path}.")
    return names


def load_company_names(
    direct_names: list[str], file_paths: list[Path]
) -> list[str]:
    names = []
    for value in direct_names:
        names.extend(part.strip() for part in value.split(";") if part.strip())
    for file_path in file_paths:
        names.extend(read_company_names_file(file_path))

    unique_names = []
    seen = set()
    for name in names:
        normalized = " ".join(name.split())
        key = normalized.casefold()
        if normalized and key not in seen:
            unique_names.append(normalized)
            seen.add(key)
    if not unique_names:
        raise RuntimeError("Provide at least one company name.")
    return unique_names


class StockVitalsParser(HTMLParser):
    """Extract Moneycontrol's four visible Stock Vitals cards."""

    VITAL_KEYS = {
        "altman z score": "altman_z_score",
        "dupont score": "dupont_score",
        "graham number": "graham_number",
        "ohlson o score": "ohlson_o_score",
    }

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.metrics: dict[str, dict[str, str]] = {}
        self.detail_url = ""
        self._in_section = False
        self._current_card: dict[str, str] | None = None
        self._capture_field = ""
        self._capture_tag = ""
        self._capture_parts: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attributes = dict(attrs)
        classes = set((attributes.get("class") or "").split())
        if tag == "section" and attributes.get("id") == "stockVital":
            self._in_section = True
            return
        if not self._in_section:
            return
        if tag == "a" and "showMoreBtn" in classes:
            self.detail_url = attributes.get("href") or ""
        elif tag == "li" and "card" in classes:
            self._current_card = {}
        elif self._current_card is not None:
            if tag == "a":
                self._current_card["url"] = attributes.get("href") or ""
            elif tag == "h2":
                self._start_capture("title", tag)
            elif tag == "div" and any(name.startswith("scoretxt") for name in classes):
                self._start_capture("value", tag)
            elif tag == "div" and "description" in classes:
                self._start_capture("description", tag)

    def _start_capture(self, field: str, tag: str) -> None:
        self._capture_field = field
        self._capture_tag = tag
        self._capture_parts = []

    def handle_data(self, data: str) -> None:
        if self._capture_field:
            self._capture_parts.append(data)

    def handle_endtag(self, tag: str) -> None:
        if self._capture_field and tag == self._capture_tag:
            if self._current_card is not None:
                self._current_card[self._capture_field] = " ".join(
                    " ".join(self._capture_parts).split()
                )
            self._capture_field = ""
            self._capture_tag = ""
            self._capture_parts = []
        elif tag == "li" and self._current_card is not None:
            self._save_card()
            self._current_card = None
        elif tag == "section" and self._in_section:
            self._in_section = False

    def _save_card(self) -> None:
        if self._current_card is None:
            return
        key = self.VITAL_KEYS.get(
            " ".join(self._current_card.get("title", "").casefold().split())
        )
        value = self._current_card.get("value", "")
        if key and value:
            self.metrics[key] = {
                "value": value,
                "description": self._current_card.get("description", ""),
                "url": self._current_card.get("url", ""),
            }


def fetch_stock_vitals(quote_url: str, quote_html: str) -> dict[str, str]:
    quote_parts = [part for part in urlsplit(quote_url).path.split("/") if part]
    scid_match = re.search(r"\bvar\s+scid\s*=\s*['\"]([^'\"]+)['\"]", quote_html)
    if not scid_match and quote_parts:
        scid_match = re.search(
            r'<input[^>]+id=["\']sc_id["\'][^>]+value=["\']([^"\']+)["\']',
            quote_html,
            flags=re.IGNORECASE,
        )
    scdid_match = re.search(r"\bvar\s+scdid\s*=\s*['\"]([^'\"]+)['\"]", quote_html)
    scid = scid_match.group(1) if scid_match else ""
    sc_did = scdid_match.group(1) if scdid_match else (quote_parts[-1] if quote_parts else "")
    slug = "/".join(quote_parts[-2:])
    if not scid or not sc_did or len(quote_parts) < 2:
        return {
            "stock_vitals_status": "unavailable",
            "stock_vitals_error": "Moneycontrol quote page did not expose Stock Vitals identifiers.",
        }

    widget_url = (
        f"{moneycontrol.BASE_URL}/mc/widget/stockvitals?"
        + urlencode(
            {
                "classic": "true",
                "sc_did": sc_did,
                "sc_id": scid,
                "slug": slug,
            }
        )
    )
    try:
        widget_html = moneycontrol.fetch_public_page(widget_url)
    except HTTPError as error:
        return {
            "stock_vitals_status": f"http_error_{error.code}",
            "stock_vitals_error": f"Moneycontrol Stock Vitals returned HTTP {error.code}.",
        }
    except (URLError, TimeoutError, RuntimeError) as error:
        return {
            "stock_vitals_status": "request_failed",
            "stock_vitals_error": str(error),
        }

    parser = StockVitalsParser()
    parser.feed(widget_html)
    result = {
        "stock_vitals_status": (
            "available"
            if len(parser.metrics) == len(StockVitalsParser.VITAL_KEYS)
            else "partial"
            if parser.metrics
            else "no_data"
        ),
        "stock_vitals_detail_url": parser.detail_url,
        "stock_vitals_error": (
            ""
            if parser.metrics
            else "Moneycontrol returned no recognized Stock Vitals cards."
        ),
    }
    for key in StockVitalsParser.VITAL_KEYS.values():
        metric = parser.metrics.get(key, {})
        result[f"stock_vitals_{key}"] = metric.get("value", "")
        result[f"stock_vitals_{key}_description"] = metric.get("description", "")
    return result


def matches_industry(industry: str, requested_sector: str) -> bool:
    normalized_industry = re.sub(r"[^a-z0-9]+", " ", industry.casefold()).strip()
    normalized_sector = re.sub(r"[^a-z0-9]+", " ", requested_sector.casefold()).strip()
    search_terms = {normalized_sector}
    if normalized_sector in {"defence", "defense"}:
        search_terms.update({"defence", "defense"})
    return any(term and term in normalized_industry for term in search_terms)


def stock_identity(stock: dict[str, Any]) -> str:
    return str(stock.get("path") or stock.get("url") or stock["name"]).casefold()


def rank_growth_candidates(
    profiles: list[dict[str, Any]], requested_sector: str
) -> list[dict[str, Any]]:
    matching = [
        stock
        for stock in profiles
        if matches_industry(str(stock.get("sector") or ""), requested_sector)
    ]

    def rank_key(stock: dict[str, Any]) -> tuple[bool, float]:
        available_cagrs = [
            value
            for value in (stock.get("sales_cagr"), stock.get("profit_cagr"))
            if isinstance(value, (int, float)) and value > 0
        ]
        return bool(available_cagrs), min(available_cagrs, default=0.0)

    return sorted(
        matching,
        key=rank_key,
        reverse=True,
    )


def insight_values(insights: list[str]) -> dict[str, str]:
    values: dict[str, str] = {}
    for insight in insights:
        label, separator, value = insight.partition(": ")
        column = INSIGHT_COLUMNS.get(label)
        if column and separator:
            values[column] = value
    return values


def lookup_moneycontrol(company_name: str) -> dict[str, str]:
    matches = moneycontrol.search_companies(company_name)
    if not matches:
        return {
            "moneycontrol_status": "not_found",
            "stock_vitals_status": "not_attempted",
            "error": "No public Moneycontrol quote match found.",
        }

    selected, candidates = moneycontrol.choose_company(company_name, matches)
    if selected is None:
        candidate_names = "; ".join(candidate["name"] for candidate in candidates)
        candidate_urls = "; ".join(candidate["url"] for candidate in candidates)
        return {
            "moneycontrol_status": "ambiguous",
            "stock_vitals_status": "not_attempted",
            "moneycontrol_company": candidate_names,
            "moneycontrol_quote_url": candidate_urls,
            "error": "Could not confidently select one public quote match; review candidates.",
        }

    page_html = moneycontrol.fetch_public_page(selected["url"])
    page_parser = moneycontrol.PublicQuoteTextParser()
    page_parser.feed(page_html)
    page_text = " ".join(" ".join(page_parser.text_parts).split())
    values = insight_values(moneycontrol.extract_insights(page_text))
    classification = re.search(
        r"\bSector\s*:\s*([^|]+?)\s*\|\s*Industry\s*:\s*(.*?)(?:\s+Have a query\?|\s+Follow\b|$)",
        page_text,
        flags=re.IGNORECASE,
    )
    sector = classification.group(1).strip() if classification else ""
    industry = classification.group(2).strip() if classification else ""
    order_book_match = re.search(r"\border[\s-]+book\b", page_text, re.IGNORECASE)
    if order_book_match:
        start = max(0, order_book_match.start() - 80)
        end = min(len(page_text), order_book_match.end() + 180)
        order_book_reference = (
            "Public-page mention; verify date and figure: "
            + page_text[start:end]
        )
    else:
        order_book_reference = (
            "No order-book figure shown on the public quote page; "
            "check the latest investor presentation or filing."
        )
    stock_vitals = fetch_stock_vitals(selected["url"], page_html)
    return {
        "moneycontrol_status": "ok" if values else "page_fetched_no_insights",
        "moneycontrol_company": selected["name"],
        "moneycontrol_quote_url": selected["url"],
        "moneycontrol_sector": sector,
        "moneycontrol_industry": industry,
        "order_book_reference": order_book_reference,
        **stock_vitals,
        **values,
    }


def analyze_moneycontrol(
    stocks: list[dict[str, Any]], delay_seconds: float
) -> list[dict[str, Any]]:
    results = []
    stop_reason = ""
    for index, stock in enumerate(stocks):
        record: dict[str, Any] = {
            "moneycontrol_status": "not_attempted",
            "moneycontrol_company": "",
            "moneycontrol_quote_url": "",
            "stock_vitals_status": "not_attempted",
            "stock_vitals_error": "",
            "error": "",
        }
        if stop_reason:
            record["moneycontrol_status"] = "not_attempted_after_http_error"
            record["stock_vitals_status"] = "not_attempted_after_http_error"
            record["stock_vitals_error"] = stop_reason
            record["error"] = stop_reason
        else:
            if index:
                time.sleep(delay_seconds)
            try:
                record.update(lookup_moneycontrol(stock["name"]))
                vitals_status = record.get("stock_vitals_status")
                if vitals_status in {"http_error_403", "http_error_429"}:
                    status_code = vitals_status.removeprefix("http_error_")
                    stop_reason = (
                        "Stopped further Moneycontrol requests after Stock Vitals "
                        f"HTTP {status_code}."
                    )
            except HTTPError as error:
                record["moneycontrol_status"] = f"http_error_{error.code}"
                record["error"] = f"Moneycontrol returned HTTP {error.code}."
                if error.code in {403, 429}:
                    stop_reason = (
                        f"Stopped further Moneycontrol requests after HTTP {error.code}."
                    )
            except (URLError, TimeoutError, RuntimeError) as error:
                record["moneycontrol_status"] = "request_failed"
                record["error"] = str(error)
        if record["error"] and record["moneycontrol_status"] != "not_attempted_after_http_error":
            print(
                f"Moneycontrol lookup for {stock['name']}: {record['error']}",
                file=sys.stderr,
            )
        results.append(record)
    if stop_reason:
        print(stop_reason, file=sys.stderr)
    return results


def shareholding_data_status(shareholding: Any) -> str:
    if not isinstance(shareholding, dict) or not shareholding.get("latest_quarter"):
        return "not_available"
    if not shareholding.get("previous_quarter") or any(
        shareholding.get(f"{holder}_{period}_pct") is None
        for holder in ("promoter", "fii", "dii")
        for period in ("previous", "latest")
    ):
        return "partial"
    return "available"


def load_selected_shareholding(
    stocks: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    try:
        cache = screener.read_company_cache()
    except RuntimeError as error:
        print(f"Could not read Screener profile cache for shareholding: {error}", file=sys.stderr)
        return [
            {
                **stock,
                "shareholding_status": "fetch_failed",
                "shareholding_error": str(error),
            }
            for stock in stocks
        ]

    enriched: list[dict[str, Any]] = []
    stop_reason = ""
    for stock in stocks:
        record = dict(stock)
        shareholding = record.get("shareholding")
        has_parsed_shareholding = (
            isinstance(shareholding, dict)
            and "previous_quarter" in shareholding
            and "latest_quarter" in shareholding
        )
        if stop_reason:
            record["shareholding_status"] = "not_attempted_after_error"
            record["shareholding_error"] = stop_reason
        else:
            try:
                if not has_parsed_shareholding:
                    record, _ = screener.load_company_data(
                        stock, cache, force_refresh=True
                    )
                shareholding = record.get("shareholding")
                record["shareholding_status"] = shareholding_data_status(shareholding)
                record["shareholding_error"] = ""
            except RuntimeError as error:
                record["shareholding_status"] = "fetch_failed"
                record["shareholding_error"] = str(error)
                stop_reason = (
                    "Stopped further Screener shareholding refreshes after a fetch failure."
                )
                print(
                    f"Screener shareholding for {stock['name']}: {error}",
                    file=sys.stderr,
                )
        enriched.append(record)
    if stop_reason:
        print(stop_reason, file=sys.stderr)
    return enriched


def select_screener_company(
    query: str, candidates: list[dict[str, str]]
) -> tuple[dict[str, str] | None, str]:
    query_words = re.findall(r"[a-z0-9]+", query.casefold())
    if not query_words:
        return None, "not_found"
    exact = [
        candidate
        for candidate in candidates
        if re.findall(r"[a-z0-9]+", candidate["name"].casefold()) == query_words
    ]
    if len(exact) == 1:
        return exact[0], "available"
    if exact:
        return None, "ambiguous"
    prefix_matches = []
    for candidate in candidates:
        candidate_words = re.findall(r"[a-z0-9]+", candidate["name"].casefold())
        if len(query_words) <= len(candidate_words) and all(
            candidate_word.startswith(query_word)
            for query_word, candidate_word in zip(query_words, candidate_words)
        ):
            prefix_matches.append(candidate)
    if len(prefix_matches) == 1:
        return prefix_matches[0], "available"
    if prefix_matches:
        return None, "ambiguous"
    return None, "not_found"


def load_direct_company_profiles(company_names: list[str]) -> list[dict[str, Any]]:
    try:
        cache = screener.read_company_cache()
    except RuntimeError as error:
        print(f"Could not read Screener profile cache: {error}", file=sys.stderr)
        return [
            {
                "name": name,
                "direct_input": True,
                "candidate_source": "User-provided company list",
                "screener_profile_status": "cache_error",
                "screener_profile_error": str(error),
                "shareholding_status": "not_available",
                "shareholding_error": str(error),
            }
            for name in company_names
        ]

    def profile_stub(name: str, status: str, error: str) -> dict[str, Any]:
        return {
            "name": name,
            "direct_input": True,
            "candidate_source": "User-provided company list",
            "screener_profile_status": status,
            "screener_profile_error": error,
            "shareholding_status": "not_available",
            "shareholding_error": (
                "Quarterly shareholding data was not populated from Screener."
            ),
        }

    profiles = []
    stop_reason = ""
    for index, name in enumerate(company_names):
        if stop_reason:
            profiles.append(
                profile_stub(name, "not_attempted_after_error", stop_reason)
            )
            continue
        if index:
            time.sleep(screener.REQUEST_DELAY_SECONDS)
        try:
            candidates = screener.search_company_profiles(name)
        except RuntimeError as error:
            profile_error = str(error)
            profiles.append(profile_stub(name, "search_failed", profile_error))
            stop_reason = (
                "Stopped further Screener company lookups after a search failure."
            )
            print(f"Screener search for {name}: {profile_error}", file=sys.stderr)
            continue

        selected, status = select_screener_company(name, candidates)
        if selected is None:
            if status == "ambiguous":
                names = "; ".join(candidate["name"] for candidate in candidates[:5])
                profile_error = f"Multiple possible Screener matches: {names}"
            else:
                profile_error = "No matching public Screener company profile found."
            profiles.append(profile_stub(name, status, profile_error))
            continue

        stock = {
            **profile_stub(name, "available", ""),
            "path": selected["path"],
            "url": selected["url"],
        }
        cache_entry = cache.get(selected["path"])
        cached_data = cache_entry.get("data") if isinstance(cache_entry, dict) else None
        force_refresh = not (
            isinstance(cached_data, dict)
            and cached_data.get("profile_parser_version")
            == screener.PROFILE_CACHE_VERSION
        )
        try:
            profile, _ = screener.load_company_data(
                stock, cache, force_refresh=force_refresh
            )
        except RuntimeError as error:
            profile_error = str(error)
            failed_profile = {
                **stock,
                "screener_profile_status": "fetch_failed",
                "screener_profile_error": profile_error,
            }
            profiles.append(failed_profile)
            stop_reason = (
                "Stopped further Screener company lookups after a profile fetch failure."
            )
            print(
                f"Screener profile for {name}: {profile_error}",
                file=sys.stderr,
            )
            continue

        shareholding = profile.get("shareholding")
        profile.update(
            {
                "name": name,
                "direct_input": True,
                "candidate_source": "User-provided company list",
                "screener_profile_status": "available",
                "screener_profile_error": "",
                "shareholding_status": shareholding_data_status(shareholding),
                "shareholding_error": (
                    ""
                    if shareholding_data_status(shareholding) == "available"
                    else "Quarterly shareholding comparison is incomplete or absent."
                ),
            }
        )
        profiles.append(profile)
    if stop_reason:
        print(stop_reason, file=sys.stderr)
    return profiles


def ownership_change(previous: Any, latest: Any) -> tuple[float | None, str]:
    if not isinstance(previous, (int, float)) or not isinstance(latest, (int, float)):
        return None, "Unavailable"
    change = round(latest - previous, 2)
    if change < 0:
        return change, f"Decreased by {abs(change):.2f} pp"
    if change > 0:
        return change, f"Increased by {change:.2f} pp"
    return change, "Unchanged (0.00 pp)"


def financial_health_flags(
    stock: dict[str, Any],
    shareholding: dict[str, Any],
    shareholding_status: str,
) -> str:
    flags = []
    if stock.get("sales_consistent") is False:
        flags.append(
            "5-year sales growth consistency check failed or lacked sufficient positive annual data"
        )
    if stock.get("profit_consistent") is False:
        flags.append(
            "5-year profit growth consistency check failed or lacked sufficient positive annual data"
        )
    roce = stock.get("roce")
    if isinstance(roce, (int, float)) and roce < 15:
        flags.append("ROCE below 15% screening threshold")
    debt_to_equity = stock.get("debt_to_equity")
    if isinstance(debt_to_equity, (int, float)) and debt_to_equity > 1:
        flags.append("Debt/equity above 1.0 screening threshold")
    pe = stock.get("pe")
    if isinstance(pe, (int, float)) and pe > 25:
        flags.append("P/E above 25; compare with sector peers")

    for holder, label in (
        ("promoter", "Promoter"),
        ("fii", "FII"),
        ("dii", "DII"),
    ):
        change, _ = ownership_change(
            shareholding.get(f"{holder}_previous_pct"),
            shareholding.get(f"{holder}_latest_pct"),
        )
        if change is not None and change < 0:
            flags.append(f"{label} holding decreased by {abs(change):.2f} pp")
    if shareholding_status in {"not_available", "partial", "fetch_failed"}:
        flags.append(f"Quarterly shareholding data {shareholding_status.replace('_', ' ')}")
    if shareholding_status == "not_attempted_after_error":
        flags.append("Quarterly shareholding refresh not attempted after an earlier fetch failure")
    return "; ".join(flags) if flags else "No flags from available threshold checks"


def build_report_rows(
    stocks: list[dict[str, Any]],
    moneycontrol_results: list[dict[str, str]],
    requested_sector: str,
) -> list[dict[str, Any]]:
    rows = []
    for rank, (stock, mc_data) in enumerate(
        zip(stocks, moneycontrol_results), start=1
    ):
        shareholding = stock.get("shareholding")
        if not isinstance(shareholding, dict):
            shareholding = {}
        ownership_columns: dict[str, Any] = {}
        for holder in ("promoter", "fii", "dii"):
            previous = shareholding.get(f"{holder}_previous_pct")
            latest = shareholding.get(f"{holder}_latest_pct")
            change, trend = ownership_change(previous, latest)
            ownership_columns.update(
                {
                    f"{holder}_previous_pct": previous,
                    f"{holder}_latest_pct": latest,
                    f"{holder}_change_pp": change,
                    f"{holder}_trend": trend,
                }
            )
        row: dict[str, Any] = {
            "screener_profile_status": stock.get(
                "screener_profile_status", "available"
            ),
            "screener_profile_error": stock.get("screener_profile_error", ""),
            "rank": rank,
            "company": stock["name"],
            "screener_industry": stock.get("sector", ""),
            "growth_rank_basis": (
                "Direct user input; not growth-ranked"
                if stock.get("direct_input")
                else (
                    "Positive 5-year CAGR available"
                    if any(
                        isinstance(value, (int, float)) and value > 0
                        for value in (stock.get("sales_cagr"), stock.get("profit_cagr"))
                    )
                    else "No positive 5-year CAGR available; review manually"
                )
            ),
            "screener_company_url": stock.get("url", ""),
            "price_rs": stock.get("price"),
            "market_cap_crore": stock.get("market_cap"),
            "pe": stock.get("pe"),
            "roce_percent": stock.get("roce"),
            "debt_to_equity": stock.get("debt_to_equity"),
            "sales_consistent_5y": stock.get("sales_consistent"),
            "profit_consistent_5y": stock.get("profit_consistent"),
            "sales_cagr_5y_percent": stock.get("sales_cagr"),
            "profit_cagr_5y_percent": stock.get("profit_cagr"),
            "stock_vitals_status": "not_attempted",
            "shareholding_status": stock.get("shareholding_status", "not_available"),
            "shareholding_previous_quarter": shareholding.get("previous_quarter"),
            "shareholding_latest_quarter": shareholding.get("latest_quarter"),
            "shareholding_error": stock.get("shareholding_error", ""),
            **ownership_columns,
            "financial_health_flags": financial_health_flags(
                stock,
                shareholding,
                str(stock.get("shareholding_status", "not_available")),
            ),
        }
        row.update({column: "" for column in REPORT_COLUMNS if column not in row})
        row.update(mc_data)
        if not row["order_book_reference"]:
            row["order_book_reference"] = (
                "Not checked: Moneycontrol public quote page was unavailable."
            )
        moneycontrol_classification = " ".join(
            value
            for value in (row["moneycontrol_sector"], row["moneycontrol_industry"])
            if value
        )
        if stock.get("direct_input"):
            row["sector_classification_note"] = (
                "Not sector-filtered; company was supplied directly."
            )
        elif moneycontrol_classification:
            if matches_industry(moneycontrol_classification, requested_sector):
                row["sector_classification_note"] = "Moneycontrol also matches the requested sector."
            else:
                row["sector_classification_note"] = (
                    f"Screener matched {requested_sector}; Moneycontrol lists "
                    f"{row['moneycontrol_sector']} / {row['moneycontrol_industry']}."
                )
        elif row["moneycontrol_status"] in {"ok", "page_fetched_no_insights"}:
            row["sector_classification_note"] = "Moneycontrol classification was not available."
        rows.append(row)
    return rows


def display_value(value: Any) -> str:
    if value is None or value == "":
        return "N/A"
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, float):
        return f"{value:.2f}"
    return str(value)


def write_reports(
    rows: list[dict[str, Any]],
    output_dir: Path,
    sectors: list[str],
    limit: int,
    checked_profiles: int,
    total_profile_candidates: int,
    sector_match_counts: dict[str, int],
    direct_input: bool = False,
) -> tuple[Path, Path]:
    safe_sectors = "_".join(
        re.sub(r"[^a-z0-9]+", "_", sector.casefold()).strip("_")
        for sector in sectors
    )
    sector_label = ", ".join(sectors)
    sector_summary = "; ".join(
        f"{sector}: {sector_match_counts[sector]}" for sector in sectors
    )
    timestamp = datetime.now().astimezone().strftime("%Y%m%d_%H%M%S")
    filename = (
        f"direct_companies_{timestamp}"
        if direct_input
        else f"top_{limit}_{safe_sectors or 'sectors'}_stocks_{timestamp}"
    )
    report_heading = (
        f"Direct company analysis ({len(rows)} companies)"
        if direct_input
        else f"Top {limit} stocks per sector: {sector_label}"
    )
    csv_path = output_dir / f"{filename}.csv"
    html_path = output_dir / f"{filename}.html"
    html_columns = tuple(
        column for column in REPORT_COLUMNS if column not in STOCK_VITAL_COLUMNS
    )

    try:
        output_dir.mkdir(parents=True, exist_ok=True)
        with csv_path.open("w", encoding="utf-8-sig", newline="") as csv_file:
            writer = csv.DictWriter(csv_file, fieldnames=REPORT_COLUMNS)
            writer.writeheader()
            writer.writerows(rows)

        table_headers = "".join(
            f"<th>{html.escape(column.replace('_', ' ').title())}</th>"
            for column in html_columns
        )
        table_rows = []
        for row in rows:
            cells = []
            for column in html_columns:
                value = row.get(column)
                cell_class = ""
                if column in {"screener_company_url", "moneycontrol_quote_url"} and value:
                    urls = str(value).split("; ")
                    links = [
                        f'<a href="{html.escape(url, quote=True)}" '
                        f'rel="noopener noreferrer">Open</a>'
                        for url in urls
                    ]
                    content = "<br>".join(links)
                else:
                    content = html.escape(display_value(value))
                    if column in {"promoter_trend", "fii_trend", "dii_trend"} and str(
                        value
                    ).startswith("Decreased"):
                        cell_class = ' class="negative"'
                cells.append(f"<td{cell_class}>{content}</td>")
            table_rows.append("<tr>" + "".join(cells) + "</tr>")

        vital_labels = (
            ("Altman Z Score", "stock_vitals_altman_z_score"),
            ("DuPont Score", "stock_vitals_dupont_score"),
            ("Graham Number", "stock_vitals_graham_number"),
            ("Ohlson O Score", "stock_vitals_ohlson_o_score"),
        )
        stock_vitals_sections = []
        for row in rows:
            vital_rows = []
            for label, key in vital_labels:
                description = row.get(f"{key}_description")
                description_html = (
                    f"<br><small>{html.escape(display_value(description))}</small>"
                    if description
                    else ""
                )
                vital_rows.append(
                    "<tr>"
                    f"<th>{html.escape(label)}</th>"
                    f"<td>{html.escape(display_value(row.get(key)))}"
                    f"{description_html}</td>"
                    "</tr>"
                )
            detail_url = row.get("stock_vitals_detail_url")
            detail_link = (
                f' <a href="{html.escape(str(detail_url), quote=True)}" '
                'rel="noopener noreferrer">Open details</a>'
                if detail_url
                else ""
            )
            error = row.get("stock_vitals_error")
            error_html = (
                f'<p class="vitals-error">{html.escape(str(error))}</p>'
                if error
                else ""
            )
            stock_vitals_sections.append(
                '<article class="vitals-card">'
                f"<h3>{html.escape(str(row.get('company') or 'Unknown company'))}</h3>"
                f"<p>Status: {html.escape(display_value(row.get('stock_vitals_status')))}"
                f"{detail_link}</p>{error_html}"
                f'<table class="vitals-table"><tbody>{"".join(vital_rows)}</tbody></table>'
                "</article>"
            )
        stock_vitals_content = (
            "".join(stock_vitals_sections)
            if stock_vitals_sections
            else '<p class="note">No selected stocks to display.</p>'
        )

        source_url = screener.BASE_URL + screener.SCREEN_PATHS["growth"]
        if direct_input:
            report_context = (
                '<p class="note">Companies were supplied directly, so Screener growth '
                "screening, sector matching, and ranking were bypassed. The script "
                "looks up each public Screener company profile to populate available "
                "financial and shareholding fields; check Screener Profile Status "
                "when those fields are blank. Moneycontrol analysis is also attempted "
                "for each company.</p>"
            )
        else:
            report_context = f"""<p class="note">Screener source: <a href="{html.escape(source_url, quote=True)}">public 5-year growth screen</a>.
  Profiles checked: {checked_profiles} of {total_profile_candidates}. Sector matches: {html.escape(sector_summary)}.
  The limit applies separately to each requested sector.
  Candidates come from Screener's public growth screen and are ranked by the lower
  of available positive 5-year sales/profit CAGRs. Consistency flags and unavailable
  growth evidence are shown in the table. Screener's industry is checked against
  Moneycontrol's sector/industry when available; any discrepancy is flagged.
  Moneycontrol details are limited to public quote pages and the public Stock Vitals
  widget. Quarterly ownership compares
  the latest two Screener-reported quarters; changes are percentage points and decreases
  are highlighted red. The financial-health flags are screening prompts, not a rating:
  they flag failed or data-limited five-year sales/profit consistency checks,
  ROCE below 15%, debt/equity above 1.0,
  P/E above 25, and quarter-over-quarter promoter/FII/DII declines. P/E should be
  compared with sector peers. An order-book phrase is only a public-page mention, not
  confirmation of a current order-book value; verify it in the latest company filing
  or investor presentation. Stock Vitals are fetched from Moneycontrol's public widget;
  values and descriptions are reported as displayed and may be partial or unavailable.</p>"""
        report_html = f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{html.escape(report_heading)}</title>
  <style>
    body {{ font: 14px system-ui, sans-serif; margin: 24px; color: #202124; }}
    .table-wrap {{ overflow-x: auto; }}
    table {{ border-collapse: collapse; min-width: 1800px; }}
    th, td {{ border: 1px solid #d5d9de; padding: 7px; text-align: left; }}
    th {{ background: #edf2f7; position: sticky; top: 0; }}
    tr:nth-child(even) {{ background: #f8fafc; }}
    .negative {{ color: #a40000; background: #fde8e8; font-weight: 700; }}
    .note {{ max-width: 1000px; line-height: 1.5; }}
    .vitals-card {{ border: 1px solid #d5d9de; border-radius: 6px; margin: 16px 0; max-width: 1000px; padding: 12px; }}
    .vitals-table {{ min-width: 0; width: 100%; }}
    .vitals-table th {{ position: static; width: 220px; }}
    .vitals-table small {{ color: #4b5563; }}
    .vitals-error {{ color: #a40000; }}
  </style>
</head>
<body>
  <h1>{html.escape(report_heading)}</h1>
  {report_context}
  <p class="note">Debt/equity uses Screener's reported ratio when available; otherwise it is calculated as
  borrowings divided by equity capital plus reserves at the latest common balance-sheet period.
  Five-year profit CAGR uses the first and last positive values among the latest six consecutive
  annual reports; the profit-consistency field separately indicates whether profit increased every year.</p>
  <p class="note">Historical growth is not a forecast or investment recommendation.
  Verify current prices, financial statements, and risks before making decisions.</p>
  <div class="table-wrap">
    <table><thead><tr>{table_headers}</tr></thead>
    <tbody>{"".join(table_rows)}</tbody></table>
  </div>
  <h2>Moneycontrol Stock Vitals</h2>
  {stock_vitals_content}
</body>
</html>
"""
        html_path.write_text(report_html, encoding="utf-8")
    except OSError as error:
        raise RuntimeError(f"Could not write reports under {output_dir}: {error}") from error
    return csv_path, html_path


def main() -> int:
    parser = argparse.ArgumentParser(
        description=(
            "Analyze Screener.in sector candidates or directly supplied company names "
            "with public Moneycontrol data; export CSV and HTML reports."
        )
    )
    parser.add_argument(
        "--sector",
        action="extend",
        nargs="+",
        help=(
            "One or more industries for Screener mode (for example: "
            "--sector textil consumer). Quote multi-word industry names."
        ),
    )
    parser.add_argument(
        "--companies",
        action="extend",
        nargs="+",
        help=(
            "Company names to analyze directly (for example: "
            '--companies "Kansai Nerolac Paints" "Hardwyn India").'
        ),
    )
    parser.add_argument(
        "--companies-file",
        action="append",
        type=Path,
        metavar="FILE",
        help=(
            "Company list file (.csv, .txt, .xlsx, or .xlsm). May be repeated; "
            "CSV/Excel uses a recognized company-name column or the first column."
        ),
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=10,
        help="Maximum stocks to report per sector (default: 10)",
    )
    parser.add_argument(
        "--min-market-cap",
        type=float,
        default=screener.MIN_MARKET_CAP_CRORE,
        help="Minimum market capitalization in Rs. Cr (default: 500)",
    )
    parser.add_argument(
        "--max-company-checks",
        type=int,
        default=50,
        help="Maximum Screener company profiles to check (default: 50)",
    )
    parser.add_argument(
        "--moneycontrol-delay",
        type=float,
        default=2.0,
        help="Seconds to wait between Moneycontrol company lookups (default: 2)",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("reports"),
        help="Directory for CSV and HTML output (default: reports)",
    )
    args = parser.parse_args()
    sectors = []
    seen_sectors = set()
    for raw_sector in args.sector or []:
        for value in raw_sector.split(","):
            sector = value.strip()
            normalized_sector = sector.casefold()
            if sector and normalized_sector not in seen_sectors:
                sectors.append(sector)
                seen_sectors.add(normalized_sector)
    direct_input = bool(args.companies or args.companies_file)
    if direct_input and sectors:
        parser.error("--sector cannot be combined with --companies or --companies-file")
    if not direct_input and not sectors:
        parser.error("Provide --sector or use --companies/--companies-file")
    if args.limit < 1 or args.max_company_checks < 1:
        parser.error("--limit and --max-company-checks must be at least 1")
    if args.min_market_cap < 0 or args.moneycontrol_delay < 0:
        parser.error("--min-market-cap and --moneycontrol-delay cannot be negative")

    if direct_input:
        try:
            company_names = load_company_names(
                args.companies or [], args.companies_file or []
            )
        except RuntimeError as error:
            parser.error(str(error))
        sector_label = "Direct company input"
        sectors = [sector_label]
        direct_stocks = load_direct_company_profiles(company_names)
        selected_by_sector = {sector_label: direct_stocks}
        sector_match_counts = {sector_label: len(direct_stocks)}
        unique_selected = {
            stock_identity(stock): stock for stock in direct_stocks
        }
        unique_stocks = list(unique_selected.values())
        checked_profiles = 0
        total_profile_candidates = 0
        print(
            f"Analyzing {len(unique_stocks)} directly supplied companies; "
            "Screener growth screening is bypassed."
        )
    else:
        screen_url = screener.BASE_URL + screener.SCREEN_PATHS["growth"]
        try:
            print(f"Fetching Screener.in growth candidates from {screen_url}")
            stocks = screener.fetch_screen(screener.SCREEN_PATHS["growth"])
            market_cap_candidates = [
                stock
                for stock in stocks
                if screener.has_minimum_market_cap(stock, args.min_market_cap)
            ]
            profiles = screener.load_candidate_profiles(
                market_cap_candidates, args.max_company_checks
            )
        except RuntimeError as error:
            print(f"Screener stage failed: {error}", file=sys.stderr)
            return 1

        if len(market_cap_candidates) > args.max_company_checks:
            print(
                f"Checked the first {len(profiles)} of {len(market_cap_candidates)} "
                "market-cap-qualified companies in Screener order. Increase "
                "--max-company-checks to scan more."
            )

        selected_by_sector = {}
        sector_match_counts = {}
        unique_selected: dict[str, dict[str, Any]] = {}
        for sector in sectors:
            ranked = rank_growth_candidates(profiles, sector)
            selected = ranked[: args.limit]
            selected_by_sector[sector] = selected
            sector_match_counts[sector] = len(ranked)
            print(
                f"Found {len(ranked)} matching {sector} companies among "
                f"{len(profiles)} checked profiles; analyzing {len(selected)}."
            )
            for stock in selected:
                unique_selected.setdefault(stock_identity(stock), stock)

        try:
            unique_stocks = load_selected_shareholding(
                list(unique_selected.values())
            )
        except RuntimeError as error:
            print(f"Screener shareholding stage failed: {error}", file=sys.stderr)
            return 1
        enriched_by_stock = {
            stock_identity(stock): stock for stock in unique_stocks
        }
        for sector, selected in selected_by_sector.items():
            selected_by_sector[sector] = [
                enriched_by_stock[stock_identity(stock)] for stock in selected
            ]
        checked_profiles = len(profiles)
        total_profile_candidates = len(market_cap_candidates)

    moneycontrol_results = analyze_moneycontrol(
        unique_stocks, args.moneycontrol_delay
    )
    moneycontrol_by_stock = {
        stock_identity(stock): result
        for stock, result in zip(unique_stocks, moneycontrol_results)
    }
    rows = []
    for sector, selected in selected_by_sector.items():
        sector_moneycontrol_results = [
            moneycontrol_by_stock[stock_identity(stock)]
            for stock in selected
        ]
        rows.extend(
            build_report_rows(selected, sector_moneycontrol_results, sector)
        )

    try:
        csv_path, html_path = write_reports(
            rows,
            args.output_dir,
            sectors,
            args.limit,
            checked_profiles,
            total_profile_candidates,
            sector_match_counts,
            direct_input=direct_input,
        )
    except RuntimeError as error:
        print(f"Report export failed: {error}", file=sys.stderr)
        return 1

    print(f"CSV report: {csv_path}")
    print(f"HTML report: {html_path}")
    if not direct_input:
        print(
            "Ranking uses historical annual sales/profit growth only; it does not "
            "predict future returns or constitute investment advice."
        )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
