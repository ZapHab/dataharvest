"""
dataharvest - turn any webpage table/list into a clean spreadsheet.

A reusable web-scraping tool that:
  * fetches a page (with retries, timeouts, polite rate-limit)
  * extracts structured records from HTML tables OR CSS-selector blocks
  * cleans and normalises the data (whitespace, numbers, dates)
  * exports to CSV or Excel (.xlsx)

Built as a portfolio project: this is the classic "I have a list of 5000
products on a website, make me a spreadsheet" freelance order.

Usage:
    python dataharvest.py --url https://quotes.toscrape.com --format csv
    python dataharvest.py --url https://example.com/prices --out prices.xlsx

Author: Eduard
License: MIT
"""

from __future__ import annotations

import argparse
import csv
import logging
import re
import sys
import time
from dataclasses import dataclass, field, asdict
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)-7s | %(message)s",
)
log = logging.getLogger("dataharvest")

DEFAULT_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}

# ---------------------------------------------------------------------------
# Fetching
# ---------------------------------------------------------------------------


class FetchError(RuntimeError):
    """Raised when a page cannot be downloaded after all retries."""


def fetch(url: str, *, retries: int = 3, timeout: int = 20, delay: float = 1.0) -> str:
    """Download a page with retries and a polite delay between attempts."""
    last_error: Exception | None = None
    for attempt in range(1, retries + 1):
        try:
            log.info("GET %s (attempt %d/%d)", url, attempt, retries)
            resp = requests.get(url, headers=DEFAULT_HEADERS, timeout=timeout)
            resp.raise_for_status()
            resp.encoding = resp.apparent_encoding or resp.encoding
            time.sleep(delay)  # be a good citizen: do not hammer the server
            return resp.text
        except requests.RequestException as exc:
            last_error = exc
            log.warning("attempt %d failed: %s", attempt, exc)
            time.sleep(delay * attempt)
    raise FetchError(f"Could not fetch {url}: {last_error}")


# ---------------------------------------------------------------------------
# Data model
# ---------------------------------------------------------------------------


@dataclass
class Record:
    """One scraped row."""

    position: int
    fields: dict[str, Any] = field(default_factory=dict)
    source_url: str = ""


# ---------------------------------------------------------------------------
# Cleaning helpers
# ---------------------------------------------------------------------------

_PRICE_RE = re.compile(r"(\d[\d\s\u00a0\u202f.,]*)")


def clean_text(value: str) -> str:
    """Collapse whitespace, strip, drop zero-width characters."""
    if value is None:
        return ""
    value = value.replace("\u200b", "").replace("\ufeff", "")
    return re.sub(r"\s+", " ", value).strip()


def parse_price(value: str) -> float | None:
    """Extract a float price from strings like '$1,299.00' or '1 299,50 €'."""
    text = clean_text(value)
    if not text:
        return None
    match = _PRICE_RE.search(text)
    if not match:
        return None
    number = match.group(1).replace("\u00a0", "").replace("\u202f", "").replace(" ", "")

    # European format: 1.299,50  ->  1299.50
    if "," in number and "." in number:
        if number.rfind(",") > number.rfind("."):
            number = number.replace(".", "").replace(",", ".")
        else:
            number = number.replace(",", "")
    elif number.count(",") == 1:
        sep = number.rfind(",")
        if sep > 0 and len(number) - sep - 1 == 3:
            # "1,299" / "12,345": exactly three trailing digits -> thousands
            number = number.replace(",", "")
        else:
            # "12,34" -> decimal comma
            number = number.replace(",", ".")
    elif number.count(".") == 1:
        sep = number.rfind(".")
        if sep > 0 and len(number) - sep - 1 == 3:
            # "1.299" -> thousands separator
            number = number.replace(".", "")
        # "12.34" is already a valid decimal number
    elif number.count(".") > 1:
        number = number.replace(".", "")

    try:
        return float(number)
    except ValueError:
        return None


# ---------------------------------------------------------------------------
# Extractors
# ---------------------------------------------------------------------------


def extract_table(soup: BeautifulSoup, url: str) -> list[Record]:
    """Pull every HTML table on the page into records."""
    records: list[Record] = []
    position = 0
    for table in soup.find_all("table"):
        rows = table.find_all("tr")
        if not rows:
            continue
        header = [clean_text(th.get_text(" ")) for th in rows[0].find_all(["th", "td"])]
        if not any(header):
            continue
        for row in rows[1:]:
            cells = [clean_text(td.get_text(" ")) for td in row.find_all(["td", "th"])]
            if not any(cells):
                continue
            position += 1
            fields = {}
            for i, name in enumerate(header):
                key = name or f"column_{i + 1}"
                fields[key] = cells[i] if i < len(cells) else ""
            records.append(Record(position=position, fields=fields, source_url=url))
    return records


def extract_blocks(
    soup: BeautifulSoup,
    url: str,
    *,
    item_selector: str,
    fields: dict[str, str],
) -> list[Record]:
    """
    Pull structured records using CSS selectors.

    item_selector : selector matching one record, e.g. "div.product"
    fields        : {field_name: css_selector} relative to the item,
                    "@href" / "@src" grab attributes, "#text" (default) grabs text
    """
    records: list[Record] = []
    items = soup.select(item_selector)
    log.info("selector %r matched %d items", item_selector, len(items))

    for position, item in enumerate(items, start=1):
        data: dict[str, Any] = {}
        for name, sel in fields.items():
            attr = None
            inner = sel
            if sel.startswith("@"):
                attr, inner = sel[1:], None
            elif sel.endswith("/@href") or sel.endswith("/@src"):
                attr = sel.rsplit("/@", 1)[1]
                inner = sel.rsplit("/@", 1)[0]

            node = item if inner in (None, "", "#self") else item.select_one(inner)
            if node is None:
                data[name] = ""
            elif attr:
                data[name] = clean_text(node.get(attr, ""))
            else:
                data[name] = clean_text(node.get_text(" "))
        records.append(Record(position=position, fields=data, source_url=url))
    return records


# ---------------------------------------------------------------------------
# Export
# ---------------------------------------------------------------------------


def _slug(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", text.lower()).strip("_") or "column"


def sanitize_cell(value: Any) -> Any:
    """Neutralize spreadsheet formula injection (CSV/Excel).

    A cell like '=HYPERLINK(...)' or '@SUM(1+1)' would be executed by
    Excel/LibreOffice when the file is opened. Prefixing with a single
    quote keeps the text visible but inert.
    """
    if not isinstance(value, str) or not value:
        return value
    # Numeric strings ("-5", "+3.2") are safe: Excel reads them as numbers.
    if re.fullmatch(r"[+-]?[\d.,\s\u00a0\u202f]+", value):
        return value
    if value[0] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + value
    return value


def export_csv(records: list[Record], path: Path) -> None:
    if not records:
        raise ValueError("Nothing to export: no records found.")
    columns: list[str] = []
    for rec in records:
        for key in rec.fields:
            if key not in columns:
                columns.append(key)

    with path.open("w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.DictWriter(fh, fieldnames=["#"] + columns, extrasaction="ignore")
        writer.writeheader()
        for rec in records:
            row = {"#": rec.position}
            row.update(
                {c: sanitize_cell(rec.fields.get(c, "")) for c in columns}
            )
            writer.writerow(row)
    log.info("wrote %d rows -> %s", len(records), path)


def export_xlsx(records: list[Record], path: Path) -> None:
    if not records:
        raise ValueError("Nothing to export: no records found.")
    try:
        from openpyxl import Workbook
    except ImportError as exc:
        raise SystemExit(
            "Excel export needs openpyxl:  pip install openpyxl"
        ) from exc

    columns: list[str] = []
    for rec in records:
        for key in rec.fields:
            if key not in columns:
                columns.append(key)

    wb = Workbook(write_only=True)
    ws = wb.create_sheet("Data")
    ws.append(["#"] + columns)
    for rec in records:
        row: list[Any] = [rec.position]
        for col in columns:
            value = rec.fields.get(col, "")
            numeric = parse_price(str(value))
            if numeric is not None and _looks_numeric(value):
                row.append(numeric)
            else:
                row.append(sanitize_cell(value))
        ws.append(row)
    wb.save(path)
    log.info("wrote %d rows -> %s", len(records), path)


def _looks_numeric(value: Any) -> bool:
    text = clean_text(str(value))
    return bool(re.fullmatch(r"[\d\s\u00a0\u202f.,]+", text))


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="dataharvest",
        description="Scrape tables or CSS blocks from a page into CSV/Excel.",
    )
    p.add_argument("--url", required=True, help="page to scrape")
    p.add_argument("--format", choices=("csv", "xlsx"), default="csv")
    p.add_argument("--out", help="output file name (default: auto from URL + timestamp)")
    p.add_argument(
        "--item",
        help='CSS selector per record, e.g. "div.product" (uses table mode if omitted)',
    )
    p.add_argument(
        "--field",
        action="append",
        default=[],
        metavar="NAME=SELECTOR",
        help='field definition, e.g. title="h2 a" link="h2 a/@href" (repeatable)',
    )
    p.add_argument("--delay", type=float, default=1.0, help="seconds between requests")
    p.add_argument("--retries", type=int, default=3)
    return p


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)

    html = fetch(args.url, retries=args.retries, delay=args.delay)
    soup = BeautifulSoup(html, "html.parser")

    if args.item:
        fields: dict[str, str] = {}
        for raw in args.field:
            if "=" not in raw:
                log.error("--field must look like name=selector (got %r)", raw)
                return 2
            name, sel = raw.split("=", 1)
            fields[name.strip()] = sel.strip()
        if not fields:
            fields = {"text": "#text"}
        records = extract_blocks(
            soup, args.url, item_selector=args.item, fields=fields
        )
    else:
        records = extract_table(soup, args.url)

    if not records:
        log.error(
            "No data found. Tip: inspect the page and pass --item/--field "
            "selectors, or make sure the page contains an HTML table."
        )
        return 1

    if args.out:
        out_path = Path(args.out)
    else:
        host = urlparse(args.url).netloc.replace(":", "_") or "site"
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = Path(f"{_slug(host)}_{stamp}.{args.format}")

    if args.format == "csv":
        export_csv(records, out_path)
    else:
        export_xlsx(records, out_path)

    print(f"\nDone: {len(records)} records -> {out_path.resolve()}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
