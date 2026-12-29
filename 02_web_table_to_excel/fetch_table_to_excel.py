#!/usr/bin/env python3
"""Collect a public HTML table (with optional pagination) and export it to Excel.

The script is deliberately polite and predictable:
  * checks robots.txt before requesting a page (skip with --ignore-robots at your own risk)
  * sends a descriptive User-Agent, a timeout and retries with back-off on 429 / 5xx
  * waits --delay seconds between pages
  * only reads public pages: no login, no cookies, no CAPTCHA handling

Example:
    python fetch_table_to_excel.py \
        --url "https://www.scrapethissite.com/pages/forms/" \
        --pages 3 \
        --output output/nhl_team_stats.xlsx

The URL can also be a local HTML file, which is handy for testing offline.
"""

from __future__ import annotations

import argparse
import io
import re
import sys
import time
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import parse_qs, urljoin, urlparse
from urllib.robotparser import RobotFileParser

import pandas as pd
import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook

USER_AGENT = "python-automation-examples/1.0 (public data demo; polite crawler)"
RETRY_STATUSES = {429, 500, 502, 503, 504}
NEXT_LINK_TEXTS = {"next", "next page", "next ›", "›", "»", ">", "下一页", "下一頁", "次へ"}
PAGE_PARAM_NAMES = ("page_num", "page", "p", "paged", "page_no", "pageNo")


class FetchError(RuntimeError):
    """Raised when a page cannot be retrieved safely."""


@dataclass
class PoliteFetcher:
    timeout: float = 20.0
    max_retries: int = 3
    delay: float = 1.0
    respect_robots: bool = True
    user_agent: str = USER_AGENT
    _robots_cache: dict[str, RobotFileParser | None] = field(default_factory=dict)
    _last_request: float = 0.0

    def __post_init__(self) -> None:
        self.session = requests.Session()
        self.session.headers.update({"User-Agent": self.user_agent, "Accept-Language": "en;q=0.9"})

    def _wait(self) -> None:
        elapsed = time.monotonic() - self._last_request
        if elapsed < self.delay:
            time.sleep(self.delay - elapsed)
        self._last_request = time.monotonic()

    def _robots_for(self, url: str) -> RobotFileParser | None:
        parsed = urlparse(url)
        origin = f"{parsed.scheme}://{parsed.netloc}"
        if origin not in self._robots_cache:
            robots_url = f"{origin}/robots.txt"
            try:
                response = self.session.get(robots_url, timeout=self.timeout)
            except requests.RequestException as exc:
                raise FetchError(f"Could not check {robots_url}: {exc}") from exc
            if response.status_code in (404, 410):
                self._robots_cache[origin] = None  # no robots.txt -> no restrictions
            elif response.status_code >= 400:
                raise FetchError(f"robots.txt returned HTTP {response.status_code}; pass --ignore-robots to override")
            else:
                parser = RobotFileParser()
                parser.parse(response.text.splitlines())
                self._robots_cache[origin] = parser
        return self._robots_cache[origin]

    def ensure_allowed(self, url: str) -> None:
        if not self.respect_robots:
            return
        parser = self._robots_for(url)
        if parser is not None and not parser.can_fetch(self.user_agent, url):
            raise FetchError(f"robots.txt disallows {url} for this user agent. Stop here or use --ignore-robots.")

    def get_text(self, url: str) -> str:
        if url.startswith("file://"):
            return Path(urlparse(url).path).read_text(encoding="utf-8")
        local = Path(url)
        if "://" not in url and local.exists():
            return local.read_text(encoding="utf-8")

        self.ensure_allowed(url)
        last_error: Exception | None = None
        for attempt in range(1, self.max_retries + 1):
            self._wait()
            try:
                response = self.session.get(url, timeout=self.timeout)
            except requests.RequestException as exc:
                last_error = exc
            else:
                if response.status_code == 200:
                    response.encoding = response.apparent_encoding or response.encoding
                    return response.text
                if response.status_code not in RETRY_STATUSES:
                    raise FetchError(f"HTTP {response.status_code} for {url}")
                last_error = FetchError(f"HTTP {response.status_code} for {url}")
                retry_after = response.headers.get("Retry-After", "")
                if retry_after.isdigit():
                    time.sleep(min(int(retry_after), 30))
            if attempt < self.max_retries:
                time.sleep(min(2 ** (attempt - 1) * 1.5, 15))
        raise FetchError(f"Gave up after {self.max_retries} attempts: {url} ({last_error})")


def to_snake_case(name: object) -> str:
    text = unicodedata.normalize("NFKC", str(name)).strip()
    text = re.sub(r"\+\s*/\s*-", " plus_minus ", text)
    text = text.replace("%", " pct ").replace("#", " no ").replace("&", " and ")
    text = re.sub(r"(?<=[a-z0-9])(?=[A-Z])", "_", text)
    text = re.sub(r"[^\w]+", "_", text)
    text = re.sub(r"_+", "_", text).strip("_").lower()
    return text or "column"


def flatten_columns(columns: pd.Index) -> list[str]:
    names = []
    for column in columns:
        parts = [str(part) for part in column] if isinstance(column, tuple) else [str(column)]
        names.append(to_snake_case("_".join(part for part in parts if not part.startswith("Unnamed"))))
    seen: dict[str, int] = {}
    unique = []
    for name in names:
        seen[name] = seen.get(name, 0) + 1
        unique.append(name if seen[name] == 1 else f"{name}_{seen[name]}")
    return unique


def clean_table(table: pd.DataFrame) -> pd.DataFrame:
    df = table.copy()
    df.columns = flatten_columns(df.columns)
    df = df.dropna(how="all").dropna(axis=1, how="all")
    df = df.apply(lambda column: column.map(lambda v: v.strip() if isinstance(v, str) else v))
    df = df.loc[~(df.astype(str).apply(lambda column: column.str.strip()) == "").all(axis=1)]
    df = df.replace({"": pd.NA, "-": pd.NA, "—": pd.NA})

    for column in df.columns:
        if df[column].dtype == object or pd.api.types.is_string_dtype(df[column]):
            stripped = df[column].astype(str).str.replace(",", "", regex=False).str.rstrip("%")
            numeric = pd.to_numeric(stripped, errors="coerce")
            if numeric.notna().sum() >= 0.8 * df[column].notna().sum() and df[column].notna().any():
                df[column] = numeric
    return df.reset_index(drop=True)


def pick_table(tables: list[pd.DataFrame], index: int, match: str) -> pd.DataFrame:
    if not tables:
        raise FetchError("No HTML table found on the page")
    if match:
        lowered = match.lower()
        for table in tables:
            if lowered in table.to_string().lower():
                return table
        raise FetchError(f"No table contains the text {match!r}")
    if not 0 <= index < len(tables):
        raise FetchError(f"--table {index} is out of range, page has {len(tables)} table(s)")
    return tables[index]


def find_next_page(html: str, current_url: str, page_no: int) -> str | None:
    """Find the next page: rel=next, a numeric page link, or next-like anchor text."""
    soup = BeautifulSoup(html, "lxml")

    rel_next = soup.find("a", href=True, rel=lambda value: value and "next" in value)
    if rel_next:
        return urljoin(current_url, rel_next["href"])

    # Prefer numeric pagination: look for a link to (current page number + 1).
    parsed_current = urlparse(current_url)
    current_params = parse_qs(parsed_current.query)
    current_index = page_no
    for name in PAGE_PARAM_NAMES:
        values = current_params.get(name)
        if values and values[0].isdigit():
            current_index = int(values[0])
            break

    for anchor in soup.find_all("a", href=True):
        candidate = urljoin(current_url, anchor["href"])
        parsed = urlparse(candidate)
        if parsed.path != parsed_current.path:
            continue
        params = parse_qs(parsed.query)
        for name in PAGE_PARAM_NAMES:
            values = params.get(name)
            if values and values[0].isdigit() and int(values[0]) == current_index + 1:
                return candidate

    # Fall back to next-like anchor text ("Next", "»", "下一页" ...).
    for anchor in soup.find_all("a", href=True):
        if anchor.get_text(" ", strip=True).lower() in NEXT_LINK_TEXTS:
            candidate = urljoin(current_url, anchor["href"])
            if candidate != current_url:
                return candidate
    return None


def write_excel(path: Path, data: pd.DataFrame, meta: dict[str, object]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    meta_frame = pd.DataFrame({"key": list(meta), "value": [str(value) for value in meta.values()]})
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        data.to_excel(writer, sheet_name="data", index=False)
        meta_frame.to_excel(writer, sheet_name="meta", index=False)

    workbook = load_workbook(path)
    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2"
        for column_cells in worksheet.columns:
            longest = max((len(str(cell.value)) if cell.value is not None else 0) for cell in column_cells)
            worksheet.column_dimensions[column_cells[0].column_letter].width = min(max(11, longest + 2), 45)
    workbook["data"].auto_filter.ref = workbook["data"].dimensions
    workbook.save(path)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--url", required=True, help="Public page URL or a local HTML file")
    parser.add_argument("--pages", type=int, default=1, help="Maximum number of pages to follow (default: 1)")
    parser.add_argument("--table", type=int, default=0, help="Index of the table on the page (default: 0)")
    parser.add_argument("--match", default="", help="Pick the first table containing this text instead of --table")
    parser.add_argument("--output", type=Path, default=Path("output/table.xlsx"), help="Excel file to write")
    parser.add_argument("--delay", type=float, default=1.0, help="Seconds to wait between requests (default: 1.0)")
    parser.add_argument("--timeout", type=float, default=20.0, help="HTTP timeout in seconds")
    parser.add_argument("--max-retries", type=int, default=3)
    parser.add_argument("--ignore-robots", action="store_true", help="Skip the robots.txt check")
    args = parser.parse_args()

    fetcher = PoliteFetcher(
        timeout=args.timeout,
        max_retries=args.max_retries,
        delay=args.delay,
        respect_robots=not args.ignore_robots,
    )

    frames: list[pd.DataFrame] = []
    visited: set[str] = set()
    url: str | None = args.url
    page_no = 1

    while url and page_no <= args.pages and url not in visited:
        visited.add(url)
        html = fetcher.get_text(url)
        tables = pd.read_html(io.StringIO(html))
        table = pick_table(tables, args.table, args.match)
        frame = clean_table(table)
        frames.append(frame)
        print(f"page {page_no}: {len(frame)} rows x {len(frame.columns)} columns from {url}")
        if page_no < args.pages:
            url = find_next_page(html, url, page_no)
        page_no += 1

    data = pd.concat(frames, ignore_index=True).drop_duplicates().reset_index(drop=True)
    meta = {
        "source_url": args.url,
        "pages_fetched": len(frames),
        "rows": len(data),
        "columns": len(data.columns),
        "fetched_at_utc": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S"),
        "robots_txt_checked": not args.ignore_robots,
        "user_agent": USER_AGENT,
    }
    write_excel(args.output, data, meta)
    print(f"\nSaved {len(data)} rows to {args.output}")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except FetchError as error:
        print(f"Error: {error}", file=sys.stderr)
        sys.exit(1)
