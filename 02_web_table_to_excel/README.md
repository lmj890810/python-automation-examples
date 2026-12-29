# 02 · Public web table → Excel

Downloads an HTML table from a public web page — following pagination if asked — cleans it with pandas and writes a formatted Excel workbook.

## What it does

- checks `robots.txt` before the first request and refuses pages that disallow automated access
- sends a descriptive User-Agent and timeout, and retries with back-off on HTTP 429 / 5xx (honours `Retry-After`)
- waits `--delay` seconds between pages
- finds the next page via `rel="next"`, numeric page links (`?page_num=2`) or "Next"-style text
- picks the table with `--table N` (default: first) or `--match "text"`
- flattens headers to `snake_case` (`Win %` → `win_pct`, `+ / -` → `plus_minus`), strips whitespace and casts numeric columns
- writes a `data` sheet and a `meta` sheet (source URL, pages fetched, rows, timestamp, user agent)

## Input / Output

| | |
|---|---|
| Input | a public page URL, or a local `.html` file (handy for offline tests) |
| Output | `output/nhl_team_stats.xlsx` — `data` sheet with 75 rows for 3 pages, `meta` sheet |

## Run

```bash
pip install -r ../requirements.txt
python fetch_table_to_excel.py \
  --url "https://www.scrapethissite.com/pages/forms/" \
  --pages 3 \
  --output output/nhl_team_stats.xlsx
```

Console:

```text
page 1: 25 rows x 8 columns from https://www.scrapethissite.com/pages/forms/
page 2: 25 rows x 8 columns from https://www.scrapethissite.com/pages/forms/?page_num=2
page 3: 25 rows x 8 columns from https://www.scrapethissite.com/pages/forms/?page_num=3

Saved 75 rows to output/nhl_team_stats.xlsx
```

Columns written: `team_name, year, wins, losses, win_pct, goals_for_gf, goals_against_ga, plus_minus`.

The demo target, [scrapethissite.com](https://www.scrapethissite.com/pages/forms/), is a public site built for scraping practice and its `robots.txt` allows `/pages/`.

## Options

| Option | Default | Purpose |
|--------|---------|---------|
| `--url` | required | page URL or local HTML file |
| `--pages` | `1` | maximum pages to follow |
| `--table` / `--match` | `0` / — | choose the table by index or by text it contains |
| `--output` | `output/table.xlsx` | Excel file to write |
| `--delay` | `1.0` | seconds between requests |
| `--timeout` | `20` | HTTP timeout in seconds |
| `--max-retries` | `3` | attempts per page |

## Scope

- Redirects are not followed; use the final URL after checking its access rules. HTML tables only. Pages that render tables with JavaScript, or that require login, cookies or CAPTCHA, are out of scope — those need browser automation such as Playwright.
- Check the target site's terms and `robots.txt` before using it.
