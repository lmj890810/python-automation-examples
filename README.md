# Python Automation Examples

Three small, runnable examples of the kind of automation work I do: cleaning messy spreadsheets, collecting public web tables into Excel, and batch-processing text with the OpenAI API. Each folder is self-contained, works on bundled synthetic sample data, and runs from the command line.

| # | Example | What it demonstrates |
|---|---------|----------------------|
| 1 | [Batch CSV cleaning](01_csv_batch_cleaning/) | pandas: normalise headers, dates and amounts, drop duplicates and empty rows, write tidy CSVs plus an Excel report |
| 2 | [Public web table → Excel](02_web_table_to_excel/) | requests + BeautifulSoup + pandas: paginated table extraction with robots.txt check, retries, rate limiting and a metadata sheet |
| 3 | [OpenAI API batch text processing](03_openai_batch_text/) | openai + pandas: batched classification with JSON object output, retries with back-off, caching and parallel workers |

## Requirements

- Python 3.10+
- `pip install -r requirements.txt`

## Quick start

```bash
# 1. Clean the bundled sample CSVs
cd 01_csv_batch_cleaning
python clean_csv.py --input sample_data --output output --unique-on email

# 2. Collect three pages of a public practice table into Excel
cd ../02_web_table_to_excel
python fetch_table_to_excel.py \
  --url "https://www.scrapethissite.com/pages/forms/" \
  --pages 3 --output output/nhl_team_stats.xlsx

# 3. Batch-classify reviews: dry run first, then with an API key
cd ../03_openai_batch_text
python batch_process.py --input sample_data/reviews.csv --text-col review \
  --task sentiment --output output/reviews_labeled.xlsx --dry-run
export OPENAI_API_KEY=sk-...
python batch_process.py --input sample_data/reviews.csv --text-col review \
  --task sentiment --output output/reviews_labeled.xlsx
```

## A note on data sources

- Example 2 points at [scrapethissite.com](https://www.scrapethissite.com/pages/forms/), a public site built for scraping practice; its `robots.txt` allows `/pages/`. The script still checks `robots.txt`, waits between requests and identifies itself.
- The examples do not log in or bypass paywalls or CAPTCHAs; bundled data is synthetic. Check a site's terms and `robots.txt` before pointing the script at it.
- All sample data in `sample_data/` is synthetic.

## 中文简介

三个独立可运行的小例子：批量清洗杂乱的 CSV / Excel、抓取公开网页表格导出 Excel、调用 OpenAI API 批量处理文本。每个目录都有自己的 README，说明用途、输入输出和运行方式；示例数据均为虚构。
