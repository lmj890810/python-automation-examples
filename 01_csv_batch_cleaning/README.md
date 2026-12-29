# 01 · Batch CSV cleaning

Turns a folder of messy spreadsheet exports into tidy, consistent tables, plus an Excel report showing exactly what was changed.

## What it does

For every `.csv` / `.xlsx` file in `--input`:

- reads the file as text with UTF-8 (BOM), UTF-8 and GB18030 fallback, so Chinese Excel exports open correctly
- converts column headers to `snake_case` (`" Order Date "` → `order_date`)
- trims whitespace and turns placeholders such as `N/A`, `null`, `-`, `无` into empty cells
- drops fully empty rows and columns, then exact duplicate rows
- lower-cases e-mail columns, then optionally removes rows that share the same key (`--unique-on email`)
- parses date columns to `YYYY-MM-DD` and money / percent columns to numbers (`¥1,280.00` → `1280.0`)
- leaves ID and phone columns as text, so leading zeros survive

## Input / Output

| | |
|---|---|
| Input | `sample_data/` — two synthetic exports: `orders_raw.csv`, `leads_raw.csv` |
| Output | `output/cleaned/*.csv` (UTF-8 with BOM, opens directly in Excel) and `output/cleaning_report.xlsx` (numbered sheets `table_1`, `table_2`, ... plus `summary`) |

## Run

```bash
pip install -r ../requirements.txt
python clean_csv.py --input sample_data --output output --unique-on email
```

Console:

```text
leads_raw.csv: 8 -> 5 rows, 0 duplicates, 2 key duplicates, 1 empty rows removed
orders_raw.csv: 11 -> 9 rows, 1 duplicates, 0 key duplicates, 1 empty rows removed
  note: key column(s) not in this file, de-duplication skipped: email

Cleaned CSVs: output/cleaned
Excel report: output/cleaning_report.xlsx
```

Before and after, one column of `orders_raw.csv`:

| raw | cleaned |
|-----|---------|
| `1001, 张伟 ,2024/03/05,"¥1,280.00",Paid,` | `1001, 张伟, 2024-03-05, 1280.0, Paid,` |
| `1003, 王芳, 2024-03-07, N/A, Pending, address missing` (listed twice) | kept once, `amount` left empty |
| `, , , , ,` | removed |

The `summary` sheet records rows in/out, rows removed, converted columns and columns with missing values.

## Notes

- Type detection is heuristic: all non-empty values in a column must parse, otherwise the column stays as text. Mixed percent and non-percent values also remain text.
- `--unique-on` accepts comma-separated columns; files without that column are skipped with a note in the report.
- Adjust `NULL_TOKENS`, `ID_HINTS` or `EMAIL_HINTS` at the top of `clean_csv.py` for your own data conventions.

Input files must have distinct names before the extension (for example, do not combine `leads.csv` and `leads.xlsx` in the same run).
