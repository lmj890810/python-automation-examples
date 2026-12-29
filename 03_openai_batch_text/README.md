# 03 · OpenAI API batch text processing

Sends a column of text to the OpenAI API in batches, gets back structured labels, and writes them next to the original rows in Excel.

## What it does

- two built-in tasks: `sentiment` (positive / neutral / negative + short reason) and `summary` (one-sentence summary)
- sends up to `--batch-size` rows per request and requests a JSON object (`response_format={"type": "json_object"}`), so one request handles many rows
- validates every reply — same ids, every field present — and retries anything malformed
- retries with exponential back-off on rate limits, timeouts, connection errors and 5xx; authentication and bad-request errors fail that batch with a clear message
- caches results in a JSONL file keyed by model + task + text, so a re-run can reuse completed results saved in the cache
- sends identical texts only once; `--workers` runs several batches in parallel
- `--dry-run` prints the prompts and the number of requests without calling the API

## Input / Output

| | |
|---|---|
| Input | `sample_data/reviews.csv` — 12 synthetic reviews (`review_id, product, review, rating`) |
| Output | `output/reviews_labeled.xlsx` — original columns + `sentiment`, `reason`, `llm_status`; a `summary` sheet with label counts |

## Run

```bash
pip install -r ../requirements.txt

# 1. Preview prompts and request count (no API calls, no key needed)
python batch_process.py --input sample_data/reviews.csv --text-col review \
  --task sentiment --output output/reviews_labeled.xlsx --dry-run

# 2. Run it for real
export OPENAI_API_KEY=sk-...
python batch_process.py --input sample_data/reviews.csv --text-col review \
  --task sentiment --output output/reviews_labeled.xlsx
```

Console:

```text
Rows: 12 | unique non-empty texts: 12 | cached: 0
Model: gpt-4o-mini | task: sentiment | requests needed: 2
  batch of 10 done (10 results cached)
  batch of 2 done (12 results cached)

Saved 12/12 labelled rows to output/reviews_labeled.xlsx
```

Output rows look like this (illustrative):

| review_id | review | sentiment | reason | llm_status |
|-----------|--------|-----------|--------|------------|
| R002 | Arrived dented and the lid leaks… | negative | Product arrived damaged and the lid leaks | ok |
| R004 | It works, but the cable is shorter… | neutral | Works but cable short and switch feels cheap | ok |
| R008 | 充电很快，续航也很长… | positive | Fast charging, long battery, comfortable | ok |

## Options

| Option | Default | Purpose |
|--------|---------|---------|
| `--input`, `--text-col` | required | CSV / Excel file and the column to process |
| `--task` | `sentiment` | `sentiment` or `summary` |
| `--output` | `output/labeled.xlsx` | `.xlsx` (with summary sheet) or `.csv` |
| `--model` | `gpt-4o-mini` | a compatible chat model supporting JSON mode; also reads `OPENAI_MODEL` |
| `--batch-size` | `10` | rows per API request |
| `--workers` | `2` | concurrent requests |
| `--max-attempts` | `3` | attempts per batch |
| `--limit` | `0` | only process the first N rows |
| `--cache` | `<output>.cache.jsonl` | cache location |
| `--dry-run` | off | print prompts, make no calls |

`OPENAI_BASE_URL` is honoured by the OpenAI SDK, so a compatible gateway can be used without code changes.

## Adding a task

Add an entry to `TASKS` in `batch_process.py` with an `instruction` and the flat `fields` you want back. Each field is written as a column; the first field is used for the `summary` sheet.

Text is sent to the API provider. Only send data you are authorized to share. The example exits with a nonzero status if any batch fails; completed batches and their results are saved.
