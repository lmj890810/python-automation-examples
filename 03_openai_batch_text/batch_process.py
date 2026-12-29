#!/usr/bin/env python3
"""Batch-process a column of text with the OpenAI API and write labelled results to Excel.

Features that make batch jobs safe to run on real data:
  * several rows per request (cheap and fast) with strict JSON output
  * retries with exponential back-off on rate limits / timeouts / server errors
  * a JSONL cache so completed and saved results can be reused
  * identical texts are sent once, no matter how many rows contain them
  * --dry-run shows the prompts and request count without calling the API

Usage:
    export OPENAI_API_KEY=sk-...
    python batch_process.py --input sample_data/reviews.csv --text-col review \
        --task sentiment --output output/reviews_labeled.xlsx

    python batch_process.py --input sample_data/reviews.csv --text-col review \
        --task sentiment --dry-run
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import openai
import pandas as pd
from openai import OpenAI
from openpyxl import load_workbook

DEFAULT_MODEL = "gpt-4o-mini"

TASKS: dict[str, dict[str, object]] = {
    "sentiment": {
        "instruction": (
            "Classify the sentiment of each customer review as positive, neutral or negative, "
            "and give a short reason. Write the reason in the same language as the review."
        ),
        "fields": {
            "sentiment": "one of: positive | neutral | negative",
            "reason": "short reason, at most 20 words",
        },
    },
    "summary": {
        "instruction": (
            "Summarise each item in one sentence, keeping the key facts. "
            "Write the summary in the same language as the text."
        ),
        "fields": {
            "summary": "one-sentence summary, at most 25 words",
        },
    },
}

SYSTEM_PROMPT = (
    "You are a precise text-processing assistant. "
    "Reply with a JSON object only, in the form {\"results\": [{\"id\": <int>, ...}]}. "
    "Return exactly one result for every input item, using the same ids. Do not add commentary."
)

RETRYABLE_ERRORS = (
    openai.RateLimitError,
    openai.APITimeoutError,
    openai.APIConnectionError,
    openai.InternalServerError,
)


def read_table(path: Path) -> pd.DataFrame:
    if path.suffix.lower() == ".xlsx":
        return pd.read_excel(path, dtype=str, keep_default_na=False)
    last_error: Exception | None = None
    for encoding in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return pd.read_csv(path, dtype=str, keep_default_na=False, encoding=encoding)
        except UnicodeDecodeError as exc:
            last_error = exc
    raise ValueError(f"Could not decode {path.name} as UTF-8 or GB18030") from last_error


def chunked(items: list, size: int) -> list[list]:
    return [items[index : index + size] for index in range(0, len(items), size)]


def cache_key(model: str, task: str, text: str) -> str:
    payload = f"{model}\x1f{task}\x1f{text}".encode("utf-8")
    return hashlib.sha256(payload).hexdigest()


def load_cache(path: Path) -> dict[str, dict]:
    cache: dict[str, dict] = {}
    if path.exists():
        for line in path.read_text(encoding="utf-8").splitlines():
            if line.strip():
                record = json.loads(line)
                cache[record["key"]] = record["result"]
    return cache


def save_cache(path: Path, cache: dict[str, dict]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as handle:
        for key, result in cache.items():
            handle.write(json.dumps({"key": key, "result": result}, ensure_ascii=False) + "\n")


def build_messages(task: str, items: list[dict]) -> tuple[str, str]:
    spec = TASKS[task]
    user_payload = {
        "task": spec["instruction"],
        "fields": spec["fields"],
        "items": items,
    }
    return SYSTEM_PROMPT, json.dumps(user_payload, ensure_ascii=False)


def parse_results(raw: str, expected_ids: list[int], task: str) -> dict[int, dict]:
    payload = json.loads(raw)
    results = payload.get("results") if isinstance(payload, dict) else payload
    if not isinstance(results, list):
        raise ValueError("Model reply has no 'results' list")
    parsed: dict[int, dict] = {}
    for item in results:
        if isinstance(item, dict) and isinstance(item.get("id"), int):
            parsed[item["id"]] = item
    missing = [item_id for item_id in expected_ids if item_id not in parsed]
    if missing:
        raise ValueError(f"Model reply is missing ids: {missing[:5]}")
    for item in parsed.values():
        for field in TASKS[task]["fields"]:
            if field not in item:
                raise ValueError(f"Model reply is missing field '{field}'")
    return {item_id: parsed[item_id] for item_id in expected_ids}


def request_results(
    client: OpenAI, model: str, task: str, items: list[dict], max_attempts: int
) -> dict[int, dict]:
    system_prompt, user_prompt = build_messages(task, items)
    last_error: Exception | None = None

    for attempt in range(1, max_attempts + 1):
        try:
            response = client.chat.completions.create(
                model=model,
                temperature=0,
                response_format={"type": "json_object"},
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
            )
            content = response.choices[0].message.content or ""
            return parse_results(content, [item["id"] for item in items], task)
        except openai.AuthenticationError as exc:
            raise RuntimeError("OpenAI rejected the API key. Check OPENAI_API_KEY.") from exc
        except openai.BadRequestError as exc:
            raise RuntimeError(f"OpenAI rejected the request: {exc.message}") from exc
        except RETRYABLE_ERRORS + (json.JSONDecodeError, ValueError) as exc:
            last_error = exc
            if attempt < max_attempts:
                wait = min(2 ** (attempt - 1), 20) + 0.1 * attempt
                print(f"  attempt {attempt} failed ({type(exc).__name__}), retrying in {wait:.1f}s")
                time.sleep(wait)
    raise RuntimeError(f"Request failed after {max_attempts} attempts: {last_error}")


def write_output(path: Path, data: pd.DataFrame, task: str, model: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    first_field = next(iter(TASKS[task]["fields"]))  # type: ignore[arg-type]
    summary = (
        data.loc[data[first_field].astype(str) != "", first_field]
        .value_counts()
        .rename_axis(first_field)
        .reset_index(name="rows")
    )

    if path.suffix.lower() == ".csv":
        data.to_csv(path, index=False, encoding="utf-8-sig")
        return

    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        data.to_excel(writer, sheet_name="data", index=False)
        summary.to_excel(writer, sheet_name="summary", index=False)

    workbook = load_workbook(path)
    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2"
        for column_cells in worksheet.columns:
            longest = max((len(str(cell.value)) if cell.value is not None else 0) for cell in column_cells)
            worksheet.column_dimensions[column_cells[0].column_letter].width = min(max(12, longest + 2), 60)
    workbook["data"].auto_filter.ref = workbook["data"].dimensions
    workbook.save(path)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--input", type=Path, required=True, help="CSV or Excel file with a text column")
    parser.add_argument("--text-col", required=True, help="Name of the column that contains the text")
    parser.add_argument("--task", choices=sorted(TASKS), default="sentiment")
    parser.add_argument("--output", type=Path, default=Path("output/labeled.xlsx"), help=".xlsx or .csv")
    parser.add_argument("--model", default=os.getenv("OPENAI_MODEL", DEFAULT_MODEL))
    parser.add_argument("--batch-size", type=int, default=10, help="Rows per API request (default: 10)")
    parser.add_argument("--workers", type=int, default=2, help="Concurrent requests (default: 2)")
    parser.add_argument("--max-attempts", type=int, default=3, help="Attempts per batch (default: 3)")
    parser.add_argument("--limit", type=int, default=0, help="Only process the first N rows (0 = all)")
    parser.add_argument("--cache", type=Path, default=None, help="JSONL cache path (default: <output>.cache.jsonl)")
    parser.add_argument("--dry-run", action="store_true", help="Show prompts and request count, do not call the API")
    args = parser.parse_args()

    df = read_table(args.input)
    if args.text_col not in df.columns:
        raise SystemExit(f"Column '{args.text_col}' not found. Available: {', '.join(map(str, df.columns))}")
    if args.limit > 0:
        df = df.head(args.limit).copy()

    output_fields = set(TASKS[args.task]["fields"]) | {"llm_status"}
    collisions = output_fields.intersection(df.columns)
    if collisions:
        raise SystemExit(f"Input already has output column(s): {', '.join(sorted(collisions))}; rename them first.")
    if args.batch_size < 1 or args.workers < 1 or args.max_attempts < 1:
        parser.error("--batch-size, --workers and --max-attempts must be positive")

    texts = df[args.text_col].fillna("").astype(str).str.strip()
    unique_texts = list(dict.fromkeys(text for text in texts if text))
    text_to_id = {text: index for index, text in enumerate(unique_texts)}

    cache_path = args.cache or args.output.with_suffix(args.output.suffix + ".cache.jsonl")
    cache = load_cache(cache_path)
    pending = [text for text in unique_texts if cache_key(args.model, args.task, text) not in cache]
    batches = chunked(pending, max(1, args.batch_size))

    print(f"Rows: {len(df)} | unique non-empty texts: {len(unique_texts)} | cached: {len(unique_texts) - len(pending)}")
    print(f"Model: {args.model} | task: {args.task} | requests needed: {len(batches)}")

    if args.dry_run:
        if pending:
            system_prompt, user_prompt = build_messages(
                args.task, [{"id": text_to_id[text], "text": text} for text in pending[:2]]
            )
            print("\n--- system prompt ---\n" + system_prompt)
            print("\n--- first user message (truncated to 2 items) ---\n" + user_prompt[:900])
        print("\nDry run: no API calls made.")
        return

    if pending and not os.getenv("OPENAI_API_KEY"):
        raise SystemExit("OPENAI_API_KEY is not set. Export it first, or run with --dry-run to preview.")

    failures: list[str] = []
    if pending:
        client = OpenAI(max_retries=0)
        with ThreadPoolExecutor(max_workers=max(1, args.workers)) as pool:
            futures = {
                pool.submit(
                    request_results,
                    client,
                    args.model,
                    args.task,
                    [{"id": text_to_id[text], "text": text} for text in batch],
                    args.max_attempts,
                ): batch
                for batch in batches
            }
            for future in as_completed(futures):
                batch = futures[future]
                try:
                    results = future.result()
                except Exception as error:  # keep going: other batches may succeed
                    failures.extend(batch)
                    print(f"  batch of {len(batch)} failed: {error}")
                    continue
                for text in batch:
                    cache[cache_key(args.model, args.task, text)] = results[text_to_id[text]]
                print(f"  batch of {len(batch)} done ({len(cache)} results cached)")
        save_cache(cache_path, cache)

    id_to_result: dict[int, dict] = {}
    for text in unique_texts:
        result = cache.get(cache_key(args.model, args.task, text))
        if result:
            id_to_result[text_to_id[text]] = result

    fields = list(TASKS[args.task]["fields"])  # type: ignore[arg-type]
    for field in fields:
        df[field] = [
            id_to_result.get(text_to_id.get(text, -1), {}).get(field, "") if text else ""
            for text in texts
        ]
    df["llm_status"] = [
        "" if not text else ("ok" if text_to_id[text] in id_to_result else "failed") for text in texts
    ]

    write_output(args.output, df, args.task, args.model)
    done = int((df["llm_status"] == "ok").sum())
    print(f"\nSaved {done}/{len(df)} labelled rows to {args.output}")
    if failures:
        print(f"{len(failures)} unique text(s) failed and were left empty; re-run to retry them.")
        raise SystemExit(1)


if __name__ == "__main__":
    main()
