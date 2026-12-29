#!/usr/bin/env python3
"""Batch-clean messy CSV / Excel exports into tidy tables plus an Excel report.

For every .csv / .xlsx file in an input folder the script:
  1. reads it (UTF-8 with BOM, UTF-8, or GB18030 for Chinese Excel exports)
  2. normalises column names to snake_case
  3. trims whitespace and turns placeholders (N/A, null, -, 无 ...) into empty cells
  4. drops fully empty rows / columns and exact duplicate rows
  5. parses date columns to YYYY-MM-DD and money / percent columns to numbers
  6. lower-cases e-mail columns
  7. optionally removes duplicate rows on key columns, e.g. --unique-on email

Outputs:
  <output>/cleaned/<name>.csv     one tidy CSV per input file (UTF-8 with BOM, opens in Excel)
  <output>/cleaning_report.xlsx   one sheet per cleaned table + a "summary" sheet

Usage:
    python clean_csv.py --input sample_data --output output
    python clean_csv.py --input sample_data --output output --unique-on email
"""

from __future__ import annotations

import argparse
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

SUPPORTED_SUFFIXES = {".csv", ".xlsx"}
NULL_TOKENS = {"", "na", "n/a", "null", "none", "nan", "-", "--", "—", "无", "暂无", "空"}

# Columns whose name suggests an identifier or phone number are never cast to numbers.
ID_HINTS = ("_id", "id_", "phone", "mobile", "tel", "zip", "postcode", "手机", "电话", "邮编")
EMAIL_HINTS = ("email", "mail", "邮箱", "邮件")

DATE_LIKE = re.compile(
    r"^\s*(\d{4}[-/.年]\d{1,2}[-/.月]\d{1,2}日?|\d{1,2}[-/]\d{1,2}[-/]\d{4}|\d{4}年\d{1,2}月\d{1,2}日)\s*$"
)
CURRENCY_AND_SEPARATORS = re.compile(r"[¥￥$€£,\s]")


@dataclass
class FileReport:
    file: str
    rows_in: int = 0
    rows_out: int = 0
    empty_rows_removed: int = 0
    duplicate_rows_removed: int = 0
    duplicate_key_rows_removed: int = 0
    empty_columns_removed: int = 0
    renamed_columns: list[str] = field(default_factory=list)
    date_columns: list[str] = field(default_factory=list)
    numeric_columns: list[str] = field(default_factory=list)
    missing_cells: dict[str, int] = field(default_factory=dict)
    notes: str = ""

    def as_row(self) -> dict[str, object]:
        return {
            "file": self.file,
            "rows_in": self.rows_in,
            "rows_out": self.rows_out,
            "empty_rows_removed": self.empty_rows_removed,
            "duplicate_rows_removed": self.duplicate_rows_removed,
            "duplicate_key_rows_removed": self.duplicate_key_rows_removed,
            "empty_columns_removed": self.empty_columns_removed,
            "date_columns_converted": ", ".join(self.date_columns),
            "numeric_columns_converted": ", ".join(self.numeric_columns),
            "columns_with_missing_values": ", ".join(
                f"{name} ({count})" for name, count in self.missing_cells.items()
            ),
            "renamed_columns": "; ".join(self.renamed_columns),
            "notes": self.notes,
        }


def read_table(path: Path) -> pd.DataFrame:
    """Read a CSV or Excel file as strings so no data is silently mangled."""
    if path.suffix.lower() == ".xlsx":
        return pd.read_excel(path, dtype=str, keep_default_na=False)
    last_error: Exception | None = None
    for encoding in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return pd.read_csv(path, dtype=str, keep_default_na=False, encoding=encoding)
        except UnicodeDecodeError as exc:  # try the next encoding
            last_error = exc
    raise ValueError(f"Could not decode {path.name} as UTF-8 or GB18030") from last_error


def to_snake_case(name: object) -> str:
    text = unicodedata.normalize("NFKC", str(name)).strip()
    text = re.sub(r"(?<=[a-z0-9])(?=[A-Z])", "_", text)  # camelCase -> camel_Case
    text = re.sub(r"[^\w]+", "_", text)
    text = re.sub(r"_+", "_", text).strip("_").lower()
    return text or "column"


def unique_names(names: list[str]) -> list[str]:
    seen: set[str] = set()
    result: list[str] = []
    for name in names:
        candidate, suffix = name, 1
        while candidate in seen:
            suffix += 1
            candidate = f"{name}_{suffix}"
        seen.add(candidate)
        result.append(candidate)
    return result


def clean_cell(value: object) -> object:
    if isinstance(value, str):
        text = value.strip()
        return "" if text.lower() in NULL_TOKENS else text
    return value


def parse_dates(series: pd.Series) -> pd.Series | None:
    """Convert to YYYY-MM-DD only when every non-empty cell is a valid date."""
    present = series[series != ""]
    if present.empty:
        return None
    if not present.str.match(DATE_LIKE).all():
        return None
    parsed = pd.to_datetime(series.mask(series == "", pd.NA), errors="coerce", format="mixed")
    if parsed.notna().sum() != len(present):
        return None
    return parsed.dt.strftime("%Y-%m-%d").fillna("")


def parse_numbers(series: pd.Series) -> pd.Series | None:
    """Convert only when all non-empty values are numeric and percentages are consistent."""
    present = series[series != ""]
    if present.empty:
        return None
    percents = present.str.strip().str.endswith("%")
    if percents.any() and not percents.all():
        return None
    is_percent = percents.all()
    stripped = present.str.replace(CURRENCY_AND_SEPARATORS, "", regex=True).str.rstrip("%")
    if not pd.to_numeric(stripped, errors="coerce").notna().all():
        return None
    full = series.mask(series == "", pd.NA).str.replace(CURRENCY_AND_SEPARATORS, "", regex=True)
    full = full.str.rstrip("%")
    numbers = pd.to_numeric(full, errors="coerce")
    if is_percent:
        numbers = (numbers / 100).round(6)
    return numbers


def clean_dataframe(
    raw: pd.DataFrame, file_name: str, unique_on: list[str] | None = None
) -> tuple[pd.DataFrame, FileReport]:
    report = FileReport(file=file_name, rows_in=len(raw))
    df = raw.copy()

    original_columns = list(df.columns)
    new_columns = unique_names([to_snake_case(column) for column in original_columns])
    report.renamed_columns = [
        f"{old!r} -> {new}" for old, new in zip(original_columns, new_columns) if str(old) != new
    ]
    df.columns = new_columns

    # Trim text and turn placeholder values into empty cells.
    df = df.apply(lambda column: column.map(clean_cell))

    # Lower-case e-mail columns before de-duplication so case variants collapse.
    for column in df.columns:
        if any(hint in column for hint in EMAIL_HINTS):
            df[column] = df[column].str.strip().str.lower()

    # Drop rows where every cell is empty, then columns where every cell is empty.
    rows_before = len(df)
    df = df.loc[~(df == "").all(axis=1)]
    report.empty_rows_removed = rows_before - len(df)

    columns_before = len(df.columns)
    df = df.loc[:, ~(df == "").all(axis=0)]
    report.empty_columns_removed = columns_before - len(df.columns)

    # Exact duplicate rows.
    duplicate_mask = df.duplicated(keep="first")
    report.duplicate_rows_removed = int(duplicate_mask.sum())
    df = df.loc[~duplicate_mask].reset_index(drop=True)

    # Optional: duplicate rows that share the same key values (e.g. the same e-mail).
    if unique_on:
        missing_keys = [key for key in unique_on if key not in df.columns]
        if missing_keys:
            report.notes = f"key column(s) not in this file, de-duplication skipped: {', '.join(missing_keys)}"
        else:
            has_key = df[unique_on].ne("").all(axis=1)
            key_duplicate = has_key & df.duplicated(subset=unique_on, keep="first")
            report.duplicate_key_rows_removed = int(key_duplicate.sum())
            df = df.loc[~key_duplicate].reset_index(drop=True)

    report.missing_cells = {
        column: int((df[column] == "").sum())
        for column in df.columns
        if (df[column] == "").any()
    }

    for column in df.columns:
        if any(hint in column for hint in EMAIL_HINTS):
            continue
        if column == "id" or any(hint in column for hint in ID_HINTS):
            continue
        dates = parse_dates(df[column])
        if dates is not None:
            df[column] = dates
            report.date_columns.append(column)
            continue
        numbers = parse_numbers(df[column])
        if numbers is not None:
            df[column] = numbers
            report.numeric_columns.append(column)

    report.rows_out = len(df)
    return df, report


def write_excel(path: Path, frames: dict[str, pd.DataFrame], reports: list[FileReport]) -> None:
    summary = pd.DataFrame([report.as_row() for report in reports])
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="summary", index=False)
        for index, frame in enumerate(frames.values(), start=1):
            frame.to_excel(writer, sheet_name=f"table_{index}", index=False)

    workbook = load_workbook(path)
    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2"
        for column_cells in worksheet.columns:
            longest = max((len(str(cell.value)) if cell.value is not None else 0) for cell in column_cells)
            worksheet.column_dimensions[column_cells[0].column_letter].width = min(max(12, longest + 2), 48)
    workbook.save(path)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--input", type=Path, required=True, help="Folder with raw .csv / .xlsx files")
    parser.add_argument("--output", type=Path, default=Path("output"), help="Folder for cleaned files and report")
    parser.add_argument(
        "--unique-on",
        default="",
        help="Comma-separated key columns; rows with the same non-empty key are de-duplicated (e.g. email)",
    )
    args = parser.parse_args()
    unique_on = [column.strip() for column in args.unique_on.split(",") if column.strip()]

    input_files = sorted(
        path for path in args.input.iterdir() if path.is_file() and path.suffix.lower() in SUPPORTED_SUFFIXES
    )
    if not input_files:
        raise SystemExit(f"No .csv / .xlsx files found in {args.input}")

    stems = [path.stem.casefold() for path in input_files]
    if len(stems) != len(set(stems)):
        raise SystemExit("Input file names must have distinct stems, including across CSV and XLSX files.")

    cleaned_dir = args.output / "cleaned"
    cleaned_dir.mkdir(parents=True, exist_ok=True)

    frames: dict[str, pd.DataFrame] = {}
    reports: list[FileReport] = []
    for path in input_files:
        cleaned, report = clean_dataframe(read_table(path), path.name, unique_on=unique_on)
        cleaned.to_csv(cleaned_dir / f"{path.stem}_clean.csv", index=False, encoding="utf-8-sig")
        frames[path.stem] = cleaned
        reports.append(report)
        print(
            f"{path.name}: {report.rows_in} -> {report.rows_out} rows, "
            f"{report.duplicate_rows_removed} duplicates, "
            f"{report.duplicate_key_rows_removed} key duplicates, "
            f"{report.empty_rows_removed} empty rows removed"
        )
        if report.notes:
            print(f"  note: {report.notes}")

    report_path = args.output / "cleaning_report.xlsx"
    write_excel(report_path, frames, reports)
    print(f"\nCleaned CSVs: {cleaned_dir}")
    print(f"Excel report: {report_path}")


if __name__ == "__main__":
    main()
