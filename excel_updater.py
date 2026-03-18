#!/usr/bin/env python3
"""
Automatically update multiple Excel files with cleaned data from a CSV source.

Usage:
    python excel_updater.py <source.csv> <target1.xlsx> [target2.xlsx ...]

Options:
    --sheet NAME        Target sheet name (default: first sheet, or 'Sheet1' for new)
    --mode append|replace  How to update: append new rows or replace all data (default: append)
    --no-dedup          Skip duplicate removal
    --no-clean          Skip data cleaning
    --backup            Create .bak copy of each target before updating
"""

import argparse
import shutil
import sys
from pathlib import Path

import pandas as pd


def clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Clean messy data: normalize formatting, handle missing values, remove duplicates."""
    df = df.copy()

    # Strip whitespace from string columns
    for col in df.select_dtypes(include=["object"]).columns:
        df[col] = df[col].str.strip()

    # Normalize capitalization: title-case for likely name columns, else leave as-is
    name_hints = {"name", "first", "last", "city", "state", "country"}
    for col in df.select_dtypes(include=["object"]).columns:
        if any(hint in col.lower() for hint in name_hints):
            df[col] = df[col].str.title()

    # Try to parse date-like columns
    for col in df.columns:
        if "date" in col.lower() or "time" in col.lower():
            try:
                df[col] = pd.to_datetime(df[col], infer_datetime_format=True)
            except (ValueError, TypeError):
                pass

    # Drop fully empty rows
    df = df.dropna(how="all")

    # Fill missing values: empty string for text, 0 for numbers
    for col in df.columns:
        if df[col].dtype == "object":
            df[col] = df[col].fillna("")
        elif pd.api.types.is_numeric_dtype(df[col]):
            df[col] = df[col].fillna(0)

    return df


def remove_duplicates(df: pd.DataFrame) -> pd.DataFrame:
    """Remove duplicate rows, keeping the last occurrence."""
    before = len(df)
    df = df.drop_duplicates(keep="last")
    removed = before - len(df)
    if removed > 0:
        print(f"  Removed {removed} duplicate row(s)")
    return df


def read_source(csv_path: str) -> pd.DataFrame:
    """Read the source CSV file."""
    path = Path(csv_path)
    if not path.exists():
        print(f"Error: Source file not found: {csv_path}", file=sys.stderr)
        sys.exit(1)
    if path.suffix.lower() not in (".csv", ".tsv"):
        print(f"Error: Source must be a .csv or .tsv file, got: {path.suffix}", file=sys.stderr)
        sys.exit(1)

    sep = "\t" if path.suffix.lower() == ".tsv" else ","
    df = pd.read_csv(path, sep=sep)
    print(f"Read {len(df)} rows from {csv_path}")
    return df


def update_excel(
    target_path: str,
    new_data: pd.DataFrame,
    sheet_name: str | None,
    mode: str,
    backup: bool,
) -> None:
    """Update a single Excel file with the cleaned data."""
    path = Path(target_path)

    if backup and path.exists():
        bak = path.with_suffix(path.suffix + ".bak")
        shutil.copy2(path, bak)
        print(f"  Backup saved: {bak}")

    if mode == "replace" or not path.exists():
        # Write fresh
        target_sheet = sheet_name or "Sheet1"
        new_data.to_excel(path, sheet_name=target_sheet, index=False)
        action = "Created" if not path.exists() else "Replaced"
        print(f"  {action} {path} ({len(new_data)} rows)")
    else:
        # Append to existing
        target_sheet = sheet_name  # None means first sheet
        existing = pd.read_excel(path, sheet_name=target_sheet or 0)
        combined = pd.concat([existing, new_data], ignore_index=True)
        # Deduplicate the combined result
        combined = combined.drop_duplicates(keep="last")

        # Determine actual sheet name for writing
        write_sheet = target_sheet or existing.attrs.get("sheet_name", "Sheet1")
        if not target_sheet:
            # Read actual sheet name from file
            xl = pd.ExcelFile(path)
            write_sheet = xl.sheet_names[0]
            xl.close()

        combined.to_excel(path, sheet_name=write_sheet, index=False)
        added = len(combined) - len(existing)
        print(f"  Updated {path}: {len(existing)} -> {len(combined)} rows (+{added} new)")


def main():
    parser = argparse.ArgumentParser(
        description="Update multiple Excel files with cleaned CSV data."
    )
    parser.add_argument("source", help="Path to source CSV file")
    parser.add_argument("targets", nargs="+", help="Path(s) to target Excel file(s)")
    parser.add_argument("--sheet", default=None, help="Target sheet name (default: first sheet)")
    parser.add_argument(
        "--mode",
        choices=["append", "replace"],
        default="append",
        help="append: add new rows; replace: overwrite (default: append)",
    )
    parser.add_argument("--no-dedup", action="store_true", help="Skip duplicate removal")
    parser.add_argument("--no-clean", action="store_true", help="Skip data cleaning")
    parser.add_argument("--backup", action="store_true", help="Backup targets before updating")

    args = parser.parse_args()

    # Read source
    df = read_source(args.source)

    # Clean
    if not args.no_clean:
        print("Cleaning data...")
        df = clean_dataframe(df)

    # Deduplicate
    if not args.no_dedup:
        df = remove_duplicates(df)

    print(f"Final cleaned data: {len(df)} rows, {len(df.columns)} columns\n")

    # Update each target
    for target in args.targets:
        print(f"Updating: {target}")
        update_excel(target, df, args.sheet, args.mode, args.backup)
        print()

    print("Done.")


if __name__ == "__main__":
    main()
