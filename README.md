# MHP - Excel Updater

Automatically update multiple Excel files with cleaned data from CSV sources.

## Setup

```bash
pip install -r requirements.txt
```

## Usage

```bash
python excel_updater.py <source.csv> <target1.xlsx> [target2.xlsx ...]
```

### Examples

**Append cleaned CSV data to two Excel files:**
```bash
python excel_updater.py data.csv "C:\Reports\sales.xlsx" "D:\Backup\sales.xlsx"
```

**Replace all data in a specific sheet:**
```bash
python excel_updater.py data.csv report.xlsx --sheet "Q1 Data" --mode replace
```

**Append with backup, skip cleaning:**
```bash
python excel_updater.py raw.csv report.xlsx --backup --no-clean
```

### Options

| Flag | Description |
|------|-------------|
| `--sheet NAME` | Target sheet name (default: first sheet) |
| `--mode append\|replace` | Append new rows or replace all data (default: append) |
| `--no-dedup` | Skip duplicate removal |
| `--no-clean` | Skip data cleaning |
| `--backup` | Create `.bak` copy before updating |

### What gets cleaned

- Strips leading/trailing whitespace from text
- Title-cases name/city/state columns
- Parses date columns into consistent format
- Drops fully empty rows
- Fills missing values (empty string for text, 0 for numbers)
- Removes duplicate rows (keeps last occurrence)
