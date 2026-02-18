# CLAUDE.md

This file provides guidance for AI assistants working in this repository.

## Project Overview

**Loop Habit Tracker Excel Analyzer** — a single-file Python CLI tool that converts CSV exports from the [Loop Habit Tracker](https://github.com/iSoron/uhabits) Android app into multi-sheet Excel workbooks with statistics tables and charts.

## Repository Structure

```
.
├── habit_analyzer.py    # Entire application — single script, no packages
├── requirements.txt     # pandas>=2.0.0, openpyxl>=3.1.0
├── sample_habits.csv    # Example CSV in Loop Habit Tracker export format
├── README.md            # End-user setup guide (beginner-friendly)
├── .gitignore           # Excludes *_analysis.xlsx, *.xlsx, venv/, __pycache__/, IDE dirs
└── CLAUDE.md            # This file
```

Generated `.xlsx` output files are gitignored and never committed.

## Architecture

The entire application lives in `habit_analyzer.py` as a flat sequence of functions with a `main()` entry point. There are no packages, modules, classes, or subfolders.

### Data Flow

```
CSV file
  └─> load_and_clean_data()        # pandas DataFrame, 0/1 per habit per day
        ├─> create_long_format_table()   # long-form: Date | Habit | Completed
        └─> calculate_statistics()       # per-habit summary stats
              └─> create_excel_report()  # writes {input}_analysis.xlsx
```

### Functions

| Function | Purpose |
|---|---|
| `parse_entry_value(entry_str)` | Parses `Entry(timestamp=..., value=N)` strings; value>=2 → 1 (done), else 0 |
| `load_and_clean_data(csv_file)` | Reads CSV, identifies habit columns, calls `parse_entry_value`, sorts ascending by date |
| `create_long_format_table(df, habit_columns)` | Pivots wide data to long format (one row per date×habit) |
| `calculate_statistics(df, habit_columns)` | Computes total days, days completed, completion rate %, current streak, longest streak |
| `add_line_chart(...)` | Adds an openpyxl `LineChart` to a worksheet |
| `add_bar_chart(...)` | Adds an openpyxl `BarChart` (column type) to a worksheet |
| `style_header(worksheet, row)` | Applies blue (#366092) fill, white bold text, centered alignment to a header row |
| `create_excel_report(...)` | Orchestrates writing all 4 sheets and charts with `pd.ExcelWriter` |
| `main()` | Entry point; reads `sys.argv[1]` or prompts user; calls the pipeline |

### Excel Output Structure

The output file is `{input_csv_basename}_analysis.xlsx` with four sheets:

| Sheet | Contents |
|---|---|
| **Summary** | Stats table (habit, total days, days completed, completion %, current streak, longest streak) + bar chart comparing completion rates |
| **All Records** | Long-format table: `Date \| Habit \| Completed` (Yes/No) |
| **Daily Data** | Wide-format table: `Date \| Habit1 \| Habit2 \| ...` (0/1 values) |
| **Habit Trends** | Same wide data + one line chart per habit, laid out in a 2-column grid |

## CSV Input Format

Loop Habit Tracker exports CSVs in this format:

```
Date,Exercise,Reading,Meditation
2024-12-03,"Entry(timestamp=2024-12-03, value=2)","Entry(timestamp=2024-12-03, value=0)",...
```

- The `Date` column is always present (YYYY-MM-DD).
- All other non-empty, non-`Unnamed:` columns are treated as habits.
- `value=2` (or higher) → completed (1); `value=0` or `value=1` → not completed (0).

## Development Setup

```bash
# Install dependencies
pip install pandas openpyxl
# or: pip install -r requirements.txt

# Run the tool
python habit_analyzer.py sample_habits.csv

# Interactive mode (prompts for file path)
python habit_analyzer.py
```

**Python version**: 3.x (no version pin; standard library + pandas + openpyxl).

## Key Conventions

- **Single-file design**: Keep all logic in `habit_analyzer.py`. Do not introduce packages or split into multiple files unless explicitly requested.
- **No tests**: There is no test suite. The `sample_habits.csv` file serves as a manual smoke-test input.
- **No linter config**: No `pyproject.toml`, `setup.cfg`, or `.flake8`. Follow PEP 8 style when adding code.
- **Warnings suppressed**: `warnings.filterwarnings('ignore')` silences pandas/openpyxl deprecation warnings globally at import time.
- **Console output uses emoji**: The CLI progress messages use emoji (📂, ✓, ✅, 📊, 📋, 📈). Maintain this style when adding new output.
- **Column width auto-adjustment**: Every sheet iterates columns and sets `column_dimensions[letter].width` to `max_content_length + 2`. Replicate this pattern for any new sheets.
- **Chart positioning**: Line charts in the Habit Trends sheet alternate columns H and T, incrementing 16 rows per pair (`row = 2 + (idx // 2) * 16`).
- **Output filename convention**: `{os.path.splitext(input)[0]}_analysis.xlsx` — always derived from the input path.
- **Error handling**: Use `sys.exit(1)` for fatal errors (file not found, bad CSV). No custom exception classes.
- **gitignore**: Never commit `.xlsx` files. They are excluded by `.gitignore`.

## Dependencies

| Package | Version | Use |
|---|---|---|
| `pandas` | >=2.0.0 | CSV reading, DataFrame manipulation, `ExcelWriter` |
| `openpyxl` | >=3.1.0 | Excel writing, chart creation, cell styling |

Both are required at runtime. `openpyxl` import failure causes an immediate `sys.exit(1)` with a helpful message (see `habit_analyzer.py:15-23`).

## Common Tasks

### Add a new statistic to the Summary sheet

1. Update `calculate_statistics()` (`habit_analyzer.py:103`) to compute the new value and add it to the `stats` dict.
2. The new column will automatically appear in the Summary sheet since `stats_df.to_excel(...)` writes all columns.
3. Update the bar chart cell reference if needed (`habit_analyzer.py:218-220`).

### Add a new Excel sheet

1. Add the sheet after `stats_df.to_excel(...)` inside the `with pd.ExcelWriter(...) as writer:` block in `create_excel_report()` (`habit_analyzer.py:192`).
2. Call `style_header()` on row 1.
3. Apply the column-width auto-adjustment loop.

### Support a different CSV format

Modify `parse_entry_value()` (`habit_analyzer.py:26`) to handle additional entry string formats. The function returns 0 or 1 and is called per-cell in `load_and_clean_data()`.

### Test with sample data

```bash
python habit_analyzer.py sample_habits.csv
# Produces: sample_habits_analysis.xlsx
```
