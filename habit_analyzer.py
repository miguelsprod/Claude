#!/usr/bin/env python3
"""
Loop Habit Tracker Excel Analyzer
Creates Excel spreadsheets with tables and graphs from Loop Habit Tracker CSV exports.
"""

import pandas as pd
import re
import sys
import os
from datetime import datetime
import warnings
warnings.filterwarnings('ignore')

try:
    import openpyxl
    from openpyxl.chart import LineChart, BarChart, Reference
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except ImportError:
    print("ERROR: Required package 'openpyxl' not found.")
    print("Please run: pip install openpyxl pandas")
    sys.exit(1)


def parse_entry_value(entry_str):
    """
    Parse Loop Habit Tracker entry format.
    Example: "Entry(timestamp=2025-01-15, value=2)" -> 2
    """
    if pd.isna(entry_str) or entry_str == '':
        return 0

    # Extract value from Entry(...) format
    match = re.search(r'value=(\d+)', str(entry_str))
    if match:
        value = int(match.group(1))
        # Convert to 1 (completed) or 0 (not completed)
        return 1 if value >= 2 else 0

    return 0


def load_and_clean_data(csv_file):
    """Load and clean the Loop Habit Tracker CSV export."""
    print(f"📂 Loading CSV file: {csv_file}")

    try:
        # Read the CSV file
        df = pd.read_csv(csv_file)

        # Get habit names (all columns except 'Date' and empty/unnamed columns)
        habit_columns = [col for col in df.columns
                        if col.lower() != 'date'
                        and col.strip() != ''
                        and not col.startswith('Unnamed:')]

        if not habit_columns:
            print("ERROR: No habit columns found in CSV file!")
            sys.exit(1)

        print(f"✓ Found {len(habit_columns)} habits: {', '.join(habit_columns)}")

        # Convert Date column to datetime
        df['Date'] = pd.to_datetime(df['Date'])

        # Parse all habit columns
        for habit in habit_columns:
            df[habit] = df[habit].apply(parse_entry_value)

        # Sort by date (oldest first)
        df = df.sort_values('Date').reset_index(drop=True)

        print(f"✓ Loaded {len(df)} days of data from {df['Date'].min().date()} to {df['Date'].max().date()}")

        return df, habit_columns

    except FileNotFoundError:
        print(f"ERROR: File not found: {csv_file}")
        print("Please check the file path and try again.")
        sys.exit(1)
    except Exception as e:
        print(f"ERROR: Failed to read CSV file: {e}")
        sys.exit(1)


def create_long_format_table(df, habit_columns):
    """Create a long-format table with Date/Habit/Completed columns."""
    records = []

    for _, row in df.iterrows():
        date = row['Date'].date()
        for habit in habit_columns:
            records.append({
                'Date': date,
                'Habit': habit,
                'Completed': 'Yes' if row[habit] == 1 else 'No'
            })

    return pd.DataFrame(records)


def calculate_statistics(df, habit_columns):
    """Calculate statistics for each habit."""
    stats = []

    for habit in habit_columns:
        total_days = len(df)
        completed_days = df[habit].sum()
        completion_rate = (completed_days / total_days * 100) if total_days > 0 else 0

        # Calculate current streak
        current_streak = 0
        for value in reversed(df[habit].values):
            if value == 1:
                current_streak += 1
            else:
                break

        # Calculate longest streak
        longest_streak = 0
        temp_streak = 0
        for value in df[habit].values:
            if value == 1:
                temp_streak += 1
                longest_streak = max(longest_streak, temp_streak)
            else:
                temp_streak = 0

        stats.append({
            'Habit': habit,
            'Total Days': total_days,
            'Days Completed': int(completed_days),
            'Completion Rate (%)': round(completion_rate, 1),
            'Current Streak': current_streak,
            'Longest Streak': longest_streak
        })

    return pd.DataFrame(stats)


def add_line_chart(worksheet, data_range, categories_range, title, position):
    """Add a line chart to the worksheet."""
    chart = LineChart()
    chart.title = title
    chart.style = 10
    chart.y_axis.title = "Completed (1 = Yes, 0 = No)"
    chart.x_axis.title = "Date"
    chart.height = 10
    chart.width = 20

    data = Reference(worksheet, range_string=data_range)
    categories = Reference(worksheet, range_string=categories_range)

    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)

    worksheet.add_chart(chart, position)


def add_bar_chart(worksheet, data_range, categories_range, title, position):
    """Add a bar chart to the worksheet."""
    chart = BarChart()
    chart.type = "col"
    chart.title = title
    chart.style = 10
    chart.y_axis.title = "Value"
    chart.height = 10
    chart.width = 20

    data = Reference(worksheet, range_string=data_range)
    categories = Reference(worksheet, range_string=categories_range)

    chart.add_data(data, titles_from_data=True)
    chart.set_categories(categories)

    worksheet.add_chart(chart, position)


def style_header(worksheet, row):
    """Apply header styling to a row."""
    fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    font = Font(bold=True, color="FFFFFF")
    alignment = Alignment(horizontal="center", vertical="center")

    for cell in worksheet[row]:
        cell.fill = fill
        cell.font = font
        cell.alignment = alignment


def create_excel_report(df, habit_columns, long_format_df, stats_df, output_file):
    """Create the Excel report with multiple sheets and charts."""
    print(f"\n📊 Creating Excel report...")

    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        # Sheet 1: Summary Statistics
        stats_df.to_excel(writer, sheet_name='Summary', index=False)
        ws_summary = writer.sheets['Summary']
        style_header(ws_summary, 1)

        # Auto-adjust column widths
        for column in ws_summary.columns:
            max_length = 0
            column = [cell for cell in column]
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = (max_length + 2)
            ws_summary.column_dimensions[get_column_letter(column[0].column)].width = adjusted_width

        # Add completion rate bar chart
        start_row = 2
        end_row = start_row + len(stats_df) - 1
        data_range = f"'Summary'!$D${start_row}:$D${end_row}"
        categories_range = f"'Summary'!$A${start_row}:$A${end_row}"
        add_bar_chart(ws_summary, data_range, categories_range, "Completion Rates by Habit", "G2")

        print("  ✓ Summary sheet created")

        # Sheet 2: Long Format Table
        long_format_df.to_excel(writer, sheet_name='All Records', index=False)
        ws_records = writer.sheets['All Records']
        style_header(ws_records, 1)

        # Auto-adjust column widths
        for column in ws_records.columns:
            max_length = 0
            column = [cell for cell in column]
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = (max_length + 2)
            ws_records.column_dimensions[get_column_letter(column[0].column)].width = adjusted_width

        print("  ✓ All Records sheet created")

        # Sheet 3: Daily Data (Original Format)
        daily_df = df.copy()
        daily_df['Date'] = daily_df['Date'].dt.date
        daily_df.to_excel(writer, sheet_name='Daily Data', index=False)
        ws_daily = writer.sheets['Daily Data']
        style_header(ws_daily, 1)

        # Auto-adjust column widths
        for column in ws_daily.columns:
            max_length = 0
            column = [cell for cell in column]
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = (max_length + 2)
            ws_daily.column_dimensions[get_column_letter(column[0].column)].width = adjusted_width

        print("  ✓ Daily Data sheet created")

        # Sheet 4: Individual Habit Charts
        # Create a sheet for line charts of each habit
        chart_df = df[['Date'] + habit_columns].copy()
        chart_df['Date'] = chart_df['Date'].dt.date
        chart_df.to_excel(writer, sheet_name='Habit Trends', index=False)
        ws_charts = writer.sheets['Habit Trends']
        style_header(ws_charts, 1)

        # Add line charts for each habit
        chart_row = 2
        for idx, habit in enumerate(habit_columns):
            col_letter = get_column_letter(idx + 2)  # +2 because Date is column 1
            start_row = 2
            end_row = start_row + len(chart_df) - 1

            data_range = f"'Habit Trends'!${col_letter}${start_row}:${col_letter}${end_row}"
            categories_range = f"'Habit Trends'!$A${start_row}:$A${end_row}"

            # Position charts in a grid (2 columns)
            col_position = "H" if idx % 2 == 0 else "T"
            row_position = 2 + (idx // 2) * 16

            add_line_chart(ws_charts, data_range, categories_range, f"{habit} - Daily Completion", f"{col_position}{row_position}")

        print(f"  ✓ Habit Trends sheet created with {len(habit_columns)} line charts")

    print(f"\n✅ Excel report created successfully: {output_file}")


def main():
    """Main function."""
    print("=" * 60)
    print("  Loop Habit Tracker Excel Analyzer")
    print("=" * 60)
    print()

    # Get CSV file from command line or prompt user
    if len(sys.argv) > 1:
        csv_file = sys.argv[1]
    else:
        print("Usage: python habit_analyzer.py <csv_file>")
        print()
        csv_file = input("Enter the path to your Loop Habit Tracker CSV file: ").strip()

        # Remove quotes if user copied path with quotes
        csv_file = csv_file.strip('"').strip("'")

    if not csv_file or not os.path.exists(csv_file):
        print(f"ERROR: File does not exist: {csv_file}")
        sys.exit(1)

    # Load and clean data
    df, habit_columns = load_and_clean_data(csv_file)

    # Create long format table
    print("\n📋 Creating data tables...")
    long_format_df = create_long_format_table(df, habit_columns)
    print(f"  ✓ Created long-format table with {len(long_format_df)} records")

    # Calculate statistics
    stats_df = calculate_statistics(df, habit_columns)
    print(f"  ✓ Calculated statistics for {len(habit_columns)} habits")

    # Generate output filename
    base_name = os.path.splitext(csv_file)[0]
    output_file = f"{base_name}_analysis.xlsx"

    # Create Excel report
    create_excel_report(df, habit_columns, long_format_df, stats_df, output_file)

    print("\n" + "=" * 60)
    print(f"📈 Analysis complete! Open the file to view your results:")
    print(f"   {output_file}")
    print("=" * 60)


if __name__ == "__main__":
    main()
