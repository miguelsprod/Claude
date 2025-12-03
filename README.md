# Loop Habit Tracker Excel Analyzer

A simple tool to convert your Loop Habit Tracker data into beautiful Excel spreadsheets with tables and graphs!

## What This Tool Does

This tool takes your habit data from the Loop Habit Tracker Android app and creates an Excel file with:

- **Summary Statistics**: Completion rates, current streaks, longest streaks for each habit
- **All Records Table**: A simple table with Date/Habit/Completed columns
- **Daily Data**: Your raw habit data in a clean format
- **Habit Trends**: Line graphs showing your progress over time for each habit
- **Charts**: Bar charts comparing completion rates across all your habits

## Step-by-Step Setup Guide (For Complete Beginners)

Don't worry if you've never used Python before! Just follow these steps:

### Step 1: Install Python

**Windows:**
1. Go to https://www.python.org/downloads/
2. Click the big yellow "Download Python" button
3. Run the installer
4. **IMPORTANT**: Check the box that says "Add Python to PATH" at the bottom!
5. Click "Install Now"
6. Wait for it to finish, then close the installer

**Mac:**
1. Go to https://www.python.org/downloads/
2. Click the big yellow "Download Python" button
3. Open the downloaded file
4. Follow the installation wizard
5. Done!

**Linux:**
Python is probably already installed! Open a terminal and type:
```bash
python3 --version
```
If you see a version number, you're good to go!

### Step 2: Download This Tool

1. Click the green "Code" button at the top of this page
2. Click "Download ZIP"
3. Extract the ZIP file to a folder (like your Desktop or Documents)
4. Remember where you saved it!

### Step 3: Install Required Packages

**Windows:**
1. Press the Windows key
2. Type "cmd" and press Enter (this opens the Command Prompt)
3. Type this command and press Enter:
   ```
   cd Desktop\habit-analyzer
   ```
   (Replace "Desktop\habit-analyzer" with where you extracted the files)
4. Type this command and press Enter:
   ```
   pip install pandas openpyxl
   ```
5. Wait for it to finish installing (you'll see "Successfully installed...")

**Mac:**
1. Press Command + Space
2. Type "Terminal" and press Enter
3. Type this command and press Enter:
   ```bash
   cd Desktop/habit-analyzer
   ```
   (Replace with where you extracted the files)
4. Type this command and press Enter:
   ```bash
   pip3 install pandas openpyxl
   ```
5. Wait for it to finish

**Linux:**
Open a terminal and run:
```bash
cd ~/Desktop/habit-analyzer  # or wherever you extracted files
pip3 install pandas openpyxl
```

### Step 4: Export Your Habit Data

On your Android phone:
1. Open Loop Habit Tracker
2. Tap the menu (three dots or three lines)
3. Tap "Settings"
4. Tap "Export full backup" or "Export to CSV"
5. Choose CSV format
6. Save the file
7. Transfer the file to your computer (via USB, email, cloud storage, etc.)
8. Put the CSV file in the same folder as this tool

### Step 5: Run the Tool

**Option A - Drag and Drop (Easiest!):**
1. Open your command prompt/terminal (like in Step 3)
2. Navigate to the tool folder:
   ```
   cd Desktop\habit-analyzer    # Windows
   cd Desktop/habit-analyzer    # Mac/Linux
   ```
3. Type: `python habit_analyzer.py ` (with a space at the end!)
4. Drag your CSV file from File Explorer/Finder into the terminal window
5. Press Enter
6. Done! Your Excel file will appear in the same folder!

**Option B - Type the File Path:**
1. Open command prompt/terminal
2. Navigate to the tool folder (see Option A step 2)
3. Type this command:
   ```
   python habit_analyzer.py your_habits.csv
   ```
   Replace "your_habits.csv" with your actual filename!

### Step 6: Open Your Report

1. Look in the same folder where your CSV file was
2. You'll see a new file called `your_habits_analysis.xlsx`
3. Open it with Microsoft Excel, Google Sheets, or LibreOffice
4. Explore the different sheets and graphs!

## What's in the Excel File?

The Excel file has 4 sheets:

1. **Summary**: Overall statistics for each habit with a comparison chart
2. **All Records**: A simple table with every date/habit/completion record
3. **Daily Data**: Your habits organized by date (original format)
4. **Habit Trends**: Line graphs showing each habit's progress over time

## Troubleshooting

### "python is not recognized" or "command not found"

This means Python isn't installed correctly. Go back to Step 1 and make sure you:
- Check "Add Python to PATH" during installation (Windows)
- Use `python3` instead of `python` (Mac/Linux)

### "No module named 'pandas'" or "No module named 'openpyxl'"

You need to install the required packages. Go back to Step 3.

### "ERROR: File not found"

Make sure:
- Your CSV file is in the correct location
- You spelled the filename correctly (including .csv at the end)
- You're in the right folder in your terminal

### "ERROR: No habit columns found"

Your CSV file might be in the wrong format. Make sure you:
- Exported from Loop Habit Tracker (not a different app)
- Chose CSV format (not SQLite)

## Need More Help?

- Check that your Loop Habit Tracker app is up to date
- Make sure you exported in CSV format (not database format)
- Try opening your CSV file in a text editor to see if it has data
- Create an issue on this GitHub repository with your error message

## Example

Here's what the output looks like:

```
====================================================
  Loop Habit Tracker Excel Analyzer
====================================================

📂 Loading CSV file: my_habits.csv
✓ Found 5 habits: Exercise, Reading, Meditation, Water, Sleep
✓ Loaded 365 days of data from 2024-01-01 to 2024-12-31

📋 Creating data tables...
  ✓ Created long-format table with 1825 records
  ✓ Calculated statistics for 5 habits

📊 Creating Excel report...
  ✓ Summary sheet created
  ✓ All Records sheet created
  ✓ Daily Data sheet created
  ✓ Habit Trends sheet created with 5 line charts

✅ Excel report created successfully: my_habits_analysis.xlsx
```

## Technical Details

For those interested:
- Written in Python 3
- Uses pandas for data processing
- Uses openpyxl for Excel file creation and charting
- Parses the Loop Habit Tracker CSV format: `Entry(timestamp=..., value=...)`
- Converts value=2 (or higher) to "Completed", value=0/1 to "Not Completed"
- Generates multiple chart types using openpyxl's charting capabilities

## License

This project is free to use and modify. Share it with anyone who uses Loop Habit Tracker!

## Credits

Created to make Loop Habit Tracker data analysis easy for everyone, including those new to Python!
