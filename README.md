# IT3040 Assignment 1 – Singlish to Sinhala Translator Automation

## Project Description
This repository contains automated test cases implemented using Python and Playwright
for testing the Singlish to Sinhala transliteration system.

The automation script reads test inputs from an Excel file, opens the translator website
in a browser, types each input, clicks the Transliterate button, captures the output,
and writes the Actual Output and Status back into the Excel file automatically.

## Target Application
- **URL:** https://www.swifttranslator.com/ (Note: if this site is unavailable, use https://www.pixelssuite.com/chat-translator as an alternative)
- **Function:** Singlish (romanized Sinhala) to Sinhala script transliteration

## Technologies Used
- Python 3.11 / 3.12
- Playwright (Python)
- openpyxl

## Prerequisites
- Python 3.11 or 3.12 installed
- Google Chrome installed (recommended)

## Installation Steps

1. Clone the repository:
   ```
   git https://github.com/Peshala0513/IT3040_Assignment1_Python.git
   cd IT3040_Assignment1
   ```

2. Install required dependencies:
   ```
   pip install playwright openpyxl
   ```

3. Install Playwright browsers:
   ```
   python -m playwright install
   ```

## Running the Tests

Place your Excel test case file in the same folder as `test_automation.py`, then run:

```
python test_automation.py --excel "IT23864092- Test cases.xlsx" --url "https://www.swifttranslator.com/ (Note: if this site is unavailable, use https://www.pixelssuite.com/chat-translator as an alternative)" --wait-ms 5000 --type-delay-ms 80 --slow-mo-ms 200 --save-every 1 --keep-open
```

### Command Arguments

| Argument | Description |
|---|---|
| `--excel` | Path to the Excel test cases file |
| `--url` | URL of the translator application |
| `--wait-ms` | Time to wait for translation output (milliseconds) |
| `--type-delay-ms` | Delay between keystrokes when typing input |
| `--slow-mo-ms` | Slow motion delay for browser actions |
| `--save-every` | Save Excel after every N rows |
| `--keep-open` | Keep browser open after tests complete |
| `--headless` | Run browser in headless mode (no UI) |

## Test Structure

The Excel file contains the following test case types:

| Prefix | Type |
|---|---|
| Pos_Fun | Positive Functional Tests |
| Neg_Fun | Negative Functional Tests |
| Pos_UI | Positive UI Tests |
| Neg_UI | Negative UI Tests |

## How It Works

1. The script reads each row from the Excel file
2. Opens the translator URL in a Chromium browser
3. Types the Singlish input into the input field
4. Clicks the Transliterate button (if present)
5. Waits for the Sinhala output to appear
6. Compares Actual Output with Expected Output
7. Writes Pass/Fail status and Actual Output back to Excel
8. Saves the Excel file after each row

## Excel File Format

The Excel test case file uses the following columns:

| Column | Description |
|---|---|
| TC ID | Test case identifier |
| Test case name | Short description |
| Input length type | S (≤30), M (31–299), L (≥300) characters |
| Input | Singlish input text |
| Expected output | Expected Sinhala output |
| Actual output | Auto-filled by script |
| Status | Auto-filled: Pass / Fail |
| Accuracy justification | Manual notes on result |
| What is covered by the test | Test coverage classification |
