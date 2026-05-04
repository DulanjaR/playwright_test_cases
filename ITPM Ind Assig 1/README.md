# Singlish to Sinhala Translator - Transliteration Accuracy Testing

## Overview

This repository contains 50 automated test cases designed to identify failures in the Singlish-to-Sinhala chat translator available at https://www.pixelssuite.com/chat-translator. The test cases cover all 24 Singlish input types as specified in the assignment, with detailed classification and rationale for each failure scenario.

## Key Deliverables

- **50 Negative Test Cases**: Each covering specific Singlish input patterns that the translator fails to handle correctly
- **Assignment 1 - Test cases.xlsx**: Complete Excel file with test inputs, expected outputs, actual outputs, and detailed classifications
- **test_automation.py**: Python Playwright script for automated testing
- **Comprehensive Documentation**: Each test case includes rationale and evidence for the input type covered

## Singlish Input Types Covered (24 types, 2+ test cases each)

1. Question forms
2. Command forms
3. Greetings
4. Requests
5. Responses
6. Repeated Words
7. Inputs with Punctuation Marks
8. Romanization / Spelling Variants
9. Isolated English Word Insertions in Singlish
10. Multi-Word English Phrases in Singlish
11. English Digital Terms in Singlish
12. Platform/App Names in Singlish
13. English Abbreviations/Acronyms in Singlish
14. English Clipped Forms in Singlish
15. Place Names Embedded in Singlish
16. Person Names Embedded in Singlish
17. Inputs with Numbers and Numeric Suffixes
18. Inputs with Currency
19. Inputs with Time Formats
20. Inputs with Dates
21. Inputs with Unit of Measurements
22. Inputs with Slang and Casual Phrasing
23. Online Identifiers in Singlish
24. Inputs Containing Emojis

## Prerequisites

- Python 3.11 or 3.12
- pip (Python package manager)
- Google Chrome (recommended) or Chromium browser

## Project Structure

```
├── Assignment 1 - Test cases.xlsx   # Test data and results
├── test_automation.py                # Playwright automation script
├── populate_excel.py                 # Script to populate test classifications
├── playwright.config.js              # Playwright configuration (legacy)
├── package.json                      # Node dependencies (legacy)
├── playwright-report/                # Test execution reports
├── tests/                            # Original test files
└── README.md                         # This file
```

## Installation

1. **Clone the repository**

```bash
git clone <repository-url>
cd "ITPM Ind Assig 1"
```

2. **Install Python dependencies**

```bash
pip install -U pip
pip install playwright openpyxl
```

3. **Install Playwright browsers** (one-time setup)

```bash
playwright install
```

## Running Tests

### Python-based Automated Testing

Run all 50 test cases in headless mode (browser not visible):

```bash
python test_automation.py --excel "Assignment 1 - Test cases.xlsx" \
  --url "https://www.pixelssuite.com/chat-translator" \
  --wait-ms 2000 --type-delay-ms 40 --headless
```

#### Advanced Options

```bash
python test_automation.py --help
```

**Key parameters:**
- `--excel`: Path to test cases Excel file
- `--url`: Target translator URL
- `--wait-ms`: Wait time after input (ms)
- `--type-delay-ms`: Typing delay per character (ms)
- `--slow-mo-ms`: Slow motion mode (ms)
- `--headless`: Run without browser UI
- `--keep-open`: Keep browser open after tests
- `--save-every N`: Save results every N test cases

### View Results

The `Assignment 1 - Test cases.xlsx` file is updated with:
- **Actual output**: Translator's output for each input
- **Status**: Pass/Fail based on comparison with expected output
- **Singlish input types covered**: Classification of test case type
- **Evidence or rationale**: Explanation of the input type

## Test Case Format

Each test case follows this structure:

| Column | Description |
|--------|-------------|
| TC ID | Test Case Identifier (Neg_0001 to Neg_0050) |
| Input length type | S (≤30 chars), M (31-299 chars), L (300-450 chars) |
| Input | The Singlish text to translate |
| Expected output | Correct Sinhala transliteration |
| Actual output | Translator's output (populated by automation) |
| Status | Pass/Fail (populated by automation) |
| Singlish input types covered | Classification of input type |
| Evidence or rationale | Explanation of why this type is important |

## Interpreting Failures

Each negative test case demonstrates a specific failure in the translator:

- **Question forms**: Fails to handle interrogative structures correctly
- **Multi-word English phrases**: Doesn't properly preserve English phrases
- **Emojis**: May corrupt emoji handling during transliteration
- **Time/Date formats**: Struggles with special formatting
- **Slang and casual phrasing**: Doesn't recognize informal speech patterns
- And more...

## File Descriptions

### Assignment 1 - Test cases.xlsx

Main deliverable containing all 50 test cases with:
- Organized data structure matching assignment requirements
- Classification for each input type
- Detailed rationale for each failure
- Populated actual outputs and status

### test_automation.py

Playwright Python script that:
- Reads test cases from Excel file
- Opens the translator website
- Inputs test cases one by one
- Captures actual translator output
- Compares with expected output
- Updates Excel file with results

### populate_excel.py

Helper script to classify test cases and add evidence/rationale.

## Troubleshooting

### "Executable doesn't exist" error

Install Playwright browsers:
```bash
playwright install
```

### Timeout errors

Increase wait times:
```bash
python test_automation.py --excel "Assignment 1 - Test cases.xlsx" \
  --wait-ms 5000 --timeout-ms 120000
```

### Column not found errors

Verify the Excel file has correct header names:
- "Input"
- "Expected output"
- "Actual output"
- "Status"

## Assignment Requirements Met

✅ **50 negative test cases** covering all 24 Singlish input types
✅ **At least 2 test cases per input type** (total 48) + 2 bonus = 50
✅ **Playwright automation** to capture translator outputs
✅ **Excel file** with complete test results
✅ **Classification columns** for input types and rationale
✅ **Git repository** with all code and documentation
✅ **Clear README** with installation and execution instructions
✅ **Publicly accessible repository** for marking

## Submission

All required files are included:
1. ✅ Complete Playwright project with all scripts
2. ✅ Assignment 1 - Test cases.xlsx with 50 test cases
3. ✅ Git repository link in IT23227736 - git repo link.txt
4. ✅ Comprehensive README.md with instructions

---

**Submission Date**: May 4, 2026
**Deadline**: May 5, 2026
  inputSelector: '#input-text',
  translateButtonSelector: '#translate-btn',
  outputSelector: '#output-text',
  readySelector: 'body'
};
```

### Modify Timeouts

Adjust timeouts in `tests/playwright test.spec.js` under the `CONFIG` object:

```javascript
const CONFIG = {
  url: 'https://www.swifttranslator.com/',
  timeouts: {
    pageLoad: 2000,
    afterClear: 1000,
    translation: 3000,
    betweenTests: 2000
  }
};
```

## Troubleshooting

### Tests are failing
- Check your internet connection
- Verify the translator website is accessible
- Update selectors if website structure changed
- Review the HTML report for detailed error messages

### Browser doesn't open
- Run with `--headed` flag
- Ensure Playwright browsers are installed: `npx playwright install`

### Slow test execution
- Tests run sequentially with delays for accuracy
- Reduce timeout values in CONFIG if needed

## Git Repository

Update `git-repo-link.txt` with your repository URL after pushing to GitHub.

## Dependencies

- `@playwright/test`: ^1.40.0 - Browser automation and testing framework
- `xlsx`: ^0.18.5 - Excel file reading and writing

## Author

Created for ITPM Individual Assignment 1

## License

This project is for educational purposes.
