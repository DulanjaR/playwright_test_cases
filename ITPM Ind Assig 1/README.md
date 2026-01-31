# Swift Translator Playwright Tests

This repository contains automated Playwright tests for the Swift Translator (Singlish to Sinhala) web application. The tests validate translation accuracy across 34 test scenarios including positive functional tests and negative edge cases.

## Prerequisites

- Node.js (v18 or higher recommended)
- npm (comes with Node.js)

## Project Structure

```
├── tests/
│   └── playwright test.spec.js    # Main test file with 34 automated test cases
├── config/
│   └── selectors.js               # CSS selectors configuration
├── playwright.config.js           # Playwright configuration
├── package.json                   # Dependencies and scripts
├── working sheet.xlsx             # Test data source
├── working_sheet_results.xlsx     # Test execution results (generated)
└── README.md
```

## Installation

1. **Clone the repository**

```bash
git clone <your-repo-url>
cd "ITPM Ind Assig 1"
```

2. **Install dependencies**

```bash
npm install
```

This will automatically install Playwright browsers via the postinstall script.

3. **Manual browser installation (if needed)**

```bash
npx playwright install
```

## Running Tests

### Run all tests (headless mode)

```bash
npm test
```

### Run tests with visible browser

```bash
npm run test:headed
```

or

```bash
npx playwright test --headed
```

### Run tests sequentially (one at a time)

```bash
npx playwright test --headed --workers=1
```

### Debug mode

```bash
npx playwright test --debug
```

## Test Results

After running tests, results are automatically saved in two formats:

1. **Excel file**: `working_sheet_results.xlsx` containing:
   - TestID
   - Description
   - Input
   - ExpectedOutput
   - ActualOutput
   - Status (Pass/Fail)

2. **HTML report**: `playwright-report/` folder with detailed visual results

### View HTML Report

```bash
npx playwright show-report
```

## Test Cases

The test suite includes **34 automated test cases**:
- **24 Positive Functional Tests** (Pos_Fun_0001 to Pos_Fun_0024)
- **10 Negative Functional Tests** (Neg_Fun_0001 to Neg_Fun_0010)

All test cases are defined in `tests/playwright test.spec.js` with inputs and expected outputs.

## Configuration

### Update Selectors

If the translator website structure changes, update the selectors in `config/selectors.js`:

```javascript
module.exports = {
  targetUrl: 'https://www.swifttranslator.com/',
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
