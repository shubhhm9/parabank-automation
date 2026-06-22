# ParaBank Automation - Playwright + Cucumber BDD + POM

Automated test suite for the [ParaBank](https://parabank.parasoft.com/parabank/index.htm?ConnType=JDBC) demo banking application.

## Tech Stack

| Tool | Purpose |
|------|---------|
| [Playwright](https://playwright.dev/) | Browser automation |
| [Cucumber.js](https://cucumber.io/) | BDD test framework |
| [Node.js](https://nodejs.org/) | Runtime |
| [XLSX](https://www.npmjs.com/package/xlsx) | Test case Excel generation |

## Project Structure

```
skipta-demo/
├── features/
│   └── auth.feature          # BDD Gherkin scenarios
├── pages/                    # Page Object Model classes
│   ├── HomePage.js
│   ├── RegisterPage.js
│   └── AccountOverviewPage.js
├── step-definitions/
│   └── authSteps.js          # Cucumber step implementations
├── support/
│   ├── world.js              # Cucumber World (browser/page init)
│   └── hooks.js              # Before/After hooks with screenshot on failure
├── test-data/
│   └── userData.js           # Dynamic test data generator
├── scripts/
│   └── generateTestCases.js  # Excel test case generator
├── reports/                  # Generated reports & Excel file
├── screenshots/              # Failure screenshots
├── cucumber.js               # Cucumber configuration
└── package.json
```

## Setup

```bash
npm install
npx playwright install chromium
```

## Run Tests

```bash
# Run all tests
npm test

# Run with HTML report
npm run test:report

# Run specific tag
npx cucumber-js --tags @signup
npx cucumber-js --tags @signin
npx cucumber-js --tags @balance
```

## Generate Test Cases Excel

```bash
node scripts/generateTestCases.js
```

The Excel file will be saved to `reports/ParaBank_Test_Cases.xlsx`.

## Test Scenarios

| ID | Scenario | Tag |
|----|----------|-----|
| TC_001 | Register a new account | @signup |
| TC_002 | Sign in with registered account | @signin |
| TC_003 | Verify and print account balance | @balance |

## Design Patterns

- **BDD**: Gherkin feature files with Given/When/Then syntax
- **POM**: Separate page classes encapsulating element locators and actions
- **World**: Shared state (browser, page, test data) across step definitions
- **Hooks**: Automatic screenshot capture on test failure
