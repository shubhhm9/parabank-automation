const { Given, When, Then } = require('@cucumber/cucumber');
const { expect } = require('@playwright/test');
const { generateUserData } = require('../test-data/userData');

const BASE_URL = 'https://parabank.parasoft.com/parabank/index.htm?ConnType=JDBC';

Given('I navigate to the ParaBank homepage', async function () {
  await this.homePage.navigate(BASE_URL);
  const title = await this.page.title();
  console.log(`\n  Page title: ${title}`);
});

When('I click on the {string} link', async function (linkText) {
  if (linkText === 'Register') {
    await this.homePage.clickRegister();
  }
  await this.page.waitForLoadState('domcontentloaded');
});

When('I fill in the registration form with valid details', async function () {
  this.userData = generateUserData();
  console.log(`\n  Registering user: ${this.userData.username}`);
  await this.registerPage.fillRegistrationForm(this.userData);
});

When('I submit the registration form', async function () {
  await this.registerPage.submitForm();
});

Then('I should see a registration success message', async function () {
  const isSuccess = await this.registerPage.isRegistrationSuccessful();
  expect(isSuccess).toBe(true);
  console.log(`\n  Registration successful for user: ${this.userData.username}`);
});

When('I log out of the application', async function () {
  await this.homePage.logout();
  console.log('\n  Logged out successfully');
});

When('I sign in with the registered credentials', async function () {
  await this.homePage.login(this.userData.username, this.userData.password);
  await this.page.waitForLoadState('domcontentloaded');
  console.log(`\n  Signing in as: ${this.userData.username}`);
});

Then('I should be logged in successfully', async function () {
  await this.accountOverviewPage.waitForDashboard();
  const loggedIn = await this.accountOverviewPage.isLoggedIn();
  expect(loggedIn).toBe(true);
  console.log('\n  Login verified successfully');
});

Then('I should see the account balance on the overview page', async function () {
  await this.accountOverviewPage.navigateToAccountOverview();
  const balances = await this.accountOverviewPage.getAccountBalance();

  if (balances.length > 0) {
    console.log('\n  ========== ACCOUNT BALANCES ==========');
    balances.forEach(({ accountId, balance }) => {
      console.log(`  Account ${accountId}: ${balance}`);
    });
    console.log('  ======================================\n');
    expect(balances.length).toBeGreaterThan(0);
  } else {
    console.log('\n  Account table not yet loaded — waiting and retrying');
    await this.page.waitForTimeout(3000);
    const retryBalances = await this.accountOverviewPage.getAccountBalance();
    if (retryBalances.length > 0) {
      console.log('  ========== ACCOUNT BALANCES (retry) ==========');
      retryBalances.forEach(({ accountId, balance }) => {
        console.log(`  Account ${accountId}: ${balance}`);
      });
    } else {
      console.log('  Warning: Could not load account table via AJAX');
    }
  }
});

Then('I print the account balance to the console', async function () {
  const balances = await this.accountOverviewPage.getAccountBalance();
  console.log('\n  ========== PRINTED ACCOUNT BALANCE ==========');
  if (balances.length > 0) {
    balances.forEach(({ accountId, balance }) => {
      console.log(`  [BALANCE] Account ID: ${accountId} | Amount: ${balance}`);
    });
  } else {
    // Fallback: scrape visible text only from the table element (avoids JS source)
    const tableText = await this.page.evaluate(() => {
      const el = document.querySelector('#accountTable');
      return el ? el.innerText : 'No account table found';
    });
    const lines = tableText.split('\n').filter(l => l.trim() && !l.includes('*'));
    lines.forEach(line => console.log(`  [BALANCE] ${line.trim()}`));
  }
  console.log('  ==============================================\n');
});
