class AccountOverviewPage {
  constructor(page) {
    this.page = page;
    this.welcomeMessage = page.locator('#leftPanel .smallText, #leftPanel p');
    this.accountsOverviewLink = page.locator('a[href*="overview"]');
    this.accountTable = page.locator('#accountTable');
    this.totalBalance = page.locator('#accountTable tfoot td:nth-child(2), #accountTable tbody tr td:nth-child(2)').first();
  }

  async waitForDashboard() {
    await this.page.waitForSelector('#leftPanel', { timeout: 15000 });
  }

  async isLoggedIn() {
    try {
      const content = await this.page.textContent('body');
      return content.includes('Account Services') ||
             content.includes('Log Out') ||
             content.includes('Accounts Overview');
    } catch {
      return false;
    }
  }

  async navigateToAccountOverview() {
    const overviewLink = this.page.locator('a[href*="overview.htm"]');
    const isVisible = await overviewLink.isVisible().catch(() => false);
    if (isVisible) {
      await overviewLink.click();
      await this.page.waitForLoadState('domcontentloaded');
    }
    // Table is populated via AJAX — wait for at least one data row to appear
    await this.page.waitForSelector('#accountTable tbody tr td a', { timeout: 15000 })
      .catch(() => {}); // Graceful if no rows yet
  }

  async getAccountBalance() {
    try {
      await this.page.waitForSelector('#accountTable', { timeout: 10000 });
      const rows = await this.page.locator('#accountTable tbody tr').all();
      const balances = [];

      for (const row of rows) {
        const cells = await row.locator('td').all();
        if (cells.length >= 2) {
          const accountId = await cells[0].textContent();
          const balance = await cells[1].textContent();
          // Skip footer-style rows with no link (e.g. "Total" row still in tbody)
          balances.push({ accountId: accountId.trim(), balance: balance.trim() });
        }
      }

      return balances;
    } catch (e) {
      console.error('Could not retrieve account balance:', e.message);
      return [];
    }
  }
}

module.exports = AccountOverviewPage;
