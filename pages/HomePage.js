class HomePage {
  constructor(page) {
    this.page = page;
    this.registerLink = page.locator('a[href*="register"]');
    this.usernameInput = page.locator('input[name="username"]');
    this.passwordInput = page.locator('input[name="password"]');
    this.loginButton = page.locator('input[value="Log In"]');
    this.logoutLink = page.locator('a[href*="logout.htm"]');
    this.errorMessage = page.locator('.error');
  }

  async navigate(url) {
    await this.page.goto(url, { waitUntil: 'domcontentloaded', timeout: 30000 });
  }

  async clickRegister() {
    await this.registerLink.waitFor({ state: 'visible', timeout: 10000 });
    await this.registerLink.click();
  }

  async login(username, password) {
    await this.usernameInput.fill(username);
    await this.passwordInput.fill(password);
    await this.loginButton.click();
  }

  async logout() {
    await this.logoutLink.waitFor({ state: 'visible', timeout: 10000 });
    await this.logoutLink.click();
    await this.page.waitForLoadState('domcontentloaded');
  }
}

module.exports = HomePage;
