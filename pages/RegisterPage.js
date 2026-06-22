class RegisterPage {
  constructor(page) {
    this.page = page;
    this.firstNameInput = page.locator('input[id="customer.firstName"]');
    this.lastNameInput = page.locator('input[id="customer.lastName"]');
    this.addressInput = page.locator('input[id="customer.address.street"]');
    this.cityInput = page.locator('input[id="customer.address.city"]');
    this.stateInput = page.locator('input[id="customer.address.state"]');
    this.zipCodeInput = page.locator('input[id="customer.address.zipCode"]');
    this.phoneInput = page.locator('input[id="customer.phoneNumber"]');
    this.ssnInput = page.locator('input[id="customer.ssn"]');
    this.usernameInput = page.locator('input[id="customer.username"]');
    this.passwordInput = page.locator('input[id="customer.password"]');
    this.confirmPasswordInput = page.locator('input[id="repeatedPassword"]');
    this.registerButton = page.locator('input[value="Register"]');
    this.successHeading = page.locator('#rightPanel h1, #rightPanel p');
  }

  async fillRegistrationForm(userData) {
    await this.firstNameInput.waitFor({ state: 'visible', timeout: 10000 });
    await this.firstNameInput.fill(userData.firstName);
    await this.lastNameInput.fill(userData.lastName);
    await this.addressInput.fill(userData.address);
    await this.cityInput.fill(userData.city);
    await this.stateInput.fill(userData.state);
    await this.zipCodeInput.fill(userData.zipCode);
    await this.phoneInput.fill(userData.phone);
    await this.ssnInput.fill(userData.ssn);
    await this.usernameInput.fill(userData.username);
    // Use click + type for password fields to avoid browser autocomplete clearing them
    await this.passwordInput.click({ clickCount: 3 });
    await this.passwordInput.type(userData.password);
    await this.confirmPasswordInput.click({ clickCount: 3 });
    await this.confirmPasswordInput.type(userData.password);
  }

  async submitForm() {
    await this.registerButton.click();
    // Wait for page to settle — success shows "Account Services", failure shows form errors
    await this.page.waitForLoadState('domcontentloaded');
    await this.page.waitForTimeout(1000);
  }

  async isRegistrationSuccessful() {
    try {
      // On success: title = "ParaBank | Customer Created", left panel has "Log Out"
      // On failure: form stays with error messages
      const title = await this.page.title();
      if (title.includes('Customer Created')) return true;
      // Also check page text for success indicators
      const bodyText = await this.page.evaluate(() => document.body.innerText);
      if (bodyText.includes('successfully') || bodyText.includes('Log Out')) return true;
      // If errors are visible, log them
      const errors = await this.page.locator('.error, span.error').allTextContents();
      if (errors.length) console.error('  Registration errors:', errors.join(', '));
      return false;
    } catch (e) {
      console.error('Registration check error:', e.message);
      return false;
    }
  }
}

module.exports = RegisterPage;
