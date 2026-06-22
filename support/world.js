const { setWorldConstructor, World, setDefaultTimeout } = require('@cucumber/cucumber');

setDefaultTimeout(60 * 1000);
const { chromium } = require('playwright');
const HomePage = require('../pages/HomePage');
const RegisterPage = require('../pages/RegisterPage');
const AccountOverviewPage = require('../pages/AccountOverviewPage');

class CustomWorld extends World {
  constructor(options) {
    super(options);
    this.browser = null;
    this.context = null;
    this.page = null;
    this.homePage = null;
    this.registerPage = null;
    this.accountOverviewPage = null;
    this.userData = null;
  }

  async init() {
    this.browser = await chromium.launch({ headless: false, slowMo: 50 });
    this.context = await this.browser.newContext({
      viewport: { width: 1280, height: 720 }
    });
    this.page = await this.context.newPage();
    this.homePage = new HomePage(this.page);
    this.registerPage = new RegisterPage(this.page);
    this.accountOverviewPage = new AccountOverviewPage(this.page);
  }

  async teardown() {
    if (this.browser) {
      await this.browser.close();
    }
  }
}

setWorldConstructor(CustomWorld);
