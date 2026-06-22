const { Before, After, AfterStep } = require('@cucumber/cucumber');
const path = require('path');
const fs = require('fs');

Before(async function () {
  await this.init();
});

After(async function (scenario) {
  if (scenario.result.status === 'FAILED') {
    const screenshotDir = path.join(__dirname, '..', 'screenshots');
    if (!fs.existsSync(screenshotDir)) {
      fs.mkdirSync(screenshotDir, { recursive: true });
    }
    const screenshotPath = path.join(
      screenshotDir,
      `${scenario.pickle.name.replace(/\s+/g, '_')}_${Date.now()}.png`
    );
    await this.page.screenshot({ path: screenshotPath, fullPage: true });
    const image = fs.readFileSync(screenshotPath);
    await this.attach(image, 'image/png');
    console.log(`Screenshot saved: ${screenshotPath}`);
  }
  await this.teardown();
});
