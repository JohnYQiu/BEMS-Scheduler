const { chromium } = require('playwright');
const { execFileSync } = require('node:child_process');
const path = require('node:path');
const { existsSync } = require('node:fs');

const target = 'http://127.0.0.1:8791/';
const screenshots = path.resolve('docs/images');

async function ready() {
  for (let retry = 0; retry < 50; retry += 1) {
    try {
      if ((await fetch(target)).ok) return;
    } catch (_) {
      await new Promise(resolve => setTimeout(resolve, 200));
    }
  }
  throw new Error('The demo editor did not start');
}

(async () => {
  await ready();
  const executablePath = ['/usr/bin/google-chrome', '/usr/bin/google-chrome-stable', '/usr/bin/chromium'].find(existsSync);
  if (!executablePath) execFileSync('npx', ['playwright', 'install', 'chromium'], { stdio: 'inherit' });
  const browser = await chromium.launch({ executablePath });
  try {
    const page = await browser.newPage({ viewport: { width: 1320, height: 960 }, deviceScaleFactor: 1 });
    await page.goto(target);
    await page.getByRole('heading', {name:'Block dates'}).waitFor();
    await page.evaluate(() => document.fonts.ready);
    await page.locator('#coverage').screenshot({ path: path.join(screenshots, 'supervisor-calendar.png') });

    const choose = page.getByRole('button', {name:'Choose response CSV or ZIP'});
    const [picker] = await Promise.all([page.waitForEvent('filechooser'), choose.click()]);
    await picker.setFiles(path.join(__dirname, 'Example responses.csv'));
    await page.getByText('Example responses.csv selected.', { exact: false }).waitFor();
    await page.getByRole('button', { name: 'Check response file', exact: true }).click();
    await page.getByText('6 members loaded. Save this block', { exact: false }).waitFor();
    await page.locator('#settings fieldset').filter({ hasText:'Form responses file' })
      .screenshot({ path: path.join(screenshots, 'response-file.png') });

    await page.getByRole('button', { name: 'Save configuration' }).click();
    await page.getByText('Saved locally.', { exact: false }).waitFor();
    await page.getByRole('button', { name: 'Check inputs', exact: true }).click();
    await page.getByText('Preflight passed for 2027-01-11 through 2027-01-13. 6 members loaded.').waitFor();
    await page.locator('#save-section').screenshot({ path: path.join(screenshots, 'check-inputs.png') });

    const preview = execFileSync('python', [path.join(__dirname, 'preview.py')], { encoding: 'utf8' });
    await page.setContent(preview);
    await page.locator('main').screenshot({ path: path.join(screenshots, 'assignments-preview.png') });
  } finally {
    await browser.close();
  }
})().catch(error => { console.error(error); process.exitCode = 1; });
