import { chromium } from '@playwright/test';

const base = process.argv[2] ?? 'http://127.0.0.1:4173/PKPilot0026/';
const dark = process.argv[3] === 'dark';
const browser = await chromium.launch();
const page = await browser.newPage({ viewport: { width: 390, height: 844 }, deviceScaleFactor: 2 });
await page.goto(base, { waitUntil: 'networkidle' });
if (dark) {
  await page.getByTestId('theme-toggle').click();
  await page.waitForTimeout(300);
}
await page.getByTestId('sheet-grid').waitFor();
const overflow = await page.evaluate(() => ({
  scrollWidth: document.documentElement.scrollWidth,
  innerWidth: window.innerWidth,
  bodyWidth: document.body.scrollWidth,
}));
console.log(JSON.stringify(overflow));
await page.screenshot({ path: dark ? '/workspace/tmp/mobile-dark.png' : '/workspace/tmp/mobile-light.png' });
await browser.close();
