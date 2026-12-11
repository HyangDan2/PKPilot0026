import { chromium } from '@playwright/test';

const browser = await chromium.launch();
const page = await browser.newPage({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 2 });
await page.goto(process.argv[2] ?? 'https://hyangdan2.github.io/PKPilot0026/', { waitUntil: 'networkidle' });
await page.getByTestId('theme-toggle').click();
await page.waitForTimeout(500);
const result = await page.evaluate(() => {
  const at = (x, y) => {
    const el = document.elementFromPoint(x, y);
    if (el === null) return null;
    const cs = getComputedStyle(el);
    return {
      tag: el.tagName,
      cls: String(el.className).slice(0, 40),
      bg: cs.backgroundColor,
      color: cs.color,
    };
  };
  return {
    theme: document.documentElement.dataset.theme,
    barLeft: at(600, 134),
    barRight: at(1240, 134),
    canvas: at(600, 600),
  };
});
console.log(JSON.stringify(result, null, 2));
await browser.close();
