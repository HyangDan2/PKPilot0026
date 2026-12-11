import { chromium } from '@playwright/test';

const browser = await chromium.launch();
const page = await browser.newPage({ viewport: { width: 390, height: 844 } });
await page.goto(process.argv[2] ?? 'http://127.0.0.1:4173/PKPilot0026/', { waitUntil: 'networkidle' });
const wide = await page.evaluate(() => {
  const limit = window.innerWidth;
  const results = [];
  for (const el of document.querySelectorAll('body *')) {
    const rect = el.getBoundingClientRect();
    if (rect.right > limit + 1 && rect.width > 20) {
      results.push({
        tag: el.tagName,
        cls: String(el.className).slice(0, 40),
        right: Math.round(rect.right),
        width: Math.round(rect.width),
        scrollW: el.scrollWidth,
      });
    }
  }
  return results.slice(0, 12);
});
console.log(JSON.stringify(wide, null, 2));
await browser.close();
