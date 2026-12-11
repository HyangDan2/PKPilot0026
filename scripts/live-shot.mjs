import { chromium } from '@playwright/test';

const url = 'https://hyangdan2.github.io/PKPilot0026/';
const browser = await chromium.launch();

// 데스크톱(라이트) — 요구 스크린샷
const desktop = await browser.newPage({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 2 });
const errors = [];
desktop.on('console', (message) => {
  if (message.type() === 'error') errors.push(message.text());
});
desktop.on('pageerror', (error) => errors.push(String(error)));
const response = await desktop.goto(url, { waitUntil: 'networkidle' });
await desktop.getByTestId('workbench-layout').waitFor({ state: 'visible' });
await desktop.getByTestId('sheet-grid').waitFor({ state: 'visible' });
await desktop.screenshot({ path: '/workspace/downloads/pkpilot0026_wo0000b_workbench.png' });

const facts = {
  status: response?.status(),
  title: await desktop.title(),
  sheets: await desktop.getByRole('tab').count(),
  hasGrid: await desktop.getByTestId('sheet-grid').isVisible(),
  headerText: (await desktop.getByTestId('app-header').innerText()).replace(/\s+/g, ' ').slice(0, 80),
  consoleErrors: errors,
};

// 다크 테마
await desktop.getByTestId('theme-toggle').click();
await desktop.waitForTimeout(400);
await desktop.screenshot({ path: '/workspace/downloads/pkpilot0026_wo0000b_workbench_dark.png' });

// 모바일
const mobile = await browser.newPage({ viewport: { width: 390, height: 844 }, deviceScaleFactor: 2 });
await mobile.goto(url, { waitUntil: 'networkidle' });
await mobile.getByTestId('sheet-grid').waitFor({ state: 'visible' });
await mobile.screenshot({ path: '/workspace/downloads/pkpilot0026_wo0000b_workbench_mobile.png' });

console.log(JSON.stringify(facts, null, 2));
await browser.close();
