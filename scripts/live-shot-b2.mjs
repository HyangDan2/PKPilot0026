import { chromium } from '@playwright/test';
import { resolve } from 'node:path';

/**
 * WO-0002B 라이브 검증 — 배포된 Pages에서 실제 파일을 열고 범위 서식·패키지 저장을 확인한다.
 * 스크린샷: /workspace/downloads/pkpilot0026_wo0002b_workbench.png
 */
const url = 'https://hyangdan2.github.io/PKPilot0026/';
const fixture = resolve('fixtures/xlsx/browser-workbook.xlsx');
const output = '/workspace/downloads/pkpilot0026_wo0002b_workbench.png';

const browser = await chromium.launch();
const page = await browser.newPage({ viewport: { width: 1560, height: 980 }, deviceScaleFactor: 2 });
const errors = [];
page.on('console', (message) => {
  if (message.type() === 'error') errors.push(message.text());
});
page.on('pageerror', (error) => errors.push(String(error)));

const response = await page.goto(url, { waitUntil: 'networkidle' });
await page.getByTestId('workbench-layout').waitFor({ state: 'visible' });
await page.getByTestId('sheet-grid').waitFor({ state: 'visible' });

// 실제 .xlsx를 열고 범위 서식을 적용한다.
await page.getByTestId('file-input').setInputFiles(fixture);
await page.getByTestId('status-notice').waitFor({ state: 'visible' });
await page.locator('td[aria-label="B3"]').click();
await page.locator('td[aria-label="C4"]').click({ modifiers: ['Shift'] });
await page.getByTestId('range-bold').click();
await page.getByTestId('range-fill').click();

// 패키지 증분 저장(다운로드) + 검증 카드
const downloadPromise = page.waitForEvent('download');
await page.getByTestId('btn-export').click();
const download = await downloadPromise;
await page.getByTestId('export-verified').waitFor({ state: 'visible' });
const preserved = await page.getByTestId('export-preserved').innerText();

// 형식 인식 명령 패널
await page.getByTestId('btn-command').click();
await page.getByTestId('command-select').selectOption('read-range');
await page.getByTestId('command-param-range').fill('A2:C3');
await page.getByTestId('command-run').click();
await page.getByTestId('command-result-json').waitFor({ state: 'visible' });

await page.screenshot({ path: output });

const facts = {
  status: response?.status() ?? null,
  title: await page.title(),
  header: (await page.getByTestId('app-header').innerText()).replace(/\s+/g, ' ').slice(0, 120),
  sheets: await page.getByRole('tab').count(),
  gate: (await page.getByTestId('pane-inspector').innerText()).match(/B20[1-9][^\n]*/g) ?? [],
  preserved,
  exportedName: download.suggestedFilename(),
  commandJson: (await page.getByTestId('command-result-json').innerText()).slice(0, 200),
  screenshot: output,
  consoleErrors: errors,
};
console.log(JSON.stringify(facts, null, 2));
await browser.close();
