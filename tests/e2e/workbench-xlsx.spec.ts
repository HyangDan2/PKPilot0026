import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { enableDeveloperMode } from './dev-mode';

// Phase 2 기본값은 일반 사용자 모드다 — 이 스펙은 기존 테스트벤치 표면을 검증한다.
test.beforeEach(async ({ page }) => {
  await enableDeveloperMode(page);
});

/**
 * WO-0001B — 브라우저 XLSX 엔진 실동작 E2E (B107).
 *
 * 실제 파일을 열고, 셀을 편집하고, `.xlsx`로 내려받은 뒤 **다시 열어**
 * 값·수식·서식이 보존됐는지 확인한다. 모든 처리는 페이지 안에서 끝나며
 * 외부 요청은 없어야 한다.
 */
const here = dirname(fileURLToPath(import.meta.url));
const FIXTURE = resolve(here, '../../fixtures/xlsx/browser-workbook.xlsx');
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

async function openFixture(page: Page): Promise<void> {
  await page.getByTestId('file-input').setInputFiles(FIXTURE);
  await expect(page.getByTestId('status-notice')).toContainText('browser-workbook.xlsx');
}

async function commitCell(page: Page, address: string, input: string): Promise<void> {
  await page.locator(`td[aria-label="${address}"]`).click();
  const field = page.getByTestId('cell-input');
  await field.fill(input);
  await field.press('Enter');
}

async function downloadBytes(page: Page, trigger: () => Promise<void>): Promise<{ name: string; bytes: Buffer }> {
  const downloadPromise = page.waitForEvent('download');
  await trigger();
  const download = await downloadPromise;
  const path = await download.path();
  if (path === null) throw new Error('다운로드 경로를 얻지 못했습니다.');
  return { name: download.suggestedFilename(), bytes: readFileSync(path) };
}

test.describe('WO-0001B — 브라우저 XLSX 워크벤치', () => {
  test('새 워크북을 만들어 값을 입력하고 .xlsx로 저장한다', async ({ page }) => {
    await page.goto('/');
    await expect(page.getByTestId('pane-preview')).toBeVisible();

    await page.getByTestId('btn-new').click();
    await expect(page.getByRole('tab', { name: 'Sheet1' })).toBeVisible();

    await commitCell(page, 'A1', '품목');
    await commitCell(page, 'B2', '2');
    await commitCell(page, 'C2', '1000');
    await commitCell(page, 'D2', '=B2*C2');

    await expect(page.locator('td[aria-label="A1"]')).toContainText('품목');
    await expect(page.locator('td[aria-label="D2"]')).toContainText('2000');

    // 시트 추가
    await page.getByTestId('tab-add-sheet').click();
    await expect(page.getByTestId('sheet-tab-1')).toHaveText('Sheet');
    await expect(page.getByTestId('workbench-layout')).toBeVisible();

    const download = await downloadBytes(page, () => page.getByTestId('btn-export').click());
    expect(download.name).toBe('새-워크북.xlsx');
    // ZIP 시그니처(PK\x03\x04)
    expect(download.bytes.subarray(0, 4).toString('hex')).toBe('504b0304');
    await expect(page.getByTestId('export-verified')).toContainText('통과');
  });

  test('로컬 .xlsx를 열고 편집한 뒤 저장 → 재개방에서 값·수식·서식이 보존된다', async ({ page }) => {
    await page.goto('/');
    await openFixture(page);

    await expect(page.getByRole('tab', { name: '요약' })).toBeVisible();
    await expect(page.getByTestId('header-file')).toContainText('browser-workbook.xlsx');
    // 병합 제목 + 수식 결과
    await expect(page.locator('td[aria-label="A1"]')).toContainText('브라우저 XLSX 엔진 검증');
    await expect(page.locator('td[aria-label="D3"]')).toContainText('3,700,000');

    // 수식·서식 확인
    await page.locator('td[aria-label="D3"]').click();
    await expect(page.getByTestId('inspector-formula')).toContainText('B3*C3');
    await page.locator('td[aria-label="A2"]').click();
    await expect(page.getByTestId('pane-inspector')).toContainText('fill #8B6CE8');
    await expect(page.getByTestId('pane-inspector')).toContainText('bold');

    // 값 편집 → 의존 수식 재계산
    await commitCell(page, 'B3', '4');
    await expect(page.locator('td[aria-label="B3"]')).toContainText('4');
    await expect(page.locator('td[aria-label="D3"]')).toContainText('7,400,000');
    await expect(page.locator('td[aria-label="D6"]')).toContainText('9,255,000');

    const download = await downloadBytes(page, () => page.getByTestId('btn-export').click());
    expect(download.name).toBe('browser-workbook.xlsx');
    await expect(page.getByTestId('export-verified')).toContainText('통과');

    // 내려받은 실제 파일을 다시 연다
    await page.getByTestId('file-input').setInputFiles({
      name: 'reopened.xlsx',
      mimeType: XLSX_MIME,
      buffer: download.bytes,
    });
    await expect(page.getByTestId('status-notice')).toContainText('reopened.xlsx');
    await expect(page.locator('td[aria-label="B3"]')).toContainText('4');
    await expect(page.locator('td[aria-label="D3"]')).toContainText('7,400,000');

    await page.locator('td[aria-label="D3"]').click();
    await expect(page.getByTestId('inspector-formula')).toContainText('B3*C3');
    await expect(page.getByTestId('inspector-value')).toContainText('7,400,000');
    await page.locator('td[aria-label="A2"]').click();
    await expect(page.getByTestId('pane-inspector')).toContainText('fill #8B6CE8');
    // 병합·틀 고정도 살아 있다.
    await expect(page.getByTestId('pane-inspector')).toContainText('A1:D1');
    await expect(page.getByTestId('pane-inspector')).toContainText('행 2 · 열 1');
  });

  test('드래그&드롭으로 .xlsx를 연다', async ({ page }) => {
    await page.goto('/');
    const base64 = readFileSync(FIXTURE).toString('base64');
    await page.evaluate((data) => {
      const binary = atob(data);
      const bytes = new Uint8Array(binary.length);
      for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index);
      const file = new File([bytes], 'dropped.xlsx', {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const transfer = new DataTransfer();
      transfer.items.add(file);
      const target = document.querySelector('[data-testid="pane-preview"]');
      if (target === null) throw new Error('미리보기 패널이 없습니다.');
      target.dispatchEvent(new DragEvent('dragover', { bubbles: true, cancelable: true, dataTransfer: transfer }));
      target.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: transfer }));
    }, base64);

    await expect(page.getByTestId('status-notice')).toContainText('dropped.xlsx');
    await expect(page.getByRole('tab', { name: '메모' })).toBeVisible();
    await expect(page.locator('td[aria-label="A1"]')).toContainText('브라우저 XLSX 엔진 검증');
    await expect(page.locator('td[aria-label="D3"]')).toContainText('3,700,000');
  });

  test('형식이 아닌 파일은 거부하고 원본 문서를 유지한다', async ({ page }) => {
    await page.goto('/');
    await expect(page.getByTestId('header-file')).toContainText('demo-workbook.xlsx');

    await page.getByTestId('file-input').setInputFiles({
      name: 'fake.xlsx',
      mimeType: XLSX_MIME,
      buffer: Buffer.from('이건 엑셀이 아닙니다', 'utf8'),
    });
    await expect(page.getByTestId('status-notice')).toContainText('열기 실패');
    await expect(page.getByTestId('status-notice')).toContainText('ZIP');
    // 원본 유지
    await expect(page.getByTestId('header-file')).toContainText('demo-workbook.xlsx');
    await expect(page.getByRole('tab', { name: '매출 요약' })).toBeVisible();
  });

  test('명령 실행 패널이 명령·이력·결과 구조를 보여준다', async ({ page }) => {
    await page.goto('/');
    await openFixture(page);

    await page.getByTestId('btn-command').click();
    await expect(page.getByTestId('command-panel')).toBeVisible();

    const run = async (command: string, params: Record<string, string> = {}): Promise<void> => {
      await page.getByTestId('command-select').selectOption(command);
      for (const [name, value] of Object.entries(params)) {
        await page.getByTestId(`command-param-${name}`).fill(value);
      }
      await page.getByTestId('command-run').click();
    };

    await run('list-sheets');
    await expect(page.getByTestId('command-result-json')).toContainText('"status": "ok"');
    await expect(page.getByTestId('command-result-json')).toContainText('"name": "요약"');

    await run('probe-package');
    await expect(page.getByTestId('command-result-json')).toContainText('"format": "xlsx"');
    await expect(page.getByTestId('command-result-json')).toContainText('xl/workbook.xml');

    await run('write-cell', { cell: 'B3', value: '9' });
    await expect(page.locator('td[aria-label="B3"]')).toContainText('9');
    await expect(page.getByTestId('command-history')).toContainText('OK');

    await run('read-cell', { cell: 'B3' });
    await expect(page.getByTestId('command-result-json')).toContainText('"value": 9');

    await run('bench-write-read', { rows: '250' });
    await expect(page.getByTestId('command-result-json')).toContainText('"parsedRows": 251');

    await expect(page.getByTestId('command-history-item')).toHaveCount(5);
    // 실패도 결과 구조로 남는다.
    await page.getByTestId('command-select').selectOption('read-cell');
    await page.getByTestId('command-param-sheet').fill('없는시트');
    await page.getByTestId('command-param-cell').fill('A1');
    await page.getByTestId('command-run').click();
    await expect(page.getByTestId('command-result-json')).toContainText('"code": "no-sheet"');
  });

  test('처리 중 외부 요청이 한 건도 없다', async ({ page }) => {
    const requests: Array<{ url: string; method: string }> = [];
    page.on('request', (request) => {
      requests.push({ url: request.url(), method: request.method() });
    });

    await page.goto('/');
    await openFixture(page);
    await commitCell(page, 'B2', '12');
    await downloadBytes(page, () => page.getByTestId('btn-export').click());

    expect(requests.length).toBeGreaterThan(0); // 정적 자산은 같은 오리진에서 온다
    for (const request of requests) {
      expect(request.url.startsWith('http://127.0.0.1:4173/')).toBe(true);
      expect(['GET', 'HEAD']).toContain(request.method);
    }
  });
});
