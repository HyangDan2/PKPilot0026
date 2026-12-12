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
 * B409·B410 — Zero External Upload · 보안 방어 · 오류 복구 E2E.
 *
 * 1) Playwright 네트워크 모니터로 Open/Edit/Preview/Export 전 과정의 **외부 전송 0건**을 실측한다.
 *    외부로 나가려는 요청은 즉시 abort하고 목록에 남긴다(외부 문서 픽스처의 하이퍼링크 포함).
 * 2) 손상·공격 문서는 오류로 거부되고, **열려 있던 원본 문서는 그대로 남는다**(오류 복구).
 */
const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, '../..');
const GOOD = resolve(root, 'fixtures/xlsx/advanced-workbook.xlsx');
const EXTERNAL_XLSX = resolve(root, 'fixtures/xlsx/golden/18-external-links.xlsx');
const EXTERNAL_PPTX = resolve(root, 'fixtures/pptx/golden/13-hyperlinks.pptx');
const EXTERNAL_DOCX = resolve(root, 'fixtures/docx/golden/11-hyperlinks-bookmarks.docx');
const LOCAL_ORIGIN = 'http://127.0.0.1:4173';

const HOSTILE = [
  'truncated',
  'missing-content-types',
  'bad-xml',
  'dangling-relationship',
  'duplicate-relationship-id',
  'path-traversal',
  'xxe',
  'zip64',
  'duplicate-entry',
  'encrypted-stub',
  'cfb-encrypted',
  'not-a-zip',
  'zip-bomb',
] as const;

interface NetworkLog {
  readonly external: string[];
  readonly aborted: string[];
  readonly total: number;
}

async function monitorNetwork(page: Page): Promise<NetworkLog> {
  const external: string[] = [];
  const aborted: string[] = [];
  let total = 0;
  await page.route('**/*', async (route) => {
    total += 1;
    const url = route.request().url();
    const isLocal =
      url.startsWith(LOCAL_ORIGIN) || url.startsWith('data:') || url.startsWith('blob:') || url.startsWith('about:');
    if (!isLocal) {
      external.push(`${route.request().method()} ${url}`);
      aborted.push(url);
      await route.abort('blockedbyclient');
      return;
    }
    await route.continue();
  });
  return { external, aborted, get total() {
    return total;
  } } as NetworkLog;
}

test.describe('B409 — 외부 문서 전송 0건', () => {
  test('XLSX(외부 하이퍼링크·externalLink) 열기·편집·미리보기·내보내기', async ({ page }) => {
    const log = await monitorNetwork(page);
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(EXTERNAL_XLSX);
    await expect(page.getByTestId('status-notice')).toContainText('18-external-links');
    await page.locator('td[aria-label="B1"]').click();
    await page.getByTestId('cell-input').fill('외부 전송 없음');
    await page.getByTestId('cell-input').press('Enter');
    await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false');
    const pending = page.waitForEvent('download');
    await page.getByTestId('btn-export').click();
    await pending;
    await expect(page.getByTestId('export-verified')).toContainText('통과');
    expect(log.external).toEqual([]);
  });

  test('PPTX(외부 하이퍼링크) 미리보기·저장', async ({ page }) => {
    const log = await monitorNetwork(page);
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(EXTERNAL_PPTX);
    await expect(page.getByTestId('pptx-preview')).toBeVisible();
    await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false');
    const pending = page.waitForEvent('download');
    await page.getByTestId('btn-export').click();
    await pending;
    expect(log.external).toEqual([]);
  });

  test('DOCX(외부 하이퍼링크·북마크) 미리보기·저장', async ({ page }) => {
    const log = await monitorNetwork(page);
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(EXTERNAL_DOCX);
    await expect(page.getByTestId('docx-preview')).toBeVisible();
    await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false');
    const pending = page.waitForEvent('download');
    await page.getByTestId('btn-export').click();
    await pending;
    expect(log.external).toEqual([]);
  });
});

test.describe('B410 — 손상·공격 문서 거부와 원본 보존', () => {
  for (const name of HOSTILE) {
    test(`${name} — 오류로 거부되고 열려 있던 문서는 그대로`, async ({ page }) => {
      await page.goto('/');
      await page.getByTestId('file-input').setInputFiles(GOOD);
      await expect(page.getByTestId('sheet-grid')).toBeVisible();
      await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false');
      await expect(page.getByTestId('header-file')).toContainText('advanced-workbook.xlsx');

      await page.getByTestId('file-input').setInputFiles(resolve(root, `fixtures/xlsx/corrupt/${name}.xlsx`));
      await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false');
      const notice = page.getByTestId('status-notice');
      await expect(notice).toContainText('열기 실패');
      // 원본 문서가 그대로 남아 있다(시트·파일명·셀 값).
      await expect(page.getByTestId('header-file')).toContainText('advanced-workbook.xlsx');
      await expect(page.locator('td[aria-label="B2"]')).toContainText('120');
      await expect(page.getByTestId('inspector-objects')).toContainText('SalesTable');
    });
  }

  test('암호화 OOXML 안내 문구에 "암호화"가 들어간다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(resolve(root, 'fixtures/xlsx/corrupt/encrypted-stub.xlsx'));
    await expect(page.getByTestId('status-notice')).toContainText('암호화');
  });

  test('오류 뒤 정상 파일을 다시 열면 이전 실패가 남지 않는다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(resolve(root, 'fixtures/xlsx/corrupt/zip64.xlsx'));
    await expect(page.getByTestId('status-notice')).toContainText('열기 실패');
    await page.getByTestId('file-input').setInputFiles(GOOD);
    await expect(page.getByTestId('status-notice')).toContainText('advanced-workbook.xlsx');
    await expect(page.getByTestId('sheet-grid')).toBeVisible();
  });
});
