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
 * B401·B402·B403 — 실제 파일 E2E · Preview/Export 일관성.
 *
 * A가 만든 PPTX·DOCX 골든과 B가 만든 XLSX 골든(18종)을 실제 워크벤치에 넣어
 * `열기 → 객체 발견 → 미리보기 → 편집 → 저장 → 재개방`을 확인하고,
 * **미리보기에 보이는 값과 저장·재개방한 값이 같다**는 것을 형식별로 단언한다.
 *
 * LibreOffice는 이 컨테이너에 없어 `NOT RUN`이며(§QA_REPORT), 대신
 * Open XML SDK 오라클(`npm run qa:ooxml`)과 재개방 모델 비교로 대체한다.
 */
const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, '../..');

const FIXTURE = {
  xlsx: (name: string): string => resolve(root, `fixtures/xlsx/golden/${name}.xlsx`),
  pptx: (name: string): string => resolve(root, `fixtures/pptx/golden/${name}.pptx`),
  docx: (name: string): string => resolve(root, `fixtures/docx/golden/${name}.docx`),
};
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

async function download(page: Page, trigger: () => Promise<void>): Promise<Buffer> {
  const pending = page.waitForEvent('download');
  await trigger();
  const result = await pending;
  const path = await result.path();
  if (path === null) throw new Error('다운로드 경로를 얻지 못했습니다.');
  return readFileSync(path);
}

async function openFile(page: Page, path: string): Promise<void> {
  await page.goto('/');
  await page.getByTestId('file-input').setInputFiles(path);
  await expect(page.getByTestId('status-notice')).toBeVisible();
  await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false');
}

async function reopenBuffer(page: Page, name: string, mimeType: string, bytes: Buffer): Promise<void> {
  await page.getByTestId('file-input').setInputFiles({ name, mimeType, buffer: bytes });
  await expect(page.getByTestId('status-notice')).toContainText(name);
  await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false');
}

/** XLSX 골든 18종을 모두 열어 시트·그리드가 뜨는지 확인한다(개별 흐름은 아래에서 더 본다). */
const XLSX_GOLDEN = [
  '01-minimal',
  '02-formulas',
  '03-styles',
  '04-merges',
  '05-conditional',
  '06-table',
  '07-chart-bar',
  '08-chart-multi',
  '09-images',
  '10-comments',
  '11-defined-names',
  '12-panes-hidden',
  '13-unicode',
  '14-large-2000',
  '15-mixed-complex',
  '16-macro-flagged',
  '17-embedded-ole',
  '18-external-links',
] as const;

test.describe('B401 — 실제 XLSX 18종 열기', () => {
  for (const name of XLSX_GOLDEN) {
    test(`${name} — 그리드·시트 칩·검사기가 뜬다`, async ({ page }) => {
      await openFile(page, FIXTURE.xlsx(name));
      await expect(page.getByTestId('sheet-grid')).toBeVisible();
      await expect(page.getByTestId('status-notice')).toContainText('시트');
      await expect(page.getByTestId('inspector-validation')).toBeVisible();
    });
  }
});

test.describe('B401·B402 — XLSX 객체 발견·미리보기/저장 일관성', () => {
  test('openpyxl 숫자 문자 참조(&#48264;)가 문자로 표시된다(실기기 회귀)', async ({ page }) => {
    await openFile(page, FIXTURE.xlsx('14-large-2000'));
    await expect(page.locator('td[aria-label="A1"]')).toContainText('번호');
    await expect(page.locator('td[aria-label="B2"]')).toContainText('항목 1');
    await expect(page.locator('td[aria-label="A1"]')).not.toContainText('&#');
  });

  test('표·차트·조건부 서식이 검사기에 나타나고 편집 후에도 유지된다', async ({ page }) => {
    await openFile(page, FIXTURE.xlsx('15-mixed-complex'));
    await expect(page.getByTestId('inspector-objects')).toContainText('MixedTable');
    await expect(page.getByTestId('inspector-objects')).toContainText('차트');

    await page.locator('td[aria-label="A9"]').click();
    await page.getByTestId('cell-input').fill('일관성 검증');
    await page.getByTestId('cell-input').press('Enter');
    await expect(page.locator('td[aria-label="A9"]')).toContainText('일관성 검증');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    await expect(page.getByTestId('export-verified')).toContainText('통과');
    await reopenBuffer(page, 'mixed.xlsx', XLSX_MIME, saved);
    // 미리보기 == 재개방 값
    await expect(page.locator('td[aria-label="A9"]')).toContainText('일관성 검증');
    await expect(page.getByTestId('inspector-objects')).toContainText('MixedTable');
    await expect(page.getByTestId('inspector-objects')).toContainText('conditionalFormatting');
  });

  test('수식 픽스처: 계산 결과가 미리보기와 재개방에서 같다', async ({ page }) => {
    await openFile(page, FIXTURE.xlsx('02-formulas'));
    const preview = await page.locator('td[aria-label="B1"]').innerText();
    const saved = await download(page, () => page.getByTestId('btn-export').click());
    await reopenBuffer(page, 'formulas.xlsx', XLSX_MIME, saved);
    const reopened = await page.locator('td[aria-label="B1"]').innerText();
    expect(reopened).toBe(preview);
  });

  test('매크로 픽스처는 실행하지 않고 보존한다(저장 후에도 매크로 파트 유지)', async ({ page }) => {
    await openFile(page, FIXTURE.xlsx('16-macro-flagged'));
    // 탐색기의 보존 파트 그룹에 매크로 파트가 나온다(실행하지 않고 식별만).
    await expect(page.getByTestId('pane-explorer')).toContainText('macro');
    const saved = await download(page, () => page.getByTestId('btn-export').click());
    await reopenBuffer(page, 'macro.xlsx', XLSX_MIME, saved);
    await expect(page.getByTestId('pane-explorer')).toContainText('macro');
  });
});

test.describe('B401·B402 — PPTX 실제 파일', () => {
  for (const [name, marker] of [
    ['04-bar-chart', '차트'],
    ['08-images', '그림'],
    ['14-large-deck', '슬라이드'],
  ] as const) {
    test(`pptx ${name} — 프리뷰·도형 선택·저장`, async ({ page }) => {
      await openFile(page, FIXTURE.pptx(name));
      await expect(page.getByTestId('pptx-preview')).toBeVisible();
      await expect(page.getByTestId('pptx-preview-note')).toContainText('개 요소');
      const items = page.locator('[data-testid^="slide-item-"]');
      expect(await items.count()).toBeGreaterThan(0);
      await items.first().click();
      await expect(page.getByTestId('pane-inspector')).toContainText(marker);
    });
  }

  test('PPTX 텍스트 편집이 프리뷰와 저장·재개방에서 같다', async ({ page }) => {
    await openFile(page, FIXTURE.pptx('10-shapes'));
    const input = page.getByTestId('office-run-input').first();
    const original = await input.inputValue();
    await input.fill('일관성 검증 텍스트');
    await input.press('Enter');
    await expect(page.getByTestId('pptx-preview')).toContainText('일관성 검증 텍스트');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    await page.getByTestId('file-input').setInputFiles({
      name: 'shapes.pptx',
      mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      buffer: saved,
    });
    await expect(page.getByTestId('pptx-preview')).toContainText('일관성 검증 텍스트');
    expect(original).not.toBe('일관성 검증 텍스트');
  });
});

test.describe('B401·B402 — DOCX 실제 파일', () => {
  for (const [name, marker] of [
    ['03-table', '표'],
    ['05-header-footer', '문단'],
    ['13-large-doc', '문단'],
  ] as const) {
    test(`docx ${name} — 조판 프리뷰와 미지원 표기`, async ({ page }) => {
      await openFile(page, FIXTURE.docx(name));
      await expect(page.getByTestId('docx-preview')).toBeVisible();
      await expect(page.getByTestId('docx-preview-note')).toContainText(marker);
    });
  }

  test('DOCX 문단 편집이 프리뷰와 저장·재개방에서 같다', async ({ page }) => {
    await openFile(page, FIXTURE.docx('10-unicode'));
    const input = page.getByTestId('office-run-input').first();
    await input.fill('문서 일관성 검증');
    await input.press('Enter');
    await expect(page.getByTestId('docx-preview')).toContainText('문서 일관성 검증');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    await page.getByTestId('file-input').setInputFiles({
      name: 'unicode.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: saved,
    });
    await expect(page.getByTestId('docx-preview')).toContainText('문서 일관성 검증');
  });
});
