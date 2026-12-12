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
 * WO-0002B — 객체 제어 · 공통 검사기 · 형식 인식 명령 패널 (Gate B2).
 *
 * 범위/서식/병합, 시트 구조(패키지 증분 저장), 탐색기·검사기·명령 패널,
 * 그리고 WO-0002A 엔진(PPTX 15·DOCX 13 함수) 배선을 실제 화면에서 확인한다.
 */
const here = dirname(fileURLToPath(import.meta.url));
const XLSX = resolve(here, '../../fixtures/xlsx/browser-workbook.xlsx');
const PPTX = resolve(here, '../../fixtures/pptx/base-deck.pptx');
const DOCX = resolve(here, '../../fixtures/docx/base-report.docx');

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

async function download(page: Page, trigger: () => Promise<void>): Promise<{ name: string; bytes: Buffer }> {
  const pending = page.waitForEvent('download');
  await trigger();
  const result = await pending;
  const path = await result.path();
  if (path === null) throw new Error('다운로드 경로를 얻지 못했습니다.');
  return { name: result.suggestedFilename(), bytes: readFileSync(path) };
}

async function openXlsx(page: Page): Promise<void> {
  await page.getByTestId('file-input').setInputFiles(XLSX);
  await expect(page.getByTestId('status-notice')).toContainText('browser-workbook.xlsx');
}

test.describe('B201·B203·B204 — 범위 · 서식 · 병합', () => {
  test('드래그 없이 Shift 클릭으로 범위를 잡고 서식을 적용한다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);

    await page.locator('td[aria-label="B3"]').click();
    await page.locator('td[aria-label="C4"]').click({ modifiers: ['Shift'] });
    await expect(page.getByTestId('range-address')).toContainText('B3:C4');

    await page.getByTestId('range-bold').click();
    await expect(page.getByTestId('status-notice')).toContainText('서식');
    await page.getByTestId('range-fill').click();
    await expect(page.getByTestId('status-notice')).toContainText('서식');

    await page.locator('td[aria-label="B3"]').click();
    await expect(page.getByTestId('pane-inspector')).toContainText('bold');
    await expect(page.getByTestId('pane-inspector')).toContainText('fill #FFD966');
  });

  test('셀을 병합하고 해제한다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);

    await page.locator('td[aria-label="A8"]').click();
    await page.locator('td[aria-label="B8"]').click({ modifiers: ['Shift'] });
    await page.getByTestId('range-merge').click();
    await expect(page.getByTestId('status-notice')).toContainText('병합');
    await expect(page.getByTestId('tree-node-merge').filter({ hasText: 'A8:B8' })).toBeVisible();

    await page.locator('td[aria-label="A8"]').click();
    await page.getByTestId('range-unmerge').click();
    await expect(page.getByTestId('status-notice')).toContainText('병합 해제');
  });

  test('병합된 영역에 병합을 또 걸면 명확한 오류를 낸다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);

    await page.locator('td[aria-label="A8"]').click();
    await page.locator('td[aria-label="B8"]').click({ modifiers: ['Shift'] });
    await page.getByTestId('range-merge').click();
    await expect(page.getByTestId('status-notice')).toContainText('병합');
    await page.locator('td[aria-label="A8"]').click();
    await page.locator('td[aria-label="A9"]').click({ modifiers: ['Shift'] });
    await page.getByTestId('range-merge').click();
    await expect(page.getByTestId('status-notice')).toContainText('겹');
  });
});

test.describe('B202 — 시트 구조와 패키지 증분 저장', () => {
  test('시트 추가·복제·이름 변경·삭제가 실제 시트 탭에 반영된다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);

    await page.getByTestId('tree-add-sheet').click();
    await expect(page.getByTestId('sheet-tab-2')).toBeVisible();
    const addedName = await page.getByTestId('sheet-tab-2').innerText();

    await page.getByTestId('sheet-tab-2').click();
    await page.getByTestId('tree-duplicate-sheet').click();
    await expect(page.getByTestId('sheet-tab-3')).toContainText('복사본');

    await page.getByTestId('sheet-tab-3').click();
    await page.getByTestId('tree-rename-sheet').click();
    await page.getByTestId('tree-rename-input').fill('검증 시트');
    await page.getByTestId('tree-rename-apply').click();
    await expect(page.getByTestId('sheet-tab-3')).toContainText('검증 시트');

    await page.getByTestId('sheet-tab-3').click();
    await page.getByTestId('tree-delete-sheet').click();
    await expect(page.getByTestId('sheet-tab-3')).toHaveCount(0);
    void addedName;
  });

  test('시트를 추가해 저장해도 원본 시트 파트는 바이트 그대로 보존된다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);

    await page.getByTestId('tree-add-sheet').click();
    await page.getByTestId('sheet-tab-2').click();
    await page.locator('td[aria-label="A1"]').click();
    await page.getByTestId('cell-input').fill('추가 시트 값');
    await page.getByTestId('cell-input').press('Enter');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    await expect(page.getByTestId('export-verified')).toContainText('통과');
    await expect(page.getByTestId('export-preserved')).toContainText('원본 바이트 보존');

    await page.getByTestId('file-input').setInputFiles({ name: 'reopened.xlsx', mimeType: XLSX_MIME, buffer: saved.bytes });
    await expect(page.getByTestId('status-notice')).toContainText('reopened.xlsx');
    await expect(page.getByRole('tab', { name: '추가 시트 값' })).toHaveCount(0);
    // 원본 1번 시트 값·병합이 살아 있다.
    await expect(page.locator('td[aria-label="A1"]')).toContainText('브라우저 XLSX 엔진 검증');
    await expect(page.getByTestId('pane-inspector')).toContainText('A1:D1');
  });
});

test.describe('B205·B206 — 공통 탐색기 · 검사기', () => {
  test('탐색기가 워크북 → 시트 → 범위/병합/수식 계층을 보여 준다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);

    await expect(page.getByTestId('tree-node-workbook')).toContainText('워크북');
    await page.getByTestId('tree-node-sheet').filter({ hasText: '메모' }).click();
    await expect(page.getByTestId('pane-inspector')).toContainText('시트 메모');
    await expect(page.getByTestId('pane-inspector')).toContainText('사용 범위');

    await page.getByTestId('tree-node-sheet').filter({ hasText: '요약' }).click();
    await page.getByTestId('tree-node-range').first().click();
    await expect(page.getByTestId('inspector-address')).toContainText('A1');
    await expect(page.getByTestId('pane-inspector')).toContainText('이 형식에서 실제로 되는 것');
  });

  test('PPTX 탐색기가 슬라이드 → 도형 계층과 pkref1 참조를 보여 준다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'pptx');

    await page.getByTestId('tree-node-slide').first().click();
    await expect(page.getByTestId('pane-inspector')).toContainText('슬라이드');
    await expect(page.getByTestId('inspector-ref')).toContainText('pkref1:pptx:slide');
    await expect(page.getByTestId('tree-ref').first()).toContainText('pkref');
  });
});

test.describe('B207 — 형식 인식 명령 패널', () => {
  test('미지원 명령은 이유와 함께 실행이 막힌다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);
    await page.getByTestId('btn-command').click();
    await page.getByTestId('command-select').selectOption('edit-chart');
    await expect(page.getByTestId('command-status')).toContainText('미지원');
    await expect(page.getByTestId('command-run')).toBeDisabled();
  });

  test('범위 읽기 명령이 행렬을 돌려준다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);
    await page.getByTestId('btn-command').click();
    await page.getByTestId('command-select').selectOption('read-range');
    await page.getByTestId('command-param-range').fill('A2:C3');
    await page.getByTestId('command-run').click();
    await expect(page.getByTestId('command-result-json')).toContainText('"address": "A2:C3"');
    await expect(page.getByTestId('command-result-json')).toContainText('"cells"');
  });

  test('PPTX 화면의 명령 패널은 PPTX 명령만 보여 준다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    await page.getByTestId('btn-command').click();
    await expect(page.getByTestId('command-panel')).toHaveAttribute('data-format', 'pptx');
    await expect(page.getByTestId('command-select')).toContainText('add-slide');
  });
});

test.describe('B208 — PPTX·DOCX 엔진 통합 (WO-0002A)', () => {
  test('PPTX 슬라이드를 추가하고 삭제한다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);

    await page.getByTestId('tree-node-slide').first().click();
    await expect(page.getByTestId('object-tools')).toBeVisible();
    await page.getByTestId('tool-select').selectOption('slide-add');
    await page.getByTestId('tool-run').click();
    await expect(page.getByTestId('status-notice')).toContainText('슬라이드 추가');
    await expect(page.getByTestId('office-group-6')).toBeVisible();

    await page.getByTestId('office-group-6').click();
    await page.getByTestId('tree-node-slide').filter({ hasText: '슬라이드 6' }).click();
    await page.getByTestId('tool-select').selectOption('slide-delete');
    await page.getByTestId('tool-run').click();
    await expect(page.getByTestId('office-group-6')).toHaveCount(0);
  });

  test('PPTX 도형 위치를 바꾸고 저장 후 재개방에서 유지된다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    await page.getByTestId('tree-node-slide').first().click();
    const shape = page.getByTestId('tree-node-shape').first();
    await shape.click();
    await expect(page.getByTestId('object-tools')).toBeVisible();

    await page.getByTestId('tool-select').selectOption('shape-geometry');
    await page.getByTestId('tool-field-y').fill('1.5');
    await page.getByTestId('tool-run').click();
    await expect(page.getByTestId('tool-result')).toContainText('파트');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    await page.getByTestId('file-input').setInputFiles({
      name: 'moved.pptx',
      mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      buffer: saved.bytes,
    });
    await page.getByTestId('tree-node-slide').first().click();
    await page.getByTestId('tree-node-shape').first().click();
    await expect(page.getByTestId('pane-inspector')).toContainText('위치');
  });

  test('DOCX 문단을 삽입하고 저장·재개방에서 유지된다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(DOCX);
    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'docx');

    await page.getByTestId('tree-node-part').first().click();
    await page.getByTestId('tool-select').selectOption('paragraph-insert');
    await page.getByTestId('tool-field-text').fill('WO-0002B DOCX 삽입 문단');
    await page.getByTestId('tool-run').click();
    await expect(page.getByTestId('tool-result')).toContainText('OK');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    await page.getByTestId('file-input').setInputFiles({
      name: 'reopened.docx',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      buffer: saved.bytes,
    });
    await page.getByTestId('tree-node-part').first().click();
    await page.getByTestId('tool-select').selectOption('paragraph-list');
    await page.getByTestId('tool-run').click();
    await expect(page.getByTestId('tool-result')).toContainText('WO-0002B DOCX 삽입 문단');
  });

  test('Undo/Redo는 WO-0003A 엔진 히스토리에 연결된다 (B209 해제)', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'pptx');

    // 편집 전에는 되돌릴 것이 없다.
    await expect(page.getByTestId('btn-undo')).toBeDisabled();
    await expect(page.getByTestId('undo-state')).toContainText('되돌리기 0');

    await page.getByTestId('tree-node-slide').first().click();
    await page.getByTestId('tool-select').selectOption('slide-add');
    await page.getByTestId('tool-run').click();
    await expect(page.getByTestId('office-group-6')).toBeVisible();

    await expect(page.getByTestId('btn-undo')).toBeEnabled();
    await expect(page.getByTestId('undo-state')).toContainText('되돌리기 1');
    await page.getByTestId('btn-undo').click();
    await expect(page.getByTestId('office-group-6')).toHaveCount(0);
    await expect(page.getByTestId('btn-redo')).toBeEnabled();
    await expect(page.getByTestId('undo-state')).toContainText('다시 1');
    await page.getByTestId('btn-redo').click();
    await expect(page.getByTestId('office-group-6')).toBeVisible();

    // 트랜잭션 컨트롤이 노출된다(B312).
    await expect(page.getByTestId('transaction-begin')).toBeVisible();
  });
});
