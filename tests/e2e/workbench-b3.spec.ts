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
 * WO-0003B — 고급 워크벤치 Gate B3 (B301~B313).
 *
 * `Open → Discover Objects → Preview → Select Object → Edit → Validate → Export → Reopen`
 * 흐름을 XLSX·PPTX·DOCX 세 형식 모두에서 확인한다.
 */
const here = dirname(fileURLToPath(import.meta.url));
const ADVANCED = resolve(here, '../../fixtures/xlsx/advanced-workbook.xlsx');
const LARGE = resolve(here, '../../fixtures/xlsx/large-workbook.xlsx');
const PPTX = resolve(here, '../../fixtures/pptx/base-deck.pptx');
const DOCX = resolve(here, '../../fixtures/docx/base-report.docx');

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';

async function download(page: Page, trigger: () => Promise<void>): Promise<{ name: string; bytes: Buffer }> {
  const pending = page.waitForEvent('download');
  await trigger();
  const result = await pending;
  const path = await result.path();
  if (path === null) throw new Error('다운로드 경로를 얻지 못했습니다.');
  return { name: result.suggestedFilename(), bytes: readFileSync(path) };
}

async function openXlsx(page: Page, path: string): Promise<void> {
  await page.goto('/');
  await page.getByTestId('file-input').setInputFiles(path);
  await expect(page.getByTestId('status-notice')).toContainText('시트');
}

async function runCommand(page: Page, command: string, params: Record<string, string> = {}): Promise<void> {
  if (!(await page.getByTestId('command-panel').isVisible().catch(() => false))) {
    await page.getByTestId('btn-command').click();
  }
  await page.getByTestId('command-tab-command').click();
  await page.getByTestId('command-select').selectOption(command);
  for (const [name, value] of Object.entries(params)) {
    await page.getByTestId(`command-param-${name}`).fill(value);
  }
  await page.getByTestId('command-run').click();
}

test.describe('B301·B302·B303 — XLSX 객체·보존', () => {
  test('표·차트·OLE·컨트롤 인벤토리가 검사기에 나타난다', async ({ page }) => {
    await openXlsx(page, ADVANCED);
    await expect(page.getByTestId('inspector-objects')).toContainText('SalesTable');
    await expect(page.getByTestId('inspector-objects')).toContainText('매출 차트');
    await expect(page.getByTestId('inspector-objects')).toContainText('conditionalFormatting 2');
    await expect(page.getByTestId('inspector-objects')).toContainText('oleObject 1');
    await expect(page.getByTestId('inspector-objects')).toContainText('control 1');
  });

  test('차트 제목을 바꿔 저장·재개방해도 시트 보존 기능이 그대로다', async ({ page }) => {
    await openXlsx(page, ADVANCED);
    await runCommand(page, 'chart-title', { chart: 'xl/charts/chart1.xml', title: '분기 매출' });
    await expect(page.getByTestId('command-result-json')).toContainText('"after": "분기 매출"');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    await expect(page.getByTestId('export-verified')).toContainText('통과');

    await page.getByTestId('file-input').setInputFiles({ name: 'reopened.xlsx', mimeType: XLSX_MIME, buffer: saved.bytes });
    await expect(page.getByTestId('status-notice')).toContainText('reopened.xlsx');
    await expect(page.getByTestId('inspector-objects')).toContainText('분기 매출');
    await expect(page.getByTestId('inspector-objects')).toContainText('conditionalFormatting 2');
  });

  test('시트를 편집해 저장해도 조건부 서식·개체·OLE가 남는다', async ({ page }) => {
    await openXlsx(page, ADVANCED);
    await page.locator('td[aria-label="B7"]').click();
    await page.getByTestId('cell-input').fill('999');
    await page.getByTestId('cell-input').press('Enter');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    await expect(page.getByTestId('export-verified')).toContainText('통과');
    await expect(page.getByTestId('export-preserved')).toContainText('원본 바이트 보존');

    await page.getByTestId('file-input').setInputFiles({ name: 'roundtrip.xlsx', mimeType: XLSX_MIME, buffer: saved.bytes });
    await expect(page.locator('td[aria-label="B7"]')).toContainText('999');
    await expect(page.getByTestId('inspector-objects')).toContainText('conditionalFormatting 2');
    await expect(page.getByTestId('inspector-objects')).toContainText('dataValidation 1');
    await expect(page.getByTestId('inspector-objects')).toContainText('oleObject 1');
    await expect(page.getByTestId('inspector-objects')).toContainText('control 1');
  });

  test('표 이름을 바꾸고 저장해도 표 관계가 유지된다', async ({ page }) => {
    await openXlsx(page, ADVANCED);
    await runCommand(page, 'table-update', { table: 'SalesTable', name: 'SalesRenamed' });
    await expect(page.getByTestId('command-result-json')).toContainText('SalesRenamed');
    const saved = await download(page, () => page.getByTestId('btn-export').click());
    await expect(page.getByTestId('export-verified')).toContainText('통과');
    await page.getByTestId('file-input').setInputFiles({ name: 'table.xlsx', mimeType: XLSX_MIME, buffer: saved.bytes });
    await expect(page.getByTestId('inspector-objects')).toContainText('SalesRenamed');
  });
});

test.describe('B306 — 고밀도 XLSX 그리드', () => {
  test('대형 시트는 보이는 구간만 렌더링하고 끝행까지 스크롤된다', async ({ page }) => {
    await openXlsx(page, LARGE);
    await expect(page.getByTestId('sheet-grid')).toBeVisible();
    const scroll = page.locator('.sheet__scroll');
    await expect(scroll).toHaveAttribute('data-virtualized', 'true');

    const rendered = await page.locator('tbody tr[data-row]').count();
    expect(rendered).toBeLessThan(120);

    await page.evaluate(() => {
      const element = document.querySelector('.sheet__scroll');
      if (element !== null) element.scrollTop = element.scrollHeight;
    });
    await expect(page.locator('tr[data-row="1201"]')).toBeVisible();

    // 밀도 토글이 행 높이를 바꾼다(B306).
    await page.getByTestId('grid-density').click();
    await expect(page.getByTestId('grid-density')).toHaveAttribute('aria-pressed', 'true');
  });
});

test.describe('B312 — XLSX 되돌리기/다시 실행', () => {
  test('셀 편집을 되돌리고 다시 실행한다', async ({ page }) => {
    await openXlsx(page, ADVANCED);
    await expect(page.getByTestId('btn-undo')).toBeDisabled();

    await page.locator('td[aria-label="B10"]').click();
    await page.getByTestId('cell-input').fill('777');
    await page.getByTestId('cell-input').press('Enter');
    await expect(page.locator('td[aria-label="B10"]')).toContainText('777');
    await expect(page.getByTestId('btn-undo')).toBeEnabled();

    await page.getByTestId('btn-undo').click();
    await expect(page.locator('td[aria-label="B10"]')).not.toContainText('777');
    await expect(page.getByTestId('btn-redo')).toBeEnabled();

    await page.getByTestId('btn-redo').click();
    await expect(page.locator('td[aria-label="B10"]')).toContainText('777');
  });
});

test.describe('B311 — 배치 명령', () => {
  test('여러 명령을 순서대로 실행하고 단계별 결과를 남긴다', async ({ page }) => {
    await openXlsx(page, ADVANCED);
    await page.getByTestId('btn-command').click();
    await page.getByTestId('command-tab-batch').click();
    await expect(page.getByTestId('batch-panel')).toBeVisible();

    await page.getByTestId('batch-command-0').selectOption('write-cell');
    await page.getByTestId('batch-json-0').fill('{"sheet":"표","cell":"B6","value":"450"}');
    await page.getByTestId('batch-add').click();
    await page.getByTestId('batch-command-1').selectOption('style-range');
    await page.getByTestId('batch-json-1').fill('{"sheet":"표","range":"B6","bold":"true"}');
    await page.getByTestId('batch-run').click();

    await expect(page.getByTestId('batch-result')).toHaveAttribute('data-committed', 'true');
    await expect(page.getByTestId('batch-outcome')).toHaveCount(2);
    await expect(page.getByTestId('batch-result')).toContainText('2/2단계 성공');

    await page.getByTestId('command-tab-command').click();
    await runCommand(page, 'read-cell', { sheet: '표', cell: 'B6' });
    await expect(page.getByTestId('command-result-json')).toContainText('"value": 450');
  });

  test('all-or-nothing은 실패한 배치를 전부 되돌린다', async ({ page }) => {
    await openXlsx(page, ADVANCED);
    await page.getByTestId('btn-command').click();
    await page.getByTestId('command-tab-batch').click();
    await page.getByTestId('batch-command-0').selectOption('write-cell');
    await page.getByTestId('batch-json-0').fill('{"sheet":"표","cell":"C4","value":"되돌릴 값"}');
    await page.getByTestId('batch-add').click();
    await page.getByTestId('batch-command-1').selectOption('read-cell');
    await page.getByTestId('batch-json-1').fill('{"sheet":"없는시트","cell":"A1"}');
    await page.getByTestId('batch-run').click();

    await expect(page.getByTestId('batch-result')).toHaveAttribute('data-committed', 'false');
    await page.getByTestId('command-tab-command').click();
    await page.getByTestId('command-panel').getByTestId('command-select').selectOption('read-cell');
    await page.getByTestId('command-param-sheet').fill('표');
    await page.getByTestId('command-param-cell').fill('C4');
    await page.getByTestId('command-run').click();
    await expect(page.getByTestId('command-result-json')).toContainText('"text": ""');
  });
});

test.describe('B305 — PPTX 슬라이드 프리뷰', () => {
  test('도형이 배치된 슬라이드를 그리고 선택하면 검사기가 따라온다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    await expect(page.getByTestId('pptx-preview')).toBeVisible();
    await expect(page.getByTestId('pptx-preview-note')).toContainText('개 요소 배치');

    const items = page.locator('[data-testid^="slide-item-"]');
    expect(await items.count()).toBeGreaterThan(0);
    await items.first().click();
    await expect(page.getByTestId('pane-inspector')).toContainText('도형');

    await page.getByTestId('office-group-2').click();
    await expect(page.getByTestId('pptx-preview')).toBeVisible();
  });

  test('런 텍스트를 바꾸면 프리뷰에 즉시 반영된다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    const input = page.getByTestId('office-run-input').first();
    await input.fill('프리뷰 반영 확인');
    await input.press('Enter');
    await expect(page.getByTestId('status-notice')).toContainText('파트 갱신');
    await expect(page.getByTestId('pptx-preview')).toContainText('프리뷰 반영 확인');
  });
});

test.describe('B307 — DOCX 문서 프리뷰', () => {
  test('문단과 표를 조판하고 미지원 요소를 명시한다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(DOCX);
    await expect(page.getByTestId('docx-preview')).toBeVisible();
    await expect(page.getByTestId('docx-paragraph-0')).toBeVisible();
    await expect(page.getByTestId('docx-table-0')).toBeVisible();
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단');
    // R1.3 FINAL B — inline 그림은 실제 <img>로 렌더링되고, 남은 미지원(각주·미주)만 명시된다.
    await expect(page.getByTestId('docx-image')).toHaveCount(1);
    await expect(page.getByTestId('docx-preview-note')).toContainText('미지원: 각주·미주');
    await expect(page.getByTestId('docx-preview-note')).not.toContainText('미지원: 그림');
  });
});

test.describe('B312 — PPTX 트랜잭션', () => {
  test('커밋 전 취소하면 편집이 사라지고, 커밋은 한 단계로 되돌아간다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    await expect(page.getByTestId('transaction-begin')).toBeVisible();

    const input = page.getByTestId('office-run-input').first();
    const original = await input.inputValue();

    await page.getByTestId('transaction-begin').click();
    await expect(page.getByTestId('transaction-state')).toContainText('트랜잭션 열림');
    await input.fill('트랜잭션 임시값');
    await input.press('Enter');
    await expect(page.getByTestId('pptx-preview')).toContainText('트랜잭션 임시값');

    await page.getByTestId('transaction-abort').click();
    await expect(page.getByTestId('pptx-preview')).not.toContainText('트랜잭션 임시값');
    await expect(input).toHaveValue(original);

    await page.getByTestId('transaction-begin').click();
    await input.fill('트랜잭션 커밋값');
    await input.press('Enter');
    await page.getByTestId('transaction-commit').click();
    await expect(page.getByTestId('undo-state')).toContainText('되돌리기 1');
    await expect(page.getByTestId('pptx-preview')).toContainText('트랜잭션 커밋값');

    await page.getByTestId('btn-undo').click();
    await expect(input).toHaveValue(original);
  });
});

test.describe('B311 — PPTX 배치', () => {
  test('엔진 batch.execute로 두 슬라이드를 한 번에 추가한다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    await page.getByTestId('btn-command').click();
    await page.getByTestId('command-tab-batch').click();

    await page.getByTestId('batch-command-0').fill('pptx.slide.add');
    await page.getByTestId('batch-json-0').fill('{"title":"배치 1"}');
    await page.getByTestId('batch-add').click();
    await page.getByTestId('batch-command-1').fill('pptx.slide.add');
    await page.getByTestId('batch-json-1').fill('{"title":"배치 2"}');
    await page.getByTestId('batch-run').click();

    await expect(page.getByTestId('batch-result')).toHaveAttribute('data-committed', 'true');
    await expect(page.getByTestId('office-group-6')).toBeVisible();
    await expect(page.getByTestId('office-group-7')).toBeVisible();
  });

  test('실패하는 배치는 원자적으로 롤백된다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    await page.getByTestId('btn-command').click();
    await page.getByTestId('command-tab-batch').click();

    await page.getByTestId('batch-command-0').fill('pptx.slide.add');
    await page.getByTestId('batch-json-0').fill('{"title":"롤백"}');
    await page.getByTestId('batch-add').click();
    await page.getByTestId('batch-command-1').fill('pptx.shape.setGeometry');
    await page.getByTestId('batch-json-1').fill('{"slideIndex":0,"shapeId":"9999","x":100}');
    await page.getByTestId('batch-run').click();

    await expect(page.getByTestId('batch-result')).toHaveAttribute('data-committed', 'false');
    await expect(page.getByTestId('office-group-6')).toHaveCount(0);
  });
});

test.describe('B313 — 검증·미지원 명확화 · 레이아웃', () => {
  test('검사기가 검증 상태와 미지원 범위를 보여 준다', async ({ page }) => {
    await openXlsx(page, ADVANCED);
    await expect(page.getByTestId('inspector-validation')).toContainText('검증');
    await expect(page.getByTestId('inspector-unsupported')).toContainText('차트');
    // R1.1 D-7 — XLSX도 엔진 히스토리(xlsx.history.*)로 일원화했다(스냅샷 스택 제거).
    await expect(page.getByTestId('inspector-undo')).toContainText('엔진');
  });

  test('탐색기·검사기 리사이즈 핸들이 크기를 바꾸고 더블클릭으로 초기화한다', async ({ page }) => {
    await page.goto('/');
    const layout = page.getByTestId('workbench-layout');
    const before = await layout.evaluate((element) => getComputedStyle(element).getPropertyValue('--explorer-w').trim());
    expect(before).toBe('232px');

    const handle = page.getByTestId('resizer-explorer');
    const box = await handle.boundingBox();
    if (box === null) throw new Error('리사이즈 핸들을 찾지 못했습니다.');
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.mouse.down();
    await page.mouse.move(box.x + box.width / 2 + 70, box.y + box.height / 2, { steps: 5 });
    await page.mouse.up();
    const after = await layout.evaluate((element) => getComputedStyle(element).getPropertyValue('--explorer-w').trim());
    expect(after).not.toBe('232px');

    await handle.dblclick();
    await expect
      .poll(async () => layout.evaluate((element) => getComputedStyle(element).getPropertyValue('--explorer-w').trim()))
      .toBe('232px');
  });
});
