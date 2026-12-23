import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

/**
 * R1.1 M-1 — UI 직접 편집(B1 PPTX 캔버스 · B2 DOCX 본문 · B3 XLSX 셀 편집기·탐색·TSV) +
 * m-3 저장 경계 실제 화면 회귀.
 *
 *  - B1: 캔버스 선택·드래그 이동/리사이즈/회전(pointerup 단일 커밋 = Undo 1단계)·삭제·
 *        복제·z-order·인라인 텍스트 편집 + CDP `Input.imeSetComposition` IME 가드
 *  - B2: 본문 문단 더블클릭 인라인 편집·Enter 분할·선두 Backspace 병합·표 경계 거부 +
 *        CDP IME 가드
 *  - B3: 셀 더블클릭/문자 입력 인라인 편집기·수식줄 동기화·키보드 탐색(Home/End/Ctrl+화살표·
 *        Tab/Enter)·Ctrl+C/X/V TSV(붙여넣기는 `xlsx.range.set` 경유) + CDP IME 가드
 *  - m-3: PPTX·DOCX 저장 성공 뒤 커널 `doc.markSaved()`가 병합 체인을 닫아, 저장 뒤 편집이
 *        저장 전 Undo 단위와 합쳐지지 않는다(D-7).
 *
 * OS 실제 한글 IME(macOS 두벌식·Windows MS IME)와 Desktop G10 실기는 이 환경에 없어
 * NOT RUN이다(브라우저 조합 이벤트만 CDP로 만든다).
 */
const here = dirname(fileURLToPath(import.meta.url));
const DOCX = resolve(here, '../../fixtures/docx/complex-report.docx');
const PPTX = resolve(here, '../../fixtures/pptx/complex-deck.pptx');
const XLSX = resolve(here, '../../fixtures/xlsx/browser-workbook.xlsx');
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const ORIGIN = 'http://127.0.0.1:4173';

async function openOffice(page: Page, kind: 'pptx' | 'docx', path: string, name: string): Promise<void> {
  await page.getByTestId('file-input').setInputFiles({
    name,
    mimeType: kind === 'pptx' ? PPTX_MIME : DOCX_MIME,
    buffer: readFileSync(path),
  });
  await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', kind);
}

async function openXlsx(page: Page): Promise<void> {
  await page.getByTestId('file-input').setInputFiles(XLSX);
  await expect(page.getByTestId('status-notice')).toContainText('browser-workbook.xlsx');
}

function saveState(page: Page) {
  return page.getByTestId('save-state');
}

/** CDP로 실제 조합 이벤트를 만든다 — `fill()`은 조합을 만들지 않는다(Q7). */
async function imeSession(page: Page) {
  const client = await page.context().newCDPSession(page);
  return {
    async compose(text: string): Promise<void> {
      await client.send('Input.imeSetComposition', {
        text,
        selectionStart: text.length,
        selectionEnd: text.length,
      });
    },
    async finish(text: string): Promise<void> {
      await client.send('Input.insertText', { text });
    },
    async detach(): Promise<void> {
      await client.detach();
    },
  };
}

async function dragBy(page: Page, from: { x: number; y: number }, dx: number, dy: number, steps = 6): Promise<void> {
  await page.mouse.move(from.x, from.y);
  await page.mouse.down();
  for (let index = 1; index <= steps; index += 1) {
    await page.mouse.move(from.x + (dx * index) / steps, from.y + (dy * index) / steps);
  }
  await page.mouse.up();
}

async function dragTo(page: Page, from: { x: number; y: number }, to: { x: number; y: number }, steps = 8): Promise<void> {
  await page.mouse.move(from.x, from.y);
  await page.mouse.down();
  for (let index = 1; index <= steps; index += 1) {
    await page.mouse.move(from.x + ((to.x - from.x) * index) / steps, from.y + ((to.y - from.y) * index) / steps);
  }
  await page.mouse.up();
}

test.describe('R1.1 M-1/B1 — PPTX 캔버스 직접 편집', () => {
  test('선택·드래그 이동·리사이즈·회전·삭제 — pointerup 단일 커밋과 Undo', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await page.goto('/');
    await openOffice(page, 'pptx', PPTX, 'complex-deck.pptx');
    const item = page.getByTestId('slide-item-2');
    await expect(item).toBeVisible();
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 선택 — 선택 프레임·8방향 핸들·회전 손잡이·도구 막대
    await item.click();
    await expect(item).toHaveClass(/slide__item--selected/);
    await expect(page.getByTestId('pptx-shape-toolbar')).toBeVisible();
    for (const handle of ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']) {
      await expect(page.getByTestId(`pptx-handle-${handle}`)).toBeVisible();
    }
    await expect(page.getByTestId('pptx-rotate-handle')).toBeVisible();

    // 드래그 이동 — pointerup에서 한 번만 커밋 → Undo 1단계로 원래 자리
    const box0 = await item.boundingBox();
    if (box0 === null) throw new Error('slide item has no box');
    await dragBy(page, { x: box0.x + box0.width / 2, y: box0.y + box0.height / 2 }, 48, 24);
    await expect(page.getByTestId('status-notice')).toContainText('도형 조정');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');
    const box1 = await item.boundingBox();
    if (box1 === null) throw new Error('slide item has no box after move');
    expect(box1.x - box0.x).toBeGreaterThan(30);
    expect(box1.y - box0.y).toBeGreaterThan(10);

    await page.getByTestId('btn-undo').click();
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
    const boxUndo = await item.boundingBox();
    if (boxUndo === null) throw new Error('slide item has no box after undo');
    expect(Math.abs(boxUndo.x - box0.x)).toBeLessThan(2);
    expect(Math.abs(boxUndo.y - box0.y)).toBeLessThan(2);

    // 리사이즈(남동쪽 핸들) — 왼쪽·위 고정, 너비·높이 증가
    const beforeResize = await item.boundingBox();
    if (beforeResize === null) throw new Error('slide item has no box before resize');
    const handleBox = await page.getByTestId('pptx-handle-se').boundingBox();
    if (handleBox === null) throw new Error('resize handle has no box');
    await dragBy(page, { x: handleBox.x + handleBox.width / 2, y: handleBox.y + handleBox.height / 2 }, 36, 18);
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');
    const afterResize = await item.boundingBox();
    if (afterResize === null) throw new Error('slide item has no box after resize');
    expect(afterResize.width - beforeResize.width).toBeGreaterThan(20);
    expect(afterResize.height - beforeResize.height).toBeGreaterThan(8);
    expect(Math.abs(afterResize.x - beforeResize.x)).toBeLessThan(2);

    await page.getByTestId('btn-undo').click();
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
    const afterResizeUndo = await item.boundingBox();
    if (afterResizeUndo === null) throw new Error('slide item has no box after resize undo');
    expect(Math.abs(afterResizeUndo.width - beforeResize.width)).toBeLessThan(2);
    expect(Math.abs(afterResizeUndo.height - beforeResize.height)).toBeLessThan(2);

    // 회전 — 회전 손잡이를 도형 중심 오른쪽으로 끌어 회전각이 바뀐다
    await item.click();
    const rotateBox = await item.boundingBox();
    if (rotateBox === null) throw new Error('slide item has no box before rotate');
    const center = { x: rotateBox.x + rotateBox.width / 2, y: rotateBox.y + rotateBox.height / 2 };
    const rotateHandle = await page.getByTestId('pptx-rotate-handle').boundingBox();
    if (rotateHandle === null) throw new Error('rotate handle has no box');
    await dragTo(
      page,
      { x: rotateHandle.x + rotateHandle.width / 2, y: rotateHandle.y + rotateHandle.height / 2 },
      { x: center.x + 80, y: center.y },
    );
    const rotation = Number(await item.getAttribute('data-rotation'));
    expect(Math.abs(rotation)).toBeGreaterThan(20);
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    await page.getByTestId('btn-undo').click();
    await expect(item).toHaveAttribute('data-rotation', '0.00');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // Delete 키 삭제 — 입력 포커스가 아닐 때
    const item4 = page.getByTestId('slide-item-4');
    await item4.click();
    await page.keyboard.press('Delete');
    await expect(page.getByTestId('slide-item-4')).toHaveCount(0);
    await expect(page.getByTestId('status-notice')).toContainText('도형 삭제');
    await page.getByTestId('btn-undo').click();
    await expect(page.getByTestId('slide-item-4')).toHaveCount(1);

    expect(pageErrors).toEqual([]);
  });

  test('복제·z-order·인라인 텍스트 편집 + CDP IME 가드', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await page.goto('/');
    await openOffice(page, 'pptx', PPTX, 'complex-deck.pptx');
    const item = page.getByTestId('slide-item-2');
    const items = page.locator('[data-testid^="slide-item-"]');
    const count = await items.count();

    // 복제 — 도구 막대와 Ctrl+D 단축키 둘 다
    await item.click();
    await page.getByTestId('pptx-shape-duplicate').click();
    await expect(items).toHaveCount(count + 1);
    await expect(page.getByTestId('status-notice')).toContainText('도형 복제');
    await item.click();
    await page.keyboard.press('Control+d');
    await expect(items).toHaveCount(count + 2);

    // z-order — 도구 막대·단축키
    await item.click();
    await page.getByTestId('pptx-z-front').click();
    await expect(page.getByTestId('status-notice')).toContainText('Z 순서 · 맨 앞으로');
    await page.keyboard.press('Control+[');
    await expect(page.getByTestId('status-notice')).toContainText('Z 순서 · 뒤로 한 단계');
    await page.keyboard.press('Control+Shift+]');
    await expect(page.getByTestId('status-notice')).toContainText('Z 순서 · 맨 앞으로');

    // 인라인 텍스트 편집 — 더블클릭으로 편집기 오버레이
    await item.dblclick();
    const editor = page.getByTestId('pptx-inline-editor');
    await expect(editor).toBeVisible();
    await expect(editor).toHaveValue('Office Standalone');

    // CDP 조합 이벤트 — 조합 중 Enter는 커밋하지 않는다(Q7)
    const ime = await imeSession(page);
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');
    const revisionBefore = await page.getByTestId('status-notice').innerText();
    await editor.fill('');
    await ime.compose('ㅍ');
    await ime.compose('프');
    await ime.compose('프레');
    await expect(editor).toHaveValue('프레');
    await page.keyboard.press('Enter');
    await expect(editor).toBeVisible();
    await expect(page.getByTestId('status-notice')).toHaveText(revisionBefore);

    // 조합 종료 뒤 바깥 클릭(blur) 한 번 = 최소 구간 편집 1회 커밋(R1.1 M-2 — Enter는 분할, blur는 커밋)
    await ime.finish('프레젠');
    await expect(editor).toHaveValue('프레젠');
    await page.getByTestId('pptx-preview-note').click();
    await expect(editor).toHaveCount(0);
    await expect(item).toContainText('프레젠');
    await expect(page.getByTestId('status-notice')).toContainText('텍스트 편집');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    // Undo 1단계로 원문 복귀
    await page.getByTestId('btn-undo').click();
    await expect(item).toContainText('Office Standalone');

    // Enter = 캐럿 위치 문단 분할(pptx.paragraph.split 1회) — "Office| Standalone"
    await item.dblclick();
    await expect(editor).toHaveValue('Office Standalone');
    await editor.evaluate((element) => {
      const area = element as HTMLTextAreaElement;
      area.setSelectionRange(7, 7);
    });
    await page.keyboard.press('Enter');
    await expect(editor).toHaveValue('Standalone');
    await expect(item.locator('.slide__text-paragraph')).toHaveCount(1);
    await expect(item.locator('.slide__text-paragraph').nth(0)).toHaveText('Office');
    await page.keyboard.press('Escape');
    await expect(editor).toHaveCount(0);
    await expect(item.locator('.slide__text-paragraph')).toHaveCount(2);
    await expect(item.locator('.slide__text-paragraph').nth(0)).toHaveText('Office');
    await expect(item.locator('.slide__text-paragraph').nth(1)).toHaveText('Standalone');
    // 분할 1회 = Undo 1단계
    await page.getByTestId('btn-undo').click();
    await expect(item.locator('.slide__text-paragraph')).toHaveCount(1);
    await expect(item).toContainText('Office Standalone');

    // Escape는 편집을 취소한다
    await item.dblclick();
    await editor.fill('취소할 텍스트');
    await page.keyboard.press('Escape');
    await expect(editor).toHaveCount(0);
    await expect(item).toContainText('Office Standalone');

    await ime.detach();
    expect(pageErrors).toEqual([]);
  });

  test('인라인 편집 후 Ctrl+S 저장 → 저장됨, 저장 경계 뒤 편집은 별도 Undo 단계(m-3·D-7)', async ({ page }) => {
    await page.goto('/');
    await openOffice(page, 'pptx', PPTX, 'complex-deck.pptx');
    const item = page.getByTestId('slide-item-2');

    await item.dblclick();
    await page.getByTestId('pptx-inline-editor').fill('저장 전 편집');
    await page.getByTestId('pptx-preview-note').click();
    await expect(item).toContainText('저장 전 편집');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    const downloadPromise = page.waitForEvent('download');
    await page.keyboard.press('Control+s');
    const download = await downloadPromise;
    expect(download.suggestedFilename()).toBe('complex-deck.pptx');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 저장 뒤 같은 문단 편집 — 저장 경계가 체인을 닫아 저장 전 Undo 단위와 분리된다
    await item.dblclick();
    await page.getByTestId('pptx-inline-editor').fill('저장 뒤 편집');
    await page.getByTestId('pptx-preview-note').click();
    await expect(item).toContainText('저장 뒤 편집');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    await page.getByTestId('btn-undo').click();
    await expect(item).toContainText('저장 전 편집');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
    await page.getByTestId('btn-undo').click();
    await expect(item).toContainText('Office Standalone');
  });
});

test.describe('R1.1 M-1/B2 — DOCX 본문 인라인 편집', () => {
  test('IME 가드와 함께 인라인 편집 → Enter 분할', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await page.goto('/');
    await openOffice(page, 'docx', DOCX, 'complex-report.docx');
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 11개 · 표 1개');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    const p2 = page.getByTestId('docx-paragraph-2');
    await p2.dblclick();
    const editor = page.getByTestId('docx-inline-editor');
    await expect(editor).toBeVisible();
    await expect(editor).toHaveValue('Independent paragraph (must stay byte-identical).');

    // CDP 조합 중 Enter — 분할·커밋하지 않는다(Q7)
    const ime = await imeSession(page);
    await editor.fill('');
    await ime.compose('ㅎ');
    await ime.compose('하');
    await ime.compose('한');
    await expect(editor).toHaveValue('한');
    await page.keyboard.press('Enter');
    await expect(editor).toBeVisible();
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 11개');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 조합 종료 뒤 Enter — 문단 분할(docx.text.edit + docx.paragraph.split)
    await ime.finish('한글');
    await expect(editor).toHaveValue('한글');
    await page.keyboard.press('Enter');
    await expect(page.getByTestId('docx-paragraph-2')).toContainText('한글');
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 12개');
    // 새 문단(3) 편집기로 이어서 편집한다
    await expect(page.getByTestId('docx-paragraph-3')).toHaveAttribute('data-editing', 'true');
    await expect(page.getByTestId('docx-inline-editor')).toHaveValue('');
    await page.keyboard.press('Escape');
    await expect(page.getByTestId('docx-inline-editor')).toHaveCount(0);
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    // Undo 2단계 — 방금 분할과 텍스트 편집
    await page.getByTestId('btn-undo').click();
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 11개');
    await page.getByTestId('btn-undo').click();
    await expect(page.getByTestId('docx-paragraph-2')).toContainText('Independent paragraph (must stay byte-identical).');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    await ime.detach();
    expect(pageErrors).toEqual([]);
  });

  test('가운데 Enter 분할 · 문단 선두 Backspace 병합 · 표 경계 거부 안내', async ({ page }) => {
    await page.goto('/');
    await openOffice(page, 'docx', DOCX, 'complex-report.docx');
    const editor = page.getByTestId('docx-inline-editor');

    // 가운데(10번째 문자)에서 Enter 분할
    await page.getByTestId('docx-paragraph-2').dblclick();
    await expect(editor).toBeVisible();
    await editor.evaluate((element) => {
      const area = element as HTMLTextAreaElement;
      area.setSelectionRange(10, 10);
    });
    await page.keyboard.press('Enter');
    await expect(page.getByTestId('docx-paragraph-2')).toHaveText('Independen');
    await expect(page.getByTestId('docx-paragraph-3')).toHaveAttribute('data-editing', 'true');
    await expect(page.getByTestId('docx-inline-editor')).toHaveValue('t paragraph (must stay byte-identical).');
    await page.keyboard.press('Escape');
    await page.getByTestId('btn-undo').click();
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 11개');
    await expect(page.getByTestId('docx-paragraph-2')).toContainText('Independent paragraph (must stay byte-identical).');

    // 문단 선두 Backspace → 앞 문단(1)과 병합
    await page.getByTestId('docx-paragraph-2').dblclick();
    await expect(editor).toBeVisible();
    await page.keyboard.press('Home');
    await page.keyboard.press('Backspace');
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 10개');
    await expect(page.getByTestId('docx-paragraph-1')).toContainText('target run.Independent paragraph');
    await expect(page.getByTestId('docx-paragraph-1')).toHaveAttribute('data-editing', 'true');
    await page.keyboard.press('Escape');
    await page.getByTestId('btn-undo').click();
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 11개');
    await expect(page.getByTestId('docx-paragraph-2')).toContainText('Independent paragraph');

    // 표를 사이에 둔 문단(8|9) 병합은 엔진 거부 → 오류 안내, 편집기는 유지된다
    await page.getByTestId('docx-paragraph-9').dblclick();
    await expect(editor).toHaveValue('Second section below (section break).');
    await page.keyboard.press('Home');
    await page.keyboard.press('Backspace');
    await expect(page.getByTestId('status-notice')).toContainText('문단 합치기 실패');
    await expect(page.getByTestId('status-notice')).toContainText('UNSUPPORTED_FEATURE');
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 11개');
    await expect(editor).toBeVisible();
    await page.keyboard.press('Escape');
    await expect(editor).toHaveCount(0);
  });

  test('blur 커밋과 Ctrl+S 저장 경계 — 저장 뒤 편집이 저장 전 Undo 단위와 분리된다(m-3·D-7)', async ({ page }) => {
    await page.goto('/');
    await openOffice(page, 'docx', DOCX, 'complex-report.docx');

    // 더블클릭 → 편집 → 다른 문단 클릭(blur)으로 커밋
    await page.getByTestId('docx-paragraph-3').dblclick();
    const editor = page.getByTestId('docx-inline-editor');
    await expect(editor).toBeVisible();
    await editor.fill('직접 고친 문단');
    await page.getByTestId('docx-paragraph-4').click();
    await expect(page.getByTestId('docx-paragraph-3')).toContainText('직접 고친 문단');
    await expect(page.getByTestId('status-notice')).toContainText('문단 편집');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    // 저장 성공 — 커널 markSaved() 저장 경계
    const downloadPromise = page.waitForEvent('download');
    await page.keyboard.press('Control+s');
    const download = await downloadPromise;
    expect(download.suggestedFilename()).toBe('complex-report.docx');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 저장 뒤 같은 문단을 다시 편집 — 같은 mergeKey라도 저장 경계가 체인을 닫아 별도 Undo 단위
    await page.getByTestId('docx-paragraph-3').dblclick();
    await page.getByTestId('docx-inline-editor').fill('저장 뒤 편집');
    await page.getByTestId('docx-paragraph-4').click();
    await expect(page.getByTestId('docx-paragraph-3')).toContainText('저장 뒤 편집');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    await page.getByTestId('btn-undo').click();
    await expect(page.getByTestId('docx-paragraph-3')).toContainText('직접 고친 문단');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
    await page.getByTestId('btn-undo').click();
    await expect(page.getByTestId('docx-paragraph-3')).toContainText('Callout style paragraph');
  });
});

test.describe('R1.1 M-1/B3 — XLSX 셀 내 편집기 · 키보드 탐색 · TSV 클립보드', () => {
  test('키보드 탐색 — 방향키·Tab·Enter·Home/End·Ctrl+Home/End·Ctrl+화살표', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await page.goto('/');
    await openXlsx(page);
    const selected = page.locator('td[data-selected="true"]');
    const scroll = page.locator('.sheet__scroll');
    await expect(selected).toHaveAttribute('aria-label', 'A1');
    await scroll.focus();

    await page.keyboard.press('ArrowDown');
    await expect(selected).toHaveAttribute('aria-label', 'A2');
    await page.keyboard.press('Tab');
    await expect(selected).toHaveAttribute('aria-label', 'B2');
    await page.keyboard.press('Shift+Tab');
    await expect(selected).toHaveAttribute('aria-label', 'A2');
    await page.keyboard.press('Enter');
    await expect(selected).toHaveAttribute('aria-label', 'A3');
    await page.keyboard.press('Shift+Enter');
    await expect(selected).toHaveAttribute('aria-label', 'A2');

    await page.keyboard.press('End');
    await expect(selected).toHaveAttribute('aria-label', 'D2');
    await page.keyboard.press('Home');
    await expect(selected).toHaveAttribute('aria-label', 'A2');
    await page.keyboard.press('Control+End');
    await expect(selected).toHaveAttribute('aria-label', 'D6');
    await page.keyboard.press('Control+Home');
    await expect(selected).toHaveAttribute('aria-label', 'A1');

    // Ctrl+화살표 — 연속 데이터 구간 끝(A6) → 더 없으면 시트 경계(확장 격자 마지막 행)
    await page.locator('td[aria-label="A3"]').click();
    await scroll.focus();
    await page.keyboard.press('Control+ArrowDown');
    await expect(selected).toHaveAttribute('aria-label', 'A6');
    await page.keyboard.press('Control+ArrowDown');
    // R1.3 FINAL B — 격자 기본 60행·12열(16행/8열 한계 제거 · 경계에서 자동 확장). 경계까지 점프한다.
    await expect(selected).toHaveAttribute('aria-label', 'A60');

    // Ctrl+화살표 오른쪽 — 연속 구간 끝(D3) → 시트 오른쪽 경계(L3)
    await page.locator('td[aria-label="A3"]').click();
    await scroll.focus();
    await page.keyboard.press('Control+ArrowRight');
    await expect(selected).toHaveAttribute('aria-label', 'D3');
    await page.keyboard.press('Control+ArrowRight');
    await expect(selected).toHaveAttribute('aria-label', 'L3');

    expect(pageErrors).toEqual([]);
  });

  test('셀 내 편집기·수식줄 동기화·문자 입력 진입 + CDP IME 가드', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await page.goto('/');
    await openXlsx(page);
    const editor = page.getByTestId('cell-editor');
    const formulaBar = page.getByTestId('cell-input');

    // 더블클릭 → 셀 내 편집기, 수식줄과 같은 값을 공유한다
    await page.locator('td[aria-label="D3"]').dblclick();
    await expect(editor).toBeVisible();
    await expect(editor).toHaveValue('=B3*C3');
    await expect(formulaBar).toHaveValue('=B3*C3');
    await editor.fill('=B3*C3*2');
    await expect(formulaBar).toHaveValue('=B3*C3*2');
    await editor.press('Enter');
    await expect(editor).toHaveCount(0);
    await expect(page.getByTestId('status-notice')).toContainText('D3 ← =B3*C3*2');
    await expect(page.locator('td[aria-label="D3"]')).toContainText('7,400,000');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');
    await page.getByTestId('btn-undo').click();
    await expect(page.locator('td[aria-label="D3"]')).toContainText('3,700,000');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 인쇄 문자 키로 셀 내 편집기 진입(입력한 글자로 대체)
    const scroll = page.locator('.sheet__scroll');
    await page.locator('td[aria-label="B6"]').click();
    await scroll.focus();
    await page.keyboard.press('x');
    await expect(editor).toBeVisible();
    await expect(editor).toHaveValue('x');
    await page.keyboard.type('yz');
    await expect(editor).toHaveValue('xyz');
    await page.keyboard.press('Enter');
    await expect(page.getByTestId('status-notice')).toContainText('B6 ← xyz');
    await expect(page.locator('td[aria-label="B6"]')).toContainText('xyz');
    await page.getByTestId('btn-undo').click();
    await expect(page.locator('td[aria-label="B6"]')).not.toContainText('xyz');

    // CDP 조합 중 Enter/Esc는 커밋·취소가 아니다(Q7)
    const ime = await imeSession(page);
    await page.locator('td[aria-label="C4"]').dblclick();
    await expect(editor).toBeVisible();
    await editor.fill('');
    await ime.compose('ㅅ');
    await ime.compose('세');
    await ime.compose('셀');
    await expect(editor).toHaveValue('셀');
    await page.keyboard.press('Enter');
    await expect(editor).toBeVisible();
    await expect(page.getByTestId('status-notice')).not.toContainText('C4 ←');
    await expect(page.locator('td[aria-label="C4"]')).not.toContainText('셀');

    await ime.finish('셀값');
    await expect(editor).toHaveValue('셀값');
    await page.keyboard.press('Enter');
    await expect(editor).toHaveCount(0);
    await expect(page.locator('td[aria-label="C4"]')).toContainText('셀값');
    await expect(page.getByTestId('status-notice')).toContainText('C4 ← 셀값');
    await page.getByTestId('btn-undo').click();
    await expect(page.locator('td[aria-label="C4"]')).not.toContainText('셀값');

    await page.locator('td[aria-label="C4"]').dblclick();
    await editor.fill('');
    await ime.compose('ㅇ');
    await ime.compose('아');
    await expect(editor).toHaveValue('아');
    await page.keyboard.press('Escape');
    await expect(editor).toBeVisible();
    await expect(editor).toHaveValue('아');
    await ime.finish('아이');
    await expect(editor).toHaveValue('아이');
    await page.keyboard.press('Escape');
    await expect(editor).toHaveCount(0);

    await ime.detach();
    expect(pageErrors).toEqual([]);
  });

  test('Ctrl+C/X/V TSV — 범위 복사·잘라내기·붙여넣기(xlsx.range.set 경유)', async ({ page, context }) => {
    await context.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: ORIGIN });
    await page.goto('/');
    await openXlsx(page);
    const scroll = page.locator('.sheet__scroll');
    const readClipboard = (): Promise<string> => page.evaluate(() => navigator.clipboard.readText());

    // 범위(A3:D3) 복사 — 수식은 `=원문` TSV
    await page.locator('td[aria-label="A3"]').click();
    await page.locator('td[aria-label="D3"]').click({ modifiers: ['Shift'] });
    await expect(page.locator('td[aria-label="A3"]')).toHaveAttribute('data-in-range', 'true');
    await scroll.focus();
    await page.keyboard.press('Control+c');
    await expect.poll(readClipboard).toBe('노트북\t2\t1850000\t=B3*C3');

    // 범위(A4:B4) 잘라내기 — 클립보드에 TSV, 원본은 지운다(undo로 복구)
    await page.locator('td[aria-label="A4"]').click();
    await page.locator('td[aria-label="B4"]').click({ modifiers: ['Shift'] });
    await scroll.focus();
    await page.keyboard.press('Control+x');
    await expect.poll(readClipboard).toBe('모니터\t3');
    await expect(page.locator('td[aria-label="A4"]')).not.toContainText('모니터');
    await expect(page.locator('td[aria-label="B4"]')).not.toContainText('3');
    await page.getByTestId('btn-undo').click();
    await expect(page.locator('td[aria-label="A4"]')).toContainText('모니터');
    await expect(page.locator('td[aria-label="B4"]')).toContainText('3');

    // TSV 붙여넣기 — A8부터 2×2(문자·숫자·수식·불리언)
    await page.locator('td[aria-label="A8"]').click();
    await scroll.focus();
    await page.evaluate(() => navigator.clipboard.writeText('하나\t2\n=B3*C3\tTRUE'));
    await page.keyboard.press('Control+v');
    await expect(page.getByTestId('status-notice')).toContainText('붙여넣기 2×2');
    await expect(page.locator('td[aria-label="A8"]')).toContainText('하나');
    await expect(page.locator('td[aria-label="B8"]')).toContainText('2');
    await expect(page.locator('td[aria-label="A9"]')).toContainText('3700000');
    await expect(page.locator('td[aria-label="A9"] .grid__formula')).toHaveCount(1);
    await expect(page.locator('td[aria-label="B9"]')).toContainText('TRUE');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');
    await page.getByTestId('btn-undo').click();
    await expect(page.locator('td[aria-label="A8"]')).not.toContainText('하나');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
  });
});
