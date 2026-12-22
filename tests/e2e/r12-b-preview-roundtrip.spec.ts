import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Download, Page } from '@playwright/test';

/**
 * R1.2 B-2 — 현재 103함수 범위의 미리보기 충실도(서식·표·병합셀·다중 런)와
 * 저장 → 재개방 라운드트립을 일반 사용자 모드에서 검증한다.
 *
 *  - XLSX: 병합 셀 colSpan/rowSpan, 셀 서식(굵게·색·채움·정렬·밑줄), 값 편집 → 저장 → 재개방
 *  - DOCX: 문단 스타일(Heading1/Callout) 시각 반영, 다중 런 span 경계, 표, 문단 편집 → 저장 → 재개방
 *  - PPTX: 슬라이드 3의 다중 런 문단 span 경계, 슬라이드 2 표 그리드, 제목 편집 → 저장 → 재개방
 */
const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, '../..');
const XLSX = resolve(root, 'fixtures/xlsx/browser-workbook.xlsx');
const STYLES = resolve(root, 'fixtures/xlsx/golden/03-styles.xlsx');
const DOCX = resolve(root, 'fixtures/docx/complex-report.docx');
const PPTX = resolve(root, 'fixtures/pptx/complex-deck.pptx');
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';

async function download(page: Page, trigger: () => Promise<void>): Promise<{ name: string; bytes: Buffer }> {
  const pending = page.waitForEvent('download');
  await trigger();
  const result: Download = await pending;
  const path = await result.path();
  if (path === null) throw new Error('다운로드 경로를 얻지 못했습니다.');
  return { name: result.suggestedFilename(), bytes: readFileSync(path) };
}

test.describe('R1.2 B-2 — XLSX 미리보기 서식·병합 · 라운드트립', () => {
  test('병합 셀·서식이 화면에 보이고 값 편집 뒤 저장·재개방에서 보존된다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(XLSX);
    await expect(page.getByTestId('sheet-grid')).toBeVisible();

    // 병합 A1:D1 — 병합 앵커가 colSpan=4, 슬레이브(B1~D1)는 DOM 에 없다.
    const merge = await page.locator('td[aria-label="A1"]').evaluate((element) => {
      const cell = element as HTMLTableCellElement;
      return { colSpan: cell.colSpan, rowSpan: cell.rowSpan };
    });
    expect(merge).toEqual({ colSpan: 4, rowSpan: 1 });
    await expect(page.locator('td[aria-label="B1"]')).toHaveCount(0);

    // 헤더 A2 — 굵게·흰 글자·보라 채움·가운데 정렬.
    const headerCell = await page.locator('td[aria-label="A2"]').evaluate((element) => {
      const style = getComputedStyle(element);
      const button = element.querySelector('button');
      return {
        fontWeight: style.fontWeight,
        color: style.color,
        background: style.backgroundColor,
        justifyContent: button === null ? null : getComputedStyle(button).justifyContent,
      };
    });
    expect(Number(headerCell.fontWeight)).toBeGreaterThanOrEqual(600);
    expect(headerCell.color).toBe('rgb(255, 255, 255)');
    expect(headerCell.background).toBe('rgb(139, 108, 232)');
    expect(headerCell.justifyContent).toBe('center');

    // 병합 제목 A1 은 가운데 정렬 + 굵게.
    const titleAlign = await page.locator('td[aria-label="A1"] button').evaluate((element) => getComputedStyle(element).justifyContent);
    expect(titleAlign).toBe('center');

    // 수식 결과 표시(D3=B3*C3 → 3,700,000).
    await expect(page.locator('td[aria-label="D3"]')).toContainText('3,700,000');

    // 값 편집 → 의존 수식 재계산 → 저장 → 재개방.
    await page.locator('td[aria-label="B3"]').click();
    await page.getByTestId('cell-input').fill('4');
    await page.getByTestId('cell-input').press('Enter');
    await expect(page.locator('td[aria-label="D3"]')).toContainText('7,400,000');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    expect(saved.name).toBe('browser-workbook.xlsx');
    expect(saved.bytes.subarray(0, 4).toString('hex')).toBe('504b0304');

    await page.getByTestId('file-input').setInputFiles({ name: 'reopened.xlsx', mimeType: XLSX_MIME, buffer: saved.bytes });
    await expect(page.getByTestId('status-notice')).toContainText('reopened.xlsx');
    await expect(page.locator('td[aria-label="B3"]')).toContainText('4');
    await expect(page.locator('td[aria-label="D3"]')).toContainText('7,400,000');
    expect(await page.locator('td[aria-label="A1"]').evaluate((element) => (element as HTMLTableCellElement).colSpan)).toBe(4);
    const reopenedHeader = await page.locator('td[aria-label="A2"]').evaluate((element) => getComputedStyle(element).backgroundColor);
    expect(reopenedHeader).toBe('rgb(139, 108, 232)');
  });

  test('밑줄·기울임 셀 서식이 화면에 그대로 반영된다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(STYLES);
    await expect(page.getByTestId('sheet-grid')).toBeVisible();
    const styled = await page.locator('td[aria-label="A2"]').evaluate((element) => {
      const td = getComputedStyle(element);
      const span = element.querySelector('button span');
      return {
        fontStyle: td.fontStyle,
        color: td.color,
        textDecoration: span === null ? td.textDecorationLine : getComputedStyle(span).textDecorationLine,
      };
    });
    expect(styled.fontStyle).toBe('italic');
    expect(styled.textDecoration).toContain('underline');
    expect(styled.color).toBe('rgb(192, 0, 0)');
  });
});

test.describe('R1.2 B-2 — DOCX 미리보기 스타일·다중 런·표 · 라운드트립', () => {
  test('문단 스타일·런 경계·표가 보이고 편집 뒤 저장·재개방에서 보존된다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(DOCX);
    await expect(page.getByTestId('docx-preview')).toBeVisible();
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 11개 · 표 1개');

    // 문단 스타일(Heading1 / Callout) — 엔진 styleId가 화면에 반영된다.
    await expect(page.getByTestId('docx-paragraph-0')).toHaveAttribute('data-style', 'Heading1');
    const headingSize = await page.getByTestId('docx-paragraph-0').evaluate((element) => getComputedStyle(element).fontSize);
    expect(Number.parseFloat(headingSize)).toBeGreaterThanOrEqual(18);
    await expect(page.getByTestId('docx-paragraph-3')).toHaveAttribute('data-style', 'Callout');
    const calloutBorder = await page.getByTestId('docx-paragraph-3').evaluate((element) => getComputedStyle(element).borderLeftStyle);
    expect(calloutBorder).toBe('solid');

    // 다중 런 문단 1 — 런 경계를 span으로 보존하고 합치면 문단 텍스트와 같다.
    const mixed = page.getByTestId('docx-paragraph-1');
    const runSpans = mixed.getByTestId('docx-run');
    expect(await runSpans.count()).toBeGreaterThan(1);
    const runTexts = await runSpans.allTextContents();
    const paragraphText = await mixed.innerText();
    expect(runTexts.join('')).toBe(paragraphText);
    expect(paragraphText).toContain('runs with different formats');

    // 표 — 5행 3열, 첫 셀과 마지막 셀 내용.
    const table = page.getByTestId('docx-table-0');
    await expect(table).toBeVisible();
    expect(await table.locator('tr').count()).toBe(5);
    expect(await table.locator('tr').first().locator('td').count()).toBe(3);
    await expect(table).toContainText('Part');
    await expect(table).toContainText('edit target');

    // 문단 편집 → 저장 → 재개방: 편집 내용과 스타일·런 경계·표가 모두 남는다.
    await page.getByTestId('docx-paragraph-2').dblclick();
    const editor = page.getByTestId('docx-inline-editor');
    await expect(editor).toBeVisible();
    await editor.fill('R1.2 라운드트립 편집');
    await page.getByTestId('docx-paragraph-4').click();
    await expect(page.getByTestId('docx-paragraph-2')).toContainText('R1.2 라운드트립 편집');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    expect(saved.name).toBe('complex-report.docx');
    await page.getByTestId('file-input').setInputFiles({ name: 'reopened.docx', mimeType: DOCX_MIME, buffer: saved.bytes });
    await expect(page.getByTestId('docx-preview')).toBeVisible();
    await expect(page.getByTestId('docx-paragraph-2')).toContainText('R1.2 라운드트립 편집');
    await expect(page.getByTestId('docx-paragraph-0')).toHaveAttribute('data-style', 'Heading1');
    await expect(page.getByTestId('docx-paragraph-3')).toHaveAttribute('data-style', 'Callout');
    expect(await page.getByTestId('docx-paragraph-1').getByTestId('docx-run').count()).toBeGreaterThan(1);
    await expect(page.getByTestId('docx-table-0')).toContainText('edit target');
  });
});

test.describe('R1.2 B-2 — PPTX 미리보기 다중 런·표 · 라운드트립', () => {
  test('슬라이드 3 다중 런과 슬라이드 2 표가 보이고 편집 뒤 저장·재개방에서 보존된다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    await expect(page.getByTestId('pptx-preview')).toBeVisible();

    // 슬라이드 3 — 도형 3은 5런, 도형 4는 3런을 각각 span으로 보존.
    await page.getByTestId('office-group-3').click();
    const multi = page.getByTestId('slide-item-3');
    await expect(multi).toBeVisible();
    expect(await multi.getByTestId('pptx-run').count()).toBe(5);
    const multiText = await multi.innerText();
    expect(multiText).toContain('Sprint 32 — OPC layer keeps every untouched part byte-identical.');
    expect((await multi.getByTestId('pptx-run').allTextContents()).join('')).toContain('Sprint 32');
    const target = page.getByTestId('slide-item-4');
    expect(await target.getByTestId('pptx-run').count()).toBe(3);
    await expect(target).toContainText('REPLACE_ME_RUN');

    // 슬라이드 2 — 5×3 표 그리드와 셀 텍스트.
    await page.getByTestId('office-group-2').click();
    const table = page.locator('.slide__table');
    await expect(table).toBeVisible();
    expect(await table.locator('tr').count()).toBe(5);
    expect(await table.locator('tr').first().locator('td').count()).toBe(3);
    await expect(table).toContainText('Part group');
    await expect(table).toContainText('opaque, round-tripped');

    // 슬라이드 3으로 돌아가 제목 편집 → 저장 → 재개방.
    await page.getByTestId('office-group-3').click();
    await page.getByTestId('slide-item-2').dblclick();
    const editor = page.getByTestId('pptx-inline-editor');
    await expect(editor).toBeVisible();
    await editor.fill('R1.2 라운드트립 제목');
    await page.getByTestId('pptx-preview-note').click();
    await expect(page.getByTestId('slide-item-2')).toContainText('R1.2 라운드트립 제목');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    expect(saved.name).toBe('complex-deck.pptx');
    await page.getByTestId('file-input').setInputFiles({ name: 'reopened.pptx', mimeType: PPTX_MIME, buffer: saved.bytes });
    await expect(page.getByTestId('pptx-preview')).toBeVisible();
    await page.getByTestId('office-group-3').click();
    await expect(page.getByTestId('slide-item-2')).toContainText('R1.2 라운드트립 제목');
    expect(await page.getByTestId('slide-item-3').getByTestId('pptx-run').count()).toBe(5);
    expect(await page.getByTestId('slide-item-4').getByTestId('pptx-run').count()).toBe(3);
    await page.getByTestId('office-group-2').click();
    await expect(page.locator('.slide__table')).toContainText('Part group');
  });
});
