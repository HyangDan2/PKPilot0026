import { mkdirSync, readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Download, Page } from '@playwright/test';

import { readZipEntries, zipText } from './ooxml-format';

/**
 * R1.3 Gate 2 — WO-R13-B 통합 E2E.
 *
 *  - 통합 브랜치(feat/r13-integration = A 엔진 46e0042 + B Gate 1 UI 72b63c1)에서
 *    신규 12개 API를 일반 모드 UI로 호출하고, 실제 저장(download) → 재개방까지 증빙한다.
 *  - XLSX: 행·열 삽입/삭제(수식·병합·교차 시트 참조 이동), 기본 서식(굵게·기울임·밑줄·정렬·채움)
 *  - PPTX: 기본 도형 추가 · 채우기 · 선 · 텍스트 서식
 *  - DOCX: 문단 서식 · 페이지 나누기(근사 페이지 시트 반영) · 표 열 삽입/삭제
 *  - 공통 파일 메뉴: 다른 이름으로 저장 · 닫기 + dirty 3-way 확인 · 재개방
 *  - 저장된 실제 바이트에서 수정 내용 지속 + 비대상 파트·혼합 런·수식 참조 보존을 확인한다.
 */
const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, '../..');
const FIXTURES = {
  xlsx: resolve(root, 'fixtures/xlsx/r13-structure-small.xlsx'),
  pptx: resolve(root, 'fixtures/pptx/base-deck.pptx'),
  docx: resolve(root, 'fixtures/docx/base-report.docx'),
} as const;
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

const SHOTS = process.env['R13_G2_SHOTS'];
const XLSX_GRADIENT = resolve(root, 'fixtures/xlsx/r13-gradient-small.xlsx');

async function captureErrors(page: Page): Promise<string[]> {
  const errors: string[] = [];
  page.on('console', (message) => {
    if (message.type() === 'error') errors.push(`console: ${message.text()}`);
  });
  page.on('pageerror', (error) => errors.push(`pageerror: ${String(error)}`));
  return errors;
}

async function openFixture(page: Page, format: keyof typeof FIXTURES): Promise<void> {
  await page.getByTestId('file-input').setInputFiles(FIXTURES[format]);
  const target = format === 'xlsx' ? 'sheet-grid' : format === 'pptx' ? 'pptx-preview' : 'docx-preview';
  await expect(page.getByTestId(target)).toBeVisible({ timeout: 20_000 });
  await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false');
}

async function reopenBytes(page: Page, name: string, mimeType: string, bytes: Buffer): Promise<void> {
  await page.getByTestId('file-input').setInputFiles({ name, mimeType, buffer: bytes });
  await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false');
}

async function download(page: Page, trigger: () => Promise<void>): Promise<{ name: string; bytes: Buffer }> {
  const pending = page.waitForEvent('download');
  await trigger();
  const result: Download = await pending;
  const path = await result.path();
  if (path === null) throw new Error('다운로드 경로를 얻지 못했습니다.');
  return { name: result.suggestedFilename(), filePath: path, bytes: readFileSync(path) } as { name: string; bytes: Buffer };
}

function bytesEqual(a: Uint8Array, b: Uint8Array): boolean {
  if (a.byteLength !== b.byteLength) return false;
  for (let index = 0; index < a.byteLength; index += 1) if (a[index] !== b[index]) return false;
  return true;
}

async function setTheme(page: Page, theme: 'light' | 'dark'): Promise<void> {
  const current = await page.evaluate(() => document.documentElement.dataset['theme'] ?? 'light');
  if (current === theme) return;
  await page.getByTestId('theme-toggle').click();
  await expect
    .poll(async () => page.evaluate(() => document.documentElement.dataset['theme'] ?? 'light'))
    .toBe(theme);
}

test.describe('R1.3 Gate 2 — XLSX 행·열·서식 · 저장/재개방', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('행·열 삽입/삭제(수식·병합·교차 시트 참조) · 기본 서식 · 다른 이름으로 저장 → 재개방', async ({ page }) => {
    const errors = await captureErrors(page);
    await page.goto('/');
    await openFixture(page, 'xlsx');

    // 원본: C2 = B2*2 → 6
    await expect(page.locator('td[aria-label="C2"]')).toContainText('6');

    // 1) 행 삽입 — A2 선택 → 선택한 행 위에 1행 삽입
    await page.locator('td[aria-label="A2"]').click();
    await page.getByTestId('xlsx-structure-menu').click();
    await page.getByTestId('xlsx-row-insert').click();
    await expect(page.getByTestId('status-notice')).toContainText('행 삽입 1행');
    await expect(page.locator('td[aria-label="A3"]')).toContainText('Apple');
    await expect(page.locator('td[aria-label="C3"]')).toContainText('6');
    // 수식 참조 이동 — C3 = B3*2
    await page.locator('td[aria-label="C3"]').click();
    await expect(page.getByTestId('cell-input')).toHaveValue('=B3*2');
    // 병합 범위(A5:B5)도 한 행 내려간다
    const mergeColSpan = await page.locator('td[aria-label="A6"]').evaluate((el) => (el as HTMLTableCellElement).colSpan);
    expect(mergeColSpan).toBe(2);

    // 다른 시트(Summary)의 교차 시트 참조도 함께 이동
    await page.getByTestId('sheet-tab-1').click();
    await page.locator('td[aria-label="B1"]').click();
    await expect(page.getByTestId('cell-input')).toHaveValue('=SUM(Data!B3:B4)');
    await page.locator('td[aria-label="B2"]').click();
    await expect(page.getByTestId('cell-input')).toHaveValue('=Data!C3');
    await page.getByTestId('sheet-tab-0').click();

    // 2) 열 삽입 → Qty 가 C 로, 수식 참조가 C 로 이동
    await page.locator('td[aria-label="B1"]').click();
    await page.getByTestId('xlsx-structure-menu').click();
    await page.getByTestId('xlsx-col-insert').click();
    await expect(page.getByTestId('status-notice')).toContainText('열 삽입 1열');
    await expect(page.locator('td[aria-label="C1"]')).toContainText('Qty');
    await expect(page.locator('td[aria-label="D1"]')).toContainText('Total');
    await page.locator('td[aria-label="D3"]').click();
    await expect(page.getByTestId('cell-input')).toHaveValue('=C3*2');

    // 3) 열 삭제 — 방금 넣은 빈 열(B) 삭제 → 원래 열 배치 복귀
    await page.locator('td[aria-label="B1"]').click();
    await page.getByTestId('xlsx-structure-menu').click();
    await page.getByTestId('xlsx-col-delete').click();
    await expect(page.getByTestId('status-notice')).toContainText('열 삭제 1열');
    await expect(page.locator('td[aria-label="C1"]')).toContainText('Total');
    await page.locator('td[aria-label="C3"]').click();
    await expect(page.getByTestId('cell-input')).toHaveValue('=B3*2');

    // 4) 행 삭제 — 넣은 빈 행(2행) 삭제 → 원래 행 배치·병합·참조 복귀
    await page.locator('td[aria-label="A2"]').click();
    await page.getByTestId('xlsx-structure-menu').click();
    await page.getByTestId('xlsx-row-delete').click();
    await expect(page.getByTestId('status-notice')).toContainText('행 삭제 1행');
    await expect(page.locator('td[aria-label="A2"]')).toContainText('Apple');
    await expect(page.locator('td[aria-label="C2"]')).toContainText('6');
    const restoredSpan = await page.locator('td[aria-label="A5"]').evaluate((el) => (el as HTMLTableCellElement).colSpan);
    expect(restoredSpan).toBe(2);
    await page.getByTestId('sheet-tab-1').click();
    await page.locator('td[aria-label="B1"]').click();
    await expect(page.getByTestId('cell-input')).toHaveValue('=SUM(Data!B2:B3)');
    await page.getByTestId('sheet-tab-0').click();

    // 5) 기본 서식 — 굵게·기울임·밑줄·가운데 정렬·채움·글꼴·크기·테두리(§0 기본 서식 10필드 중 UI 노출)
    await page.locator('td[aria-label="A1"]').click();
    const a1 = page.locator('td[aria-label="A1"]');
    await page.getByTestId('range-bold').click();
    await expect(page.getByTestId('status-notice')).toContainText('서식 1셀');
    await expect.poll(async () => Number(await a1.evaluate((el) => getComputedStyle(el).fontWeight))).toBeGreaterThanOrEqual(600);
    await page.getByTestId('range-italic').click();
    await expect.poll(async () => a1.evaluate((el) => getComputedStyle(el).fontStyle)).toBe('italic');
    await page.getByTestId('range-underline').click();
    await expect.poll(async () => a1.evaluate((el) => getComputedStyle(el).textDecorationLine)).toContain('underline');
    await page.getByTestId('range-align-center').click();
    await expect
      .poll(async () => a1.evaluate((el) => (el.querySelector('button') === null ? null : getComputedStyle(el.querySelector('button')!).justifyContent)))
      .toBe('center');
    await page.getByTestId('range-fill').click();
    await expect.poll(async () => a1.evaluate((el) => getComputedStyle(el).backgroundColor)).toBe('rgb(255, 217, 102)');
    await page.getByTestId('range-font-family').selectOption('Malgun Gothic');
    await expect.poll(async () => a1.evaluate((el) => el.style.fontFamily)).toContain('Malgun Gothic');
    await page.getByTestId('range-font-size').selectOption('14');
    await expect.poll(async () => a1.evaluate((el) => el.style.fontSize)).toBe('14pt');
    await page.getByTestId('range-border-style').selectOption('thin');
    await page.getByTestId('range-border').click();
    await expect.poll(async () => a1.evaluate((el) => getComputedStyle(el).borderTopStyle)).toBe('solid');
    expect(await a1.evaluate((el) => getComputedStyle(el).borderTopWidth)).toBe('1px');

    // 6) 다른 이름으로 저장 → 새 이름·저장됨 상태
    const saved = await download(page, async () => {
      await page.getByTestId('file-menu-button').click();
      await page.getByTestId('menu-save-as').click();
    });
    expect(saved.name).toBe('r13-structure-small (사본).xlsx');
    await expect(page.getByTestId('header-file')).toContainText('r13-structure-small (사본).xlsx');
    await expect(page.getByTestId('save-state')).toHaveAttribute('data-state', 'saved');

    // 7) 저장 바이트 검증 — 수식·병합·서식 지속, 비대상 파트 바이트 보존
    const original = new Uint8Array(readFileSync(FIXTURES.xlsx));
    const sheet1 = zipText(new Uint8Array(saved.bytes), 'xl/worksheets/sheet1.xml');
    expect(sheet1).toContain('<f>B2*2</f>');
    expect(sheet1).toContain('<f>SUM(B2:B3)</f>');
    expect(sheet1).toContain('ref="A5:B5"');
    const sheet2 = zipText(new Uint8Array(saved.bytes), 'xl/worksheets/sheet2.xml');
    expect(sheet2).toContain('SUM(Data!B2:B3)');
    expect(sheet2).toContain('Data!C2');
    const stylesXml = zipText(new Uint8Array(saved.bytes), 'xl/styles.xml');
    expect(stylesXml).toContain('<i/>');
    expect(stylesXml).toContain('<u/>');
    expect(stylesXml).toContain('FFD966');
    expect(stylesXml).toContain('horizontal="center"');
    expect(stylesXml).toContain('<name val="Malgun Gothic"/>');
    expect(stylesXml).toContain('<sz val="14"/>');
    expect(stylesXml).toContain('style="thin"');
    const savedParts = readZipEntries(new Uint8Array(saved.bytes));
    const originalParts = readZipEntries(original);
    for (const part of ['[Content_Types].xml', '_rels/.rels', 'docProps/core.xml', 'docProps/app.xml', 'xl/workbook.xml', 'xl/sharedStrings.xml']) {
      expect(bytesEqual(savedParts.get(part)!, originalParts.get(part)!), `${part} 보존`).toBe(true);
    }

    // 8) 재개방 — 수정 내용·서식이 UI 에 그대로 보인다
    await reopenBytes(page, saved.name, XLSX_MIME, saved.bytes);
    await expect(page.locator('td[aria-label="A2"]')).toContainText('Apple');
    await expect(page.locator('td[aria-label="C2"]')).toContainText('6');
    const reopened = await page.locator('td[aria-label="A1"]').evaluate((element) => {
      const td = getComputedStyle(element);
      return {
        fontStyle: td.fontStyle,
        fontWeight: Number(td.fontWeight),
        background: td.backgroundColor,
        fontFamily: element.style.fontFamily,
        fontSize: element.style.fontSize,
        borderTopStyle: td.borderTopStyle,
      };
    });
    expect(reopened.fontStyle).toBe('italic');
    expect(reopened.fontWeight).toBeGreaterThanOrEqual(600);
    expect(reopened.background).toBe('rgb(255, 217, 102)');
    expect(reopened.fontFamily).toContain('Malgun Gothic');
    expect(reopened.fontSize).toBe('14pt');
    expect(reopened.borderTopStyle).toBe('solid');
    expect(errors).toEqual([]);
  });
});

test.describe('R1.3 Gate 2 — PPTX 도형/서식 · 저장/재개방', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('도형 추가 · 채우기 · 선 · 텍스트 서식 → 저장 → 재개방 보존', async ({ page }) => {
    const errors = await captureErrors(page);
    await page.goto('/');
    await openFixture(page, 'pptx');
    await expect(page.getByTestId('pptx-slide-counter')).toContainText('슬라이드 1 / 5');
    await expect(page.locator('.slide__item')).toHaveCount(4);

    // 1) 기본 도형(타원) 추가 → 새 도형 선택
    await page.getByTestId('pptx-shape-prst').selectOption('ellipse');
    await page.getByTestId('pptx-shape-add').click();
    await expect(page.getByTestId('status-notice')).toContainText('도형 추가 완료');
    await expect(page.locator('.slide__item')).toHaveCount(5);
    await expect(page.locator('.slide__item--selected')).toHaveCount(1);

    // 2) 채우기·선 — 선택한 도형에 적용
    await page.getByTestId('pptx-fill-color').selectOption('#FFE699');
    await page.getByTestId('pptx-fill-apply').click();
    await expect(page.getByTestId('status-notice')).toContainText('채우기 적용 완료');
    await page.getByTestId('pptx-line-color').selectOption('#C00000');
    await page.getByTestId('pptx-line-width').fill('3');
    await page.getByTestId('pptx-line-apply').click();
    await expect(page.getByTestId('status-notice')).toContainText('선 서식 완료');

    // 3) 기존 텍스트 상자(shapeId 3, 굵게 아님) 선택 → 굵게·크기·가운데 정렬
    await page.getByTestId('slide-item-3').click();
    await expect(page.locator('.slide__item--selected')).toHaveAttribute('data-testid', 'slide-item-3');
    await page.getByTestId('pptx-text-bold').click();
    await expect(page.getByTestId('status-notice')).toContainText('텍스트 서식 완료');
    await page.getByTestId('pptx-text-size').selectOption('18');
    await page.getByTestId('pptx-text-align-center').click();
    await expect
      .poll(async () => page.locator('[data-testid="slide-item-3"] [data-testid="pptx-run"]').first().getAttribute('data-bold'))
      .toBe('true');
    await expect(page.getByTestId('pptx-text-align-center')).toHaveAttribute('aria-pressed', 'true');
    const runSize = await page.locator('[data-testid="slide-item-3"] [data-testid="pptx-run"]').first().getAttribute('data-font-size');
    expect(runSize).toBe('18');

    // 4) 저장 → 다운로드 바이트 검증
    const saved = await download(page, () => page.getByTestId('btn-export').click());
    expect(saved.name).toBe('base-deck.pptx');
    await expect(page.getByTestId('save-state')).toHaveAttribute('data-state', 'saved');

    const savedBytes = new Uint8Array(saved.bytes);
    const slide1 = zipText(savedBytes, 'ppt/slides/slide1.xml');
    expect(slide1).toContain('prst="ellipse"');
    expect(slide1).toContain('FFE699');
    expect(slide1).toContain('C00000');
    expect(slide1).toMatch(/<a:rPr[^>]*\bb="1"/);
    expect(slide1).toMatch(/<a:rPr[^>]*\bsz="1800"/);
    expect(slide1).toContain('algn="ctr"');
    // 비대상 슬라이드·레이아웃·마스터·테마·차트·미디어 파트는 바이트 동일
    const originalParts = readZipEntries(new Uint8Array(readFileSync(FIXTURES.pptx)));
    const savedParts = readZipEntries(savedBytes);
    const untouched = [
      'ppt/slides/slide2.xml',
      'ppt/slides/slide3.xml',
      'ppt/slides/slide4.xml',
      'ppt/slides/slide5.xml',
      'ppt/slideMasters/slideMaster1.xml',
      'ppt/slideLayouts/slideLayout1.xml',
      'ppt/theme/theme1.xml',
      'ppt/charts/chart1.xml',
      'ppt/media/image1.png',
      'ppt/notesSlides/notesSlide1.xml',
    ];
    for (const part of untouched) {
      expect(bytesEqual(savedParts.get(part)!, originalParts.get(part)!), `${part} 보존`).toBe(true);
    }

    // 5) 재개방 — 도형 수·텍스트 서식이 그대로다
    await reopenBytes(page, 'reopen.pptx', PPTX_MIME, saved.bytes);
    await expect(page.getByTestId('pptx-slide-counter')).toContainText('슬라이드 1 / 5');
    await expect(page.locator('.slide__item')).toHaveCount(5);
    await page.getByTestId('slide-item-3').click();
    await expect
      .poll(async () => page.locator('[data-testid="slide-item-3"] [data-testid="pptx-run"]').first().getAttribute('data-bold'))
      .toBe('true');
    expect(await page.locator('[data-testid="slide-item-3"] [data-testid="pptx-run"]').first().getAttribute('data-font-size')).toBe('18');
    await expect(page.getByTestId('pptx-text-align-center')).toHaveAttribute('aria-pressed', 'true');
    expect(errors).toEqual([]);
  });
});

test.describe('R1.3 Gate 2 — DOCX 문단 서식·페이지 나누기·표 열 · 저장/재개방', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('문단 서식 · 페이지 나누기(근사 페이지 반영) · 표 열 삽입/삭제 → 저장 → 재개방 보존', async ({ page }) => {
    const errors = await captureErrors(page);
    await page.goto('/');
    await openFixture(page, 'docx');
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 11개 · 표 1개');
    const pageSheetsBefore = await page.locator('.docx-page-sheet').count();
    expect(pageSheetsBefore).toBeGreaterThanOrEqual(1);

    // 1) 문단 3(Callout, 굵게 아님) 선택 → 서식(굵게·가운데·14pt·빨강)
    await page.getByTestId('docx-paragraph-3').click();
    await expect(page.getByTestId('docx-bold')).toBeEnabled();
    await page.getByTestId('docx-bold').click();
    await expect(page.getByTestId('status-notice')).toContainText('문단 서식 완료');
    await page.getByTestId('docx-align-center').click();
    await page.getByTestId('docx-font-size').selectOption('14');
    await page.getByTestId('docx-color').selectOption('#C00000');
    await expect
      .poll(async () => page.locator('[data-testid="docx-paragraph-3"] [data-testid="docx-run"]').first().getAttribute('data-bold'))
      .toBe('true');
    await expect(page.getByTestId('docx-paragraph-3')).toHaveAttribute('data-align', 'center');
    expect(await page.locator('[data-testid="docx-paragraph-3"] [data-testid="docx-run"]').first().getAttribute('data-font-size')).toBe('14');

    // 2) 페이지 나누기 — 문단 3 앞에 삽입 → 근사 페이지 시트가 2장으로 갈리고 표식이 보인다
    await page.getByTestId('docx-page-break').click();
    await expect(page.getByTestId('status-notice')).toContainText('페이지 나누기 완료');
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 12개');
    await expect(page.locator('[data-testid="docx-page-break-marker"]')).toHaveCount(1);
    await expect.poll(async () => page.locator('.docx-page-sheet').count()).toBeGreaterThanOrEqual(2);
    // 나누기 문단(index 3)은 첫 페이지에, 원래 문단 3(이제 index 4)은 다음 페이지에 있다.
    const breakOnFirstPage = await page.locator('[data-testid="docx-page-0"] [data-testid="docx-page-break-marker"]').count();
    expect(breakOnFirstPage).toBe(1);
    await expect(page.locator('[data-testid="docx-page-1"] [data-testid="docx-paragraph-4"]')).toBeVisible();

    // 3) 표 열 삽입 — 클릭한 열 뒤에 열 추가(3 → 4열)
    const table = page.getByTestId('docx-table-0');
    await expect(table.locator('tr').first().locator('td')).toHaveCount(3);
    await table.locator('td[data-cell="0:1"]').click();
    await page.getByTestId('docx-table-add-col').click();
    await expect(page.getByTestId('status-notice')).toContainText('표 열 추가 완료');
    await expect(table.locator('tr').first().locator('td')).toHaveCount(4);
    await expect(table.locator('tr')).toHaveCount(5);

    // 4) 저장 → 실제 바이트 검증
    const saved = await download(page, () => page.getByTestId('btn-export').click());
    expect(saved.name).toBe('base-report.docx');
    await expect(page.getByTestId('save-state')).toHaveAttribute('data-state', 'saved');
    const savedBytes = new Uint8Array(saved.bytes);
    const documentXml = zipText(savedBytes, 'word/document.xml');
    expect(documentXml).toContain('<w:br w:type="page"/>');
    expect(documentXml).toMatch(/<w:jc w:val="center"/);
    expect(documentXml).toContain('w:color w:val="C00000"');
    expect(documentXml).toContain('w:sz w:val="28"');
    // 표는 4열(tblGrid 4개)로 저장됐다
    expect(documentXml.match(/<w:gridCol /g)?.length).toBe(4);
    // 비대상 파트(스타일·머리글·바닥글·미디어·번호·테마)와 독립 문단은 보존된다
    const originalParts = readZipEntries(new Uint8Array(readFileSync(FIXTURES.docx)));
    const savedParts = readZipEntries(savedBytes);
    for (const part of ['word/styles.xml', 'word/header1.xml', 'word/header2.xml', 'word/header3.xml', 'word/footer1.xml', 'word/media/image1.png', 'word/numbering.xml', 'word/theme/theme1.xml', 'docProps/core.xml']) {
      expect(bytesEqual(savedParts.get(part)!, originalParts.get(part)!), `${part} 보존`).toBe(true);
    }
    // 4-1) 미편집 혼합 런 문단(index 1, 하이퍼링크 포함)과 독립 문단(index 2)은 바이트 그대로다
    const originalDocument = zipText(new Uint8Array(readFileSync(FIXTURES.docx)), 'word/document.xml');
    const paragraphXmlAt = (source: string, index: number): string => {
      const matches = [...source.matchAll(/<w:p\b[^>]*>.*?<\/w:p>/gs)];
      return matches[index]?.[0] ?? '';
    };
    for (const index of [1, 2]) {
      expect(paragraphXmlAt(documentXml, index), `문단 ${index} 보존`).toBe(paragraphXmlAt(originalDocument, index));
      expect(paragraphXmlAt(documentXml, index), `문단 ${index} 내용`).not.toBe('');
    }

    // 5) 재개방 — 나누기·서식·4열 표가 그대로 보인다
    await reopenBytes(page, 'reopen.docx', DOCX_MIME, saved.bytes);
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 12개');
    await expect(page.locator('[data-testid="docx-page-break-marker"]')).toHaveCount(1);
    await expect.poll(async () => page.locator('.docx-page-sheet').count()).toBeGreaterThanOrEqual(2);
    await expect(page.getByTestId('docx-paragraph-4')).toHaveAttribute('data-align', 'center');
    await expect(page.getByTestId('docx-table-0').locator('tr').first().locator('td')).toHaveCount(4);
    // 재개방 뒤에도 미편집 혼합 런 문단(굵게·기울임·하이퍼링크)이 그대로다
    await expect
      .poll(async () => page.locator('[data-testid="docx-paragraph-1"] [data-testid="docx-run"]').count())
      .toBeGreaterThanOrEqual(6);
    const mixedRuns = await page.locator('[data-testid="docx-paragraph-1"] [data-testid="docx-run"]').evaluateAll((elements) =>
      elements.map((element) => ({
        bold: element.getAttribute('data-bold'),
        italic: element.getAttribute('data-italic'),
        link: element.getAttribute('data-hyperlink'),
        text: element.textContent ?? '',
      })),
    );
    expect(mixedRuns[0]?.bold).toBe('true');
    expect(mixedRuns[1]?.italic).toBe('true');
    expect(mixedRuns.some((run) => run.link === 'true' && run.text.includes('external link'))).toBe(true);

    // 6) 표 열 삭제 — 클릭한 열(2번째) 삭제 → 3열 복귀
    await page.getByTestId('docx-table-0').locator('td[data-cell="1:1"]').click();
    await page.getByTestId('docx-table-delete-col').click();
    await expect(page.getByTestId('status-notice')).toContainText('표 열 삭제 완료');
    await expect(page.getByTestId('docx-table-0').locator('tr').first().locator('td')).toHaveCount(3);
    expect(errors).toEqual([]);
  });
});

test.describe('R1.3 Gate 2 — 공통 파일 메뉴: 다른 이름으로 저장 · 닫기 · dirty 확인 · 재개방', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('닫기(미저장 3-way) · 취소 · 버리고 닫기 · 파일 열기 재개방 · 다른 이름으로 저장', async ({ page }) => {
    const errors = await captureErrors(page);
    await page.goto('/');
    await openFixture(page, 'xlsx');

    // 파일 메뉴에 다른 이름으로 저장·닫기 항목이 있다
    await page.getByTestId('file-menu-button').click();
    await expect(page.getByTestId('menu-save-as')).toBeVisible();
    await expect(page.getByTestId('menu-close')).toBeVisible();
    await page.keyboard.press('Escape');

    // 1) 편집 → dirty
    await page.locator('td[aria-label="A1"]').click();
    await page.getByTestId('cell-input').fill('닫기전편집');
    await page.getByTestId('cell-input').press('Enter');
    await expect(page.getByTestId('save-state')).toHaveAttribute('data-state', 'dirty');

    // 2) 닫기 → dirty 3-way 확인 다이얼로그(action=close-document)
    await page.getByTestId('file-menu-button').click();
    await page.getByTestId('menu-close').click();
    await expect(page.getByTestId('guard-dialog')).toBeVisible();
    await expect(page.getByTestId('guard-dialog')).toHaveAttribute('data-action', 'close-document');
    await expect(page.locator('#guard-detail')).toContainText('문서 닫기');

    // 3) 취소 → 문서·변경사항 그대로
    await page.getByTestId('guard-cancel').click();
    await expect(page.getByTestId('guard-dialog')).toHaveCount(0);
    await expect(page.getByTestId('sheet-grid')).toBeVisible();
    await expect(page.locator('td[aria-label="A1"]')).toContainText('닫기전편집');

    // 4) 다시 닫기 → 저장 안 함 → 문서 닫힘 화면
    await page.getByTestId('file-menu-button').click();
    await page.getByTestId('menu-close').click();
    await page.getByTestId('guard-discard').click();
    await expect(page.getByTestId('closed-view')).toBeVisible();
    await expect(page.getByTestId('sheet-grid')).toHaveCount(0);
    await expect(page.getByTestId('status-notice')).toContainText('문서를 닫았습니다');
    // 닫힌 상태에서는 저장·닫기 메뉴가 비활성화된다
    await page.getByTestId('file-menu-button').click();
    await expect(page.getByTestId('menu-save')).toBeDisabled();
    await expect(page.getByTestId('menu-save-as')).toBeDisabled();
    await expect(page.getByTestId('menu-close')).toBeDisabled();
    await page.keyboard.press('Escape');

    // 5) 닫힘 화면에서 파일 열기 → 재개방(원본 내용)
    await page.getByTestId('closed-open').click();
    await page.getByTestId('file-input').setInputFiles(FIXTURES.xlsx);
    await expect(page.getByTestId('sheet-grid')).toBeVisible();
    await expect(page.getByTestId('closed-view')).toHaveCount(0);
    await expect(page.locator('td[aria-label="A1"]')).toContainText('Name');

    // 6) 편집 후 닫기 → '저장 후 계속' → 저장(download) + 닫힘
    await page.locator('td[aria-label="A1"]').click();
    await page.getByTestId('cell-input').fill('저장후닫기');
    await page.getByTestId('cell-input').press('Enter');
    const savedOnClose = await download(page, async () => {
      await page.getByTestId('file-menu-button').click();
      await page.getByTestId('menu-close').click();
      await expect(page.getByTestId('guard-dialog')).toBeVisible();
      await page.getByTestId('guard-save').click();
    });
    expect(savedOnClose.name).toBe('r13-structure-small.xlsx');
    await expect(page.getByTestId('closed-view')).toBeVisible();

    // 7) 저장된 바이트를 다시 열면 저장한 편집이 있다
    await reopenBytes(page, 'saved-on-close.xlsx', XLSX_MIME, savedOnClose.bytes);
    await expect(page.locator('td[aria-label="A1"]')).toContainText('저장후닫기');
    expect(errors).toEqual([]);
  });
});

/* ── XLSX gradientFill 채움 패치 거절 안내 (A `75dab9c6` StylesPatcher 보존 거절) ─── */

test.describe('R1.3 Gate 2 — XLSX gradientFill 서식 패치 거절 안내', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('gradientFill 셀 채움 패치 → gradient-fill-patch 거절 안내 · 문서 무변경 · 다른 서식은 성공', async ({ page }) => {
    const errors = await captureErrors(page);
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(XLSX_GRADIENT);
    await expect(page.getByTestId('sheet-grid')).toBeVisible({ timeout: 20_000 });
    await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false');

    // A2 는 gradientFill(빨강→파랑) 셀 — 채움 패치를 시도하면 엔진이 UNSUPPORTED_FEATURE(gradient-fill-patch)로 거절한다.
    await page.locator('td[aria-label="A2"]').click();
    await expect(page.locator('td[aria-label="A2"]')).toContainText('Apple');
    const before = await page.getByTestId('cell-input').inputValue();

    await page.getByTestId('range-fill').click();
    const notice = page.getByTestId('status-notice');
    await expect(notice).toHaveAttribute('data-kind', 'error');
    await expect(notice).toContainText('서식 적용을 거절했습니다');
    await expect(notice).toContainText('기울기 채움(gradientFill)');
    await expect(notice).toContainText('[reason: gradient-fill-patch]');
    await expect(notice).toContainText('문서는 바뀌지 않았습니다');
    // 문서 무변경 — 셀 값·편집 입력·그리드가 그대로다.
    await expect(page.locator('td[aria-label="A2"]')).toContainText('Apple');
    await expect(page.getByTestId('cell-input')).toHaveValue(before);

    // 같은 셀에 채움을 건드리지 않는 패치(굵게)는 성공하고 원본 gradientFill 을 보존한다.
    await page.getByTestId('range-bold').click();
    await expect(page.getByTestId('status-notice')).toHaveAttribute('data-kind', 'ok');
    await expect(page.getByTestId('status-notice')).toContainText('서식 1셀');

    const saved = await download(page, async () => {
      await page.getByTestId('file-menu-button').click();
      await page.getByTestId('menu-save').click();
    });
    const stylesXml = zipText(new Uint8Array(saved.bytes), 'xl/styles.xml');
    expect(stylesXml).toContain('<gradientFill degree="90">');
    // 원본 gradient xf(fillId="2")와 파생 새 xf가 함께 남는다(append-only).
    expect((stylesXml.match(/fillId="2"/g) ?? []).length).toBeGreaterThanOrEqual(2);
    expect(stylesXml).toContain('<b/>');
    const savedParts = readZipEntries(new Uint8Array(saved.bytes));
    const originalParts = readZipEntries(new Uint8Array(readFileSync(XLSX_GRADIENT)));
    for (const part of ['xl/workbook.xml', 'xl/sharedStrings.xml', 'xl/worksheets/sheet2.xml']) {
      expect(bytesEqual(savedParts.get(part)!, originalParts.get(part)!), `${part} 보존`).toBe(true);
    }
    expect(errors).toEqual([]);
  });
});

/* ── 데스크톱 라이트 스크린샷 (downloads/r13_g2_*.png) ─────────────────── */

test.describe('R1.3 Gate 2 — 스크린샷 (desktop light)', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  for (const format of ['xlsx', 'pptx', 'docx'] as const) {
    test(`${format} 통합 화면`, async ({ page }) => {
      await page.goto('/');
      await setTheme(page, 'light');
      await openFixture(page, format);
      if (format === 'xlsx') {
        await page.locator('td[aria-label="A2"]').click();
        await page.getByTestId('context-inspector-toggle').click();
      } else if (format === 'pptx') {
        await page.getByTestId('slide-item-2').click();
        await page.getByTestId('context-inspector-toggle').click();
      } else {
        await page.getByTestId('docx-paragraph-1').click();
        await page.getByTestId('context-inspector-toggle').click();
      }
      await expect(page.getByTestId('context-inspector')).toBeVisible();
      if (SHOTS !== undefined) {
        mkdirSync(SHOTS, { recursive: true });
        await page.screenshot({ path: join(SHOTS, `r13_g2_${format}.png`), fullPage: false });
      }
    });
  }
});
