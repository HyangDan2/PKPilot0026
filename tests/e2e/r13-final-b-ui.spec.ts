import { mkdirSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

/**
 * R1.3 FINAL B — 단일 행 아이콘 툴바 · Excel식 행/열 UX · 이미지 실렌더링 · DOCX A4 E2E.
 *
 *  - 공통 툴바: 1440/1280/390 에서 1행 · 모든 action 버튼은 아이콘 + aria-label + title · 문자 버튼 제거
 *  - XLSX: 행/열 머리글 전체 선택 · 우클릭 컨텍스트 메뉴 · 키보드(Shift+F10/Ctrl+Shift++) · 상단 구조 아이콘 메뉴 1개
 *          · 60행/26열 확장 격자(16행/8열 한계 제거) · 선택/스크롤 보존 · undo/redo
 *  - 이미지 실렌더링(A 엔진 readMediaPart + render.inspect additive): PPTX 2장 · DOCX inline 1장 · XLSX 셀 앵커 1장
 *  - DOCX: 빈 A4 높이 1123px(내용 무관) · 긴 문서 페이지 분리·스크롤
 */
const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, '../..');
const FIXTURES = {
  xlsx: resolve(root, 'fixtures/xlsx/advanced-workbook.xlsx'),
  structure: resolve(root, 'fixtures/xlsx/r13-structure-small.xlsx'),
  pptx: resolve(root, 'fixtures/pptx/complex-deck.pptx'),
  docx: resolve(root, 'fixtures/docx/complex-report.docx'),
} as const;
const SHOTS = process.env['R13_FINAL_SHOTS'];

async function captureErrors(page: Page): Promise<string[]> {
  const errors: string[] = [];
  page.on('console', (message) => {
    if (message.type() === 'error') errors.push(`console: ${message.text()}`);
  });
  page.on('pageerror', (error) => errors.push(`pageerror: ${String(error)}`));
  return errors;
}

async function settle(page: Page): Promise<void> {
  await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false', { timeout: 20_000 });
}

async function openFixture(page: Page, format: 'xlsx' | 'structure' | 'pptx' | 'docx'): Promise<void> {
  await page.getByTestId('file-input').setInputFiles(FIXTURES[format]);
  const target = format === 'pptx' ? 'pptx-preview' : format === 'docx' ? 'docx-preview' : 'sheet-grid';
  await expect(page.getByTestId(target)).toBeVisible({ timeout: 20_000 });
  await settle(page);
}

async function overflowPx(page: Page): Promise<number> {
  return page.evaluate(() => Math.max(0, document.documentElement.scrollWidth - document.documentElement.clientWidth));
}

async function screenshot(page: Page, name: string): Promise<void> {
  if (SHOTS === undefined) return;
  mkdirSync(SHOTS, { recursive: true });
  await page.screenshot({ path: join(SHOTS, `${name}.png`), fullPage: false });
}

async function toolbarOneRow(page: Page): Promise<void> {
  // flex 세로 중앙 정렬이라 자식 높이가 달라도(버튼 28/32 · 구분선 18 · 셀렉트 24) 중심 y가 한 줄이면 1행이다.
  const rows = await page.getByTestId('toolbar').evaluate((toolbar) => {
    const centers = Array.from(toolbar.children)
      .filter((child) => (child as HTMLElement).offsetHeight > 0)
      .map((child) => {
        const rect = child.getBoundingClientRect();
        return Math.round((rect.top + rect.height / 2) / 8);
      });
    return new Set(centers).size;
  });
  expect(rows).toBe(1);
}

test.describe('R1.3 FINAL B — 단일 행 아이콘 툴바 (1440/1280/390)', () => {
  for (const viewport of [
    { name: '1440', width: 1440, height: 900 },
    { name: '1280', width: 1280, height: 800 },
    { name: '390', width: 390, height: 844 },
  ] as const) {
    test.describe(`${viewport.name}px`, () => {
      test.use({ viewport: { width: viewport.width, height: viewport.height } });

      test(`${viewport.name}px — 3형식 모두 1행 툴바 · 아이콘 전용 + 접근성 이름/툴팁`, async ({ page }) => {
      const errors = await captureErrors(page);
      await page.goto('/');
      for (const format of ['xlsx', 'pptx', 'docx'] as const) {
        await openFixture(page, format);
        await expect.poll(async () => page.getByTestId('toolbar').evaluate((el) => Math.round(el.getBoundingClientRect().height))).toBeLessThanOrEqual(
          viewport.width <= 860 ? 46 : 40,
        );
        await toolbarOneRow(page);

        // 모든 action 버튼: 아이콘만(글자 없음) + aria-label + title.
        const buttons = await page.getByTestId('toolbar').evaluate((toolbar) =>
          Array.from(toolbar.querySelectorAll('button')).map((button) => ({
            label: button.getAttribute('aria-label'),
            title: button.getAttribute('title'),
            text: (button.textContent ?? '').trim(),
            hidden: button.offsetWidth === 0,
          })),
        );
        expect(buttons.length).toBeGreaterThan(5);
        for (const button of buttons.filter((entry) => !entry.hidden)) {
          expect(button.label, `${format} 버튼 aria-label`).toBeTruthy();
          expect(button.title, `${format} 버튼 title`).toBeTruthy();
          expect(button.text, `${format} 버튼 글자 라벨 제거`).toBe('');
        }

        // 문자 버튼 나열(행+/행-/열+/열-) 완전 제거.
        const bodyText = await page.locator('body').innerText();
        for (const forbidden of ['행+', '행−', '행-', '열+', '열−', '열-']) {
          expect(bodyText, `문자 버튼 잔존: ${forbidden}`).not.toContain(forbidden);
        }
        expect(await overflowPx(page)).toBe(0);
        await screenshot(page, `r13_final_b_${format}_${viewport.name}`);
      }

      if (viewport.width <= 860) {
        // 좁은 화면: 핵심 버튼은 화면 안, 나머지는 가로 스크롤로 접근.
        await page.getByTestId('btn-new').scrollIntoViewIfNeeded();
        for (const id of ['btn-new', 'btn-open', 'btn-export']) {
          const box = await page.getByTestId(id).boundingBox();
          expect(box, id).not.toBeNull();
          expect(box!.x).toBeGreaterThanOrEqual(-0.5);
          expect(box!.x + box!.width).toBeLessThanOrEqual(viewport.width + 0.5);
        }
        const scrollable = await page.getByTestId('toolbar').evaluate((el) => el.scrollWidth > el.clientWidth);
        expect(scrollable).toBe(true);
      }
      expect(errors).toEqual([]);
      });
    });
  }
});

test.describe('R1.3 FINAL B — XLSX Excel식 행/열 UX', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('머리글 클릭 전체 선택 · 우클릭 컨텍스트 메뉴 삽입/삭제 · 상단 구조 아이콘 메뉴 1개 · undo/redo', async ({ page }) => {
    const errors = await captureErrors(page);
    await page.goto('/');
    await openFixture(page, 'structure');
    await expect(page.locator('td[aria-label="C2"]')).toContainText('6');

    // 상단 구조 아이콘 메뉴는 1개뿐.
    await expect(page.getByTestId('xlsx-structure-menu')).toHaveCount(1);

    // 열 머리글 클릭 → 열 전체 선택(격자 높이까지), 행 머리글 클릭 → 행 전체 선택.
    await page.locator('[data-col-header="1"]').click();
    await expect(page.getByTestId('formula-address')).toHaveText(/^B1:B\d+$/);
    await expect(page.locator('[data-col-header="1"]')).toHaveAttribute('aria-pressed', 'true');
    await page.locator('[data-row-header="3"]').click();
    await expect(page.getByTestId('formula-address')).toHaveText(/^A4:[A-Z]\d+$/);
    await expect(page.locator('[data-row-header="3"]')).toHaveAttribute('aria-pressed', 'true');

    // 행 머리글 우클릭 → 컨텍스트 메뉴(한글 항목) → 행 삽입.
    await page.locator('[data-row-header="1"]').click({ button: 'right' });
    const menu = page.getByTestId('grid-context-menu');
    await expect(menu).toBeVisible();
    await expect(menu).toContainText('행 삽입');
    await expect(menu).toContainText('행 삭제');
    await screenshot(page, 'r13_final_b_xlsx_context_menu');
    await page.getByTestId('sheet-context-row-insert').click();
    await expect(page.getByTestId('status-notice')).toContainText('행 삽입 1행');
    await expect(page.locator('td[aria-label="A3"]')).toContainText('Apple');
    await expect(page.locator('td[aria-label="C3"]')).toContainText('6');

    // undo → 원복, redo → 다시 삽입.
    await page.getByTestId('btn-undo').click();
    await expect(page.locator('td[aria-label="A2"]')).toContainText('Apple');
    await expect(page.getByTestId('btn-redo')).toBeEnabled();
    await page.getByTestId('btn-redo').click();
    await expect(page.locator('td[aria-label="A3"]')).toContainText('Apple');

    // 셀 우클릭 → 같은 컨텍스트 메뉴에서 열 삽입.
    await page.locator('td[aria-label="B1"]').click({ button: 'right' });
    await expect(menu).toBeVisible();
    await expect(menu).toContainText('열 삽입');
    await page.getByTestId('sheet-context-col-insert').click();
    await expect(page.getByTestId('status-notice')).toContainText('열 삽입 1열');
    await expect(page.locator('td[aria-label="C1"]')).toContainText('Qty');
    await expect(page.locator('td[aria-label="D1"]')).toContainText('Total');

    // 상단 아이콘 메뉴(터치 접근)로도 같은 명령 — 방금 넣은 빈 열(B) 삭제.
    await page.locator('td[aria-label="B1"]').click();
    await page.getByTestId('xlsx-structure-menu').click();
    await expect(page.getByTestId('xlsx-structure-menu-list')).toBeVisible();
    await expect(page.getByTestId('xlsx-structure-menu-list')).toContainText('열 삭제');
    await screenshot(page, 'r13_final_b_xlsx_structure_menu');
    await page.getByTestId('xlsx-col-delete').click();
    await expect(page.getByTestId('status-notice')).toContainText('열 삭제 1열');
    await expect(page.locator('td[aria-label="C1"]')).toContainText('Total');

    // 키보드 컨텍스트 메뉴 키(Shift+F10) → 화살표·Enter로 실행.
    await page.locator('td[aria-label="A2"]').click();
    await page.keyboard.press('Shift+F10');
    await expect(menu).toBeVisible();
    await page.keyboard.press('Enter'); // 첫 항목 = 행 삽입
    await expect(page.getByTestId('status-notice')).toContainText('행 삽입 1행');
    await expect(page.locator('td[aria-label="A4"]')).toContainText('Apple');

    // Ctrl+Shift+Plus 행 삽입 단축키(전역 확대 단축키와 충돌하지 않는다).
    await page.locator('td[aria-label="A2"]').click();
    await page.keyboard.press('Control+Shift+Equal');
    await expect(page.locator('td[aria-label="A5"]')).toContainText('Apple');

    expect(errors).toEqual([]);
  });

  test('16행/8열 편집 한계 제거 — 기본 60행·12열(+경계 확장) 격자, 방향키 연속 이동, 스크롤 확장·가상화', async ({ page }) => {
    await page.goto('/');
    await openFixture(page, 'structure');
    const cap = await page.getByTestId('grid-scroll').evaluate((el) => ({
      rows: Number(el.getAttribute('data-row-cap')),
      cols: Number(el.getAttribute('data-col-cap')),
    }));
    expect(cap.rows).toBeGreaterThanOrEqual(60);
    expect(cap.cols).toBeGreaterThanOrEqual(12);

    // 8열 너머(J열)·16행 너머(22행)로 방향키 이동.
    await page.locator('td[aria-label="A1"]').click();
    for (let index = 0; index < 9; index += 1) await page.keyboard.press('ArrowRight');
    await expect(page.locator('td[data-selected="true"]')).toHaveAttribute('aria-label', 'J1');
    for (let index = 0; index < 21; index += 1) await page.keyboard.press('ArrowDown');
    await expect(page.locator('td[data-selected="true"]')).toHaveAttribute('aria-label', 'J22');
    // 그 자리에서 새 값 입력 → 엔진 저장 가능.
    await page.getByTestId('cell-input').fill('확장셀');
    await page.getByTestId('cell-input').press('Enter');
    await expect(page.locator('td[aria-label="J22"]')).toContainText('확장셀');

    // 스크롤 끝 도달 시 격자가 더 늘어난다(전체 시트 DOM 렌더링 없음).
    let previousCap = cap.rows;
    for (let index = 0; index < 3; index += 1) {
      await page.getByTestId('grid-scroll').evaluate((el) => {
        el.scrollTop = el.scrollHeight;
      });
      await expect
        .poll(async () => page.getByTestId('grid-scroll').evaluate((el) => Number(el.getAttribute('data-row-cap'))))
        .toBeGreaterThan(previousCap);
      previousCap = await page.getByTestId('grid-scroll').evaluate((el) => Number(el.getAttribute('data-row-cap')));
    }

    // 가상화: 140행을 넘으면 보이는 구간만 그린다(DOM 행 수가 캡보다 훨씬 작다).
    const domRows = await page.locator('[data-testid="sheet-grid"] tbody tr').count();
    const rowCap = await page.getByTestId('grid-scroll').evaluate((el) => Number(el.getAttribute('data-row-cap')));
    expect(rowCap).toBeGreaterThan(140);
    expect(domRows).toBeLessThan(rowCap);
  });
});

test.describe('R1.3 FINAL B — 이미지 실렌더링 (PPTX/DOCX/XLSX)', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('PPTX 그림 2장 · DOCX inline 1장 · XLSX 셀 앵커 1장이 실제 <img>로 그려지고 미지원은 명시', async ({ page }) => {
    const errors = await captureErrors(page);
    await page.goto('/');

    // PPTX — 5번 슬라이드 그림 2장(480×270, 160×160).
    await openFixture(page, 'pptx');
    await page.getByTestId('office-group-5').click();
    await expect(page.getByTestId('pptx-picture-image')).toHaveCount(2);
    await expect
      .poll(async () =>
        page.getByTestId('pptx-picture-image').evaluateAll((images) =>
          images.every((image) => (image as HTMLImageElement).complete && (image as HTMLImageElement).naturalWidth > 0),
        ),
      )
      .toBe(true);
    await expect(page.locator('.slide__item--picture .slide__badge')).toHaveCount(0);
    await screenshot(page, 'r13_final_b_pptx_images');

    // DOCX — complex-report inline 그림 1장.
    await openFixture(page, 'docx');
    await expect(page.getByTestId('docx-image')).toHaveCount(1);
    await expect
      .poll(async () =>
        page.getByTestId('docx-image').locator('img').evaluateAll((images) =>
          images.every((image) => (image as HTMLImageElement).complete && (image as HTMLImageElement).naturalWidth > 0),
        ),
      )
      .toBe(true);
    await screenshot(page, 'r13_final_b_docx_image');

    // XLSX — '개체' 시트: 셀 앵커 그림 1장 + 미지원 차트 1개 명시.
    await openFixture(page, 'xlsx');
    await page.getByTestId('sheet-tab-2').click();
    await expect(page.getByTestId('xlsx-image-anchor')).toHaveCount(1, { timeout: 10_000 });
    await expect
      .poll(async () =>
        page.getByTestId('xlsx-image-anchor').locator('img').evaluateAll((images) =>
          images.every((image) => (image as HTMLImageElement).complete && (image as HTMLImageElement).naturalWidth > 0),
        ),
      )
      .toBe(true);
    await expect(page.getByTestId('xlsx-image-unsupported')).toContainText('개체 1 · 미리보기 미지원');
    await screenshot(page, 'r13_final_b_xlsx_images');

    expect(errors).toEqual([]);
  });
});

test.describe('R1.3 FINAL B — DOCX 빈 A4 · 긴 문서 페이지 분리', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('빈 A4 높이 1123px 유지(내용 무관) · 문단 추가로 페이지 분리·스크롤', async ({ page }) => {
    test.setTimeout(120_000);
    const errors = await captureErrors(page);
    await page.goto('/');
    await page.getByTestId('btn-new').click();
    await page.getByTestId('btn-new-docx').click();
    await expect(page.getByTestId('docx-preview')).toBeVisible({ timeout: 20_000 });
    await settle(page);

    const blank = await page.getByTestId('docx-page-0').evaluate((el) => ({
      width: el.style.width,
      minHeight: el.style.minHeight,
      height: Math.round(el.getBoundingClientRect().height),
    }));
    expect(blank.width).toBe('794px');
    expect(blank.minHeight).toBe('1123px');
    expect(blank.height).toBe(1123);
    await screenshot(page, 'r13_final_b_docx_blank_a4');

    // 문단 추가 + 페이지 나누기로 여러 페이지(명령이 순서대로 반영되도록 횟수를 확인하며 진행).
    const addParagraph = async (): Promise<void> => {
      const before = await page.locator('[data-testid^="docx-paragraph-"]').count();
      await page.getByTestId('docx-paragraph-add').click();
      await expect.poll(async () => page.locator('[data-testid^="docx-paragraph-"]').count()).toBeGreaterThan(before);
    };
    for (let index = 0; index < 24; index += 1) await addParagraph();
    await page.getByTestId('docx-page-break').click();
    await expect(page.getByTestId('docx-page-break-marker')).toHaveCount(1);
    for (let index = 0; index < 6; index += 1) await addParagraph();
    await page.getByTestId('docx-page-break').click();
    await expect(page.getByTestId('docx-page-break-marker')).toHaveCount(2);
    await settle(page);
    await expect.poll(async () => page.locator('[data-testid^="docx-page-"]').count()).toBeGreaterThanOrEqual(2);
    const pages = await page.locator('.docx-page-sheet').count();
    expect(pages).toBeGreaterThanOrEqual(2);
    // 빈 페이지 규격은 유지된다 + 캔버스가 세로로 스크롤된다.
    const firstHeight = await page.getByTestId('docx-page-0').evaluate((el) => Math.round(el.getBoundingClientRect().height));
    expect(firstHeight).toBeGreaterThanOrEqual(1123);
    const scroll = await page.getByTestId('office-preview').evaluate((el) => ({ sh: el.scrollHeight, ch: el.clientHeight }));
    expect(scroll.sh).toBeGreaterThan(scroll.ch);
    await screenshot(page, 'r13_final_b_docx_long');

    // 가로 전환 → 1123×794.
    await page.getByTestId('docx-orientation-toggle').click();
    await expect.poll(async () => page.getByTestId('docx-page-0').evaluate((el) => el.style.width)).toBe('1123px');
    const landscapeHeight = await page.getByTestId('docx-page-0').evaluate((el) => Math.round(el.getBoundingClientRect().height));
    expect(landscapeHeight).toBeGreaterThanOrEqual(794);
    expect(errors).toEqual([]);
  });
});

test.describe('R1.3 FINAL B — PPTX/DOCX 기본 편집 유지', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('PPTX 슬라이드 추가/삭제·도형 추가 · DOCX 문단/표 편집 유지(아이콘 버튼)', async ({ page }) => {
    const errors = await captureErrors(page);
    await page.goto('/');
    await openFixture(page, 'pptx');
    await expect(page.locator('.pptx-thumb')).toHaveCount(5);
    await page.getByTestId('pptx-slide-add').click();
    await expect(page.locator('.pptx-thumb')).toHaveCount(6);
    await page.getByTestId('pptx-add-textbox').click();
    await expect(page.locator('.slide__item--selected')).toHaveCount(1);
    await expect(page.getByTestId('pptx-tb-shape-delete')).toBeEnabled();
    await page.getByTestId('pptx-tb-shape-delete').click();
    await page.getByTestId('pptx-slide-delete').click();
    await expect(page.locator('.pptx-thumb')).toHaveCount(5);

    await openFixture(page, 'docx');
    await expect(page.getByTestId('docx-paragraph-0')).toBeVisible();
    await page.getByTestId('docx-paragraph-0').click();
    await expect(page.getByTestId('docx-paragraph-delete')).toBeEnabled();
    await page.getByTestId('docx-bold').click();
    await expect(page.getByTestId('status-notice')).toContainText(/굵게|문단/);
    await page.getByTestId('docx-table-0').locator('td').first().click();
    await expect(page.getByTestId('docx-table-add-row')).toBeEnabled();
    expect(errors).toEqual([]);
  });
});
