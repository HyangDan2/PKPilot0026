import { mkdirSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

/**
 * R1.3 Gate 1 — WO-R13-B 공통 셸·문서별 UX·포커스 교정 E2E.
 *
 *  - 공통 헤더: 탐색기 토글(헤더 하나) + 파일/편집 메뉴(Esc·바깥 클릭·포커스·화살표)
 *  - XLSX: 클릭 후 화살표 · 편집 Enter 후 화살표 · 수식줄 Enter 후 화살표 · 행/열 머리글 선택
 *  - PPTX: 썸네일 레일 · 슬라이드 추가/복제/삭제/이동 · 텍스트 상자 추가 · 선택 도형 도구
 *  - DOCX: 실제 페이지 시트(폭·높이·여백) · 문단 추가 · 표 행 추가 · 방향 전환
 *  - 컨텍스트 속성 패널(일반 모드) · 3형식 × light/dark × 1440/390 넘침 0 · 콘솔 오류 0
 */
const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, '../..');
const FIXTURES = {
  xlsx: resolve(root, 'fixtures/xlsx/advanced-workbook.xlsx'),
  pptx: resolve(root, 'fixtures/pptx/complex-deck.pptx'),
  docx: resolve(root, 'fixtures/docx/complex-report.docx'),
} as const;

const SHOTS = process.env['R13_B_SHOTS'];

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

async function overflowPx(page: Page): Promise<number> {
  return page.evaluate(() => {
    const element = document.documentElement;
    return Math.max(0, element.scrollWidth - element.clientWidth);
  });
}

async function setTheme(page: Page, theme: 'light' | 'dark'): Promise<void> {
  const current = await page.evaluate(() => document.documentElement.dataset['theme'] ?? 'light');
  if (current === theme) return;
  await page.getByTestId('theme-toggle').click();
  await expect
    .poll(async () => page.evaluate(() => document.documentElement.dataset['theme'] ?? 'light'))
    .toBe(theme);
}

test.describe('R1.3 Gate 1 — 공통 헤더·메뉴', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('탐색기 토글은 헤더에 하나만 있고 툴바에 중복 햄버거가 없다', async ({ page }) => {
    await page.goto('/');
    await expect(page.getByTestId('pane-preview')).toBeVisible();
    await expect(page.locator('[data-testid="panel-left-toggle"]')).toHaveCount(1);
    await expect(page.getByTestId('app-header').getByTestId('panel-left-toggle')).toBeVisible();
    await expect(page.getByTestId('toolbar').locator('[data-testid="panel-left-toggle"]')).toHaveCount(0);

    await page.getByTestId('panel-left-toggle').click();
    await expect(page.getByTestId('pane-explorer-rail')).toBeVisible();
    // 접힌 레일에는 글자 라벨(구조) 없이 펼치기 아이콘만 둔다 — 접근성 이름·툴팁은 유지한다.
    await expect(page.getByTestId('pane-explorer-rail')).toHaveText('');
    await expect(page.getByTestId('panel-expand-explorer')).toHaveAttribute('aria-label', '문서 구조 열기');
    await expect(page.getByTestId('panel-expand-explorer')).toHaveAttribute('title', '문서 구조 열기');
    await page.getByTestId('panel-expand-explorer').click();
    await expect(page.getByTestId('pane-explorer')).toBeVisible();
    await page.getByTestId('panel-left-toggle').click();
    await expect(page.getByTestId('pane-explorer-rail')).toBeVisible();
    await page.getByTestId('panel-left-toggle').click();
    await expect(page.getByTestId('pane-explorer')).toBeVisible();
  });

  test('파일/편집 메뉴: 포커스·화살표·Esc·바깥 클릭·되돌리기', async ({ page }) => {
    const errors = await captureErrors(page);
    await page.goto('/');
    await openFixture(page, 'xlsx');

    // 파일 메뉴 열기 → 첫 항목 포커스
    await page.getByTestId('file-menu-button').click();
    await expect(page.getByTestId('file-menu')).toBeVisible();
    await expect(page.getByTestId('file-menu')).toHaveAttribute('role', 'menu');
    await expect.poll(async () => page.evaluate(() => document.activeElement?.getAttribute('data-testid'))).toBe('file-menu-new');

    // ArrowDown → 다음 항목, End → 마지막 항목(R1.3 Gate 2: 다른 이름으로 저장·닫기 추가)
    await page.keyboard.press('ArrowDown');
    await expect.poll(async () => page.evaluate(() => document.activeElement?.getAttribute('data-testid'))).toBe('menu-open');
    await page.keyboard.press('End');
    await expect.poll(async () => page.evaluate(() => document.activeElement?.getAttribute('data-testid'))).toBe('menu-close');

    // Esc → 닫고 트리거로 포커스 복귀
    await page.keyboard.press('Escape');
    await expect(page.getByTestId('file-menu')).toHaveCount(0);
    await expect.poll(async () => page.evaluate(() => document.activeElement?.getAttribute('data-testid'))).toBe('file-menu-button');

    // 바깥 클릭으로 닫기
    await page.getByTestId('file-menu-button').click();
    await expect(page.getByTestId('file-menu')).toBeVisible();
    await page.mouse.click(1000, 520);
    await expect(page.getByTestId('file-menu')).toHaveCount(0);

    // 서브메뉴(새로 만들기) → 파서 키보드로 열기
    await page.getByTestId('file-menu-button').click();
    await page.keyboard.press('ArrowRight');
    await expect(page.getByTestId('menu-new-workbook')).toBeVisible();
    await expect(page.getByTestId('menu-new-pptx')).toBeVisible();
    await expect(page.getByTestId('menu-new-docx')).toBeVisible();
    await page.keyboard.press('Escape');
    await expect(page.getByTestId('file-menu')).toBeVisible();
    await page.keyboard.press('Escape');
    await expect(page.getByTestId('file-menu')).toHaveCount(0);

    // 편집 메뉴 — 셀 편집 뒤 되돌리기(활성)와 저장 라벨의 '편집됨' 표시
    await page.locator('td[aria-label="B2"]').click();
    await page.getByTestId('cell-input').fill('메뉴편집');
    await page.getByTestId('cell-input').press('Enter');
    await expect(page.locator('td[aria-label="B2"]')).toContainText('메뉴편집');
    await expect(page.getByTestId('save-state')).toHaveAttribute('data-state', 'dirty');
    await expect(page.getByTestId('save-dirty-dot')).toBeVisible();

    await page.getByTestId('file-menu-button').click();
    await expect(page.getByTestId('menu-save')).toContainText('편집됨');
    await page.keyboard.press('Escape');
    await page.getByTestId('edit-menu-button').click();
    await expect(page.getByTestId('edit-menu')).toBeVisible();
    await expect(page.getByTestId('menu-undo')).toBeEnabled();
    await page.getByTestId('menu-undo').click();
    await expect(page.getByTestId('status-notice')).toContainText('실행 취소');

    // 컨텍스트 속성 패널 토글
    await expect(page.getByTestId('context-inspector')).toHaveCount(0);
    await page.getByTestId('context-inspector-toggle').click();
    await expect(page.getByTestId('context-inspector')).toBeVisible();
    await expect(page.getByTestId('context-address')).toContainText('B2');
    await page.getByTestId('context-close').click();
    await expect(page.getByTestId('context-inspector')).toHaveCount(0);

    expect(errors).toEqual([]);
  });
});

test.describe('R1.3 Gate 1 — XLSX 포커스·키보드', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('클릭 후 화살표 · 편집 Enter 후 화살표 · 수식줄 Enter 후 화살표', async ({ page }) => {
    const errors = await captureErrors(page);
    await page.goto('/');
    await openFixture(page, 'xlsx');

    // 1) 셀 클릭 → 포커스가 그리드 컨테이너에 고정되고 화살표 이동
    await page.locator('td[aria-label="C5"]').click();
    await expect(page.locator('td[data-selected="true"]')).toHaveAttribute('aria-label', 'C5');
    expect(await page.evaluate(() => document.activeElement?.className)).toContain('sheet__scroll');
    await page.keyboard.press('ArrowRight');
    await expect(page.locator('td[data-selected="true"]')).toHaveAttribute('aria-label', 'D5');
    await page.keyboard.press('ArrowDown');
    await expect(page.locator('td[data-selected="true"]')).toHaveAttribute('aria-label', 'D6');

    // 2) 셀 편집기 Enter → 커밋 뒤 포커스가 그리드로 돌아와 화살표가 계속 동작
    await page.locator('td[aria-label="C5"]').dblclick();
    await expect(page.getByTestId('cell-editor')).toBeVisible();
    await page.getByTestId('cell-editor').fill('포커스검증');
    await page.getByTestId('cell-editor').press('Enter');
    await expect(page.locator('td[aria-label="C5"]')).toContainText('포커스검증');
    await expect.poll(async () => page.evaluate(() => document.activeElement?.className)).toContain('sheet__scroll');
    const selectedAfterEnter = await page.locator('td[data-selected="true"]').getAttribute('aria-label');
    await page.keyboard.press('ArrowDown');
    await expect(page.locator('td[data-selected="true"]')).not.toHaveAttribute('aria-label', selectedAfterEnter ?? '');

    // 3) 수식줄 Enter → 커밋 뒤 포커스가 그리드로 돌아와 화살표 이동
    await page.getByTestId('cell-input').fill('수식줄값');
    await page.getByTestId('cell-input').press('Enter');
    await expect.poll(async () => page.evaluate(() => document.activeElement?.className)).toContain('sheet__scroll');
    const before = await page.locator('td[data-selected="true"]').getAttribute('aria-label');
    await page.keyboard.press('ArrowRight');
    await expect(page.locator('td[data-selected="true"]')).not.toHaveAttribute('aria-label', before ?? '');

    // 4) Tab/Enter/Tab 이동 유지
    await page.keyboard.press('Tab');
    await page.keyboard.press('Enter');

    expect(errors).toEqual([]);
  });

  test('행·열 머리글 선택과 컨텍스트 패널', async ({ page }) => {
    await page.goto('/');
    await openFixture(page, 'xlsx');

    await page.locator('[data-col-header="1"]').click();
    await expect(page.getByTestId('formula-address')).toHaveText(/^B1:B\d+$/);
    await page.locator('[data-row-header="3"]').click();
    await expect(page.getByTestId('formula-address')).toHaveText(/^A4:[A-Z]\d+$/);

    await page.getByTestId('context-inspector-toggle').click();
    await expect(page.getByTestId('context-inspector')).toBeVisible();
    await expect(page.getByTestId('context-section-sheet')).toContainText('시트');
    await expect(page.getByTestId('context-sheet-add')).toBeVisible();
  });
});

test.describe('R1.3 Gate 1 — PPTX 썸네일·슬라이드/도형 도구', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('썸네일 이동 · 슬라이드 추가/복제/삭제 · 텍스트 상자 · 선택 도형 도구', async ({ page }) => {
    const errors = await captureErrors(page);
    await page.goto('/');
    await openFixture(page, 'pptx');

    // 썸네일 레일 (5장)
    await expect(page.getByTestId('pptx-thumbnails')).toBeVisible();
    await expect(page.locator('.pptx-thumb')).toHaveCount(5);
    await expect(page.getByTestId('pptx-slide-counter')).toContainText('슬라이드 1 / 5');

    // 썸네일로 2번 슬라이드 이동 (기존 office-group-N 셀렉터 호환)
    await page.getByTestId('office-group-2').click();
    await expect(page.getByTestId('pptx-slide-counter')).toContainText('슬라이드 2 / 5');
    await expect(page.getByTestId('office-group-2')).toHaveAttribute('aria-selected', 'true');

    // 슬라이드 추가 → 현재 뒤에 6장, 새 슬라이드로 이동
    await page.getByTestId('pptx-slide-add').click();
    await expect(page.locator('.pptx-thumb')).toHaveCount(6);
    await expect(page.getByTestId('pptx-slide-counter')).toContainText('슬라이드 3 / 6');

    // 복제 → 7장, 삭제 → 6장
    await page.getByTestId('pptx-slide-duplicate').click();
    await expect(page.locator('.pptx-thumb')).toHaveCount(7);
    await page.getByTestId('pptx-slide-delete').click();
    await expect(page.locator('.pptx-thumb')).toHaveCount(6);

    // 텍스트 상자 추가 → 선택 + 인라인 편집기 열기
    await page.getByTestId('pptx-add-textbox').click();
    await expect(page.locator('.slide__item--selected')).toHaveCount(1);
    await expect(page.getByTestId('pptx-tb-shape-delete')).toBeEnabled();
    await page.getByTestId('pptx-tb-edit-text').click();
    await expect(page.getByTestId('pptx-inline-editor')).toBeVisible();
    await page.getByTestId('pptx-inline-editor').fill('R1.3 텍스트 상자');
    await page.getByTestId('pptx-inline-editor').press('Escape');

    // 컨텍스트 속성 패널 — 슬라이드 번호·선택 도형
    await page.getByTestId('context-inspector-toggle').click();
    await expect(page.getByTestId('context-slide')).toContainText('/ 6');
    await expect(page.getByTestId('context-shape-name')).toBeVisible();

    // 도구 막대 순서 이동 버튼 상태(첫 슬라이드에서 ↑ 비활성)
    await page.getByTestId('office-group-1').click();
    await expect(page.getByTestId('pptx-slide-up')).toBeDisabled();
    await expect(page.getByTestId('pptx-slide-down')).toBeEnabled();

    expect(errors).toEqual([]);
  });
});

test.describe('R1.3 Gate 1 — DOCX 페이지 시트·문단/표 도구', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('페이지 시트 비율·여백·문단 추가·표 행 추가·방향 전환', async ({ page }) => {
    const errors = await captureErrors(page);
    await page.goto('/');
    await openFixture(page, 'docx');
    await expect(page.getByTestId('docx-page-0')).toBeVisible();

    // 세로 A4 시트 (twips/15): 폭 794px, 최소 높이 1123px
    const portrait = await page.getByTestId('docx-page-0').evaluate((element) => ({
      width: element.style.width,
      minHeight: element.style.minHeight,
    }));
    await expect.poll(async () => (await page.getByTestId('docx-page-0').evaluate((el) => el.style.width))).toBe('794px');
    expect(portrait.minHeight).toBe('1123px');

    // 여백 프레임(패딩)이 0이 아니다
    const padding = await page.getByTestId('docx-margins-0').evaluate((element) => element.style.padding);
    expect(padding).not.toBe('0px 0px 0px 0px');
    expect(padding).not.toBe('');

    // 문단 선택 → 문단 추가·삭제 활성
    await page.getByTestId('docx-paragraph-0').click();
    await expect(page.getByTestId('docx-paragraph-delete')).toBeEnabled();
    const before = await page.getByTestId('docx-preview-note').innerText();
    await page.getByTestId('docx-paragraph-add').click();
    await expect(page.getByTestId('docx-preview-note')).not.toHaveText(before);
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 12개');

    // 표 셀 클릭 → 표 행 추가
    await page.getByTestId('docx-table-0').locator('td').first().click();
    await expect(page.getByTestId('docx-table-add-row')).toBeEnabled();
    const rowsBefore = await page.getByTestId('docx-table-0').locator('tr').count();
    await page.getByTestId('docx-table-add-row').click();
    await expect(page.getByTestId('docx-table-0').locator('tr')).toHaveCount(rowsBefore + 1);

    // 방향 전환 → 가로 시트 (1123×794)
    await page.getByTestId('docx-orientation-toggle').click();
    await expect.poll(async () => (await page.getByTestId('docx-page-0').evaluate((el) => el.style.width))).toBe('1123px');
    const landscape = await page.getByTestId('docx-page-0').evaluate((element) => element.style.minHeight);
    expect(landscape).toBe('794px');

    // 화면 맞춤에서도 가로 문서가 넘치지 않는다
    expect(await overflowPx(page)).toBe(0);
    expect(errors).toEqual([]);
  });
});

/* ── 3형식 × light/dark × 1440/390 — 넘침 0 · 콘솔 오류 0 · 스크린샷 ── */

const VIEWPORTS = [
  { name: 'desktop', width: 1440, height: 900 },
  { name: 'narrow', width: 390, height: 844 },
] as const;

for (const viewport of VIEWPORTS) {
  test.describe(`R1.3 Gate 1 — ${viewport.name} ${viewport.width}px`, () => {
    test.use({ viewport: { width: viewport.width, height: viewport.height } });

    for (const format of ['xlsx', 'pptx', 'docx'] as const) {
      for (const theme of ['light', 'dark'] as const) {
        test(`${format}-${viewport.name}-${theme}`, async ({ page }) => {
          const errors = await captureErrors(page);
          await page.goto('/');
          await setTheme(page, theme);
          await openFixture(page, format);

          expect(await overflowPx(page), '가로 넘침').toBe(0);
          const toolbarBox = await page.getByTestId('toolbar').boundingBox();
          expect(toolbarBox).not.toBeNull();
          expect(toolbarBox!.x + toolbarBox!.width).toBeLessThanOrEqual(viewport.width + 0.5);
          expect(await page.getByTestId('app-header').evaluate((el) => el.scrollWidth - el.clientWidth)).toBeLessThanOrEqual(1);

          if (format === 'pptx') {
            await expect(page.getByTestId('pptx-thumbnails')).toBeVisible();
            await expect(page.getByTestId('pptx-toolbar')).toBeVisible();
          }
          if (format === 'docx') {
            await expect(page.getByTestId('docx-page-0')).toBeVisible();
            await expect(page.getByTestId('docx-toolbar')).toBeVisible();
          }
          if (format === 'xlsx') {
            await expect(page.getByTestId('grid-scroll')).toBeVisible();
            await expect(page.getByTestId('sheet-grid')).toBeVisible();
          }

          if (SHOTS !== undefined) {
            mkdirSync(SHOTS, { recursive: true });
            await page.screenshot({
              path: join(SHOTS, `r13-b-${format}-${viewport.name}-${theme}.png`),
              fullPage: false,
            });
          }
          expect(errors).toEqual([]);
        });
      }
    }
  });
}
