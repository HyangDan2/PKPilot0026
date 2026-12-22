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
 * B407 — 데스크톱(1440×900)·모바일(390×844) × 라이트/다크 전 조합.
 *
 * 판정: `documentElement.scrollWidth <= clientWidth`(가로 넘침 0px)와
 * 주요 패널이 화면 안에 있는지(`getBoundingClientRect()`), 그리고 모바일에서도
 * 열기·편집·명령 패널·내보내기 흐름이 성립하는지.
 */
const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, '../..');
const ADVANCED = resolve(root, 'fixtures/xlsx/advanced-workbook.xlsx');
const PPTX = resolve(root, 'fixtures/pptx/complex-deck.pptx');
const DOCX = resolve(root, 'fixtures/docx/complex-report.docx');
const LARGE = resolve(root, 'fixtures/xlsx/golden/14-large-2000.xlsx');

interface OverflowReport {
  readonly scrollWidth: number;
  readonly clientWidth: number;
  readonly overflowPx: number;
  readonly offenders: { selector: string; right: number }[];
}

async function measureOverflow(page: Page): Promise<OverflowReport> {
  return page.evaluate(() => {
    const documentElement = document.documentElement;
    const overflowPx = Math.max(0, documentElement.scrollWidth - documentElement.clientWidth);
    const width = window.innerWidth;
    const offenders: { selector: string; right: number }[] = [];
    const clippedByAncestor = (element: HTMLElement): boolean => {
      let parent = element.parentElement;
      while (parent !== null && parent !== document.body) {
        const style = getComputedStyle(parent);
        if (style.overflowX === 'auto' || style.overflowX === 'scroll' || style.overflowX === 'hidden' || style.overflowX === 'clip') {
          return true;
        }
        parent = parent.parentElement;
      }
      return false;
    };
    if (overflowPx > 0) {
      for (const element of Array.from(document.querySelectorAll<HTMLElement>('body *'))) {
        const rect = element.getBoundingClientRect();
        if (rect.width === 0 || rect.height === 0) continue;
        if (clippedByAncestor(element)) continue;
        if (rect.right > width + 0.5 && getComputedStyle(element).position !== 'fixed') {
          offenders.push({
            selector: `${element.tagName.toLowerCase()}${element.className === '' ? '' : `.${String(element.className).split(' ').slice(0, 2).join('.')}`}`,
            right: Number(rect.right.toFixed(1)),
          });
        }
        if (offenders.length >= 8) break;
      }
    }
    return {
      scrollWidth: documentElement.scrollWidth,
      clientWidth: documentElement.clientWidth,
      overflowPx,
      offenders,
    };
  });
}

async function setTheme(page: Page, theme: 'light' | 'dark'): Promise<void> {
  const current = await page.evaluate(() => document.documentElement.dataset['theme'] ?? 'light');
  if (current !== theme) {
    await page.getByTestId('theme-toggle').click();
    await expect
      .poll(async () => page.evaluate(() => document.documentElement.dataset['theme'] ?? 'light'))
      .toBe(theme);
  }
}

// R1.2 B-2 — 모바일부터 와이드 데스크톱까지 주요 뷰포트에서 가로 넘침 0px·패널 배치를 검증한다.
const VIEWPORTS = [
  { name: 'mobile-360x740', width: 360, height: 740 },
  { name: 'mobile-390x844', width: 390, height: 844 },
  { name: 'tablet-768x1024', width: 768, height: 1024 },
  { name: 'laptop-1024x768', width: 1024, height: 768 },
  { name: 'desktop-1440x900', width: 1440, height: 900 },
  { name: 'wide-1920x1080', width: 1920, height: 1080 },
] as const;

for (const viewport of VIEWPORTS) {
  test.describe(`B407 — ${viewport.name}`, () => {
    test.use({ viewport: { width: viewport.width, height: viewport.height } });

    for (const theme of ['light', 'dark'] as const) {
      test(`${theme} — 빈 화면·XLSX·PPTX·DOCX에서 가로 넘침 0px`, async ({ page }) => {
        await page.goto('/');
        await setTheme(page, theme);
        await expect(page.getByTestId('workbench-layout')).toBeVisible();

        const empty = await measureOverflow(page);
        expect(empty.overflowPx, `빈 화면 넘침: ${JSON.stringify(empty.offenders)}`).toBe(0);

        await page.getByTestId('file-input').setInputFiles(ADVANCED);
        await expect(page.getByTestId('sheet-grid')).toBeVisible();
        const xlsx = await measureOverflow(page);
        expect(xlsx.overflowPx, `XLSX 넘침: ${JSON.stringify(xlsx.offenders)}`).toBe(0);

        await page.getByTestId('file-input').setInputFiles(PPTX);
        await expect(page.getByTestId('pptx-preview')).toBeVisible();
        const pptx = await measureOverflow(page);
        expect(pptx.overflowPx, `PPTX 넘침: ${JSON.stringify(pptx.offenders)}`).toBe(0);

        await page.getByTestId('file-input').setInputFiles(DOCX);
        await expect(page.getByTestId('docx-preview')).toBeVisible();
        const docx = await measureOverflow(page);
        expect(docx.overflowPx, `DOCX 넘침: ${JSON.stringify(docx.offenders)}`).toBe(0);
      });
    }

    test('주요 흐름: 열기 → 셀 편집 → 명령 패널 → 내보내기', async ({ page }) => {
      await page.goto('/');
      await page.getByTestId('file-input').setInputFiles(LARGE);
      await expect(page.getByTestId('sheet-grid')).toBeVisible();
      await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false');

      await page.locator('td[aria-label="B2"]').click();
      await page.getByTestId('cell-input').fill('모바일 편집');
      await page.getByTestId('cell-input').press('Enter');
      await expect(page.locator('td[aria-label="B2"]')).toContainText('모바일 편집');

      const pending = page.waitForEvent('download');
      await page.getByTestId('btn-export').click();
      const download = await pending;
      expect(download.suggestedFilename().endsWith('.xlsx')).toBe(true);
      await expect(page.getByTestId('export-verified')).toContainText('통과');

      await page.getByTestId('btn-command').click();
      await expect(page.getByTestId('command-panel')).toBeVisible();
      const panel = await measureOverflow(page);
      expect(panel.overflowPx, `명령 패널 넘침: ${JSON.stringify(panel.offenders)}`).toBe(0);
    });

    test('툴바·상태바·탐색기가 뷰포트 안에 있다', async ({ page }) => {
      await page.goto('/');
      const ids = ['toolbar', 'app-header', 'status-bar'];
      if (viewport.width <= 860) {
        // 모바일은 패널을 하나씩 보여 준다 — 탐색기를 선택해 확인한다.
        await page.getByTestId('pane-switch-explorer').click();
        ids.push('pane-explorer');
      } else {
        ids.push('pane-explorer');
      }
      for (const id of ids) {
        const box = await page.getByTestId(id).boundingBox();
        expect(box, id).not.toBeNull();
        expect(box!.x).toBeGreaterThanOrEqual(-0.5);
        expect(box!.x + box!.width).toBeLessThanOrEqual(viewport.width + 0.5);
        expect(box!.y).toBeLessThanOrEqual(viewport.height);
      }
      // 탐색기를 연 상태에서도 문서(root) 가로 넘침이 0px 여야 한다(드로어 포함).
      const openExplorer = await measureOverflow(page);
      expect(openExplorer.overflowPx, `탐색기 열기 넘침: ${JSON.stringify(openExplorer.offenders)}`).toBe(0);
      if (viewport.width <= 860) {
        // 드로어가 열려 있으면 뒤쪽 패널 전환 버튼이 가려진다 — 드로어 오른쪽 빈 백드롭을 눌러 닫고 검사기를 연다.
        // (백드롭의 정중앙은 드로어 아래에 가려진다 — 뷰포트 오른쪽 끝을 누른다.)
        await page.getByTestId('drawer-backdrop').click({ position: { x: viewport.width - 12, y: Math.round(viewport.height / 2) } });
        await expect(page.getByTestId('pane-explorer')).toBeHidden();
        await page.getByTestId('pane-switch-inspector').click();
        await expect(page.getByTestId('pane-inspector')).toBeVisible();
        const openInspector = await measureOverflow(page);
        expect(openInspector.overflowPx, `검사기 열기 넘침: ${JSON.stringify(openInspector.offenders)}`).toBe(0);
      }
    });
  });
}
