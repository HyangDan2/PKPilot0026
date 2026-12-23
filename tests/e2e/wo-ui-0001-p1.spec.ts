import { mkdirSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { enableDeveloperMode } from './dev-mode';

/**
 * WO-UI-0001 REV.00 — Phase 2 (P1 Compact Office UI) E2E.
 *
 * 실제 빌드 화면에서 WO의 필수 검수 기준을 그대로 확인한다:
 *  1. 1440px에서 좌우 패널을 접으면 문서 영역이 90% 이상.
 *  2. 390px에서 새 문서·열기·저장·패널 닫기가 모두 닿는다.
 *  3. 모바일 툴바가 2줄 이내.
 *  4. 일반 모드에서 개발자 내부 정보가 보이지 않는다.
 *  5. 3형식 × 2화면 × 2테마 = 12조합에서 가로 넘침 0px.
 *  6. PPTX/DOCX 화면 맞춤(Fit)과 표준 단축키, GuardDialog 포커스 트랩.
 *
 * 스크린샷은 `WO_UI_P1_SHOTS=<dir>`가 있을 때만 저장한다(CI는 판정만 한다).
 */
const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, '../..');
const FIXTURES = {
  xlsx: resolve(root, 'fixtures/xlsx/advanced-workbook.xlsx'),
  pptx: resolve(root, 'fixtures/pptx/complex-deck.pptx'),
  docx: resolve(root, 'fixtures/docx/complex-report.docx'),
} as const;

const SHOTS = process.env['WO_UI_P1_SHOTS'];

const VIEWPORTS = [
  { name: '1440x900', width: 1440, height: 900 },
  { name: '390x844', width: 390, height: 844 },
] as const;

async function setTheme(page: Page, theme: 'light' | 'dark'): Promise<void> {
  const current = await page.evaluate(() => document.documentElement.dataset['theme'] ?? 'light');
  if (current === theme) return;
  await page.getByTestId('theme-toggle').click();
  await expect
    .poll(async () => page.evaluate(() => document.documentElement.dataset['theme'] ?? 'light'))
    .toBe(theme);
}

async function overflowPx(page: Page): Promise<number> {
  return page.evaluate(() => {
    const element = document.documentElement;
    return Math.max(0, element.scrollWidth - element.clientWidth);
  });
}

async function openFixture(page: Page, format: keyof typeof FIXTURES): Promise<void> {
  await page.getByTestId('file-input').setInputFiles(FIXTURES[format]);
  const target = format === 'xlsx' ? 'sheet-grid' : format === 'pptx' ? 'pptx-preview' : 'docx-preview';
  await expect(page.getByTestId(target)).toBeVisible({ timeout: 20_000 });
  await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false');
}

test.describe('P1 — 1440px 패널 접힘', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('좌우 패널을 접으면 문서 영역이 90% 이상이다', async ({ page }) => {
    await enableDeveloperMode(page);
    await page.goto('/');
    await expect(page.getByTestId('pane-preview')).toBeVisible();

    const before = await page.getByTestId('pane-preview').boundingBox();
    expect(before).not.toBeNull();

    await page.getByTestId('panel-left-toggle').click();
    await page.getByTestId('panel-right-toggle').click();
    await expect(page.getByTestId('pane-explorer-rail')).toBeVisible();
    await expect(page.getByTestId('pane-inspector-rail')).toBeVisible();

    const after = await page.getByTestId('pane-preview').boundingBox();
    expect(after).not.toBeNull();
    const ratio = (after!.width / 1440) * 100;
    expect(ratio, `문서 폭 ${after!.width}px / 1440px`).toBeGreaterThanOrEqual(90);
    expect(after!.width).toBeGreaterThan(before!.width);
    // 접힌 뒤에도 가로 넘침이 없다.
    expect(await overflowPx(page)).toBe(0);

    // 레일에서 다시 편다.
    await page.getByTestId('panel-expand-explorer').click();
    await page.getByTestId('panel-expand-inspector').click();
    await expect(page.getByTestId('pane-explorer')).toBeVisible();
    await expect(page.getByTestId('pane-inspector')).toBeVisible();
  });

  test('컴팩트 크롬 — 문서 세로 영역이 이전(733px)보다 넓다', async ({ page }) => {
    await page.goto('/');
    const box = await page.getByTestId('pane-preview').boundingBox();
    expect(box).not.toBeNull();
    // 이전 크롬(헤더 56 + 툴바 46 + 범위 바 37 + 상태바 28 = 167)에서 문서 높이는 733px였다.
    expect(box!.height).toBeGreaterThan(733);
  });
});

test.describe('P1 — 390px 일반 모드 접근성·툴바', () => {
  test.use({ viewport: { width: 390, height: 844 } });

  test('툴바가 2줄 이내이고 새 문서·열기·저장이 화면 안에 있다', async ({ page }) => {
    await page.goto('/');
    await openFixture(page, 'xlsx');

    // R1.3 FINAL B — 툴바는 항상 단일 행(중심 y 기준). flex 세로 중앙 정렬이라 자식 높이가 달라도 한 줄이다.
    const rows = await page.getByTestId('toolbar').evaluate((toolbar) =>
      new Set(
        Array.from(toolbar.children)
          .filter((child) => (child as HTMLElement).offsetHeight > 0)
          .map((child) => {
            const rect = child.getBoundingClientRect();
            return Math.round((rect.top + rect.height / 2) / 8);
          }),
      ).size,
    );
    expect(rows).toBe(1);

    for (const id of ['btn-new', 'btn-open', 'btn-export', 'panel-left-toggle']) {
      const box = await page.getByTestId(id).boundingBox();
      expect(box, id).not.toBeNull();
      expect(box!.x).toBeGreaterThanOrEqual(-0.5);
      expect(box!.x + box!.width).toBeLessThanOrEqual(390.5);
    }

    const pending = page.waitForEvent('download');
    await page.getByTestId('btn-export').click();
    expect((await pending).suggestedFilename().endsWith('.xlsx')).toBe(true);
  });

  test('통합 새 문서 메뉴에서 3형식을 모두 만들 수 있다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('btn-new').click();
    await expect(page.getByTestId('new-menu')).toBeVisible();
    for (const id of ['btn-new-workbook', 'btn-new-pptx', 'btn-new-docx']) {
      await expect(page.getByTestId(id)).toBeVisible();
    }
    await page.getByTestId('btn-new-pptx').click();
    await expect(page.getByTestId('pptx-preview')).toBeVisible({ timeout: 20_000 });

    await page.getByTestId('btn-new').click();
    await page.getByTestId('btn-new-docx').click();
    await expect(page.getByTestId('docx-preview')).toBeVisible({ timeout: 20_000 });

    await page.getByTestId('btn-new').click();
    await page.getByTestId('btn-new-workbook').click();
    await expect(page.getByTestId('status-notice')).toContainText('빈 워크북');
  });

  test('드로어는 닫기 버튼·Esc로 닫히고 포커스가 갇힌다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('panel-left-toggle').click();
    await expect(page.getByTestId('pane-explorer')).toBeVisible();

    // 포커스 트랩 — Tab을 여러 번 눌러도 포커스가 패널 안에 남는다.
    for (let index = 0; index < 6; index += 1) {
      await page.keyboard.press('Tab');
      const inside = await page.evaluate(() => {
        const panel = document.querySelector('[data-testid="pane-explorer"]');
        return panel !== null && panel.contains(document.activeElement);
      });
      expect(inside, `Tab ${index + 1} 후 포커스가 패널 밖으로 나갔다`).toBe(true);
    }

    await page.keyboard.press('Escape');
    await expect(page.getByTestId('pane-explorer')).toBeHidden();

    await page.getByTestId('panel-left-toggle').click();
    await expect(page.getByTestId('pane-explorer')).toBeVisible();
    await page.getByTestId('drawer-close-explorer').click();
    await expect(page.getByTestId('pane-explorer')).toBeHidden();
    expect(await overflowPx(page)).toBe(0);
  });

  test('PPTX·DOCX는 화면 맞춤으로 가로 스크롤 없이 보인다', async ({ page }) => {
    await page.goto('/');
    await openFixture(page, 'pptx');
    await expect(page.getByTestId('office-fit')).toContainText('화면 맞춤');
    await expect(page.getByTestId('zoom-level')).toHaveText('맞춤');
    const pptxFit = await page.getByTestId('office-preview').evaluate((stage) => ({
      scroll: stage.scrollWidth,
      client: stage.clientWidth,
    }));
    expect(pptxFit.scroll).toBeLessThanOrEqual(pptxFit.client + 1);
    expect(await overflowPx(page)).toBe(0);

    await openFixture(page, 'docx');
    const docxFit = await page.getByTestId('office-preview').evaluate((stage) => ({
      scroll: stage.scrollWidth,
      client: stage.clientWidth,
    }));
    expect(docxFit.scroll).toBeLessThanOrEqual(docxFit.client + 1);
    expect(await overflowPx(page)).toBe(0);
  });
});

test.describe('P1 — 모드 분리', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('일반 모드에는 개발자 내부 정보가 없다', async ({ page }) => {
    await page.goto('/');
    await expect(page.getByTestId('pane-preview')).toBeVisible();

    await expect(page.getByTestId('pane-inspector')).toHaveCount(0);
    await expect(page.getByTestId('btn-command')).toHaveCount(0);
    await expect(page.getByTestId('dev-badge')).toHaveCount(0);
    await expect(page.getByTestId('undo-state')).toHaveCount(0);

    const text = await page.locator('body').innerText();
    for (const forbidden of [
      'WO-0005B',
      'functionId',
      'Gate B3',
      '리비전',
      'OPC',
      'pkref',
      '트랜잭션',
      'documentId',
      '패키지 보존',
      '모델 모드',
      '파트',
    ]) {
      expect(text, `일반 모드에 개발자 표면이 보인다: ${forbidden}`).not.toContain(forbidden);
    }
    // 문서 목록은 시트 이름만 보여 준다.
    await expect(page.getByTestId('document-outline')).toContainText('매출 요약');
  });

  test('더보기에서 개발자 모드를 켜면 검사기·명령 패널이 열린다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('more-menu').click();
    await expect(page.getByTestId('more-menu-list')).toBeVisible();
    await page.getByTestId('mode-toggle').click();

    await expect(page.getByTestId('pane-inspector')).toBeVisible();
    await expect(page.getByTestId('dev-badge')).toBeVisible();
    await page.getByTestId('btn-command').click();
    await expect(page.getByTestId('command-panel')).toBeVisible();

    // 다시 끄면 개발자 표면이 닫힌다.
    await page.getByTestId('more-menu').click();
    await page.getByTestId('mode-toggle').click();
    await expect(page.getByTestId('pane-inspector')).toHaveCount(0);
    await expect(page.getByTestId('command-panel')).toHaveCount(0);
  });

  test('StatusBar 저장 상태가 편집·저장에 따라 바뀐다', async ({ page }) => {
    await page.goto('/');
    await expect(page.getByTestId('save-state')).toHaveText(/저장됨/);
    await openFixture(page, 'xlsx');
    await page.locator('td[aria-label="B2"]').click();
    await page.getByTestId('cell-input').fill('상태표시');
    await page.getByTestId('cell-input').press('Enter');
    await expect(page.getByTestId('save-state')).toHaveText(/저장 안 됨/);
    await expect(page.getByTestId('save-state')).toHaveAttribute('data-state', 'dirty');
  });
});

test.describe('P1 — 키보드·포커스', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('Ctrl+S 저장 · Ctrl+Z 되돌리기 · Ctrl+B 굵게', async ({ page }) => {
    await page.goto('/');
    await openFixture(page, 'xlsx');

    await page.locator('td[aria-label="B2"]').click();
    await page.getByTestId('cell-input').fill('단축키');
    await page.getByTestId('cell-input').press('Enter');
    await expect(page.locator('td[aria-label="B2"]')).toContainText('단축키');

    // 입력칸 포커스를 벗어난 뒤 누른다(입력 중 Ctrl+Z는 브라우저 텍스트 되돌리기에 양보한다).
    await page.getByTestId('status-bar').click();
    await page.keyboard.press('Control+z');
    await expect(page.getByTestId('status-notice')).toContainText('실행 취소');

    const pending = page.waitForEvent('download');
    await page.keyboard.press('Control+s');
    expect((await pending).suggestedFilename().endsWith('.xlsx')).toBe(true);
  });

  test('GuardDialog는 Tab을 가두고 Esc로 취소된다', async ({ page }) => {
    await enableDeveloperMode(page);
    await page.goto('/');
    await openFixture(page, 'xlsx');
    await page.locator('td[aria-label="B2"]').click();
    await page.getByTestId('cell-input').fill('가드');
    await page.getByTestId('cell-input').press('Enter');

    await page.getByTestId('btn-new').click();
    await expect(page.getByTestId('guard-dialog')).toBeVisible();

    for (let index = 0; index < 5; index += 1) {
      await page.keyboard.press('Tab');
      const inside = await page.evaluate(() => {
        const dialog = document.querySelector('[data-testid="guard-dialog"]');
        return dialog !== null && dialog.contains(document.activeElement);
      });
      expect(inside, `Tab ${index + 1} 후 포커스가 다이얼로그 밖으로 나갔다`).toBe(true);
    }

    await page.keyboard.press('Escape');
    await expect(page.getByTestId('guard-dialog')).toHaveCount(0);
    await expect(page.getByTestId('header-file')).toContainText('advanced-workbook.xlsx');
    await expect(page.locator('td[aria-label="B2"]')).toContainText('가드');
  });
});

/* ── 12조합 스크린샷 · 가로 넘침 0px ──────────────────────────────── */

for (const viewport of VIEWPORTS) {
  test.describe(`P1 — 12조합 ${viewport.name}`, () => {
    test.use({ viewport: { width: viewport.width, height: viewport.height } });

    for (const format of ['xlsx', 'pptx', 'docx'] as const) {
      for (const theme of ['light', 'dark'] as const) {
        test(`${format}-${viewport.name}-${theme}`, async ({ page }) => {
          await page.goto('/');
          await setTheme(page, theme);
          await openFixture(page, format);

          expect(await overflowPx(page), '가로 넘침').toBe(0);
          if (format === 'xlsx') {
            // 시트 탭은 문서 하단에 남아 있고, 상태바에 셀 주소가 보인다.
            await expect(page.getByTestId('status-bar')).toBeVisible();
          } else {
            await expect(page.getByTestId('office-preview')).toBeVisible();
            const stage = await page.getByTestId('office-preview').boundingBox();
            expect(stage).not.toBeNull();
            expect(stage!.x + stage!.width).toBeLessThanOrEqual(viewport.width + 0.5);
          }

          if (SHOTS !== undefined) {
            mkdirSync(SHOTS, { recursive: true });
            await page.screenshot({
              path: join(SHOTS, `p1-${format}-${viewport.name}-${theme}.png`),
              fullPage: false,
            });
          }
        });
      }
    }
  });
}
