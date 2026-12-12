import { expect, test } from '@playwright/test';

import { enableDeveloperMode } from './dev-mode';

// Phase 2 기본값은 일반 사용자 모드다 — 이 스펙은 기존 테스트벤치 표면을 검증한다.
test.beforeEach(async ({ page }) => {
  await enableDeveloperMode(page);
});

test.describe('워크벤치 스모크 (WO-0000B / B008)', () => {
  test.beforeEach(async ({ page }) => {
    await page.goto('/');
  });

  test('헤더·툴바·3단 패널·그리드가 렌더된다', async ({ page }) => {
    await expect(page).toHaveTitle(/Office Standalone/);
    await expect(page.getByTestId('app-header')).toBeVisible();
    await expect(page.getByRole('heading', { name: 'Office Standalone' })).toBeVisible();
    await expect(page.getByTestId('toolbar')).toBeVisible();
    await expect(page.getByTestId('pane-explorer')).toBeVisible();
    await expect(page.getByTestId('pane-preview')).toBeVisible();
    await expect(page.getByTestId('pane-inspector')).toBeVisible();
    await expect(page.getByTestId('status-bar')).toBeVisible();
    await expect(page.getByTestId('sheet-grid')).toBeVisible();

    // 작업 영역에 Hero(대형 마케팅 블록)가 없어야 한다.
    await expect(page.locator('.hero')).toHaveCount(0);
  });

  test('시트 탭 4개를 오가며 내용이 바뀐다', async ({ page }) => {
    const tabs = page.getByRole('tab');
    await expect(tabs).toHaveCount(4);
    await expect(page.getByRole('tab', { name: '매출 요약' })).toHaveAttribute('aria-selected', 'true');
    await expect(page.getByTestId('sheet-grid')).toContainText('연간 합계');

    await page.getByRole('tab', { name: '일정' }).click();
    await expect(page.getByTestId('sheet-grid')).toContainText('B004 XLSX OSS PoC');
    await expect(page.getByTestId('status-bar')).toContainText('시트 3/4');
  });

  test('셀 선택이 검사기에 반영되고 수식이 보인다', async ({ page }) => {
    const cell = page.locator('td[aria-label="F2"]');
    await cell.click();
    await expect(page.getByTestId('inspector-address')).toContainText('F2');
    await expect(page.getByTestId('inspector-formula')).toContainText('SUM(B2:E2)');
    await expect(page.getByTestId('inspector-value')).toContainText('55,470,000');

    // 키보드 이동
    await page.locator('.sheet__scroll').focus();
    await page.keyboard.press('ArrowDown');
    await expect(page.getByTestId('status-bar')).toContainText('F3');
  });

  test('테마 토글이 유지된다', async ({ page }) => {
    const html = page.locator('html');
    await expect(html).toHaveAttribute('data-theme', 'light');
    await page.getByTestId('theme-toggle').click();
    await expect(html).toHaveAttribute('data-theme', 'dark');

    await page.reload();
    await expect(page.locator('html')).toHaveAttribute('data-theme', 'dark');
  });

  test('확대/축소와 CSV 내보내기가 동작한다', async ({ page }) => {
    await expect(page.getByTestId('zoom-level')).toHaveText('100%');
    await page.getByRole('button', { name: '확대' }).click();
    await expect(page.getByTestId('zoom-level')).toHaveText('120%');

    const downloadPromise = page.waitForEvent('download');
    await page.getByTestId('export-csv').click();
    const download = await downloadPromise;
    expect(download.suggestedFilename()).toBe('매출 요약.csv');
  });

  test('좁은 화면에서는 탐색기·검사기가 드로어로 열린다', async ({ page }) => {
    await page.setViewportSize({ width: 430, height: 900 });
    await expect(page.getByTestId('pane-preview')).toBeVisible();
    await expect(page.getByTestId('pane-explorer')).toBeHidden();

    // WO-0003B — 드로어 전환: 미리보기를 위에 두고 선택 패널만 겹쳐 연다.
    await page.getByTestId('pane-switch-explorer').click();
    await expect(page.getByTestId('pane-explorer')).toBeVisible();
    await expect(page.getByTestId('pane-preview')).toBeVisible();
    await expect(page.getByTestId('drawer-backdrop')).toBeVisible();

    await page.getByTestId('drawer-backdrop').click({ position: { x: 410, y: 300 } });
    await expect(page.getByTestId('pane-explorer')).toBeHidden();

    await page.getByTestId('pane-switch-inspector').click();
    await expect(page.getByTestId('pane-inspector')).toBeVisible();
    await expect(page.getByTestId('drawer-backdrop')).toBeVisible();
  });
});
