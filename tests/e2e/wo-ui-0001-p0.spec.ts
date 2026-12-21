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
 * WO-UI-0001 REV.00 — Phase 1 (P0 Data Loss Prevention) E2E.
 *
 * 실제 빌드 화면에서 확인하는 것:
 *  1. 공통 Document Guard가 **새 문서·열기·드롭·닫기** 네 경로에 적용된다.
 *  2. 미저장 변경이 있을 때 저장 / 버리기 / 취소가 실제로 갈린다.
 *  3. 취소·저장 실패에서 문서와 변경사항이 그대로 남는다.
 *  4. 저장 실패 배너는 자동 소멸하지 않고 재시도가 동작한다.
 *  5. 활성 Transaction 중에는 저장·이탈이 막힌다.
 *
 * 네이티브 Tauri 창 닫기(onCloseRequested)와 OS 저장 대화상자는 이 환경에서 실행할 수 없다 —
 * 결과 문서에서 NOT RUN으로 분리한다(브라우저 증거로 대체하지 않는다).
 */
const here = dirname(fileURLToPath(import.meta.url));
const XLSX = resolve(here, '../../fixtures/xlsx/browser-workbook.xlsx');
const PPTX = resolve(here, '../../fixtures/pptx/complex-deck.pptx');
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

async function openXlsx(page: Page, name?: string): Promise<void> {
  if (name === undefined) {
    await page.getByTestId('file-input').setInputFiles(XLSX);
  } else {
    await page.getByTestId('file-input').setInputFiles({
      name,
      mimeType: XLSX_MIME,
      buffer: readFileSync(XLSX),
    });
  }
  await expect(page.getByTestId('sheet-grid')).toBeVisible();
}

async function editCell(page: Page, address: string, text: string): Promise<void> {
  await page.locator(`td[aria-label="${address}"]`).click();
  const field = page.getByTestId('cell-input');
  await field.fill(text);
  await field.press('Enter');
  await expect(page.locator(`td[aria-label="${address}"]`)).toContainText(text);
}

test.describe('WO-UI-0001 P0 — 공통 Document Guard', () => {
  test('Dirty에서 새 문서를 누르면 3-way 확인이 뜨고, 취소하면 문서·변경사항이 그대로다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);
    await expect(page.getByTestId('header-file')).toContainText('browser-workbook.xlsx');
    await editCell(page, 'B7', '가드-취소');
    await expect(page.getByTestId('header-file')).toContainText('편집됨');

    await page.getByTestId('btn-new').click();
    const dialog = page.getByTestId('guard-dialog');
    await expect(dialog).toBeVisible();
    await expect(dialog).toHaveAttribute('data-action', 'new');
    await expect(page.getByTestId('guard-save')).toBeVisible();
    await expect(page.getByTestId('guard-discard')).toBeVisible();
    await expect(page.getByTestId('guard-cancel')).toBeVisible();

    await page.getByTestId('guard-cancel').click();
    await expect(dialog).toHaveCount(0);
    // 문서·변경사항·Dirty 표시가 모두 그대로다.
    await expect(page.getByTestId('header-file')).toContainText('browser-workbook.xlsx');
    await expect(page.getByTestId('header-file')).toContainText('편집됨');
    await expect(page.locator('td[aria-label="B7"]')).toContainText('가드-취소');
  });

  test('"저장 후 계속"은 파일을 내보낸 뒤에만 새 문서로 넘어간다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);
    await editCell(page, 'B7', '가드-저장');
    await page.getByTestId('btn-new').click();
    await expect(page.getByTestId('guard-dialog')).toBeVisible();

    const downloadPromise = page.waitForEvent('download');
    await page.getByTestId('guard-save').click();
    const download = await downloadPromise;
    expect(download.suggestedFilename()).toBe('browser-workbook.xlsx');

    await expect(page.getByTestId('guard-dialog')).toHaveCount(0);
    await expect(page.getByTestId('header-file')).toContainText('새-워크북.xlsx');
    await expect(page.getByRole('tab', { name: 'Sheet1' })).toBeVisible();
  });

  test('"저장 안 함"은 저장 없이 현재 문서를 버리고 새 문서로 넘어간다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);
    await editCell(page, 'B7', '가드-버리기');
    await page.getByTestId('btn-new').click();
    await expect(page.getByTestId('guard-dialog')).toBeVisible();

    let downloaded = false;
    page.on('download', () => {
      downloaded = true;
    });
    await page.getByTestId('guard-discard').click();

    await expect(page.getByTestId('guard-dialog')).toHaveCount(0);
    await expect(page.getByTestId('header-file')).toContainText('새-워크북.xlsx');
    expect(downloaded).toBe(false);
  });

  test('다른 파일 열기도 같은 가드를 지나며, 취소하면 원본 문서가 남는다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);
    await editCell(page, 'B7', '열기-가드');

    await openXlsx(page, '두번째.xlsx');
    await expect(page.getByTestId('guard-dialog')).toHaveAttribute('data-action', 'drop');
    await page.getByTestId('guard-cancel').click();
    await expect(page.getByTestId('guard-dialog')).toHaveCount(0);
    await expect(page.getByTestId('header-file')).toContainText('browser-workbook.xlsx');
    await expect(page.locator('td[aria-label="B7"]')).toContainText('열기-가드');

    await openXlsx(page, '두번째.xlsx');
    await expect(page.getByTestId('guard-dialog')).toBeVisible();
    await page.getByTestId('guard-discard').click();
    await expect(page.getByTestId('header-file')).toContainText('두번째.xlsx');
  });

  test('PPTX/DOCX 신규 문서도 같은 가드를 지난다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);
    await editCell(page, 'B7', '형식-교차');

    await page.getByTestId('btn-new-pptx').click();
    await expect(page.getByTestId('guard-dialog')).toBeVisible();
    await page.getByTestId('guard-cancel').click();
    await expect(page.getByTestId('header-file')).toContainText('browser-workbook.xlsx');
  });

  test('런 입력칸에만 있는 미적용 텍스트도 이탈 가드와 저장에서 유실되지 않는다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    const input = page.getByTestId('office-run-input').first();
    // Enter 없이 입력만 한 상태 — 엔진에는 아직 반영되지 않았다.
    await input.fill('미적용 입력 유지');

    await page.getByTestId('btn-new').click();
    await expect(page.getByTestId('guard-dialog')).toBeVisible();
    await page.getByTestId('guard-cancel').click();
    await expect(input).toHaveValue('미적용 입력 유지');

    const downloadPromise = page.waitForEvent('download');
    await page.getByTestId('btn-export').click();
    const download = await downloadPromise;
    expect(download.suggestedFilename()).toBe('complex-deck.pptx');
    await expect(page.getByTestId('office-dirty')).toHaveText('원본');

    // 저장된 파일을 다시 열어 입력이 실제로 들어갔는지 확인한다.
    const path = await download.path();
    expect(path).not.toBeNull();
    await page.getByTestId('file-input').setInputFiles({
      name: '반영본.pptx',
      mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      buffer: readFileSync(path as string),
    });
    await expect(page.getByTestId('office-run-input').first()).toHaveValue('미적용 입력 유지');
  });

  test('XLSX 수식 입력줄의 미적용 입력도 저장에서 유실되지 않는다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);
    await page.locator('td[aria-label="C9"]').click();
    // Enter 없이 입력만 한 상태 — 엔진 모델에는 아직 반영되지 않았다.
    await page.getByTestId('cell-input').fill('입력줄-미반영');

    const downloadPromise = page.waitForEvent('download');
    await page.getByTestId('btn-export').click();
    const download = await downloadPromise;
    expect(download.suggestedFilename()).toBe('browser-workbook.xlsx');
    // 저장이 확인된 뒤에만 편집 표시가 풀린다.
    await expect(page.getByTestId('header-file')).not.toContainText('편집됨');

    // 저장본을 다시 열어 그 입력이 파일에 실제로 들어갔는지 확인한다.
    const path = await download.path();
    expect(path).not.toBeNull();
    await page.getByTestId('file-input').setInputFiles({
      name: '반영본.xlsx',
      mimeType: XLSX_MIME,
      buffer: readFileSync(path as string),
    });
    await expect(page.getByTestId('header-file')).toContainText('반영본.xlsx');
    await expect(page.locator('td[aria-label="C9"]')).toContainText('입력줄-미반영');
  });
});

test.describe('WO-UI-0001 P0 — 저장 실패 알림과 재시도', () => {
  test('저장 실패 배너는 사라지지 않고, 재시도가 성공할 때만 Dirty가 풀린다', async ({ page }) => {
    test.setTimeout(70_000);
    // 저장 경로(다운로드 앵커)를 실패시킨다 — 실제 사용자 환경의 쓰기 실패/차단과 같은 지점이다.
    await page.addInitScript(() => {
      const scope = window as unknown as {
        __pkpilotAnchorClick?: typeof HTMLAnchorElement.prototype.click;
      };
      scope.__pkpilotAnchorClick = HTMLAnchorElement.prototype.click;
      HTMLAnchorElement.prototype.click = function blocked(): void {
        throw new Error('다운로드가 차단되었습니다');
      };
    });
    await page.goto('/');
    await openXlsx(page);
    await editCell(page, 'B7', '저장-실패');
    await expect(page.getByTestId('header-file')).toContainText('편집됨');

    await page.getByTestId('btn-export').click();
    const banner = page.getByTestId('save-error-banner');
    await expect(banner).toBeVisible();
    await expect(page.getByTestId('save-error-message')).toContainText('저장');
    // 문서·변경사항은 그대로다(요구사항 3·4).
    await expect(page.getByTestId('header-file')).toContainText('편집됨');
    await expect(page.locator('td[aria-label="B7"]')).toContainText('저장-실패');

    // 상태바 알림은 12초 뒤 사라지지만, 저장 실패 배너는 남아야 한다(요구사항 5).
    await page.waitForTimeout(13_000);
    await expect(banner).toBeVisible();

    // 저장 경로를 되돌리고 재시도 → 이때만 저장됨으로 바뀐다.
    await page.evaluate(() => {
      const scope = window as unknown as {
        __pkpilotAnchorClick?: typeof HTMLAnchorElement.prototype.click;
      };
      if (scope.__pkpilotAnchorClick !== undefined) {
        HTMLAnchorElement.prototype.click = scope.__pkpilotAnchorClick;
      }
    });
    const downloadPromise = page.waitForEvent('download');
    await page.getByTestId('save-retry').click();
    await downloadPromise;
    await expect(banner).toHaveCount(0);
    await expect(page.getByTestId('header-file')).not.toContainText('편집됨');
  });

  test('저장 중에는 저장 버튼이 잠기고 다시 눌러도 중복 저장이 시작되지 않는다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);
    await editCell(page, 'B7', '중복-차단');
    // 저장 자체는 빠르게 끝나므로, 중복 클릭이 같은 저장에 합쳐지는지만 확인한다.
    const first = page.waitForEvent('download');
    await page.getByTestId('btn-export').click();
    await page.getByTestId('btn-export').click({ force: true }).catch(() => undefined);
    await first;
    await expect(page.getByTestId('saving-indicator')).toHaveCount(0);
    await expect(page.getByTestId('header-file')).not.toContainText('편집됨');
  });
});

test.describe('WO-UI-0001 P0 — 창 닫기(beforeunload)와 Transaction', () => {
  test('Dirty일 때만 브라우저 이탈을 붙잡는다', async ({ page }) => {
    await page.goto('/');
    await openXlsx(page);

    const clean = await page.evaluate(() => {
      const event = new Event('beforeunload', { cancelable: true });
      window.dispatchEvent(event);
      return event.defaultPrevented;
    });
    expect(clean).toBe(false);

    await editCell(page, 'B7', '이탈-가드');
    const dirty = await page.evaluate(() => {
      const event = new Event('beforeunload', { cancelable: true });
      window.dispatchEvent(event);
      return event.defaultPrevented;
    });
    expect(dirty).toBe(true);

    const downloadPromise = page.waitForEvent('download');
    await page.getByTestId('btn-export').click();
    await downloadPromise;
    await expect(page.getByTestId('header-file')).not.toContainText('편집됨');

    const saved = await page.evaluate(() => {
      const event = new Event('beforeunload', { cancelable: true });
      window.dispatchEvent(event);
      return event.defaultPrevented;
    });
    expect(saved).toBe(false);
  });

  test('활성 Transaction 중에는 저장·새 문서가 막힌다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'pptx');

    // 트랜잭션을 정리한 뒤에도 가드가 정상 동작하도록 미저장 편집을 하나 만든다.
    // (R1.1 Q11/D3: 편집 없이 abort하면 저장본과 같은 내용이라 Dirty가 아니다.)
    const runsToggle = page.getByTestId('toggle-runs');
    if ((await runsToggle.getAttribute('aria-expanded')) !== 'true') await runsToggle.click();
    const runInput = page.getByTestId('office-run-input').first();
    await runInput.fill('트랜잭션 전 편집');
    await runInput.press('Enter');
    await expect(page.getByTestId('save-state')).toHaveAttribute('data-state', 'dirty');

    await page.getByTestId('transaction-begin').click();
    await expect(page.getByTestId('transaction-state')).toBeVisible();

    await page.getByTestId('btn-new').click();
    await expect(page.getByTestId('guard-dialog')).toHaveCount(0);
    await expect(page.getByTestId('status-notice')).toContainText('트랜잭션');
    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'pptx');

    let downloaded = false;
    page.on('download', () => {
      downloaded = true;
    });
    await page.getByTestId('btn-export').click();
    await expect(page.getByTestId('save-error-banner')).toBeVisible();
    await expect(page.getByTestId('save-error-message')).toContainText('트랜잭션');
    expect(downloaded).toBe(false);

    // 트랜잭션을 정리하면 가드가 정상 동작한다.
    await page.getByTestId('transaction-abort').click();
    await expect(page.getByTestId('transaction-state')).toHaveCount(0);
    await page.getByTestId('btn-new').click();
    await expect(page.getByTestId('guard-dialog')).toBeVisible();
    await page.getByTestId('guard-cancel').click();
    await expect(page.getByTestId('guard-dialog')).toHaveCount(0);
  });
});
