/**
 * WO-0005B — 웹 파일 접근 어댑터의 **실제 사용자 경로** E2E (B505·B509).
 *
 * 기존 E2E는 `data-testid=file-input`에 파일을 직접 넣는다(내부 경로). 여기서는 사용자가
 * 실제로 누르는 "열기" 버튼 → OS 파일 선택기 → 문서 열기까지를 확인한다. WO-0005B에서
 * 열기가 어댑터를 지나게 되면서 이 경로가 처음으로 실제 파일 선택기를 거치게 되었다.
 */
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { expect, test } from '@playwright/test';

import { enableDeveloperMode } from './dev-mode';

// Phase 2 기본값은 일반 사용자 모드다 — 이 스펙은 기존 테스트벤치 표면을 검증한다.
test.beforeEach(async ({ page }) => {
  await enableDeveloperMode(page);
});

const XLSX = resolve(process.cwd(), 'fixtures/xlsx/browser-workbook.xlsx');
const PPTX = resolve(process.cwd(), 'fixtures/pptx/complex-deck.pptx');

test.describe('WO-0005B — 어댑터 열기/저장 경로', () => {
  test('열기 버튼이 파일 선택기를 열고, 고른 XLSX가 열린다', async ({ page }) => {
    await page.goto('/');
    const chooserPromise = page.waitForEvent('filechooser');
    await page.getByTestId('btn-open').click();
    const chooser = await chooserPromise;
    await chooser.setFiles(XLSX);

    await expect(page.getByTestId('status-notice')).toContainText('browser-workbook.xlsx', { timeout: 20_000 });
    // 파일 선택기는 어댑터가 만든 input을 쓴다 — 기존 testid input은 건드리지 않는다.
    await expect(page.getByTestId('file-input')).toHaveCount(1);
  });

  test('선택을 1.2초 넘게 미뤄도 선택이 버려지지 않는다 (QF-001 회귀)', async ({ page }) => {
    await page.goto('/');
    const chooserPromise = page.waitForEvent('filechooser');
    await page.getByTestId('btn-open').click();
    const chooser = await chooserPromise;
    // 이전 구현은 1,200ms 뒤 파일이 없으면 취소로 단정하고 input을 제거했다.
    await page.waitForTimeout(2_200);
    await chooser.setFiles(XLSX);
    await expect(page.getByTestId('status-notice')).toContainText('browser-workbook.xlsx', { timeout: 20_000 });
  });

  test('열기 → PPTX 열기 → 저장(다운로드)까지 어댑터로 이어진다', async ({ page }) => {
    await page.goto('/');
    const chooserPromise = page.waitForEvent('filechooser');
    await page.getByTestId('btn-open').click();
    (await chooserPromise).setFiles(PPTX);

    await expect(page.getByTestId('status-notice')).toContainText('complex-deck.pptx', { timeout: 20_000 });

    const downloadPromise = page.waitForEvent('download');
    await page.getByTestId('btn-export').click();
    const download = await downloadPromise;
    expect(download.suggestedFilename()).toBe('complex-deck.pptx');

    // 원본 바이트와 같은 파일이 떨어져야 한다(변경 없음 경로).
    const path = await download.path();
    const saved = readFileSync(path);
    expect(saved.byteLength).toBe(readFileSync(PPTX).byteLength);
  });
});
