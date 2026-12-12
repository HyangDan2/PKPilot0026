import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Download, Page } from '@playwright/test';

import { enableDeveloperMode } from './dev-mode';

// Phase 2 기본값은 일반 사용자 모드다 — 이 스펙은 기존 테스트벤치 표면을 검증한다.
test.beforeEach(async ({ page }) => {
  await enableDeveloperMode(page);
});

/**
 * WO-0001B — PPTX·DOCX 엔진 연동 (B108).
 *
 * Pickle A의 엔진을 워크벤치에 실제로 배선했는지 확인한다:
 * 열기 → 인벤토리 → 텍스트 런 편집 → 저장 → 재개방, 그리고 "변경 없으면 원본 바이트 그대로".
 */
const here = dirname(fileURLToPath(import.meta.url));
const PPTX = resolve(here, '../../fixtures/pptx/base-deck.pptx');
const DOCX = resolve(here, '../../fixtures/docx/base-report.docx');

const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

function sha256(bytes: Buffer): string {
  return createHash('sha256').update(bytes).digest('hex');
}

async function download(page: Page, trigger: () => Promise<void>): Promise<{ name: string; bytes: Buffer }> {
  const pending = page.waitForEvent('download');
  await trigger();
  const result: Download = await pending;
  const path = await result.path();
  if (path === null) throw new Error('다운로드 경로를 얻지 못했습니다.');
  return { name: result.suggestedFilename(), bytes: readFileSync(path) };
}

test.describe('B108 — PPTX·DOCX 엔진 연동', () => {
  test('PPTX를 열어 슬라이드·런·패키지 검증을 보여준다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);

    await expect(page.getByTestId('pane-preview')).toBeVisible();
    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'pptx');
    await expect(page.getByTestId('office-group-1')).toBeVisible();
    await expect(page.getByTestId('office-group-5')).toBeVisible();
    await expect(page.getByTestId('office-validation')).toContainText('구조 정상');
    await expect(page.getByTestId('office-document-id')).toContainText('doc:');
    await expect(page.getByTestId('office-revision')).toContainText('sha256:');
    await expect(page.getByTestId('office-run-input').first()).toHaveValue('Office Standalone');
  });

  test('런 텍스트를 편집하고 저장한 뒤 재개방에서 반영된다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    await expect(page.getByTestId('office-runs')).toBeVisible();

    const input = page.getByTestId('office-run-input').first();
    await input.fill('WO-0001B 편집 확인');
    await input.press('Enter');
    await expect(page.getByTestId('status-notice')).toContainText('파트 갱신');
    await expect(page.getByTestId('office-dirty')).toHaveText('편집됨');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    expect(saved.name).toBe('base-deck.pptx');
    expect(saved.bytes.subarray(0, 4).toString('hex')).toBe('504b0304');

    await page.getByTestId('file-input').setInputFiles({ name: 'reopened.pptx', mimeType: PPTX_MIME, buffer: saved.bytes });
    await expect(page.getByTestId('office-run-input').first()).toHaveValue('WO-0001B 편집 확인');
    // 다른 슬라이드는 원본 텍스트가 살아 있다(바이트 보존).
    await page.getByTestId('office-group-2').click();
    await expect(page.getByTestId('office-run-input').first()).not.toHaveValue('WO-0001B 편집 확인');
  });

  test('변경 없이 저장하면 원본 바이트와 완전히 같다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    await expect(page.getByTestId('pane-preview')).toBeVisible();

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    expect(sha256(saved.bytes)).toBe(sha256(readFileSync(PPTX)));
    await expect(page.getByTestId('status-notice')).toContainText('원본 바이트');
  });

  test('새 PPTX를 만들어 열고 저장한다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('btn-new-pptx').click();
    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'pptx');
    await expect(page.getByTestId('office-group-2')).toBeVisible();
    await page.getByTestId('office-group-2').click();
    await expect(page.getByTestId('office-run-input').nth(1)).toHaveValue('첫 번째 항목');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    expect(saved.name).toBe('새-프레젠테이션.pptx');
    expect(saved.bytes.byteLength).toBeGreaterThan(10_000);
  });

  test('DOCX도 열고 런을 편집해 저장한다', async ({ page }) => {
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(DOCX);
    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'docx');
    await expect(page.getByTestId('office-run-input').nth(1)).toHaveValue('This paragraph mixes ');

    const input = page.getByTestId('office-run-input').nth(1);
    const original = await input.inputValue();
    await input.fill(`${original} (B108)`);
    await input.press('Enter');
    await expect(page.getByTestId('status-notice')).toContainText('파트 갱신');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    expect(saved.name).toBe('base-report.docx');
    await page.getByTestId('file-input').setInputFiles({ name: 'reopened.docx', mimeType: DOCX_MIME, buffer: saved.bytes });
    await expect(page.getByTestId('office-run-input').nth(1)).toHaveValue('This paragraph mixes  (B108)');
  });

  test('PPTX 처리 중에도 외부 요청이 없다', async ({ page }) => {
    const requests: string[] = [];
    page.on('request', (request) => requests.push(`${request.method()} ${request.url()}`));
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);
    await expect(page.getByTestId('pane-preview')).toBeVisible();
    await download(page, () => page.getByTestId('btn-export').click());

    for (const entry of requests) {
      expect(entry.startsWith('GET http://127.0.0.1:4173/') || entry.startsWith('HEAD http://127.0.0.1:4173/')).toBe(true);
    }
  });
});
