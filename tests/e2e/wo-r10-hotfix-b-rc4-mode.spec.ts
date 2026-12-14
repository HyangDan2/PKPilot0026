import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { enableDeveloperMode } from './dev-mode';

/**
 * WO-R10-HOTFIX-B-RC4-MODE — F3 재검증(개발자 모드 → 일반 모드 전환) 실제 화면 검증.
 *
 * F3 1차 교정은 일반 모드에서 트랜잭션 제어 UI를 숨겼지만, **개발자 모드에서 연 트랜잭션을
 * 남긴 채** 일반 모드로 내려가면 제어가 사라진 상태로 저장이 Guard에 막히고 상태바에 내부
 * 트랜잭션 ID가 남았다(PO 보고). 이 스펙은 두 형식(PPTX·DOCX)에서:
 *
 *  1. 편집 중 DEV → STANDARD 전환이 **암묵적 커밋/폐기 없이** 명시적 종료(반영/되돌리기)를
 *     먼저 요구하는지(전환 다이얼로그 · 개발자 모드 유지 · 전환하지 않음 경로),
 *  2. 반영(커밋) 뒤 일반 모드에서 저장 → 재개방에 편집이 남는지,
 *  3. 되돌리기(취소) 뒤 일반 모드에서 저장 → 재개방에 편집이 사라졌는지,
 *  4. 전환 뒤 일반 모드 화면·상태바에 내부 트랜잭션 ID(`tx:<12hex>:<n>`)가 없는지
 *
 * 를 실제 클릭·입력으로 확인한다. 네이티브 창/대화상자(Windows·macOS 실기)는 이 환경에
 * WebView가 없어 NOT RUN이다.
 */
const here = dirname(fileURLToPath(import.meta.url));
const PPTX = resolve(here, '../../fixtures/pptx/complex-deck.pptx');
const DOCX = resolve(here, '../../fixtures/docx/complex-report.docx');
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
/** 내부 트랜잭션 ID 형태 — `packages/core`의 TransactionManager가 만든다. */
const TRANSACTION_ID = /tx:[0-9a-f]{12}:\d+/;
/** 스크린샷 보관 위치 — 환경 변수가 있을 때만 파일을 쓴다(저장소에는 커밋하지 않는다). */
const SHOTS = process.env['WO_R10_SHOTS'];

async function openOffice(page: Page, kind: 'pptx' | 'docx', buffer: Buffer | string, name: string): Promise<void> {
  await page.getByTestId('file-input').setInputFiles({
    name,
    mimeType: kind === 'pptx' ? PPTX_MIME : DOCX_MIME,
    buffer: typeof buffer === 'string' ? readFileSync(buffer) : buffer,
  });
  await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', kind);
}

/** 일반/개발자 모드 모두 런 입력칸은 "펼치기"를 눌러야 보인다. */
async function showRuns(page: Page): Promise<void> {
  const toggle = page.getByTestId('toggle-runs');
  if ((await toggle.getAttribute('aria-expanded')) !== 'true') await toggle.click();
  await expect(page.getByTestId('office-run-input').first()).toBeVisible();
}

async function inputIndexWithValue(page: Page, value: string): Promise<number> {
  const inputs = page.getByTestId('office-run-input');
  const count = await inputs.count();
  for (let index = 0; index < count; index += 1) {
    if ((await inputs.nth(index).inputValue()) === value) return index;
  }
  throw new Error(`런 입력칸에서 "${value}"를 찾지 못했습니다(${count}개)`);
}

async function applyRun(page: Page, index: number, text: string): Promise<void> {
  const input = page.getByTestId('office-run-input').nth(index);
  await input.fill(text);
  await input.press('Enter');
  await expect(input).toHaveValue(text);
}

/** 더보기 → 개발자 모드 토글(메뉴가 스스로 닫힌다). */
async function toggleMode(page: Page): Promise<void> {
  await page.getByTestId('more-menu').click();
  await page.getByTestId('mode-toggle').click();
}

/** 편집할 런 하나를 고른다 — PPTX는 첫 슬라이드 첫 런, DOCX는 표식 런. */
async function pickTarget(page: Page, kind: 'pptx' | 'docx'): Promise<{ index: number; original: string }> {
  await showRuns(page);
  const index = kind === 'pptx' ? 0 : await inputIndexWithValue(page, 'REPLACE_ME_DOCX');
  const original = await page.getByTestId('office-run-input').nth(index).inputValue();
  return { index, original };
}

async function saveAndGetPath(page: Page): Promise<string> {
  const downloadPromise = page.waitForEvent('download');
  await page.getByTestId('btn-export').click();
  const download = await downloadPromise;
  const path = await download.path();
  expect(path).not.toBeNull();
  return path as string;
}

for (const kind of ['pptx', 'docx'] as const) {
  test.describe(`F3-RC4 — ${kind.toUpperCase()} 편집 중 개발자 모드 → 일반 모드`, () => {
    test('반영(커밋)을 고른 뒤에만 전환되고, 일반 모드에서 저장·재개방해도 편집이 남는다', async ({ page }) => {
      const edited = `개발자 모드 편집값(${kind})`;
      await enableDeveloperMode(page);
      await page.goto('/');
      await openOffice(page, kind, kind === 'pptx' ? PPTX : DOCX, kind === 'pptx' ? 'complex-deck.pptx' : 'complex-report.docx');
      const { index } = await pickTarget(page, kind);

      await page.getByTestId('transaction-begin').click();
      await expect(page.getByTestId('transaction-state')).toBeVisible();
      await applyRun(page, index, edited);

      // 1) 전환 시도 — 다이얼로그가 먼저 뜨고 모드는 개발자 그대로다(암묵 전환 금지).
      await toggleMode(page);
      await expect(page.getByTestId('mode-gate-dialog')).toBeVisible();
      await expect(page.getByTestId('toolbar')).toHaveAttribute('data-mode', 'developer');
      await expect(page.getByTestId('transaction-state')).toBeVisible();
      if (SHOTS !== undefined) {
        await page.screenshot({ path: resolve(SHOTS, `rc4-mode-gate-${kind}.png`) });
      }

      // 2) "전환하지 않음" — 개발자 모드에 머물고 열린 트랜잭션도 그대로다(편집 유실 없음).
      await page.getByTestId('mode-gate-cancel').click();
      await expect(page.getByTestId('mode-gate-dialog')).toHaveCount(0);
      await expect(page.getByTestId('toolbar')).toHaveAttribute('data-mode', 'developer');
      await expect(page.getByTestId('transaction-state')).toBeVisible();
      await expect(page.getByTestId('office-run-input').nth(index)).toHaveValue(edited);

      // 3) 다시 시도 → 반영(커밋) 선택 → 그때만 일반 모드로 내려간다.
      await toggleMode(page);
      await page.getByTestId('mode-gate-commit').click();
      await expect(page.getByTestId('mode-gate-dialog')).toHaveCount(0);
      await expect(page.getByTestId('toolbar')).toHaveAttribute('data-mode', 'standard');
      await expect(page.getByTestId('transaction-controls')).toHaveCount(0);
      await expect(page.getByTestId('transaction-state')).toHaveCount(0);

      // 4) 일반 모드 화면·상태바에 내부 트랜잭션 ID·용어가 없다.
      const standardText = await page.locator('body').innerText();
      expect(standardText).not.toMatch(TRANSACTION_ID);
      expect(standardText).not.toContain('transactionId');
      expect(standardText).not.toContain('트랜잭션');
      if (SHOTS !== undefined) {
        await page.screenshot({ path: resolve(SHOTS, `rc4-mode-standard-${kind}.png`) });
      }

      // 5) 저장이 Guard에 막히지 않는다 → 재개방에도 편집이 남는다.
      const path = await saveAndGetPath(page);
      await openOffice(page, kind, path, kind === 'pptx' ? '반영본.pptx' : '반영본.docx');
      await showRuns(page);
      const committedIndex = await inputIndexWithValue(page, edited);
      await expect(page.getByTestId('office-run-input').nth(committedIndex)).toHaveValue(edited);
      // 다른 런은 그대로 있다(전환·저장이 다른 곳을 건드리지 않았다).
      expect(await page.getByTestId('office-run-input').count()).toBeGreaterThan(1);
    });

    test('되돌리기를 고르면 시작 시점으로 돌아간 뒤 전환되고, 저장·재개방에 편집이 남지 않는다', async ({ page }) => {
      const edited = `되돌릴 편집값(${kind})`;
      await enableDeveloperMode(page);
      await page.goto('/');
      await openOffice(page, kind, kind === 'pptx' ? PPTX : DOCX, kind === 'pptx' ? 'complex-deck.pptx' : 'complex-report.docx');
      const { index, original } = await pickTarget(page, kind);

      await page.getByTestId('transaction-begin').click();
      await expect(page.getByTestId('transaction-state')).toBeVisible();
      await applyRun(page, index, edited);

      await toggleMode(page);
      await expect(page.getByTestId('mode-gate-dialog')).toBeVisible();
      await page.getByTestId('mode-gate-abort').click();

      await expect(page.getByTestId('mode-gate-dialog')).toHaveCount(0);
      await expect(page.getByTestId('toolbar')).toHaveAttribute('data-mode', 'standard');
      await expect(page.getByTestId('transaction-controls')).toHaveCount(0);
      const standardText = await page.locator('body').innerText();
      expect(standardText).not.toMatch(TRANSACTION_ID);
      expect(standardText).not.toContain('트랜잭션');

      // 되돌린 뒤 저장 → 재개방에 편집값이 없다(엔진이 시작 시점으로 돌아갔다).
      const path = await saveAndGetPath(page);
      await openOffice(page, kind, path, kind === 'pptx' ? '되돌림.pptx' : '되돌림.docx');
      await showRuns(page);
      const values = await page
        .getByTestId('office-run-input')
        .evaluateAll((elements) => elements.map((element) => (element as HTMLInputElement).value));
      expect(values).not.toContain(edited);
      expect(values).toContain(original);
    });
  });
}

test.describe('F3-RC4 — 전환 게이트가 일반 사용 흐름을 막지 않는다', () => {
  test('열린 트랜잭션이 없으면 두 방향 전환이 다이얼로그 없이 그대로 된다', async ({ page }) => {
    await page.goto('/');
    await expect(page.getByTestId('toolbar')).toHaveAttribute('data-mode', 'standard');

    await page.getByTestId('more-menu').click();
    await page.getByTestId('mode-toggle').click();
    await expect(page.getByTestId('toolbar')).toHaveAttribute('data-mode', 'developer');
    await expect(page.getByTestId('mode-gate-dialog')).toHaveCount(0);

    await page.getByTestId('more-menu').click();
    await page.getByTestId('mode-toggle').click();
    await expect(page.getByTestId('toolbar')).toHaveAttribute('data-mode', 'standard');
    await expect(page.getByTestId('mode-gate-dialog')).toHaveCount(0);
  });

  test('개발자 모드에서 트랜잭션을 직접 커밋/취소하면 이후 전환은 다이얼로그 없이 된다', async ({ page }) => {
    await enableDeveloperMode(page);
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(PPTX);

    await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'pptx');
    await page.getByTestId('transaction-begin').click();
    await expect(page.getByTestId('transaction-state')).toBeVisible();
    // 상태바 알림에는 내부 ID가 아니라 사람이 읽는 문장만 남는다.
    const notice = await page.getByTestId('status-notice').innerText();
    expect(notice).not.toMatch(TRANSACTION_ID);

    await page.getByTestId('transaction-commit').click();
    await expect(page.getByTestId('transaction-state')).toHaveCount(0);

    await page.getByTestId('more-menu').click();
    await page.getByTestId('mode-toggle').click();
    await expect(page.getByTestId('toolbar')).toHaveAttribute('data-mode', 'standard');
    await expect(page.getByTestId('mode-gate-dialog')).toHaveCount(0);
  });
});
