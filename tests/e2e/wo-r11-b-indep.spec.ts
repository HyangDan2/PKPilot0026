import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { enableDeveloperMode } from './dev-mode';

/**
 * R1.1 Pickle B 비의존 작업 — Q11(D3) · Q12(D4) · Q7/X3/X4(한글 IME) 실제 화면 회귀.
 *
 *  - D3/Q11: 개발자 모드 DOCX·PPTX에서 트랜잭션 begin → 편집(Enter) → commit/abort →
 *    undo/redo → 모드 전환 대화상자 표시 시점까지 저장 배지가 "마지막 저장본과 같은가"로
 *    정확한지. 이전에는 `*.transaction.apply` 결과를 잘못 읽어 예외가 나고 dirty 갱신이
 *    빠져 편집이 반영됐는데도 "저장됨"이 보였다.
 *  - D4/Q12: 선택이 없을 때 Inspector "선택 객체"는 "선택 없음"만 보여야 한다
 *    (DOCX의 가상 '이미지 · 빈 파트', PPTX의 가짜 런 표시 금지). 실제 대상을 고르면 표시된다.
 *  - Q7: Chromium CDP `Input.imeSetComposition`으로 실제 조합 이벤트를 만들어
 *    DOCX·PPTX 런 입력칸과 XLSX 수식줄에서 조합 중 Enter/Esc/Ctrl+Z가 엔진 동작을
 *    일으키지 않고, 조합 종료 뒤 커밋 1회 = Undo 1단계인지 확인한다.
 *    OS 실제 IME(macOS 두벌식·Windows MS IME)는 이 환경에 없어 NOT RUN(PO UAT)이다.
 */
const here = dirname(fileURLToPath(import.meta.url));
const DOCX = resolve(here, '../../fixtures/docx/complex-report.docx');
const PPTX = resolve(here, '../../fixtures/pptx/complex-deck.pptx');
const XLSX = resolve(here, '../../fixtures/xlsx/browser-workbook.xlsx');
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

async function openOffice(page: Page, kind: 'pptx' | 'docx', buffer: string, name: string): Promise<void> {
  await page.getByTestId('file-input').setInputFiles({
    name,
    mimeType: kind === 'pptx' ? PPTX_MIME : DOCX_MIME,
    buffer: readFileSync(buffer),
  });
  await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', kind);
}

async function showRuns(page: Page): Promise<void> {
  const toggle = page.getByTestId('toggle-runs');
  if ((await toggle.getAttribute('aria-expanded')) !== 'true') await toggle.click();
  await expect(page.getByTestId('office-run-input').first()).toBeVisible();
}

async function runIndexWithValue(page: Page, value: string): Promise<number> {
  const inputs = page.getByTestId('office-run-input');
  const count = await inputs.count();
  for (let index = 0; index < count; index += 1) {
    if ((await inputs.nth(index).inputValue()) === value) return index;
  }
  throw new Error(`런 입력칸에서 "${value}"를 찾지 못했습니다(${count}개)`);
}

function saveState(page: Page) {
  return page.getByTestId('save-state');
}

async function toggleModeFromMenu(page: Page): Promise<void> {
  await page.getByTestId('more-menu').click();
  await page.getByTestId('mode-toggle').click();
}

/** CDP로 실제 조합 이벤트를 만든다 — `fill()`은 조합을 만들지 않는다(Duet Q7). */
async function imeSession(page: Page) {
  const client = await page.context().newCDPSession(page);
  return {
    async compose(text: string): Promise<void> {
      await client.send('Input.imeSetComposition', {
        text,
        selectionStart: text.length,
        selectionEnd: text.length,
      });
    },
    async finish(text: string): Promise<void> {
      await client.send('Input.insertText', { text });
    },
    async detach(): Promise<void> {
      await client.detach();
    },
  };
}

test.describe('R1.1 Q11/D3 — 트랜잭션 중 저장 배지', () => {
  test('DOCX: begin → 편집(Enter)은 "저장 안 됨", 모드 전환 대화상자에서도 유지, abort 뒤 "저장됨"', async ({
    page,
  }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await enableDeveloperMode(page);
    await page.goto('/');
    await openOffice(page, 'docx', DOCX, 'complex-report.docx');
    await showRuns(page);
    const index = await runIndexWithValue(page, 'REPLACE_ME_DOCX');
    const input = page.getByTestId('office-run-input').nth(index);
    const originalRevision = await page.getByTestId('office-revision').innerText();

    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
    await expect(saveState(page)).toContainText('저장됨');

    await page.getByTestId('transaction-begin').click();
    await expect(page.getByTestId('transaction-state')).toBeVisible();
    // begin만으로는 내용이 바뀌지 않았다 — 아직 저장본 그대로.
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 편집(Enter) — 화면 반영과 함께 배지는 "저장 안 됨".
    await input.fill('트랜잭션 편집 1');
    await input.press('Enter');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');
    await expect(saveState(page)).toContainText('저장 안 됨');
    await expect(page.getByTestId('office-dirty')).toHaveText('편집됨');
    await expect(page.getByTestId('office-revision')).not.toHaveText(originalRevision);
    await expect(page.getByTestId('office-run-input').nth(index)).toHaveValue('트랜잭션 편집 1');

    // 모드 전환 대화상자가 뜬 시점에도 여전히 "저장 안 됨".
    await toggleModeFromMenu(page);
    await expect(page.getByTestId('mode-gate-dialog')).toBeVisible();
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');
    await expect(saveState(page)).toContainText('저장 안 됨');
    await expect(page.getByTestId('header-file')).toContainText('편집됨');

    // 되돌리기(abort) → 시작 시점 = 저장본과 같은 내용 → "저장됨".
    await page.getByTestId('mode-gate-abort').click();
    await expect(page.getByTestId('mode-gate-dialog')).toHaveCount(0);
    await expect(page.getByTestId('toolbar')).toHaveAttribute('data-mode', 'standard');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
    await expect(saveState(page)).toContainText('저장됨');
    await expect(page.getByTestId('office-run-input').nth(index)).toHaveValue('REPLACE_ME_DOCX');
    await expect(page.getByTestId('header-file')).not.toContainText('편집됨');

    expect(pageErrors).toEqual([]);
  });

  test('DOCX: begin → 편집 → commit → undo → redo의 배지·리비전이 정확하다', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await enableDeveloperMode(page);
    await page.goto('/');
    await openOffice(page, 'docx', DOCX, 'complex-report.docx');
    await showRuns(page);
    const index = await runIndexWithValue(page, 'REPLACE_ME_DOCX');
    const input = page.getByTestId('office-run-input').nth(index);

    await page.getByTestId('transaction-begin').click();
    await input.fill('커밋할 편집');
    await input.press('Enter');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    await page.getByTestId('transaction-commit').click();
    await expect(page.getByTestId('transaction-state')).toHaveCount(0);
    // commit은 내용을 바꾸지 않는다 — 저장본과 다르므로 여전히 "저장 안 됨".
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');
    await expect(page.getByTestId('office-run-input').nth(index)).toHaveValue('커밋할 편집');

    // undo 1단계 → 저장본(원본)과 같은 내용 → "저장됨".
    await page.getByTestId('btn-undo').click();
    await expect(page.getByTestId('office-run-input').nth(index)).toHaveValue('REPLACE_ME_DOCX');
    // 되돌린 뒤에는 파트 내용이 저장본과 같다(컨테이너 바이트 해시는 달라질 수 있다).
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
    await expect(saveState(page)).toContainText('저장됨');

    // redo → 다시 저장본과 다름 → "저장 안 됨".
    await page.getByTestId('btn-redo').click();
    await expect(page.getByTestId('office-run-input').nth(index)).toHaveValue('커밋할 편집');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    expect(pageErrors).toEqual([]);
  });

  test('PPTX: 트랜잭션 편집·abort·commit·undo에서도 배지가 같다', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await enableDeveloperMode(page);
    await page.goto('/');
    await openOffice(page, 'pptx', PPTX, 'complex-deck.pptx');
    await showRuns(page);
    const input = page.getByTestId('office-run-input').first();
    const original = await input.inputValue();

    await page.getByTestId('transaction-begin').click();
    await input.fill('PPTX 트랜잭션 편집');
    await input.press('Enter');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');
    await expect(input).toHaveValue('PPTX 트랜잭션 편집');

    await page.getByTestId('transaction-abort').click();
    await expect(page.getByTestId('transaction-state')).toHaveCount(0);
    await expect(input).toHaveValue(original);
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    await page.getByTestId('transaction-begin').click();
    await input.fill('PPTX 커밋 편집');
    await input.press('Enter');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');
    await page.getByTestId('transaction-commit').click();
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    await page.getByTestId('btn-undo').click();
    await expect(input).toHaveValue(original);
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    expect(pageErrors).toEqual([]);
  });
});

test.describe('R1.1 Q12/D4 — 미선택 Inspector "선택 없음"', () => {
  test('DOCX: 열기 직후 "선택 없음"만, 실제 대상을 고르면 그 대상 정보', async ({ page }) => {
    await enableDeveloperMode(page);
    await page.goto('/');
    await openOffice(page, 'docx', DOCX, 'complex-report.docx');

    const target = page.getByTestId('inspector-target');
    await expect(target).toHaveAttribute('data-empty', 'true');
    await expect(target).toHaveText('선택 없음');
    await expect(target).not.toContainText('이미지');
    await expect(target).not.toContainText('편집 지원하지 않음');
    await expect(page.getByTestId('pane-inspector')).not.toContainText('NaN');

    // 문단을 고르면 실제 대상 모델.
    await page.getByTestId('tree-node-paragraph').first().click();
    await expect(target).toHaveAttribute('data-empty', 'false');
    await expect(target).toContainText('문단');

    // 그림 묶음(그룹 노드)은 대상이 없으므로 다시 "선택 없음" — 가상 이미지를 만들지 않는다.
    const imagesGroup = page.getByTestId('tree-node-group').filter({ hasText: '그림' });
    if ((await imagesGroup.count()) > 0) {
      await imagesGroup.first().click();
      await expect(target).toHaveAttribute('data-empty', 'true');
      await expect(target).toHaveText('선택 없음');

      // 실제 이미지 파트 노드를 고르면 그 파트 정보.
      const imageNode = page.getByTestId('tree-node-image').first();
      if ((await imageNode.count()) > 0) {
        await imageNode.click();
        await expect(target).toHaveAttribute('data-empty', 'false');
        await expect(target).toContainText('word/media/');
      }
    }
  });

  test('PPTX: 열기 직후 "선택 없음", 슬라이드 탭·트리·도형을 고르면 실제 대상', async ({ page }) => {
    await enableDeveloperMode(page);
    await page.goto('/');
    await openOffice(page, 'pptx', PPTX, 'complex-deck.pptx');

    const target = page.getByTestId('inspector-target');
    await expect(target).toHaveAttribute('data-empty', 'true');
    await expect(target).toHaveText('선택 없음');
    await expect(page.getByTestId('pane-inspector')).not.toContainText('NaN');

    // 슬라이드 탭을 고르면 그 슬라이드가 선택 대상이 된다.
    await page.getByTestId('office-group-2').click();
    await expect(target).toHaveAttribute('data-empty', 'false');
    await expect(page.getByTestId('inspector-slide-number')).toHaveText('2');

    // 트리에서 슬라이드 1을 고르면 1.
    await page.getByTestId('tree-node-slide').first().click();
    await expect(page.getByTestId('inspector-slide-number')).toHaveText('1');

    // 캔버스 도형을 고르면 도형 대상.
    const items = page.locator('[data-testid^="slide-item-"]');
    expect(await items.count()).toBeGreaterThan(0);
    await items.first().click();
    await expect(target).toHaveAttribute('data-empty', 'false');
    await expect(target).toContainText('shapeId');
  });

  test('XLSX: 선택 셀은 실제 대상만 표시하고 가상 이미지·빈 파트를 표시하지 않는다', async ({ page }) => {
    await enableDeveloperMode(page);
    await page.goto('/');

    // 기본 데모 워크북 — 선택 셀(F2)이 실제 대상으로 보인다.
    const target = page.getByTestId('inspector-target');
    await expect(target).toHaveAttribute('data-empty', 'false');
    await expect(target).toContainText('선택 셀');
    await expect(target).not.toContainText('편집 지원하지 않음');

    await page.getByTestId('file-input').setInputFiles(XLSX);
    await expect(page.getByTestId('status-notice')).toContainText('browser-workbook.xlsx');
    await page.locator('td[aria-label="A1"]').click();
    await expect(page.getByTestId('inspector-address')).toContainText('A1');
    await page.locator('td[aria-label="D3"]').click();
    await expect(page.getByTestId('inspector-formula')).toContainText('B3*C3');
  });
});

test.describe('R1.1 Q7/X3/X4 — 한글 IME 조합 가드 (CDP 실제 조합 이벤트)', () => {
  test('DOCX 런 입력: 조합 중 Enter·Ctrl+Z는 엔진을 건드리지 않고, 조합 종료 뒤 커밋 1회 = Undo 1단계', async ({
    page,
  }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await enableDeveloperMode(page);
    await page.goto('/');
    await openOffice(page, 'docx', DOCX, 'complex-report.docx');
    await showRuns(page);
    const index = await runIndexWithValue(page, 'REPLACE_ME_DOCX');
    const input = page.getByTestId('office-run-input').nth(index);
    const originalRevision = await page.getByTestId('office-revision').innerText();
    const ime = await imeSession(page);

    await input.focus();
    await input.fill('');

    // 한 글자 조합: ㅎ → 하 → 한
    await ime.compose('ㅎ');
    await ime.compose('하');
    await ime.compose('한');
    await expect(input).toHaveValue('한');
    const duringRevision = await page.getByTestId('office-revision').innerText();
    expect(duringRevision).toBe(originalRevision);

    // 조합 중 Enter — 브라우저는 조합을 확정하지만 앱은 커밋하지 않는다.
    await page.keyboard.press('Enter');
    await expect(input).toHaveValue('한');
    await expect(page.getByTestId('office-revision')).toHaveText(originalRevision);
    await expect(page.getByTestId('status-notice')).not.toContainText('파트 갱신');

    // 조합 종료 → Enter 한 번으로 정확히 1회 커밋.
    await ime.finish('한글');
    await expect(input).toHaveValue('한글');
    await page.keyboard.press('Enter');
    await expect(page.getByTestId('status-notice')).toContainText('파트 갱신');
    await expect(input).toHaveValue('한글');
    await expect(page.getByTestId('office-revision')).not.toHaveText(originalRevision);

    // Undo 1단계로 원본 복귀 — 조합+커밋 전체가 한 단위다.
    await page.getByTestId('btn-undo').click();
    await expect(input).toHaveValue('REPLACE_ME_DOCX');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 다시 한 번 커밋해 두고, 조합 중 Ctrl+Z는 엔진 undo를 일으키지 않는다.
    await input.fill('먼저 커밋');
    await page.keyboard.press('Enter');
    await expect(page.getByTestId('status-notice')).toContainText('파트 갱신');
    const committedRevision = await page.getByTestId('office-revision').innerText();
    expect(committedRevision).not.toBe(originalRevision);

    await input.focus();
    await input.fill('');
    await ime.compose('ㅇ');
    await ime.compose('아');
    await expect(input).toHaveValue('아');
    await page.keyboard.press('Control+z');
    await expect(page.getByTestId('office-revision')).toHaveText(committedRevision);
    await expect(input).toHaveValue('아');

    // 조합이 끝난 뒤 입력칸 밖에서 누른 Ctrl+Z는 기존처럼 엔진 undo로 동작한다.
    await ime.finish('아이');
    await expect(input).toHaveValue('아이');
    await input.blur();
    await page.keyboard.press('Control+z');
    await expect(input).toHaveValue('REPLACE_ME_DOCX');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    await ime.detach();
    expect(pageErrors).toEqual([]);
  });

  test('PPTX 런 입력: 조합 중 Enter는 커밋하지 않고 조합 종료 뒤 1회 커밋한다', async ({ page }) => {
    await enableDeveloperMode(page);
    await page.goto('/');
    await openOffice(page, 'pptx', PPTX, 'complex-deck.pptx');
    await showRuns(page);
    const input = page.getByTestId('office-run-input').first();
    const original = await input.inputValue();
    const originalRevision = await page.getByTestId('office-revision').innerText();
    const ime = await imeSession(page);

    await input.focus();
    await input.fill('');
    await ime.compose('ㅍ');
    await ime.compose('프');
    await ime.compose('프레');
    await expect(input).toHaveValue('프레');
    await page.keyboard.press('Enter');
    await expect(input).toHaveValue('프레');
    await expect(page.getByTestId('office-revision')).toHaveText(originalRevision);
    await expect(page.getByTestId('status-notice')).not.toContainText('파트 갱신');

    await ime.finish('프레젠');
    await expect(input).toHaveValue('프레젠');
    await page.keyboard.press('Enter');
    await expect(page.getByTestId('status-notice')).toContainText('파트 갱신');
    await expect(page.getByTestId('office-revision')).not.toHaveText(originalRevision);

    await page.getByTestId('btn-undo').click();
    await expect(input).toHaveValue(original);
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
    await ime.detach();
  });

  test('XLSX 수식줄: 조합 중 Enter·Esc는 커밋/취소하지 않고, 조합 종료 뒤 1회 커밋 = Undo 1단계', async ({
    page,
  }) => {
    await enableDeveloperMode(page);
    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(XLSX);
    await expect(page.getByTestId('status-notice')).toContainText('browser-workbook.xlsx');
    const ime = await imeSession(page);

    await page.locator('td[aria-label="C4"]').click();
    const input = page.getByTestId('cell-input');
    await input.click();
    await input.fill('');

    await ime.compose('ㅅ');
    await ime.compose('세');
    await ime.compose('셀');
    await expect(input).toHaveValue('셀');
    await page.keyboard.press('Enter');
    // 조합 중 Enter는 편집 확정일 뿐 — 셀에 커밋되지 않는다.
    await expect(input).toHaveValue('셀');
    await expect(page.locator('td[aria-label="C4"]')).not.toContainText('셀');
    await expect(page.getByTestId('status-notice')).not.toContainText('C4 ←');

    // 조합 종료 + Enter → 1회 커밋.
    await ime.finish('셀값');
    await expect(input).toHaveValue('셀값');
    await page.keyboard.press('Enter');
    await expect(page.getByTestId('status-notice')).toContainText('C4 ← 셀값');
    await expect(page.locator('td[aria-label="C4"]')).toContainText('셀값');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    // Undo 1단계로 커밋 전으로 복귀.
    await page.getByTestId('btn-undo').click();
    await expect(page.locator('td[aria-label="C4"]')).not.toContainText('셀값');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 조합 중 Esc는 편집 취소가 아니다 — 입력값이 남는다.
    await page.locator('td[aria-label="C4"]').click();
    await input.click();
    await input.fill('');
    await ime.compose('ㅇ');
    await ime.compose('아');
    await expect(input).toHaveValue('아');
    await page.keyboard.press('Escape');
    await expect(input).toHaveValue('아');

    // 조합이 끝난 뒤 Esc는 기존처럼 편집을 취소한다.
    await ime.finish('아이');
    await expect(input).toHaveValue('아이');
    await page.keyboard.press('Escape');
    await expect(input).not.toHaveValue('아이');

    await ime.detach();
  });
});
