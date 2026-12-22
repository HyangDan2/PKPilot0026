import { readFileSync } from 'node:fs';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { pptxParagraphPPr, pptxShapeParagraphRuns, pptxShapeParagraphXmls, readZipEntries, zipText } from './ooxml-format';
import { mixedParagraphDeck } from './pptx-mixed-paragraph';

/**
 * R1.2 m-8 — UI E2E 보강 2건(실제 UI 경로, Playwright).
 *
 * 픽스처(`pptx-mixed-paragraph.ts`): slide3 도형 4가 2문단이다.
 *  - 문단 0: `제목` (a:pPr algn="ctr", 굵게 파랑 24pt 런 1개)
 *  - 문단 1: `굵게`(굵게+초록) + ` 일반`(일반 회색) 혼합 2런,
 *             단락 서식 a:pPr marL lvl="1" algn="r" + a:buChar '•'
 *
 * ① 트랜잭션 중간 실패 주입 시 `abort`로 문서 무변경:
 *    텍스트 수정 직후 Enter는 복수 op([pptx.text.edit, pptx.paragraph.split])를 엔진 트랜잭션
 *    (`pptx.transaction.begin → apply×2 → commit|abort`)으로 실행한다. 테스트 훅
 *    (`globalThis.__pkpilot0026OfficeTestHooks.transformOps`)으로 두 번째 op인 split의 offset을
 *    문단 길이 밖(999)으로 바꿔 **엔진이 실제로 INVALID_REQUEST를 내게** 하면, 앞서 적용된
 *    text.edit까지 `abort`로 되돌려 문서·Undo 스택이 시작 상태 그대로여야 한다.
 *    (유닛 `r11-b-pptx-split-merge.test.ts`의 중간 실패 주입과 같은 시나리오를 UI 경로에서 검증)
 *    훅은 `import.meta.env.DEV` 한정(프로덕션 번들 미포함)이므로 이 테스트만 DEV 서버(5173)로 돈다.
 *    ②·③은 기존처럼 프로덕션 preview 산출물(4173)을 검증한다.
 *
 * ② 텍스트 수정 직후 문단 선두 Backspace 병합([pptx.text.edit, pptx.paragraph.merge]):
 *    미편집 런 서식(a:rPr)·단락 서식(a:pPr) 보존, 저장→재개방, Undo 1회 원상복구(한 동작 = Undo 1단계).
 *
 * OS 실제 한글 IME·Desktop G10은 이 환경에 없어 NOT RUN이다.
 */
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const DECK = mixedParagraphDeck();
const ORIGINAL_SLIDE = zipText(DECK, 'ppt/slides/slide3.xml');

const EXPECTED_TITLE_PPR = '<a:pPr algn="ctr"/>';

function saveState(page: Page) {
  return page.getByTestId('save-state');
}

/** 도형 4(문단 평문) — 화면의 문단 평문 조각은 편집 중인 문단만 빼고 렌더된다. */
function shape4(page: Page) {
  return page.getByTestId('slide-item-4');
}

function shape4ParagraphSpans(page: Page) {
  return shape4(page).locator('.slide__text-paragraph');
}

async function expectShape4Paragraphs(page: Page, expected: readonly string[]): Promise<void> {
  await expect(shape4ParagraphSpans(page)).toHaveCount(expected.length);
  for (let index = 0; index < expected.length; index += 1) {
    await expect(shape4ParagraphSpans(page).nth(index)).toHaveText(expected[index] as string);
  }
}

async function openDeck(page: Page): Promise<void> {
  await page.goto('/');
  await page.getByTestId('file-input').setInputFiles({
    name: 'mixed-paragraph.pptx',
    mimeType: PPTX_MIME,
    buffer: Buffer.from(DECK),
  });
  await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', 'pptx');
  await page.getByTestId('office-group-3').click();
  await expect(page.getByTestId('slide-item-4')).toContainText('굵게');
  await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
}

/** 실제 저장(Ctrl+S download) — 저장된 `.pptx` 바이트를 돌려준다. */
async function saveDeck(page: Page): Promise<Uint8Array> {
  const downloadPromise = page.waitForEvent('download');
  await page.keyboard.press('Control+s');
  const download = await downloadPromise;
  expect(download.suggestedFilename()).toBe('mixed-paragraph.pptx');
  const savedPath = await download.path();
  if (savedPath === null) throw new Error('저장 파일 경로가 없다');
  await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
  return new Uint8Array(readFileSync(savedPath));
}

async function reopenDeck(page: Page, bytes: Uint8Array): Promise<void> {
  await page.getByTestId('file-input').setInputFiles({
    name: 'mixed-paragraph.pptx',
    mimeType: PPTX_MIME,
    buffer: Buffer.from(bytes),
  });
  await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
  await page.getByTestId('office-group-3').click();
  await expect(page.getByTestId('slide-item-4')).toContainText('굵게');
}

/** 도형 4를 두번 클릭해 첫 문단 편집기를 연다(값 `제목`). */
async function startTitleEditing(page: Page): Promise<void> {
  await page.getByTestId('slide-item-4').dblclick();
  const editor = page.getByTestId('pptx-inline-editor');
  await expect(editor).toHaveValue('제목');
  await expect(page.locator('[data-editing-paragraph="0"]')).toHaveCount(1);
}

async function setCaret(page: Page, start: number, end = start): Promise<void> {
  await page.getByTestId('pptx-inline-editor').evaluate(
    (element, range) => {
      const area = element as HTMLTextAreaElement;
      area.focus();
      area.setSelectionRange(range.start, range.end);
    },
    { start, end },
  );
}

test.describe('R1.2 m-8 ① — 트랜잭션 중간 실패 주입 시 abort로 문서 무변경(UI 경로)', () => {
  // 실패 주입 테스트 훅은 `import.meta.env.DEV`(개발 서버) 한정이라 이 테스트만 DEV 서버로 실행한다.
  // 프로덕션 preview 산출물(4173)에는 훅이 없으므로 preview로는 이 시나리오를 주입할 수 없다.
  test.use({ baseURL: 'http://127.0.0.1:5173/PKPilot0026/' });

  test('텍스트 수정 직후 Enter의 split이 엔진에서 실패하면 앞선 text.edit까지 되돌아가고 저장 XML·UI·Undo가 시작 상태 그대로다', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await openDeck(page);
    await startTitleEditing(page);
    const editor = page.getByTestId('pptx-inline-editor');
    await editor.fill('제목!');
    await expect(editor).toHaveValue('제목!');

    // 실패 주입 훅 — 복수 op 트랜잭션의 마지막 op(split)만 offset을 문단 길이 밖(999)으로 바꾼다.
    await page.evaluate(() => {
      const holder = globalThis as unknown as {
        __pkpilot0026OfficeTestHooks?: {
          transformOps?: (ops: ReadonlyArray<Record<string, unknown>>) => ReadonlyArray<Record<string, unknown>>;
        };
        __pkpilot0026InjectedFailures?: number;
      };
      holder.__pkpilot0026InjectedFailures = 0;
      holder.__pkpilot0026OfficeTestHooks = {
        transformOps(ops) {
          return ops.map((op, index) => {
            if (index === ops.length - 1 && op.functionId === 'pptx.paragraph.split') {
              holder.__pkpilot0026InjectedFailures = (holder.__pkpilot0026InjectedFailures ?? 0) + 1;
              const request = op.request as Record<string, unknown>;
              return { ...op, request: { ...request, offset: 999 } };
            }
            return op;
          });
        },
      };
    });

    await setCaret(page, 3);
    await page.keyboard.press('Enter');

    // 중간 split 실패 — 엔진 INVALID_REQUEST, 화면에는 오류 안내가 뜨고 편집기는 그대로 남는다.
    await expect(page.getByTestId('status-notice')).toContainText('문단 나누기 실패');
    await expect(page.getByTestId('status-notice')).toContainText('INVALID_REQUEST');
    expect(
      await page.evaluate(
        () => (globalThis as unknown as { __pkpilot0026InjectedFailures?: number }).__pkpilot0026InjectedFailures,
      ),
    ).toBe(1);
    await expect(editor).toHaveValue('제목!');
    await expect(page.locator('[data-editing-paragraph="0"]')).toHaveCount(1);
    // 손대지 않은 문단 1은 그대로 보인다 — 분할이 반영됐다면 문단 수가 늘었을 것이다.
    await expect(page.getByTestId('pptx-paragraph-1')).toHaveText('굵게 일반');

    // 테스트 훅 해제 뒤 Escape로 편집기만 닫는다.
    await page.evaluate(() => {
      delete (globalThis as unknown as { __pkpilot0026OfficeTestHooks?: unknown }).__pkpilot0026OfficeTestHooks;
    });
    await page.keyboard.press('Escape');
    await expect(editor).toHaveCount(0);

    // 문서 무변경 — 문단 2개·원문 텍스트 그대로, 저장 배지 'saved'(dirty 아님), Undo 비활성.
    await expectShape4Paragraphs(page, ['제목', '굵게 일반']);
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
    await expect(page.getByTestId('btn-undo')).toBeDisabled();

    // 저장(Ctrl+S) → slide XML 원문과 모든 ZIP 파트 내용이 원본과 같다(abort가 시작 스냅샷으로 복원).
    const saved = await saveDeck(page);
    expect(zipText(saved, 'ppt/slides/slide3.xml')).toBe(ORIGINAL_SLIDE);
    const originalEntries = readZipEntries(DECK);
    const savedEntries = readZipEntries(saved);
    expect([...savedEntries.keys()].sort()).toEqual([...originalEntries.keys()].sort());
    for (const [name, original] of originalEntries) {
      expect(Buffer.from(savedEntries.get(name) as Uint8Array).equals(Buffer.from(original))).toBe(true);
    }

    // 재개방 + 정상 편집 가능 — 트랜잭션이 열린 채 남지 않았다.
    await reopenDeck(page, saved);
    await expectShape4Paragraphs(page, ['제목', '굵게 일반']);
    await startTitleEditing(page);
    await setCaret(page, 1);
    await page.keyboard.press('Enter');
    await expect(page.getByTestId('status-notice')).toContainText('문단 나누기 완료');
    await expect(editor).toHaveValue('목');
    await page.keyboard.press('Escape');
    await expectShape4Paragraphs(page, ['제', '목', '굵게 일반']);

    expect(pageErrors).toEqual([]);
  });
});

test.describe('R1.2 m-8 ② — 텍스트 수정 직후 문단 선두 Backspace 병합(UI 경로)', () => {
  test('문단 1 텍스트를 수정한 직후 선두 Backspace → 저장 → 재개방: 미편집 런 rPr·단락 a:pPr 보존', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await openDeck(page);
    // 문단 1(혼합 서식) 평문을 두번 클릭해 편집기로 연다 — 값 `굵게 일반`.
    await page.getByTestId('pptx-paragraph-1').dblclick();
    const editor = page.getByTestId('pptx-inline-editor');
    await expect(editor).toHaveValue('굵게 일반');
    await expect(page.locator('[data-editing-paragraph="1"]')).toHaveCount(1);

    // 텍스트 수정 — `굵게 일반` → `굵게! 일반` (값이 원문과 달라 [text.edit, merge] 복수 op 트랜잭션이 된다).
    await editor.fill('굵게! 일반');
    await setCaret(page, 0);
    await page.keyboard.press('Backspace');

    // 병합 결과 — 앞 문단과 합쳐져 `제목굵게! 일반`, 편집기는 왼쪽 문단으로 이동한다.
    await expect(editor).toHaveValue('제목굵게! 일반');
    await expect(page.locator('[data-editing-paragraph="0"]')).toHaveCount(1);
    await expect(page.getByTestId('status-notice')).toContainText('문단 합치기 완료');

    await page.keyboard.press('Escape');
    await expect(editor).toHaveCount(0);
    await expectShape4Paragraphs(page, ['제목굵게! 일반']);
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    const saved = await saveDeck(page);
    const savedSlide = zipText(saved, 'ppt/slides/slide3.xml');
    const originalParagraphs = pptxShapeParagraphXmls(ORIGINAL_SLIDE, '4');
    const paragraphs = pptxShapeParagraphXmls(savedSlide, '4');
    expect(paragraphs).toHaveLength(1);
    const merged = paragraphs[0] as string;

    // 유지(왼쪽) 문단의 단락 서식(a:pPr algn=ctr)이 원문 그대로 남는다.
    expect(pptxParagraphPPr(merged)).toBe(EXPECTED_TITLE_PPR);
    expect(pptxParagraphPPr(merged)).toBe(pptxParagraphPPr(originalParagraphs[0] as string));

    // 런 서식 — 수정된 런(`굵게!`)과 미편집 런(` 일반`)의 rPr이 원문 그대로다.
    const originalRuns0 = pptxShapeParagraphRuns(ORIGINAL_SLIDE, '4')[0] ?? [];
    const originalRuns1 = pptxShapeParagraphRuns(ORIGINAL_SLIDE, '4')[1] ?? [];
    const mergedRuns = pptxShapeParagraphRuns(savedSlide, '4')[0] ?? [];
    expect(mergedRuns.map((run) => run.text)).toEqual(['제목', '굵게!', ' 일반']);
    expect(mergedRuns[0]?.rPr).toBe(originalRuns0[0]?.rPr);
    expect(mergedRuns[1]?.rPr).toBe(originalRuns1[0]?.rPr);
    expect(mergedRuns[1]?.rPr).toContain('b="1"');
    expect(mergedRuns[1]?.rPr).toContain('2E7D32');
    expect(mergedRuns[2]?.rPr).toBe(originalRuns1[1]?.rPr);
    expect(mergedRuns[2]?.rPr).toContain('666666');

    // 재개방 — 저장 파일을 UI로 다시 열어 병합 결과(문단 1개·텍스트)가 그대로 보인다.
    await reopenDeck(page, saved);
    await expectShape4Paragraphs(page, ['제목굵게! 일반']);

    expect(pageErrors).toEqual([]);
  });

  test('텍스트 수정 직후 선두 Backspace → Undo 1회로 원문 문단 2개·텍스트·서식 복구(한 동작 = Undo 1단계)', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await openDeck(page);
    await page.getByTestId('pptx-paragraph-1').dblclick();
    const editor = page.getByTestId('pptx-inline-editor');
    await expect(editor).toHaveValue('굵게 일반');
    await editor.fill('굵게! 일반');
    await setCaret(page, 0);
    await page.keyboard.press('Backspace');
    await expect(editor).toHaveValue('제목굵게! 일반');
    await page.keyboard.press('Escape');
    await expect(editor).toHaveCount(0);
    await expectShape4Paragraphs(page, ['제목굵게! 일반']);
    await expect(page.getByTestId('btn-undo')).toBeEnabled();

    // Undo 1회 — 텍스트 수정과 병합이 함께 되돌아간다(한 동작 = Undo 1단계).
    await page.getByTestId('btn-undo').click();
    await expectShape4Paragraphs(page, ['제목', '굵게 일반']);
    await expect(page.getByTestId('btn-undo')).toBeDisabled();

    const saved = await saveDeck(page);
    expect(zipText(saved, 'ppt/slides/slide3.xml')).toBe(ORIGINAL_SLIDE);

    expect(pageErrors).toEqual([]);
  });
});
