import { readFileSync } from 'node:fs';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { pptxParagraphPPr, pptxShapeParagraphRuns, pptxShapeParagraphXmls, zipText } from './ooxml-format';
import { mixedParagraphDeck } from './pptx-mixed-paragraph';

/**
 * R1.1 M-2·M-3 수용 기준 — PPTX 문단 수 변경 경로(실제 UI 경로) + 원자적 Undo.
 *
 * 픽스처: slide3 도형 4가 2문단이다.
 *  - 앞 문단: `제목` (a:pPr algn="ctr", 굵게 파랑 24pt 런)
 *  - 뒤 문단: `굵게`(굵게+초록) + ` 일반`(일반 회색) **혼합 서식 2런**,
 *             단락 서식 a:pPr marL lvl="1" algn="r" + a:buChar '•'
 *
 * 검증:
 *  1. 앞 문단 가운데 Enter(실제 UI) → 저장(Ctrl+S) → XML 직접 파싱 → 재개방 UI:
 *     손대지 않은 뒤 문단의 런 서식(a:rPr)·단락 서식(a:pPr)이 원문 그대로다.
 *  2. 뒤 문단 선두 Backspace(실제 UI) → 저장 → XML 파싱 → 재개방 UI:
 *     뒤 문단 런 서식과 유지 문단의 단락 서식이 원문 그대로다.
 *  3. 각 동작 뒤 **Undo 1회**만으로 원래 문단 수·텍스트·서식으로 복구된다(저장 XML 원문 동일).
 *  4. 텍스트 수정 직후 Enter([text.edit, split] 복수 op)도 한 동작 = Undo 1단계다
 *     (엔진 pptx.batch.execute는 같은 슬라이드/도형 복수 op를 BATCH_CONFLICT로 거부하므로
 *      `pptx.transaction.begin → apply×2 → commit`으로 원자 실행한다 — 유닛 테스트에서 근거 고정).
 *
 * 중간 실패 주입 시 문서 무변경은 유닛(`r11-b-pptx-split-merge.test.ts`)과 UI 경로 E2E
 * (`wo-r12-b-m8-ui-e2e.spec.ts` — R1.2 m-8)에서 실제 엔진으로 검증한다.
 * OS 실제 한글 IME·Desktop G10은 이 환경에 없어 NOT RUN이다.
 */
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const DECK = mixedParagraphDeck();
const ORIGINAL_SLIDE = zipText(DECK, 'ppt/slides/slide3.xml');

const EXPECTED_MIXED_PPR = '<a:pPr marL="457200" lvl="1" algn="r"><a:buChar char="•"/></a:pPr>';
const EXPECTED_TITLE_PPR = '<a:pPr algn="ctr"/>';

function saveState(page: Page) {
  return page.getByTestId('save-state');
}

/** 도형 4(문단 평문) — 삭제 전용 locator. 화면의 문단 평문 조각은 편집 중인 문단만 빼고 렌더된다. */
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

test.describe('R1.1 M-2 — PPTX Enter 문단 분할', () => {
  test('앞 문단 가운데 Enter → 저장 → 재개방: 손대지 않은 뒤 혼합 서식 문단의 a:rPr·a:pPr이 원문 그대로다', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await openDeck(page);
    await startTitleEditing(page);
    // "제|목" — 문단 0 가운데에서 Enter.
    await setCaret(page, 1);
    await page.keyboard.press('Enter');

    // 엔진 pptx.paragraph.split 1회 — 편집기는 새 오른쪽 문단으로 옮겨 가고(`목`) 캐럿은 맨 앞.
    const editor = page.getByTestId('pptx-inline-editor');
    await expect(editor).toHaveValue('목');
    await expect(page.locator('[data-editing-paragraph="1"]')).toHaveCount(1);
    await expect(page.getByTestId('status-notice')).toContainText('문단 나누기 완료');
    await expect(shape4(page).getByTestId('pptx-paragraph-0')).toHaveText('제');
    await expect(shape4(page).getByTestId('pptx-paragraph-2')).toHaveText('굵게 일반');

    await page.keyboard.press('Escape');
    await expect(editor).toHaveCount(0);
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    const saved = await saveDeck(page);
    const savedSlide = zipText(saved, 'ppt/slides/slide3.xml');
    const originalParagraphs = pptxShapeParagraphXmls(ORIGINAL_SLIDE, '4');
    const paragraphs = pptxShapeParagraphXmls(savedSlide, '4');
    expect(paragraphs).toHaveLength(3);
    expect(paragraphs[2]).toBe(originalParagraphs[1]);

    // 분할된 앞 문단 0·1 — 왼쪽 `제`, 새 문단 `목`(pPr algn=ctr·rPr 물려받음).
    const runParagraphs = pptxShapeParagraphRuns(savedSlide, '4');
    expect(runParagraphs[0]?.map((run) => run.text)).toEqual(['제']);
    expect(runParagraphs[1]?.map((run) => run.text)).toEqual(['목']);
    expect(pptxParagraphPPr(paragraphs[0] as string)).toBe(EXPECTED_TITLE_PPR);
    expect(pptxParagraphPPr(paragraphs[1] as string)).toBe(EXPECTED_TITLE_PPR);
    expect(runParagraphs[1]?.[0]?.rPr).toBe(runParagraphs[0]?.[0]?.rPr);

    // 손대지 않은 뒤 문단(2번) — 혼합 런의 rPr과 단락 서식(a:pPr)이 원문 그대로다.
    const originalRuns = pptxShapeParagraphRuns(ORIGINAL_SLIDE, '4')[1] ?? [];
    expect(originalRuns.map((run) => run.text)).toEqual(['굵게', ' 일반']);
    expect(runParagraphs[2]?.map((run) => run.text)).toEqual(['굵게', ' 일반']);
    expect(runParagraphs[2]?.map((run) => run.rPr)).toEqual(originalRuns.map((run) => run.rPr));
    expect(runParagraphs[2]?.[0]?.rPr).toContain('b="1"');
    expect(runParagraphs[2]?.[0]?.rPr).toContain('2E7D32');
    expect(runParagraphs[2]?.[1]?.rPr).toContain('666666');
    expect(pptxParagraphPPr(paragraphs[2] as string)).toBe(EXPECTED_MIXED_PPR);
    expect(pptxParagraphPPr(paragraphs[2] as string)).toBe(pptxParagraphPPr(originalParagraphs[1] as string));

    // 재개방 — 저장 파일을 UI로 다시 열어 분할 결과가 그대로 보인다(문단 3개).
    await reopenDeck(page, saved);
    await expectShape4Paragraphs(page, ['제', '목', '굵게 일반']);

    expect(pageErrors).toEqual([]);
  });

  test('앞 문단 가운데 Enter 뒤 Undo 1회 — 원래 문단 수·텍스트·서식으로 복구되고 저장 XML이 원문과 같다', async ({ page }) => {
    await openDeck(page);
    await startTitleEditing(page);
    await setCaret(page, 1);
    await page.keyboard.press('Enter');
    await expect(page.getByTestId('pptx-inline-editor')).toHaveValue('목');
    await page.keyboard.press('Escape');
    await expect(page.getByTestId('pptx-inline-editor')).toHaveCount(0);
    await expect(shape4ParagraphSpans(page)).toHaveCount(3);
    await expect(page.getByTestId('btn-undo')).toBeEnabled();

    // Undo 1회 — 분할 1회가 Undo 1단계다.
    await page.getByTestId('btn-undo').click();
    await expectShape4Paragraphs(page, ['제목', '굵게 일반']);
    await expect(page.getByTestId('btn-undo')).toBeDisabled();

    const saved = await saveDeck(page);
    expect(zipText(saved, 'ppt/slides/slide3.xml')).toBe(ORIGINAL_SLIDE);
  });
});

test.describe('R1.1 M-2 — PPTX 문단 선두 Backspace 병합', () => {
  test('뒤 문단 선두 Backspace → 저장 → 재개방: 뒤 문단 런 rPr·유지 문단의 a:pPr이 원문 그대로다', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await openDeck(page);
    await startTitleEditing(page);

    // 문단 1(혼합 서식) 평문을 두번 클릭해 편집기로 옮긴다 — 값 `굵게 일반`.
    await page.getByTestId('pptx-paragraph-1').dblclick();
    const editor = page.getByTestId('pptx-inline-editor');
    await expect(editor).toHaveValue('굵게 일반');
    await expect(page.locator('[data-editing-paragraph="1"]')).toHaveCount(1);

    // 문단 선두(캐럿 0)에서 Backspace → 앞 문단과 병합.
    await setCaret(page, 0);
    await page.keyboard.press('Backspace');
    await expect(editor).toHaveValue('제목굵게 일반');
    await expect(page.locator('[data-editing-paragraph="0"]')).toHaveCount(1);
    await expect(page.getByTestId('status-notice')).toContainText('문단 합치기 완료');

    await page.keyboard.press('Escape');
    await expect(editor).toHaveCount(0);
    await expect(shape4ParagraphSpans(page)).toHaveCount(1);
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    const saved = await saveDeck(page);
    const savedSlide = zipText(saved, 'ppt/slides/slide3.xml');
    const originalParagraphs = pptxShapeParagraphXmls(ORIGINAL_SLIDE, '4');
    const paragraphs = pptxShapeParagraphXmls(savedSlide, '4');
    expect(paragraphs).toHaveLength(1);
    const merged = paragraphs[0] as string;
    // 유지(왼쪽) 문단의 단락 서식이 남는다.
    expect(pptxParagraphPPr(merged)).toBe(EXPECTED_TITLE_PPR);
    expect(pptxParagraphPPr(merged)).toBe(pptxParagraphPPr(originalParagraphs[0] as string));

    // 뒤 문단의 두 런은 rPr 원문 그대로 이어 붙는다(굵게+초록 14pt · 일반 회색 14pt).
    const originalRuns0 = pptxShapeParagraphRuns(ORIGINAL_SLIDE, '4')[0] ?? [];
    const originalRuns1 = pptxShapeParagraphRuns(ORIGINAL_SLIDE, '4')[1] ?? [];
    const mergedRuns = pptxShapeParagraphRuns(savedSlide, '4')[0] ?? [];
    expect(mergedRuns.map((run) => run.text)).toEqual(['제목', '굵게', ' 일반']);
    expect(mergedRuns.map((run) => run.rPr)).toEqual([
      originalRuns0[0]?.rPr,
      originalRuns1[0]?.rPr,
      originalRuns1[1]?.rPr,
    ]);
    expect(mergedRuns[1]?.rPr).toContain('b="1"');
    expect(mergedRuns[1]?.rPr).toContain('2E7D32');
    expect(mergedRuns[2]?.rPr).toContain('666666');

    // 재개방 — 저장 파일을 UI로 다시 열어 병합 결과가 그대로 보인다(문단 1개).
    await reopenDeck(page, saved);
    await expectShape4Paragraphs(page, ['제목굵게 일반']);

    expect(pageErrors).toEqual([]);
  });

  test('뒤 문단 선두 Backspace 뒤 Undo 1회 — 원래 문단 2개·텍스트·서식으로 복구된다', async ({ page }) => {
    await openDeck(page);
    await startTitleEditing(page);
    await page.getByTestId('pptx-paragraph-1').dblclick();
    const editor = page.getByTestId('pptx-inline-editor');
    await expect(editor).toHaveValue('굵게 일반');
    await setCaret(page, 0);
    await page.keyboard.press('Backspace');
    await expect(editor).toHaveValue('제목굵게 일반');
    await page.keyboard.press('Escape');
    await expect(editor).toHaveCount(0);
    await expect(shape4ParagraphSpans(page)).toHaveCount(1);
    await expect(page.getByTestId('btn-undo')).toBeEnabled();

    // Undo 1회 — 병합 1회가 Undo 1단계다.
    await page.getByTestId('btn-undo').click();
    await expectShape4Paragraphs(page, ['제목', '굵게 일반']);
    await expect(page.getByTestId('btn-undo')).toBeDisabled();

    const saved = await saveDeck(page);
    expect(zipText(saved, 'ppt/slides/slide3.xml')).toBe(ORIGINAL_SLIDE);
  });
});

test.describe('R1.1 M-3 — PPTX 복수 op 커밋의 원자 실행(한 동작 = Undo 1단계)', () => {
  test('텍스트 수정 직후 Enter([text.edit, split] 트랜잭션) → Undo 1회로 원문 복귀, 중간 잔존 없다', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await openDeck(page);
    await startTitleEditing(page);
    const editor = page.getByTestId('pptx-inline-editor');
    await editor.fill('제목!');
    await setCaret(page, 3);
    await page.keyboard.press('Enter');

    // 텍스트 편집과 분할이 한 트랜잭션 — 한 동작 = Undo 1단계다.
    await expect(editor).toHaveValue('');
    await expect(page.locator('[data-editing-paragraph="1"]')).toHaveCount(1);
    await expect(shape4(page).getByTestId('pptx-paragraph-0')).toHaveText('제목!');
    await expect(shape4(page).getByTestId('pptx-paragraph-2')).toHaveText('굵게 일반');
    await page.keyboard.press('Escape');
    await expect(editor).toHaveCount(0);

    // 저장 XML — 문단 0 `제목!`, 새 빈 문단 1, 손대지 않은 혼합 서식 문단 2(원문 XML 그대로).
    const savedAfterSplit = await saveDeck(page);
    const savedSlide = zipText(savedAfterSplit, 'ppt/slides/slide3.xml');
    const paragraphs = pptxShapeParagraphXmls(savedSlide, '4');
    expect(paragraphs).toHaveLength(3);
    expect(pptxShapeParagraphRuns(savedSlide, '4')[0]?.map((run) => run.text)).toEqual(['제목!']);
    expect(pptxShapeParagraphRuns(savedSlide, '4')[1]?.map((run) => run.text)).toEqual([]);
    expect(paragraphs[2]).toBe(pptxShapeParagraphXmls(ORIGINAL_SLIDE, '4')[1]);

    // Undo 1회 — 텍스트 수정과 분할이 함께 되돌아가 원문 2문단으로 복구된다.
    await expect(page.getByTestId('btn-undo')).toBeEnabled();
    await page.getByTestId('btn-undo').click();
    await expectShape4Paragraphs(page, ['제목', '굵게 일반']);
    await expect(page.getByTestId('btn-undo')).toBeDisabled();

    const savedAfterUndo = await saveDeck(page);
    expect(zipText(savedAfterUndo, 'ppt/slides/slide3.xml')).toBe(ORIGINAL_SLIDE);

    expect(pageErrors).toEqual([]);
  });

  test('여러 줄 붙여넣기(text.edit + split×N 트랜잭션) → 줄마다 문단으로 나뉘고 Undo 1회로 원문 복귀', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await openDeck(page);
    await startTitleEditing(page);
    const editor = page.getByTestId('pptx-inline-editor');

    // "제|목" 위치에 "가\n나" 줄바꿈 포함 붙여넣기 — 두 문단으로 나뉜다.
    await editor.evaluate((element) => {
      const area = element as HTMLTextAreaElement;
      area.focus();
      area.setSelectionRange(1, 1);
      const clipboard = new DataTransfer();
      clipboard.setData('text/plain', '가\n나');
      area.dispatchEvent(new ClipboardEvent('paste', { clipboardData: clipboard, bubbles: true, cancelable: true }));
    });

    await expect(editor).toHaveValue('나목');
    await expect(page.locator('[data-editing-paragraph="1"]')).toHaveCount(1);
    await expect(shape4(page).getByTestId('pptx-paragraph-0')).toHaveText('제가');
    await expect(shape4(page).getByTestId('pptx-paragraph-2')).toHaveText('굵게 일반');
    await page.keyboard.press('Escape');
    await expect(editor).toHaveCount(0);

    const saved = await saveDeck(page);
    const savedSlide = zipText(saved, 'ppt/slides/slide3.xml');
    const paragraphs = pptxShapeParagraphXmls(savedSlide, '4');
    expect(paragraphs).toHaveLength(3);
    expect(pptxShapeParagraphRuns(savedSlide, '4')[0]?.map((run) => run.text)).toEqual(['제가']);
    expect(pptxShapeParagraphRuns(savedSlide, '4')[1]?.map((run) => run.text)).toEqual(['나목']);
    expect(paragraphs[2]).toBe(pptxShapeParagraphXmls(ORIGINAL_SLIDE, '4')[1]);

    // 복수 op(텍스트 편집 + 분할)가 한 트랜잭션 — Undo 1회로 원문 2문단 복구.
    await expect(page.getByTestId('btn-undo')).toBeEnabled();
    await page.getByTestId('btn-undo').click();
    await expectShape4Paragraphs(page, ['제목', '굵게 일반']);
    await expect(page.getByTestId('btn-undo')).toBeDisabled();

    const savedAfterUndo = await saveDeck(page);
    expect(zipText(savedAfterUndo, 'ppt/slides/slide3.xml')).toBe(ORIGINAL_SLIDE);

    expect(pageErrors).toEqual([]);
  });
});
