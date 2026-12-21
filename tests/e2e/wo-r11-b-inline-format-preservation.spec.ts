import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { docxParagraphRuns, docxParagraphXml, pptxShapeParagraphRuns, zipText } from './ooxml-format';

/**
 * R1.1 서식 보존 교정 — 초설이 독립 감사 Major 후속 수용 기준.
 *
 * 혼합 서식 문단(복수 런: 굵게·기울임·색상·밑줄·하이퍼링크 등)에서 **실제 Workbench UI 경로**로
 * 한 글자 편집 → 저장(Ctrl+S download) → 재개방 후 미편집 런 서식이 그대로 남는지 결정적으로
 * 증명한다. UI가 최소 변경 구간만 `docx.text.edit`/`pptx.text.edit`에 보내고, 엔진이 범위 밖
 * 런을 원문 그대로 다시 쓰는지 저장 파일의 XML을 직접 파싱해 확인한다.
 *
 * OS 실제 한글 IME·Desktop G10은 이 환경에 없어 NOT RUN이다(조합 키보드 입력이 아니라 값
 * 치환으로 한 글자를 바꾼다).
 */
const here = dirname(fileURLToPath(import.meta.url));
const DOCX = resolve(here, '../../fixtures/docx/complex-report.docx');
const PPTX = resolve(here, '../../fixtures/pptx/complex-deck.pptx');
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';

const DOCX_MIXED_TEXT =
  'This paragraph mixes runs with different formats, an external link, and a REPLACE_ME_DOCX target run.';
const PPTX_SHAPE3_TEXT = 'Sprint 32 — OPC layer keeps every untouched part byte-identical.';
const PPTX_SHAPE4_TEXT = 'Target run: REPLACE_ME_RUN (paragraph 1, run 1)';

async function openBuffer(page: Page, kind: 'pptx' | 'docx', name: string, bytes: Uint8Array): Promise<void> {
  await page.getByTestId('file-input').setInputFiles({
    name,
    mimeType: kind === 'pptx' ? PPTX_MIME : DOCX_MIME,
    buffer: Buffer.from(bytes),
  });
  await expect(page.getByTestId('pane-preview')).toHaveAttribute('data-kind', kind);
}

function saveState(page: Page) {
  return page.getByTestId('save-state');
}

test.describe('R1.1 서식 보존 — DOCX 혼합 서식 문단 UI 편집', () => {
  test('한 글자 편집 → 저장 → 재개방 후 미편집 런의 굵게·기울임·색상·하이퍼링크·밑줄 서식이 유지된다', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await page.goto('/');
    await openBuffer(page, 'docx', 'complex-report.docx', new Uint8Array(readFileSync(DOCX)));
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 11개 · 표 1개');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 1번 문단은 굵게·기울임+빨강·하이퍼링크·굵게+밑줄이 섞인 7런 문단이다.
    const paragraph = page.getByTestId('docx-paragraph-1');
    await expect(paragraph).toHaveText(DOCX_MIXED_TEXT);
    await paragraph.dblclick();
    const editor = page.getByTestId('docx-inline-editor');
    await expect(editor).toHaveValue(DOCX_MIXED_TEXT);

    // 기울임+색상 런 안의 한 글자('r' → 'R')만 바꾼다.
    const after = DOCX_MIXED_TEXT.replace('runs with different formats', 'Runs with different formats');
    await editor.fill(after);
    // blur 커밋 — 다른 문단 클릭.
    await page.getByTestId('docx-paragraph-2').click();
    await expect(page.getByTestId('status-notice')).toContainText('문단 편집');
    await expect(paragraph).toHaveText(after);
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    // 저장(Ctrl+S) — 브라우저 다운로드 경로로 실제 저장 파일을 받는다.
    const downloadPromise = page.waitForEvent('download');
    await page.keyboard.press('Control+s');
    const download = await downloadPromise;
    expect(download.suggestedFilename()).toBe('complex-report.docx');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
    const savedPath = await download.path();
    if (savedPath === null) throw new Error('저장 파일 경로가 없다');
    const savedBytes = new Uint8Array(readFileSync(savedPath));

    // 저장된 .docx XML 직접 파싱 — 미편집 런의 rPr와 하이퍼링크 래퍼가 그대로다.
    const originalXml = zipText(new Uint8Array(readFileSync(DOCX)), 'word/document.xml');
    const savedXml = zipText(savedBytes, 'word/document.xml');
    const originalRuns = docxParagraphRuns(originalXml, 1);
    const savedRuns = docxParagraphRuns(savedXml, 1);

    expect(originalRuns.map((run) => run.text)).toEqual([
      'This paragraph mixes ',
      'runs with different formats',
      ', an ',
      'external link',
      ', and a ',
      'REPLACE_ME_DOCX',
      ' target run.',
    ]);
    // 편집한 런은 같은 rPr(기울임+빨강) 그대로, 다른 런들의 rPr도 전부 그대로다.
    expect(savedRuns.map((run) => run.rPr)).toEqual(originalRuns.map((run) => run.rPr));
    expect(savedRuns.map((run) => run.text)).toEqual([
      'This paragraph mixes ',
      'Runs with different formats',
      ', an ',
      'external link',
      ', and a ',
      'REPLACE_ME_DOCX',
      ' target run.',
    ]);
    expect(savedRuns.map((run) => run.text).join('')).toBe(after);
    expect(savedRuns[0]?.rPr).toContain('<w:b/>');
    expect(savedRuns[1]?.rPr).toContain('<w:i/>');
    expect(savedRuns[1]?.rPr).toContain('<w:color w:val="C00000"/>');
    expect(savedRuns[3]?.rPr).toContain('<w:rStyle w:val="Hyperlink"/>');
    expect(savedRuns[5]?.rPr).toContain('<w:b/>');
    expect(savedRuns[5]?.rPr).toContain('<w:u w:val="single"/>');
    expect(docxParagraphXml(savedXml, 1)).toMatch(/<w:hyperlink\b[^>]*r:id="[^"]+"/);

    // 재개방 — 저장한 파일을 UI로 다시 열어 편집 결과가 그대로 보인다.
    await openBuffer(page, 'docx', 'complex-report.docx', savedBytes);
    await expect(page.getByTestId('docx-preview-note')).toContainText('문단 11개 · 표 1개');
    await expect(page.getByTestId('docx-paragraph-1')).toHaveText(after);
    await expect(page.getByTestId('docx-paragraph-1')).not.toHaveText(DOCX_MIXED_TEXT);
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    expect(pageErrors).toEqual([]);
  });
});

test.describe('R1.1 서식 보존 — PPTX 혼합 서식 문단 UI 편집', () => {
  test('한 글자 편집 → 저장 → 재개방 후 미편집 런의 굵게·색상·기울임·밑줄 서식이 유지된다', async ({ page }) => {
    const pageErrors: string[] = [];
    page.on('pageerror', (error) => pageErrors.push(error.message));

    await page.goto('/');
    await openBuffer(page, 'pptx', 'complex-deck.pptx', new Uint8Array(readFileSync(PPTX)));
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    // 3번 슬라이드 — 도형 3은 5런 문단(굵게 파랑·굵게 빨강·일반 회색·기울임+밑줄·일반),
    // 도형 4는 3런 문단(일반·굵게 초록·일반)이다.
    await page.getByTestId('office-group-3').click();
    const shape3 = page.getByTestId('slide-item-3');
    const shape4 = page.getByTestId('slide-item-4');
    await expect(shape3).toContainText(PPTX_SHAPE3_TEXT);
    await expect(shape4).toContainText(PPTX_SHAPE4_TEXT);

    // 도형 3 — 기울임+밑줄 런 안의 한 글자('e' → 'E')만 바꾼다.
    await shape3.dblclick();
    const editor = page.getByTestId('pptx-inline-editor');
    await expect(editor).toHaveValue(PPTX_SHAPE3_TEXT);
    const after3 = PPTX_SHAPE3_TEXT.replace('every untouched part', 'Every untouched part');
    await editor.fill(after3);
    // R1.1 M-2 — Enter는 문단 분할이 되었으므로 커밋은 바깥 클릭(blur)으로 한다(한 문단 1글자 편집 시나리오 그대로).
    await page.getByTestId('pptx-preview-note').click();
    await expect(editor).toHaveCount(0);
    await expect(shape3).toContainText('Every untouched part');
    await expect(page.getByTestId('status-notice')).toContainText('텍스트 편집');

    // 도형 4 — 일반 런 안의 한 글자(':' → '!')만 바꾼다.
    await shape4.dblclick();
    await expect(editor).toHaveValue(PPTX_SHAPE4_TEXT);
    const after4 = PPTX_SHAPE4_TEXT.replace('Target run: ', 'Target run! ');
    await editor.fill(after4);
    await page.getByTestId('pptx-preview-note').click();
    await expect(editor).toHaveCount(0);
    await expect(shape4).toContainText('Target run! ');
    await expect(saveState(page)).toHaveAttribute('data-state', 'dirty');

    // 저장(Ctrl+S) — 실제 저장 파일을 받아 XML을 직접 파싱한다.
    const downloadPromise = page.waitForEvent('download');
    await page.keyboard.press('Control+s');
    const download = await downloadPromise;
    expect(download.suggestedFilename()).toBe('complex-deck.pptx');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');
    const savedPath = await download.path();
    if (savedPath === null) throw new Error('저장 파일 경로가 없다');
    const savedBytes = new Uint8Array(readFileSync(savedPath));

    const originalSlide = zipText(new Uint8Array(readFileSync(PPTX)), 'ppt/slides/slide3.xml');
    const savedSlide = zipText(savedBytes, 'ppt/slides/slide3.xml');

    const original3 = pptxShapeParagraphRuns(originalSlide, '3')[0] as Array<{ text: string; rPr: string }>;
    const saved3 = pptxShapeParagraphRuns(savedSlide, '3')[0] as Array<{ text: string; rPr: string }>;
    expect(original3.map((run) => run.text)).toEqual([
      'Sprint ',
      '32',
      ' — OPC layer keeps ',
      'every untouched part',
      ' byte-identical.',
    ]);
    expect(saved3.map((run) => run.rPr)).toEqual(original3.map((run) => run.rPr));
    expect(saved3.map((run) => run.text)).toEqual([
      'Sprint ',
      '32',
      ' — OPC layer keeps ',
      'Every untouched part',
      ' byte-identical.',
    ]);
    expect(saved3.map((run) => run.text).join('')).toBe(after3);
    expect(saved3[0]?.rPr).toContain('1F4E79');
    expect(saved3[1]?.rPr).toContain('C00000');
    expect(saved3[3]?.rPr).toContain('i="1"');
    expect(saved3[3]?.rPr).toContain('u="sng"');
    expect(saved3[4]?.rPr).toContain('0B1B33');

    const original4 = pptxShapeParagraphRuns(originalSlide, '4')[0] as Array<{ text: string; rPr: string }>;
    const saved4 = pptxShapeParagraphRuns(savedSlide, '4')[0] as Array<{ text: string; rPr: string }>;
    expect(saved4.map((run) => run.rPr)).toEqual(original4.map((run) => run.rPr));
    expect(saved4.map((run) => run.text)).toEqual(['Target run! ', 'REPLACE_ME_RUN', ' (paragraph 1, run 1)']);
    expect(saved4[1]?.rPr).toContain('b="1"');
    expect(saved4[1]?.rPr).toContain('2E7D32');
    expect(saved4.map((run) => run.text).join('')).toBe(after4);

    // 재개방 — 저장한 파일을 UI로 다시 열어 편집 결과가 그대로 보인다.
    await openBuffer(page, 'pptx', 'complex-deck.pptx', savedBytes);
    await page.getByTestId('office-group-3').click();
    await expect(page.getByTestId('slide-item-3')).toContainText('Every untouched part');
    await expect(page.getByTestId('slide-item-4')).toContainText('Target run! ');
    await expect(saveState(page)).toHaveAttribute('data-state', 'saved');

    expect(pageErrors).toEqual([]);
  });
});
