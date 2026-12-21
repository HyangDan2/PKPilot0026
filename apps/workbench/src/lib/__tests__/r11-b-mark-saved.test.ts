/**
 * R1.1 m-3 · D-7 — PPTX·DOCX 저장 경계(`doc.markSaved()`)와 인라인 편집 mergeKey 분리 테스트.
 *
 * 인라인 타이핑은 같은 `mergeKey`의 연속 `*.text.edit`를 하나의 Undo 단위로 병합한다.
 * 저장이 커널 `markSaved()`를 부르면 열린 병합 체인이 닫혀, 저장 뒤 첫 편집이 저장 전
 * 단위와 합쳐지지 않고 별도 Undo 단계가 된다(D-7 "저장 경계에서 체인 종료").
 * App의 PPTX·DOCX 저장 성공 경로(`saveOfficeNow`)가 이 `OfficeDocument.markSaved()`를 부른다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import type { HistoryOptions } from '@pkpilot0026/contracts';

import { docxTextCommitOp } from '../docx-edit';
import { openOfficeDocument } from '../office';
import type { OfficeDocument } from '../office';
import { applyOfficeEdit } from '../office-edit';
import { textCommitOps } from '../pptx-edit';

const fixture = (path: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../../../fixtures/${path}`, import.meta.url))));

const PPTX = fixture('pptx/complex-deck.pptx');
const DOCX = fixture('docx/complex-report.docx');

async function undoDepthOf(doc: OfficeDocument): Promise<number> {
  const state = await doc.execute(`${doc.kind}.history.state`, {});
  if (!state.ok) throw new Error('history.state failed');
  return (state.value as { undoDepth: number }).undoDepth;
}

async function editPptxParagraph(doc: OfficeDocument, before: string, after: string, history: HistoryOptions): Promise<void> {
  const op = textCommitOps({ slideIndex: 1, shapeId: '2', paragraphCount: 1 }, before, after)[0];
  if (op === undefined) throw new Error('op missing');
  const result = await applyOfficeEdit(doc, null, op.functionId, op.request, history);
  expect(result.ok).toBe(true);
}

async function editDocxParagraph(doc: OfficeDocument, before: string, after: string, history: HistoryOptions): Promise<void> {
  const op = docxTextCommitOp('word/document.xml', 2, before, after);
  if (op === null) throw new Error('op missing');
  const result = await applyOfficeEdit(doc, null, op.functionId, op.request, history);
  expect(result.ok).toBe(true);
}

describe('D-7 — 인라인 편집 mergeKey는 같은 세션의 연속 편집을 한 Undo 단위로 묶는다', () => {
  it('PPTX: 같은 문단 연속 편집 2회 → undoDepth 1, undo 1번이면 원문 복귀', async () => {
    const doc = await openOfficeDocument(PPTX, 'complex-deck.pptx', 'pptx');
    const original = doc.shapes(0).find((shape) => shape.shapeId === '2')?.text as string;
    const history = (first: boolean): HistoryOptions => ({
      label: '텍스트 편집',
      targetRef: 'pptx:1:2:p:0',
      mergeKey: 'pptx:text:1:2:0',
      coalesce: true,
      ...(first ? { breakChain: true } : {}),
    });

    await editPptxParagraph(doc, original, '첫 입력', history(true));
    await editPptxParagraph(doc, '첫 입력', '첫 입력과 이어 쓰기', history(false));
    expect(await undoDepthOf(doc)).toBe(1);
    expect(doc.shapes(0).find((shape) => shape.shapeId === '2')?.text).toBe('첫 입력과 이어 쓰기');

    await doc.execute('pptx.history.undo', {});
    expect(doc.shapes(0).find((shape) => shape.shapeId === '2')?.text).toBe(original);
  });

  it('DOCX: 같은 문단 연속 편집 2회 → undoDepth 1, undo 1번이면 원문 복귀', async () => {
    const doc = await openOfficeDocument(DOCX, 'complex-report.docx', 'docx');
    const original = doc.bodyParagraphs()[2]?.text as string;
    const history = (first: boolean): HistoryOptions => ({
      label: '문단 편집',
      targetRef: 'docx:word/document.xml:p:2',
      mergeKey: 'docx:text:word/document.xml:2',
      coalesce: true,
      ...(first ? { breakChain: true } : {}),
    });

    await editDocxParagraph(doc, original, '첫 편집', history(true));
    await editDocxParagraph(doc, '첫 편집', '첫 편집 뒤 연속', history(false));
    expect(await undoDepthOf(doc)).toBe(1);

    await doc.execute('docx.history.undo', {});
    expect(doc.bodyParagraphs()[2]?.text).toBe(original);
  });
});

describe('m-3 — markSaved()가 저장 경계에서 병합 체인을 닫는다', () => {
  it('PPTX: markSaved 뒤 같은 mergeKey 편집은 별도 Undo 단위가 된다', async () => {
    const doc = await openOfficeDocument(PPTX, 'complex-deck.pptx', 'pptx');
    const original = doc.shapes(0).find((shape) => shape.shapeId === '2')?.text as string;
    const history = (first: boolean): HistoryOptions => ({
      label: '텍스트 편집',
      targetRef: 'pptx:1:2:p:0',
      mergeKey: 'pptx:text:1:2:0',
      coalesce: true,
      ...(first ? { breakChain: true } : {}),
    });

    await editPptxParagraph(doc, original, '저장 전 1', history(true));
    await editPptxParagraph(doc, '저장 전 1', '저장 전 2', history(false));
    expect(await undoDepthOf(doc)).toBe(1);

    // 저장 성공 — App.saveOfficeNow가 부르는 커널 저장 경계.
    doc.markSaved();
    expect(await undoDepthOf(doc)).toBe(1);

    // 저장 뒤 첫 편집은 같은 mergeKey라도 저장 전 단위와 합쳐지지 않는다.
    await editPptxParagraph(doc, '저장 전 2', '저장 뒤 편집', history(false));
    expect(await undoDepthOf(doc)).toBe(2);
    expect(doc.shapes(0).find((shape) => shape.shapeId === '2')?.text).toBe('저장 뒤 편집');

    await doc.execute('pptx.history.undo', {});
    expect(doc.shapes(0).find((shape) => shape.shapeId === '2')?.text).toBe('저장 전 2');

    await doc.execute('pptx.history.undo', {});
    expect(doc.shapes(0).find((shape) => shape.shapeId === '2')?.text).toBe(original);
  });

  it('DOCX: markSaved 뒤 같은 mergeKey 편집은 별도 Undo 단위가 된다', async () => {
    const doc = await openOfficeDocument(DOCX, 'complex-report.docx', 'docx');
    const original = doc.bodyParagraphs()[2]?.text as string;
    const history = (first: boolean): HistoryOptions => ({
      label: '문단 편집',
      targetRef: 'docx:word/document.xml:p:2',
      mergeKey: 'docx:text:word/document.xml:2',
      coalesce: true,
      ...(first ? { breakChain: true } : {}),
    });

    await editDocxParagraph(doc, original, '저장 전 1', history(true));
    await editDocxParagraph(doc, '저장 전 1', '저장 전 2', history(false));
    expect(await undoDepthOf(doc)).toBe(1);

    doc.markSaved();

    await editDocxParagraph(doc, '저장 전 2', '저장 뒤 편집', history(false));
    expect(await undoDepthOf(doc)).toBe(2);
    expect(doc.bodyParagraphs()[2]?.text).toBe('저장 뒤 편집');

    await doc.execute('docx.history.undo', {});
    expect(doc.bodyParagraphs()[2]?.text).toBe('저장 전 2');

    await doc.execute('docx.history.undo', {});
    expect(doc.bodyParagraphs()[2]?.text).toBe(original);
  });

  it('breakChain 경계(편집 세션 전환)도 같은 mergeKey를 분리한다', async () => {
    const doc = await openOfficeDocument(PPTX, 'complex-deck.pptx', 'pptx');
    const original = doc.shapes(0).find((shape) => shape.shapeId === '2')?.text as string;
    const history = (breakChain: boolean): HistoryOptions => ({
      label: '텍스트 편집',
      targetRef: 'pptx:1:2:p:0',
      mergeKey: 'pptx:text:1:2:0',
      coalesce: true,
      breakChain,
    });
    await editPptxParagraph(doc, original, '세션 1', history(true));
    await editPptxParagraph(doc, '세션 1', '세션 2', history(true));
    expect(await undoDepthOf(doc)).toBe(2);
  });
});
