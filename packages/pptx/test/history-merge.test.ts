/**
 * R1.1 — PPTX 세션에서 히스토리 병합 체인(T1/T2/T4/T5/T7) + 라벨·targetRef·저장 경계.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { PptxDocument } from '@pkpilot0026/pptx';

const INPUT = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);
const typing = (overrides: Record<string, unknown> = {}) => ({
  label: '텍스트 입력',
  mergeKey: 'typing:pptx:shape2',
  targetRef: 'R1',
  ...overrides,
});

function textSet(doc: PptxDocument, text: string, history?: Record<string, unknown>) {
  return doc.execute({
    functionId: 'pptx.text.set',
    request: { slideIndex: 1, shapeId: '2', paragraphIndex: 0, runIndex: 0, text },
    ...(history ? { history } : {}),
  });
}

describe('R1.1 PPTX 히스토리 병합', () => {
  it('같은 functionId·mergeKey·targetRef 연속 타이핑은 Undo 1단계(operationCount 2)', async () => {
    const doc = PptxDocument.open(INPUT);
    const base = doc.revision.revision;
    expect((await textSet(doc, 'A1', typing())).ok).toBe(true);
    expect((await textSet(doc, 'A2', typing())).ok).toBe(true);
    expect(doc.historyState().undoDepth).toBe(1);
    expect(doc.historyState().undoLabel).toBe('텍스트 입력');
    const undo = doc.undo();
    expect(undo.ok).toBe(true);
    expect(undo.revisionAfter).toBe(base);
    expect(undo.label).toBe('텍스트 입력');
  });

  it('export()(저장)가 체인을 닫는다 — 저장 후 첫 편집이 저장 전 단위와 병합되지 않는다', async () => {
    const doc = PptxDocument.open(INPUT);
    await textSet(doc, 'A1', typing());
    await doc.export();
    const savedRevision = doc.revision.revision;
    await textSet(doc, 'A2', typing());
    expect(doc.historyState().undoDepth).toBe(2);
    const undo = doc.undo();
    expect(undo.revisionAfter).toBe(savedRevision);
    expect(doc.markSaved).toBeTypeOf('function');
  });

  it('breakChain·targetRef 변경·실패/No-op이 규칙대로 동작한다', async () => {
    const doc = PptxDocument.open(INPUT);
    await textSet(doc, 'A1', typing());
    await textSet(doc, 'B1', typing({ breakChain: true }));
    expect(doc.historyState().undoDepth).toBe(2);
    await textSet(doc, 'B2', typing()); // B와 병합
    expect(doc.historyState().undoDepth).toBe(2);
    // 실패(잘못된 슬라이드)는 체인을 닫지 않는다.
    const failed = await doc.execute({
      functionId: 'pptx.text.set',
      request: { slideIndex: 99, shapeId: '2', paragraphIndex: 0, runIndex: 0, text: 'X' },
      history: typing(),
    });
    expect(failed.ok).toBe(false);
    await textSet(doc, 'B3', typing()); // 계속 B 단위
    expect(doc.historyState().undoDepth).toBe(2);
    // targetRef 변경 → 새 단위
    await textSet(doc, 'C1', typing({ targetRef: 'R2' }));
    expect(doc.historyState().undoDepth).toBe(3);
  });
});
