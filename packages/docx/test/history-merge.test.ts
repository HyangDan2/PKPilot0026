/**
 * R1.1 — DOCX 세션에서 히스토리 병합 체인(T1/T2/T4/T5/T7) + 라벨·targetRef·저장 경계.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { DocxDocument } from '@pkpilot0026/docx';

const INPUT = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/docx/complex-report.docx', import.meta.url))),
);
const typing = (overrides: Record<string, unknown> = {}) => ({
  label: '텍스트 입력',
  mergeKey: 'typing:docx:p2',
  targetRef: 'R1',
  ...overrides,
});

function textSet(doc: DocxDocument, text: string, history?: Record<string, unknown>) {
  return doc.execute({
    functionId: 'docx.text.set',
    request: { kind: 'paragraph', paragraphIndex: 2, runIndex: 0, text },
    ...(history ? { history } : {}),
  });
}

describe('R1.1 DOCX 히스토리 병합', () => {
  it('같은 functionId·mergeKey·targetRef 연속 타이핑은 Undo 1단계(operationCount 2)', async () => {
    const doc = DocxDocument.open(INPUT);
    const base = doc.revision.revision;
    expect((await textSet(doc, 'A1', typing())).ok).toBe(true);
    expect((await textSet(doc, 'A2', typing())).ok).toBe(true);
    expect(doc.historyState().undoDepth).toBe(1);
    expect(doc.historyState().undoLabel).toBe('텍스트 입력');
    const steps = doc.historySteps();
    expect(steps[steps.length - 1]!.operationCount).toBe(2);
    const undo = doc.undo();
    expect(undo.ok).toBe(true);
    expect(undo.revisionAfter).toBe(base);
    expect(undo.label).toBe('텍스트 입력');
  });

  it('export()(저장)·markSaved()가 체인을 닫는다', async () => {
    const doc = DocxDocument.open(INPUT);
    await textSet(doc, 'A1', typing());
    doc.markSaved();
    const savedRevision = doc.revision.revision;
    await textSet(doc, 'A2', typing());
    expect(doc.historyState().undoDepth).toBe(2);
    const undo = doc.undo();
    expect(undo.revisionAfter).toBe(savedRevision);
    // export 경유도 동일
    await textSet(doc, 'A3', typing());
    await doc.export();
    const saved2 = doc.revision.revision;
    await textSet(doc, 'A4', typing());
    expect(doc.historyState().undoDepth).toBe(3);
    expect(doc.undo().revisionAfter).toBe(saved2);
  });

  it('breakChain·targetRef 변경·실패/No-op이 규칙대로 동작한다', async () => {
    const doc = DocxDocument.open(INPUT);
    await textSet(doc, 'A1', typing());
    await textSet(doc, 'B1', typing({ breakChain: true }));
    expect(doc.historyState().undoDepth).toBe(2);
    await textSet(doc, 'B2', typing());
    expect(doc.historyState().undoDepth).toBe(2);
    const failed = await doc.execute({
      functionId: 'docx.text.set',
      request: { kind: 'paragraph', paragraphIndex: 99, runIndex: 0, text: 'X' },
      history: typing(),
    });
    expect(failed.ok).toBe(false);
    await textSet(doc, 'B3', typing());
    expect(doc.historyState().undoDepth).toBe(2);
    await textSet(doc, 'C1', typing({ targetRef: 'R2' }));
    expect(doc.historyState().undoDepth).toBe(3);
  });

  it('트랜잭션 커밋 step에 history 메타가 실린다', async () => {
    const doc = DocxDocument.open(INPUT);
    const tx = doc.transactionBegin();
    const apply = await doc.execute({
      functionId: 'docx.transaction.apply',
      request: { transactionId: tx.transactionId, functionId: 'docx.paragraph.setText', request: { index: 2, text: 'TX' } },
    });
    expect(apply.ok).toBe(true);
    const commit = await doc.execute({
      functionId: 'docx.transaction.commit',
      request: { transactionId: tx.transactionId },
      history: { label: '트랜잭션 커밋' },
    });
    expect(commit.ok).toBe(true);
    const steps = doc.historySteps();
    expect(steps[steps.length - 1]!.label).toBe('트랜잭션 커밋');
  });
});
