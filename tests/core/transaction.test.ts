/**
 * WO-0003A — 배치 원자성(A305) · 트랜잭션/Undo/Redo(A306).
 *
 * | 요구 | 이 파일의 검사 |
 * | --- | --- |
 * | Atomic Batch 실패 시 전체 Rollback | all-or-nothing: 한 명령 실패 → 문서·리비전 원복 |
 * | 성공한 변경만 Commit | 트랜잭션 apply 실패가 앞선 스테이징을 훼손하지 않는다 |
 * | Undo/Redo는 유효한 상태 복원 | 커밋 1회 = Undo 1단계, redo로 재적용 |
 * | Stale Revision 거부 | 트랜잭션 중 외부 변경·expectedRevision 불일치 |
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { DocxDocument } from '@pkpilot0026/docx';
import { PptxDocument } from '@pkpilot0026/pptx';
import { buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';

const PPTX = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);
const DOCX = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../fixtures/docx/complex-report.docx', import.meta.url))),
);

describe('A305 — 배치 원자성', () => {
  it('all-or-nothing: 한 명령이 실패하면 전체를 되돌리고 건너뛴 명령을 보고한다', () => {
    const doc = PptxDocument.open(PPTX);
    const result = doc.batchExecute({
      batchId: 'gate-a3-rollback',
      operations: [
        {
          operationId: 'set-text',
          functionId: 'pptx.text.set',
          request: { slideIndex: 3, shapeId: '2', paragraphIndex: 0, runIndex: 0, text: 'BATCH_TEXT' },
        },
        { operationId: 'bad-slide', functionId: 'pptx.slide.delete', request: { slideIndex: 99 } },
        {
          operationId: 'never',
          functionId: 'pptx.shape.setGeometry',
          request: { slideIndex: 2, shapeId: '3', y: 42 },
        },
      ],
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.committed).toBe(false);
    expect(result.value.results.map((entry) => entry.ok)).toEqual([true, false, false]);
    expect(result.value.skipped).toEqual(['never']);
    expect(result.value.changedParts).toEqual([]);
    expect(result.value.revisionAfter).toBe(result.value.revisionBefore);
    expect(doc.findRuns('BATCH_TEXT')).toHaveLength(0);
    expect(buildManifest(unzipMap(doc.save()))).toEqual(buildManifest(unzipMap(PPTX)));
  });

  it('best-effort: 성공한 변경만 남기고 실패를 보고한다', () => {
    const doc = DocxDocument.open(DOCX);
    const result = doc.batchExecute({
      atomicity: 'best-effort',
      operations: [
        { operationId: 'p1', functionId: 'docx.paragraph.insert', request: { index: 1, text: 'BATCH_OK' } },
        { operationId: 'bad', functionId: 'docx.paragraph.setText', request: { index: 999, text: 'x' } },
        { operationId: 'p2', functionId: 'docx.paragraph.insert', request: { text: 'BATCH_LAST' } },
      ],
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.committed).toBe(true);
    expect(result.value.results.map((entry) => entry.ok)).toEqual([true, false, true]);
    expect(result.value.changedParts).toEqual(['word/document.xml']);
    const reopened = DocxDocument.open(doc.save());
    expect(reopened.paragraphs().some((paragraph) => paragraph.text === 'BATCH_OK')).toBe(true);
    expect(reopened.paragraphs().some((paragraph) => paragraph.text === 'BATCH_LAST')).toBe(true);
  });

  it('같은 객체/파트를 두 번 건드리는 배치는 BATCH_CONFLICT로 거부한다', () => {
    const doc = PptxDocument.open(PPTX);
    const byObject = doc.batchExecute({
      conflictScope: 'object',
      operations: [
        { operationId: 'a', functionId: 'pptx.shape.setGeometry', request: { slideIndex: 2, shapeId: '3', y: 1 } },
        { operationId: 'b', functionId: 'pptx.shape.setGeometry', request: { slideIndex: 2, shapeId: '3', y: 2 } },
      ],
    });
    expect(byObject.ok).toBe(true);
    if (!byObject.ok) return;
    expect(byObject.value.committed).toBe(false);
    expect(byObject.value.results.every((entry) => !entry.ok)).toBe(true);
    for (const entry of byObject.value.results) {
      if (!entry.ok) expect(entry.error.code).toBe('BATCH_CONFLICT');
    }

    const byPart = doc.batchExecute({
      conflictScope: 'part',
      operations: [
        {
          operationId: 'a',
          functionId: 'pptx.text.set',
          request: { slideIndex: 3, shapeId: '2', paragraphIndex: 0, runIndex: 0, text: 'A' },
        },
        {
          operationId: 'b',
          functionId: 'pptx.text.set',
          request: { slideIndex: 3, shapeId: '2', paragraphIndex: 0, runIndex: 1, text: 'B' },
        },
      ],
    });
    expect(byPart.ok && byPart.value.committed).toBe(false);
    expect(buildManifest(unzipMap(doc.save()))).toEqual(buildManifest(unzipMap(PPTX)));
  });

  it('배치 하나는 Undo 한 단계다', () => {
    const doc = DocxDocument.open(DOCX);
    const before = buildManifest(unzipMap(DOCX));
    const result = doc.batchExecute({
      operations: [
        { operationId: 'a', functionId: 'docx.paragraph.insert', request: { index: 1, text: 'UNDO_ONE' } },
        { operationId: 'b', functionId: 'docx.paragraph.insert', request: { text: 'UNDO_TWO' } },
      ],
    });
    expect(result.ok && result.value.committed).toBe(true);
    expect(doc.historyState().undoDepth).toBe(1);
    const undo = doc.undo();
    expect(undo.ok).toBe(true);
    expect(buildManifest(unzipMap(doc.save()))).toEqual(before);
    const redo = doc.redo();
    expect(redo.ok).toBe(true);
    expect(buildManifest(unzipMap(doc.save()))).not.toEqual(before);
  });
});

describe('A306 — 트랜잭션', () => {
  it('스테이징은 커밋 전 문서 상태·Undo에 반영되지 않고, 커밋이 한 단위가 된다', async () => {
    const doc = PptxDocument.open(PPTX);
    const before = buildManifest(unzipMap(PPTX));
    const begin = await doc.execute({ functionId: 'pptx.transaction.begin', request: {} });
    expect(begin.ok).toBe(true);
    const transactionId = (begin.value as { transactionId: string }).transactionId;

    const applied = await doc.execute({
      functionId: 'pptx.transaction.apply',
      request: {
        transactionId,
        operationId: 'first',
        functionId: 'pptx.text.set',
        request: { slideIndex: 3, shapeId: '2', paragraphIndex: 0, runIndex: 0, text: 'TX_TEXT' },
      },
    });
    expect(applied.ok).toBe(true);
    // Undo는 커밋된 단위만 다룬다.
    expect(doc.historyState().undoDepth).toBe(0);
    expect(doc.undo().ok).toBe(false);

    const status = await doc.execute({ functionId: 'pptx.transaction.status', request: { transactionId } });
    expect(status.ok).toBe(true);
    if (status.ok) {
      const value = status.value as { state: string; stagedCount: number; changedParts: string[] };
      expect(value.state).toBe('open');
      expect(value.stagedCount).toBe(1);
      expect(value.changedParts).toEqual(['ppt/slides/slide3.xml']);
    }

    const committed = await doc.execute({ functionId: 'pptx.transaction.commit', request: { transactionId } });
    expect(committed.ok).toBe(true);
    expect(doc.historyState().undoDepth).toBe(1);
    const undo = doc.undo();
    expect(undo.ok).toBe(true);
    expect(buildManifest(unzipMap(doc.save()))).toEqual(before);
    expect(doc.findRuns('TX_TEXT')).toHaveLength(0);
    expect(doc.redo().ok).toBe(true);
    expect(doc.findRuns('TX_TEXT')).toHaveLength(1);
  });

  it('실패한 apply는 성공으로 바뀌지 않고 앞선 스테이징을 유지한다', async () => {
    const doc = DocxDocument.open(DOCX);
    const begin = await doc.execute({ functionId: 'docx.transaction.begin', request: {} });
    const transactionId = (begin.value as { transactionId: string }).transactionId;
    const ok = await doc.execute({
      functionId: 'docx.transaction.apply',
      request: {
        transactionId,
        operationId: 'ok',
        functionId: 'docx.paragraph.insert',
        request: { index: 1, text: 'STAGED' },
      },
    });
    expect(ok.ok).toBe(true);
    const failed = await doc.execute({
      functionId: 'docx.transaction.apply',
      request: {
        transactionId,
        operationId: 'failed',
        functionId: 'docx.paragraph.setText',
        request: { index: 999, text: 'x' },
      },
    });
    expect(failed.ok).toBe(false);
    if (!failed.ok) expect(failed.error.code).toBe('TARGET_NOT_FOUND');
    expect(doc.paragraphs().some((paragraph) => paragraph.text === 'STAGED')).toBe(true);
    const status = doc.transactionStatus({ transactionId }) as {
      stagedCount: number;
      failedCount: number;
      state: string;
    };
    expect(status.stagedCount).toBe(2);
    expect(status.failedCount).toBe(1);
    expect(status.state).toBe('open');
    const commit = await doc.execute({ functionId: 'docx.transaction.commit', request: { transactionId } });
    expect(commit.ok).toBe(true);
    if (commit.ok) expect((commit.value as { failedOperations: number }).failedOperations).toBe(1);
    expect(DocxDocument.open(doc.save()).paragraphs().some((paragraph) => paragraph.text === 'STAGED')).toBe(true);
  });

  it('abort는 시작 상태를 복원한다(바이트 동일)', async () => {
    const doc = PptxDocument.open(PPTX);
    const begin = await doc.execute({ functionId: 'pptx.transaction.begin', request: {} });
    const transactionId = (begin.value as { transactionId: string }).transactionId;
    await doc.execute({
      functionId: 'pptx.transaction.apply',
      request: {
        transactionId,
        functionId: 'pptx.slide.delete',
        request: { slideIndex: 1 },
      },
    });
    expect(doc.slides()).toHaveLength(4);
    const aborted = await doc.execute({ functionId: 'pptx.transaction.abort', request: { transactionId } });
    expect(aborted.ok).toBe(true);
    expect(doc.slides()).toHaveLength(5);
    expect(doc.export).toBeDefined();
    expect(buildManifest(unzipMap(doc.save()))).toEqual(buildManifest(unzipMap(PPTX)));
    expect(doc.historyState().undoDepth).toBe(0);
  });

  it('트랜잭션 중 외부 변경은 STALE_REVISION으로 거부된다', async () => {
    const doc = PptxDocument.open(PPTX);
    const begin = await doc.execute({ functionId: 'pptx.transaction.begin', request: {} });
    const transactionId = (begin.value as { transactionId: string }).transactionId;
    expect(doc.moveSlide({ slideIndex: 1, toIndex: 2 }).ok).toBe(true);
    const applied = await doc.execute({
      functionId: 'pptx.transaction.apply',
      request: {
        transactionId,
        functionId: 'pptx.text.set',
        request: { slideIndex: 3, shapeId: '2', paragraphIndex: 0, runIndex: 0, text: 'STALE' },
      },
    });
    expect(applied.ok).toBe(false);
    if (!applied.ok) expect(applied.error.code).toBe('STALE_REVISION');
  });

  it('커밋·중단된 트랜잭션은 다시 커밋·중단할 수 없다', async () => {
    const doc = PptxDocument.open(PPTX);
    const begin = await doc.execute({ functionId: 'pptx.transaction.begin', request: {} });
    const transactionId = (begin.value as { transactionId: string }).transactionId;
    expect(
      (
        await doc.execute({
          functionId: 'pptx.transaction.apply',
          request: {
            transactionId,
            functionId: 'pptx.text.set',
            request: { slideIndex: 3, shapeId: '2', paragraphIndex: 0, runIndex: 0, text: 'ONCE' },
          },
        })
      ).ok,
    ).toBe(true);
    expect((await doc.execute({ functionId: 'pptx.transaction.commit', request: { transactionId } })).ok).toBe(true);
    const again = await doc.execute({ functionId: 'pptx.transaction.commit', request: { transactionId } });
    expect(again.ok).toBe(false);
    if (!again.ok) expect(again.error.code).toBe('INVALID_REQUEST');
    const abort = await doc.execute({ functionId: 'pptx.transaction.abort', request: { transactionId } });
    expect(abort.ok).toBe(false);
    if (!abort.ok) expect(abort.error.code).toBe('INVALID_REQUEST');
    expect(doc.findRuns('ONCE')).toHaveLength(1);
  });

  it('커밋된 뒤 새 변경이 있으면 redo 스택이 비워진다', () => {
    const doc = DocxDocument.open(DOCX);
    expect(doc.insertParagraph({ text: 'one' }).ok).toBe(true);
    expect(doc.insertParagraph({ text: 'two' }).ok).toBe(true);
    expect(doc.undo().ok).toBe(true);
    expect(doc.historyState().canRedo).toBe(true);
    expect(doc.insertParagraph({ text: 'three' }).ok).toBe(true);
    expect(doc.historyState().canRedo).toBe(false);
    expect(doc.redo().ok).toBe(false);
  });

  it('undo/redo는 변경 파트를 정확히 보고한다', () => {
    const doc = PptxDocument.open(PPTX);
    doc.setText({ slideIndex: 3, shapeId: '2', paragraphIndex: 0, runIndex: 0, text: 'PART_DIFF' });
    const undo = doc.undo();
    expect(undo.ok).toBe(true);
    expect(undo.changedParts).toEqual(['ppt/slides/slide3.xml']);
    const diff = diffManifests(buildManifest(unzipMap(PPTX)), buildManifest(unzipMap(doc.save())));
    expect(diff.changed).toEqual([]);
  });
});
