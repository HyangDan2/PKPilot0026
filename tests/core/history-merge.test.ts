/**
 * R1.1 Contract v1.1.0 — 히스토리 병합 체인 테스트 T1~T8 (REV.01 §5.4).
 *
 * 8개 종료 조건: 저장 지점(exportBytes/markSaved) · expectedRevision 불일치 · targetRef 변경 ·
 * functionId/mergeKey/coalesce 변경 · breakChain · undo/redo · 트랜잭션/배치 · 실패/No-op 불간섭.
 */
import { describe, expect, it } from 'vitest';

import type { HistoryOptions, JsonSchema } from '@pkpilot0026/contracts';
import {
  DocumentKernel,
  TransactionManager,
  type DocumentBackend,
  type KernelOperation,
} from '@pkpilot0026/core';

const encoder = new TextEncoder();
const decoder = new TextDecoder();

function makeBackend(initial: Record<string, string>): DocumentBackend {
  const parts = new Map(Object.entries(initial).map(([name, text]) => [name, encoder.encode(text)]));
  return {
    parts,
    save() {
      const canonical = [...parts.entries()]
        .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
        .map(([name, data]) => `${name}\u0000${data.length}\u0000${decoder.decode(data)}`)
        .join('\u0001');
      return encoder.encode(canonical);
    },
    validate() {
      return { ok: true, errors: [] };
    },
  };
}

const SET_SCHEMA: JsonSchema = {
  type: 'object',
  additionalProperties: false,
  required: ['part', 'text'],
  properties: { part: { type: 'string' }, text: { type: 'string', maxLength: 64 } },
};

interface SetRequest {
  part: string;
  text: string;
}

const setOperation: KernelOperation<SetRequest, { part: string }> = {
  functionId: 'test.text.set',
  functionVersion: '1.0.0',
  inputSchema: SET_SCHEMA,
  run: (request, context) => {
    context.parts!.writePart(request.part, encoder.encode(request.text));
    return { part: request.part };
  },
};

function makeKernel() {
  const backend = makeBackend({ 'a.txt': 'A', 'b.txt': 'B' });
  const kernel = new DocumentKernel({ format: 'pptx', backend, bytes: backend.save() });
  return { kernel };
}

function edit(kernel: DocumentKernel, text: string, history?: HistoryOptions, expectedRevision?: string) {
  return kernel.execute(setOperation, { part: 'a.txt', text }, {
    ...(history !== undefined ? { history } : {}),
    ...(expectedRevision !== undefined ? { expectedRevision } : {}),
  });
}

const typing = (overrides: Partial<HistoryOptions> = {}): HistoryOptions => ({
  label: '텍스트 입력',
  mergeKey: 'typing:t1',
  targetRef: 'R1',
  ...overrides,
});

describe('R1.1 히스토리 병합 체인 T1~T8', () => {
  it('T1 (병합 기본): 같은 functionId·mergeKey·targetRef 연속 편집 → Undo 1단계, operationCount 2', () => {
    const { kernel } = makeKernel();
    const base = kernel.revision.revision;
    edit(kernel, 'A1', typing());
    edit(kernel, 'A2', typing());
    expect(kernel.historyState().undoDepth).toBe(1);
    expect(kernel.historyState().undoLabel).toBe('텍스트 입력');
    const steps = kernel.historySteps();
    expect(steps).toHaveLength(2);
    expect(steps[1]).toMatchObject({
      label: '텍스트 입력',
      functionId: 'test.text.set',
      targetRef: 'R1',
      operationCount: 2,
      revision: kernel.revision.revision,
    });
    expect(steps[0]).toEqual({ step: 0, revision: base, bytes: steps[0]!.bytes });

    const undo = kernel.undo();
    expect(undo.ok).toBe(true);
    expect(undo.revisionAfter).toBe(base);
    expect(undo).toMatchObject({ label: '텍스트 입력', functionId: 'test.text.set', targetRef: 'R1' });
    expect(kernel.historyState()).toMatchObject({ undoDepth: 0, redoDepth: 1, redoLabel: '텍스트 입력' });
    expect('undoLabel' in kernel.historyState()).toBe(false);
  });

  it('T2 (저장 지점·Q11 방지): exportBytes/markSaved 뒤 같은 mergeKey는 새 단위, 저장 리비전을 정확히 복원', () => {
    for (const mode of ['exportBytes', 'markSaved'] as const) {
      const { kernel } = makeKernel();
      const base = kernel.revision.revision;
      edit(kernel, 'A1', typing());
      if (mode === 'exportBytes') {
        kernel.exportBytes();
      } else {
        kernel.markSaved();
        expect(kernel.lastSavedRevision).toBe(kernel.revision.revision);
      }
      const savedRevision = kernel.revision.revision;
      edit(kernel, 'A2', typing());
      expect(kernel.historyState().undoDepth).toBe(2);
      expect(kernel.historySteps()[2]!.operationCount).toBe(1);

      const undo1 = kernel.undo();
      expect(undo1.ok).toBe(true);
      expect(undo1.revisionAfter).toBe(savedRevision);
      // B의 dirty 계산: revision === savedRevision → false(깨끗).
      expect(kernel.historyState().revision).toBe(savedRevision);
      const undo2 = kernel.undo();
      expect(undo2.ok).toBe(true);
      expect(undo2.revisionAfter).toBe(base);
    }
  });

  it('T3 (expectedRevision 불일치): STALE_REVISION + 체인 폐기 → 다음 같은 mergeKey는 새 단위', () => {
    const { kernel } = makeKernel();
    edit(kernel, 'A1', typing());
    const revAfterA = kernel.revision.revision;
    const stale = edit(kernel, 'A2', typing(), 'sha256:000000000000:1');
    expect(stale.ok).toBe(false);
    if (!stale.ok) expect(stale.error.code).toBe('STALE_REVISION');
    expect(stale.meta.changedParts).toEqual([]);
    expect(kernel.revision.revision).toBe(revAfterA);

    edit(kernel, 'A3', typing());
    expect(kernel.historyState().undoDepth).toBe(2);
    expect(kernel.historySteps()[2]!.operationCount).toBe(1);
    const undo = kernel.undo();
    expect(undo.revisionAfter).toBe(revAfterA);

    // 일치하는 guarded 명령은 체인을 유지한다.
    const { kernel: k2 } = makeKernel();
    edit(k2, 'A1', typing());
    edit(k2, 'A2', typing(), k2.revision.revision);
    expect(k2.historyState().undoDepth).toBe(1);
  });

  it('T4 (대상 ref 변경): targetRef가 바뀌면(undefined↔값 포함) 새 단위', () => {
    const { kernel } = makeKernel();
    edit(kernel, 'A1', typing({ targetRef: 'R1' }));
    edit(kernel, 'A2', typing({ targetRef: 'R2' }));
    expect(kernel.historyState().undoDepth).toBe(2);

    const { kernel: k2 } = makeKernel();
    edit(k2, 'A1', typing({ targetRef: undefined }));
    edit(k2, 'A2', typing({ targetRef: 'R1' }));
    edit(k2, 'A3', typing({ targetRef: undefined }));
    expect(k2.historyState().undoDepth).toBe(3);
  });

  it('T5 (포커스/문서 전환 breakChain): B에서 끊고, C는 B와 병합된다', () => {
    const { kernel } = makeKernel();
    edit(kernel, 'A1', typing());
    const revAfterA = kernel.revision.revision;
    edit(kernel, 'B1', typing({ breakChain: true }));
    expect(kernel.historyState().undoDepth).toBe(2);
    edit(kernel, 'B2', typing());
    expect(kernel.historyState().undoDepth).toBe(2);
    const steps = kernel.historySteps();
    expect(steps[1]!.operationCount).toBe(1);
    expect(steps[2]!.operationCount).toBe(2);
    expect(steps[2]!.label).toBe('텍스트 입력');
    const undo = kernel.undo();
    expect(undo.revisionAfter).toBe(revAfterA);
  });

  it('T6 (개입 명령): undo·redo·트랜잭션 커밋·배치가 체인을 끊는다', () => {
    // undo
    {
      const { kernel } = makeKernel();
      const base = kernel.revision.revision;
      edit(kernel, 'A1', typing());
      kernel.undo();
      edit(kernel, 'B1', typing());
      expect(kernel.historyState().undoDepth).toBe(1);
      expect(kernel.historySteps()[1]!.operationCount).toBe(1);
      expect(kernel.historyState().canRedo).toBe(false);
      void base;
    }
    // redo
    {
      const { kernel } = makeKernel();
      edit(kernel, 'A1', typing());
      kernel.undo();
      kernel.redo();
      edit(kernel, 'B1', typing());
      expect(kernel.historyState().undoDepth).toBe(2);
      expect(kernel.historySteps()[2]!.operationCount).toBe(1);
    }
    // 실패한 undo(스택 비었음)도 호출만으로 체인을 끊는다.
    {
      const { kernel } = makeKernel();
      edit(kernel, 'A1', typing());
      kernel.undo();
      kernel.undo(); // 실패
      kernel.redo(); // 성공 → 체인 끊김
      edit(kernel, 'B1', typing());
      expect(kernel.historyState().undoDepth).toBe(2);
    }
    // 트랜잭션 커밋은 닫힌 단위 — 커밋 step에 메타(label/targetRef)를 실을 수 있고 다음 편집과 병합되지 않는다.
    {
      const { kernel } = makeKernel();
      const tm = new TransactionManager(kernel);
      edit(kernel, 'A1', typing());
      const tx = tm.begin();
      const applied = tm.apply(tx.transactionId, 'op-1', setOperation, { part: 'b.txt', text: 'B2' });
      expect(applied.ok).toBe(true);
      tm.commit(tx.transactionId, { label: '트랜잭션 커밋', targetRef: 'R2' });
      expect(kernel.historyState().undoDepth).toBe(2);
      const step = kernel.historySteps()[2]!;
      expect(step.label).toBe('트랜잭션 커밋');
      expect(step.targetRef).toBe('R2');
      edit(kernel, 'A2', typing());
      expect(kernel.historyState().undoDepth).toBe(3);
      expect(kernel.historySteps()[3]!.operationCount).toBe(1);
    }
    // 트랜잭션 abort도 체인을 끊는다.
    {
      const { kernel } = makeKernel();
      const tm = new TransactionManager(kernel);
      edit(kernel, 'A1', typing());
      const tx = tm.begin();
      tm.apply(tx.transactionId, 'op-1', setOperation, { part: 'b.txt', text: 'B2' });
      tm.abort(tx.transactionId);
      edit(kernel, 'A2', typing());
      expect(kernel.historyState().undoDepth).toBe(2);
      expect(kernel.historySteps()[2]!.operationCount).toBe(1);
    }
  });

  it('T7 (실패·No-op 불간섭): 실패한 INVALID_REQUEST·No-op은 체인을 닫지 않는다', () => {
    const { kernel } = makeKernel();
    edit(kernel, 'A1', typing());
    const invalid = kernel.execute(setOperation, { part: 'a.txt', text: 42 } as never, { history: typing() });
    expect(invalid.ok).toBe(false);
    if (!invalid.ok) expect(invalid.error.code).toBe('INVALID_REQUEST');
    const noop = edit(kernel, 'A1', typing()); // 같은 텍스트 — No-op
    expect(noop.ok).toBe(true);
    expect(noop.meta.changedParts).toEqual([]);
    edit(kernel, 'A2', typing());
    expect(kernel.historyState().undoDepth).toBe(1);
    expect(kernel.historySteps()[1]!.operationCount).toBe(2);
  });

  it('T8 (하위 호환): history 없는 호출은 새 키가 생기지 않는다(v1.0.0 동등 모양)', () => {
    const { kernel } = makeKernel();
    edit(kernel, 'A1');
    edit(kernel, 'A2');
    expect(kernel.historyState().undoDepth).toBe(2);
    expect(Object.keys(kernel.historyState()).sort()).toEqual(
      ['canRedo', 'canUndo', 'redoDepth', 'revision', 'undoDepth'].sort(),
    );
    for (const step of kernel.historySteps()) {
      expect(Object.keys(step).sort()).toEqual(['bytes', 'revision', 'step']);
    }
    const undo = kernel.undo();
    expect(Object.keys(undo).sort()).toEqual(
      ['changedParts', 'direction', 'history', 'ok', 'revisionAfter', 'revisionBefore'].sort(),
    );
    expect(kernel.historyState().undoDepth).toBe(1);
  });

  it('setOperation(P9): mutates:false 읽기 함수는 스냅샷·검증 없이 실행되고 히스토리를 만들지 않는다', () => {
    let validateCalls = 0;
    const backend = makeBackend({ 'a.txt': 'A' });
    const spyBackend: DocumentBackend = {
      parts: backend.parts,
      save: () => backend.save(),
      validate: () => {
        validateCalls += 1;
        return { ok: true, errors: [] };
      },
    };
    const kernel = new DocumentKernel({ format: 'pptx', backend: spyBackend, bytes: backend.save() });
    const reads: KernelOperation<SetRequest, { part: string }> = {
      functionId: 'test.text.read',
      functionVersion: '1.0.0',
      inputSchema: SET_SCHEMA,
      mutates: false,
      run: (request, context) => {
        context.parts!.readPart(request.part);
        return { part: request.part };
      },
    };
    const result = kernel.execute(reads, { part: 'a.txt', text: 'ignored' });
    expect(result.ok).toBe(true);
    expect(validateCalls).toBe(0);
    expect(result.meta.changedParts).toEqual([]);
    expect(kernel.historyState().undoDepth).toBe(0);

    // 실패한 읽기 함수도 스냅샷·검증 없이 오류를 돌려준다.
    const failing: KernelOperation<SetRequest, { part: string }> = {
      ...reads,
      run: () => {
        throw new Error('read failed');
      },
    };
    const failed = kernel.execute(failing, { part: 'a.txt', text: 'ignored' });
    expect(failed.ok).toBe(false);
    expect(validateCalls).toBe(0);
  });
});
