/**
 * A101 — Document Contract 커널.
 *
 * 커널은 포맷을 모른다. 여기서는 OPC 없는 가짜 백엔드로 **규칙만** 검증한다:
 * 스키마 선검증 · 낙관적 잠금 · 실패 시 스냅샷 복원 · 변경 파트 계산 · 리비전 콘텐츠 주소
 * · No-op 원본 보존 · 구조 검증 실패 시 INTERNAL.
 */
import { describe, expect, it } from 'vitest';

import type { JsonSchema } from '@pkpilot0026/contracts';
import {
  DocumentKernel,
  asOperationError,
  diffPartDigests,
  digestParts,
  revisionId,
  type DocumentBackend,
  type KernelOperation,
} from '@pkpilot0026/core';

const encoder = new TextEncoder();
const decoder = new TextDecoder();

function makeBackend(initial: Record<string, string>): DocumentBackend & { writes: number } {
  const parts = new Map(Object.entries(initial).map(([name, text]) => [name, encoder.encode(text)]));
  let writes = 0;
  const backend: DocumentBackend & { writes: number } = {
    parts,
    get writes() {
      return writes;
    },
    save() {
      writes += 1;
      const canonical = [...parts.entries()]
        .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
        .map(([name, data]) => `${name}\u0000${data.length}\u0000${decoder.decode(data)}`)
        .join('\u0001');
      return encoder.encode(canonical);
    },
    validate() {
      return parts.has('broken')
        ? { ok: false, errors: ['broken 파트가 있다'] }
        : { ok: true, errors: [] };
    },
  };
  return backend;
}

const SET_SCHEMA: JsonSchema = {
  type: 'object',
  additionalProperties: false,
  required: ['part', 'text'],
  properties: {
    part: { type: 'string' },
    text: { type: 'string', maxLength: 32 },
  },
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
    if (!context.parts) throw new Error('context.parts가 없다');
    context.parts.writePart(request.part, encoder.encode(request.text));
    return { part: request.part };
  },
};

function makeKernel(initial: Record<string, string> = { 'a.txt': 'A', 'b.txt': 'B' }) {
  const backend = makeBackend(initial);
  const bytes = backend.save();
  const kernel = new DocumentKernel({ format: 'pptx', backend, bytes });
  return { backend, kernel, bytes };
}

describe('DocumentKernel — 계약 규칙', () => {
  it('변경 파트만 보고하고 리비전은 내보낸 바이트의 콘텐츠 주소다', () => {
    const { kernel, backend } = makeKernel();
    const before = kernel.revision.revision;
    const result = kernel.execute(setOperation, { part: 'a.txt', text: 'AA' });

    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.meta.changedParts).toEqual(['a.txt']);
    expect(result.meta.revisionBefore).toBe(before);
    expect(result.meta.revisionAfter).not.toBe(before);
    expect(result.meta.revisionAfter).toBe(revisionId(backend.save()));
    expect(result.meta.bytesAfter).toBe(backend.save().length);
    expect(kernel.revision.revision).toBe(result.meta.revisionAfter);
  });

  it('스키마 위반은 쓰기 전에 거부되고 파트를 건드리지 않는다', () => {
    const { kernel, backend } = makeKernel();
    const writesBefore = backend.writes;
    const result = kernel.execute(setOperation, { part: 'a.txt', text: 42 } as never);

    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe('INVALID_REQUEST');
    expect(result.error.details?.['violations']).toBeDefined();
    expect(result.meta.changedParts).toEqual([]);
    expect(decoder.decode(backend.parts.get('a.txt')!)).toBe('A');
    expect(backend.writes).toBe(writesBefore);
  });

  it('기대 리비전이 다르면 STALE_REVISION이고 아무것도 쓰지 않는다', () => {
    const { kernel } = makeKernel();
    const result = kernel.execute(setOperation, { part: 'a.txt', text: 'X' }, { expectedRevision: 'sha256:000000000000:1' });
    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe('STALE_REVISION');
    expect(result.error.recoverable).toBe(true);
    expect(result.meta.changedParts).toEqual([]);
  });

  it('실행 중 예외는 원래 코드를 보존하고 스냅샷으로 되돌린다', () => {
    const { kernel, backend } = makeKernel();
    const failing: KernelOperation<SetRequest, never> = {
      functionId: 'test.text.fail',
      functionVersion: '1.0.0',
      inputSchema: SET_SCHEMA,
      run: (request) => {
        backend.parts.set(request.part, encoder.encode('partial'));
        throw Object.assign(new Error('대상이 없다'), { code: 'TARGET_NOT_FOUND', partName: request.part });
      },
    };
    const result = kernel.execute(failing, { part: 'a.txt', text: 'X' });
    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe('TARGET_NOT_FOUND');
    expect(result.error.partName).toBe('a.txt');
    expect(result.meta.changedParts).toEqual([]);
    expect(decoder.decode(backend.parts.get('a.txt')!)).toBe('A');
    expect(kernel.exportBytes().length).toBe(backend.save().length);
  });

  it('쓰기 후 구조 검증이 실패하면 롤백하고 INTERNAL을 돌려준다', () => {
    const { kernel, backend } = makeKernel();
    const result = kernel.execute(setOperation, { part: 'broken', text: 'X' });
    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe('INTERNAL');
    expect(backend.parts.has('broken')).toBe(false);
  });

  it('같은 값을 다시 쓰면 변경 파트 0개, 리비전 그대로, export는 원본 바이트다', () => {
    const { kernel, bytes } = makeKernel();
    const first = kernel.execute(setOperation, { part: 'a.txt', text: 'A' });
    expect(first.ok).toBe(true);
    if (!first.ok) return;
    expect(first.meta.changedParts).toEqual([]);
    expect(first.meta.revisionAfter).toBe(first.meta.revisionBefore);
    expect(Array.from(kernel.exportBytes())).toEqual(Array.from(bytes));
  });

  it('checkRequest의 의미 검증도 INVALID_REQUEST로 보고된다', () => {
    const { kernel } = makeKernel();
    const operation: KernelOperation<SetRequest, never> = {
      ...setOperation,
      checkRequest: (request) => {
        const value = request as SetRequest;
        return value.part === value.text
          ? { ok: false, violations: [{ path: 'text', message: '파트 이름과 같을 수 없다' }] }
          : { ok: true, violations: [] };
      },
    };
    const result = kernel.execute(operation, { part: 'a.txt', text: 'a.txt' });
    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe('INVALID_REQUEST');
    expect(result.error.message).toContain('파트 이름과 같을 수 없다');
  });
});

describe('DocumentKernel — 다이제스트 도구', () => {
  it('파트 다이제스트 diff는 추가·삭제·변경을 구분한다', () => {
    const before = digestParts(new Map([['a', encoder.encode('A')], ['b', encoder.encode('B')]]));
    const after = digestParts(new Map([['a', encoder.encode('A2')], ['c', encoder.encode('C')]]));
    const diff = diffPartDigests(before, after);
    expect(diff.added).toEqual(['c']);
    expect(diff.removed).toEqual(['b']);
    expect(diff.changed).toEqual(['a']);
    expect(diff.identical).toBe(false);
    expect(diffPartDigests(before, before).identical).toBe(true);
  });

  it('알 수 없는 오류 코드는 INTERNAL로, 알려진 코드는 계약 정의를 따른다', () => {
    expect(asOperationError(Object.assign(new Error('x'), { code: 'NOPE' })).code).toBe('INTERNAL');
    expect(asOperationError(Object.assign(new Error('x'), { code: 'UNSUPPORTED_VALUE' })).recoverable).toBe(true);
  });
});
