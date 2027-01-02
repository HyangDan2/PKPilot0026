/**
 * R2.0 Office MCP Module — 동시성 교정(REV01 P1-2 · P1-3) 검증.
 *
 * P1-2: 서로 다른 두 세션이 같은 신규 경로에 동시에 create → 정확히 1개만 성공,
 *       패자는 FILE_EXISTS(isError, recoverable, documentUnchanged)이고 선행 파일은 보존된다.
 * P1-3: 서로 다른 두 세션이 같은 파일을 열어 각각 편집한 뒤 동시에 save → 정확히 1개만 성공,
 *       후행은 EXTERNAL_MODIFICATION으로 명시적 실패하고 먼저 저장된 수정본/원본이 보존되며
 *       실패 세션 상태는 가짜 성공으로 바뀌지 않는다.
 *
 * 모든 시나리오는 실제 엔진(PptxDocument·DocxDocument·XlsxDocument)과 임시 workspace 파일로
 * 실행하며, 특정 fixture·시나리오 핀셋룰 없이 공개 도구 핸들러 경로만 사용한다.
 */

import { spawn } from 'node:child_process';
import { mkdir, mkdtemp, readdir, readFile, rm, stat, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

import { afterEach, beforeEach, describe, expect, it } from 'vitest';

import { sha256Hex } from '@pkpilot0026/core';
import {
  OFFICE_MCP_MODULE_ID,
  createOfficeMcpModule,
  type OfficeApprovalRequest,
  type OfficeExecutionContext,
  type OfficeToolDefinition,
  type OfficeToolResult,
} from '@pkpilot0026/office-mcp-module';

import { OFFICE_LOCK_DIR, canonicalLockKey, lockFilePathFor, withPathLock } from '../src/path-lock';

/* ------------------------------------------------------------------------- */
/* helpers                                                                    */
/* ------------------------------------------------------------------------- */

const noop = (): void => undefined;

function makeCtx(session: Map<string, unknown> = new Map()): OfficeExecutionContext & { controller: AbortController } {
  const controller = new AbortController();
  return {
    requestId: 'req-concurrency',
    jsonRpcId: 1,
    transport: 'stdio',
    moduleId: OFFICE_MCP_MODULE_ID,
    toolName: '',
    signal: controller.signal,
    deadlineEpochMs: Date.now() + 60_000,
    logger: { debug: noop, info: noop, warn: noop, error: noop },
    state: new Map(),
    session,
    controller,
  };
}

function payloadOf(result: OfficeToolResult): Record<string, unknown> {
  const first = result.content?.[0];
  expect(first?.type).toBe('text');
  return JSON.parse((first as { type: 'text'; text: string }).text) as Record<string, unknown>;
}

function okOf(result: OfficeToolResult): Record<string, unknown> {
  expect(result.isError, JSON.stringify(result.content)).toBeFalsy();
  return result.structuredContent as Record<string, unknown>;
}

function documentRevision(result: OfficeToolResult): string {
  const structured = okOf(result);
  return (structured.document as { revision: string }).revision;
}

function revisionAfter(result: OfficeToolResult): string {
  const structured = okOf(result);
  return (structured.meta as { revisionAfter?: string }).revisionAfter ?? '';
}

interface Harness {
  module: ReturnType<typeof createOfficeMcpModule>;
  tools: Map<string, OfficeToolDefinition>;
  call(name: string, args: unknown, ctx?: OfficeExecutionContext): Promise<OfficeToolResult>;
}

function makeHarness(
  workspaces: Array<{ id: string; root: string }>,
  options: { approve?: boolean } = {},
): Harness {
  const module = createOfficeMcpModule({
    workspaces,
    ...(options.approve !== undefined
      ? {
          approval: async (_request: OfficeApprovalRequest) => options.approve === true,
        }
      : {}),
  });
  const tools = new Map(module.tools.map((tool) => [tool.name, tool] as const));
  const call = async (name: string, args: unknown, ctx: OfficeExecutionContext = makeCtx()): Promise<OfficeToolResult> => {
    const tool = tools.get(name);
    if (!tool) throw new Error(`tool not found: ${name}`);
    return tool.handler(args as Record<string, unknown>, { ...ctx, toolName: name });
  };
  return { module, tools, call };
}

function createSpecFor(format: 'xlsx' | 'pptx' | 'docx', variant: string): Record<string, unknown> {
  if (format === 'xlsx') {
    return {
      meta: { title: `race-${variant}` },
      sheets: [
        {
          name: 'Data',
          rows: [
            ['Item', 'Qty', `tag-${variant}`],
            ['A', variant.length, variant],
          ],
        },
      ],
    };
  }
  if (format === 'pptx') {
    return {
      title: `race-${variant}`,
      slides: [
        { title: `Cover ${variant}` },
        { title: 'Detail', bullets: ['bullet-orig', `only-${variant}`] },
      ],
    };
  }
  return {
    title: `race-${variant}`,
    paragraphs: [{ text: `Heading ${variant}`, heading: true }, { text: `Body ${variant}` }],
  };
}

async function listDocsText(harness: Harness, ctx: OfficeExecutionContext): Promise<Array<{ documentId: string; dirty: boolean; revision: string }>> {
  const list = await harness.call('office_document_list', {}, ctx);
  return (okOf(list) as { documents: Array<{ documentId: string; dirty: boolean; revision: string }> }).documents;
}

async function expectNoTempFiles(dir: string, expectedFiles: string[]): Promise<void> {
  const entries = (await readdir(dir)).sort();
  expect(entries).toEqual([...expectedFiles].sort());
}

/* ------------------------------------------------------------------------- */
/* P1-2 — 동시 생성의 원본 덮어쓰기                                           */
/* ------------------------------------------------------------------------- */

describe('REV01 P1-2 — 동시 create는 정확히 1개만 성공하고 선행 파일을 보존한다', () => {
  let workspaceRoot: string;
  let harness: Harness;

  beforeEach(async () => {
    workspaceRoot = await mkdtemp(join(tmpdir(), 'pk26-r20-concurrency-create-'));
    harness = makeHarness([{ id: 'ws', root: workspaceRoot }], { approve: true });
  });

  afterEach(async () => {
    await rm(workspaceRoot, { recursive: true, force: true });
  });

  it('XLSX: 서로 다른 두 세션이 같은 신규 파일을 동시에 생성 → 성공 1 · FILE_EXISTS 1 · 디스크는 성공 파일', async () => {
    const ctxA = makeCtx();
    const ctxB = makeCtx();
    const path = 'race.xlsx';
    const [a, b] = await Promise.all([
      harness.call(
        'office_document_create',
        { workspaceId: 'ws', path, format: 'xlsx', documentId: 'race-a', spec: createSpecFor('xlsx', 'A') },
        ctxA,
      ),
      harness.call(
        'office_document_create',
        { workspaceId: 'ws', path, format: 'xlsx', documentId: 'race-b', spec: createSpecFor('xlsx', 'BB') },
        ctxB,
      ),
    ]);

    const successes = [a, b].filter((result) => !result.isError);
    const failures = [a, b].filter((result) => result.isError);
    expect(successes, `a=${JSON.stringify(a.content)} b=${JSON.stringify(b.content)}`).toHaveLength(1);
    expect(failures).toHaveLength(1);

    const failure = failures[0]!;
    expect(failure.isError).toBe(true);
    const payload = payloadOf(failure);
    expect(payload.code).toBe('FILE_EXISTS');
    expect(payload.recoverable).toBe(true);
    expect(payload.documentUnchanged).toBe(true);

    // 디스크에는 정확히 성공한 쪽의 바이트만 남는다(패자의 rename이 성공 파일을 덮어쓰지 않았다).
    const diskBytes = new Uint8Array(await readFile(join(workspaceRoot, path)));
    const diskDigest = sha256Hex(diskBytes);
    const winner = successes[0]!;
    const winnerDoc = okOf(winner).document as { originalDigest: string; documentId: string };
    expect(diskDigest).toBe(winnerDoc.originalDigest);

    // 패자 세션에는 문서가 등록되지 않았고, 성공 세션에만 정확히 하나 등록된다.
    const loserCtx = winner === a ? ctxB : ctxA;
    const winnerCtx = winner === a ? ctxA : ctxB;
    expect(await listDocsText(harness, loserCtx)).toEqual([]);
    const winnerDocs = await listDocsText(harness, winnerCtx);
    expect(winnerDocs).toHaveLength(1);
    expect(winnerDocs[0]!.documentId).toBe(winnerDoc.documentId);
    expect(winnerDocs[0]!.dirty).toBe(false);

    // 임시 파일이 workspace에 남지 않는다.
    await expectNoTempFiles(workspaceRoot, [path]);
  });

  it.each(['pptx', 'docx'] as const)('%s: 동시 create도 정확히 1개 성공 · FILE_EXISTS · 디스크 보존', async (format) => {
    const ctxA = makeCtx();
    const ctxB = makeCtx();
    const path = `race.${format}`;
    const results = await Promise.all([
      harness.call(
        'office_document_create',
        { workspaceId: 'ws', path, format, documentId: `race-${format}-a`, spec: createSpecFor(format, 'A') },
        ctxA,
      ),
      harness.call(
        'office_document_create',
        { workspaceId: 'ws', path, format, documentId: `race-${format}-b`, spec: createSpecFor(format, 'BB') },
        ctxB,
      ),
    ]);
    const successes = results.filter((result) => !result.isError);
    const failures = results.filter((result) => result.isError);
    expect(successes, results.map((result) => JSON.stringify(result.content)).join('\n')).toHaveLength(1);
    expect(failures).toHaveLength(1);

    const payload = payloadOf(failures[0]!);
    expect(payload.code).toBe('FILE_EXISTS');
    expect(payload.recoverable).toBe(true);
    expect(payload.documentUnchanged).toBe(true);

    const diskDigest = sha256Hex(new Uint8Array(await readFile(join(workspaceRoot, path))));
    const winnerDigest = (okOf(successes[0]!).document as { originalDigest: string }).originalDigest;
    expect(diskDigest).toBe(winnerDigest);
    await expectNoTempFiles(workspaceRoot, [path]);
  });

  it('서로 다른 모듈 인스턴스(같은 workspace)에서도 정확히 1개만 성공한다', async () => {
    const harnessA = makeHarness([{ id: 'ws', root: workspaceRoot }], { approve: true });
    const harnessB = makeHarness([{ id: 'ws', root: workspaceRoot }], { approve: true });
    const results = await Promise.all([
      harnessA.call(
        'office_document_create',
        { workspaceId: 'ws', path: 'two-modules.xlsx', format: 'xlsx', documentId: 'mod-a', spec: createSpecFor('xlsx', 'A') },
        makeCtx(),
      ),
      harnessB.call(
        'office_document_create',
        { workspaceId: 'ws', path: 'two-modules.xlsx', format: 'xlsx', documentId: 'mod-b', spec: createSpecFor('xlsx', 'BB') },
        makeCtx(),
      ),
    ]);
    expect(results.filter((result) => !result.isError)).toHaveLength(1);
    const failures = results.filter((result) => result.isError);
    expect(failures).toHaveLength(1);
    expect(payloadOf(failures[0]!).code).toBe('FILE_EXISTS');
    await expectNoTempFiles(workspaceRoot, ['two-modules.xlsx']);
  });

  it('동시 create를 반복해도 매번 성공 1 · FILE_EXISTS 1이고 선행 파일이 보존된다', async () => {
    for (let round = 0; round < 5; round += 1) {
      const path = `repeat-${round}.xlsx`;
      const results = await Promise.all([
        harness.call(
          'office_document_create',
          { workspaceId: 'ws', path, format: 'xlsx', documentId: `repeat-${round}-a`, spec: createSpecFor('xlsx', `A${round}`) },
          makeCtx(),
        ),
        harness.call(
          'office_document_create',
          { workspaceId: 'ws', path, format: 'xlsx', documentId: `repeat-${round}-b`, spec: createSpecFor('xlsx', `BB${round}`) },
          makeCtx(),
        ),
      ]);
      expect(results.filter((result) => !result.isError), `round ${round}`).toHaveLength(1);
      const failures = results.filter((result) => result.isError);
      expect(failures).toHaveLength(1);
      expect(payloadOf(failures[0]!).code, `round ${round}`).toBe('FILE_EXISTS');
    }
    const entries = (await readdir(workspaceRoot)).sort();
    expect(entries).toEqual(Array.from({ length: 5 }, (_, round) => `repeat-${round}.xlsx`).sort());
  });

  it('동시 create 이후에도 기존 파일 덮어쓰기는 금지된다(이미 있는 파일은 FILE_EXISTS)', async () => {
    const ctx = makeCtx();
    const first = await harness.call(
      'office_document_create',
      { workspaceId: 'ws', path: 'existing.xlsx', format: 'xlsx', documentId: 'existing-1', spec: createSpecFor('xlsx', 'A') },
      ctx,
    );
    const firstDigest = (okOf(first).document as { originalDigest: string }).originalDigest;
    const second = await harness.call(
      'office_document_create',
      { workspaceId: 'ws', path: 'existing.xlsx', format: 'xlsx', documentId: 'existing-2', spec: createSpecFor('xlsx', 'BB') },
      makeCtx(),
    );
    expect(second.isError).toBe(true);
    expect(payloadOf(second).code).toBe('FILE_EXISTS');
    const diskDigest = sha256Hex(new Uint8Array(await readFile(join(workspaceRoot, 'existing.xlsx'))));
    expect(diskDigest).toBe(firstDigest);
  });
});

/* ------------------------------------------------------------------------- */
/* P1-3 — 동시 저장의 수정 유실                                               */
/* ------------------------------------------------------------------------- */

describe('REV01 P1-3 — 동시 save는 정확히 1개만 성공하고 수정 유실을 막는다', () => {
  let workspaceRoot: string;
  let harness: Harness;

  beforeEach(async () => {
    workspaceRoot = await mkdtemp(join(tmpdir(), 'pk26-r20-concurrency-save-'));
    harness = makeHarness([{ id: 'ws', root: workspaceRoot }], { approve: true });
  });

  afterEach(async () => {
    await rm(workspaceRoot, { recursive: true, force: true });
  });

  async function seedAndOpen(format: 'xlsx' | 'pptx' | 'docx') {
    const path = `shared.${format}`;
    const seedCtx = makeCtx();
    const created = await harness.call(
      'office_document_create',
      { workspaceId: 'ws', path, format, documentId: 'seed', spec: createSpecFor(format, 'orig') },
      seedCtx,
    );
    const initialDigest = (okOf(created).document as { originalDigest: string }).originalDigest;
    const closed = await harness.call('office_document_close', { documentId: 'seed' }, seedCtx);
    expect(closed.isError).toBeFalsy();
    const ctxA = makeCtx();
    const ctxB = makeCtx();
    const openedA = await harness.call('office_document_open', { workspaceId: 'ws', path, documentId: 'session-a' }, ctxA);
    const openedB = await harness.call('office_document_open', { workspaceId: 'ws', path, documentId: 'session-b' }, ctxB);
    return {
      path,
      filePath: join(workspaceRoot, path),
      ctxA,
      ctxB,
      revA0: documentRevision(openedA),
      revB0: documentRevision(openedB),
      initialDigest,
    };
  }

  async function editSession(
    format: 'xlsx' | 'pptx' | 'docx',
    ctx: OfficeExecutionContext,
    documentId: string,
    revision: string,
    value: string,
  ): Promise<{ result: OfficeToolResult; revision: string }> {
    if (format === 'xlsx') {
      const result = await harness.call(
        'xlsx_cell_set',
        { documentId, expectedRevision: revision, input: { sheet: 'Data', address: 'A1', value: { kind: 'string', value } } },
        ctx,
      );
      return { result, revision: revisionAfter(result) };
    }
    if (format === 'pptx') {
      const result = await harness.call(
        'pptx_text_replace',
        { documentId, expectedRevision: revision, input: { find: 'bullet-orig', replace: value } },
        ctx,
      );
      return { result, revision: revisionAfter(result) };
    }
    const result = await harness.call(
      'docx_text_set',
      { documentId, expectedRevision: revision, input: { kind: 'paragraph', paragraphIndex: 1, runIndex: 0, text: value } },
      ctx,
    );
    return { result, revision: revisionAfter(result) };
  }

  async function readValue(format: 'xlsx' | 'pptx' | 'docx', ctx: OfficeExecutionContext, documentId: string): Promise<string> {
    if (format === 'xlsx') {
      const read = await harness.call('xlsx_sheet_read', { documentId, input: { sheet: 'Data' } }, ctx);
      const rows = (okOf(read).value as { rows: Array<Array<{ value?: unknown }>> }).rows;
      return String(rows[0]?.[0]?.value ?? '');
    }
    if (format === 'pptx') {
      const found = await harness.call('pptx_text_find', { documentId, input: { text: 'from-' } }, ctx);
      return JSON.stringify(okOf(found).value ?? okOf(found));
    }
    const paragraphs = await harness.call('docx_paragraph_list', { documentId, input: {} }, ctx);
    return JSON.stringify(okOf(paragraphs).value ?? okOf(paragraphs));
  }

  it('XLSX: 두 세션이 각각 A1을 바꾼 뒤 동시에 save → 성공 1 · EXTERNAL_MODIFICATION 1 · 먼저 저장된 수정본 보존', async () => {
    const seeded = await seedAndOpen('xlsx');
    const editA = await editSession('xlsx', seeded.ctxA, 'session-a', seeded.revA0, 'from-a');
    expect(editA.result.isError).toBeFalsy();
    const editB = await editSession('xlsx', seeded.ctxB, 'session-b', seeded.revB0, 'from-b');
    expect(editB.result.isError).toBeFalsy();
    expect(editA.revision).not.toBe(editB.revision);

    const [saveA, saveB] = await Promise.all([
      harness.call('office_document_save', { documentId: 'session-a', expectedRevision: editA.revision }, seeded.ctxA),
      harness.call('office_document_save', { documentId: 'session-b', expectedRevision: editB.revision }, seeded.ctxB),
    ]);

    const successes = [saveA, saveB].filter((result) => !result.isError);
    const failures = [saveA, saveB].filter((result) => result.isError);
    expect(
      successes,
      `saveA=${JSON.stringify(saveA.content)} saveB=${JSON.stringify(saveB.content)}`,
    ).toHaveLength(1);
    expect(failures).toHaveLength(1);

    const failurePayload = payloadOf(failures[0]!);
    expect(failurePayload.code).toBe('EXTERNAL_MODIFICATION');
    expect(failurePayload.recoverable).toBe(false);
    expect(failurePayload.documentUnchanged).toBe(true);
    const failureDetails = failurePayload.details as { documentId?: string; expectedDigest?: string; actualDigest?: string };
    expect(failureDetails.documentId).toBeDefined();

    // 디스크는 성공한 저장의 digest와 바이트가 정확히 같다.
    const winner = successes[0]!;
    const winnerSaved = okOf(winner).saved as { sha256: string; documentId: string; path: string; noOp: boolean };
    const diskDigest = sha256Hex(new Uint8Array(await readFile(seeded.filePath)));
    expect(diskDigest).toBe(winnerSaved.sha256);
    expect(winnerSaved.noOp).toBe(false);
    expect(failureDetails.actualDigest).toBe(winnerSaved.sha256);
    expect(failureDetails.expectedDigest).toBe(seeded.initialDigest);

    // 후행(실패) 세션은 가짜 성공 상태가 아니다 — dirty 유지, revision 불변.
    const aWon = winnerSaved.documentId === 'session-a';
    const loserCtx = aWon ? seeded.ctxB : seeded.ctxA;
    const winnerCtx = aWon ? seeded.ctxA : seeded.ctxB;
    const loserRevision = aWon ? editB.revision : editA.revision;
    const loserDocs = await listDocsText(harness, loserCtx);
    expect(loserDocs).toHaveLength(1);
    expect(loserDocs[0]!.dirty, '후행 세션은 dirty를 유지해야 한다').toBe(true);
    expect(loserDocs[0]!.revision).toBe(loserRevision);
    const winnerDocs = await listDocsText(harness, winnerCtx);
    expect(winnerDocs[0]!.dirty).toBe(false);

    // 재개방하면 디스크에는 성공한 수정값이 보인다.
    const reopenedCtx = makeCtx();
    const reopened = await harness.call(
      'office_document_open',
      { workspaceId: 'ws', path: seeded.path, documentId: 'reopen' },
      reopenedCtx,
    );
    expect((okOf(reopened).document as { originalDigest: string }).originalDigest).toBe(winnerSaved.sha256);
    const value = await readValue('xlsx', reopenedCtx, 'reopen');
    expect(value).toBe(aWon ? 'from-a' : 'from-b');

    // 임시 파일이 workspace에 남지 않는다.
    await expectNoTempFiles(workspaceRoot, [seeded.path]);
  });

  it.each(['pptx', 'docx'] as const)('%s: 동시 save도 정확히 1개 성공 · 후행 EXTERNAL_MODIFICATION · 먼저 저장된 수정본 보존', async (format) => {
    const seeded = await seedAndOpen(format);
    const editA = await editSession(format, seeded.ctxA, 'session-a', seeded.revA0, 'from-a');
    expect(editA.result.isError, JSON.stringify(editA.result.content)).toBeFalsy();
    const editB = await editSession(format, seeded.ctxB, 'session-b', seeded.revB0, 'from-b');
    expect(editB.result.isError, JSON.stringify(editB.result.content)).toBeFalsy();
    expect(editA.revision).not.toBe(editB.revision);

    const results = await Promise.all([
      harness.call('office_document_save', { documentId: 'session-a', expectedRevision: editA.revision }, seeded.ctxA),
      harness.call('office_document_save', { documentId: 'session-b', expectedRevision: editB.revision }, seeded.ctxB),
    ]);
    const successes = results.filter((result) => !result.isError);
    const failures = results.filter((result) => result.isError);
    expect(successes, results.map((result) => JSON.stringify(result.content)).join('\n')).toHaveLength(1);
    expect(failures).toHaveLength(1);
    const payload = payloadOf(failures[0]!);
    expect(payload.code).toBe('EXTERNAL_MODIFICATION');
    expect(payload.recoverable).toBe(false);
    expect(payload.documentUnchanged).toBe(true);

    const winnerSaved = okOf(successes[0]!).saved as { sha256: string; documentId: string };
    const diskDigest = sha256Hex(new Uint8Array(await readFile(seeded.filePath)));
    expect(diskDigest).toBe(winnerSaved.sha256);

    // 후행 세션 dirty 유지.
    const aWon = winnerSaved.documentId === 'session-a';
    const loserDocs = await listDocsText(harness, aWon ? seeded.ctxB : seeded.ctxA);
    expect(loserDocs[0]!.dirty).toBe(true);

    // 새 세션으로 재개방해 성공한 값 확인(패자 값은 디스크에 없다).
    const checkCtx = makeCtx();
    await harness.call('office_document_open', { workspaceId: 'ws', path: seeded.path, documentId: 'check' }, checkCtx);
    const text = await readValue(format, checkCtx, 'check');
    const winnerValue = aWon ? 'from-a' : 'from-b';
    const loserValue = aWon ? 'from-b' : 'from-a';
    expect(text).toContain(winnerValue);
    expect(text).not.toContain(loserValue);
    await expectNoTempFiles(workspaceRoot, [seeded.path]);
  });

  it('실패한 세션의 저장은 디스크 원본(먼저 저장된 수정본)을 한 바이트도 바꾸지 않는다', async () => {
    const seeded = await seedAndOpen('xlsx');
    const editA = await editSession('xlsx', seeded.ctxA, 'session-a', seeded.revA0, 'from-a');
    const editB = await editSession('xlsx', seeded.ctxB, 'session-b', seeded.revB0, 'from-b');

    // A를 먼저 확실히 저장한 뒤 B가 저장 시도 → B는 반드시 EXTERNAL_MODIFICATION.
    const saveA = await harness.call('office_document_save', { documentId: 'session-a', expectedRevision: editA.revision }, seeded.ctxA);
    const savedA = okOf(saveA).saved as { sha256: string };
    const afterA = new Uint8Array(await readFile(seeded.filePath));
    expect(sha256Hex(afterA)).toBe(savedA.sha256);

    const saveB = await harness.call('office_document_save', { documentId: 'session-b', expectedRevision: editB.revision }, seeded.ctxB);
    expect(saveB.isError).toBe(true);
    expect(payloadOf(saveB).code).toBe('EXTERNAL_MODIFICATION');

    const afterB = new Uint8Array(await readFile(seeded.filePath));
    expect(Buffer.compare(Buffer.from(afterA), Buffer.from(afterB))).toBe(0);
    expect(sha256Hex(afterB)).toBe(savedA.sha256);
    await expectNoTempFiles(workspaceRoot, [seeded.path]);
  });

  it('같은 세션의 중복 동시 save(동일 expectedRevision)는 데이터 손상 없이 같은 sha로 귀결된다', async () => {
    const seeded = await seedAndOpen('xlsx');
    const editA = await editSession('xlsx', seeded.ctxA, 'session-a', seeded.revA0, 'from-a');
    const results = await Promise.all([
      harness.call('office_document_save', { documentId: 'session-a', expectedRevision: editA.revision }, seeded.ctxA),
      harness.call('office_document_save', { documentId: 'session-a', expectedRevision: editA.revision }, seeded.ctxA),
    ]);
    for (const result of results) {
      expect(result.isError, JSON.stringify(result.content)).toBeFalsy();
    }
    const shas = results.map((result) => (okOf(result).saved as { sha256: string }).sha256);
    expect(shas[0]).toBe(shas[1]);
    expect(sha256Hex(new Uint8Array(await readFile(seeded.filePath)))).toBe(shas[0]);
    const docs = await listDocsText(harness, seeded.ctxA);
    expect(docs[0]!.dirty).toBe(false);
    await expectNoTempFiles(workspaceRoot, [seeded.path]);
  });

  it('경쟁 저장 중 하나가 revision 불일치면 STALE_REVISION으로 실패하고 디스크를 바꾸지 않는다', async () => {
    const seeded = await seedAndOpen('xlsx');
    const editA = await editSession('xlsx', seeded.ctxA, 'session-a', seeded.revA0, 'from-a');
    // 같은 세션에서 한 번 더 편집해 revision을 전진시킨 뒤, 이전 revision으로 저장 시도.
    const editA2 = await editSession('xlsx', seeded.ctxA, 'session-a', editA.revision, 'from-a2');

    const [stale, fresh] = await Promise.all([
      harness.call('office_document_save', { documentId: 'session-a', expectedRevision: editA.revision }, seeded.ctxA),
      harness.call('office_document_save', { documentId: 'session-a', expectedRevision: editA2.revision }, seeded.ctxA),
    ]);
    expect(stale.isError).toBe(true);
    expect(payloadOf(stale).code).toBe('STALE_REVISION');
    expect(fresh.isError, JSON.stringify(fresh.content)).toBeFalsy();
    const freshSha = (okOf(fresh).saved as { sha256: string }).sha256;
    expect(sha256Hex(new Uint8Array(await readFile(seeded.filePath)))).toBe(freshSha);

    const checkCtx = makeCtx();
    await harness.call('office_document_open', { workspaceId: 'ws', path: seeded.path, documentId: 'check' }, checkCtx);
    expect(await readValue('xlsx', checkCtx, 'check')).toBe('from-a2');
  });

  it('외부에서 파일을 바꾼 뒤 동시에 두 세션이 저장해도 둘 다 실패하고 외부 원본을 보존한다', async () => {
    const seeded = await seedAndOpen('xlsx');
    const editA = await editSession('xlsx', seeded.ctxA, 'session-a', seeded.revA0, 'from-a');
    const editB = await editSession('xlsx', seeded.ctxB, 'session-b', seeded.revB0, 'from-b');

    // 외부 도구가 디스크 파일을 바꾼다.
    const externalBytes = new Uint8Array(await readFile(seeded.filePath));
    externalBytes[externalBytes.length - 1] = (externalBytes[externalBytes.length - 1]! + 1) % 256;
    await writeFile(seeded.filePath, externalBytes);
    const externalDigest = sha256Hex(externalBytes);
    expect(externalDigest).not.toBe(seeded.initialDigest);

    const results = await Promise.all([
      harness.call('office_document_save', { documentId: 'session-a', expectedRevision: editA.revision }, seeded.ctxA),
      harness.call('office_document_save', { documentId: 'session-b', expectedRevision: editB.revision }, seeded.ctxB),
    ]);
    for (const result of results) {
      expect(result.isError).toBe(true);
      const payload = payloadOf(result);
      expect(payload.code).toBe('EXTERNAL_MODIFICATION');
      expect((payload.details as { actualDigest: string }).actualDigest).toBe(externalDigest);
    }
    expect(sha256Hex(new Uint8Array(await readFile(seeded.filePath)))).toBe(externalDigest);
    expect((await stat(seeded.filePath)).isFile()).toBe(true);
    await expectNoTempFiles(workspaceRoot, [seeded.path]);
  });
});

/* ------------------------------------------------------------------------- */
/* 대상 경로 락 — in-process 직렬화 · 프로세스 간 lockfile · stale 회수            */
/* ------------------------------------------------------------------------- */

describe('대상 경로 락 — 프로세스 내 직렬화 + 프로세스 간 lockfile', () => {
  let scratchDir: string;

  beforeEach(async () => {
    scratchDir = await mkdtemp(join(tmpdir(), 'pk26-r20-lock-test-'));
  });

  afterEach(async () => {
    await rm(scratchDir, { recursive: true, force: true });
  });

  it('withPathLock은 같은 키의 임계 구역을 FIFO로 직렬화한다(겹침 없음)', async () => {
    const key = join(scratchDir, 'in-process-key.xlsx');
    const events: string[] = [];
    let active = 0;
    let maxActive = 0;
    const job = (name: string, delay: number) =>
      withPathLock(key, async () => {
        active += 1;
        maxActive = Math.max(maxActive, active);
        events.push(`start-${name}`);
        await new Promise((resolve) => setTimeout(resolve, delay));
        events.push(`end-${name}`);
        active -= 1;
      });
    await Promise.all([job('a', 40), job('b', 5), job('c', 5)]);
    expect(maxActive).toBe(1);
    expect(events).toEqual(['start-a', 'end-a', 'start-b', 'end-b', 'start-c', 'end-c']);
  });

  it('죽은 pid의 stale lockfile은 회수되고 락을 얻는다', async () => {
    const key = join(scratchDir, 'stale-key.xlsx');
    const lockPath = lockFilePathFor(key);
    await mkdir(OFFICE_LOCK_DIR, { recursive: true });
    await writeFile(lockPath, JSON.stringify({ pid: 2147483646, token: 'dead', acquiredAt: Date.now() }));
    const outcome = await withPathLock(key, async () => 'acquired', { waitMs: 2_000 });
    expect(outcome).toBe('acquired');
    await expect(stat(lockPath)).rejects.toThrow();
  });

  it('살아 있는 다른 소유자의 락은 가로채지 않고 대기 시간 초과로 LOCK_TIMEOUT을 낸다', async () => {
    const key = join(scratchDir, 'live-key.xlsx');
    const lockPath = lockFilePathFor(key);
    await mkdir(OFFICE_LOCK_DIR, { recursive: true });
    const foreign = JSON.stringify({ pid: process.pid, token: 'foreign-live-lock', acquiredAt: Date.now() });
    await writeFile(lockPath, foreign);
    try {
      let ran = false;
      await expect(
        withPathLock(
          key,
          async () => {
            ran = true;
          },
          { waitMs: 150 },
        ),
      ).rejects.toMatchObject({ code: 'LOCK_TIMEOUT' });
      expect(ran).toBe(false);
      // 남의 락은 그대로 보존된다.
      expect(await readFile(lockPath, 'utf8')).toBe(foreign);
    } finally {
      await rm(lockPath, { force: true });
    }
  });

  it('다른 프로세스가 잡은 락을 기다렸다가 획득한다(프로세스 간 lockfile)', async () => {
    const key = join(scratchDir, 'cross-process-key.xlsx');
    const pathLockUrl = pathToFileURL(fileURLToPath(new URL('../src/path-lock.ts', import.meta.url))).href;
    const repoRoot = fileURLToPath(new URL('../../../', import.meta.url));
    const childCode = `
      import { writeFile } from 'node:fs/promises';
      import { withPathLock } from ${JSON.stringify(pathLockUrl)};
      await withPathLock(process.env.LOCK_KEY, async () => {
        await writeFile(process.env.LOCK_DIR + '/child-acquired', '1');
        await new Promise((resolve) => setTimeout(resolve, 700));
        await writeFile(process.env.LOCK_DIR + '/child-released', '1');
      });
    `;
    const child = spawn(
      process.execPath,
      ['--import', 'tsx/esm', '--input-type=module', '-e', childCode],
      {
        cwd: repoRoot,
        env: { ...process.env, LOCK_KEY: key, LOCK_DIR: scratchDir },
        stdio: ['ignore', 'pipe', 'pipe'],
      },
    );
    let childErr = '';
    child.stderr.on('data', (chunk: Buffer) => {
      childErr += chunk.toString();
    });
    const childExit = new Promise<number>((resolve) => {
      child.on('exit', (code) => resolve(code ?? -1));
    });

    // 자식이 락을 실제로 잡을 때까지 기다린다.
    const deadline = Date.now() + 15_000;
    for (;;) {
      try {
        await stat(join(scratchDir, 'child-acquired'));
        break;
      } catch {
        if (Date.now() > deadline) throw new Error(`child did not acquire the lock: ${childErr}`);
        await new Promise((resolve) => setTimeout(resolve, 20));
      }
    }

    // 부모(이 프로세스)가 같은 키로 락을 요청 → 자식이 풀 때까지 기다려야 한다.
    const startedAt = Date.now();
    let releasedVisible = false;
    await withPathLock(key, async () => {
      releasedVisible = await stat(join(scratchDir, 'child-released')).then(
        () => true,
        () => false,
      );
    });
    const waitedMs = Date.now() - startedAt;
    expect(await childExit).toBe(0);
    expect(releasedVisible, `자식이 락을 쥐고 있는 동안 부모가 진입했다 (${childErr})`).toBe(true);
    expect(waitedMs).toBeGreaterThanOrEqual(200);
    await expect(stat(lockFilePathFor(key))).rejects.toThrow();
  }, 30_000);
});
