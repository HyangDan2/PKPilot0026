/**
 * R2.0 Office MCP Module — 단위 · 정책 · 부정 경로 검증.
 *
 * 실제 엔진(`PptxDocument`·`DocxDocument`·`XlsxDocument`·생성 엔트리)과 임시 workspace
 * 파일로 돌린다. MCPilot0001 Runtime 없이도 핸들러를 직접 호출해 정책·세션·리비전·
 * digest·원본 보존 계약을 검증한다(플랫폼 실호환은 mcpilot0001-compat.test.ts / E2E).
 */

import { createHash } from 'node:crypto';
import { mkdir, mkdtemp, readFile, rm, stat, symlink, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

import { afterEach, beforeEach, describe, expect, it } from 'vitest';

import type { FormatFunctionManifest } from '@pkpilot0026/contracts';
import { sha256Hex, validateSchema } from '@pkpilot0026/core';
import { createDocx } from '@pkpilot0026/docx/create';
import { isWritingFunction } from '@pkpilot0026/mcp-adapter';
import { unzipMap } from '@pkpilot0026/opc';
import { createPptx } from '@pkpilot0026/pptx/create';

import {
  OFFICE_ERROR_DEFINITIONS,
  OFFICE_MCP_MODULE_ID,
  OFFICE_MCP_MODULE_VERSION,
  OFFICE_MCP_TOOL_MANIFEST_VERSION,
  buildOfficeToolManifests,
  classifyEngineEffect,
  createOfficeMcpModule,
  defaultPermissionFor,
  officeToolListJson,
  toOfficeToolName,
  type OfficeApprovalRequest,
  type OfficeExecutionContext,
  type OfficePermission,
  type OfficeToolDefinition,
  type OfficeToolResult,
} from '@pkpilot0026/office-mcp-module';
import { createWorkbook, writeXlsxBrowser } from '@pkpilot0026/xlsx';
import { XLSX_MANIFEST } from '@pkpilot0026/core';
import { DOCX_MANIFEST } from '@pkpilot0026/docx';
import { PPTX_MANIFEST } from '@pkpilot0026/pptx';

/* ------------------------------------------------------------------------- */
/* helpers                                                                    */
/* ------------------------------------------------------------------------- */

const noop = (): void => undefined;

function makeCtx(
  session: Map<string, unknown> = new Map(),
  options: { aborted?: boolean } = {},
): OfficeExecutionContext & { controller: AbortController } {
  const controller = new AbortController();
  if (options.aborted) controller.abort();
  return {
    requestId: 'req-1',
    jsonRpcId: 1,
    transport: 'stdio',
    moduleId: OFFICE_MCP_MODULE_ID,
    toolName: '',
    signal: controller.signal,
    deadlineEpochMs: Date.now() + 30_000,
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

function partHashes(bytes: Uint8Array): Record<string, string> {
  const out: Record<string, string> = {};
  for (const [name, data] of unzipMap(bytes)) {
    out[name] = createHash('sha256').update(data).digest('hex');
  }
  return out;
}

function diffParts(before: Uint8Array, after: Uint8Array): { changed: string[]; added: string[]; removed: string[] } {
  const a = partHashes(before);
  const b = partHashes(after);
  const changed = Object.keys(a).filter((key) => key in b && a[key] !== b[key]).sort();
  const added = Object.keys(b).filter((key) => !(key in a)).sort();
  const removed = Object.keys(a).filter((key) => !(key in b)).sort();
  return { changed, added, removed };
}

async function pptxBytes(): Promise<Uint8Array> {
  return createPptx({
    title: 'R2.0 synthetic deck',
    slides: [
      { title: 'Summary', bullets: ['Revenue 100'] },
      { title: 'Detail', bullets: ['alpha', 'beta'] },
    ],
  });
}

async function docxBytes(): Promise<Uint8Array> {
  return createDocx({
    title: 'R2.0 synthetic doc',
    paragraphs: [{ text: 'Heading', heading: true }, { text: 'Body text' }],
  });
}

function xlsxBytes(): Uint8Array {
  return writeXlsxBrowser(
    createWorkbook({
      meta: { title: 'R2.0 synthetic book' },
      sheets: [
        {
          name: 'Data',
          rows: [
            [{ value: 'Item' }, { value: 'Qty' }],
            [{ value: 'A' }, { value: 1 }],
            [{ value: 'B' }, { value: 2 }],
          ],
          tabColor: '#445566',
        },
        { name: 'Notes', rows: [[{ value: 'keep me' }]] },
      ],
    }),
  );
}

interface Harness {
  module: ReturnType<typeof createOfficeMcpModule>;
  tools: Map<string, OfficeToolDefinition>;
  approvals: OfficeApprovalRequest[];
  call(name: string, args: unknown, ctx?: OfficeExecutionContext): Promise<OfficeToolResult>;
}

function makeHarness(
  workspaces: Array<{ id: string; root: string }>,
  options: {
    approve?: boolean | ((request: OfficeApprovalRequest) => boolean | Promise<boolean>);
    permissions?: Record<string, OfficePermission>;
  } = {},
): Harness {
  const approvals: OfficeApprovalRequest[] = [];
  const approve = options.approve;
  const module = createOfficeMcpModule({
    workspaces,
    ...(approve !== undefined
      ? {
          approval: async (request: OfficeApprovalRequest) => {
            approvals.push(request);
            if (typeof approve === 'function') return approve(request);
            return approve;
          },
        }
      : {}),
    ...(options.permissions ? { permissions: options.permissions } : {}),
  });
  const tools = new Map(module.tools.map((tool) => [tool.name, tool] as const));
  const call = async (name: string, args: unknown, ctx: OfficeExecutionContext = makeCtx()): Promise<OfficeToolResult> => {
    const tool = tools.get(name);
    if (!tool) throw new Error(`tool not found: ${name}`);
    return tool.handler(args as Record<string, unknown>, { ...ctx, toolName: name });
  };
  return { module, tools, approvals, call };
}

/** 성공 결과는 outputSchema를 만족해야 한다(코어 부분 검증기로 확인). */
function expectOutputValid(tools: Map<string, OfficeToolDefinition>, name: string, result: OfficeToolResult): void {
  expect(result.isError, `${name}: ${JSON.stringify(result.content)}`).toBeFalsy();
  const tool = tools.get(name)!;
  const check = validateSchema(result.structuredContent, tool.outputSchema!);
  expect(check.violations, `${name} output schema violations`).toEqual([]);
}

/** 성공한 엔진 mutation 호출에서 새 revision을 꺼낸다. */
function revisionAfter(result: OfficeToolResult): string {
  const structured = result.structuredContent as { meta?: { revisionAfter?: string } } | undefined;
  return structured?.meta?.revisionAfter ?? '';
}

/** lifecycle 도구 출력에서 revision을 꺼낸다. */
function documentRevision(result: OfficeToolResult): string {
  const structured = result.structuredContent as { document?: { revision?: string } } | undefined;
  return structured?.document?.revision ?? '';
}

/* ------------------------------------------------------------------------- */
/* 1. 레지스트리 — 도구 이름 · 스키마 · 효과 · 오류 단일 정본                    */
/* ------------------------------------------------------------------------- */

describe('Office MCP Module registry — 단일 정본', () => {
  const manifests: FormatFunctionManifest[] = [PPTX_MANIFEST, DOCX_MANIFEST, XLSX_MANIFEST];
  const entries = buildOfficeToolManifests(manifests);

  it('엔진 118함수 + 생명주기 6도구 = 124, 이름 유일·MCPilot0001 패턴 일치·1:1 투영', () => {
    const list = officeToolListJson(manifests);
    expect(list.count).toBe(124);
    expect(list.engineCount).toBe(118);
    expect(list.lifecycleCount).toBe(6);
    expect(list.tools).toHaveLength(124);
    expect(new Set(entries.map((entry) => entry.name)).size).toBe(124);
    for (const entry of entries) {
      expect(entry.name, entry.name).toMatch(/^[a-zA-Z0-9_-]{1,64}$/);
    }
    const engineEntries = entries.filter((entry) => entry.kind === 'engine');
    const functionIds = engineEntries.map((entry) => entry.functionId!);
    expect(functionIds).toHaveLength(118);
    expect(new Set(functionIds.map(toOfficeToolName)).size).toBe(118);
    // 투영은 점→밑줄 기계적 규칙 하나뿐이다 — 역매핑도 유일하다.
    expect(toOfficeToolName('pptx.text.set')).toBe('pptx_text_set');
    expect(engineEntries.find((entry) => entry.name === 'pptx_text_set')?.functionId).toBe('pptx.text.set');
    expect(list.digest).toMatch(/^[0-9a-f]{64}$/);
    expect(officeToolListJson(manifests).digest).toBe(list.digest);
  });

  it('엔진 도구 schema는 mcp-adapter/manifest를 그대로 재사용한다', () => {
    for (const manifest of manifests) {
      for (const fn of manifest.functions) {
        const entry = entries.find((candidate) => candidate.functionId === fn.functionId)!;
        expect(entry.functionVersion).toBe(fn.version);
        expect(entry.sourceSchemaId).toBe(fn.input.schemaId);
        // outputSchema는 manifest 출력 스키마와 같은 객체(깊은 동등).
        expect(entry.outputSchema).toEqual(fn.output.schema);
        if (entry.requiresDocument) {
          const inputSchema = entry.inputSchema as {
            properties?: { input?: unknown; documentId?: unknown; expectedRevision?: unknown };
            required?: string[];
          };
          expect(inputSchema.required).toEqual(['documentId', 'input']);
          expect(inputSchema.properties?.input).toEqual(fn.input.schema);
        } else {
          // 새 문서 바이트를 내는 create 2종은 manifest 입력 스키마를 그대로 쓴다.
          expect(entry.inputSchema).toEqual(fn.input.schema);
          expect(fn.creates).toBe(true);
        }
      }
    }
  });

  it('효과 분류·기본 권한이 단일 표로 고정된다(조회/검증 allow, mutation ask, 삭제 deny)', () => {
    const byFunctionId = new Map(entries.map((entry) => [entry.functionId, entry] as const));
    const effect = (functionId: string) => byFunctionId.get(functionId)!.effect;
    const permission = (functionId: string) => byFunctionId.get(functionId)!.defaultPermission;

    // 조회·검증
    for (const id of [
      'pptx.slide.inspect',
      'pptx.text.find',
      'pptx.render.inspect',
      'pptx.capability.inventory',
      'pptx.ref.check',
      'pptx.ref.refresh',
      'pptx.history.state',
      'pptx.transaction.status',
      'docx.paragraph.list',
      'docx.capability.inventory',
      'xlsx.sheet.list',
      'xlsx.sheet.read',
      'xlsx.history.state',
    ]) {
      expect(effect(id), id).toMatch(/read/);
      expect(permission(id), id).toBe('allow');
    }
    // mutation
    for (const id of [
      'pptx.text.set',
      'pptx.shape.setFill',
      'docx.text.set',
      'docx.paragraph.format',
      'xlsx.cell.set',
      'xlsx.rows.insert',
      'xlsx.range.style',
      'pptx.batch.execute',
      'docx.transaction.apply',
      'pptx.history.undo',
      'xlsx.styles.compact',
    ]) {
      expect(effect(id), id).toBe('mutation');
      expect(permission(id), id).toBe('ask');
    }
    // 삭제 — 기본 deny
    for (const id of [
      'pptx.slide.delete',
      'pptx.shape.delete',
      'pptx.table.deleteRow',
      'docx.paragraph.delete',
      'docx.table.deleteColumn',
      'docx.headerFooter.remove',
      'xlsx.sheet.remove',
      'xlsx.rows.delete',
      'xlsx.cols.delete',
      'xlsx.range.clear',
    ]) {
      expect(effect(id), id).toBe('delete');
      expect(permission(id), id).toBe('deny');
    }
    // 새 문서 바이트
    for (const id of ['pptx.presentation.create', 'docx.document.create']) {
      expect(effect(id), id).toBe('create');
      expect(permission(id), id).toBe('ask');
    }
    // 생명주기
    const lifecycle = new Map(
      entries.filter((entry) => entry.kind === 'lifecycle').map((entry) => [entry.name, entry] as const),
    );
    expect(lifecycle.get('office_document_open')?.defaultPermission).toBe('allow');
    expect(lifecycle.get('office_document_validate')?.defaultPermission).toBe('allow');
    expect(lifecycle.get('office_document_list')?.defaultPermission).toBe('allow');
    expect(lifecycle.get('office_document_close')?.defaultPermission).toBe('allow');
    expect(lifecycle.get('office_document_create')?.defaultPermission).toBe('ask');
    expect(lifecycle.get('office_document_save')?.defaultPermission).toBe('ask');

    // 분류 누락 0 — 모든 엔진 함수가 네 효과 중 하나로만 분류된다.
    for (const manifest of manifests) {
      for (const fn of manifest.functions) {
        const classified = classifyEngineEffect(fn);
        expect(['read', 'mutation', 'create', 'delete']).toContain(classified);
      }
    }
    // 수정 전 결함 증거: 기존 adapters/mcp 동사 목록 분류는 조회 함수를 쓰기(destructive)로
    // 잘못 분류했다. 모듈 정책은 이를 바로잡는다.
    expect(isWritingFunction('xlsx.sheet.read')).toBe(true);
    expect(isWritingFunction('pptx.capability.inventory')).toBe(true);
    expect(isWritingFunction('pptx.ref.refresh')).toBe(true);
    expect(byFunctionId.get('xlsx.sheet.read')?.defaultPermission).toBe('allow');
    expect(byFunctionId.get('pptx.capability.inventory')?.defaultPermission).toBe('allow');
    expect(byFunctionId.get('pptx.ref.refresh')?.defaultPermission).toBe('allow');
    expect(defaultPermissionFor('delete')).toBe('deny');
  });

  it('설명은 1024자 이하, 오류 코드는 단일 표에 존재, 버전 고정', () => {
    const errorCodes = new Set(OFFICE_ERROR_DEFINITIONS.map((definition) => definition.code));
    for (const entry of entries) {
      expect(entry.description.length, entry.name).toBeGreaterThan(0);
      expect(entry.description.length, entry.name).toBeLessThanOrEqual(1024);
      for (const code of entry.errorCodes) {
        expect(errorCodes.has(code), `${entry.name}: ${code}`).toBe(true);
      }
      expect(entry.toolManifestVersion).toBe(OFFICE_MCP_TOOL_MANIFEST_VERSION);
      expect(entry.inputSchemaDigest).toMatch(/^[0-9a-f]{64}$/);
      expect(entry.outputSchemaDigest).toMatch(/^[0-9a-f]{64}$/);
    }
    expect(OFFICE_MCP_MODULE_ID).toBe('office');
    expect(OFFICE_MCP_MODULE_VERSION).toBe('2.0.0');
  });

  it('잘못된 권한 재정의·미등록 도구 키는 모듈 생성에서 거부한다(fail-closed)', () => {
    const dir = tmpdir();
    expect(() =>
      createOfficeMcpModule({ workspaces: [{ id: 'ws', root: dir }], permissions: { not_a_tool: 'allow' } }),
    ).toThrow(/unknown tool/);
    expect(() =>
      createOfficeMcpModule({
        workspaces: [{ id: 'ws', root: dir }],
        permissions: { pptx_text_set: 'everything' as never },
      }),
    ).toThrow(/Invalid permission/);
    expect(() => createOfficeMcpModule({ workspaces: [{ id: 'BAD ID', root: dir }] })).toThrow(/Invalid workspace id/);
    expect(() => createOfficeMcpModule({ workspaces: [{ id: 'ws', root: 'relative/path' }] })).toThrow(/absolute/);
  });
});

/* ------------------------------------------------------------------------- */
/* 2. 생명주기 · 엔진 실행 · 부정 경로                                          */
/* ------------------------------------------------------------------------- */

describe('Office MCP Module — 파일/Session/Revision/Digest 계약', () => {
  let workspaceRoot: string;
  let outsideDir: string;
  let harness: Harness;

  beforeEach(async () => {
    workspaceRoot = await mkdtemp(join(tmpdir(), 'pk26-r20-ws-'));
    outsideDir = await mkdtemp(join(tmpdir(), 'pk26-r20-outside-'));
    await mkdir(join(workspaceRoot, 'docs'), { recursive: true });
    harness = makeHarness([{ id: 'ws', root: workspaceRoot }], { approve: true });
  });

  afterEach(async () => {
    await rm(workspaceRoot, { recursive: true, force: true });
    await rm(outsideDir, { recursive: true, force: true });
  });

  it('workspace 밖 경로·상위 탐색·절대 경로·심볼릭 링크·미등록 workspace를 거부한다', async () => {
    await writeFile(join(workspaceRoot, 'docs', 'ok.pptx'), await pptxBytes());
    const secret = join(outsideDir, 'secret.pptx');
    await writeFile(secret, await pptxBytes());
    await symlink(secret, join(workspaceRoot, 'docs', 'link.pptx'));

    const ctx = makeCtx();
    const cases: Array<[unknown, string]> = [
      ['docs/../../etc/passwd', 'PATH_OUTSIDE_WORKSPACE'],
      ['../secret.pptx', 'PATH_OUTSIDE_WORKSPACE'],
      ['/etc/passwd', 'PATH_OUTSIDE_WORKSPACE'],
      ['docs\\ok.pptx', 'PATH_OUTSIDE_WORKSPACE'],
      ['docs//ok.pptx', 'PATH_OUTSIDE_WORKSPACE'],
      ['docs/./ok.pptx', 'PATH_OUTSIDE_WORKSPACE'],
      ['docs/link.pptx', 'PATH_OUTSIDE_WORKSPACE'],
    ];
    for (const [path, code] of cases) {
      const result = await harness.call('office_document_open', { workspaceId: 'ws', path }, ctx);
      expect(result.isError, String(path)).toBe(true);
      expect(payloadOf(result).code, String(path)).toBe(code);
    }
    const unknownWorkspace = await harness.call('office_document_open', { workspaceId: 'nope', path: 'docs/ok.pptx' }, ctx);
    expect(unknownWorkspace.isError).toBe(true);
    expect(payloadOf(unknownWorkspace).code).toBe('WORKSPACE_NOT_FOUND');

    const missing = await harness.call('office_document_open', { workspaceId: 'ws', path: 'docs/missing.pptx' }, ctx);
    expect(missing.isError).toBe(true);
    expect(payloadOf(missing).code).toBe('FILE_NOT_FOUND');

    const ok = await harness.call('office_document_open', { workspaceId: 'ws', path: 'docs/ok.pptx' }, ctx);
    expectOutputValid(harness.tools, 'office_document_open', ok);
    const info = (ok.structuredContent as { document: { fileRef: string; path: string } }).document;
    expect(info.path).toBe('docs/ok.pptx');
    expect(info.fileRef).toBe('office://ws/docs/ok.pptx');
  });

  it('XLSX 생성→읽기→부분 수정→검증→저장→재개방 + 비대상 파트 보존', async () => {
    const ctx = makeCtx();
    const created = await harness.call(
      'office_document_create',
      {
        workspaceId: 'ws',
        path: 'docs/book.xlsx',
        format: 'xlsx',
        documentId: 'doc-xlsx',
        spec: {
          meta: { title: 'Q1' },
          sheets: [
            {
              name: 'Data',
              rows: [
                ['Item', 'Qty'],
                ['A', 1],
                ['B', 2],
              ],
            },
            { name: 'Notes', rows: [['keep me']] },
          ],
        },
      },
      ctx,
    );
    expectOutputValid(harness.tools, 'office_document_create', created);
    expect(harness.approvals.map((request) => request.tool)).toEqual(['office_document_create']);
    expect(harness.approvals[0]?.permission).toBe('ask');
    const createdInfo = (created.structuredContent as { document: { revision: string; originalDigest: string; byteLength: number } }).document;
    const filePath = join(workspaceRoot, 'docs', 'book.xlsx');
    expect(sha256Hex(new Uint8Array(await readFile(filePath)))).toBe(createdInfo.originalDigest);
    const beforeEdit = new Uint8Array(await readFile(filePath));

    // 읽기
    const read = await harness.call('xlsx_sheet_read', { documentId: 'doc-xlsx', input: { sheet: 'Data' } }, ctx);
    expectOutputValid(harness.tools, 'xlsx_sheet_read', read);
    const readValue = (read.structuredContent as { value: { rows: unknown[][] } }).value;
    expect(readValue.rows).toHaveLength(3);
    expect(harness.approvals).toHaveLength(1); // 조회는 승인 없이 allow

    // 부분 수정
    const revBefore = createdInfo.revision;
    const set = await harness.call(
      'xlsx_cell_set',
      { documentId: 'doc-xlsx', expectedRevision: revBefore, input: { sheet: 'Data', address: 'B2', value: { kind: 'number', value: 99 } } },
      ctx,
    );
    expectOutputValid(harness.tools, 'xlsx_cell_set', set);
    const revAfter = revisionAfter(set);
    expect(revAfter).not.toBe(revBefore);
    expect(harness.approvals).toHaveLength(2); // mutation ask

    // 검증
    const validate = await harness.call('office_document_validate', { documentId: 'doc-xlsx' }, ctx);
    expectOutputValid(harness.tools, 'office_document_validate', validate);
    expect((validate.structuredContent as { validation: { ok: boolean }; revision: string }).validation.ok).toBe(true);
    expect((validate.structuredContent as { revision: string }).revision).toBe(revAfter);

    // 저장
    const saved = await harness.call('office_document_save', { documentId: 'doc-xlsx', expectedRevision: revAfter }, ctx);
    expectOutputValid(harness.tools, 'office_document_save', saved);
    const savedValue = (saved.structuredContent as { saved: { sha256: string; revision: string; noOp: boolean; byteLength: number } }).saved;
    expect(savedValue.noOp).toBe(false);
    expect(sha256Hex(new Uint8Array(await readFile(filePath)))).toBe(savedValue.sha256);

    // 비대상 파트 보존 — 대상 시트(xl/worksheets/sheet1.xml)만 바뀌어야 한다.
    const afterSaved = new Uint8Array(await readFile(filePath));
    const diff = diffParts(beforeEdit, afterSaved);
    expect(diff.changed).toEqual(['xl/worksheets/sheet1.xml']);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);

    // 닫고 재개방 — 새 세션 바인딩에서 저장 값이 실제로 보인다.
    const closed = await harness.call('office_document_close', { documentId: 'doc-xlsx' }, ctx);
    expectOutputValid(harness.tools, 'office_document_close', closed);
    const reopened = await harness.call('office_document_open', { workspaceId: 'ws', path: 'docs/book.xlsx', documentId: 'doc-xlsx-2' }, ctx);
    expectOutputValid(harness.tools, 'office_document_open', reopened);
    const reopenedInfo = (reopened.structuredContent as { document: { originalDigest: string } }).document;
    expect(reopenedInfo.originalDigest).toBe(savedValue.sha256);
    const readAgain = await harness.call('xlsx_sheet_read', { documentId: 'doc-xlsx-2', input: { sheet: 'Data' } }, ctx);
    expectOutputValid(harness.tools, 'xlsx_sheet_read', readAgain);
    const rowsAgain = (readAgain.structuredContent as { value: { rows: Array<Array<{ value?: unknown }>> } }).value.rows;
    expect(rowsAgain[1]?.[1]?.value).toBe(99);
  });

  it('PPTX 생성→읽기→부분 수정→저장→재개방 + 비대상 파트 보존', async () => {
    const ctx = makeCtx();
    const created = await harness.call(
      'office_document_create',
      {
        workspaceId: 'ws',
        path: 'docs/deck.pptx',
        format: 'pptx',
        documentId: 'doc-pptx',
        spec: { title: 'Deck', slides: [{ title: 'Summary' }, { title: 'Detail', bullets: ['alpha', 'beta'] }] },
      },
      ctx,
    );
    expectOutputValid(harness.tools, 'office_document_create', created);
    const filePath = join(workspaceRoot, 'docs', 'deck.pptx');
    const beforeEdit = new Uint8Array(await readFile(filePath));
    const rev0 = documentRevision(created);

    const inspect = await harness.call('pptx_slide_inspect', { documentId: 'doc-pptx', input: { slideIndex: 1 } }, ctx);
    expectOutputValid(harness.tools, 'pptx_slide_inspect', inspect);

    const replace = await harness.call(
      'pptx_text_replace',
      { documentId: 'doc-pptx', expectedRevision: rev0, input: { find: 'alpha', replace: 'gamma' } },
      ctx,
    );
    expectOutputValid(harness.tools, 'pptx_text_replace', replace);
    const rev1 = revisionAfter(replace);
    expect(rev1).not.toBe(rev0);

    const saved = await harness.call('office_document_save', { documentId: 'doc-pptx', expectedRevision: rev1 }, ctx);
    expectOutputValid(harness.tools, 'office_document_save', saved);
    const afterSaved = new Uint8Array(await readFile(filePath));
    const diff = diffParts(beforeEdit, afterSaved);
    expect(diff.changed).toEqual(['ppt/slides/slide2.xml']);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
    // 비대상 슬라이드(slide1)·테마·레이아웃은 바이트 동일.
    const beforeParts = partHashes(beforeEdit);
    const afterParts = partHashes(afterSaved);
    for (const part of Object.keys(beforeParts).filter((key) => key !== 'ppt/slides/slide2.xml')) {
      expect(afterParts[part], part).toBe(beforeParts[part]);
    }

    await harness.call('office_document_close', { documentId: 'doc-pptx' }, ctx);
    const reopened = await harness.call('office_document_open', { workspaceId: 'ws', path: 'docs/deck.pptx', documentId: 'doc-pptx-2' }, ctx);
    expectOutputValid(harness.tools, 'office_document_open', reopened);
    const find = await harness.call('pptx_text_find', { documentId: 'doc-pptx-2', input: { text: 'gamma' } }, ctx);
    expectOutputValid(harness.tools, 'pptx_text_find', find);
    expect(JSON.stringify(find.structuredContent)).toContain('gamma');
    const render = await harness.call('pptx_render_inspect', { documentId: 'doc-pptx-2', input: { include: ['text'] } }, ctx);
    expectOutputValid(harness.tools, 'pptx_render_inspect', render);
    expect(JSON.stringify(render.structuredContent)).toContain('gamma');
    expect(JSON.stringify(render.structuredContent)).toContain('beta');
  });

  it('DOCX 생성→읽기→부분 수정→저장→재개방 + 본문 파트만 변경', async () => {
    const ctx = makeCtx();
    const created = await harness.call(
      'office_document_create',
      {
        workspaceId: 'ws',
        path: 'docs/report.docx',
        format: 'docx',
        documentId: 'doc-docx',
        spec: { title: 'Report', paragraphs: [{ text: 'Heading', heading: true }, { text: 'Body text' }] },
      },
      ctx,
    );
    expectOutputValid(harness.tools, 'office_document_create', created);
    const filePath = join(workspaceRoot, 'docs', 'report.docx');
    const beforeEdit = new Uint8Array(await readFile(filePath));
    const rev0 = documentRevision(created);

    const paragraphs = await harness.call('docx_paragraph_list', { documentId: 'doc-docx', input: {} }, ctx);
    expectOutputValid(harness.tools, 'docx_paragraph_list', paragraphs);

    const setText = await harness.call(
      'docx_text_set',
      { documentId: 'doc-docx', expectedRevision: rev0, input: { kind: 'paragraph', paragraphIndex: 1, runIndex: 0, text: 'Edited body' } },
      ctx,
    );
    expectOutputValid(harness.tools, 'docx_text_set', setText);
    const rev1 = revisionAfter(setText);
    expect(rev1).not.toBe(rev0);

    const validated = await harness.call('office_document_validate', { documentId: 'doc-docx' }, ctx);
    expectOutputValid(harness.tools, 'office_document_validate', validated);
    expect((validated.structuredContent as { validation: { ok: boolean } }).validation.ok).toBe(true);

    const saved = await harness.call('office_document_save', { documentId: 'doc-docx', expectedRevision: rev1 }, ctx);
    expectOutputValid(harness.tools, 'office_document_save', saved);
    const afterSaved = new Uint8Array(await readFile(filePath));
    const diff = diffParts(beforeEdit, afterSaved);
    expect(diff.changed).toEqual(['word/document.xml']);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);

    await harness.call('office_document_close', { documentId: 'doc-docx' }, ctx);
    const reopened = await harness.call('office_document_open', { workspaceId: 'ws', path: 'docs/report.docx', documentId: 'doc-docx-2' }, ctx);
    expectOutputValid(harness.tools, 'office_document_open', reopened);
    const listed = await harness.call('docx_paragraph_list', { documentId: 'doc-docx-2', input: {} }, ctx);
    expectOutputValid(harness.tools, 'docx_paragraph_list', listed);
    const text = JSON.stringify(listed.structuredContent);
    expect(text).toContain('Edited body');
    expect(text).toContain('Heading');
  });

  it('no-op 저장은 디스크 바이트를 그대로 보존한다(noOp:true)', async () => {
    const ctx = makeCtx();
    const created = await harness.call(
      'office_document_create',
      { workspaceId: 'ws', path: 'docs/noop.docx', format: 'docx', documentId: 'doc-noop', spec: {} },
      ctx,
    );
    expectOutputValid(harness.tools, 'office_document_create', created);
    const rev = documentRevision(created);
    const saved = await harness.call('office_document_save', { documentId: 'doc-noop', expectedRevision: rev }, ctx);
    expectOutputValid(harness.tools, 'office_document_save', saved);
    expect((saved.structuredContent as { saved: { noOp: boolean } }).saved.noOp).toBe(true);
  });

  it('권한 정책: 삭제 deny · mutation 미승인 거부 · 승인 훅 없음 거부 · 조회 allow', async () => {
    // 승인 훅 없음 → ask 도구는 항상 APPROVAL_REQUIRED
    const strict = makeHarness([{ id: 'ws', root: workspaceRoot }]);
    const strictCtx = makeCtx();
    const deniedCreate = await strict.call(
      'office_document_create',
      { workspaceId: 'ws', path: 'docs/nope.docx', format: 'docx', documentId: 'd1', spec: {} },
      strictCtx,
    );
    expect(deniedCreate.isError).toBe(true);
    expect(payloadOf(deniedCreate).code).toBe('APPROVAL_REQUIRED');
    await expect(stat(join(workspaceRoot, 'docs', 'nope.docx'))).rejects.toThrow();

    // 열기(allow)는 승인 없이 허용
    await writeFile(join(workspaceRoot, 'docs', 'open.pptx'), await pptxBytes());
    const opened = await strict.call('office_document_open', { workspaceId: 'ws', path: 'docs/open.pptx', documentId: 'open-1' }, strictCtx);
    expectOutputValid(strict.tools, 'office_document_open', opened);
    const rev = documentRevision(opened);

    // mutation 미승인 → APPROVAL_REQUIRED + 문서 무변경
    const deniedMutation = await strict.call(
      'pptx_text_replace',
      { documentId: 'open-1', expectedRevision: rev, input: { find: 'Revenue 100', replace: 'X' } },
      makeCtx(strictCtx.session),
    );
    expect(deniedMutation.isError).toBe(true);
    expect(payloadOf(deniedMutation).code).toBe('APPROVAL_REQUIRED');
    const still = await strict.call('office_document_validate', { documentId: 'open-1' }, strictCtx);
    expect((still.structuredContent as { revision: string }).revision).toBe(rev);

    // 삭제 도구 — host 승인이 있어도 기본 정책 deny (harness는 approve:true지만 deny가 먼저다)
    const threatenCtx = makeCtx();
    await harness.call(
      'office_document_create',
      { workspaceId: 'ws', path: 'docs/delete.pptx', format: 'pptx', documentId: 'doc-delete', spec: {} },
      threatenCtx,
    );
    const deleteRev = (
      await harness.call('office_document_validate', { documentId: 'doc-delete' }, threatenCtx)
    ).structuredContent!.revision as string;
    const approvalsBeforeDelete = harness.approvals.length;
    const deniedDelete = await harness.call('pptx_slide_delete', { documentId: 'doc-delete', expectedRevision: deleteRev, input: { slideIndex: 1 } }, threatenCtx);
    expect(deniedDelete.isError).toBe(true);
    expect(payloadOf(deniedDelete).code).toBe('PERMISSION_DENIED');
    expect(harness.approvals).toHaveLength(approvalsBeforeDelete);

    // 배치 안의 삭제 하위 명령도 같은 deny — 우회 불가
    const batch = await harness.call(
      'pptx_batch_execute',
      {
        documentId: 'doc-delete',
        expectedRevision: deleteRev,
        input: {
          operations: [
            { operationId: 'op1', functionId: 'pptx.text.replace', request: { find: 'alpha', replace: 'Y' } },
            { operationId: 'op2', functionId: 'pptx.slide.delete', request: { slideIndex: 2 } },
          ],
        },
      },
      threatenCtx,
    );
    expect(batch.isError).toBe(true);
    expect(payloadOf(batch).code).toBe('PERMISSION_DENIED');
    const details = payloadOf(batch).details as { violations?: Array<{ functionId: string; reason: string }> };
    expect(details.violations?.[0]?.functionId).toBe('pptx.slide.delete');
    expect(details.violations?.[0]?.reason).toBe('subcommand-denied');
    expect(harness.approvals).toHaveLength(approvalsBeforeDelete);

    // 미등록 하위 명령도 거부
    const unknownSub = await harness.call(
      'pptx_batch_execute',
      {
        documentId: 'doc-delete',
        expectedRevision: deleteRev,
        input: { operations: [{ operationId: 'op1', functionId: 'pptx.evil.exec', request: {} }] },
      },
      threatenCtx,
    );
    expect(unknownSub.isError).toBe(true);
    expect(payloadOf(unknownSub).code).toBe('PERMISSION_DENIED');

    // host가 명시적으로 삭제를 ask로 재정의하면 승인 경로로만 허용된다.
    const permissive = makeHarness([{ id: 'ws', root: workspaceRoot }], {
      approve: true,
      permissions: { pptx_slide_delete: 'ask' },
    });
    const permissiveCtx = makeCtx();
    const opened2 = await permissive.call('office_document_open', { workspaceId: 'ws', path: 'docs/open.pptx', documentId: 'open-2' }, permissiveCtx);
    const rev2 = documentRevision(opened2);
    const deleteViaPolicy = await permissive.call(
      'pptx_slide_delete',
      { documentId: 'open-2', expectedRevision: rev2, input: { slideIndex: 2 } },
      permissiveCtx,
    );
    expectOutputValid(permissive.tools, 'pptx_slide_delete', deleteViaPolicy);
  });

  it('리비전: mutation은 expectedRevision 필수 · 불일치 STALE_REVISION · 문서 무변경', async () => {
    const ctx = makeCtx();
    const created = await harness.call(
      'office_document_create',
      { workspaceId: 'ws', path: 'docs/rev.pptx', format: 'pptx', documentId: 'doc-rev', spec: {} },
      ctx,
    );
    expectOutputValid(harness.tools, 'office_document_create', created);
    const rev0 = documentRevision(created);

    const missing = await harness.call('pptx_text_replace', { documentId: 'doc-rev', input: { find: '첫 번째 항목', replace: 'X' } }, ctx);
    expect(missing.isError).toBe(true);
    expect(payloadOf(missing).code).toBe('REVISION_REQUIRED');

    const wrong = await harness.call(
      'pptx_text_replace',
      { documentId: 'doc-rev', expectedRevision: 'sha256:000000000000:1', input: { find: '첫 번째 항목', replace: 'X' } },
      ctx,
    );
    expect(wrong.isError).toBe(true);
    expect(payloadOf(wrong).code).toBe('STALE_REVISION');
    const check = await harness.call('office_document_validate', { documentId: 'doc-rev' }, ctx);
    expect((check.structuredContent as { revision: string }).revision).toBe(rev0);

    // 정상 mutation → revision 변경 → 이전 revision 재사용은 STALE
    const first = await harness.call(
      'pptx_text_replace',
      { documentId: 'doc-rev', expectedRevision: rev0, input: { find: '첫 번째 항목', replace: '바뀐 항목' } },
      ctx,
    );
    expectOutputValid(harness.tools, 'pptx_text_replace', first);
    const rev1 = revisionAfter(first);
    expect(rev1).not.toBe(rev0);
    const staleAfter = await harness.call(
      'pptx_text_replace',
      { documentId: 'doc-rev', expectedRevision: rev0, input: { find: '바뀐 항목', replace: 'Nope' } },
      ctx,
    );
    expect(staleAfter.isError).toBe(true);
    expect(payloadOf(staleAfter).code).toBe('STALE_REVISION');

    const staleSave = await harness.call('office_document_save', { documentId: 'doc-rev', expectedRevision: rev0 }, ctx);
    expect(staleSave.isError).toBe(true);
    expect(payloadOf(staleSave).code).toBe('STALE_REVISION');
  });

  it('외부 변경(digest 불일치)이 있으면 저장을 거부하고 디스크 파일을 보존한다', async () => {
    const ctx = makeCtx();
    const created = await harness.call(
      'office_document_create',
      { workspaceId: 'ws', path: 'docs/ext.docx', format: 'docx', documentId: 'doc-ext', spec: {} },
      ctx,
    );
    const rev0 = documentRevision(created);
    const edited = await harness.call(
      'docx_text_set',
      { documentId: 'doc-ext', expectedRevision: rev0, input: { kind: 'paragraph', paragraphIndex: 0, runIndex: 0, text: 'New heading' } },
      ctx,
    );
    expectOutputValid(harness.tools, 'docx_text_set', edited);
    const rev1 = revisionAfter(edited);

    // 외부에서 파일을 바꾼다.
    const external = await createDocx({ title: 'External change', paragraphs: [{ text: 'external' }] });
    const filePath = join(workspaceRoot, 'docs', 'ext.docx');
    await writeFile(filePath, external);
    const externalDigest = sha256Hex(external);

    const save = await harness.call('office_document_save', { documentId: 'doc-ext', expectedRevision: rev1 }, ctx);
    expect(save.isError).toBe(true);
    const payload = payloadOf(save);
    expect(payload.code).toBe('EXTERNAL_MODIFICATION');
    expect((payload.details as { actualDigest: string }).actualDigest).toBe(externalDigest);
    // 디스크 파일은 외부 바이트 그대로(덮어쓰지 않음).
    expect(sha256Hex(new Uint8Array(await readFile(filePath)))).toBe(externalDigest);
  });

  it('다른 세션의 documentId 접근은 SESSION_MISMATCH, 없는 문서는 DOCUMENT_NOT_FOUND', async () => {
    const ctxA = makeCtx();
    const ctxB = makeCtx();
    const created = await harness.call(
      'office_document_create',
      { workspaceId: 'ws', path: 'docs/sess.pptx', format: 'pptx', documentId: 'doc-sess', spec: {} },
      ctxA,
    );
    const rev = documentRevision(created);

    const listA = await harness.call('office_document_list', {}, makeCtx(ctxA.session));
    expectOutputValid(harness.tools, 'office_document_list', listA);
    expect((listA.structuredContent as { documents: Array<{ documentId: string }> }).documents.map((d) => d.documentId)).toEqual(['doc-sess']);
    const listB = await harness.call('office_document_list', {}, makeCtx(ctxB.session));
    expect((listB.structuredContent as { documents: unknown[] }).documents).toEqual([]);

    const readB = await harness.call('pptx_slide_inspect', { documentId: 'doc-sess', input: { slideIndex: 1 } }, ctxB);
    expect(readB.isError).toBe(true);
    expect(payloadOf(readB).code).toBe('SESSION_MISMATCH');

    const mutateB = await harness.call(
      'pptx_text_replace',
      { documentId: 'doc-sess', expectedRevision: rev, input: { find: 'Office Standalone', replace: 'Hijack' } },
      ctxB,
    );
    expect(mutateB.isError).toBe(true);
    expect(payloadOf(mutateB).code).toBe('SESSION_MISMATCH');

    const saveB = await harness.call('office_document_save', { documentId: 'doc-sess', expectedRevision: rev }, ctxB);
    expect(saveB.isError).toBe(true);
    expect(payloadOf(saveB).code).toBe('SESSION_MISMATCH');

    const closeB = await harness.call('office_document_close', { documentId: 'doc-sess' }, ctxB);
    expect(closeB.isError).toBe(true);
    expect(payloadOf(closeB).code).toBe('SESSION_MISMATCH');

    const unknown = await harness.call('office_document_validate', { documentId: 'nope' }, ctxA);
    expect(unknown.isError).toBe(true);
    expect(payloadOf(unknown).code).toBe('DOCUMENT_NOT_FOUND');

    // 같은 세션에서 documentId 재사용은 DOCUMENT_EXISTS
    const dup = await harness.call('office_document_open', { workspaceId: 'ws', path: 'docs/sess.pptx', documentId: 'doc-sess' }, ctxA);
    expect(dup.isError).toBe(true);
    expect(payloadOf(dup).code).toBe('DOCUMENT_EXISTS');
  });

  it('잘못된 인자·엔진 실패·취소는 정상 오류로 반환하고 문서를 바꾸지 않는다(no silent success)', async () => {
    const ctx = makeCtx();
    const created = await harness.call(
      'office_document_create',
      { workspaceId: 'ws', path: 'docs/fail.xlsx', format: 'xlsx', documentId: 'doc-fail', spec: { sheets: [{ name: 'S', rows: [['a']] }] } },
      ctx,
    );
    const rev = documentRevision(created);

    // 엔진 입력 스키마 위반 → INVALID_REQUEST + 무변경
    const invalid = await harness.call(
      'xlsx_cell_set',
      { documentId: 'doc-fail', expectedRevision: rev, input: { sheet: 'S', value: { kind: 'number', value: 1 } } },
      ctx,
    );
    expect(invalid.isError).toBe(true);
    expect(payloadOf(invalid).code).toBe('INVALID_REQUEST');
    expect((await harness.call('office_document_validate', { documentId: 'doc-fail' }, ctx)).structuredContent).toMatchObject({ revision: rev });

    // 없는 대상 → TARGET_NOT_FOUND + 무변경
    const notFound = await harness.call(
      'xlsx_cell_set',
      { documentId: 'doc-fail', expectedRevision: rev, input: { sheet: 'Missing', address: 'A1', value: { kind: 'string', value: 'x' } } },
      ctx,
    );
    expect(notFound.isError).toBe(true);
    expect(['TARGET_NOT_FOUND', 'PART_NOT_FOUND', 'INVALID_REQUEST']).toContain(String(payloadOf(notFound).code));
    expect((await harness.call('office_document_validate', { documentId: 'doc-fail' }, ctx)).structuredContent).toMatchObject({ revision: rev });

    // input이 객체가 아니면 INVALID_REQUEST
    const badEnvelope = await harness.call('xlsx_sheet_list', { documentId: 'doc-fail', input: 'not-an-object' }, ctx);
    expect(badEnvelope.isError).toBe(true);
    expect(payloadOf(badEnvelope).code).toBe('INVALID_REQUEST');

    // 사전 취소(aborted) → TOOL_CANCELLED, 문서 무변경
    const abortedCtx = makeCtx(ctx.session, { aborted: true });
    const cancelled = await harness.call(
      'xlsx_cell_set',
      { documentId: 'doc-fail', expectedRevision: rev, input: { sheet: 'S', address: 'A1', value: { kind: 'string', value: 'cancel' } } },
      abortedCtx,
    );
    expect(cancelled.isError).toBe(true);
    expect(payloadOf(cancelled).code).toBe('TOOL_CANCELLED');

    // 승인 대기 중 취소 → TOOL_CANCELLED + 문서 무변경
    let releaseApproval: (approved: boolean) => void = () => undefined;
    const approvalHarness = makeHarness([{ id: 'ws', root: workspaceRoot }], {
      approve: () =>
        new Promise<boolean>((resolve) => {
          releaseApproval = resolve;
        }),
    });
    const approvalCtx = makeCtx();
    const opened = await approvalHarness.call('office_document_open', { workspaceId: 'ws', path: 'docs/fail.xlsx', documentId: 'doc-fail-2' }, approvalCtx);
    const rev2 = documentRevision(opened);
    const pending = approvalHarness.call(
      'xlsx_cell_set',
      { documentId: 'doc-fail-2', expectedRevision: rev2, input: { sheet: 'S', address: 'A1', value: { kind: 'string', value: 'cancel' } } },
      approvalCtx,
    );
    approvalCtx.controller.abort();
    releaseApproval(true);
    const cancelledDuringApproval = await pending;
    expect(cancelledDuringApproval.isError).toBe(true);
    expect(payloadOf(cancelledDuringApproval).code).toBe('TOOL_CANCELLED');
    const afterCancel = await approvalHarness.call('office_document_validate', { documentId: 'doc-fail-2' }, makeCtx(approvalCtx.session));
    expect((afterCancel.structuredContent as { revision: string }).revision).toBe(rev2);

    // 모든 오류 결과는 isError:true이고 content는 구조화 코드를 가진다.
    for (const result of [invalid, notFound, badEnvelope, cancelled, cancelledDuringApproval]) {
      expect(result.isError).toBe(true);
      expect(typeof payloadOf(result).code).toBe('string');
    }
  });

  it('새 문서 바이트 create 도구 2종 — ask 권한 후 실제 OPC 바이트 반환', async () => {
    const ctx = makeCtx();
    const withoutApproval = await (async () => {
      const strict = makeHarness([{ id: 'ws', root: workspaceRoot }]);
      return strict.call('pptx_presentation_create', { title: 'No approval' }, makeCtx());
    })();
    expect(withoutApproval.isError).toBe(true);
    expect(payloadOf(withoutApproval).code).toBe('APPROVAL_REQUIRED');

    const pptx = await harness.call('pptx_presentation_create', { title: 'Created', slides: [{ title: 'One', bullets: ['x'] }] }, ctx);
    expectOutputValid(harness.tools, 'pptx_presentation_create', pptx);
    const pptxValue = pptx.structuredContent as { format: string; bytes: string; byteLength: number; sha256: string };
    expect(pptxValue.format).toBe('pptx');
    expect(pptxValue.byteLength).toBe(Buffer.from(pptxValue.bytes, 'base64').length);
    expect(sha256Hex(new Uint8Array(Buffer.from(pptxValue.bytes, 'base64')))).toBe(pptxValue.sha256);

    const docx = await harness.call('docx_document_create', { title: 'Doc', paragraphs: [{ text: 'hello' }] }, ctx);
    expectOutputValid(harness.tools, 'docx_document_create', docx);
    const docxValue = docx.structuredContent as { sha256: string; bytes: string };
    expect(sha256Hex(new Uint8Array(Buffer.from(docxValue.bytes, 'base64')))).toBe(docxValue.sha256);

    const invalidSpec = await harness.call('pptx_presentation_create', { slides: 'not-an-array' }, ctx);
    expect(invalidSpec.isError).toBe(true);
    expect(payloadOf(invalidSpec).code).toBe('INVALID_REQUEST');
  });

  it('이미 있는 경로에 create는 FILE_EXISTS, 생성 스펙 위반은 INVALID_REQUEST', async () => {
    const ctx = makeCtx();
    await writeFile(join(workspaceRoot, 'docs', 'exists.docx'), await docxBytes());
    const exists = await harness.call('office_document_create', { workspaceId: 'ws', path: 'docs/exists.docx', format: 'docx', spec: {} }, ctx);
    expect(exists.isError).toBe(true);
    expect(payloadOf(exists).code).toBe('FILE_EXISTS');

    const badPptx = await harness.call('office_document_create', { workspaceId: 'ws', path: 'docs/bad.pptx', format: 'pptx', spec: { slides: 'nope' } }, ctx);
    expect(badPptx.isError).toBe(true);
    expect(payloadOf(badPptx).code).toBe('INVALID_REQUEST');
    await expect(stat(join(workspaceRoot, 'docs', 'bad.pptx'))).rejects.toThrow();

    const badXlsx = await harness.call('office_document_create', { workspaceId: 'ws', path: 'docs/bad.xlsx', format: 'xlsx', spec: { sheets: [{ name: '' }] } }, ctx);
    expect(badXlsx.isError).toBe(true);
    expect(payloadOf(badXlsx).code).toBe('INVALID_REQUEST');

    // OPC가 아닌 파일은 UNSUPPORTED_FORMAT
    await writeFile(join(workspaceRoot, 'docs', 'plain.docx'), 'not a zip');
    const unsupported = await harness.call('office_document_open', { workspaceId: 'ws', path: 'docs/plain.docx' }, ctx);
    expect(unsupported.isError).toBe(true);
    expect(payloadOf(unsupported).code).toBe('UNSUPPORTED_FORMAT');
  });
});
