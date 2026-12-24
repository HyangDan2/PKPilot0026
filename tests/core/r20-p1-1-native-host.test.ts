/**
 * R2.0 P1-1 — 실제 네이티브 호스트(Desktop sidecar) 통합 테스트.
 *
 * `apps/desktop/host/host-core.ts`의 `OfficeMcpHost`를 실제로 띄워(자식 프로세스: tsx로 실행되는
 * `office-mcp-server-child.ts` → frozen MCPilot0001 Runtime + A `office-mcp-module` → 실제 stdio
 * 또는 loopback HTTP MCP transport) 다음을 검증한다:
 *  - 허용 파일 원장(noteOpenedFile) → addDocument → 모듈 등록/기동/정지/연결/해제/재연결
 *  - 실제 MCP 도구 호출로 합성 XLSX 읽기 → 편집(ask 승인: allow/deny) → 저장 → 닫기 → 재개방
 *  - 권한 차단(허용 목록 밖 경로 · delete deny), 오류 코드(FILE_EXISTS · STALE_REVISION ·
 *    EXTERNAL_MODIFICATION · APPROVAL_REQUIRED), 승인 대기 중 취소(TOOL_CANCELLED)
 *  - HTTP 모드: 같은 서버에 두 번째 실제 MCP 세션을 열어 SESSION_MISMATCH 확인
 *
 * frozen MCPilot0001 체크아웃이 없으면(`MCPILOT_DIR` 미설정·`../MCPilot0001` 없음) skip 한다
 * (A의 `mcpilot0001-compat.test.ts`와 같은 규칙).
 */

import { createHash } from 'node:crypto';
import { existsSync } from 'node:fs';
import { copyFile, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

import { afterEach, describe, expect, it } from 'vitest';

import { OfficeMcpHost, normalizeDigest } from '../../apps/desktop/host/host-core';
import type { HostApprovalRequest } from '../../apps/desktop/host/protocol';

const repoRoot = resolve(fileURLToPath(new URL('../..', import.meta.url)));
const mcpilotDir = process.env['MCPILOT_DIR'] ?? resolve(repoRoot, '../MCPilot0001');
const available = existsSync(join(mcpilotDir, 'packages/core/dist/index.js'));

const cleanups: string[] = [];
const hosts: OfficeMcpHost[] = [];

afterEach(async () => {
  while (hosts.length > 0) {
    const host = hosts.pop()!;
    await host.shutdown().catch(() => undefined);
  }
  while (cleanups.length > 0) {
    const dir = cleanups.pop()!;
    await rm(dir, { recursive: true, force: true }).catch(() => undefined);
  }
});

function createHost(transport: 'stdio' | 'http'): OfficeMcpHost {
  const host = new OfficeMcpHost({ mcpilotDir, transport });
  hosts.push(host);
  return host;
}

async function seedWorkspace(): Promise<{ dir: string; file: string; digest: string }> {
  const dir = await mkdtemp(join(tmpdir(), 'pk26-p1-1-'));
  cleanups.push(dir);
  const file = join(dir, 'sample.xlsx');
  await copyFile(join(repoRoot, 'fixtures/xlsx/browser-workbook.xlsx'), file);
  const bytes = await readFile(file);
  const digest = `sha256:${createHash('sha256').update(bytes).digest('hex')}`;
  return { dir, file, digest };
}

function nextApproval(host: OfficeMcpHost): Promise<HostApprovalRequest> {
  return new Promise((resolveApproval, rejectApproval) => {
    const timer = setTimeout(() => rejectApproval(new Error('approval-request 이벤트가 오지 않았습니다')), 15_000);
    const off = host.onEvent((event) => {
      if (event.type === 'approval-request') {
        clearTimeout(timer);
        off();
        resolveApproval(event.request);
      }
    });
  });
}

/** 허용 파일 등록까지 마친 호스트를 만든다(ledger 기록 → addDocument). */
async function setupHostWithDocument(
  host: OfficeMcpHost,
  seeded: { file: string; digest: string },
): Promise<void> {
  const bytes = await readFile(seeded.file);
  host.noteOpenedFile({ path: seeded.file, sha256: seeded.digest, fileName: 'sample.xlsx', byteLength: bytes.length });
  const status = await host.addDocument({
    documentId: 'ui-doc',
    fileName: 'sample.xlsx',
    byteLength: bytes.length,
    revision: null,
    originalDigest: seeded.digest,
  });
  expect(status.files).toHaveLength(1);
  expect(status.files[0]).toMatchObject({ fileId: 'file:1', workspaceId: 'doc1', path: 'sample.xlsx' });
}

describe('R2.0 P1-1 — 호스트 코어 단위 규칙 (MCP 서버 없이)', () => {
  it('document 지문은 sha256:<64hex> 로 정규화하고 잘못된 값은 null 이다', () => {
    const hex = 'A'.repeat(64);
    expect(normalizeDigest(hex)).toBe(`sha256:${'a'.repeat(64)}`);
    expect(normalizeDigest(`sha256:${hex}`)).toBe(`sha256:${'a'.repeat(64)}`);
    expect(normalizeDigest('sha256:deadbeef')).toBeNull();
    expect(normalizeDigest(undefined)).toBeNull();
  });

  it('noteOpenedFile·addDocument 는 형식이 틀리거나 원장에 없는 파일을 거절한다', async () => {
    const host = createHost('stdio');
    expect(host.status().module.state).toBe('NOT_REGISTERED');
    expect(() => host.noteOpenedFile({ path: 'relative.xlsx', sha256: 'x' })).toThrow();
    expect(() =>
      host.noteOpenedFile({ path: '/tmp/a.xlsx', sha256: `sha256:${'0'.repeat(64)}` }),
    ).not.toThrow();
    await expect(
      host.addDocument({
        documentId: null,
        fileName: 'unopened.xlsx',
        byteLength: 1,
        revision: null,
        originalDigest: `sha256:${'1'.repeat(64)}`,
      }),
    ).rejects.toMatchObject({ code: 'DOCUMENT_NOT_ALLOWED' });
    await expect(host.start()).rejects.toMatchObject({ code: 'MODULE_NOT_REGISTERED' });
    await expect(host.connect()).rejects.toMatchObject({ code: 'MODULE_NOT_REGISTERED' });
    expect(() => host.respondApproval({ requestId: 'ap-none', decision: 'allow' })).toThrow();
  });
});

describe.skipIf(!available)('R2.0 P1-1 — 실제 호스트 + 실제 MCP child process (stdio)', () => {
  it('등록·기동/정지·연결/해제·허용 파일 등록/해제와 문서 편집·승인·저장·재개방·오류·취소', async () => {
    const host = createHost('stdio');
    const seeded = await seedWorkspace();

    // 원장에 없는 파일은 허용되지 않는다.
    await expect(
      host.addDocument({
        documentId: null,
        fileName: 'sample.xlsx',
        byteLength: 1,
        revision: null,
        originalDigest: seeded.digest,
      }),
    ).rejects.toMatchObject({ code: 'DOCUMENT_NOT_ALLOWED' });

    await setupHostWithDocument(host, seeded);

    // 모듈 등록 → 실제 MCP 서버 프로세스 기동(stdio) + 124 도구.
    const registered = await host.registerModule();
    expect(registered.module).toMatchObject({ state: 'ACTIVE', toolCount: 124 });
    expect(registered.server).toMatchObject({ state: 'running', transport: 'stdio' });
    expect(registered.server.pid).toBeTypeOf('number');
    expect(registered.connection.state).toBe('disconnected');

    const connected = await host.connect();
    expect(connected.connection).toMatchObject({ state: 'connected', generation: 1 });

    // 정지/기동·연결 해제 사이클.
    const stopped = await host.stop();
    expect(stopped.module.state).toBe('DETACHED');
    expect(stopped.server.state).toBe('stopped');
    expect(stopped.connection.state).toBe('disconnected');
    const restarted = await host.start();
    expect(restarted.module).toMatchObject({ state: 'ACTIVE', toolCount: 124 });
    await host.connect();
    await host.disconnect();
    expect(host.status().connection.state).toBe('disconnected');
    const reconnected = await host.reconnect();
    expect(reconnected.connection.state).toBe('connected');

    // 열기 → 읽기.
    const opened = await host.callTool({
      name: 'office_document_open',
      args: { workspaceId: 'doc1', path: 'sample.xlsx', documentId: 'mcp-1' },
    });
    expect(opened.ok).toBe(true);
    const doc = (opened.structuredContent?.['document'] ?? {}) as Record<string, unknown>;
    expect(doc['documentId']).toBe('mcp-1');
    const rev0 = String(doc['revision']);
    const tracked = host.status().files[0]?.mcpDocument;
    expect(tracked).toMatchObject({ documentId: 'mcp-1', revision: rev0, dirty: false });

    const read = await host.callTool({
      name: 'xlsx_sheet_read',
      args: { documentId: 'mcp-1', input: { sheet: '요약' } },
    });
    expect(read.ok).toBe(true);
    expect(JSON.stringify(read.structuredContent)).toContain('브라우저 XLSX 엔진 검증');

    // 편집(ask) → 승인 요청 이벤트 → 허용 → 성공.
    const editPromise = host.callTool({
      name: 'xlsx_cell_set',
      args: {
        documentId: 'mcp-1',
        expectedRevision: rev0,
        input: { sheet: '요약', address: 'B3', value: { kind: 'number', value: 4242 } },
      },
    });
    const editApproval = await nextApproval(host);
    expect(editApproval).toMatchObject({
      tool: 'xlsx_cell_set',
      functionId: 'xlsx.cell.set',
      effect: 'mutation',
      permission: 'ask',
      documentId: 'mcp-1',
      workspaceId: 'doc1',
      path: 'sample.xlsx',
    });
    host.respondApproval({ requestId: editApproval.requestId, decision: 'allow' });
    const edited = await editPromise;
    expect(edited.ok).toBe(true);
    const rev1 = String((edited.structuredContent?.['meta'] as Record<string, unknown>)['revisionAfter']);
    expect(rev1).not.toBe(rev0);
    expect(host.status().files[0]?.mcpDocument).toMatchObject({ revision: rev1, dirty: true });

    // 승인 거절 → APPROVAL_REQUIRED, 문서 무변경.
    const deniedPromise = host.callTool({
      name: 'xlsx_cell_set',
      args: {
        documentId: 'mcp-1',
        expectedRevision: rev1,
        input: { sheet: '요약', address: 'C3', value: { kind: 'number', value: 1 } },
      },
    });
    const denyApproval = await nextApproval(host);
    host.respondApproval({ requestId: denyApproval.requestId, decision: 'deny' });
    const denied = await deniedPromise;
    expect(denied).toMatchObject({ ok: false, error: { code: 'APPROVAL_REQUIRED' } });
    expect(host.status().files[0]?.mcpDocument).toMatchObject({ revision: rev1 });

    // 승인 대기 중 취소(실행 중 취소) → TOOL_CANCELLED.
    const cancelPromise = host.callTool({
      name: 'xlsx_cell_set',
      args: {
        documentId: 'mcp-1',
        expectedRevision: rev1,
        input: { sheet: '요약', address: 'C3', value: { kind: 'number', value: 2 } },
      },
    });
    await nextApproval(host);
    await host.cancel();
    const cancelled = await cancelPromise;
    expect(cancelled).toMatchObject({ ok: false, error: { code: 'TOOL_CANCELLED', documentUnchanged: true } });
    const afterCancel = await host.callTool({ name: 'office_document_validate', args: { documentId: 'mcp-1' } });
    expect(afterCancel.structuredContent?.['revision']).toBe(rev1);

    // 저장(ask) → 승인 → 디스크 반영.
    const savePromise = host.callTool({
      name: 'office_document_save',
      args: { documentId: 'mcp-1', expectedRevision: rev1 },
    });
    const saveApproval = await nextApproval(host);
    host.respondApproval({ requestId: saveApproval.requestId, decision: 'allow' });
    const saved = await savePromise;
    expect(saved.ok).toBe(true);
    const savedInfo = (saved.structuredContent?.['saved'] ?? {}) as Record<string, unknown>;
    expect(savedInfo['revision']).toBe(rev1);
    expect(host.status().files[0]?.mcpDocument).toMatchObject({ revision: rev1, dirty: false });
    const diskAfterSave = await readFile(seeded.file);
    expect(`sha256:${createHash('sha256').update(diskAfterSave).digest('hex')}`).toBe(`sha256:${String(savedInfo['sha256'])}`);

    // 닫기 → 재개방 → 편집값 유지.
    const closed = await host.callTool({ name: 'office_document_close', args: { documentId: 'mcp-1' } });
    expect(closed.ok).toBe(true);
    expect(host.status().files[0]?.mcpDocument).toBeNull();
    const reopened = await host.callTool({
      name: 'office_document_open',
      args: { workspaceId: 'doc1', path: 'sample.xlsx', documentId: 'mcp-2' },
    });
    expect(reopened.ok).toBe(true);
    expect((reopened.structuredContent?.['document'] as Record<string, unknown>)['originalDigest']).toBe(
      String(savedInfo['sha256']),
    );
    const readBack = await host.callTool({
      name: 'xlsx_sheet_read',
      args: { documentId: 'mcp-2', input: { sheet: '요약' } },
    });
    const rows = (readBack.structuredContent?.['value'] as { rows?: unknown[][] })?.rows ?? [];
    expect(rows[2]?.[1]).toMatchObject({ value: 4242 });

    // 권한 차단 — 허용 목록 밖 경로(같은 디렉터리의 형제 파일도 불허), 경로 탈출, delete deny.
    const rev2 = String((reopened.structuredContent?.['document'] as Record<string, unknown>)['revision']);
    await copyFile(seeded.file, join(seeded.dir, 'sibling.xlsx'));
    const sibling = await host.callTool({
      name: 'office_document_open',
      args: { workspaceId: 'doc1', path: 'sibling.xlsx', documentId: 'mcp-sibling' },
    });
    expect(sibling).toMatchObject({ ok: false, error: { code: 'PATH_OUTSIDE_WORKSPACE' } });
    const escape = await host.callTool({
      name: 'office_document_open',
      args: { workspaceId: 'doc1', path: '../escape.xlsx', documentId: 'mcp-escape' },
    });
    expect(escape).toMatchObject({ ok: false, error: { code: 'PATH_OUTSIDE_WORKSPACE' } });
    const deniedDelete = await host.callTool({
      name: 'xlsx_sheet_remove',
      args: { documentId: 'mcp-2', expectedRevision: rev2, input: { sheet: '메모' } },
    });
    expect(deniedDelete).toMatchObject({ ok: false, error: { code: 'PERMISSION_DENIED' } });

    // 오류 코드 — FILE_EXISTS · STALE_REVISION.
    const fileExistsPromise = host.callTool({
      name: 'office_document_create',
      args: { workspaceId: 'doc1', path: 'sample.xlsx', format: 'xlsx', documentId: 'mcp-dup' },
    });
    const createApproval = await nextApproval(host);
    expect(createApproval).toMatchObject({ tool: 'office_document_create', effect: 'create', permission: 'ask' });
    host.respondApproval({ requestId: createApproval.requestId, decision: 'allow' });
    const fileExists = await fileExistsPromise;
    expect(fileExists).toMatchObject({ ok: false, error: { code: 'FILE_EXISTS' } });

    const stale = await host.callTool({
      name: 'xlsx_cell_set',
      args: {
        documentId: 'mcp-2',
        expectedRevision: 'sha256:000000000000:1',
        input: { sheet: '요약', address: 'B3', value: { kind: 'number', value: 1 } },
      },
    });
    expect(stale).toMatchObject({ ok: false, error: { code: 'STALE_REVISION' } });

    // 오류 코드 — EXTERNAL_MODIFICATION: 열어 둔 뒤 디스크 파일이 바뀌면 저장을 거절하고 덮어쓰지 않는다.
    const externalBytes = Buffer.concat([await readFile(seeded.file), Buffer.from('external-tamper')]);
    await writeFile(seeded.file, externalBytes);
    const extSavePromise = host.callTool({
      name: 'office_document_save',
      args: { documentId: 'mcp-2', expectedRevision: rev2 },
    });
    const extApproval = await nextApproval(host);
    host.respondApproval({ requestId: extApproval.requestId, decision: 'allow' });
    const extSave = await extSavePromise;
    expect(extSave).toMatchObject({ ok: false, error: { code: 'EXTERNAL_MODIFICATION' } });
    const diskAfterExt = await readFile(seeded.file);
    expect(diskAfterExt.equals(externalBytes)).toBe(true);
    expect(host.status().files[0]?.mcpDocument).toMatchObject({ revision: rev2 });

    // 재연결(새 MCP 세션) → 이전 세션 documentId 는 이 세션에 없다.
    const reconnected2 = await host.reconnect();
    expect(reconnected2.connection.state).toBe('connected');
    const oldDoc = await host.callTool({ name: 'office_document_validate', args: { documentId: 'mcp-2' } });
    expect(oldDoc.ok).toBe(false);
    expect(['DOCUMENT_NOT_FOUND', 'SESSION_MISMATCH']).toContain(oldDoc.error?.code);

    // 허용 파일 해제 → 등록 해제.
    const removed = await host.removeDocument({ fileId: 'file:1' });
    expect(removed.files).toHaveLength(0);
    expect(removed.connection.state).toBe('disconnected');
    const unregistered = await host.unregisterModule();
    expect(unregistered.module).toMatchObject({ state: 'NOT_REGISTERED', toolCount: 0 });
    expect(unregistered.server.state).toBe('stopped');
  }, 90_000);
});

describe.skipIf(!available)('R2.0 P1-1 — 실제 호스트 HTTP 모드: 두 MCP 세션 분리(SESSION_MISMATCH)', () => {
  it('같은 loopback HTTP 서버의 두 번째 세션은 첫 세션 문서에 접근할 수 없다', async () => {
    const host = createHost('http');
    const seeded = await seedWorkspace();
    await setupHostWithDocument(host, seeded);
    const registered = await host.registerModule();
    expect(registered.module).toMatchObject({ state: 'ACTIVE', toolCount: 124 });
    expect(registered.server).toMatchObject({ state: 'running', transport: 'http' });
    const connected = await host.connect();
    expect(connected.connection.state).toBe('connected');

    const opened = await host.callTool({
      name: 'office_document_open',
      args: { workspaceId: 'doc1', path: 'sample.xlsx', documentId: 'http-doc' },
    });
    expect(opened.ok).toBe(true);

    const endpoint = host.endpointInfo();
    expect(endpoint.url).toMatch(/^http:\/\/127\.0\.0\.1:\d+\/mcp$/);
    expect(endpoint.token).not.toBeNull();

    const sdkBase = join(mcpilotDir, 'node_modules/@modelcontextprotocol/sdk/dist/esm/client');
    const { Client } = (await import(pathToFileURL(join(sdkBase, 'index.js')).href)) as {
      Client: new (info: { name: string; version: string }) => {
        connect(transport: unknown): Promise<void>;
        listTools(): Promise<{ tools: Array<{ name: string }> }>;
        callTool(params: { name: string; arguments: unknown }): Promise<{
          isError?: boolean;
          content?: Array<{ type: string; text?: string }>;
        }>;
        close(): Promise<void>;
      };
    };
    const { StreamableHTTPClientTransport } = (await import(pathToFileURL(join(sdkBase, 'streamableHttp.js')).href)) as {
      StreamableHTTPClientTransport: new (url: URL, options?: unknown) => unknown;
    };

    // 무인증 요청은 401 (loopback + Bearer 필수) — 공개 무인증 서버가 아니다.
    const unauth = await fetch(endpoint.url!, {
      method: 'POST',
      headers: { 'content-type': 'application/json', accept: 'application/json, text/event-stream' },
      body: JSON.stringify({
        jsonrpc: '2.0',
        id: 1,
        method: 'initialize',
        params: { protocolVersion: '2025-11-25', capabilities: {}, clientInfo: { name: 'unauth', version: '1.0.0' } },
      }),
    });
    expect(unauth.status).toBe(401);

    const clientB = new Client({ name: 'pk26-p1-1-session-b', version: '1.0.0' });
    try {
      await clientB.connect(
        new StreamableHTTPClientTransport(new URL(endpoint.url!), {
          requestInit: { headers: { Authorization: `Bearer ${endpoint.token}` } },
        }),
      );
      const listed = await clientB.listTools();
      expect(listed.tools.length).toBe(124);
      const raw = await clientB.callTool({
        name: 'office_document_validate',
        arguments: { documentId: 'http-doc' },
      });
      expect(raw.isError).toBe(true);
      const payload = JSON.parse(raw.content?.[0]?.text ?? '{}') as { code?: string };
      expect(payload.code).toBe('SESSION_MISMATCH');
    } finally {
      await clientB.close().catch(() => undefined);
    }
  }, 90_000);
});
