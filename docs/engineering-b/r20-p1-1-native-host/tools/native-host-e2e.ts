/**
 * R2.0 P1-1 — 실제 네이티브 호스트(Desktop sidecar) E2E 증빙 실행기.
 *
 * 실행:
 *   MCPILOT_DIR=/abs/path/to/frozen/MCPilot0001 \
 *   npx tsx docs/engineering-b/r20-p1-1-native-host/tools/native-host-e2e.ts
 *
 * 검증 범위(합성 XLSX만 사용, 임시 workspace는 종료 시 삭제):
 *  1) 호스트 sidecar CLI(`apps/desktop/host/office-mcp-host.ts`)를 실제 프로세스로 띄우고
 *     stdin/stdout JSON-line RPC로만 조작 — Tauri 셸이 하는 중계와 같은 경계다.
 *     stdio MCP(child process) → frozen MCPilot0001 Runtime → A `office-mcp-module`:
 *     허용 파일 원장/등록 → 모듈 등록·기동/정지 → 연결/해제/재연결 → 열기/읽기/편집(실제 승인
 *     요청→허용/거절) → 승인 대기 중 취소 → 저장/닫기/재개방 → 권한 차단 → 오류 코드
 *     (FILE_EXISTS · STALE_REVISION · EXTERNAL_MODIFICATION · APPROVAL_REQUIRED ·
 *     PATH_OUTSIDE_WORKSPACE · PERMISSION_DENIED · TOOL_CANCELLED).
 *  2) HTTP 모드: 같은 호스트가 띄운 loopback+Bearer MCP 서버에 두 번째 실제 MCP 세션(SDK Client)을
 *     열어 SESSION_MISMATCH · 무인증 401 확인.
 *
 * 산출물: `docs/engineering-b/r20-p1-1-native-host/evidence/native-host-e2e-evidence.json`
 */

import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync } from 'node:fs';
import { copyFile, mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { createInterface } from 'node:readline';
import { fileURLToPath, pathToFileURL } from 'node:url';

import { OfficeMcpHost } from '../../../../apps/desktop/host/host-core';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../../..');
const mcpilotDir = process.env['MCPILOT_DIR'] ?? resolve(repoRoot, '../MCPilot0001');
const coreEntry = join(mcpilotDir, 'packages/core/dist/index.js');
if (!existsSync(coreEntry)) {
  process.stderr.write(`MCPILOT_DIR is required (frozen MCPilot0001 checkout): ${mcpilotDir}\n`);
  process.exit(2);
}
const outPath = resolve(here, '../evidence/native-host-e2e-evidence.json');

interface Check {
  id: string;
  pass: boolean;
  detail: string;
}

const checks: Check[] = [];
const logLines: string[] = [];
function log(line: string): void {
  logLines.push(line);
  process.stdout.write(`${line}\n`);
}
function check(id: string, pass: boolean, detail: string): void {
  checks.push({ id, pass, detail });
  log(`${pass ? 'PASS' : 'FAIL'} ${id} — ${detail}`);
}

class HostRpcClient {
  readonly child: ChildProcessWithoutNullStreams;
  readonly #pending = new Map<number, { resolve: (value: unknown) => void; reject: (cause: unknown) => void }>();
  #nextId = 1;
  readonly events: Array<{ type: string; payload: Record<string, unknown> }> = [];
  stderrTail: string[] = [];

  constructor(transport: 'stdio' | 'http') {
    this.child = spawn(
      process.execPath,
      ['--import', 'tsx', join(repoRoot, 'apps/desktop/host/office-mcp-host.ts'), '--mcpilot-dir', mcpilotDir, '--transport', transport],
      { cwd: repoRoot, stdio: ['pipe', 'pipe', 'pipe'] },
    );
    this.child.stderr.on('data', (chunk: Buffer) => {
      this.stderrTail.push(chunk.toString('utf8'));
      if (this.stderrTail.length > 100) this.stderrTail.splice(0, 50);
    });
    const lines = createInterface({ input: this.child.stdout, crlfDelay: Infinity });
    lines.on('line', (line) => {
      const trimmed = line.trim();
      if (trimmed === '') return;
      let message: Record<string, unknown>;
      try {
        message = JSON.parse(trimmed) as Record<string, unknown>;
      } catch {
        return;
      }
      if (typeof message['id'] === 'number' && this.#pending.has(message['id'])) {
        const waiter = this.#pending.get(message['id'])!;
        this.#pending.delete(message['id']);
        if (message['error'] !== undefined) waiter.reject(message['error']);
        else waiter.resolve(message['result']);
        return;
      }
      if (typeof message['event'] === 'string') {
        this.events.push({ type: message['event'], payload: (message['payload'] ?? {}) as Record<string, unknown> });
      }
    });
  }

  request<T = any>(method: string, params: unknown = null): Promise<T> {
    const id = this.#nextId++;
    return new Promise<T>((resolveRequest, rejectRequest) => {
      const timer = setTimeout(() => {
        if (this.#pending.has(id)) {
          this.#pending.delete(id);
          rejectRequest(new Error(`request timeout: ${method}`));
        }
      }, 60_000);
      this.#pending.set(id, {
        resolve: (value) => {
          clearTimeout(timer);
          resolveRequest(value as T);
        },
        reject: (cause) => {
          clearTimeout(timer);
          rejectRequest(cause);
        },
      });
      this.child.stdin.write(`${JSON.stringify({ id, method, params })}\n`);
    });
  }

  async callTool(name: string, args: unknown): Promise<any> {
    return await this.request('callTool', { name, args });
  }

  async waitApproval(): Promise<Record<string, unknown>> {
    for (let attempt = 0; attempt < 400; attempt += 1) {
      if (this.events.length > 0) {
        const index = this.events.findIndex((event) => event.type === 'approval-request');
        if (index >= 0) {
          const [event] = this.events.splice(index, 1);
          return event!.payload['request'] as Record<string, unknown>;
        }
      }
      await new Promise((resolveWait) => setTimeout(resolveWait, 25));
    }
    throw new Error('approval-request event timeout');
  }

  async close(): Promise<void> {
    try {
      this.child.stdin.end();
    } catch {
      /* ignore */
    }
    await new Promise<void>((resolveExit) => {
      if (this.child.exitCode !== null) return resolveExit();
      const timer = setTimeout(() => {
        this.child.kill('SIGKILL');
        resolveExit();
      }, 2_000);
      this.child.once('exit', () => {
        clearTimeout(timer);
        resolveExit();
      });
    });
  }
}

function sha256Hex(bytes: Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex');
}

async function runStdioScenario(workspaceDir: string): Promise<Record<string, unknown>> {
  const samplePath = join(workspaceDir, 'sample.xlsx');
  await copyFile(join(repoRoot, 'fixtures/xlsx/browser-workbook.xlsx'), samplePath);
  const originalBytes = await readFile(samplePath);
  const originalDigest = `sha256:${sha256Hex(originalBytes)}`;
  const client = new HostRpcClient('stdio');
  const artifacts: Record<string, unknown> = {};

  try {
    const initial = await client.request('status');
    check('host.initial-state', initial.module.state === 'NOT_REGISTERED' && initial.server.state === 'stopped', `module=${initial.module.state} server=${initial.server.state} host=${initial.host.name}@${initial.host.version}`);

    // 원장에 없는 파일은 허용되지 않는다.
    const notAllowed = await client
      .request('addDocument', {
        documentId: 'ui-1',
        fileName: 'sample.xlsx',
        byteLength: originalBytes.length,
        revision: null,
        originalDigest,
      })
      .then(
        () => ({ code: 'OK' }),
        (error: { code?: string }) => error,
      );
    check('allowlist.unopened-file.denied', notAllowed.code === 'DOCUMENT_NOT_ALLOWED', `code=${String(notAllowed.code)}`);

    // 셸이 "사용자가 연 파일"로 기록(원장).
    await client.request('noteOpenedFile', {
      path: samplePath,
      sha256: originalDigest,
      fileName: 'sample.xlsx',
      byteLength: originalBytes.length,
    });
    const added = await client.request('addDocument', {
      documentId: 'ui-1',
      fileName: 'sample.xlsx',
      byteLength: originalBytes.length,
      revision: null,
      originalDigest,
    });
    check('allowlist.add-document', added.files.length === 1 && added.files[0].workspaceId === 'doc1' && added.files[0].path === 'sample.xlsx', `file=${added.files[0]?.fileId} workspace=${added.files[0]?.workspaceId} path=${added.files[0]?.path}`);

    // 모듈 등록 = 실제 MCP 서버 child process(stdio) 기동 + 124 도구.
    const registered = await client.request('registerModule');
    check('module.register', registered.module.state === 'ACTIVE' && registered.module.toolCount === 124 && registered.server.state === 'running' && typeof registered.server.pid === 'number', `state=${registered.module.state} tools=${registered.module.toolCount} pid=${registered.server.pid} transport=${registered.server.transport}`);

    const connected = await client.request('connect');
    check('session.connect', connected.connection.state === 'connected' && connected.connection.generation === 1, `state=${connected.connection.state} generation=${connected.connection.generation}`);

    const opened = await client.callTool('office_document_open', { workspaceId: 'doc1', path: 'sample.xlsx', documentId: 'mcp-1' });
    const doc = opened.structuredContent?.document ?? {};
    const rev0 = String(doc.revision ?? '');
    const openedStatus = await client.request('status');
    check('document.open', opened.ok === true && /^sha256:[0-9a-f]{12}:\d+$/.test(rev0) && openedStatus.files[0].mcpDocument?.documentId === 'mcp-1', `documentId=${doc.documentId} revision=${rev0} originalDigest=${String(doc.originalDigest).slice(0, 16)}…`);

    const read = await client.callTool('xlsx_sheet_read', { documentId: 'mcp-1', input: { sheet: '요약' } });
    check('document.read', read.ok === true && JSON.stringify(read.structuredContent).includes('브라우저 XLSX 엔진 검증'), `ok=${read.ok} rows=${read.structuredContent?.value?.rows?.length}`);

    // 편집(ask) — 실제 승인 요청 → 허용.
    const editPromise = client.callTool('xlsx_cell_set', {
      documentId: 'mcp-1',
      expectedRevision: rev0,
      input: { sheet: '요약', address: 'B3', value: { kind: 'number', value: 4242 } },
    });
    const editApproval = await client.waitApproval();
    check('approval.request-arrives', editApproval['tool'] === 'xlsx_cell_set' && editApproval['effect'] === 'mutation' && editApproval['permission'] === 'ask' && editApproval['documentId'] === 'mcp-1', `tool=${String(editApproval['tool'])} effect=${String(editApproval['effect'])}/${String(editApproval['permission'])} documentId=${String(editApproval['documentId'])} path=${String(editApproval['path'])}`);
    await client.request('respondApproval', { requestId: editApproval['requestId'], decision: 'allow' });
    const edited = await editPromise;
    const rev1 = String(edited.structuredContent?.meta?.revisionAfter ?? '');
    check('document.edit.approved', edited.ok === true && rev1 !== rev0 && edited.structuredContent?.meta?.changedParts?.includes('xl/worksheets/sheet1.xml'), `revision ${rev0} -> ${rev1} changedParts=${JSON.stringify(edited.structuredContent?.meta?.changedParts)}`);

    // 편집 → 승인 거절 → APPROVAL_REQUIRED, 문서 무변경.
    const denyPromise = client.callTool('xlsx_cell_set', {
      documentId: 'mcp-1',
      expectedRevision: rev1,
      input: { sheet: '요약', address: 'C3', value: { kind: 'number', value: 1 } },
    });
    const denyApproval = await client.waitApproval();
    await client.request('respondApproval', { requestId: denyApproval['requestId'], decision: 'deny' });
    const denied = await denyPromise;
    check('approval.denied', denied.ok === false && denied.error?.code === 'APPROVAL_REQUIRED' && denied.error?.documentUnchanged === true, `code=${denied.error?.code} documentUnchanged=${String(denied.error?.documentUnchanged)}`);

    // 승인 대기 중 취소(실행 중 취소) → TOOL_CANCELLED, 문서 무변경.
    const cancelPromise = client.callTool('xlsx_cell_set', {
      documentId: 'mcp-1',
      expectedRevision: rev1,
      input: { sheet: '요약', address: 'C3', value: { kind: 'number', value: 2 } },
    });
    await client.waitApproval();
    await client.request('cancel', null);
    const cancelled = await cancelPromise;
    const afterCancel = await client.callTool('office_document_validate', { documentId: 'mcp-1' });
    check('call.cancel', cancelled.ok === false && cancelled.error?.code === 'TOOL_CANCELLED' && afterCancel.structuredContent?.revision === rev1, `code=${cancelled.error?.code} revisionUnchanged=${afterCancel.structuredContent?.revision === rev1}`);

    // 저장(ask) → 승인 → 디스크 반영.
    const savePromise = client.callTool('office_document_save', { documentId: 'mcp-1', expectedRevision: rev1 });
    const saveApproval = await client.waitApproval();
    await client.request('respondApproval', { requestId: saveApproval['requestId'], decision: 'allow' });
    const saved = await savePromise;
    const savedInfo = saved.structuredContent?.saved ?? {};
    const diskAfterSave = await readFile(samplePath);
    check('document.save', saved.ok === true && savedInfo.revision === rev1 && sha256Hex(diskAfterSave) === savedInfo.sha256, `revision=${String(savedInfo.revision)} sha256=${String(savedInfo.sha256).slice(0, 16)}… byteLength=${String(savedInfo.byteLength)}`);

    // 닫기 → 재개방 → 편집값 유지.
    await client.callTool('office_document_close', { documentId: 'mcp-1' });
    const reopened = await client.callTool('office_document_open', { workspaceId: 'doc1', path: 'sample.xlsx', documentId: 'mcp-2' });
    const readBack = await client.callTool('xlsx_sheet_read', { documentId: 'mcp-2', input: { sheet: '요약' } });
    const b3 = readBack.structuredContent?.value?.rows?.[2]?.[1];
    check('document.reopen', reopened.ok === true && reopened.structuredContent?.document?.originalDigest === savedInfo.sha256 && b3?.value === 4242, `originalDigest=${String(reopened.structuredContent?.document?.originalDigest).slice(0, 16)}… B3=${JSON.stringify(b3)}`);

    // 권한 차단 — 허용 목록 밖 형제 파일·경로 탈출·delete deny.
    const rev2 = String(reopened.structuredContent?.document?.revision ?? '');
    await copyFile(samplePath, join(workspaceDir, 'sibling.xlsx'));
    const sibling = await client.callTool('office_document_open', { workspaceId: 'doc1', path: 'sibling.xlsx', documentId: 'mcp-sib' });
    const escape = await client.callTool('office_document_open', { workspaceId: 'doc1', path: '../escape.xlsx', documentId: 'mcp-esc' });
    check('permission.allowlist-blocked', sibling.ok === false && sibling.error?.code === 'PATH_OUTSIDE_WORKSPACE' && escape.ok === false && escape.error?.code === 'PATH_OUTSIDE_WORKSPACE', `sibling=${sibling.error?.code} escape=${escape.error?.code} details=${JSON.stringify(sibling.error?.details)}`);
    const deleteDenied = await client.callTool('xlsx_sheet_remove', { documentId: 'mcp-2', expectedRevision: rev2, input: { sheet: '메모' } });
    check('permission.delete-denied', deleteDenied.ok === false && deleteDenied.error?.code === 'PERMISSION_DENIED', `code=${deleteDenied.error?.code}`);

    // 오류 코드 — FILE_EXISTS.
    const createPromise = client.callTool('office_document_create', { workspaceId: 'doc1', path: 'sample.xlsx', format: 'xlsx', documentId: 'mcp-dup' });
    const createApproval = await client.waitApproval();
    await client.request('respondApproval', { requestId: createApproval['requestId'], decision: 'allow' });
    const fileExists = await createPromise;
    check('error.FILE_EXISTS', fileExists.ok === false && fileExists.error?.code === 'FILE_EXISTS' && fileExists.error?.documentUnchanged === true, `code=${fileExists.error?.code} details=${JSON.stringify(fileExists.error?.details)}`);

    // 오류 코드 — STALE_REVISION.
    const stale = await client.callTool('xlsx_cell_set', {
      documentId: 'mcp-2',
      expectedRevision: 'sha256:000000000000:1',
      input: { sheet: '요약', address: 'B3', value: { kind: 'number', value: 1 } },
    });
    check('error.STALE_REVISION', stale.ok === false && stale.error?.code === 'STALE_REVISION' && stale.error?.details?.expectedRevision === 'sha256:000000000000:1', `code=${stale.error?.code} details=${JSON.stringify({ documentId: stale.error?.details?.documentId, currentRevision: stale.error?.details?.currentRevision })}`);

    // 오류 코드 — EXTERNAL_MODIFICATION: 디스크 파일을 바꾼 뒤 저장 시도 → 거절·디스크 보존.
    const tampered = Buffer.concat([await readFile(samplePath), Buffer.from('external-tamper')]);
    await writeFile(samplePath, tampered);
    const extPromise = client.callTool('office_document_save', { documentId: 'mcp-2', expectedRevision: rev2 });
    const extApproval = await client.waitApproval();
    await client.request('respondApproval', { requestId: extApproval['requestId'], decision: 'allow' });
    const ext = await extPromise;
    const diskAfterExt = await readFile(samplePath);
    check('error.EXTERNAL_MODIFICATION', ext.ok === false && ext.error?.code === 'EXTERNAL_MODIFICATION' && typeof ext.error?.details?.expectedDigest === 'string' && typeof ext.error?.details?.actualDigest === 'string' && diskAfterExt.equals(tampered), `code=${ext.error?.code} keepDisk=${diskAfterExt.equals(tampered)} detailsKeys=${Object.keys(ext.error?.details ?? {}).join(',')}`);

    // 재연결(새 MCP 세션) → 이전 세션 documentId 무효.
    const reconnected = await client.request('reconnect');
    const oldDoc = await client.callTool('office_document_validate', { documentId: 'mcp-2' });
    check('session.reconnect-isolation', reconnected.connection.state === 'connected' && reconnected.connection.generation === 2 && oldDoc.ok === false && ['DOCUMENT_NOT_FOUND', 'SESSION_MISMATCH'].includes(oldDoc.error?.code), `generation=${reconnected.connection.generation} oldDocCode=${oldDoc.error?.code}`);

    // 정지/기동 · 연결 해제 · 허용 파일 해제 · 등록 해제.
    const stopped = await client.request('stop');
    const restarted = await client.request('start');
    check('module.stop-start', stopped.module.state === 'DETACHED' && restarted.module.state === 'ACTIVE' && restarted.module.toolCount === 124 && restarted.server.state === 'running', `stop=${stopped.module.state} start=${restarted.module.state}/${restarted.module.toolCount} pid=${restarted.server.pid}`);
    const disconnected = await client.request('disconnect');
    check('session.disconnect', disconnected.connection.state === 'disconnected' && disconnected.server.state === 'stopped', `connection=${disconnected.connection.state} server=${disconnected.server.state}`);
    const removed = await client.request('removeDocument', { fileId: 'file:1' });
    const unregistered = await client.request('unregisterModule');
    check('allowlist.remove-unregister', removed.files.length === 0 && unregistered.module.state === 'NOT_REGISTERED' && unregistered.module.toolCount === 0 && unregistered.server.state === 'stopped', `files=${removed.files.length} module=${unregistered.module.state}`);

    artifacts.sample = {
      pathKind: 'ephemeral-tmp',
      originalDigest,
      savedSha256: savedInfo.sha256,
      byteLengthAfterSave: savedInfo.byteLength,
      revisionBefore: rev0,
      revisionAfter: rev1,
      reopenOriginalDigest: reopened.structuredContent?.document?.originalDigest,
      b3AfterReopen: b3,
    };
  } finally {
    await client.close();
  }
  return artifacts;
}

async function runHttpSessionScenario(workspaceDir: string): Promise<Record<string, unknown>> {
  const samplePath = join(workspaceDir, 'http-sample.xlsx');
  await copyFile(join(repoRoot, 'fixtures/xlsx/browser-workbook.xlsx'), samplePath);
  const bytes = await readFile(samplePath);
  const digest = `sha256:${sha256Hex(bytes)}`;
  const host = new OfficeMcpHost({ mcpilotDir, transport: 'http', repoRoot });
  try {
    host.noteOpenedFile({ path: samplePath, sha256: digest, fileName: 'http-sample.xlsx', byteLength: bytes.length });
    await host.addDocument({ documentId: 'ui', fileName: 'http-sample.xlsx', byteLength: bytes.length, revision: null, originalDigest: digest });
    const registered = await host.registerModule();
    await host.connect();
    const opened = await host.callTool({ name: 'office_document_open', args: { workspaceId: 'doc1', path: 'http-sample.xlsx', documentId: 'http-doc' } });
    const endpoint = host.endpointInfo();
    check('http.loopback-running', registered.server.state === 'running' && registered.server.transport === 'http' && endpoint.url !== null && endpoint.token !== null, `server=${registered.server.state} transport=${registered.server.transport} pid=${registered.server.pid} url=${String(endpoint.url).replace(/127\.0\.0\.1:\d+/, '127.0.0.1:<port>')} tools=${registered.module.toolCount} opened=${opened.ok}`);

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
    check('http.unauth-401', unauth.status === 401, `status=${unauth.status} (loopback + Bearer 필수)`);

    const sdkBase = join(mcpilotDir, 'node_modules/@modelcontextprotocol/sdk/dist/esm/client');
    const { Client } = (await import(pathToFileURL(join(sdkBase, 'index.js')).href)) as any;
    const { StreamableHTTPClientTransport } = (await import(pathToFileURL(join(sdkBase, 'streamableHttp.js')).href)) as any;
    const clientB = new Client({ name: 'pk26-p1-1-http-session-b', version: '1.0.0' });
    try {
      await clientB.connect(
        new StreamableHTTPClientTransport(new URL(endpoint.url!), {
          requestInit: { headers: { Authorization: `Bearer ${endpoint.token}` } },
        }),
      );
      const listed = await clientB.listTools();
      const cross = await clientB.callTool({ name: 'office_document_validate', arguments: { documentId: 'http-doc' } });
      const payload = JSON.parse(cross.content?.[0]?.text ?? '{}');
      check('http.session-separation', listed.tools.length === 124 && cross.isError === true && payload.code === 'SESSION_MISMATCH', `sessionB tools=${listed.tools.length} crossSession=${payload.code}`);
      return { transport: 'streamable-http (loopback + Bearer)', tools: listed.tools.length, crossSessionCode: payload.code };
    } finally {
      await clientB.close().catch(() => undefined);
    }
  } finally {
    await host.shutdown();
  }
}

async function main(): Promise<void> {
  const startedAt = new Date().toISOString();
  const workspaceDir = await mkdtemp(join(tmpdir(), 'pk26-p1-1-evidence-'));
  const evidence: Record<string, unknown> = {
    generatedAt: startedAt,
    host: { name: 'HD2Lab Office Desktop Host', version: '0.2.0-p1.1-candidate' },
    node: process.version,
    mcpilot: {
      version: (JSON.parse(await readFile(join(mcpilotDir, 'package.json'), 'utf8')) as { version: string }).version,
      reference: 'MCPilot0001 frozen (read-only, env MCPILOT_DIR)',
    },
  };
  try {
    evidence.stdio = await runStdioScenario(workspaceDir);
    evidence.http = await runHttpSessionScenario(workspaceDir);
  } finally {
    const failed = checks.filter((item) => !item.pass);
    evidence.checks = checks;
    evidence.summary = { total: checks.length, passed: checks.length - failed.length, failed: failed.length };
    evidence.log = logLines;
    await mkdir(dirname(outPath), { recursive: true });
    await writeFile(outPath, `${JSON.stringify(evidence, null, 2)}\n`);
    await rm(workspaceDir, { recursive: true, force: true });
    log(`SUMMARY total=${checks.length} passed=${checks.length - failed.length} failed=${failed.length}`);
    log(`evidence=${outPath}`);
    // in-process HTTP 호스트·undici keep-alive 같은 잔여 핸들이 이벤트 루프를 붙잡지 않도록 명시 종료한다.
    process.exit(failed.length > 0 ? 1 : 0);
  }
}

await main();
