import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';
import { createHash } from 'node:crypto';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { createInterface } from 'node:readline';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

/**
 * R2.0 통합(`feat/r20-fix-integration`) — A 동시성 교정(REV01 P1-2/P1-3) + B 네이티브 호스트(P1-1) 결합 검증.
 *
 * 실제 두 호스트 프로세스(각자 실제 MCP child process → frozen MCPilot0001 Runtime → A `office-mcp-module`의
 * 실제 `documents.ts`/`path-lock.ts`)가 같은 임시 workspace 파일을 동시에 건드릴 때 A의 직렬화 결과
 * (`FILE_EXISTS` · `EXTERNAL_MODIFICATION` · `STALE_REVISION`)가 정적 UI(`mcp-tool-result`)에 그대로 표시되는지
 * 검증한다.
 *
 *  - 호스트 A는 Playwright `page.exposeFunction` RPC 로 정적 UI에 연결한다(데스크톱과 같은 `createNativeHostBridge`).
 *  - 호스트 B는 별개 프로세스·별개 MCP 세션으로, 테스트가 stdin/stdout JSON-line RPC 로 직접 조작한다.
 *  - 두 호스트의 호출은 겹쳐(in-flight) 실행된다: UI 호출이 승인 대기 중일 때 호스트 B가 먼저 커밋을 마치고,
 *    이어서 승인된 UI 호출이 A의 락 안 재검사에서 명시적 오류로 거절된다.
 *  - frozen MCPilot0001 체크아웃이 없으면(`MCPILOT_DIR` 미설정·`../MCPilot0001` 없음) skip 한다.
 */

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../..');
const mcpilotDir = process.env['MCPILOT_DIR'] ?? resolve(repoRoot, '../MCPilot0001');
const mcpilotAvailable = existsSync(join(mcpilotDir, 'packages/core/dist/index.js'));
const SHOTS = process.env['R20_P1_1_SHOTS'] ?? resolve(repoRoot, 'downloads');
const FIXTURE_XLSX = resolve(repoRoot, 'fixtures/xlsx/browser-workbook.xlsx');

interface HostEvent {
  readonly type?: string;
  readonly [key: string]: unknown;
}

class HostProcessClient {
  readonly child: ChildProcessWithoutNullStreams;
  readonly #pending = new Map<number, { resolve: (value: any) => void; reject: (cause: unknown) => void }>();
  readonly #events: HostEvent[] = [];
  #nextId = 1;
  #onEvent: ((event: HostEvent) => void) | null = null;
  stderrLines: string[] = [];

  constructor(mcpilot: string, transport: 'stdio' | 'http' = 'stdio') {
    this.child = spawn(
      process.execPath,
      [
        '--import',
        'tsx',
        join(repoRoot, 'apps/desktop/host/office-mcp-host.ts'),
        '--mcpilot-dir',
        mcpilot,
        '--transport',
        transport,
      ],
      { cwd: repoRoot, stdio: ['pipe', 'pipe', 'pipe'] },
    );
    this.child.stderr.on('data', (chunk: Buffer) => {
      this.stderrLines.push(chunk.toString('utf8'));
      if (this.stderrLines.length > 200) this.stderrLines.splice(0, 100);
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
        const payload = { type: message['event'], ...((message['payload'] ?? {}) as Record<string, unknown>) };
        this.#events.push(payload);
        this.#onEvent?.(payload);
      }
    });
  }

  onEvent(listener: ((event: HostEvent) => void) | null): void {
    this.#onEvent = listener;
  }

  request<T = any>(method: string, params: unknown = null): Promise<T> {
    const id = this.#nextId++;
    return new Promise<T>((resolveRequest, rejectRequest) => {
      const timer = setTimeout(() => {
        if (this.#pending.has(id)) {
          this.#pending.delete(id);
          rejectRequest(new Error(`host request timeout: ${method}`));
        }
      }, 90_000);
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

  /** 아직 소비되지 않은 approval-request 이벤트를 꺼낸다(호스트 B는 UI가 없어 테스트가 직접 응답한다). */
  async waitApproval(): Promise<Record<string, unknown>> {
    for (let attempt = 0; attempt < 1200; attempt += 1) {
      const index = this.#events.findIndex((event) => event.type === 'approval-request');
      if (index >= 0) {
        const [event] = this.#events.splice(index, 1);
        const payload = (event as Record<string, unknown>)['request'];
        return payload as Record<string, unknown>;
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

function sha256HexOfFile(path: string): string {
  return createHash('sha256').update(readFileSync(path)).digest('hex');
}

async function installHostTransport(page: Page, host: HostProcessClient): Promise<void> {
  await page.exposeFunction('__pkpilotHostRpc', async (method: string, params: unknown) =>
    host.request(method, params ?? null),
  );
  await page.addInitScript(() => {
    const listeners: Array<(event: unknown) => void> = [];
    const record = window as unknown as Record<string, unknown>;
    record['__pkpilotHostDeliver__'] = (event: unknown): void => {
      for (const listener of listeners) {
        try {
          listener(event);
        } catch {
          /* ignore */
        }
      }
    };
    record['__PKPILOT_MCP_HOST_TRANSPORT__'] = {
      call: (method: string, params: unknown) =>
        (record['__pkpilotHostRpc'] as (m: string, p: unknown) => Promise<unknown>)(method, params ?? null),
      subscribe: (listener: (event: unknown) => void) => {
        listeners.push(listener);
        return () => {
          const index = listeners.indexOf(listener);
          if (index >= 0) listeners.splice(index, 1);
        };
      },
    };
  });
  host.onEvent((event) => {
    void page
      .evaluate((payload) => {
        const deliver = (window as unknown as Record<string, unknown>)['__pkpilotHostDeliver__'] as
          | ((value: unknown) => void)
          | undefined;
        deliver?.(payload);
      }, event)
      .catch(() => undefined);
  });
}

async function openMcpPanel(page: Page): Promise<void> {
  await page.getByTestId('more-menu').click();
  await expect(page.getByTestId('more-menu-list')).toBeVisible();
  await page.getByTestId('mcp-settings-open').click();
  await expect(page.getByTestId('mcp-panel')).toBeVisible();
  await expect(page.getByTestId('mcp-toggle')).toBeVisible();
}

async function runTool(page: Page, name: string, args: unknown): Promise<void> {
  await page.getByTestId('mcp-tool-name').fill(name);
  await page.getByTestId('mcp-tool-args').fill(JSON.stringify(args));
  await expect(page.getByTestId('mcp-tool-run')).toBeEnabled({ timeout: 15_000 });
  await page.getByTestId('mcp-tool-run').click();
}

async function waitApproval(page: Page, tool: string): Promise<void> {
  await expect(page.getByTestId('mcp-approval-dialog')).toBeVisible({ timeout: 15_000 });
  await expect(page.getByTestId('mcp-approval-tool')).toHaveText(tool);
}

async function toolResult(page: Page): Promise<{ ok: boolean; code: string; text: string }> {
  const locator = page.getByTestId('mcp-tool-result');
  await expect(locator).toBeVisible({ timeout: 20_000 });
  return {
    ok: (await locator.getAttribute('data-ok')) === 'true',
    code: (await locator.getAttribute('data-code')) ?? '',
    text: (await locator.innerText()).replace(/\s+/g, ' '),
  };
}

/** 첫 번째 호출 결과가 이전 호출 결과와 같은지 구분하기 위해 data-tool 과 code/ok 를 함께 본다. */
async function waitToolResult(page: Page, tool: string, expectOk: boolean, expectCode = ''): Promise<void> {
  const locator = page.getByTestId('mcp-tool-result');
  await expect(locator).toHaveAttribute('data-tool', tool, { timeout: 20_000 });
  await expect(locator).toHaveAttribute('data-ok', expectOk ? 'true' : 'false', { timeout: 20_000 });
  await expect(locator).toHaveAttribute('data-code', expectCode, { timeout: 20_000 });
}

test.describe('R2.0 통합 — 실제 두 호스트/세션 동시 생성·저장 충돌 → UI 표시', () => {
  test.skip(!mcpilotAvailable, 'frozen MCPilot0001 체크아웃(MCPILOT_DIR)이 없어 skip');
  test.use({ viewport: { width: 1440, height: 900 } });
  test.setTimeout(240_000);

  let hostA: HostProcessClient | null = null;
  let hostB: HostProcessClient | null = null;
  let tempDir: string | null = null;

  test.afterEach(async () => {
    await hostB?.close();
    hostB = null;
    await hostA?.close();
    hostA = null;
    if (tempDir !== null) rmSync(tempDir, { recursive: true, force: true });
    tempDir = null;
  });

  test('동시 생성 → FILE_EXISTS · 동시 저장 → EXTERNAL_MODIFICATION · STALE_REVISION 이 UI에 그대로 표시된다', async ({
    page,
  }) => {
    const errors: string[] = [];
    page.on('console', (message) => {
      if (message.type() === 'error') errors.push(`console: ${message.text()}`);
    });
    page.on('pageerror', (error) => errors.push(`pageerror: ${String(error)}`));

    mkdirSync(SHOTS, { recursive: true });
    tempDir = mkdtempSync(join(tmpdir(), 'pk26-r20-int-concurrency-'));
    const createPath = join(tempDir, 'race-create.xlsx');
    const savePath = join(tempDir, 'race-save.xlsx');
    copyFileSync(FIXTURE_XLSX, createPath);
    copyFileSync(FIXTURE_XLSX, savePath);
    const createDigest = `sha256:${sha256HexOfFile(createPath)}`;
    const saveDigest = `sha256:${sha256HexOfFile(savePath)}`;
    const createBytes = readFileSync(createPath);
    const saveBytes = readFileSync(savePath);

    // 호스트 A(UI 연결)와 호스트 B(별개 프로세스·별개 MCP 세션) 모두 같은 두 파일을 허용 목록에 등록한다.
    hostA = new HostProcessClient(mcpilotDir, 'stdio');
    await installHostTransport(page, hostA);
    hostB = new HostProcessClient(mcpilotDir, 'stdio');
    for (const [host, prefix] of [
      [hostA, 'A'],
      [hostB, 'B'],
    ] as const) {
      for (const [path, fileName, digest, bytes, documentId] of [
        [createPath, 'race-create.xlsx', createDigest, createBytes, `${prefix}-create`],
        [savePath, 'race-save.xlsx', saveDigest, saveBytes, `${prefix}-save`],
      ] as const) {
        await host.request('noteOpenedFile', {
          path,
          sha256: digest,
          fileName,
          byteLength: bytes.length,
        });
        const status = await host.request('addDocument', {
          documentId,
          fileName,
          byteLength: bytes.length,
          revision: null,
          originalDigest: digest,
        });
        expect(status.files).toHaveLength(fileName === 'race-create.xlsx' ? 1 : 2);
      }
    }

    await page.goto('/');
    await expect(page.getByTestId('pane-preview')).toBeVisible();
    await openMcpPanel(page);
    await expect(page.getByTestId('mcp-host-status')).toHaveAttribute('data-present', 'true');

    // 호스트 A: UI에서 켜기 → 모듈 등록(실제 MCP child 기동) → 연결.
    await page.getByTestId('mcp-toggle').click();
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-kind', 'ok');
    await expect(page.getByTestId('mcp-file-list')).toContainText('race-create.xlsx');
    await expect(page.getByTestId('mcp-file-list')).toContainText('race-save.xlsx');
    await page.getByTestId('mcp-register').click();
    await expect(page.getByTestId('mcp-module-state')).toHaveAttribute('data-state', 'ACTIVE');
    await expect(page.getByTestId('mcp-server-state')).toHaveAttribute('data-state', 'running');
    await page.getByTestId('mcp-connect').click();
    await expect(page.getByTestId('mcp-connection-state')).toHaveAttribute('data-state', 'connected');

    // 호스트 B: 별개 프로세스에서 모듈 등록 → 연결.
    const bRegistered = await hostB.request('registerModule');
    expect(bRegistered.module.state).toBe('ACTIVE');
    expect(bRegistered.module.toolCount).toBe(124);
    const bConnected = await hostB.request('connect');
    expect(bConnected.connection.state).toBe('connected');

    /* --------------------------------------------------------------------- */
    /* ① 동시 생성 — UI 호출이 승인 대기 중일 때 호스트 B가 같은 신규 경로를 먼저 만든다. */
    /* --------------------------------------------------------------------- */
    // 두 호스트 등록이 끝난 뒤 대상 경로를 디스크에서 지워 "신규 경로" 상태로 만든다(허용 목록에는 남는다).
    rmSync(createPath);

    await runTool(page, 'office_document_create', {
      workspaceId: 'doc1',
      path: 'race-create.xlsx',
      format: 'xlsx',
      documentId: 'ui-new',
      spec: {
        meta: { title: 'race-ui' },
        sheets: [{ name: 'Data', rows: [['Item', 'Qty', 'origin'], ['A', 1, 'ui']] }],
      },
    });
    await waitApproval(page, 'office_document_create');
    await expect(page.getByTestId('mcp-approval-effect')).toHaveText('create / ask');

    // 호스트 B(별개 MCP 프로세스·세션)가 같은 경로를 동시에 생성 → 성공해 디스크에 커밋.
    const bCreatePromise = hostB.callTool('office_document_create', {
      workspaceId: 'doc1',
      path: 'race-create.xlsx',
      format: 'xlsx',
      documentId: 'b-new',
      spec: {
        meta: { title: 'race-b' },
        sheets: [{ name: 'Data', rows: [['Item', 'Qty', 'origin'], ['B', 2, 'host-b']] }],
      },
    });
    const bCreateApproval = await hostB.waitApproval();
    await hostB.request('respondApproval', { requestId: bCreateApproval['requestId'], decision: 'allow' });
    const bCreate = await bCreatePromise;
    expect(bCreate.ok, JSON.stringify(bCreate.error)).toBe(true);
    const winnerBytes = readFileSync(createPath);
    const winnerDigestHex = sha256HexOfFile(createPath);
    expect(winnerBytes.length).toBeGreaterThan(0);

    // 이제 UI 승인 → in-flight UI create 가 A의 락 안 재검사에서 패배 → FILE_EXISTS 가 UI에 표시된다.
    await page.getByTestId('mcp-approval-allow').click();
    await waitToolResult(page, 'office_document_create', false, 'FILE_EXISTS');
    const createResult = await toolResult(page);
    expect(createResult.ok).toBe(false);
    expect(createResult.code).toBe('FILE_EXISTS');
    expect(createResult.text).toContain('FILE_EXISTS');
    expect(createResult.text).toContain('workspaceId=doc1');
    expect(createResult.text).toContain('documentUnchanged: true');
    // 선행(호스트 B) 파일은 한 바이트도 바뀌지 않는다.
    expect(readFileSync(createPath).equals(winnerBytes)).toBe(true);
    expect(sha256HexOfFile(createPath)).toBe(winnerDigestHex);
    await page.screenshot({ path: join(SHOTS, 'r20_int_concurrency_create_file_exists.png'), fullPage: false });

    /* --------------------------------------------------------------------- */
    /* ② 동시 저장 — UI 저장 호출이 승인 대기 중일 때 호스트 B가 같은 파일을 먼저 저장한다. */
    /* --------------------------------------------------------------------- */
    await runTool(page, 'office_document_open', {
      workspaceId: 'doc2',
      path: 'race-save.xlsx',
      documentId: 'ui-doc',
    });
    await waitToolResult(page, 'office_document_open', true);
    const statusA0 = await hostA.request('status');
    const uiEntry0 = statusA0.files.find((file: any) => file.fileName === 'race-save.xlsx');
    const revUi0: string = uiEntry0.mcpDocument.revision;
    expect(revUi0).toMatch(/^sha256:[0-9a-f]{12}:\d+$/);

    const bOpen = await hostB.callTool('office_document_open', {
      workspaceId: 'doc2',
      path: 'race-save.xlsx',
      documentId: 'b-doc',
    });
    expect(bOpen.ok).toBe(true);
    const revB0: string = bOpen.structuredContent.document.revision;
    expect(revB0).toBe(revUi0);

    // UI 편집(B3=4242) — 승인 허용 → revision r1.
    await runTool(page, 'xlsx_cell_set', {
      documentId: 'ui-doc',
      expectedRevision: revUi0,
      input: { sheet: '요약', address: 'B3', value: { kind: 'number', value: 4242 } },
    });
    await waitApproval(page, 'xlsx_cell_set');
    await page.getByTestId('mcp-approval-allow').click();
    await waitToolResult(page, 'xlsx_cell_set', true);
    const statusA1 = await hostA.request('status');
    const revUi1: string = statusA1.files.find((file: any) => file.fileName === 'race-save.xlsx').mcpDocument.revision;
    expect(revUi1).not.toBe(revUi0);

    // 호스트 B 편집(C3=99) — 승인 허용 → 자기 세션 revision.
    const bEditPromise = hostB.callTool('xlsx_cell_set', {
      documentId: 'b-doc',
      expectedRevision: revB0,
      input: { sheet: '요약', address: 'C3', value: { kind: 'number', value: 99 } },
    });
    const bEditApproval = await hostB.waitApproval();
    await hostB.request('respondApproval', { requestId: bEditApproval['requestId'], decision: 'allow' });
    const bEdit = await bEditPromise;
    expect(bEdit.ok).toBe(true);
    const revB1: string = bEdit.structuredContent.meta.revisionAfter;

    // 두 저장을 겹쳐 실행한다: UI 저장이 승인 대기 중 → 호스트 B 저장이 먼저 커밋 → UI 승인 → 락 안 digest 재검사 실패.
    await runTool(page, 'office_document_save', { documentId: 'ui-doc', expectedRevision: revUi1 });
    await waitApproval(page, 'office_document_save');

    const bSavePromise = hostB.callTool('office_document_save', { documentId: 'b-doc', expectedRevision: revB1 });
    const bSaveApproval = await hostB.waitApproval();
    await hostB.request('respondApproval', { requestId: bSaveApproval['requestId'], decision: 'allow' });
    const bSave = await bSavePromise;
    expect(bSave.ok).toBe(true);
    const bSavedSha: string = bSave.structuredContent.saved.sha256;
    expect(sha256HexOfFile(savePath)).toBe(bSavedSha);

    await page.getByTestId('mcp-approval-allow').click();
    await waitToolResult(page, 'office_document_save', false, 'EXTERNAL_MODIFICATION');
    const saveResult = await toolResult(page);
    expect(saveResult.ok).toBe(false);
    expect(saveResult.code).toBe('EXTERNAL_MODIFICATION');
    expect(saveResult.text).toContain('EXTERNAL_MODIFICATION');
    expect(saveResult.text).toContain('documentId=ui-doc');
    expect(saveResult.text).toContain('expectedDigest=');
    expect(saveResult.text).toContain('actualDigest=');
    expect(saveResult.text).toContain('recoverable: false');
    expect(saveResult.text).toContain('documentUnchanged: true');
    // 실패한 UI 저장은 디스크를 덮어쓰지 않는다(호스트 B의 저장본 보존) · UI 세션 상태는 dirty/revision 불변.
    expect(sha256HexOfFile(savePath)).toBe(bSavedSha);
    const statusA2 = await hostA.request('status');
    const uiEntry2 = statusA2.files.find((file: any) => file.fileName === 'race-save.xlsx');
    expect(uiEntry2.mcpDocument.revision).toBe(revUi1);
    expect(uiEntry2.mcpDocument.dirty).toBe(true);
    await page.screenshot({
      path: join(SHOTS, 'r20_int_concurrency_save_external_modification.png'),
      fullPage: false,
    });

    /* --------------------------------------------------------------------- */
    /* ③ STALE_REVISION — 이전 revision으로 UI 편집 시도 → UI에 명시적 코드 표시. */
    /* --------------------------------------------------------------------- */
    await runTool(page, 'xlsx_cell_set', {
      documentId: 'ui-doc',
      expectedRevision: revUi0,
      input: { sheet: '요약', address: 'D4', value: { kind: 'number', value: 1 } },
    });
    await waitToolResult(page, 'xlsx_cell_set', false, 'STALE_REVISION');
    const staleResult = await toolResult(page);
    expect(staleResult.ok).toBe(false);
    expect(staleResult.code).toBe('STALE_REVISION');
    expect(staleResult.text).toContain('expectedRevision=' + revUi0);
    await expect(page.getByTestId('mcp-approval-dialog')).toHaveCount(0);
    await page.screenshot({ path: join(SHOTS, 'r20_int_concurrency_stale_revision.png'), fullPage: false });

    expect(errors).toEqual([]);
  });
});
