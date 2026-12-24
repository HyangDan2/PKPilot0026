import { spawn, type ChildProcessWithoutNullStreams } from 'node:child_process';
import { createHash } from 'node:crypto';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { createInterface } from 'node:readline';

import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

/**
 * R2.0 P1-1 — 정적 UI → 실제 네이티브 호스트 브리지 → 실제 host sidecar → 실제 MCP child process(stdio)
 * → frozen MCPilot0001 Runtime + A Office 모듈 → 합성 XLSX 파일, 전체 경로 E2E.
 *
 *  - transport 는 Playwright `page.exposeFunction` RPC 다 — 데스크톱(Tauri)에서는 같은
 *    `createNativeHostBridge` 를 `tauri-host.ts`(invoke('mcp_host_call') + listen)가 감싼다.
 *    브리지·호스트·MCP 서버 조립은 데스크톱과 **같은 코드**다.
 *  - 파일 열기/편집/저장/재개방, 승인 UI(허용/거절), 승인 대기 중 취소, 권한 차단(허용 목록 밖
 *    경로 · delete deny), 오류 코드(FILE_EXISTS · EXTERNAL_MODIFICATION · STALE_REVISION ·
 *    APPROVAL_REQUIRED · PATH_OUTSIDE_WORKSPACE), 재연결 뒤 세션 분리까지 UI로 조작한다.
 *  - frozen MCPilot0001 체크아웃이 없으면(`MCPILOT_DIR` 미설정·`../MCPilot0001` 없음) skip 한다.
 */

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../..');
const mcpilotDir = process.env['MCPILOT_DIR'] ?? resolve(repoRoot, '../MCPilot0001');
const mcpilotAvailable = existsSync(join(mcpilotDir, 'packages/core/dist/index.js'));
const SHOTS = process.env['R20_P1_1_SHOTS'] ?? resolve(repoRoot, 'downloads');
const FIXTURE_XLSX = resolve(repoRoot, 'fixtures/xlsx/browser-workbook.xlsx');

type HostEventPayload = { readonly type?: string };

class HostProcessClient {
  readonly child: ChildProcessWithoutNullStreams;
  readonly #pending = new Map<number, { resolve: (value: unknown) => void; reject: (cause: unknown) => void }>();
  #nextId = 1;
  #onEvent: ((event: unknown) => void) | null = null;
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
        const payload = { type: message['event'], ...((message['payload'] ?? {}) as HostEventPayload) };
        this.#onEvent?.(payload);
      }
    });
  }

  onEvent(listener: ((event: unknown) => void) | null): void {
    this.#onEvent = listener;
  }

  request(method: string, params: unknown = null): Promise<unknown> {
    const id = this.#nextId++;
    return new Promise((resolveRequest, rejectRequest) => {
      const timer = setTimeout(() => {
        if (this.#pending.has(id)) {
          this.#pending.delete(id);
          rejectRequest(new Error(`host request timeout: ${method}`));
        }
      }, 90_000);
      this.#pending.set(id, {
        resolve: (value) => {
          clearTimeout(timer);
          resolveRequest(value);
        },
        reject: (cause) => {
          clearTimeout(timer);
          rejectRequest(cause);
        },
      });
      this.child.stdin.write(`${JSON.stringify({ id, method, params })}\n`);
    });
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

async function screenshot(page: Page, name: string): Promise<void> {
  mkdirSync(SHOTS, { recursive: true });
  await page.screenshot({ path: join(SHOTS, `${name}.png`), fullPage: false });
}

async function settle(page: Page): Promise<void> {
  await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false', { timeout: 20_000 });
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

test.describe('R2.0 P1-1 — 정적 UI → 실제 host bridge → 실제 MCP child process (stdio)', () => {
  test.skip(!mcpilotAvailable, 'frozen MCPilot0001 체크아웃(MCPILOT_DIR)이 없어 skip');
  test.use({ viewport: { width: 1440, height: 900 } });
  test.setTimeout(240_000);

  let host: HostProcessClient | null = null;
  let tempDir: string | null = null;

  test.afterEach(async () => {
    await host?.close();
    host = null;
    if (tempDir !== null) rmSync(tempDir, { recursive: true, force: true });
    tempDir = null;
  });

  test('허용 파일 등록 → 모듈 등록/연결 → 열기/읽기/편집(승인 UI)/거절/저장/재개방 → 오류 코드 → 취소 → 세션 분리', async ({
    page,
  }) => {
    const errors: string[] = [];
    page.on('console', (message) => {
      if (message.type() === 'error') errors.push(`console: ${message.text()}`);
    });
    page.on('pageerror', (error) => errors.push(`pageerror: ${String(error)}`));

    // 합성 작업 공간 — 같은 디렉터리에 형제 파일(sibling.xlsx)도 둔다(허용 목록 밖 차단 확인용).
    tempDir = mkdtempSync(join(tmpdir(), 'pk26-p1-1-e2e-'));
    const samplePath = join(tempDir, 'sample.xlsx');
    const siblingPath = join(tempDir, 'sibling.xlsx');
    copyFileSync(FIXTURE_XLSX, samplePath);
    copyFileSync(FIXTURE_XLSX, siblingPath);
    const originalDigest = `sha256:${sha256HexOfFile(samplePath)}`;
    const originalBytes = readFileSync(samplePath);

    host = new HostProcessClient(mcpilotDir, 'stdio');
    await installHostTransport(page, host);

    // 셸이 "사용자가 연 파일"로 기록하는 호스트 원장(데스크톱에서는 tauri-bridge.ts의 readFile 훅이 한다).
    await host.request('noteOpenedFile', {
      path: samplePath,
      sha256: originalDigest,
      fileName: 'sample.xlsx',
      byteLength: originalBytes.length,
    });

    await page.goto('/');
    await expect(page.getByTestId('pane-preview')).toBeVisible();

    // Workbench로 합성 파일 열기(실제 정적 UI).
    await page.getByTestId('file-input').setInputFiles(samplePath);
    await expect(page.getByTestId('sheet-grid')).toBeVisible({ timeout: 20_000 });
    await settle(page);

    await openMcpPanel(page);
    await expect(page.getByTestId('mcp-host-status')).toHaveAttribute('data-present', 'true');
    await expect(page.getByTestId('mcp-host-status')).toContainText('HD2Lab Office Desktop Host');
    await screenshot(page, 'r20_p1_1_panel_host_detected');

    // 켜기 → 실제 호스트 sidecar 상태 읽기.
    await page.getByTestId('mcp-toggle').click();
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-kind', 'ok');
    await expect(page.getByTestId('mcp-server-state')).toHaveAttribute('data-state', 'stopped');

    // 현재 문서 → MCP 허용 파일 등록(원장 지문 일치).
    await expect(page.getByTestId('mcp-current-file')).toContainText('원본 지문');
    await page.getByTestId('mcp-register-file').click();
    await expect(page.getByTestId('mcp-file-list')).toContainText('file:1');
    await expect(page.getByTestId('mcp-file-list')).toContainText('sample.xlsx');
    await expect(page.getByTestId('mcp-file-workspace-file:1')).toContainText('workspace doc1 · sample.xlsx');

    // 모듈 등록 → 실제 MCP 서버 child process 기동 + 124 도구.
    await page.getByTestId('mcp-register').click();
    await expect(page.getByTestId('mcp-module-state')).toHaveAttribute('data-state', 'ACTIVE');
    await expect(page.getByTestId('mcp-module-toolcount')).toHaveText('124개');
    await expect(page.getByTestId('mcp-server-state')).toHaveAttribute('data-state', 'running');
    await expect(page.getByTestId('mcp-server-state')).toContainText('stdio');
    const pidText = await page.getByTestId('mcp-server-state').textContent();
    expect(pidText).toMatch(/pid \d+/);

    // 연결 → 세대 1.
    await page.getByTestId('mcp-connect').click();
    await expect(page.getByTestId('mcp-connection-state')).toHaveAttribute('data-state', 'connected');
    await expect(page.getByTestId('mcp-connection-generation')).toContainText('세대 1');

    // 문서 열기 → MCP 세션 문서 상태 표시(documentId·revision).
    await page.getByTestId('mcp-doc-open-file:1').click();
    await expect(page.getByTestId('mcp-doc-state-file:1')).toContainText('MCP 문서 mcp:file:1:1');
    const openResult = await toolResult(page);
    expect(openResult.ok).toBe(true);
    const documentId = (await page.getByTestId('mcp-doc-state-file:1').getAttribute('data-document-id')) ?? '';
    const revision0 = (await page.getByTestId('mcp-doc-state-file:1').getAttribute('data-revision')) ?? '';
    expect(documentId).toBe('mcp:file:1:1');
    expect(revision0).toMatch(/^sha256:[0-9a-f]{12}:\d+$/);

    // 읽기(allow, 승인 없이) — 실제 XLSX 내용.
    await runTool(page, 'xlsx_sheet_read', { documentId, input: { sheet: '요약' } });
    const readResult = await toolResult(page);
    expect(readResult.ok).toBe(true);
    expect(readResult.text).toContain('브라우저 XLSX 엔진 검증');

    // 검증 바로가기.
    await page.getByTestId('mcp-doc-validate-file:1').click();
    await expect(page.getByTestId('mcp-tool-result')).toHaveAttribute('data-tool', 'office_document_validate');
    expect((await toolResult(page)).ok).toBe(true);

    // 편집(ask) → 실제 승인 UI 요청 → 허용 → 성공.
    await runTool(page, 'xlsx_cell_set', {
      documentId,
      expectedRevision: revision0,
      input: { sheet: '요약', address: 'B3', value: { kind: 'number', value: 4242 } },
    });
    await waitApproval(page, 'xlsx_cell_set');
    await expect(page.getByTestId('mcp-approval-effect')).toHaveText('mutation / ask');
    await expect(page.getByTestId('mcp-approval-document')).toHaveText(documentId);
    await expect(page.getByTestId('mcp-approval-path')).toHaveText('doc1/sample.xlsx');
    await expect(page.getByTestId('mcp-approval-input')).toContainText('4242');
    await screenshot(page, 'r20_p1_1_approval_prompt');
    await page.getByTestId('mcp-approval-allow').click();
    const editResult = await toolResult(page);
    expect(editResult.ok).toBe(true);
    expect(editResult.text).toContain('revisionAfter');
    await expect(page.getByTestId('mcp-doc-state-file:1')).toHaveAttribute('data-dirty', 'true');
    const revision1 = (await page.getByTestId('mcp-doc-state-file:1').getAttribute('data-revision')) ?? '';
    expect(revision1).not.toBe(revision0);
    await screenshot(page, 'r20_p1_1_tool_result_ok');

    // 편집(ask) → 승인 UI → 거절 → APPROVAL_REQUIRED, 문서 무변경.
    await runTool(page, 'xlsx_cell_set', {
      documentId,
      expectedRevision: revision1,
      input: { sheet: '요약', address: 'C3', value: { kind: 'number', value: 1 } },
    });
    await waitApproval(page, 'xlsx_cell_set');
    await page.getByTestId('mcp-approval-deny').click();
    const deniedResult = await toolResult(page);
    expect(deniedResult.ok).toBe(false);
    expect(deniedResult.code).toBe('APPROVAL_REQUIRED');
    expect(deniedResult.text).toContain('APPROVAL_REQUIRED');
    await expect(page.getByTestId('mcp-doc-state-file:1')).toHaveAttribute('data-revision', revision1);
    await screenshot(page, 'r20_p1_1_error_approval_denied');

    // 저장(ask) → 승인 → 디스크 반영.
    await page.getByTestId('mcp-doc-save-file:1').click();
    await waitApproval(page, 'office_document_save');
    await page.getByTestId('mcp-approval-allow').click();
    const saveResult = await toolResult(page);
    expect(saveResult.ok).toBe(true);
    expect(saveResult.text).toContain('saved.sha256');
    await expect(page.getByTestId('mcp-doc-state-file:1')).toHaveAttribute('data-dirty', 'false');
    const savedDigestHex = sha256HexOfFile(samplePath);
    expect(savedDigestHex).not.toBe(originalDigest.replace('sha256:', ''));

    // 닫기 → 재개방 → 저장된 값 유지.
    await page.getByTestId('mcp-doc-close-file:1').click();
    await expect(page.getByTestId('mcp-doc-state-file:1')).toContainText('열린 문서 없음');
    await page.getByTestId('mcp-doc-open-file:1').click();
    await expect(page.getByTestId('mcp-doc-state-file:1')).toContainText('MCP 문서 mcp:file:1:2');
    const reopened = await toolResult(page);
    expect(reopened.ok).toBe(true);
    const documentId2 = 'mcp:file:1:2';
    const revision2 = (await page.getByTestId('mcp-doc-state-file:1').getAttribute('data-revision')) ?? '';
    await runTool(page, 'xlsx_sheet_read', { documentId: documentId2, input: { sheet: '요약' } });
    const readBack = await toolResult(page);
    expect(readBack.ok).toBe(true);
    expect(readBack.text).toContain('4242');

    // 권한 차단 ①: 허용 목록 밖 경로(같은 디렉터리의 형제 파일) → PATH_OUTSIDE_WORKSPACE.
    await runTool(page, 'office_document_open', { workspaceId: 'doc1', path: 'sibling.xlsx', documentId: 'mcp-x' });
    const siblingResult = await toolResult(page);
    expect(siblingResult.ok).toBe(false);
    expect(siblingResult.code).toBe('PATH_OUTSIDE_WORKSPACE');
    await screenshot(page, 'r20_p1_1_error_path_blocked');
    // 경로 탈출도 같은 코드.
    await runTool(page, 'office_document_open', { workspaceId: 'doc1', path: '../escape.xlsx', documentId: 'mcp-y' });
    expect((await toolResult(page)).code).toBe('PATH_OUTSIDE_WORKSPACE');

    // 권한 차단 ②: delete 정책 deny(11도구) → PERMISSION_DENIED.
    await runTool(page, 'xlsx_sheet_remove', {
      documentId: documentId2,
      expectedRevision: revision2,
      input: { sheet: '메모' },
    });
    const deleteResult = await toolResult(page);
    expect(deleteResult.ok).toBe(false);
    expect(deleteResult.code).toBe('PERMISSION_DENIED');

    // 오류 코드 FILE_EXISTS: 허용된 경로에 새 문서 생성 → 승인 후에도 덮어쓰지 않고 거절.
    await runTool(page, 'office_document_create', {
      workspaceId: 'doc1',
      path: 'sample.xlsx',
      format: 'xlsx',
      documentId: 'mcp-dup',
    });
    await waitApproval(page, 'office_document_create');
    await expect(page.getByTestId('mcp-approval-effect')).toHaveText('create / ask');
    await page.getByTestId('mcp-approval-allow').click();
    const fileExists = await toolResult(page);
    expect(fileExists.ok).toBe(false);
    expect(fileExists.code).toBe('FILE_EXISTS');
    expect(fileExists.text).toContain('FILE_EXISTS');
    expect(fileExists.text).toContain('workspaceId=doc1');
    await screenshot(page, 'r20_p1_1_error_file_exists');

    // 오류 코드 STALE_REVISION: 오래된 expectedRevision(승인 전 거절).
    await runTool(page, 'xlsx_cell_set', {
      documentId: documentId2,
      expectedRevision: 'sha256:000000000000:1',
      input: { sheet: '요약', address: 'B3', value: { kind: 'number', value: 1 } },
    });
    const stale = await toolResult(page);
    expect(stale.ok).toBe(false);
    expect(stale.code).toBe('STALE_REVISION');
    expect(stale.text).toContain('expectedRevision=sha256:000000000000:1');
    expect(stale.text).toContain('currentRevision=sha256:');
    await expect(page.getByTestId('mcp-approval-dialog')).toHaveCount(0);
    await screenshot(page, 'r20_p1_1_error_stale_revision');

    // 오류 코드 EXTERNAL_MODIFICATION: 열어 둔 뒤 디스크 파일이 바뀌면 저장 거절·덮어쓰기 없음.
    const tampered = Buffer.concat([readFileSync(samplePath), Buffer.from('external-tamper')]);
    writeFileSync(samplePath, tampered);
    await page.getByTestId('mcp-doc-save-file:1').click();
    await waitApproval(page, 'office_document_save');
    await page.getByTestId('mcp-approval-allow').click();
    const external = await toolResult(page);
    expect(external.ok).toBe(false);
    expect(external.code).toBe('EXTERNAL_MODIFICATION');
    expect(external.text).toContain('details: documentId=mcp:file:1:2');
    expect(external.text).toContain('expectedDigest=');
    expect(external.text).toContain('actualDigest=');
    expect(external.text).toContain('recoverable: false');
    expect(readFileSync(samplePath).equals(tampered)).toBe(true);
    await expect(page.getByTestId('mcp-doc-state-file:1')).toHaveAttribute('data-revision', revision2);
    await screenshot(page, 'r20_p1_1_error_external_modification');

    // 실행 중 취소: 편집이 승인 대기 중일 때 취소 → TOOL_CANCELLED, 문서 무변경.
    await runTool(page, 'xlsx_cell_set', {
      documentId: documentId2,
      expectedRevision: revision2,
      input: { sheet: '요약', address: 'C4', value: { kind: 'number', value: 7 } },
    });
    await waitApproval(page, 'xlsx_cell_set');
    await expect(page.getByTestId('mcp-cancel')).toBeEnabled();
    await page.getByTestId('mcp-cancel').click();
    await expect(page.getByTestId('mcp-tool-result')).toHaveAttribute('data-code', 'TOOL_CANCELLED', {
      timeout: 20_000,
    });
    const cancelledResult = await toolResult(page);
    expect(cancelledResult.ok).toBe(false);
    expect(cancelledResult.code).toBe('TOOL_CANCELLED');
    await expect(page.getByTestId('mcp-approval-dialog')).toHaveCount(0);
    await expect(page.getByTestId('mcp-doc-state-file:1')).toHaveAttribute('data-revision', revision2);
    await screenshot(page, 'r20_p1_1_cancel_success');

    // 재연결(새 MCP 세션) → 이전 세션의 documentId 는 새 세션에서 접근 불가.
    await page.getByTestId('mcp-reconnect').click();
    await expect(page.getByTestId('mcp-connection-state')).toHaveAttribute('data-state', 'connected');
    await expect(page.getByTestId('mcp-connection-generation')).toContainText('세대 2');
    await expect(page.getByTestId('mcp-doc-state-file:1')).toContainText('열린 문서 없음');
    await runTool(page, 'office_document_validate', { documentId: documentId2 });
    const oldSession = await toolResult(page);
    expect(oldSession.ok).toBe(false);
    expect(['DOCUMENT_NOT_FOUND', 'SESSION_MISMATCH']).toContain(oldSession.code);

    // 모듈 정지 → 기동, 연결 해제.
    await page.getByTestId('mcp-stop').click();
    await expect(page.getByTestId('mcp-module-state')).toHaveAttribute('data-state', 'DETACHED');
    await expect(page.getByTestId('mcp-server-state')).toHaveAttribute('data-state', 'stopped');
    await page.getByTestId('mcp-start').click();
    await expect(page.getByTestId('mcp-module-state')).toHaveAttribute('data-state', 'ACTIVE');
    await expect(page.getByTestId('mcp-module-toolcount')).toHaveText('124개');
    await page.getByTestId('mcp-connect').click();
    await expect(page.getByTestId('mcp-connection-state')).toHaveAttribute('data-state', 'connected');
    await page.getByTestId('mcp-disconnect').click();
    await expect(page.getByTestId('mcp-connection-state')).toHaveAttribute('data-state', 'disconnected');

    // 허용 파일 해제 → 목록 비움 + 연결 초기화 안내, 등록 해제 → NOT_REGISTERED.
    await page.getByTestId('mcp-remove-file-file:1').click();
    await expect(page.getByTestId('mcp-file-list-empty')).toBeVisible();
    await expect(page.getByTestId('mcp-file-list-empty')).toContainText('허용된 파일 없음');
    await page.getByTestId('mcp-unregister').click();
    await expect(page.getByTestId('mcp-module-state')).toHaveAttribute('data-state', 'NOT_REGISTERED');
    await expect(page.getByTestId('mcp-module-toolcount')).toHaveText('0개');
    await expect(page.getByTestId('mcp-server-state')).toHaveAttribute('data-state', 'stopped');

    expect(errors).toEqual([]);
  });

  test('원장에 없는 파일은 허용 목록에 넣지 않는다 — DOCUMENT_NOT_ALLOWED를 UI에 표시', async ({ page }) => {
    tempDir = mkdtempSync(join(tmpdir(), 'pk26-p1-1-e2e-deny-'));
    const samplePath = join(tempDir, 'sample.xlsx');
    copyFileSync(FIXTURE_XLSX, samplePath);
    host = new HostProcessClient(mcpilotDir, 'stdio');
    await installHostTransport(page, host);
    // noteOpenedFile 없이 바로 연다 — 호스트 원장에 기록이 없다.

    await page.goto('/');
    await page.getByTestId('file-input').setInputFiles(samplePath);
    await expect(page.getByTestId('sheet-grid')).toBeVisible({ timeout: 20_000 });
    await settle(page);
    await openMcpPanel(page);
    await page.getByTestId('mcp-toggle').click();
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-kind', 'ok');

    await page.getByTestId('mcp-register-file').click();
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-code', 'DOCUMENT_NOT_ALLOWED');
    await expect(page.getByTestId('mcp-feedback')).toContainText('DOCUMENT_NOT_ALLOWED');
    await expect(page.getByTestId('mcp-file-list-empty')).toBeVisible();
  });
});
