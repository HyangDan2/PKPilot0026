import { mkdirSync, readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { expect, test } from '@playwright/test';
import type { Download, Page } from '@playwright/test';

/**
 * R2.0 Pickle B — 선택 모듈 MCP 연동 UI · 네이티브 호스트 경계 · 독립 실행 회귀 E2E
 * (WO-PK0026-R20-0001-REV00, base 0dcfe41).
 *
 *  - 오프라인 독립 실행: MCP를 켜지 않은 Workbench가 외부 요청 0건으로 열고·편집하고·저장·재개방한다.
 *  - 브라우저 단독 가드: 호스트 브리지가 없으면 켜도 "네이티브 호스트 전용" 안내만 하고
 *    등록/연결/파일 등록 버튼이 모두 비활성이며 어떤 실행도 시도하지 않는다.
 *  - 호스트 브리지가 주입된 경우(테스트 더블)에만 모듈 등록/상태/해제, 연결/재연결/취소,
 *    오류 표시, 세션 파일 등록이 실제로 흐른다.
 *  - manifest/권한 요약은 A `@pkpilot0026/office-mcp-module` 레지스트리 정본(124도구 = 엔진 118 + 생명주기 6,
 *    digest 3e1a1373…)을 그대로 보여 준다.
 *  - R1.3 배치 회귀: 헤더 더보기 메뉴에 MCP 항목이 추가돼도 1행 아이콘 툴바는 그대로다.
 */
const here = dirname(fileURLToPath(import.meta.url));
const root = resolve(here, '../..');
const FIXTURES = {
  xlsx: resolve(root, 'fixtures/xlsx/browser-workbook.xlsx'),
  docx: resolve(root, 'fixtures/docx/complex-report.docx'),
} as const;
const SHOTS = process.env['R20_B_SHOTS'];

interface FakeHostOptions {
  readonly holdConnect?: boolean;
  readonly failConnect?: { readonly code: string; readonly message: string };
  readonly failRegisterModule?: { readonly code: string; readonly message: string };
  readonly registerState?: 'ACTIVE' | 'REJECTED';
}

/**
 * 테스트 더블 네이티브 호스트 — UI가 기대는 `OfficeMcpHostBridge` 모양 그대로 주입한다.
 * 실제 stdio/HTTP transport·MCP 서버 실행은 하지 않는다(그 경로는 A 호스트 몫, NOT RUN).
 */
async function installFakeHost(page: Page, options: FakeHostOptions = {}): Promise<void> {
  await page.addInitScript((opts: FakeHostOptions) => {
    const state = {
      module: {
        moduleId: 'office',
        name: 'Office Standalone (fake host)',
        version: '2.0.0',
        state: 'NOT_REGISTERED',
        toolCount: 0,
        registeredAt: null as string | null,
      },
      connection: {
        serverId: 'office',
        state: 'disconnected',
        generation: null as number | null,
        lastError: null as { code: string; message: string } | null,
      },
      files: [] as Array<{
        fileId: string;
        fileName: string;
        byteLength: number;
        revision: string | null;
        originalDigest: string | null;
      }>,
      calls: [] as string[],
    };
    let pendingConnect: (() => void) | null = null;
    const snapshot = () => ({
      host: { name: 'Fake Desktop Host', version: '0.1.0-test' },
      module: { ...state.module },
      connection: { ...state.connection },
      files: state.files.map((file) => ({ ...file })),
    });
    const record = window as unknown as Record<string, unknown>;
    record['__PKPILOT_MCP_CALLS__'] = state.calls;
    const listeners: Array<(event: unknown) => void> = [];
    record['__PKPILOT_MCP_HOST__'] = {
      kind: 'native',
      name: 'Fake Desktop Host',
      version: '0.1.0-test',
      async status() {
        state.calls.push('status');
        return snapshot();
      },
      async registerModule() {
        state.calls.push('registerModule');
        if (opts.failRegisterModule !== undefined) {
          throw Object.assign(new Error(opts.failRegisterModule.message), {
            code: opts.failRegisterModule.code,
          });
        }
        if (opts.registerState === 'REJECTED') {
          state.module = { ...state.module, state: 'REJECTED', toolCount: 0, registeredAt: null };
        } else {
          state.module = {
            ...state.module,
            state: 'ACTIVE',
            toolCount: 124,
            registeredAt: '2026-12-24T00:00:00.000Z',
          };
        }
        return snapshot();
      },
      async unregisterModule() {
        state.calls.push('unregisterModule');
        state.module = { ...state.module, state: 'NOT_REGISTERED', toolCount: 0, registeredAt: null };
        return snapshot();
      },
      async connect() {
        state.calls.push('connect');
        if (opts.failConnect !== undefined) {
          throw Object.assign(new Error(opts.failConnect.message), { code: opts.failConnect.code });
        }
        if (opts.holdConnect === true) {
          return await new Promise<ReturnType<typeof snapshot>>((resolvePromise) => {
            pendingConnect = () => {
              state.connection = {
                serverId: 'office',
                state: 'cancelled',
                generation: null,
                lastError: null,
              };
              resolvePromise(snapshot());
            };
          });
        }
        state.connection = {
          serverId: 'office',
          state: 'connected',
          generation: (state.connection.generation ?? 0) + 1,
          lastError: null,
        };
        return snapshot();
      },
      async reconnect() {
        state.calls.push('reconnect');
        state.connection = {
          serverId: 'office',
          state: 'connected',
          generation: (state.connection.generation ?? 0) + 1,
          lastError: null,
        };
        return snapshot();
      },
      async cancel() {
        state.calls.push('cancel');
        if (pendingConnect !== null) {
          const finish = pendingConnect;
          pendingConnect = null;
          finish();
        }
        return snapshot();
      },
      async start() {
        state.calls.push('start');
        state.module = { ...state.module, state: 'ACTIVE', toolCount: 124 };
        return snapshot();
      },
      async stop() {
        state.calls.push('stop');
        state.module = { ...state.module, state: 'DETACHED', toolCount: 0 };
        state.connection = { ...state.connection, state: 'disconnected', generation: null };
        return snapshot();
      },
      async disconnect() {
        state.calls.push('disconnect');
        state.connection = { ...state.connection, state: 'disconnected', generation: null, lastError: null };
        return snapshot();
      },
      async addDocument(request: {
        documentId: string | null;
        fileName: string;
        byteLength: number;
        revision: string | null;
        originalDigest: string | null;
      }) {
        state.calls.push('addDocument');
        state.files = [
          ...state.files,
          {
            fileId: `file:${state.files.length + 1}`,
            fileName: request.fileName,
            byteLength: request.byteLength,
            revision: request.revision,
            originalDigest: request.originalDigest,
          },
        ];
        return snapshot();
      },
      async removeDocument(fileId: string) {
        state.calls.push('removeDocument');
        state.files = state.files.filter((file) => file.fileId !== fileId);
        return snapshot();
      },
      async callTool(name: string) {
        state.calls.push(`callTool:${name}`);
        return { tool: name, ok: true, structuredContent: {}, error: null };
      },
      async respondApproval(requestId: string, decision: 'allow' | 'deny') {
        state.calls.push(`respondApproval:${requestId}:${decision}`);
        for (const listener of listeners) listener({ type: 'approval-resolved', requestId, decision });
      },
      subscribe(listener: (event: unknown) => void) {
        listeners.push(listener);
        return () => {
          const index = listeners.indexOf(listener);
          if (index >= 0) listeners.splice(index, 1);
        };
      },
    };
  }, options);
}

async function openMcpPanel(page: Page): Promise<void> {
  await page.getByTestId('more-menu').click();
  await expect(page.getByTestId('more-menu-list')).toBeVisible();
  await page.getByTestId('mcp-settings-open').click();
  await expect(page.getByTestId('mcp-panel')).toBeVisible();
}

async function screenshot(page: Page, name: string): Promise<void> {
  if (SHOTS === undefined) return;
  mkdirSync(SHOTS, { recursive: true });
  await page.screenshot({ path: join(SHOTS, `${name}.png`), fullPage: false });
}

async function settle(page: Page): Promise<void> {
  await expect(page.getByTestId('workbench-layout')).toHaveAttribute('data-busy', 'false', { timeout: 20_000 });
}

async function download(page: Page, trigger: () => Promise<void>): Promise<{ name: string; bytes: Buffer }> {
  const pending = page.waitForEvent('download');
  await trigger();
  const result: Download = await pending;
  const path = await result.path();
  if (path === null) throw new Error('다운로드 경로를 얻지 못했습니다.');
  return { name: result.suggestedFilename(), bytes: readFileSync(path) };
}

async function captureErrors(page: Page): Promise<string[]> {
  const errors: string[] = [];
  page.on('console', (message) => {
    if (message.type() === 'error') errors.push(`console: ${message.text()}`);
  });
  page.on('pageerror', (error) => errors.push(`pageerror: ${String(error)}`));
  return errors;
}

test.describe('R2.0 B — 오프라인 독립 실행 (MCP 없음 · 외부 요청 0건)', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('MCP 없이 열고 편집하고 저장·재개방한다 — 외부 네트워크 요청 0건', async ({ page }) => {
    const errors = await captureErrors(page);
    const requests: string[] = [];
    page.on('request', (request) => requests.push(request.url()));

    await page.goto('/');
    await expect(page.getByTestId('pane-preview')).toBeVisible();

    const origin = new URL(page.url()).origin;
    expect(requests.length).toBeGreaterThan(0);
    expect(requests.filter((url) => !url.startsWith(`${origin}/`))).toEqual([]);
    expect(await page.evaluate(() => typeof (window as unknown as Record<string, unknown>)['__PKPILOT_MCP_HOST__'])).toBe(
      'undefined',
    );

    // 기본값은 꺼짐 — 패널을 열어도 모듈/연결은 아무 것도 시작되지 않는다.
    await openMcpPanel(page);
    await expect(page.getByTestId('mcp-toggle')).toHaveAttribute('aria-checked', 'false');
    await expect(page.getByTestId('mcp-enable-note')).toContainText('꺼짐');
    await expect(page.getByTestId('mcp-module-state')).toHaveAttribute('data-state', 'NOT_REGISTERED');
    await expect(page.getByTestId('mcp-connection-state')).toHaveAttribute('data-state', 'disconnected');
    await page.getByTestId('mcp-close').click();
    await expect(page.getByTestId('mcp-panel')).toHaveCount(0);

    // 독립 Office 실행 — 열기 → 편집 → 저장 → 재개방.
    await page.getByTestId('file-input').setInputFiles(FIXTURES.xlsx);
    await expect(page.getByTestId('sheet-grid')).toBeVisible({ timeout: 20_000 });
    await settle(page);

    await page.locator('td[aria-label="B3"]').click();
    await page.getByTestId('cell-input').fill('4');
    await page.getByTestId('cell-input').press('Enter');
    await expect(page.locator('td[aria-label="D3"]')).toContainText('7,400,000');
    await expect(page.getByTestId('save-state')).toHaveAttribute('data-state', 'dirty');

    await screenshot(page, 'r20_b_standalone_workbench_unchanged');

    const saved = await download(page, () => page.getByTestId('btn-export').click());
    expect(saved.name).toBe('browser-workbook.xlsx');
    expect(saved.bytes.subarray(0, 4).toString('hex')).toBe('504b0304');

    // 저장된 바이트를 다시 열어 편집이 반영되어 있는지 확인한다.
    await page.getByTestId('file-input').setInputFiles({
      name: 'browser-workbook-edited.xlsx',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      buffer: saved.bytes,
    });
    await expect(page.getByTestId('sheet-grid')).toBeVisible({ timeout: 20_000 });
    await settle(page);
    await expect(page.locator('td[aria-label="B3"]')).toContainText('4');
    await expect(page.locator('td[aria-label="D3"]')).toContainText('7,400,000');

    expect(errors).toEqual([]);
    expect(requests.filter((url) => !url.startsWith(`${origin}/`))).toEqual([]);
  });

  test('헤더 더보기 메뉴에 MCP 항목이 생겨도 1행 아이콘 툴바는 그대로다', async ({ page }) => {
    await page.goto('/');
    const rows = await page.getByTestId('toolbar').evaluate((toolbar) => {
      const centers = Array.from(toolbar.children)
        .filter((child) => (child as HTMLElement).offsetHeight > 0)
        .map((child) => {
          const rect = child.getBoundingClientRect();
          return Math.round((rect.top + rect.height / 2) / 8);
        });
      return new Set(centers).size;
    });
    expect(rows).toBe(1);
    await page.getByTestId('more-menu').click();
    await expect(page.getByTestId('mode-toggle')).toBeVisible();
    await expect(page.getByTestId('mcp-settings-open')).toBeVisible();
    await expect(page.getByTestId('mcp-settings-open')).toContainText('MCP 연동');
    await page.keyboard.press('Escape');
  });
});

test.describe('R2.0 B — 브라우저 단독 가드 (네이티브 호스트 없음)', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('켜면 네이티브 호스트 전용 안내만 하고 등록·연결·파일 등록을 시도하지 않는다', async ({ page }) => {
    const errors = await captureErrors(page);
    await page.goto('/');
    await openMcpPanel(page);

    await expect(page.getByTestId('mcp-host-status')).toHaveAttribute('data-present', 'false');
    await expect(page.getByTestId('mcp-native-only-note')).toBeVisible();
    await expect(page.getByTestId('mcp-native-only-note')).toContainText('브라우저 단독 빌드는 셸 명령이나 로컬 서버를 실행하지 않습니다');

    await expect(page.getByTestId('mcp-register')).toBeDisabled();
    await expect(page.getByTestId('mcp-unregister')).toBeDisabled();
    await expect(page.getByTestId('mcp-refresh')).toBeDisabled();
    await expect(page.getByTestId('mcp-connect')).toBeDisabled();
    await expect(page.getByTestId('mcp-reconnect')).toBeDisabled();
    await expect(page.getByTestId('mcp-cancel')).toBeDisabled();
    await expect(page.getByTestId('mcp-register-file')).toBeDisabled();

    await page.getByTestId('mcp-toggle').click();
    await expect(page.getByTestId('mcp-toggle')).toHaveAttribute('aria-checked', 'true');
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-kind', 'warn');
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-code', 'NATIVE_HOST_REQUIRED');
    await expect(page.getByTestId('mcp-feedback')).toContainText('네이티브 호스트');
    await expect(page.getByTestId('mcp-module-state')).toHaveAttribute('data-state', 'NOT_REGISTERED');
    await expect(page.getByTestId('mcp-connection-state')).toHaveAttribute('data-state', 'disconnected');
    await expect(page.getByTestId('mcp-file-list-empty')).toBeVisible();

    await screenshot(page, 'r20_b_mcp_panel_browser_only');

    // 켜짐은 저장되지만 새로 열어도 호스트가 없으면 같은 안내뿐이다(실행 시도 없음).
    await page.reload();
    await openMcpPanel(page);
    await expect(page.getByTestId('mcp-toggle')).toHaveAttribute('aria-checked', 'true');
    await expect(page.getByTestId('mcp-native-only-note')).toBeVisible();
    await expect(page.getByTestId('mcp-register')).toBeDisabled();

    await page.getByTestId('mcp-toggle').click();
    await expect(page.getByTestId('mcp-toggle')).toHaveAttribute('aria-checked', 'false');
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-kind', 'info');
    await expect(page.getByTestId('mcp-feedback')).toContainText('껐습니다');
    expect(errors).toEqual([]);
  });
});

test.describe('R2.0 B — 네이티브 호스트 브리지(테스트 더블)로 본 선택 모듈 경로', () => {
  test.use({ viewport: { width: 1440, height: 900 } });

  test('manifest/권한 요약은 브라우저 단독에서도 보인다 — A 정본 124도구 · allow/ask/deny', async ({ page }) => {
    await page.goto('/');
    await openMcpPanel(page);
    await expect(page.getByTestId('mcp-tool-count')).toHaveText('124', { timeout: 20_000 });
    await expect(page.getByTestId('mcp-engine-count')).toHaveText('118');
    await expect(page.getByTestId('mcp-lifecycle-count')).toHaveText('6');
    await expect(page.getByTestId('mcp-format-counts')).toHaveText('xlsx 25 · pptx 51 · docx 42 · 생명주기 6');
    await expect(page.getByTestId('mcp-perm-allow')).toContainText('허용(allow) 31');
    await expect(page.getByTestId('mcp-perm-ask')).toContainText('승인(ask) 82');
    await expect(page.getByTestId('mcp-perm-deny')).toContainText('거부(deny) 11');
    await expect(page.getByTestId('mcp-tool-pptx_slide_inspect')).toHaveAttribute('data-permission', 'allow');
    await expect(page.getByTestId('mcp-tool-pptx_slide_inspect')).toHaveAttribute('data-function-id', 'pptx.slide.inspect');
    await expect(page.getByTestId('mcp-tool-pptx_slide_inspect')).toHaveAttribute('data-effect', 'read');
    await expect(page.getByTestId('mcp-tool-pptx_text_replace')).toHaveAttribute('data-permission', 'ask');
    await expect(page.getByTestId('mcp-tool-pptx_slide_delete')).toHaveAttribute('data-permission', 'deny');
    await expect(page.getByTestId('mcp-tool-pptx_slide_delete')).toHaveAttribute('data-effect', 'delete');
    await expect(page.getByTestId('mcp-tool-pptx_capability_inventory')).toHaveAttribute('data-permission', 'allow');
    await expect(page.getByTestId('mcp-tool-office_document_open')).toHaveAttribute('data-permission', 'allow');
    await expect(page.getByTestId('mcp-tool-office_document_open')).toHaveAttribute('data-kind', 'lifecycle');
    await expect(page.getByTestId('mcp-tool-office_document_open')).toHaveAttribute('data-function-id', '');
    await expect(page.getByTestId('mcp-tool-office_document_save')).toHaveAttribute('data-permission', 'ask');
    await expect(page.getByTestId('mcp-tool-office_document_validate')).toHaveAttribute('data-permission', 'allow');
    await expect(page.getByTestId('mcp-manifest-candidate')).toContainText('A 계약 정렬');
    await expect(page.getByTestId('mcp-policy-note')).toContainText('office-mcp-module registry');
    await expect(page.getByTestId('mcp-policy-note')).toContainText('office@2.0.0');
    await expect(page.getByTestId('mcp-policy-note')).toContainText('3e1a1373ac237578');
  });

  test('모듈 등록·상태·연결·재연결·파일 등록·해제가 호스트 브리지로 흐른다', async ({ page }) => {
    await installFakeHost(page);
    const errors = await captureErrors(page);
    await page.goto('/');

    // 현재 문서를 먼저 연다 — 세션 파일 등록 후보.
    await page.getByTestId('file-input').setInputFiles(FIXTURES.docx);
    await expect(page.getByTestId('docx-preview')).toBeVisible({ timeout: 20_000 });
    await settle(page);

    await openMcpPanel(page);
    await expect(page.getByTestId('mcp-host-status')).toHaveAttribute('data-present', 'true');
    await expect(page.getByTestId('mcp-host-status')).toContainText('Fake Desktop Host');
    await expect(page.getByTestId('mcp-native-only-note')).toHaveCount(0);
    await expect(page.getByTestId('mcp-current-file')).toContainText('complex-report.docx');

    await page.getByTestId('mcp-toggle').click();
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-kind', 'ok');
    await expect(page.getByTestId('mcp-feedback')).toContainText('Fake Desktop Host');

    // 등록 → ACTIVE·도구 124개.
    await expect(page.getByTestId('mcp-register')).toBeEnabled();
    await page.getByTestId('mcp-register').click();
    await expect(page.getByTestId('mcp-module-state')).toHaveAttribute('data-state', 'ACTIVE');
    await expect(page.getByTestId('mcp-module-toolcount')).toHaveText('124개');
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-kind', 'ok');

    // 상태 새로고침.
    await page.getByTestId('mcp-refresh').click();
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-kind', 'info');
    await expect(page.getByTestId('mcp-module-state')).toHaveAttribute('data-state', 'ACTIVE');

    // 연결 → 재연결(세대 증가).
    await page.getByTestId('mcp-connect').click();
    await expect(page.getByTestId('mcp-connection-state')).toHaveAttribute('data-state', 'connected');
    await expect(page.getByTestId('mcp-connection-generation')).toContainText('세대 1');
    await expect(page.getByTestId('mcp-connect')).toBeDisabled();

    await page.getByTestId('mcp-reconnect').click();
    await expect(page.getByTestId('mcp-connection-generation')).toContainText('세대 2');

    // 세션 파일 등록.
    await page.getByTestId('mcp-register-file').click();
    await expect(page.getByTestId('mcp-file-list')).toContainText('complex-report.docx');
    await expect(page.getByTestId('mcp-file-list')).toContainText('file:1');
    await expect(page.getByTestId('mcp-feedback')).toContainText('허용 파일로 등록');

    await screenshot(page, 'r20_b_mcp_panel_host_connected');

    // 등록 해제 → NOT_REGISTERED·도구 0개.
    await page.getByTestId('mcp-unregister').click();
    await expect(page.getByTestId('mcp-module-state')).toHaveAttribute('data-state', 'NOT_REGISTERED');
    await expect(page.getByTestId('mcp-module-toolcount')).toHaveText('0개');
    await expect(page.getByTestId('mcp-unregister')).toBeDisabled();

    const calls = await page.evaluate(
      () => (window as unknown as Record<string, unknown>)['__PKPILOT_MCP_CALLS__'] as string[],
    );
    expect(calls).toEqual([
      'status',
      'registerModule',
      'status',
      'connect',
      'reconnect',
      'addDocument',
      'unregisterModule',
    ]);
    expect(errors).toEqual([]);
  });

  test('연결 대기 중 취소하면 cancelled로 정리되고 다시 조작할 수 있다', async ({ page }) => {
    await installFakeHost(page, { holdConnect: true });
    await page.goto('/');
    await openMcpPanel(page);
    await page.getByTestId('mcp-toggle').click();
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-kind', 'ok');

    await page.getByTestId('mcp-connect').click();
    await expect(page.getByTestId('mcp-connection-state')).toHaveAttribute('data-state', 'connecting');
    await expect(page.getByTestId('mcp-cancel')).toBeEnabled();
    await expect(page.getByTestId('mcp-connect')).toBeDisabled();

    await page.getByTestId('mcp-cancel').click();
    await expect(page.getByTestId('mcp-connection-state')).toHaveAttribute('data-state', 'cancelled');
    await expect(page.getByTestId('mcp-feedback')).toContainText('취소');
    await expect(page.getByTestId('mcp-connect')).toBeEnabled();
    await expect(page.getByTestId('mcp-cancel')).toBeDisabled();

    const calls = await page.evaluate(
      () => (window as unknown as Record<string, unknown>)['__PKPILOT_MCP_CALLS__'] as string[],
    );
    expect(calls).toEqual(['status', 'connect', 'cancel']);
  });

  test('호스트 오류는 코드·메시지를 그대로 보여 주고 다시 시도할 수 있다', async ({ page }) => {
    await installFakeHost(page, {
      failConnect: { code: 'SESSION_EXPIRED', message: '세션이 만료되었습니다' },
    });
    await page.goto('/');
    await openMcpPanel(page);
    await page.getByTestId('mcp-toggle').click();
    await page.getByTestId('mcp-connect').click();

    await expect(page.getByTestId('mcp-connection-state')).toHaveAttribute('data-state', 'error');
    await expect(page.getByTestId('mcp-connection-error')).toContainText('SESSION_EXPIRED');
    await expect(page.getByTestId('mcp-connection-error')).toContainText('세션이 만료되었습니다');
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-kind', 'error');
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-code', 'SESSION_EXPIRED');
    await expect(page.getByTestId('mcp-connect')).toBeEnabled();
  });

  test('모듈 등록 거부(REJECTED)는 성공으로 표시하지 않는다', async ({ page }) => {
    await installFakeHost(page, { registerState: 'REJECTED' });
    await page.goto('/');
    await openMcpPanel(page);
    await page.getByTestId('mcp-toggle').click();
    await page.getByTestId('mcp-register').click();

    await expect(page.getByTestId('mcp-module-state')).toHaveAttribute('data-state', 'REJECTED');
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-kind', 'warn');
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-code', 'REJECTED');
    await expect(page.getByTestId('mcp-module-toolcount')).toHaveText('0개');
  });

  test('문서를 닫으면 세션 파일 등록 버튼이 비활성이다', async ({ page }) => {
    await installFakeHost(page);
    await page.goto('/');
    await page.getByTestId('file-menu-button').click();
    await page.getByTestId('menu-close').click();
    await expect(page.getByTestId('closed-view')).toBeVisible();

    await openMcpPanel(page);
    await page.getByTestId('mcp-toggle').click();
    await expect(page.getByTestId('mcp-feedback')).toHaveAttribute('data-kind', 'ok');
    await expect(page.getByTestId('mcp-current-file')).toHaveText('열린 문서 없음');
    await expect(page.getByTestId('mcp-register-file')).toBeDisabled();
  });
});
