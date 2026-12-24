/**
 * frozen `MCPilot0001` Runtime 실호환 검증(선택 실행).
 *
 * `MCPILOT_DIR` 환경 변수(또는 저장소 형제 `../MCPilot0001`)에 동결된 MCPilot0001 체크아웃이
 * 있으면 실제 Core Runtime·SchemaStore(Ajv 2020-12 strict)·ExecutionHarness에 모듈을 등록해
 * 검증한다. 공개 CI에는 비공개 저장소가 없으므로 그때는 skip이며, E2E 증빙은
 * `docs/engineering-a/wo-r20-a/evidence/mcp-e2e-evidence.json`(mcp-e2e.ts 실행)에 남는다.
 */

import { existsSync } from 'node:fs';
import { mkdtemp, mkdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

import { afterEach, describe, expect, it } from 'vitest';

import { createOfficeMcpModule } from '@pkpilot0026/office-mcp-module';

const repoRoot = resolve(fileURLToPath(new URL('../../../..', import.meta.url)));
const mcpilotDir = process.env.MCPILOT_DIR ?? resolve(repoRoot, '../MCPilot0001');
const coreEntry = join(mcpilotDir, 'packages/core/dist/index.js');
const available = existsSync(coreEntry);

const cleanups: string[] = [];

afterEach(async () => {
  while (cleanups.length > 0) {
    const dir = cleanups.pop()!;
    await rm(dir, { recursive: true, force: true });
  }
});

describe.skipIf(!available)('MCPilot0001 frozen Runtime 실호환 (선택 실행)', () => {
  it('124 도구가 Ajv 2020-12 strict SchemaStore 등록을 통과하고 harness가 계약대로 거부·취소한다', async () => {
    const core = (await import(pathToFileURL(coreEntry).href)) as {
      McpilotRuntime: {
        create(options: { config: unknown; modules: unknown[] }): Promise<{
          registry: { size: number };
          harness: {
            execute(params: Record<string, unknown>): Promise<{
              ok: boolean;
              status: string;
              errorCode: string | null;
              result?: { structuredContent?: Record<string, unknown>; isError?: boolean; content?: Array<{ text?: string }> };
            }>;
          };
          unregisterModule(id: string): Promise<void>;
          stop(): Promise<void>;
        }>;
      };
      parseRuntimeConfig(input: { argv?: string[]; env?: NodeJS.ProcessEnv; overrides?: Record<string, unknown> }): unknown;
    };

    const workspaceRoot = await mkdtemp(join(tmpdir(), 'pk26-r20-compat-'));
    cleanups.push(workspaceRoot);
    await mkdir(join(workspaceRoot, 'docs'), { recursive: true });

    const module = createOfficeMcpModule({
      workspaces: [{ id: 'ws', root: workspaceRoot }],
      approval: async () => true,
    });
    const config = core.parseRuntimeConfig({ argv: ['--no-http'], env: {}, overrides: { logLevel: 'silent' } });
    expect(config).toBeTruthy();
    const runtime = await core.McpilotRuntime.create({ config, modules: [module] });
    try {
      expect(runtime.registry.size).toBe(124);

      const sessionState = new Map<string, unknown>();
      const base = {
        requestId: 'compat-1',
        jsonRpcId: 1,
        transport: 'stdio',
        session: sessionState,
        isolateSession: true,
        protocolVersion: '2025-11-25',
      };

      // Ajv inputSchema 검증: 필수 필드 누락은 핸들러까지 오지 않고 INVALID_ARGUMENTS.
      const invalid = await runtime.harness.execute({
        ...base,
        requestId: 'compat-invalid',
        toolName: 'xlsx_cell_set',
        args: { documentId: 'nope' },
      });
      expect(invalid.ok).toBe(false);
      expect(invalid.errorCode).toBe('INVALID_ARGUMENTS');

      // 생성(approval 승인) → edit → outputSchema 검증 통과 → 취소 → 무변경
      const created = await runtime.harness.execute({
        ...base,
        requestId: 'compat-create',
        toolName: 'office_document_create',
        args: { workspaceId: 'ws', path: 'docs/compat.xlsx', format: 'xlsx', documentId: 'compat-doc', spec: { sheets: [{ name: 'S', rows: [['a']] }] } },
      });
      expect(created.ok).toBe(true);
      expect(created.result?.isError).toBeFalsy();
      const rev0 = created.result?.structuredContent?.document as { revision: string };
      expect(rev0.revision).toMatch(/^sha256:[0-9a-f]{12}:\d+$/);

      const edited = await runtime.harness.execute({
        ...base,
        requestId: 'compat-edit',
        toolName: 'xlsx_cell_set',
        args: { documentId: 'compat-doc', expectedRevision: rev0.revision, input: { sheet: 'S', address: 'A1', value: { kind: 'string', value: 'b' } } },
      });
      expect(edited.ok).toBe(true);
      const meta = edited.result?.structuredContent?.meta as { revisionAfter: string; changedParts: string[] };
      expect(meta.changedParts).toEqual(['xl/worksheets/sheet1.xml']);

      const cancelled = await runtime.harness.execute({
        ...base,
        requestId: 'compat-cancel',
        toolName: 'xlsx_cell_set',
        args: { documentId: 'compat-doc', expectedRevision: meta.revisionAfter, input: { sheet: 'S', address: 'A1', value: { kind: 'string', value: 'c' } } },
        externalSignal: AbortSignal.abort(),
      });
      expect(cancelled.status).toBe('cancelled');
      expect(cancelled.errorCode).toBe('TOOL_CANCELLED');

      const validated = await runtime.harness.execute({ ...base, requestId: 'compat-validate', toolName: 'office_document_validate', args: { documentId: 'compat-doc' } });
      expect(validated.result?.structuredContent?.revision).toBe(meta.revisionAfter);

      // delete 정책 deny — host 승인 콜백이 true여도 거부.
      const denied = await runtime.harness.execute({
        ...base,
        requestId: 'compat-delete',
        toolName: 'xlsx_sheet_remove',
        args: { documentId: 'compat-doc', expectedRevision: meta.revisionAfter, input: { sheet: 'S' } },
      });
      expect(denied.ok).toBe(false);
      expect(denied.errorCode).toBe('TOOL_HANDLER_ERROR');
      expect(denied.result?.isError).toBe(true);
      const payload = JSON.parse(denied.result?.content?.[0]?.text ?? '{}') as { code?: string };
      expect(payload.code).toBe('PERMISSION_DENIED');

      await runtime.unregisterModule('office');
      expect(runtime.registry.size).toBe(0);
    } finally {
      await runtime.stop();
    }
  }, 30_000);
});

if (!available) {
  // skip 사유를 기록만 한다(테스트 실패 아님).
  // eslint-disable-next-line no-console
  console.info(`[mcpilot0001-compat] skipped — frozen MCPilot0001 checkout not found at env MCPILOT_DIR or ${mcpilotDir}`);
}
