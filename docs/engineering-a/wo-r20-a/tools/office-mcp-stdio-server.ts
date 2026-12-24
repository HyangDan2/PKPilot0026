/**
 * R2.0 Office MCP — 로컬 stdio server entry (frozen MCPilot0001 Runtime 사용).
 *
 * 자체 MCP 서버 프레임워크를 만들지 않는다. `MCPilot0001`의 Core Runtime과
 * `startStdioTransport`를 그대로 쓰고, `@pkpilot0026/office-mcp-module`만 등록한다.
 *
 * 실행(예):
 *   MCPILOT_DIR=/abs/path/to/MCPilot0001 \
 *   OFFICE_MCP_WORKSPACE=/abs/path/to/allowed/workspace \
 *   [OFFICE_MCP_APPROVE=allow] \
 *   npx tsx docs/engineering-a/wo-r20-a/tools/office-mcp-stdio-server.ts
 *
 * - `OFFICE_MCP_APPROVE=allow`일 때만 ask 권한 도구(mutation/생성/저장)를 host 승인한다.
 *   기본값은 거부(APPROVAL_REQUIRED) — 승인 정책은 host가 소유한다.
 * - stdout은 MCP 프로토콜 전용이다. 로그는 모두 stderr로 보낸다.
 * - MCPilot0001 저장소 경로는 로컬 환경 변수로만 받는다(공개 레포에 비공개 경로 하드코딩 없음).
 */

import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

import { createOfficeMcpModule } from '@pkpilot0026/office-mcp-module';

const log = (message: string): void => {
  process.stderr.write(`[office-mcp-stdio] ${message}\n`);
};

async function main(): Promise<void> {
  const mcpilotDir = process.env.MCPILOT_DIR;
  if (!mcpilotDir) {
    log('MCPILOT_DIR is required (path to frozen MCPilot0001 checkout)');
    process.exit(2);
  }
  const workspaceRoot = process.env.OFFICE_MCP_WORKSPACE;
  if (!workspaceRoot) {
    log('OFFICE_MCP_WORKSPACE is required (absolute path to the allowed workspace root)');
    process.exit(2);
  }
  const workspaceId = process.env.OFFICE_MCP_WORKSPACE_ID ?? 'ws';
  const approveMutations = process.env.OFFICE_MCP_APPROVE === 'allow';

  const core = (await import(pathToFileURL(join(mcpilotDir, 'packages/core/dist/index.js')).href)) as {
    McpilotRuntime: {
      create(options: { config: unknown; modules: unknown[] }): Promise<{
        stop(): Promise<void>;
      }>;
    };
    parseRuntimeConfig(input: { argv?: string[]; env?: NodeJS.ProcessEnv }): unknown;
  };
  const transports = (await import(pathToFileURL(join(mcpilotDir, 'packages/transports/dist/index.js')).href)) as {
    startStdioTransport(runtime: unknown): Promise<{ close(): Promise<void> }>;
  };

  const office = createOfficeMcpModule({
    workspaces: [{ id: workspaceId, root: workspaceRoot }],
    approval: async (request) => {
      log(`approval requested tool=${request.tool} effect=${request.effect} permission=${request.permission} documentId=${request.documentId ?? '-'} workspace=${request.workspaceId ?? '-'} path=${request.path ?? '-'}`);
      return approveMutations;
    },
  });

  // stdio는 loopback/local — HTTP 서버를 열지 않는다. 토큰·환경 변수 잔향을 읽지 않도록 env를 비운다.
  const config = core.parseRuntimeConfig({ argv: ['--no-http'], env: {} });
  const runtime = await core.McpilotRuntime.create({ config, modules: [office] });
  await transports.startStdioTransport(runtime);
  log(`ready module=${office.id}@${office.version} tools=${office.tools.length} workspace=${workspaceId} approve=${approveMutations ? 'allow' : 'deny'}`);

  let stopping = false;
  const shutdown = (signal: string): void => {
    if (stopping) return;
    stopping = true;
    log(`shutdown requested (${signal})`);
    const deadline = setTimeout(() => process.exit(0), 2_000);
    void runtime.stop().finally(() => {
      clearTimeout(deadline);
      process.exit(0);
    });
  };
  process.stdin.on('end', () => shutdown('stdin-end'));
  process.stdin.resume();
  process.on('SIGINT', () => shutdown('SIGINT'));
  process.on('SIGTERM', () => shutdown('SIGTERM'));
}

main().catch((error: unknown) => {
  log(`fatal: ${error instanceof Error ? error.message : String(error)}`);
  process.exit(1);
});
