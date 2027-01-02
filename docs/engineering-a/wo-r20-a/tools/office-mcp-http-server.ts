/**
 * R2.0 Office MCP — Streamable HTTP 호환 경로 확인용 server entry.
 *
 * frozen `MCPilot0001`의 `startHttpServer`(공식 SDK StreamableHTTPServerTransport)를 그대로 쓴다.
 *  - 기본 바인딩 `127.0.0.1` loopback 전용.
 *  - `MCPILOT_AUTH_TOKEN`(>= 32자) Bearer 인증 필수로 기동한다 — 공개 무인증 서버 금지.
 *  - 포트는 `MCPILOT_PORT`(0이면 임시 포트) — 실제 포트·URL은 stderr에 한 줄로 알린다.
 *
 * 실행(예):
 *   MCPILOT_DIR=/abs/path/to/MCPilot0001 \
 *   OFFICE_MCP_WORKSPACE=/abs/path/to/workspace \
 *   MCPILOT_AUTH_TOKEN=<32+ chars> MCPILOT_PORT=0 \
 *   [OFFICE_MCP_APPROVE=allow] \
 *   npx tsx docs/engineering-a/wo-r20-a/tools/office-mcp-http-server.ts
 */

import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

import { createOfficeMcpModule } from '@pkpilot0026/office-mcp-module';

const log = (message: string): void => {
  process.stderr.write(`[office-mcp-http] ${message}\n`);
};

async function main(): Promise<void> {
  const mcpilotDir = process.env.MCPILOT_DIR;
  const workspaceRoot = process.env.OFFICE_MCP_WORKSPACE;
  const token = process.env.MCPILOT_AUTH_TOKEN;
  if (!mcpilotDir || !workspaceRoot) {
    log('MCPILOT_DIR and OFFICE_MCP_WORKSPACE are required');
    process.exit(2);
  }
  if (!token || token.length < 32 || /\s/.test(token)) {
    log('MCPILOT_AUTH_TOKEN (>= 32 chars, no whitespace) is required — refusing unauthenticated HTTP server');
    process.exit(2);
  }
  const workspaceId = process.env.OFFICE_MCP_WORKSPACE_ID ?? 'ws';
  const approveMutations = process.env.OFFICE_MCP_APPROVE === 'allow';
  const port = Number(process.env.MCPILOT_PORT ?? '0');

  const core = (await import(pathToFileURL(join(mcpilotDir, 'packages/core/dist/index.js')).href)) as {
    McpilotRuntime: { create(options: { config: unknown; modules: unknown[] }): Promise<{ stop(): Promise<void>; info(): { http: { port: number } } }> };
    parseRuntimeConfig(input: { argv?: string[]; env?: NodeJS.ProcessEnv; overrides?: Record<string, unknown> }): unknown;
  };
  const transports = (await import(pathToFileURL(join(mcpilotDir, 'packages/transports/dist/index.js')).href)) as {
    startHttpServer(runtime: unknown): Promise<{ url: string; port: number; close(): Promise<void> }>;
  };

  const office = createOfficeMcpModule({
    workspaces: [{ id: workspaceId, root: workspaceRoot }],
    approval: async (request) => {
      log(`approval requested tool=${request.tool} effect=${request.effect} permission=${request.permission} documentId=${request.documentId ?? '-'}`);
      return approveMutations;
    },
  });

  const config = core.parseRuntimeConfig({
    argv: [],
    env: {},
    overrides: { host: '127.0.0.1', port, token, logLevel: 'silent', enableJsonResponse: true },
  });
  const runtime = await core.McpilotRuntime.create({ config, modules: [office] });
  const handle = await transports.startHttpServer(runtime);
  // E2E가 읽을 수 있도록 실제 URL을 stderr에 출력한다(stdout은 쓰지 않는다).
  log(`ready url=${handle.url}/mcp port=${handle.port} module=${office.id}@${office.version} tools=${office.tools.length}`);

  let stopping = false;
  const shutdown = (): void => {
    if (stopping) return;
    stopping = true;
    void handle.close().finally(() => runtime.stop()).finally(() => process.exit(0));
  };
  process.on('SIGINT', shutdown);
  process.on('SIGTERM', shutdown);
}

main().catch((error: unknown) => {
  log(`fatal: ${error instanceof Error ? error.message : String(error)}`);
  process.exit(1);
});
