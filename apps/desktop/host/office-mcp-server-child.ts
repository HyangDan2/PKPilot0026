/**
 * R2.0 P1-1 — 네이티브 호스트가 띄우는 **실제 MCP 서버 child process**.
 *
 * 새 MCP 프레임워크가 아니다. Pickle A의 `@pkpilot0026/office-mcp-module`을 frozen
 * `MCPilot0001` Runtime(`McpilotRuntime` + `startStdioTransport`/`startHttpServer`)에 그대로
 * 올린다. `docs/engineering-a/wo-r20-a/tools/office-mcp-stdio-server.ts`(A)와 같은 조립을 쓰되,
 * 승인 정책만 환경 변수 고정(true/false)이 아니라 **호스트 → UI 승인**으로 릴레이한다:
 *
 *   office module approval(request)  ──제어 소켓(JSON line)──▶  호스트(office-mcp-host)
 *        ▲                                                          │ approval-request 이벤트 → UI
 *        └──────────────── 승인/거절 결정 ◀── approval-response ◀── UI(허용/거절)
 *
 * - stdio 모드에서는 stdin/stdout 이 MCP 프로토콜 전용이다(로그는 stderr).
 * - http 모드에서는 같은 Runtime의 `startHttpServer`(127.0.0.1 loopback + Bearer 토큰)만 연다.
 * - 제어 소켓 경로·설정은 호스트가 환경 변수로만 넘긴다(공개 레포 하드코딩 없음).
 */

import { connect, type Socket } from 'node:net';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

import { createOfficeMcpModule, type OfficeApprovalRequest } from '@pkpilot0026/office-mcp-module';

interface ServerConfig {
  readonly mcpilotDir: string;
  readonly transport: 'stdio' | 'http';
  readonly workspaces: ReadonlyArray<{ readonly id: string; readonly root: string }>;
  readonly token?: string;
  readonly port?: number;
}

const log = (message: string): void => {
  process.stderr.write(`[office-mcp-server-child] ${message}\n`);
};

const endpoint = process.env['PKPILOT_MCP_APPROVAL_ENDPOINT'];
const rawConfig = process.env['PKPILOT_MCP_SERVER_CONFIG'];
if (endpoint === undefined || endpoint === '' || rawConfig === undefined || rawConfig === '') {
  log('PKPILOT_MCP_APPROVAL_ENDPOINT and PKPILOT_MCP_SERVER_CONFIG are required');
  process.exit(2);
}
const config = JSON.parse(rawConfig) as ServerConfig;

/* ------------------------------------------------------------------------- */
/* 제어 소켓 — 승인 요청/응답, ready 알림                                      */
/* ------------------------------------------------------------------------- */

const socket: Socket = connect(endpoint);
socket.setEncoding('utf8');
let buffer = '';
const pendingApprovals = new Map<string, (decision: 'allow' | 'deny') => void>();

socket.on('data', (chunk: string) => {
  buffer += chunk;
  let index = buffer.indexOf('\n');
  while (index >= 0) {
    const line = buffer.slice(0, index).trim();
    buffer = buffer.slice(index + 1);
    if (line !== '') {
      try {
        const message = JSON.parse(line) as Record<string, unknown>;
        if (message['type'] === 'approval-response' && typeof message['requestId'] === 'string') {
          const resolve = pendingApprovals.get(message['requestId']);
          if (resolve !== undefined) {
            pendingApprovals.delete(message['requestId']);
            resolve(message['decision'] === 'allow' ? 'allow' : 'deny');
          }
        }
      } catch {
        /* malformed control line ignored */
      }
    }
    index = buffer.indexOf('\n');
  }
});
socket.on('error', (error) => log(`control socket error: ${error.message}`));
socket.on('close', () => {
  for (const resolve of pendingApprovals.values()) resolve('deny');
  pendingApprovals.clear();
});

function sendControl(message: Record<string, unknown>): void {
  if (!socket.destroyed) socket.write(`${JSON.stringify(message)}\n`);
}

let approvalSequence = 0;

async function hostApproval(request: OfficeApprovalRequest): Promise<boolean> {
  const requestId = `ap-${process.pid}-${++approvalSequence}`;
  const decision = await new Promise<'allow' | 'deny'>((resolve) => {
    pendingApprovals.set(requestId, resolve);
    sendControl({
      type: 'approval-request',
      requestId,
      request: {
        tool: request.tool,
        functionId: request.functionId,
        effect: request.effect,
        permission: request.permission,
        documentId: request.documentId ?? null,
        workspaceId: request.workspaceId ?? null,
        path: request.path ?? null,
        input: request.input ?? null,
      },
    });
  });
  log(`approval ${request.tool} → ${decision}`);
  return decision === 'allow';
}

/* ------------------------------------------------------------------------- */
/* MCP 서버 조립 — frozen MCPilot0001 Runtime + A Office 모듈                  */
/* ------------------------------------------------------------------------- */

async function main(): Promise<void> {
  const core = (await import(
    pathToFileURL(join(config.mcpilotDir, 'packages/core/dist/index.js')).href
  )) as {
    McpilotRuntime: {
      create(options: { config: unknown; modules: unknown[] }): Promise<{
        stop(): Promise<void>;
      }>;
    };
    parseRuntimeConfig(input: { argv?: string[]; env?: NodeJS.ProcessEnv; overrides?: Record<string, unknown> }): unknown;
  };
  const transports = (await import(
    pathToFileURL(join(config.mcpilotDir, 'packages/transports/dist/index.js')).href
  )) as {
    startStdioTransport(runtime: unknown): Promise<{ close(): Promise<void> }>;
    startHttpServer(runtime: unknown): Promise<{ url: string; port: number; close(): Promise<void> }>;
  };

  const office = createOfficeMcpModule({
    workspaces: config.workspaces,
    approval: hostApproval,
  });

  let stopping = false;
  let stopRuntime: (() => Promise<void>) | null = null;
  const shutdown = (signal: string): void => {
    if (stopping) return;
    stopping = true;
    log(`shutdown requested (${signal})`);
    const deadline = setTimeout(() => process.exit(0), 2_000);
    void (stopRuntime?.() ?? Promise.resolve()).finally(() => {
      clearTimeout(deadline);
      process.exit(0);
    });
  };

  if (config.transport === 'http') {
    const token = config.token ?? '';
    if (token.length < 32 || /\s/.test(token)) {
      log('MCP HTTP mode requires a >=32 char Bearer token');
      process.exit(2);
    }
    const runtimeConfig = core.parseRuntimeConfig({
      argv: [],
      env: {},
      overrides: {
        host: '127.0.0.1',
        port: config.port ?? 0,
        token,
        logLevel: 'silent',
        enableJsonResponse: true,
      },
    });
    const runtime = await core.McpilotRuntime.create({ config: runtimeConfig, modules: [office] });
    const handle = await transports.startHttpServer(runtime);
    stopRuntime = async () => {
      await handle.close().catch(() => undefined);
      await runtime.stop().catch(() => undefined);
    };
    sendControl({
      type: 'ready',
      transport: 'http',
      url: handle.url,
      port: handle.port,
      tools: office.tools.length,
    });
    log(`ready http loopback tools=${office.tools.length} workspaces=${config.workspaces.map((w) => w.id).join(',')}`);
    process.on('SIGINT', () => shutdown('SIGINT'));
    process.on('SIGTERM', () => shutdown('SIGTERM'));
    return;
  }

  const runtimeConfig = core.parseRuntimeConfig({ argv: ['--no-http'], env: {} });
  const runtime = await core.McpilotRuntime.create({ config: runtimeConfig, modules: [office] });
  stopRuntime = async () => {
    await runtime.stop().catch(() => undefined);
  };
  await transports.startStdioTransport(runtime);
  sendControl({ type: 'ready', transport: 'stdio', tools: office.tools.length });
  log(`ready stdio tools=${office.tools.length} workspaces=${config.workspaces.map((w) => w.id).join(',')}`);
  process.stdin.on('end', () => shutdown('stdin-end'));
  process.stdin.resume();
  process.on('SIGINT', () => shutdown('SIGINT'));
  process.on('SIGTERM', () => shutdown('SIGTERM'));
}

main().catch((error: unknown) => {
  log(`fatal: ${error instanceof Error ? error.stack ?? error.message : String(error)}`);
  process.exit(1);
});
