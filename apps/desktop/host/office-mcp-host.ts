/**
 * R2.0 P1-1 — 네이티브 호스트 sidecar CLI 진입점.
 *
 * 데스크톱(Tauri Rust: `apps/desktop/src-tauri/src/mcp_host.rs`)이 이 프로세스를 띄우고
 * stdio JSON-line RPC로 대화한다:
 *   요청(stdin):  {"id": 1, "method": "registerModule", "params": null}
 *   응답(stdout): {"id": 1, "result": {...}}  또는  {"id": 1, "error": {code,message,…}}
 *   이벤트(stdout): {"event": "approval-request", "payload": {...}}
 *
 * 실행(개발·검증):
 *   node --import tsx apps/desktop/host/office-mcp-host.ts \
 *     --mcpilot-dir /abs/path/to/frozen/MCPilot0001 [--transport stdio|http]
 *
 * MCP 서버는 이 호스트가 child process로 띄운다. 호스트 자신은 WebView↔셸 IPC 외에 어떤
 * 리스너도 열지 않는다(제어 소켓은 자식 프로세스 전용, OS 임시 디렉터리의 소켓/파이프).
 */

import { createInterface } from 'node:readline';

import { HostError, OfficeMcpHost } from './host-core';
import type { HostLine, HostRequestLine, McpHostErrorEnvelope } from './protocol';

function argValue(argv: readonly string[], flag: string): string | null {
  const index = argv.indexOf(flag);
  if (index >= 0 && typeof argv[index + 1] === 'string') return argv[index + 1]!;
  const prefixed = argv.find((value) => value.startsWith(`${flag}=`));
  if (prefixed !== undefined) return prefixed.slice(flag.length + 1);
  return null;
}

const argv = process.argv.slice(2);
const mcpilotDir = argValue(argv, '--mcpilot-dir') ?? process.env['MCPILOT_DIR'] ?? '';
if (mcpilotDir === '') {
  process.stderr.write('[office-mcp-host] --mcpilot-dir (or MCPILOT_DIR) is required\n');
  process.exit(2);
}
const transportArg = argValue(argv, '--transport') ?? process.env['PKPILOT_MCP_TRANSPORT'] ?? 'stdio';
const transport = transportArg === 'http' ? 'http' : 'stdio';

const log = (message: string): void => {
  process.stderr.write(`[office-mcp-host] ${message}\n`);
};

const host = new OfficeMcpHost({ mcpilotDir, transport, log });

const writeLine = (line: HostLine): void => {
  try {
    process.stdout.write(`${JSON.stringify(line)}\n`);
  } catch (error) {
    log(`stdout write failed: ${error instanceof Error ? error.message : String(error)}`);
  }
};

host.onEvent((event) => writeLine({ event: event.type, payload: event }));

function errorEnvelope(error: unknown): McpHostErrorEnvelope {
  if (error instanceof HostError) return error.toEnvelope();
  return {
    code: 'HOST_ERROR',
    message: error instanceof Error ? error.message : String(error),
    recoverable: true,
    documentUnchanged: true,
  };
}

const rl = createInterface({ input: process.stdin, crlfDelay: Infinity });

rl.on('line', (line) => {
  const trimmed = line.trim();
  if (trimmed === '') return;
  let request: HostRequestLine;
  try {
    request = JSON.parse(trimmed) as HostRequestLine;
  } catch {
    writeLine({ id: 0, error: { code: 'INVALID_REQUEST', message: '요청이 JSON 이 아닙니다.' } });
    return;
  }
  if (typeof request.id !== 'number' && typeof request.id !== 'string') return;
  if (typeof request.method !== 'string' || request.method === '') {
    writeLine({ id: request.id, error: { code: 'INVALID_REQUEST', message: 'method 가 필요합니다.' } });
    return;
  }
  // 동시 요청을 허용한다 — 진행 중 connect 를 cancel 이 중단할 수 있어야 한다.
  void host.handle(request.method, request.params).then(
    (result) => writeLine({ id: request.id, result }),
    (error: unknown) => writeLine({ id: request.id, error: errorEnvelope(error) }),
  );
});

rl.on('close', () => {
  void host
    .shutdown()
    .catch(() => undefined)
    .finally(() => process.exit(0));
});

process.on('SIGTERM', () => {
  void host
    .shutdown()
    .catch(() => undefined)
    .finally(() => process.exit(0));
});
process.on('SIGINT', () => {
  void host
    .shutdown()
    .catch(() => undefined)
    .finally(() => process.exit(0));
});

log(`started transport=${transport} mcpilotDir=${mcpilotDir}`);
