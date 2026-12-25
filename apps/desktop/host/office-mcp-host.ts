/**
 * R2.0 P1-1 — 네이티브 호스트 sidecar CLI 진입점.
 *
 * 데스크톱(Tauri Rust: `apps/desktop/src-tauri/src/mcp_host.rs`)이 이 프로세스를 띄우고
 * stdio JSON-line RPC로 대화한다:
 *   요청(stdin):  {"id": 1, "method": "registerModule", "params": null}
 *   응답(stdout): {"id": 1, "result": {...}}  또는  {"id": 1, "error": {code,message,…}}
 *   이벤트(stdout): {"event": "approval-request", "payload": {...}}
 *
 * 실행(개발·소스 checkout):
 *   node --import tsx apps/desktop/host/office-mcp-host.ts \
 *     --mcpilot-dir /abs/path/to/frozen/MCPilot0001 [--transport stdio|http]
 *
 * 실행(설치된 독립 선택 모듈 번들 — `node cli/office-mcp-module.mjs install` 로 표준 경로에 설치):
 *   node <app_data_dir>/mcp-module/host/office-mcp-host.mjs --module-dir <app_data_dir>/mcp-module
 *   → 매니페스트·파일 해시·Node 버전·frozen SDK 호환 범위를 검사하고, 손상/누락이면
 *     모든 요청에 구조화된 설치 경계 오류 코드(+한국어 메시지)를 돌려준다(거짓 기동 없음).
 *
 * MCP 서버는 이 호스트가 child process로 띄운다. 호스트 자신은 WebView↔셸 IPC 외에 어떤
 * 리스너도 열지 않는다(제어 소켓은 자식 프로세스 전용, OS 임시 디렉터리의 소켓/파이프).
 */

import { createInterface } from 'node:readline';

import { HostError, OfficeMcpHost } from './host-core';
import { inspectModuleDir, type InstallBoundaryError } from './install-boundary';
import type { HostLine, HostRequestLine, McpHostErrorEnvelope } from './protocol';

function argValue(argv: readonly string[], flag: string): string | null {
  const index = argv.indexOf(flag);
  if (index >= 0 && typeof argv[index + 1] === 'string') return argv[index + 1]!;
  const prefixed = argv.find((value) => value.startsWith(`${flag}=`));
  if (prefixed !== undefined) return prefixed.slice(flag.length + 1);
  return null;
}

const log = (message: string): void => {
  process.stderr.write(`[office-mcp-host] ${message}\n`);
};

const writeLine = (line: HostLine): void => {
  try {
    process.stdout.write(`${JSON.stringify(line)}\n`);
  } catch (error) {
    log(`stdout write failed: ${error instanceof Error ? error.message : String(error)}`);
  }
};

function errorEnvelope(error: unknown): McpHostErrorEnvelope {
  if (error instanceof HostError) return error.toEnvelope();
  return {
    code: 'HOST_ERROR',
    message: error instanceof Error ? error.message : String(error),
    recoverable: true,
    documentUnchanged: true,
  };
}

/** 설치 경계 오류 모드 — 호스트를 기동하지 않고 모든 요청에 같은 구조화 오류를 돌려준다. */
function serveBoundaryError(error: InstallBoundaryError): void {
  const envelope: McpHostErrorEnvelope = { ...error };
  log(`install boundary error ${envelope.code}: ${envelope.message}`);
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
    if (request.method === 'shutdown') {
      writeLine({ id: request.id, result: { ok: true } });
      process.exit(0);
    }
    writeLine({ id: request.id, error: envelope });
  });
  rl.on('close', () => process.exit(0));
  process.on('SIGTERM', () => process.exit(0));
  process.on('SIGINT', () => process.exit(0));
}

function runHost(options: { readonly mcpilotDir: string; readonly moduleDir?: string; readonly bundled?: boolean }): void {
  const transportArg = argValue(process.argv.slice(2), '--transport') ?? process.env['PKPILOT_MCP_TRANSPORT'] ?? 'stdio';
  const transport = transportArg === 'http' ? 'http' : 'stdio';
  const host = new OfficeMcpHost({
    mcpilotDir: options.mcpilotDir,
    transport,
    ...(options.moduleDir === undefined ? {} : { moduleDir: options.moduleDir }),
    ...(options.bundled === true ? { bundled: true } : {}),
    log,
  });

  host.onEvent((event) => writeLine({ event: event.type, payload: event }));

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

  log(`started transport=${transport} mcpilotDir=${options.mcpilotDir}${options.bundled === true ? ' mode=bundle' : ' mode=source'}`);
}

const argv = process.argv.slice(2);
const moduleDirArg = argValue(argv, '--module-dir') ?? process.env['PKPILOT_MCP_MODULE_DIR'] ?? '';
const mcpilotDirArg = argValue(argv, '--mcpilot-dir') ?? process.env['MCPILOT_DIR'] ?? '';

if (moduleDirArg !== '') {
  // 설치된 독립 번들(선택 모듈) — 소스 checkout·tsx 없이 실행된다.
  const inspection = inspectModuleDir(moduleDirArg, {
    env: process.env,
    ...(mcpilotDirArg === '' ? {} : { frozenSdkDir: mcpilotDirArg }),
  });
  if (!inspection.ok) {
    serveBoundaryError(inspection.error);
  } else {
    runHost({
      mcpilotDir: inspection.info.frozenSdkDir,
      moduleDir: inspection.info.moduleDir,
      bundled: true,
    });
  }
} else if (mcpilotDirArg === '') {
  process.stderr.write('[office-mcp-host] --module-dir (or PKPILOT_MCP_MODULE_DIR) or --mcpilot-dir (or MCPILOT_DIR) is required\n');
  process.exit(2);
} else {
  // 개발/소스 checkout 모드(tsx로 TS 원본 실행).
  runHost({ mcpilotDir: mcpilotDirArg });
}
