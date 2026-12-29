import { randomUUID, timingSafeEqual } from 'node:crypto';
import { mkdirSync, realpathSync } from 'node:fs';
import http, { type IncomingMessage, type ServerResponse } from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import { createOfficeMcpModule } from './module.js';
import type {
  OfficeExecutionContext,
  OfficeLogger,
  OfficeMcpModule,
  OfficeToolDefinition,
} from './types.js';

const DEFAULT_PROTOCOL_VERSION = '2025-11-25';
const DEFAULT_HOST = '127.0.0.1';
const DEFAULT_PORT = 4212;
const DEFAULT_MAX_BODY_BYTES = 32 * 1024 * 1024;
const SERVICE_NAME = 'hd2-office-mcp';
const SERVICE_VERSION = '0.1.0';

export interface OfficeMcpHttpServerOptions {
  readonly host?: string;
  readonly port?: number;
  readonly workspaceRoot?: string;
  readonly workspaceId?: string;
  readonly authToken?: string;
  readonly maxBodyBytes?: number;
  readonly logger?: OfficeLogger;
}

export interface OfficeMcpHttpServer {
  readonly server: http.Server;
  readonly module: OfficeMcpModule;
  readonly workspaceRoot: string;
  readonly workspaceId: string;
  readonly host: string;
  readonly port: number;
  start(): Promise<{ host: string; port: number; url: string }>;
  close(): Promise<void>;
}

interface JsonRpcRequest {
  jsonrpc: string;
  id?: string | number | null;
  method: string;
  params?: Record<string, unknown>;
}

const noop = (): void => undefined;
const defaultLogger: OfficeLogger = {
  debug: noop,
  info: noop,
  warn: noop,
  error: noop,
};

function isPlainObject(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function sendJson(
  res: ServerResponse,
  statusCode: number,
  body: unknown,
  extraHeaders?: Record<string, string>,
): void {
  const payload = JSON.stringify(body);
  res.writeHead(statusCode, {
    'Content-Type': 'application/json; charset=utf-8',
    'Content-Length': String(Buffer.byteLength(payload)),
    ...extraHeaders,
  });
  res.end(payload);
}

function jsonRpcSuccess(
  res: ServerResponse,
  id: string | number | null,
  result: unknown,
  extraHeaders?: Record<string, string>,
): void {
  sendJson(res, 200, { jsonrpc: '2.0', id, result }, extraHeaders);
}

function jsonRpcError(
  res: ServerResponse,
  statusCode: number,
  id: string | number | null,
  code: number,
  message: string,
  data?: unknown,
): void {
  sendJson(res, statusCode, {
    jsonrpc: '2.0',
    id,
    error: { code, message, ...(data !== undefined ? { data } : {}) },
  });
}

function isAuthorized(req: IncomingMessage, expectedToken: string | undefined): boolean {
  if (!expectedToken) return true;
  const header = req.headers.authorization;
  if (typeof header !== 'string' || !header.startsWith('Bearer ')) {
    return false;
  }
  const actual = Buffer.from(header.slice('Bearer '.length), 'utf8');
  const expected = Buffer.from(expectedToken, 'utf8');
  if (actual.length !== expected.length) return false;
  return timingSafeEqual(actual, expected);
}

async function readJsonBody(req: IncomingMessage, maxBytes: number): Promise<unknown> {
  const chunks: Buffer[] = [];
  let totalBytes = 0;
  for await (const chunk of req) {
    const buf = typeof chunk === 'string' ? Buffer.from(chunk, 'utf8') : (chunk as Buffer);
    totalBytes += buf.length;
    if (totalBytes > maxBytes) {
      throw Object.assign(new Error(`Request body exceeds ${maxBytes} bytes`), { statusCode: 413 });
    }
    chunks.push(buf);
  }
  const text = Buffer.concat(chunks).toString('utf8');
  return JSON.parse(text);
}

function serializeTool(tool: OfficeToolDefinition): Record<string, unknown> {
  return {
    name: tool.name,
    ...(tool.title ? { title: tool.title } : {}),
    description: tool.description,
    inputSchema: tool.inputSchema,
    ...(tool.outputSchema ? { outputSchema: tool.outputSchema } : {}),
    ...(tool.annotations ? { annotations: tool.annotations } : {}),
  };
}

export function createOfficeMcpHttpServer(options: OfficeMcpHttpServerOptions = {}): OfficeMcpHttpServer {
  const host = options.host ?? process.env.OFFICE_MCP_HOST ?? DEFAULT_HOST;
  const port = options.port ?? (process.env.OFFICE_MCP_PORT ? Number(process.env.OFFICE_MCP_PORT) : DEFAULT_PORT);
  const workspaceRoot = path.resolve(
    options.workspaceRoot ??
      process.env.OFFICE_MCP_WORKSPACE_ROOT ??
      path.join(os.tmpdir(), 'hd2-office-mcp-workspace'),
  );
  const workspaceId = options.workspaceId ?? 'default';
  const authToken = options.authToken ?? (process.env.OFFICE_MCP_AUTH_TOKEN || undefined);
  const maxBodyBytes = options.maxBodyBytes ?? DEFAULT_MAX_BODY_BYTES;
  const logger = options.logger ?? defaultLogger;

  mkdirSync(workspaceRoot, { recursive: true });

  // Inside this trusted upstream HTTP server (behind Bearer auth + hd2-mcp router approval policy),
  // host approval returns true so hd2-mcp / MicroAgent remain the single approval gate.
  const officeModule = createOfficeMcpModule({
    workspaces: [{ id: workspaceId, root: workspaceRoot }],
    approval: async () => true,
  });

  const toolsByName = new Map<string, OfficeToolDefinition>(
    officeModule.tools.map((tool) => [tool.name, tool] as const),
  );
  const serializedTools = officeModule.tools.map(serializeTool);

  // Single-tenant shared session map so open documents persist across both
  // persistent MCP sessions and per-call initialize -> tools/call upstream clients.
  const sharedSession = new Map<string, unknown>();
  const moduleState = new Map<string, unknown>();
  const sessionId = randomUUID();

  const server = http.createServer(async (req, res) => {
    const urlPath = (req.url ?? '/').split('?')[0] ?? '/';
    const method = req.method ?? 'GET';

    if (urlPath === '/health') {
      if (method !== 'GET') {
        sendJson(res, 405, { error: 'Method Not Allowed' });
        return;
      }
      sendJson(res, 200, {
        ok: true,
        service: SERVICE_NAME,
        workspaceRoot,
        toolCount: officeModule.tools.length,
      });
      return;
    }

    if (urlPath !== '/mcp') {
      sendJson(res, 404, { error: 'Not Found' });
      return;
    }

    if (method !== 'POST') {
      sendJson(res, 405, { error: 'Method Not Allowed' });
      return;
    }

    if (!isAuthorized(req, authToken)) {
      sendJson(
        res,
        401,
        { error: 'Unauthorized' },
        { 'WWW-Authenticate': 'Bearer' },
      );
      return;
    }

    let body: unknown;
    try {
      body = await readJsonBody(req, maxBodyBytes);
    } catch (error) {
      const statusCode = (error as { statusCode?: number }).statusCode;
      if (statusCode === 413) {
        jsonRpcError(res, 413, null, -32600, 'Payload Too Large');
        return;
      }
      jsonRpcError(res, 400, null, -32700, 'Parse error');
      return;
    }

    if (!isPlainObject(body) || body.jsonrpc !== '2.0' || typeof body.method !== 'string') {
      jsonRpcError(res, 400, null, -32600, 'Invalid Request');
      return;
    }

    const rpc = body as unknown as JsonRpcRequest;
    const rpcId = rpc.id ?? null;
    const isNotification = rpc.id === undefined;
    const params = isPlainObject(rpc.params) ? rpc.params : {};

    switch (rpc.method) {
      case 'initialize': {
        const requestedVersion =
          typeof params.protocolVersion === 'string' && params.protocolVersion.length > 0
            ? params.protocolVersion
            : DEFAULT_PROTOCOL_VERSION;
        jsonRpcSuccess(
          res,
          rpcId,
          {
            protocolVersion: requestedVersion,
            capabilities: { tools: { listChanged: false } },
            serverInfo: { name: SERVICE_NAME, version: SERVICE_VERSION },
          },
          { 'Mcp-Session-Id': sessionId },
        );
        return;
      }

      case 'notifications/initialized': {
        res.writeHead(202);
        res.end();
        return;
      }

      case 'ping': {
        jsonRpcSuccess(res, rpcId, {});
        return;
      }

      case 'tools/list': {
        jsonRpcSuccess(res, rpcId, { tools: serializedTools });
        return;
      }

      case 'tools/call': {
        const toolName = params.name;
        if (typeof toolName !== 'string' || toolName.length === 0) {
          jsonRpcError(res, 200, rpcId, -32602, 'Invalid params: tool name is required');
          return;
        }
        const tool = toolsByName.get(toolName);
        if (!tool) {
          jsonRpcError(res, 200, rpcId, -32601, `Unknown tool: ${toolName}`);
          return;
        }
        const rawArgs = params.arguments;
        const args = rawArgs === undefined ? {} : isPlainObject(rawArgs) ? rawArgs : null;
        if (args === null) {
          jsonRpcError(res, 200, rpcId, -32602, 'Invalid params: arguments must be an object');
          return;
        }

        const abortController = new AbortController();
        req.on('close', () => {
          if (!res.writableEnded) {
            abortController.abort();
          }
        });

        const headerSessionId =
          typeof req.headers['mcp-session-id'] === 'string' ? req.headers['mcp-session-id'] : sessionId;
        const ctx: OfficeExecutionContext = {
          requestId: randomUUID(),
          jsonRpcId: rpcId,
          sessionId: headerSessionId,
          transport: 'http',
          protocolVersion: DEFAULT_PROTOCOL_VERSION,
          moduleId: officeModule.id,
          toolName: tool.name,
          signal: abortController.signal,
          deadlineEpochMs: Date.now() + 60_000,
          logger,
          state: moduleState,
          session: sharedSession,
        };

        const result = await tool.handler(args, ctx);
        jsonRpcSuccess(res, rpcId, {
          content: result.content ?? [],
          ...(result.structuredContent !== undefined ? { structuredContent: result.structuredContent } : {}),
          ...(result.isError !== undefined ? { isError: result.isError } : {}),
        });
        return;
      }

      default: {
        if (isNotification) {
          res.writeHead(202);
          res.end();
          return;
        }
        jsonRpcError(res, 200, rpcId, -32601, `Method not found: ${rpc.method}`);
      }
    }
  });

  let boundPort = port;

  return {
    server,
    module: officeModule,
    workspaceRoot,
    workspaceId,
    host,
    get port(): number {
      return boundPort;
    },
    start(): Promise<{ host: string; port: number; url: string }> {
      return new Promise((resolveStart, rejectStart) => {
        server.once('error', rejectStart);
        server.listen(port, host, () => {
          server.off('error', rejectStart);
          const addr = server.address();
          if (addr && typeof addr === 'object') {
            boundPort = addr.port;
          }
          resolveStart({
            host,
            port: boundPort,
            url: `http://${host}:${boundPort}/mcp`,
          });
        });
      });
    },
    close(): Promise<void> {
      return new Promise((resolveClose, rejectClose) => {
        server.close((err) => {
          if (err) rejectClose(err);
          else resolveClose();
        });
      });
    },
  };
}

function isMainModule(): boolean {
  if (typeof process === 'undefined' || !Array.isArray(process.argv) || typeof process.argv[1] !== 'string') {
    return false;
  }
  try {
    return realpathSync(fileURLToPath(import.meta.url)) === realpathSync(path.resolve(process.argv[1]));
  } catch {
    return false;
  }
}

if (isMainModule()) {
  const httpServer = createOfficeMcpHttpServer();
  const shutdown = async (): Promise<void> => {
    await httpServer.close();
    process.exit(0);
  };
  process.on('SIGINT', () => void shutdown());
  process.on('SIGTERM', () => void shutdown());

  httpServer
    .start()
    .then(({ url }) => {
      console.log(`[${SERVICE_NAME}] listening on ${url} (workspace=${httpServer.workspaceRoot}, tools=${httpServer.module.tools.length})`);
    })
    .catch((err) => {
      console.error(`[${SERVICE_NAME}] failed to start:`, err);
      process.exit(1);
    });
}
