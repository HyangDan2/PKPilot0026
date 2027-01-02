import { randomUUID, timingSafeEqual } from 'node:crypto';
import { mkdirSync, realpathSync } from 'node:fs';
import http, { type IncomingMessage, type ServerResponse } from 'node:http';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  ArtifactStore,
  MAX_ARTIFACT_UPLOAD_BYTES,
  type ArtifactKind,
  type ArtifactMetadata,
  type ArtifactOperation,
  type ArtifactRole,
  type ReadArtifactOptions,
} from './artifact-store.js';
import { normalizeThrownError, OfficeModuleError, officeErrorResult } from './errors.js';
import { createOfficeMcpModule } from './module.js';
import { buildOfficeToolManifests, type OfficeToolManifestEntry } from './registry.js';
import type {
  OfficeContentBlock,
  OfficeExecutionContext,
  OfficeLogger,
  OfficeMcpModule,
  OfficeToolDefinition,
  OfficeToolResult,
} from './types.js';

const DEFAULT_PROTOCOL_VERSION = '2025-11-25';
const DEFAULT_HOST = '127.0.0.1';
const DEFAULT_PORT = 4212;
const DEFAULT_MAX_BODY_BYTES = 45 * 1024 * 1024;
const SERVICE_NAME = 'hd2-office-mcp';
const SERVICE_VERSION = '0.1.0';
const OFFICE_SESSION_CTX_KEY = '__office_artifact_session__';
const requestArtifactSessions = new WeakMap<OfficeExecutionContext, string>();

const MIME_BY_KIND: Record<ArtifactKind, string> = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
};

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
  readonly artifactStore: ArtifactStore;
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

async function readRawBody(req: IncomingMessage, maxBytes: number): Promise<Uint8Array> {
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
  return new Uint8Array(Buffer.concat(chunks, totalBytes));
}

function extractSessionHeader(req: IncomingMessage): string | undefined {
  const primary = req.headers['x-mcp-session'];
  if (typeof primary === 'string' && primary.trim().length > 0) {
    return primary.trim();
  }
  const legacy = req.headers['x-office-session'];
  if (typeof legacy === 'string' && legacy.trim().length > 0) {
    return legacy.trim();
  }
  return undefined;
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

function resolveArtifactSessionId(
  args: Record<string, unknown>,
  ctx: OfficeExecutionContext,
): string {
  const reqSession = requestArtifactSessions.get(ctx);
  if (reqSession && reqSession.length > 0) {
    return reqSession;
  }
  const headerSession = ctx.session.get(OFFICE_SESSION_CTX_KEY);
  if (typeof headerSession === 'string' && headerSession.trim().length > 0) {
    return headerSession.trim();
  }
  if (typeof args.sessionId === 'string' && args.sessionId.trim().length > 0) {
    return args.sessionId.trim();
  }
  throw new OfficeModuleError('INVALID_REQUEST', 'Session header X-MCP-Session is required');
}

function okToolResult(data: Record<string, unknown>): OfficeToolResult {
  return {
    content: [{ type: 'text', text: JSON.stringify(data) }],
    structuredContent: data,
  };
}

function okArtifactMutationResult(data: Record<string, unknown>): OfficeToolResult {
  const content: OfficeContentBlock[] = [{ type: 'text', text: JSON.stringify(data) }];
  const artifact = data.artifact as ArtifactMetadata | undefined;
  if (artifact && typeof artifact.artifactId === 'string' && typeof artifact.name === 'string') {
    content.push({
      type: 'resource_link',
      uri: `mcp-file:///${encodeURIComponent(artifact.artifactId)}`,
      name: artifact.name,
      mimeType: MIME_BY_KIND[artifact.kind] ?? 'application/octet-stream',
      size: artifact.sizeBytes,
    });
  }
  return {
    content,
    structuredContent: data,
  };
}

function buildArtifactMcpTools(artifactStore: ArtifactStore): OfficeToolDefinition[] {
  const manifestsByFunctionId = new Map<string, OfficeToolManifestEntry>();
  for (const entry of buildOfficeToolManifests()) {
    if (entry.functionId) {
      manifestsByFunctionId.set(entry.functionId, entry);
    }
  }

  return [
    {
      name: 'office_artifact_list',
      title: 'List Session Artifacts',
      description: 'List uploaded and generated Office artifacts in the current session (metadata only, no raw bytes).',
      inputSchema: {
        type: 'object',
        additionalProperties: false,
        properties: {
          sessionId: {
            type: 'string',
            description: 'Optional session ID (defaults to X-Office-Session header or "default").',
          },
        },
      },
      annotations: {
        title: 'List Session Artifacts',
        readOnlyHint: true,
        destructiveHint: false,
        idempotentHint: true,
        openWorldHint: false,
      },
      handler: (input, ctx) => {
        const sid = resolveArtifactSessionId(input, ctx);
        const artifacts = artifactStore.list(sid);
        return okToolResult({ sessionId: sid, count: artifacts.length, artifacts });
      },
    },
    {
      name: 'office_artifact_read',
      title: 'Read Session Artifact',
      description:
        'Fast native OOXML reader for XLSX, DOCX, and PPTX artifacts. Use mode="summary" (default) for compact structural overview, KPIs, and aggregates, mode="content" for range/find/paginated content, or groupBy for XLSX pivot aggregation by column.',
      inputSchema: {
        type: 'object',
        additionalProperties: false,
        required: ['artifactId'],
        properties: {
          sessionId: { type: 'string' },
          artifactId: { type: 'string', minLength: 1 },
          mode: { type: 'string', enum: ['summary', 'content'], default: 'summary' },
          sheet: { type: 'string', description: 'XLSX sheet name for mode="content" or groupBy.' },
          range: { type: 'string', description: 'XLSX A1 range (e.g. "A1:J50") for mode="content".' },
          find: { type: 'string', description: 'Case-insensitive substring search.' },
          offset: { type: 'integer', minimum: 0, description: 'Zero-based row/paragraph/slide offset.' },
          limit: { type: 'integer', minimum: 1, maximum: 500, description: 'Max items to return.' },
          slideIndex: { type: 'integer', minimum: 1, description: '1-based PPTX slide index.' },
          groupBy: {
            type: 'string',
            description:
              'XLSX column header name or column letter to group rows by (computes exact per-group sums/averages while excluding subtotal/total rows).',
          },
        },
      },
      annotations: {
        title: 'Read Session Artifact',
        readOnlyHint: true,
        destructiveHint: false,
        idempotentHint: true,
        openWorldHint: false,
      },
      handler: (input, ctx) => {
        const sid = resolveArtifactSessionId(input, ctx);
        const artifactId = String(input.artifactId ?? '');
        const options: ReadArtifactOptions = {
          ...(input.mode === 'summary' || input.mode === 'content' ? { mode: input.mode } : {}),
          ...(typeof input.sheet === 'string' ? { sheet: input.sheet } : {}),
          ...(typeof input.range === 'string' ? { range: input.range } : {}),
          ...(typeof input.find === 'string' ? { find: input.find } : {}),
          ...(typeof input.offset === 'number' ? { offset: input.offset } : {}),
          ...(typeof input.limit === 'number' ? { limit: input.limit } : {}),
          ...(typeof input.slideIndex === 'number' ? { slideIndex: input.slideIndex } : {}),
          ...(typeof input.groupBy === 'string' ? { groupBy: input.groupBy } : {}),
        };
        const result = artifactStore.readArtifact(sid, artifactId, options);
        return okToolResult(result);
      },
    },
    {
      name: 'office_artifact_create',
      title: 'Create Session Artifact',
      description:
        'Create a new DOCX, XLSX, or PPTX artifact in one call from structured content and optional engine ops, stored in the session artifact pool. ' +
        'For PPTX use content.slides[{title?, headline?, subtitle?, summary?, chart?:{type,title?,labels,series}, conclusion?, bullets?, blocks?:[{heading?,text}], table?:{headers,rows}}]. ' +
        'For XLSX use content.sheets[{name, headers?, rows}]. ' +
        'For DOCX use content.{title?, headline?, subtitle?, summary?, chart?:{type,title?,labels,series}, conclusion?, sections?:[{heading,body}], paragraphs?:[string], tables?:[{headers,rows}]}.',
      inputSchema: {
        type: 'object',
        additionalProperties: false,
        required: ['format', 'filename'],
        properties: {
          sessionId: { type: 'string' },
          format: { type: 'string', enum: ['docx', 'xlsx', 'pptx'] },
          filename: { type: 'string', minLength: 1 },
          role: { type: 'string', enum: ['output', 'target'], default: 'output' },
          title: { type: 'string' },
          content: {
            type: 'object',
            description:
              'Format-specific structured content: slides (pptx), sheets (xlsx), or executive/standard fields (docx: headline, subtitle, summary, chart, conclusion, sections, paragraphs, tables).',
            properties: {
              title: { type: 'string', description: 'DOCX document title' },
              headline: { type: 'string', description: 'DOCX executive 1-page headline banner text' },
              subtitle: { type: 'string', description: 'DOCX executive 1-page subtitle' },
              summary: {
                type: 'array',
                description: 'DOCX executive summary bullet points',
                items: { type: 'string' },
              },
              conclusion: { type: 'string', description: 'DOCX executive conclusion callout banner text' },
              chart: {
                type: 'object',
                description: 'DOCX embedded chart specification (renders crisp PNG chart + data table)',
                required: ['type', 'labels', 'series'],
                properties: {
                  type: { type: 'string', enum: ['bar', 'col', 'line', 'pie'] },
                  title: { type: 'string' },
                  unit: {
                    type: 'string',
                    description:
                      'Measurement unit for chart values (e.g., "원", "천원", "억원", "%", "건"). Always set when source values have a unit.',
                  },
                  labels: { type: 'array', items: { type: 'string' } },
                  series: {
                    type: 'array',
                    items: {
                      type: 'object',
                      required: ['name', 'values'],
                      properties: {
                        name: { type: 'string' },
                        values: { type: 'array', items: { type: 'number' } },
                      },
                    },
                  },
                },
              },
              slides: {
                type: 'array',
                description: 'PPTX slides (use 1 item for a 1-page executive summary with optional chart)',
                items: {
                  type: 'object',
                  properties: {
                    title: { type: 'string' },
                    headline: { type: 'string', description: 'Executive 1-page header title' },
                    subtitle: { type: 'string' },
                    summary: {
                      type: 'array',
                      description: 'Executive summary bullet points for left summary card',
                      items: { type: 'string' },
                    },
                    conclusion: {
                      type: 'string',
                      description: 'Bottom conclusion callout banner text',
                    },
                    chart: {
                      type: 'object',
                      description: 'Native OOXML chart specification for right column',
                      required: ['type', 'labels', 'series'],
                      properties: {
                        type: { type: 'string', enum: ['bar', 'col', 'line', 'pie'] },
                        title: { type: 'string' },
                        unit: {
                          type: 'string',
                          description:
                            'Measurement unit for chart values (e.g., "원", "천원", "억원", "%", "건"). Always set when source values have a unit.',
                        },
                        labels: { type: 'array', items: { type: 'string' } },
                        series: {
                          type: 'array',
                          items: {
                            type: 'object',
                            required: ['name', 'values'],
                            properties: {
                              name: { type: 'string' },
                              values: { type: 'array', items: { type: 'number' } },
                            },
                          },
                        },
                      },
                    },
                    bullets: { type: 'array', items: { type: 'string' } },
                    blocks: {
                      type: 'array',
                      items: {
                        type: 'object',
                        required: ['text'],
                        properties: {
                          heading: { type: 'string' },
                          text: { type: 'string' },
                        },
                      },
                    },
                    table: {
                      type: 'object',
                      required: ['headers', 'rows'],
                      properties: {
                        headers: { type: 'array', items: { type: 'string' } },
                        rows: {
                          type: 'array',
                          items: { type: 'array', items: { type: 'string' } },
                        },
                      },
                    },
                    notes: { type: 'string' },
                  },
                },
              },
              sheets: {
                type: 'array',
                description: 'XLSX worksheets',
                items: {
                  type: 'object',
                  required: ['name'],
                  properties: {
                    name: { type: 'string' },
                    headers: { type: 'array', items: { type: 'string' } },
                    rows: {
                      type: 'array',
                      items: {
                        type: 'array',
                        items: { description: 'Cell value (string, number, boolean, or null)' },
                      },
                    },
                  },
                },
              },
              sections: {
                type: 'array',
                description: 'DOCX titled sections',
                items: {
                  type: 'object',
                  required: ['heading', 'body'],
                  properties: {
                    heading: { type: 'string' },
                    body: { type: 'string' },
                  },
                },
              },
              paragraphs: {
                type: 'array',
                description: 'DOCX body paragraphs',
                items: { type: 'string' },
              },
              tables: {
                type: 'array',
                description: 'DOCX tables',
                items: {
                  type: 'object',
                  required: ['headers', 'rows'],
                  properties: {
                    headers: { type: 'array', items: { type: 'string' } },
                    rows: {
                      type: 'array',
                      items: { type: 'array', items: { type: 'string' } },
                    },
                  },
                },
              },
            },
          },
          ops: {
            type: 'array',
            items: {
              type: 'object',
              required: ['functionId', 'request'],
              properties: {
                functionId: { type: 'string' },
                request: { type: 'object', additionalProperties: true },
              },
            },
          },
        },
      },
      annotations: {
        title: 'Create Session Artifact',
        readOnlyHint: false,
        destructiveHint: false,
        idempotentHint: false,
        openWorldHint: false,
      },
      handler: async (input, ctx) => {
        const sid = resolveArtifactSessionId(input, ctx);
        const result = await artifactStore.createArtifact({
          sessionId: sid,
          format: input.format as ArtifactKind,
          filename: String(input.filename ?? ''),
          ...(input.role === 'output' || input.role === 'target' ? { role: input.role } : {}),
          ...(typeof input.title === 'string' ? { title: input.title } : {}),
          ...(isPlainObject(input.content) ? { content: input.content } : {}),
          ...(Array.isArray(input.ops) ? { ops: input.ops as ArtifactOperation[] } : {}),
        });
        return okArtifactMutationResult(result);
      },
    },
    {
      name: 'office_artifact_applyChanges',
      title: 'Apply Changes to Artifact',
      description:
        'Apply one or more @pkpilot0026 engine operations to an existing session artifact with optional optimistic revision locking.',
      inputSchema: {
        type: 'object',
        additionalProperties: false,
        required: ['artifactId', 'ops'],
        properties: {
          sessionId: { type: 'string' },
          artifactId: { type: 'string', minLength: 1 },
          expectedRevision: { type: 'integer', minimum: 1 },
          ops: {
            type: 'array',
            minItems: 1,
            items: {
              type: 'object',
              required: ['functionId', 'request'],
              properties: {
                functionId: { type: 'string' },
                request: { type: 'object', additionalProperties: true },
              },
            },
          },
        },
      },
      annotations: {
        title: 'Apply Changes to Artifact',
        readOnlyHint: false,
        destructiveHint: true,
        idempotentHint: false,
        openWorldHint: false,
      },
      handler: async (input, ctx) => {
        const sid = resolveArtifactSessionId(input, ctx);
        const result = await artifactStore.applyArtifactChanges({
          sessionId: sid,
          artifactId: String(input.artifactId ?? ''),
          ...(typeof input.expectedRevision === 'number' ? { expectedRevision: input.expectedRevision } : {}),
          ops: (Array.isArray(input.ops) ? input.ops : []) as ArtifactOperation[],
        });
        return okArtifactMutationResult(result);
      },
    },
    {
      name: 'office_artifact_copyMedia',
      title: 'Copy Media Between Artifacts',
      description:
        'Copy a raster image media part from a source artifact into a target artifact (inserting or replacing the image).',
      inputSchema: {
        type: 'object',
        additionalProperties: false,
        required: ['sourceArtifactId', 'targetArtifactId'],
        properties: {
          sessionId: { type: 'string' },
          sourceArtifactId: { type: 'string', minLength: 1 },
          targetArtifactId: { type: 'string', minLength: 1 },
          sourcePartName: { type: 'string' },
          targetHint: { type: 'object', additionalProperties: true },
        },
      },
      annotations: {
        title: 'Copy Media Between Artifacts',
        readOnlyHint: false,
        destructiveHint: false,
        idempotentHint: false,
        openWorldHint: false,
      },
      handler: async (input, ctx) => {
        const sid = resolveArtifactSessionId(input, ctx);
        const result = await artifactStore.copyArtifactMedia({
          sessionId: sid,
          sourceArtifactId: String(input.sourceArtifactId ?? ''),
          targetArtifactId: String(input.targetArtifactId ?? ''),
          ...(typeof input.sourcePartName === 'string' ? { sourcePartName: input.sourcePartName } : {}),
          ...(isPlainObject(input.targetHint) ? { targetHint: input.targetHint } : {}),
        });
        return okArtifactMutationResult(result);
      },
    },
    {
      name: 'office_function_describe',
      title: 'Describe Office Engine Function',
      description:
        'Inspect the input/output schema and metadata of an @pkpilot0026 engine functionId (or pass "list" to list all available functionIds).',
      inputSchema: {
        type: 'object',
        additionalProperties: false,
        required: ['functionId'],
        properties: {
          functionId: {
            type: 'string',
            minLength: 1,
            description: 'Engine functionId (e.g. "pptx.text.set", "xlsx.range.write") or "list".',
          },
        },
      },
      annotations: {
        title: 'Describe Office Engine Function',
        readOnlyHint: true,
        destructiveHint: false,
        idempotentHint: true,
        openWorldHint: false,
      },
      handler: (input) => {
        const fnId = String(input.functionId ?? '').trim();
        if (fnId === 'list') {
          const functionIds = [...manifestsByFunctionId.keys()].sort();
          return okToolResult({ count: functionIds.length, functionIds });
        }
        const entry = manifestsByFunctionId.get(fnId);
        if (!entry) {
          const suggestions = [...manifestsByFunctionId.keys()]
            .filter((k) => k.toLowerCase().includes(fnId.toLowerCase()))
            .slice(0, 15);
          throw new OfficeModuleError(
            'INVALID_REQUEST',
            `Unknown engine functionId "${fnId}"`,
            { details: { suggestions } },
          );
        }
        return okToolResult({
          functionId: entry.functionId,
          toolName: entry.name,
          format: entry.format,
          title: entry.title,
          description: entry.description,
          effect: entry.effect,
          readOnly: entry.readOnly,
          destructive: entry.destructive,
          inputSchema: entry.inputSchema,
          outputSchema: entry.outputSchema,
        });
      },
    },
  ];
}

function sendRestError(res: ServerResponse, err: unknown): void {
  if (err instanceof OfficeModuleError) {
    const status =
      err.code === 'DOCUMENT_NOT_FOUND'
        ? 404
        : err.code === 'STALE_REVISION'
          ? 409
          : err.code === 'INVALID_REQUEST'
            ? 400
            : 500;
    sendJson(res, status, { error: err.message, code: err.code, ...(err.details ? { details: err.details } : {}) });
    return;
  }
  const normalized = normalizeThrownError(err);
  sendJson(res, 500, { error: normalized.message, code: normalized.code });
}

function safeContentDisposition(filename: string): string {
  const asciiFallback = filename.replace(/[^\x20-\x7E]/g, '_').replace(/["\\]/g, '_');
  const encoded = encodeURIComponent(filename);
  return `attachment; filename="${asciiFallback}"; filename*=UTF-8''${encoded}`;
}

async function handleFilesRoute(
  req: IncomingMessage,
  res: ServerResponse,
  urlPath: string,
  rawUrl: string,
  method: string,
  artifactStore: ArtifactStore,
  authToken: string | undefined,
  maxFileBytes: number,
): Promise<boolean> {
  if (urlPath !== '/files' && !urlPath.startsWith('/files/')) return false;

  if (!isAuthorized(req, authToken)) {
    sendJson(res, 401, { error: 'Unauthorized', code: 'UNAUTHORIZED' }, { 'WWW-Authenticate': 'Bearer' });
    return true;
  }

  const sessionId = extractSessionHeader(req);
  if (!sessionId) {
    sendJson(res, 400, { error: 'Session header X-MCP-Session is required', code: 'INVALID_REQUEST' });
    return true;
  }

  try {
    if (urlPath === '/files' && method === 'POST') {
      const parsedUrl = new URL(rawUrl, 'http://127.0.0.1');
      const name = parsedUrl.searchParams.get('name')?.trim() ?? '';
      if (!name) {
        sendJson(res, 400, { error: 'Query parameter "name" is required', code: 'INVALID_REQUEST' });
        return true;
      }

      const rawLength = req.headers['content-length'];
      if (typeof rawLength === 'string') {
        const declared = Number(rawLength);
        if (Number.isFinite(declared) && declared > maxFileBytes) {
          req.resume();
          sendJson(res, 413, { error: `File exceeds ${maxFileBytes} bytes`, code: 'PAYLOAD_TOO_LARGE' });
          return true;
        }
      }

      let bytes: Uint8Array;
      try {
        bytes = await readRawBody(req, maxFileBytes);
      } catch (err) {
        const statusCode = (err as { statusCode?: number }).statusCode;
        sendJson(res, statusCode === 413 ? 413 : 400, {
          error: err instanceof Error ? err.message : 'Invalid file body',
          code: statusCode === 413 ? 'PAYLOAD_TOO_LARGE' : 'INVALID_REQUEST',
        });
        return true;
      }

      const artifact = artifactStore.upload(sessionId, name, bytes, 'source');
      sendJson(res, 201, {
        fileId: artifact.artifactId,
        name: artifact.name,
        mimeType: MIME_BY_KIND[artifact.kind],
        sizeBytes: artifact.sizeBytes,
      });
      return true;
    }

    if (urlPath.startsWith('/files/') && method === 'GET') {
      const fileId = decodeURIComponent(urlPath.slice('/files/'.length));
      if (!fileId || fileId.includes('/')) {
        sendJson(res, 404, { error: 'File not found', code: 'FILE_NOT_FOUND' });
        return true;
      }
      let record;
      try {
        record = artifactStore.get(sessionId, fileId);
      } catch (err) {
        if (err instanceof OfficeModuleError && err.code === 'DOCUMENT_NOT_FOUND') {
          sendJson(res, 404, { error: err.message, code: 'FILE_NOT_FOUND' });
          return true;
        }
        throw err;
      }
      const buf = Buffer.from(record.bytes);
      res.writeHead(200, {
        'Content-Type': MIME_BY_KIND[record.kind],
        'Content-Length': String(buf.length),
        'Content-Disposition': safeContentDisposition(record.name),
        'X-Artifact-Revision': String(record.revision),
      });
      res.end(buf);
      return true;
    }

    sendJson(res, 405, { error: 'Method Not Allowed' });
    return true;
  } catch (err) {
    sendRestError(res, err);
    return true;
  }
}

async function handleArtifactRestRoute(
  req: IncomingMessage,
  res: ServerResponse,
  urlPath: string,
  method: string,
  artifactStore: ArtifactStore,
  authToken: string | undefined,
  maxBodyBytes: number,
): Promise<boolean> {
  const prefix = '/artifacts/sessions/';
  if (!urlPath.startsWith(prefix)) return false;

  if (!isAuthorized(req, authToken)) {
    sendJson(res, 401, { error: 'Unauthorized', code: 'UNAUTHORIZED' }, { 'WWW-Authenticate': 'Bearer' });
    return true;
  }

  const rest = urlPath.slice(prefix.length);
  const segments = rest.split('/').filter((s) => s.length > 0);
  if (segments.length === 0) {
    sendJson(res, 404, { error: 'Not Found' });
    return true;
  }

  const sessionId = decodeURIComponent(segments[0]!);

  try {
    // GET /artifacts/sessions/:sessionId
    if (segments.length === 1 && method === 'GET') {
      const artifacts = artifactStore.list(sessionId);
      sendJson(res, 200, { sessionId, artifacts });
      return true;
    }

    // POST /artifacts/sessions/:sessionId/upload
    if (segments.length === 2 && segments[1] === 'upload' && method === 'POST') {
      let body: unknown;
      try {
        body = await readJsonBody(req, maxBodyBytes);
      } catch (err) {
        const statusCode = (err as { statusCode?: number }).statusCode;
        sendJson(res, statusCode === 413 ? 413 : 400, {
          error: err instanceof Error ? err.message : 'Invalid JSON body',
        });
        return true;
      }

      if (!isPlainObject(body) || typeof body.name !== 'string' || typeof body.contentBase64 !== 'string') {
        sendJson(res, 400, { error: 'Request body must include string "name" and "contentBase64"' });
        return true;
      }

      const bytes = new Uint8Array(Buffer.from(body.contentBase64, 'base64'));
      if (bytes.length > MAX_ARTIFACT_UPLOAD_BYTES) {
        sendJson(res, 413, { error: `Decoded artifact exceeds ${MAX_ARTIFACT_UPLOAD_BYTES} bytes` });
        return true;
      }
      const role = (body.role as ArtifactRole | undefined) ?? 'source';
      const artifact = artifactStore.upload(sessionId, body.name, bytes, role);
      sendJson(res, 201, { artifact });
      return true;
    }

    // Routes with :artifactId
    if (segments.length === 2) {
      const artifactId = decodeURIComponent(segments[1]!);

      // PATCH /artifacts/sessions/:sessionId/:artifactId
      if (method === 'PATCH') {
        let body: unknown;
        try {
          body = await readJsonBody(req, 64 * 1024);
        } catch {
          sendJson(res, 400, { error: 'Invalid JSON body' });
          return true;
        }
        if (!isPlainObject(body) || typeof body.role !== 'string') {
          sendJson(res, 400, { error: 'Request body must include string "role"' });
          return true;
        }
        const artifact = artifactStore.setRole(sessionId, artifactId, body.role as ArtifactRole);
        sendJson(res, 200, { artifact });
        return true;
      }

      // DELETE /artifacts/sessions/:sessionId/:artifactId
      if (method === 'DELETE') {
        artifactStore.remove(sessionId, artifactId);
        sendJson(res, 200, { ok: true });
        return true;
      }
    }

    // GET /artifacts/sessions/:sessionId/:artifactId/download
    if (segments.length === 3 && segments[2] === 'download' && method === 'GET') {
      const artifactId = decodeURIComponent(segments[1]!);
      const record = artifactStore.get(sessionId, artifactId);
      const buf = Buffer.from(record.bytes);
      res.writeHead(200, {
        'Content-Type': MIME_BY_KIND[record.kind],
        'Content-Length': String(buf.length),
        'Content-Disposition': safeContentDisposition(record.name),
        'X-Artifact-Revision': String(record.revision),
      });
      res.end(buf);
      return true;
    }

    sendJson(res, 404, { error: 'Not Found' });
    return true;
  } catch (err) {
    sendRestError(res, err);
    return true;
  }
}

export function createOfficeMcpHttpServer(options: OfficeMcpHttpServerOptions = {}): OfficeMcpHttpServer {
  const host = options.host ?? process.env.OFFICE_MCP_HOST ?? DEFAULT_HOST;
  const rawPort = process.env.OFFICE_MCP_PORT ?? process.env.MCP_HTTP_PORT;
  const port = options.port ?? (rawPort ? Number(rawPort) : DEFAULT_PORT);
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

  const artifactStore = new ArtifactStore();
  const artifactTools = buildArtifactMcpTools(artifactStore);
  const allTools: readonly OfficeToolDefinition[] = [...officeModule.tools, ...artifactTools];
  const exposedModule: OfficeMcpModule = {
    ...officeModule,
    tools: allTools,
  };

  const toolsByName = new Map<string, OfficeToolDefinition>(
    allTools.map((tool) => [tool.name, tool] as const),
  );
  const serializedTools = allTools.map(serializeTool);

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
        toolCount: allTools.length,
      });
      return;
    }

    if (await handleFilesRoute(req, res, urlPath, req.url ?? '/', method, artifactStore, authToken, Math.min(maxBodyBytes, MAX_ARTIFACT_UPLOAD_BYTES))) {
      return;
    }

    if (await handleArtifactRestRoute(req, res, urlPath, method, artifactStore, authToken, maxBodyBytes)) {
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
            capabilities: {
              tools: { listChanged: false },
              experimental: { 'hd2lab.mcpilot/files': { enabled: true } },
            },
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
        const artifactSession = extractSessionHeader(req);

        const ctx: OfficeExecutionContext = {
          requestId: randomUUID(),
          jsonRpcId: rpcId,
          sessionId: headerSessionId,
          transport: 'http',
          protocolVersion: DEFAULT_PROTOCOL_VERSION,
          moduleId: exposedModule.id,
          toolName: tool.name,
          signal: abortController.signal,
          deadlineEpochMs: Date.now() + 60_000,
          logger,
          state: moduleState,
          session: sharedSession,
        };
        if (artifactSession) {
          requestArtifactSessions.set(ctx, artifactSession);
        }

        let result: OfficeToolResult;
        try {
          result = await tool.handler(args, ctx);
        } catch (err) {
          const normalized = normalizeThrownError(err);
          result = officeErrorResult(normalized.code, normalized.message, normalized.details);
        }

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
    module: exposedModule,
    artifactStore,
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
      artifactStore.dispose();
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
