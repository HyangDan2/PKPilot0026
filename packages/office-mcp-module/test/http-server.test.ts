import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

import { afterEach, describe, expect, it } from 'vitest';

import { createOfficeMcpHttpServer, type OfficeMcpHttpServer } from '@pkpilot0026/office-mcp-module';

interface JsonRpcResponse {
  jsonrpc: '2.0';
  id?: string | number | null;
  result?: Record<string, unknown>;
  error?: { code: number; message: string; data?: unknown };
}

const cleanups: Array<() => Promise<void>> = [];

afterEach(async () => {
  while (cleanups.length > 0) {
    const fn = cleanups.pop()!;
    await fn();
  }
});

async function startTestServer(options: { authToken?: string } = {}): Promise<{
  server: OfficeMcpHttpServer;
  baseUrl: string;
  mcpUrl: string;
  workspaceRoot: string;
}> {
  const workspaceRoot = await mkdtemp(join(tmpdir(), 'hd2-office-http-test-'));
  const server = createOfficeMcpHttpServer({
    host: '127.0.0.1',
    port: 0,
    workspaceRoot,
    workspaceId: 'default',
    ...(options.authToken ? { authToken: options.authToken } : {}),
  });
  const started = await server.start();
  cleanups.push(async () => {
    await server.close();
    await rm(workspaceRoot, { recursive: true, force: true });
  });
  return {
    server,
    baseUrl: `http://${started.host}:${started.port}`,
    mcpUrl: started.url,
    workspaceRoot,
  };
}

async function postRpc(
  mcpUrl: string,
  body: Record<string, unknown>,
  headers: Record<string, string> = {},
): Promise<{ status: number; headers: Headers; json: JsonRpcResponse | null }> {
  const res = await fetch(mcpUrl, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Accept: 'application/json, text/event-stream',
      ...headers,
    },
    body: JSON.stringify(body),
  });
  const text = await res.text();
  const json = text.length > 0 ? (JSON.parse(text) as JsonRpcResponse) : null;
  return { status: res.status, headers: res.headers, json };
}

describe('office-mcp-module Streamable HTTP server', () => {
  it('GET /health returns 200 with service, workspaceRoot, and toolCount', async () => {
    const { baseUrl, workspaceRoot, server } = await startTestServer();
    const res = await fetch(`${baseUrl}/health`);
    expect(res.status).toBe(200);
    const data = (await res.json()) as Record<string, unknown>;
    expect(data).toEqual({
      ok: true,
      service: 'hd2-office-mcp',
      workspaceRoot,
      toolCount: server.module.tools.length,
    });
    expect(data.toolCount).toBe(server.module.tools.length);
    expect(Number(data.toolCount)).toBeGreaterThan(0);
  });

  it('enforces Bearer token auth on POST /mcp when authToken is configured', async () => {
    const token = 'secret-office-token';
    const { mcpUrl } = await startTestServer({ authToken: token });

    // Missing Authorization header -> 401
    const missing = await postRpc(mcpUrl, { jsonrpc: '2.0', id: 1, method: 'ping', params: {} });
    expect(missing.status).toBe(401);

    // Wrong Authorization header -> 401
    const wrong = await postRpc(
      mcpUrl,
      { jsonrpc: '2.0', id: 2, method: 'ping', params: {} },
      { Authorization: 'Bearer wrong-token' },
    );
    expect(wrong.status).toBe(401);

    // Valid Authorization header -> 200
    const valid = await postRpc(
      mcpUrl,
      { jsonrpc: '2.0', id: 3, method: 'ping', params: {} },
      { Authorization: `Bearer ${token}` },
    );
    expect(valid.status).toBe(200);
    expect(valid.json).toEqual({ jsonrpc: '2.0', id: 3, result: {} });
  });

  it('handles initialize, notifications/initialized, and tools/list with office_document_create, docx_, xlsx_, and pptx_ tools', async () => {
    const { mcpUrl, server } = await startTestServer();

    const init = await postRpc(mcpUrl, {
      jsonrpc: '2.0',
      id: 1,
      method: 'initialize',
      params: {
        protocolVersion: '2025-11-25',
        capabilities: {},
        clientInfo: { name: 'mcpilot-router', version: '0.2.0-alpha' },
      },
    });
    expect(init.status).toBe(200);
    expect(init.json?.result).toEqual({
      protocolVersion: '2025-11-25',
      capabilities: {
        tools: { listChanged: false },
        experimental: { 'hd2lab.mcpilot/files': { enabled: true } },
      },
      serverInfo: { name: 'hd2-office-mcp', version: '0.1.0' },
    });
    const sessionId = init.headers.get('mcp-session-id');
    expect(sessionId).toBeTruthy();

    const initialized = await postRpc(
      mcpUrl,
      { jsonrpc: '2.0', method: 'notifications/initialized', params: {} },
      { 'Mcp-Session-Id': sessionId! },
    );
    expect(initialized.status).toBe(202);

    const list = await postRpc(
      mcpUrl,
      { jsonrpc: '2.0', id: 2, method: 'tools/list', params: {} },
      { 'Mcp-Session-Id': sessionId! },
    );
    expect(list.status).toBe(200);
    const tools = (list.json?.result?.tools ?? []) as Array<{
      name: string;
      description: string;
      inputSchema: Record<string, unknown>;
      annotations?: Record<string, unknown>;
    }>;
    expect(tools.length).toBe(server.module.tools.length);
    expect(tools.length).toBeGreaterThan(0);

    const names = tools.map((t) => t.name);
    expect(names).toContain('office_document_create');
    expect(names.some((n) => n.startsWith('docx_'))).toBe(true);
    expect(names.some((n) => n.startsWith('xlsx_'))).toBe(true);
    expect(names.some((n) => n.startsWith('pptx_'))).toBe(true);

    const createTool = tools.find((t) => t.name === 'office_document_create');
    expect(createTool?.description).toBeTruthy();
    expect(createTool?.inputSchema).toBeTruthy();
    expect(createTool?.annotations?.readOnlyHint).toBe(false);
  });

  it('executes tools/call lifecycle: office_document_create (docx/xlsx/pptx) -> office_document_list -> office_document_close', async () => {
    const { mcpUrl } = await startTestServer();

    const docs = [
      { format: 'docx', path: 'sample.docx', documentId: 'doc-docx', spec: { title: 'Docx Test' } },
      { format: 'xlsx', path: 'sample.xlsx', documentId: 'doc-xlsx', spec: { sheets: [{ name: 'Sheet1', rows: [['A', 1]] }] } },
      { format: 'pptx', path: 'sample.pptx', documentId: 'doc-pptx', spec: { title: 'Deck Test', slides: [{ title: 'S1' }] } },
    ] as const;

    for (const doc of docs) {
      const created = await postRpc(mcpUrl, {
        jsonrpc: '2.0',
        id: `create-${doc.format}`,
        method: 'tools/call',
        params: {
          name: 'office_document_create',
          arguments: {
            workspaceId: 'default',
            path: doc.path,
            format: doc.format,
            documentId: doc.documentId,
            spec: doc.spec,
          },
        },
      });
      expect(created.status).toBe(200);
      expect(created.json?.error).toBeUndefined();
      const result = created.json?.result as {
        isError?: boolean;
        structuredContent?: { ok: boolean; document: { documentId: string; format: string } };
      };
      expect(result.isError).toBeFalsy();
      expect(result.structuredContent?.ok).toBe(true);
      expect(result.structuredContent?.document.documentId).toBe(doc.documentId);
      expect(result.structuredContent?.document.format).toBe(doc.format);
    }

    const listed = await postRpc(mcpUrl, {
      jsonrpc: '2.0',
      id: 'list-all',
      method: 'tools/call',
      params: {
        name: 'office_document_list',
        arguments: {},
      },
    });
    expect(listed.status).toBe(200);
    const listResult = listed.json?.result as {
      isError?: boolean;
      structuredContent?: { ok: boolean; documents: Array<{ documentId: string }> };
    };
    expect(listResult.isError).toBeFalsy();
    const openIds = listResult.structuredContent?.documents.map((d) => d.documentId).sort();
    expect(openIds).toEqual(['doc-docx', 'doc-pptx', 'doc-xlsx']);

    for (const doc of docs) {
      const closed = await postRpc(mcpUrl, {
        jsonrpc: '2.0',
        id: `close-${doc.format}`,
        method: 'tools/call',
        params: {
          name: 'office_document_close',
          arguments: { documentId: doc.documentId },
        },
      });
      expect(closed.status).toBe(200);
      const closeResult = closed.json?.result as {
        isError?: boolean;
        structuredContent?: { ok: boolean; documentId: string };
      };
      expect(closeResult.isError).toBeFalsy();
      expect(closeResult.structuredContent?.ok).toBe(true);
    }

    const listedAfter = await postRpc(mcpUrl, {
      jsonrpc: '2.0',
      id: 'list-after',
      method: 'tools/call',
      params: {
        name: 'office_document_list',
        arguments: {},
      },
    });
    const listAfterResult = listedAfter.json?.result as {
      structuredContent?: { documents: unknown[] };
    };
    expect(listAfterResult.structuredContent?.documents).toEqual([]);
  });
});
