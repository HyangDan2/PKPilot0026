/** 에이전트 백엔드와의 연결. 창이 열려 있는 동안만 산다. 끊기면 다시 연결하고, 문서에는 영향이 없다. */
import './jitless';

import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { CallToolRequestSchema, ListToolsRequestSchema } from '@modelcontextprotocol/sdk/types.js';
import { CfWorkerJsonSchemaValidator } from '@modelcontextprotocol/sdk/validation/cfworker-provider.js';

import type { DocumentHostRef } from '../lib/document-host';
import { TOOLS, callTool, type References } from './tools';
import { PageSocketTransport } from './transport';

export type LinkState =
  | { readonly kind: 'connecting' }
  | { readonly kind: 'connected'; readonly pageId: string }
  | { readonly kind: 'offline'; readonly reason: string };

const RETRY_MS = [1000, 3000, 10_000, 30_000];

let cachedCsrfToken: string | null = null;

async function fetchCsrfToken(agentUrl: URL, forceRefresh = false): Promise<string> {
  if (!forceRefresh && cachedCsrfToken !== null) return cachedCsrfToken;
  if (forceRefresh) cachedCsrfToken = null;
  try {
    const sessionUrl = new URL('/auth/session', agentUrl);
    const res = await fetch(sessionUrl, {
      method: 'GET',
      credentials: 'same-origin',
      cache: 'no-store',
      signal: AbortSignal.timeout(5_000),
    });
    if (!res.ok) {
      cachedCsrfToken = '';
      return '';
    }
    const data = (await res.json()) as { csrf?: unknown; csrf_token?: unknown; csrfToken?: unknown } | null;
    const token =
      typeof data?.csrf === 'string' && data.csrf
        ? data.csrf
        : typeof data?.csrf_token === 'string' && data.csrf_token
          ? data.csrf_token
          : typeof data?.csrfToken === 'string' && data.csrfToken
            ? data.csrfToken
            : '';
    cachedCsrfToken = token;
    return token;
  } catch {
    cachedCsrfToken = '';
    return '';
  }
}

export function openLink(
  agentUrl: URL,
  host: DocumentHostRef,
  references: References,
  onState: (state: LinkState) => void,
): () => void {
  let stopped = false;
  let server: Server | null = null;
  let timer: ReturnType<typeof setTimeout> | undefined;
  let pageId: string | undefined;
  let failures = 0;

  const retry = (reason: string): void => {
    if (stopped) return;
    onState({ kind: 'offline', reason });
    clearTimeout(timer);
    timer = setTimeout(() => void connect(), RETRY_MS[Math.min(failures, RETRY_MS.length - 1)]);
    failures += 1;
  };

  const connect = async (): Promise<void> => {
    onState({ kind: 'connecting' });
    try {
      const postPage = async (forceCsrfRefresh: boolean): Promise<Response> => {
        const headers: Record<string, string> = { 'content-type': 'application/json' };
        const csrf = await fetchCsrfToken(agentUrl, forceCsrfRefresh);
        if (csrf) headers['X-CSRF-Token'] = csrf;
        return fetch(new URL('v1/page', agentUrl), {
          method: 'POST',
          credentials: 'same-origin',
          headers,
          body: JSON.stringify(pageId === undefined ? {} : { page_id: pageId }),
          signal: AbortSignal.timeout(10_000),
        });
      };
      let response = await postPage(false);
      if (response.status === 403) {
        response = await postPage(true);
      }
      if (!response.ok) throw new Error(response.status === 401 ? '로그인이 필요합니다.' : `에이전트 응답 오류(${response.status})`);
      const page = (await response.json()) as { page_id: string; ticket: string };
      if (stopped) return;
      pageId = page.page_id;

      const next = new Server(
        { name: 'pkpilot0026-office', version: '0.1.0' },
        { capabilities: { tools: {} }, jsonSchemaValidator: new CfWorkerJsonSchemaValidator() },
      );
      next.setRequestHandler(ListToolsRequestSchema, async () => ({ tools: TOOLS.map((tool) => ({ ...tool })) }));
      next.setRequestHandler(CallToolRequestSchema, async (request) =>
        callTool(request.params.name, request.params.arguments ?? {}, host, references));
      next.oninitialized = () => {
        failures = 0;
        if (!stopped) onState({ kind: 'connected', pageId: page.page_id });
      };
      const url = new URL('v1/page/ws', agentUrl);
      url.protocol = url.protocol === 'https:' ? 'wss:' : 'ws:';
      let opened = false;
      next.onclose = () => {
        if (opened) retry('연결이 끊겼습니다.');
      };
      server = next;
      await next.connect(new PageSocketTransport(url, page.ticket));
      opened = true;
      if (stopped) await next.close();
    } catch (cause) {
      retry(cause instanceof TypeError || (cause instanceof DOMException && cause.name === 'TimeoutError')
        ? '에이전트에 연결할 수 없습니다.'
        : cause instanceof Error ? cause.message : String(cause));
    }
  };

  void connect();
  return () => {
    stopped = true;
    clearTimeout(timer);
    void server?.close();
  };
}
