/**
 * `/hd2-office-api/sessions/{sessionId}` 아티팩트 세션 클라이언트.
 *
 * `hd2-office-mcp` 게이트웨이와 파일(입력/대상/산출물)을 주고받으며,
 * 변경 요청(`POST`/`PATCH`/`DELETE`)에는 `/auth/session`에서 얻은 `X-CSRF-Token`을 붙인다.
 */

export type ArtifactKind = 'docx' | 'xlsx' | 'pptx';
export type ArtifactRole = 'source' | 'target' | 'output';

export interface OfficeArtifact {
  readonly artifactId: string;
  readonly name: string;
  readonly kind: ArtifactKind;
  readonly role: ArtifactRole;
  readonly revision: number;
  readonly sizeBytes: number;
  readonly updatedAt: string;
}

export interface OfficeSessionResponse {
  readonly sessionId: string;
  readonly artifacts: readonly OfficeArtifact[];
}

export interface ArtifactRenderMeta {
  readonly sessionId: string;
  readonly artifactId: string;
  readonly kind: string;
  readonly sha256: string;
  readonly dpi: number;
  readonly pageCount: number;
}

export class ArtifactApiError extends Error {
  readonly status: number;

  constructor(message: string, status: number) {
    super(message);
    this.name = 'ArtifactApiError';
    this.status = status;
  }
}

const rawApiPath = (import.meta.env['VITE_OFFICE_API_PATH'] as string | undefined) ?? '/admin/micro-agent/office-artifacts';
const API_BASE = rawApiPath.endsWith('/') ? rawApiPath.slice(0, -1) : rawApiPath;

let cachedCsrfToken: string | null = null;

function bytesToBase64(bytes: Uint8Array): string {
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

async function fetchCsrfToken(forceRefresh = false): Promise<string | null> {
  if (!forceRefresh && cachedCsrfToken !== null) {
    return cachedCsrfToken;
  }
  try {
    const res = await fetch('/auth/session', {
      method: 'GET',
      credentials: 'same-origin',
      headers: { Accept: 'application/json' },
    });
    if (!res.ok) {
      cachedCsrfToken = null;
      return null;
    }
    const headerToken = res.headers.get('x-csrf-token');
    let bodyToken: string | null = null;
    try {
      const data = (await res.json()) as Record<string, unknown>;
      if (typeof data['csrf'] === 'string' && data['csrf']) bodyToken = data['csrf'];
      else if (typeof data['csrf_token'] === 'string' && data['csrf_token']) bodyToken = data['csrf_token'];
      else if (typeof data['csrfToken'] === 'string' && data['csrfToken']) bodyToken = data['csrfToken'];
      else if (typeof data['token'] === 'string' && data['token']) bodyToken = data['token'];
    } catch {
      // JSON이 아니어도 헤더 토큰이 있으면 사용한다.
    }
    cachedCsrfToken = bodyToken ?? headerToken ?? null;
    return cachedCsrfToken;
  } catch {
    // 개발/오프라인 환경에서는 auth/session이 없을 수 있으므로 조용히 무시한다.
    cachedCsrfToken = null;
    return null;
  }
}

async function fetchWithCsrf(
  url: string,
  init: RequestInit,
): Promise<Response> {
  const makeRequest = async (forceRefresh: boolean): Promise<Response> => {
    const token = await fetchCsrfToken(forceRefresh);
    const headers = new Headers(init.headers);
    if (token !== null) {
      headers.set('X-CSRF-Token', token);
    }
    return fetch(url, {
      ...init,
      credentials: 'same-origin',
      headers,
    });
  };

  const first = await makeRequest(false);
  if (first.status === 403) {
    return makeRequest(true);
  }
  return first;
}

const AUTH_ERROR_MESSAGE = '세션 인증이 만료되었거나 권한이 없습니다. 다시 로그인한 뒤 새로고침해 주세요.';

async function readErrorMessage(res: Response): Promise<string> {
  if (res.status === 401 || res.status === 403) {
    return AUTH_ERROR_MESSAGE;
  }
  try {
    const text = await res.text();
    if (text.trim() === '') return `HTTP ${res.status}`;
    try {
      const parsed = JSON.parse(text) as Record<string, unknown>;
      if (typeof parsed['detail'] === 'string' && parsed['detail'].trim() !== '') return parsed['detail'];
      if (typeof parsed['error'] === 'string' && parsed['error'].trim() !== '') return parsed['error'];
      if (typeof parsed['message'] === 'string' && parsed['message'].trim() !== '') return parsed['message'];
    } catch {
      // 일반 텍스트 응답
    }
    return text.slice(0, 200);
  } catch {
    return `HTTP ${res.status}`;
  }
}

export async function listSessionArtifacts(sessionId: string): Promise<OfficeSessionResponse> {
  const res = await fetch(`${API_BASE}/sessions/${encodeURIComponent(sessionId)}`, {
    method: 'GET',
    credentials: 'same-origin',
    headers: { Accept: 'application/json' },
  });
  if (!res.ok) {
    throw new ArtifactApiError(await readErrorMessage(res), res.status);
  }
  return (await res.json()) as OfficeSessionResponse;
}

export async function uploadArtifact(
  sessionId: string,
  name: string,
  role: Exclude<ArtifactRole, 'output'>,
  bytes: Uint8Array,
): Promise<OfficeArtifact> {
  const res = await fetchWithCsrf(`${API_BASE}/sessions/${encodeURIComponent(sessionId)}/upload`, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Accept: 'application/json',
    },
    body: JSON.stringify({
      name,
      role,
      contentBase64: bytesToBase64(bytes),
    }),
  });
  if (!res.ok) {
    throw new ArtifactApiError(await readErrorMessage(res), res.status);
  }
  const data = (await res.json()) as { artifact: OfficeArtifact };
  return data.artifact;
}

export async function updateArtifactRole(
  sessionId: string,
  artifactId: string,
  role: Exclude<ArtifactRole, 'output'>,
): Promise<OfficeArtifact> {
  const res = await fetchWithCsrf(
    `${API_BASE}/sessions/${encodeURIComponent(sessionId)}/${encodeURIComponent(artifactId)}`,
    {
      method: 'PATCH',
      headers: {
        'Content-Type': 'application/json',
        Accept: 'application/json',
      },
      body: JSON.stringify({ role }),
    },
  );
  if (!res.ok) {
    throw new ArtifactApiError(await readErrorMessage(res), res.status);
  }
  const data = (await res.json()) as { artifact: OfficeArtifact };
  return data.artifact;
}

export async function downloadArtifact(sessionId: string, artifactId: string): Promise<Uint8Array> {
  const res = await fetch(
    `${API_BASE}/sessions/${encodeURIComponent(sessionId)}/${encodeURIComponent(artifactId)}/download`,
    {
      method: 'GET',
      credentials: 'same-origin',
    },
  );
  if (!res.ok) {
    throw new ArtifactApiError(await readErrorMessage(res), res.status);
  }
  return new Uint8Array(await res.arrayBuffer());
}

export async function deleteArtifact(sessionId: string, artifactId: string): Promise<void> {
  const res = await fetchWithCsrf(
    `${API_BASE}/sessions/${encodeURIComponent(sessionId)}/${encodeURIComponent(artifactId)}`,
    {
      method: 'DELETE',
      headers: { Accept: 'application/json' },
    },
  );
  if (!res.ok) {
    throw new ArtifactApiError(await readErrorMessage(res), res.status);
  }
}

export async function getArtifactRenderMeta(
  sessionId: string,
  artifactId: string,
  dpi = 150,
): Promise<ArtifactRenderMeta> {
  const res = await fetch(
    `${API_BASE}/sessions/${encodeURIComponent(sessionId)}/artifacts/${encodeURIComponent(artifactId)}/render/meta?dpi=${encodeURIComponent(String(dpi))}`,
    {
      method: 'GET',
      credentials: 'same-origin',
      headers: { Accept: 'application/json' },
    },
  );
  if (!res.ok) {
    throw new ArtifactApiError(await readErrorMessage(res), res.status);
  }
  return (await res.json()) as ArtifactRenderMeta;
}

export function getArtifactRenderPageUrl(
  sessionId: string,
  artifactId: string,
  pageNumber: number,
  dpi = 150,
): string {
  return `${API_BASE}/sessions/${encodeURIComponent(sessionId)}/artifacts/${encodeURIComponent(artifactId)}/render/page/${encodeURIComponent(String(pageNumber))}?dpi=${encodeURIComponent(String(dpi))}`;
}
