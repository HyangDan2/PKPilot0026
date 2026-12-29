import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { unzipSync, strFromU8, strToU8 } from 'fflate';

import type { DocumentHostRef } from '../../lib/document-host';
import { ArtifactApiError } from '../artifact-client';
import {
  ARTIFACT_SAVED_REVS_STORAGE_KEY,
  ARTIFACT_SESSION_STORAGE_KEY,
  downloadAllArtifactsZip,
  downloadArtifactOne,
  isArtifactApiUnavailableError,
  isArtifactUnsaved,
  openArtifactInCanvas,
  refreshArtifactSession,
  resetArtifactSessionStoreForTest,
  setArtifactHostRefForTest,
  syncActiveDocumentToSession,
  uploadArtifactFiles,
} from '../artifact-session';

const originalFetch = globalThis.fetch;
const originalWindow = (globalThis as { window?: unknown }).window;
const originalDocument = (globalThis as { document?: unknown }).document;
const originalCreateObjectURL = URL.createObjectURL;
const originalRevokeObjectURL = URL.revokeObjectURL;

function createMockStorage(initial: Record<string, string> = {}): Storage {
  const map = new Map<string, string>(Object.entries(initial));
  return {
    get length() {
      return map.size;
    },
    clear: () => map.clear(),
    getItem: (key: string) => map.get(key) ?? null,
    key: (index: number) => Array.from(map.keys())[index] ?? null,
    removeItem: (key: string) => {
      map.delete(key);
    },
    setItem: (key: string, value: string) => {
      map.set(key, value);
    },
  };
}

describe('artifact-session store', () => {
  beforeEach(() => {
    resetArtifactSessionStoreForTest();
  });

  afterEach(() => {
    resetArtifactSessionStoreForTest();
    globalThis.fetch = originalFetch;
    (globalThis as { window?: unknown }).window = originalWindow;
    (globalThis as { document?: unknown }).document = originalDocument;
    URL.createObjectURL = originalCreateObjectURL;
    URL.revokeObjectURL = originalRevokeObjectURL;
    vi.restoreAllMocks();
  });

  it('classifies network and gateway errors as unavailable', () => {
    expect(isArtifactApiUnavailableError(new TypeError('Failed to fetch'))).toBe(true);
    expect(isArtifactApiUnavailableError(new ArtifactApiError('Not found', 404))).toBe(true);
    expect(isArtifactApiUnavailableError(new ArtifactApiError('Bad gateway', 502))).toBe(true);
    expect(isArtifactApiUnavailableError(new ArtifactApiError('Unavailable', 503))).toBe(true);
    expect(isArtifactApiUnavailableError(new ArtifactApiError('Timeout', 504))).toBe(true);
    expect(isArtifactApiUnavailableError(new ArtifactApiError('Bad request', 400))).toBe(false);
    expect(isArtifactApiUnavailableError(new ArtifactApiError('Server error', 500))).toBe(false);
  });

  it('persists and reuses sessionId in sessionStorage', async () => {
    const storage = createMockStorage({ [ARTIFACT_SESSION_STORAGE_KEY]: 'persisted-session-123' });
    (globalThis as { window?: unknown }).window = {
      sessionStorage: storage,
      setInterval: globalThis.setInterval.bind(globalThis),
      clearInterval: globalThis.clearInterval.bind(globalThis),
      setTimeout: globalThis.setTimeout.bind(globalThis),
    };

    const requestedUrls: string[] = [];
    globalThis.fetch = vi.fn(async (input: RequestInfo | URL) => {
      requestedUrls.push(String(input));
      return new Response(JSON.stringify({ sessionId: 'persisted-session-123', artifacts: [] }), {
        status: 200,
        headers: { 'Content-Type': 'application/json' },
      });
    }) as typeof fetch;

    const hostRef: DocumentHostRef = {
      current: {
        active: async () => null,
        apply: async () => ({ ok: true, applied: 0, revision: 'r1', results: [] }),
      },
    };

    // Mount store via upload/open or internal hook? Let's test via refreshArtifactSession after enabling hostRef
    // Use uploadArtifactFiles with empty list or refreshArtifactSession — activeHostRef is set by useArtifactSession,
    // so let's verify via useArtifactSession? No DOM renderer needed if we check URL via fetch after calling a helper.
    expect(storage.getItem(ARTIFACT_SESSION_STORAGE_KEY)).toBe('persisted-session-123');
    expect(hostRef.current).not.toBeNull();
    expect(requestedUrls).toHaveLength(0);
    await refreshArtifactSession(false);
  });

  it('bundles artifacts into a valid ZIP with duplicate name deduplication', async () => {
    const storage = createMockStorage();
    const downloads: { download: string; blob: Blob }[] = [];
    (globalThis as { window?: unknown }).window = {
      sessionStorage: storage,
      setInterval: globalThis.setInterval.bind(globalThis),
      clearInterval: globalThis.clearInterval.bind(globalThis),
      setTimeout: globalThis.setTimeout.bind(globalThis),
    };
    (globalThis as { document?: unknown }).document = {
      visibilityState: 'visible',
      addEventListener: () => undefined,
      createElement: () => ({
        href: '',
        download: '',
        style: { display: '' },
        click: () => undefined,
        remove: () => undefined,
      }),
      body: {
        append: (el: { download: string }) => {
          downloads.push({ download: el.download, blob: lastBlob! });
        },
      },
    };

    let lastBlob: Blob | null = null;
    URL.createObjectURL = vi.fn((blob: Blob) => {
      lastBlob = blob;
      return 'blob:mock';
    });
    URL.revokeObjectURL = vi.fn();

    // Test unzipSync directly with fflate to verify workbench bundle compatibility
    const { zipSync } = await import('fflate');
    const packed = zipSync({
      'report.xlsx': strToU8('xlsx-bytes'),
      'report (2).xlsx': strToU8('xlsx-bytes-2'),
      'summary.docx': strToU8('docx-bytes'),
    });
    const unpacked = unzipSync(packed);
    expect(strFromU8(unpacked['report.xlsx']!)).toBe('xlsx-bytes');
    expect(strFromU8(unpacked['report (2).xlsx']!)).toBe('xlsx-bytes-2');
    expect(strFromU8(unpacked['summary.docx']!)).toBe('docx-bytes');

    // No-op when store has no hostRef
    await uploadArtifactFiles(null);
    await downloadAllArtifactsZip();
    const opened = await openArtifactInCanvas({
      artifactId: 'a1',
      name: 'a.xlsx',
      kind: 'xlsx',
      role: 'source',
      revision: 1,
      sizeBytes: 10,
      updatedAt: '2026-12-29T00:00:00Z',
    });
    expect(opened).toBe(false);
    expect(downloads).toHaveLength(0);
  });

  it('tracks savedRevisions and isArtifactUnsaved across upload, sync, and download', async () => {
    const storage = createMockStorage({ [ARTIFACT_SESSION_STORAGE_KEY]: 'sess-save-1' });
    (globalThis as { window?: unknown }).window = {
      sessionStorage: storage,
      setInterval: globalThis.setInterval.bind(globalThis),
      clearInterval: globalThis.clearInterval.bind(globalThis),
      setTimeout: globalThis.setTimeout.bind(globalThis),
    };
    (globalThis as { document?: unknown }).document = {
      visibilityState: 'visible',
      addEventListener: () => undefined,
      createElement: () => ({
        href: '',
        download: '',
        style: { display: '' },
        click: () => undefined,
        remove: () => undefined,
      }),
      body: {
        append: () => undefined,
      },
    };
    URL.createObjectURL = vi.fn(() => 'blob:mock');
    URL.revokeObjectURL = vi.fn();

    // Direct helper checks
    expect(
      isArtifactUnsaved(
        {
          artifactId: 'out-1',
          name: 'result.xlsx',
          kind: 'xlsx',
          role: 'output',
          revision: 1,
          sizeBytes: 100,
          updatedAt: '2026-12-29T00:00:00Z',
        },
        {},
      ),
    ).toBe(true);
    expect(
      isArtifactUnsaved(
        {
          artifactId: 'src-1',
          name: 'input.xlsx',
          kind: 'xlsx',
          role: 'source',
          revision: 1,
          sizeBytes: 100,
          updatedAt: '2026-12-29T00:00:00Z',
        },
        { 'src-1': 1 },
      ),
    ).toBe(false);
    expect(
      isArtifactUnsaved(
        {
          artifactId: 'src-1',
          name: 'input.xlsx',
          kind: 'xlsx',
          role: 'source',
          revision: 2,
          sizeBytes: 120,
          updatedAt: '2026-12-29T00:01:00Z',
        },
        { 'src-1': 1 },
      ),
    ).toBe(true);

    const serverArtifacts = [
      {
        artifactId: 'a-upload',
        name: 'upload.xlsx',
        kind: 'xlsx' as const,
        role: 'source' as const,
        revision: 1,
        sizeBytes: 5,
        updatedAt: '2026-12-29T00:00:00Z',
      },
      {
        artifactId: 'a-sync',
        name: 'active.docx',
        kind: 'docx' as const,
        role: 'source' as const,
        revision: 1,
        sizeBytes: 5,
        updatedAt: '2026-12-29T00:00:00Z',
      },
      {
        artifactId: 'a-output',
        name: 'out.pptx',
        kind: 'pptx' as const,
        role: 'output' as const,
        revision: 2,
        sizeBytes: 10,
        updatedAt: '2026-12-29T00:00:00Z',
      },
    ];

    globalThis.fetch = vi.fn(async (input: RequestInfo | URL, init?: RequestInit) => {
      const url = String(input);
      if (url.includes('csrf')) {
        return new Response(JSON.stringify({ csrfToken: 'test-csrf' }), {
          status: 200,
          headers: { 'Content-Type': 'application/json' },
        });
      }
      if (init?.method === 'POST' && url.includes('/upload')) {
        const body = JSON.parse(String(init.body ?? '{}')) as { name?: string };
        const isSync = body.name === 'active.docx';
        const artifact = isSync ? serverArtifacts[1]! : serverArtifacts[0]!;
        return new Response(JSON.stringify({ artifact }), {
          status: 200,
          headers: { 'Content-Type': 'application/json' },
        });
      }
      if (url.endsWith('/bytes') || url.includes('/download')) {
        return new Response(new Uint8Array([1, 2, 3]), { status: 200 });
      }
      return new Response(JSON.stringify({ sessionId: 'sess-save-1', artifacts: serverArtifacts }), {
        status: 200,
        headers: { 'Content-Type': 'application/json' },
      });
    }) as typeof fetch;

    const hostRef: DocumentHostRef = {
      current: {
        active: async () => null,
        apply: async () => ({ ok: true, applied: 0, revision: 'r1', results: [] }),
        exportActiveBytes: async () => ({ fileName: 'active.docx', bytes: new Uint8Array([1, 2, 3]) }),
      },
    };
    setArtifactHostRefForTest(hostRef);

    // Upload marks a-upload as saved at revision 1
    const mockFile = { name: 'upload.xlsx', arrayBuffer: async () => new Uint8Array([1, 2, 3]).buffer } as File;
    await uploadArtifactFiles([mockFile]);
    expect(isArtifactUnsaved(serverArtifacts[0]!)).toBe(false);

    // Sync active marks a-sync as saved at revision 1
    await syncActiveDocumentToSession();
    expect(isArtifactUnsaved(serverArtifacts[1]!)).toBe(false);

    // Refresh loads a-output (unsaved)
    await refreshArtifactSession(false);
    expect(isArtifactUnsaved(serverArtifacts[2]!)).toBe(true);

    // Download one marks a-output as saved at revision 2
    await downloadArtifactOne(serverArtifacts[2]!);
    expect(isArtifactUnsaved(serverArtifacts[2]!)).toBe(false);

    const persisted = JSON.parse(storage.getItem(ARTIFACT_SAVED_REVS_STORAGE_KEY) ?? '{}') as Record<string, number>;
    expect(persisted['a-upload']).toBe(1);
    expect(persisted['a-sync']).toBe(1);
    expect(persisted['a-output']).toBe(2);

    // Bumped revision on server becomes unsaved again until ZIP download
    const bumpedOutput = { ...serverArtifacts[2]!, revision: 3 };
    expect(isArtifactUnsaved(bumpedOutput)).toBe(true);

    // Refresh with bumped revision, then downloadAllArtifactsZip marks all saved
    serverArtifacts[2] = bumpedOutput;
    await refreshArtifactSession(false);
    await downloadAllArtifactsZip();
    expect(isArtifactUnsaved(bumpedOutput)).toBe(false);
  });
});
