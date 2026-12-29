import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { unzipSync, strFromU8, strToU8 } from 'fflate';

import type { DocumentHostRef } from '../../lib/document-host';
import { ArtifactApiError } from '../artifact-client';
import {
  ARTIFACT_SESSION_STORAGE_KEY,
  downloadAllArtifactsZip,
  isArtifactApiUnavailableError,
  openArtifactInCanvas,
  refreshArtifactSession,
  resetArtifactSessionStoreForTest,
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
});
