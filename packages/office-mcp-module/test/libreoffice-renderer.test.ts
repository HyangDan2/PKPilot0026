import { createHash } from 'node:crypto';
import { mkdtemp, readdir, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import path from 'node:path';

import { afterEach, describe, expect, it } from 'vitest';

import {
  createOfficeMcpHttpServer,
  LibreOfficeRenderer,
  RenderPageRangeError,
  type CommandRunner,
  type OfficeMcpHttpServer,
} from '@pkpilot0026/office-mcp-module';

const PNG_SIG = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

function fakePng(label: string): Buffer {
  return Buffer.concat([PNG_SIG, Buffer.from(label, 'utf8')]);
}

function sha256Hex(bytes: Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex');
}

interface MockRunnerCall {
  command: string;
  args: readonly string[];
  timeoutMs: number;
  cwd?: string;
}

function createMockCommandRunner(options: {
  pageCount?: number;
  delayMs?: number;
  available?: boolean;
  failSoffice?: boolean;
  zeroPad?: boolean;
} = {}): {
  runner: CommandRunner;
  calls: MockRunnerCall[];
  renderCalls: number[];
  getPeakConcurrent: () => number;
  getSofficeCount: () => number;
  getPdftoppmCount: () => number;
} {
  const pageCount = options.pageCount ?? 3;
  const delayMs = options.delayMs ?? 0;
  const available = options.available ?? true;
  const failSoffice = options.failSoffice ?? false;
  const zeroPad = options.zeroPad ?? false;

  const calls: MockRunnerCall[] = [];
  const renderCalls: number[] = [];
  let activeRenders = 0;
  let peakConcurrent = 0;
  let sofficeCount = 0;
  let pdftoppmCount = 0;

  const runner: CommandRunner = async (command, args, opts) => {
    calls.push({ command, args, timeoutMs: opts.timeoutMs, cwd: opts.cwd });

    if (args.includes('--version') || args.includes('-v')) {
      if (!available) {
        const err = Object.assign(new Error(`spawn ${command} ENOENT`), { code: 'ENOENT' });
        throw err;
      }
      return { stdout: `${command} mock 1.0`, stderr: '' };
    }

    if (command === 'soffice') {
      sofficeCount += 1;
      activeRenders += 1;
      peakConcurrent = Math.max(peakConcurrent, activeRenders);
      renderCalls.push(activeRenders);
      try {
        if (delayMs > 0) {
          await new Promise((r) => setTimeout(r, delayMs));
        }
        if (failSoffice) {
          throw new Error('soffice conversion failed');
        }
        const outdirIdx = args.indexOf('--outdir');
        const outdir = args[outdirIdx + 1]!;
        await writeFile(path.join(outdir, 'input.pdf'), Buffer.from('%PDF-1.4 mock'));
        return { stdout: 'converted', stderr: '' };
      } finally {
        activeRenders -= 1;
      }
    }

    if (command === 'pdftoppm') {
      pdftoppmCount += 1;
      if (delayMs > 0) {
        await new Promise((r) => setTimeout(r, delayMs));
      }
      const outPrefix = args[args.length - 1]!;
      const width = zeroPad ? Math.max(2, String(pageCount).length) : 1;
      for (let i = 1; i <= pageCount; i += 1) {
        const suffix = String(i).padStart(width, '0');
        await writeFile(`${outPrefix}-${suffix}.png`, fakePng(`page-${i}`));
      }
      return { stdout: '', stderr: '' };
    }

    throw new Error(`Unexpected command: ${command}`);
  };

  return {
    runner,
    calls,
    renderCalls,
    getPeakConcurrent: () => peakConcurrent,
    getSofficeCount: () => sofficeCount,
    getPdftoppmCount: () => pdftoppmCount,
  };
}

const cleanups: Array<() => Promise<void>> = [];

afterEach(async () => {
  while (cleanups.length > 0) {
    const fn = cleanups.pop()!;
    await fn();
  }
});

async function makeTempDir(prefix: string): Promise<string> {
  const dir = await mkdtemp(path.join(tmpdir(), prefix));
  cleanups.push(async () => {
    await rm(dir, { recursive: true, force: true });
  });
  return dir;
}

async function startServerWithRenderer(renderer: LibreOfficeRenderer): Promise<{
  server: OfficeMcpHttpServer;
  baseUrl: string;
}> {
  const workspaceRoot = await makeTempDir('hd2-office-render-http-');
  const server = createOfficeMcpHttpServer({
    host: '127.0.0.1',
    port: 0,
    workspaceRoot,
    renderer,
  });
  const started = await server.start();
  cleanups.push(async () => {
    await server.close();
  });
  return {
    server,
    baseUrl: `http://${started.host}:${started.port}`,
  };
}

describe('LibreOfficeRenderer', () => {
  it('invokes soffice and pdftoppm with isolated tmpdir, clamps DPI, supports pptx/docx/xlsx, and cleans up tmpdir', async () => {
    const tmpBase = await makeTempDir('hd2-lo-base-');
    const mock = createMockCommandRunner({ pageCount: 2 });
    const renderer = new LibreOfficeRenderer({
      tmpBaseDir: tmpBase,
      commandRunner: mock.runner,
      commandTimeoutMs: 12_345,
    });

    const bytes = new Uint8Array(Buffer.from('pptx-content-bytes'));
    const doc = await renderer.renderDocument(bytes, 'pptx', 999);

    expect(doc.sha256).toBe(sha256Hex(bytes));
    expect(doc.dpi).toBe(240); // clamped to 240
    expect(doc.pageCount).toBe(2);
    expect(doc.kind).toBe('pptx');
    expect(doc.pages).toHaveLength(2);
    expect(doc.pages[0]).toEqual(fakePng('page-1'));
    expect(doc.pages[1]).toEqual(fakePng('page-2'));

    const sofficeCall = mock.calls.find((c) => c.command === 'soffice');
    expect(sofficeCall).toBeDefined();
    expect(sofficeCall!.timeoutMs).toBe(12_345);
    expect(sofficeCall!.args).toContain('--headless');
    expect(sofficeCall!.args).toContain('--norestore');
    expect(sofficeCall!.args).toContain('--nolockcheck');
    expect(sofficeCall!.args.some((a) => a.startsWith('-env:UserInstallation=file://'))).toBe(true);
    expect(sofficeCall!.args).toContain('--convert-to');
    expect(sofficeCall!.args).toContain('pdf');
    expect(sofficeCall!.args[sofficeCall!.args.length - 1]).toMatch(/input\.pptx$/);

    const pdftoppmCall = mock.calls.find((c) => c.command === 'pdftoppm');
    expect(pdftoppmCall).toBeDefined();
    expect(pdftoppmCall!.args.slice(0, 3)).toEqual(['-png', '-r', '240']);

    // Verify docx and xlsx and lower DPI clamping (72)
    const docxMeta = await renderer.getMeta(new Uint8Array(Buffer.from('docx-bytes')), 'docx', 20);
    expect(docxMeta.dpi).toBe(72);
    expect(docxMeta.kind).toBe('docx');

    const xlsxMeta = await renderer.getMeta(new Uint8Array(Buffer.from('xlsx-bytes')), 'xlsx');
    expect(xlsxMeta.dpi).toBe(150);
    expect(xlsxMeta.kind).toBe('xlsx');

    // Per-call tmp dirs must be completely cleaned up
    const remaining = await readdir(tmpBase);
    expect(remaining).toEqual([]);
  });

  it('cleans up isolated tmpdir even when soffice fails', async () => {
    const tmpBase = await makeTempDir('hd2-lo-fail-');
    const mock = createMockCommandRunner({ failSoffice: true });
    const renderer = new LibreOfficeRenderer({
      tmpBaseDir: tmpBase,
      commandRunner: mock.runner,
    });

    await expect(
      renderer.renderDocument(new Uint8Array(Buffer.from('broken')), 'docx'),
    ).rejects.toThrow('soffice conversion failed');

    const remaining = await readdir(tmpBase);
    expect(remaining).toEqual([]);
  });

  it('enforces concurrency semaphore (max concurrent <= configured limit)', async () => {
    const tmpBase = await makeTempDir('hd2-lo-sem-');
    const mock = createMockCommandRunner({ pageCount: 1, delayMs: 25 });
    const renderer = new LibreOfficeRenderer({
      tmpBaseDir: tmpBase,
      maxConcurrent: 2,
      commandRunner: mock.runner,
    });

    expect(renderer.maxConcurrent).toBe(2);

    const jobs = Array.from({ length: 6 }, (_, i) =>
      renderer.renderDocument(new Uint8Array(Buffer.from(`distinct-doc-${i}`)), 'pptx'),
    );
    const results = await Promise.all(jobs);

    expect(results).toHaveLength(6);
    expect(mock.getSofficeCount()).toBe(6);
    expect(mock.getPeakConcurrent()).toBeLessThanOrEqual(2);
    expect(mock.getPeakConcurrent()).toBe(2);
  });

  it('clamps maxConcurrent into 1..4 range', () => {
    const low = new LibreOfficeRenderer({ maxConcurrent: 0 });
    const high = new LibreOfficeRenderer({ maxConcurrent: 99 });
    expect(low.maxConcurrent).toBe(1);
    expect(high.maxConcurrent).toBe(4);
  });

  it('serves repeated requests from SHA-256:dpi cache without re-invoking command runner', async () => {
    const tmpBase = await makeTempDir('hd2-lo-cache-');
    const mock = createMockCommandRunner({ pageCount: 3 });
    const renderer = new LibreOfficeRenderer({
      tmpBaseDir: tmpBase,
      maxCacheEntries: 2,
      commandRunner: mock.runner,
    });

    const bytes = new Uint8Array(Buffer.from('cached-doc-bytes'));

    const meta1 = await renderer.getMeta(bytes, 'pptx', 150);
    const page1 = await renderer.getPagePng(bytes, 'pptx', 1, 150);
    const page2 = await renderer.getPagePng(bytes, 'pptx', 2, 150);
    const page3 = await renderer.getPagePng(bytes, 'pptx', 3, 150);

    expect(meta1.pageCount).toBe(3);
    expect(page1.png).toEqual(fakePng('page-1'));
    expect(page2.png).toEqual(fakePng('page-2'));
    expect(page3.png).toEqual(fakePng('page-3'));
    expect(mock.getSofficeCount()).toBe(1);
    expect(mock.getPdftoppmCount()).toBe(1);

    // Different DPI triggers a fresh render
    await renderer.getMeta(bytes, 'pptx', 200);
    expect(mock.getSofficeCount()).toBe(2);

    // Third entry evicts oldest (LRU maxCacheEntries = 2)
    const otherBytes = new Uint8Array(Buffer.from('other-doc-bytes'));
    await renderer.getMeta(otherBytes, 'docx', 150);
    expect(mock.getSofficeCount()).toBe(3);

    // Original (bytes, 150) was evicted so requesting it again re-renders
    await renderer.getMeta(bytes, 'pptx', 150);
    expect(mock.getSofficeCount()).toBe(4);
  });

  it('validates 1-based pageNumber range and sorts zero-padded pdftoppm output numerically', async () => {
    const tmpBase = await makeTempDir('hd2-lo-pages-');
    const mock = createMockCommandRunner({ pageCount: 11, zeroPad: true });
    const renderer = new LibreOfficeRenderer({
      tmpBaseDir: tmpBase,
      commandRunner: mock.runner,
    });

    const bytes = new Uint8Array(Buffer.from('multi-page-doc'));

    await expect(renderer.getPagePng(bytes, 'docx', 0)).rejects.toThrow(RenderPageRangeError);
    await expect(renderer.getPagePng(bytes, 'docx', -2)).rejects.toThrow(RangeError);
    await expect(renderer.getPagePng(bytes, 'docx', 1.5)).rejects.toThrow(RenderPageRangeError);
    await expect(renderer.getPagePng(bytes, 'docx', 12)).rejects.toThrow(RenderPageRangeError);

    const p2 = await renderer.getPagePng(bytes, 'docx', 2);
    const p10 = await renderer.getPagePng(bytes, 'docx', 10);
    const p11 = await renderer.getPagePng(bytes, 'docx', 11);

    expect(p2.png).toEqual(fakePng('page-2'));
    expect(p10.png).toEqual(fakePng('page-10'));
    expect(p11.png).toEqual(fakePng('page-11'));
    expect(p11.pageCount).toBe(11);
    expect(p11.pageNumber).toBe(11);
  });

  it('reports availability via isAvailable()', async () => {
    const okMock = createMockCommandRunner({ available: true });
    const okRenderer = new LibreOfficeRenderer({ commandRunner: okMock.runner });
    expect(await okRenderer.isAvailable()).toBe(true);

    const missingMock = createMockCommandRunner({ available: false });
    const missingRenderer = new LibreOfficeRenderer({ commandRunner: missingMock.runner });
    expect(await missingRenderer.isAvailable()).toBe(false);
  });
});

describe('OfficeMcpHttpServer LibreOffice render routes', () => {
  it('serves meta and page PNG on primary and alias routes with caching headers and ETag', async () => {
    const tmpBase = await makeTempDir('hd2-lo-http-ok-');
    const mock = createMockCommandRunner({ pageCount: 3 });
    const renderer = new LibreOfficeRenderer({
      tmpBaseDir: tmpBase,
      commandRunner: mock.runner,
    });
    const { server, baseUrl } = await startServerWithRenderer(renderer);

    const created = await server.artifactStore.createArtifact({
      sessionId: 'sess-1',
      format: 'pptx',
      filename: 'deck.pptx',
      content: { slides: [{ title: 'Slide 1' }, { title: 'Slide 2' }] },
    });
    const artifactId = created.artifact.artifactId;
    const expectedSha = sha256Hex(server.artifactStore.get('sess-1', artifactId).bytes);

    // Primary meta route
    const metaRes = await fetch(
      `${baseUrl}/artifacts/sessions/sess-1/artifacts/${artifactId}/render/meta`,
    );
    expect(metaRes.status).toBe(200);
    expect(await metaRes.json()).toEqual({
      sessionId: 'sess-1',
      artifactId,
      kind: 'pptx',
      sha256: expectedSha,
      dpi: 150,
      pageCount: 3,
    });

    // Alias meta route
    const aliasMetaRes = await fetch(`${baseUrl}/artifacts/sess-1/${artifactId}/render/meta`);
    expect(aliasMetaRes.status).toBe(200);
    expect(await aliasMetaRes.json()).toEqual({
      sessionId: 'sess-1',
      artifactId,
      kind: 'pptx',
      sha256: expectedSha,
      dpi: 150,
      pageCount: 3,
    });

    // Primary page route
    const page1Res = await fetch(
      `${baseUrl}/artifacts/sessions/sess-1/artifacts/${artifactId}/render/page/1`,
    );
    expect(page1Res.status).toBe(200);
    expect(page1Res.headers.get('content-type')).toBe('image/png');
    expect(page1Res.headers.get('cache-control')).toBe('private, max-age=3600');
    expect(page1Res.headers.get('etag')).toBe(`"${expectedSha}-p1-150"`);
    expect(page1Res.headers.get('x-office-page-count')).toBe('3');
    expect(Buffer.from(await page1Res.arrayBuffer())).toEqual(fakePng('page-1'));

    // Alias page route with If-None-Match -> 304
    const notModifiedRes = await fetch(
      `${baseUrl}/artifacts/sess-1/${artifactId}/render/page/1`,
      { headers: { 'If-None-Match': `"${expectedSha}-p1-150"` } },
    );
    expect(notModifiedRes.status).toBe(304);

    // Alias page route for page 2
    const page2Res = await fetch(`${baseUrl}/artifacts/sess-1/${artifactId}/render/page/2`);
    expect(page2Res.status).toBe(200);
    expect(page2Res.headers.get('etag')).toBe(`"${expectedSha}-p2-150"`);
    expect(Buffer.from(await page2Res.arrayBuffer())).toEqual(fakePng('page-2'));

    // Only 1 LibreOffice render cycle across all 5 HTTP requests (cache hit)
    expect(mock.getSofficeCount()).toBe(1);
    expect(mock.getPdftoppmCount()).toBe(1);

    // Out-of-bounds page -> 400
    const oobRes = await fetch(
      `${baseUrl}/artifacts/sessions/sess-1/artifacts/${artifactId}/render/page/99`,
    );
    expect(oobRes.status).toBe(400);

    // Invalid pageNumber -> 400
    const badPageRes = await fetch(
      `${baseUrl}/artifacts/sessions/sess-1/artifacts/${artifactId}/render/page/0`,
    );
    expect(badPageRes.status).toBe(400);

    // Missing artifact -> 404
    const missingRes = await fetch(
      `${baseUrl}/artifacts/sessions/sess-1/artifacts/nonexistent/render/meta`,
    );
    expect(missingRes.status).toBe(404);
  });

  it('returns 503 when LibreOffice/pdftoppm is unavailable', async () => {
    const tmpBase = await makeTempDir('hd2-lo-http-503-');
    const mock = createMockCommandRunner({ available: false });
    const renderer = new LibreOfficeRenderer({
      tmpBaseDir: tmpBase,
      commandRunner: mock.runner,
    });
    const { server, baseUrl } = await startServerWithRenderer(renderer);

    const created = await server.artifactStore.createArtifact({
      sessionId: 'sess-unavail',
      format: 'docx',
      filename: 'report.docx',
      content: { title: 'Report', paragraphs: ['Hello'] },
    });
    const artifactId = created.artifact.artifactId;

    const metaRes = await fetch(
      `${baseUrl}/artifacts/sessions/sess-unavail/artifacts/${artifactId}/render/meta`,
    );
    expect(metaRes.status).toBe(503);
    const metaBody = (await metaRes.json()) as { code: string };
    expect(metaBody.code).toBe('RENDERER_UNAVAILABLE');

    const pageRes = await fetch(
      `${baseUrl}/artifacts/sess-unavail/${artifactId}/render/page/1`,
    );
    expect(pageRes.status).toBe(503);
  });
});
