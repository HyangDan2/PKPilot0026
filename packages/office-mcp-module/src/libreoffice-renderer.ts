import { execFile } from 'node:child_process';
import { createHash, randomUUID } from 'node:crypto';
import { mkdir, readdir, readFile, rm, writeFile } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';

import type { ArtifactKind } from './artifact-store.js';

export const DEFAULT_RENDER_DPI = 150;
export const MIN_RENDER_DPI = 72;
export const MAX_RENDER_DPI = 240;
export const DEFAULT_MAX_CONCURRENT_RENDERS = 2;
export const MIN_CONCURRENT_RENDERS = 1;
export const MAX_CONCURRENT_RENDERS = 4;
export const DEFAULT_COMMAND_TIMEOUT_MS = 30_000;
export const DEFAULT_CACHE_MAX_ENTRIES = 24;

const DEFAULT_MAX_BUFFER_BYTES = 10 * 1024 * 1024;
const AVAILABILITY_TIMEOUT_MS = 5_000;
const PAGE_PNG_PATTERN = /^page-(\d+)\.png$/;
const SUPPORTED_KINDS = new Set<ArtifactKind>(['pptx', 'docx', 'xlsx']);

export interface CommandResult {
  readonly stdout: string;
  readonly stderr: string;
}

export type CommandRunner = (
  command: string,
  args: readonly string[],
  options: { readonly timeoutMs: number; readonly cwd?: string },
) => Promise<CommandResult>;

export interface LibreOfficeRendererOptions {
  readonly sofficeBin?: string;
  readonly pdftoppmBin?: string;
  readonly maxConcurrent?: number;
  readonly commandTimeoutMs?: number;
  readonly maxCacheEntries?: number;
  readonly tmpBaseDir?: string;
  readonly commandRunner?: CommandRunner;
}

export interface RenderedDocumentMeta {
  readonly sha256: string;
  readonly dpi: number;
  readonly pageCount: number;
  readonly kind: ArtifactKind;
}

export interface RenderedDocument extends RenderedDocumentMeta {
  readonly pages: readonly Buffer[];
}

export interface RenderedPage {
  readonly png: Buffer;
  readonly sha256: string;
  readonly dpi: number;
  readonly pageCount: number;
  readonly pageNumber: number;
}

export class LibreOfficeUnavailableError extends Error {
  readonly code = 'RENDERER_UNAVAILABLE';

  constructor(message = 'LibreOffice (soffice) or pdftoppm is not available on this host') {
    super(message);
    this.name = 'LibreOfficeUnavailableError';
  }
}

export class RenderPageRangeError extends RangeError {
  readonly code = 'PAGE_OUT_OF_RANGE';
  readonly pageNumber: number;
  readonly pageCount?: number;

  constructor(message: string, pageNumber: number, pageCount?: number) {
    super(message);
    this.name = 'RenderPageRangeError';
    this.pageNumber = pageNumber;
    this.pageCount = pageCount;
  }
}

class AsyncSemaphore {
  private active = 0;
  private readonly waiters: Array<() => void> = [];

  constructor(private readonly maxConcurrent: number) {}

  async run<T>(task: () => Promise<T>): Promise<T> {
    await this.acquire();
    try {
      return await task();
    } finally {
      this.release();
    }
  }

  private async acquire(): Promise<void> {
    if (this.active < this.maxConcurrent) {
      this.active += 1;
      return;
    }
    await new Promise<void>((resolve) => {
      this.waiters.push(resolve);
    });
    this.active += 1;
  }

  private release(): void {
    this.active -= 1;
    const next = this.waiters.shift();
    if (next) {
      next();
    }
  }
}

function defaultCommandRunner(
  command: string,
  args: readonly string[],
  options: { readonly timeoutMs: number; readonly cwd?: string },
): Promise<CommandResult> {
  return new Promise((resolve, reject) => {
    execFile(
      command,
      [...args],
      {
        cwd: options.cwd,
        timeout: options.timeoutMs,
        maxBuffer: DEFAULT_MAX_BUFFER_BYTES,
        killSignal: 'SIGKILL',
        encoding: 'utf8',
      },
      (err, stdout, stderr) => {
        if (err) {
          reject(err);
          return;
        }
        resolve({ stdout: stdout ?? '', stderr: stderr ?? '' });
      },
    );
  });
}

function clampDpi(dpi?: number): number {
  if (dpi === undefined || !Number.isFinite(dpi)) {
    return DEFAULT_RENDER_DPI;
  }
  return Math.max(MIN_RENDER_DPI, Math.min(MAX_RENDER_DPI, Math.round(dpi)));
}

function clampMaxConcurrent(maxConcurrent?: number): number {
  const raw =
    maxConcurrent !== undefined
      ? maxConcurrent
      : Number(process.env.OFFICE_MAX_CONCURRENT_RENDERS ?? DEFAULT_MAX_CONCURRENT_RENDERS);
  if (!Number.isFinite(raw)) {
    return DEFAULT_MAX_CONCURRENT_RENDERS;
  }
  return Math.max(MIN_CONCURRENT_RENDERS, Math.min(MAX_CONCURRENT_RENDERS, Math.floor(raw)));
}

function computeSha256(bytes: Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex');
}

function isMissingExecutableError(err: unknown): boolean {
  if (!err || typeof err !== 'object') return false;
  const code = (err as { code?: unknown }).code;
  return code === 'ENOENT';
}

export class LibreOfficeRenderer {
  readonly maxConcurrent: number;
  readonly commandTimeoutMs: number;
  readonly maxCacheEntries: number;

  private readonly sofficeBin: string;
  private readonly pdftoppmBin: string;
  private readonly tmpBaseDir: string;
  private readonly commandRunner: CommandRunner;
  private readonly semaphore: AsyncSemaphore;
  private readonly cache = new Map<string, RenderedDocument>();
  private readonly inFlight = new Map<string, Promise<RenderedDocument>>();

  constructor(options: LibreOfficeRendererOptions = {}) {
    this.sofficeBin = options.sofficeBin ?? 'soffice';
    this.pdftoppmBin = options.pdftoppmBin ?? 'pdftoppm';
    this.maxConcurrent = clampMaxConcurrent(options.maxConcurrent);
    this.commandTimeoutMs =
      options.commandTimeoutMs !== undefined && Number.isFinite(options.commandTimeoutMs) && options.commandTimeoutMs > 0
        ? Math.floor(options.commandTimeoutMs)
        : DEFAULT_COMMAND_TIMEOUT_MS;
    this.maxCacheEntries =
      options.maxCacheEntries !== undefined && Number.isFinite(options.maxCacheEntries) && options.maxCacheEntries >= 1
        ? Math.floor(options.maxCacheEntries)
        : DEFAULT_CACHE_MAX_ENTRIES;
    this.tmpBaseDir = options.tmpBaseDir ?? os.tmpdir();
    this.commandRunner = options.commandRunner ?? defaultCommandRunner;
    this.semaphore = new AsyncSemaphore(this.maxConcurrent);
  }

  async isAvailable(): Promise<boolean> {
    const timeoutMs = Math.min(this.commandTimeoutMs, AVAILABILITY_TIMEOUT_MS);
    try {
      await this.commandRunner(this.sofficeBin, ['--version'], { timeoutMs });
      await this.commandRunner(this.pdftoppmBin, ['-v'], { timeoutMs });
      return true;
    } catch {
      return false;
    }
  }

  hasCached(bytes: Uint8Array, dpi?: number): boolean {
    const clampedDpi = clampDpi(dpi);
    const key = `${computeSha256(bytes)}:${clampedDpi}`;
    return this.cache.has(key);
  }

  clearCache(): void {
    this.cache.clear();
  }

  async renderDocument(
    bytes: Uint8Array,
    kind: ArtifactKind,
    dpi?: number,
  ): Promise<RenderedDocumentMeta & { pages: readonly Buffer[] }> {
    if (!SUPPORTED_KINDS.has(kind)) {
      throw new RangeError(`Unsupported artifact kind for LibreOffice rendering: ${String(kind)}`);
    }

    const clampedDpi = clampDpi(dpi);
    const sha256 = computeSha256(bytes);
    const cacheKey = `${sha256}:${clampedDpi}`;

    const cached = this.getFromCache(cacheKey);
    if (cached) {
      return cached;
    }

    const existing = this.inFlight.get(cacheKey);
    if (existing) {
      return existing;
    }

    const promise = this.semaphore
      .run(() => this.renderUncached(bytes, kind, sha256, clampedDpi))
      .then((rendered) => {
        this.putInCache(cacheKey, rendered);
        return rendered;
      })
      .finally(() => {
        this.inFlight.delete(cacheKey);
      });

    this.inFlight.set(cacheKey, promise);
    return promise;
  }

  async getMeta(bytes: Uint8Array, kind: ArtifactKind, dpi?: number): Promise<RenderedDocumentMeta> {
    const doc = await this.renderDocument(bytes, kind, dpi);
    return {
      sha256: doc.sha256,
      dpi: doc.dpi,
      pageCount: doc.pageCount,
      kind: doc.kind,
    };
  }

  async getPagePng(
    bytes: Uint8Array,
    kind: ArtifactKind,
    pageNumber: number,
    dpi?: number,
  ): Promise<RenderedPage> {
    if (!Number.isInteger(pageNumber) || pageNumber < 1) {
      throw new RenderPageRangeError(
        `Invalid pageNumber "${pageNumber}": must be an integer >= 1`,
        pageNumber,
      );
    }

    const doc = await this.renderDocument(bytes, kind, dpi);
    if (pageNumber > doc.pageCount) {
      throw new RenderPageRangeError(
        `Requested page ${pageNumber} is out of range (1..${doc.pageCount})`,
        pageNumber,
        doc.pageCount,
      );
    }

    return {
      png: doc.pages[pageNumber - 1]!,
      sha256: doc.sha256,
      dpi: doc.dpi,
      pageCount: doc.pageCount,
      pageNumber,
    };
  }

  private getFromCache(key: string): RenderedDocument | undefined {
    const entry = this.cache.get(key);
    if (!entry) return undefined;
    // Refresh LRU order
    this.cache.delete(key);
    this.cache.set(key, entry);
    return entry;
  }

  private putInCache(key: string, entry: RenderedDocument): void {
    if (this.cache.has(key)) {
      this.cache.delete(key);
    }
    this.cache.set(key, entry);
    while (this.cache.size > this.maxCacheEntries) {
      const oldestKey = this.cache.keys().next().value;
      if (oldestKey === undefined) break;
      this.cache.delete(oldestKey);
    }
  }

  private async renderUncached(
    bytes: Uint8Array,
    kind: ArtifactKind,
    sha256: string,
    dpi: number,
  ): Promise<RenderedDocument> {
    const tmpDir = path.join(this.tmpBaseDir, `hd2-lo-${randomUUID()}`);
    const tmpProfile = path.join(tmpDir, 'profile');
    const inputPath = path.join(tmpDir, `input.${kind}`);
    const pdfPath = path.join(tmpDir, 'input.pdf');
    const outPrefix = path.join(tmpDir, 'page');

    try {
      await mkdir(tmpProfile, { recursive: true });
      await writeFile(inputPath, bytes);

      try {
        await this.commandRunner(
          this.sofficeBin,
          [
            '--headless',
            '--norestore',
            '--nolockcheck',
            `-env:UserInstallation=${pathToFileURL(tmpProfile).href}`,
            '--convert-to',
            'pdf',
            '--outdir',
            tmpDir,
            inputPath,
          ],
          { timeoutMs: this.commandTimeoutMs, cwd: tmpDir },
        );
      } catch (err) {
        if (isMissingExecutableError(err)) {
          throw new LibreOfficeUnavailableError(`LibreOffice binary "${this.sofficeBin}" not found`);
        }
        throw err;
      }

      try {
        await this.commandRunner(
          this.pdftoppmBin,
          ['-png', '-r', String(dpi), pdfPath, outPrefix],
          { timeoutMs: this.commandTimeoutMs, cwd: tmpDir },
        );
      } catch (err) {
        if (isMissingExecutableError(err)) {
          throw new LibreOfficeUnavailableError(`pdftoppm binary "${this.pdftoppmBin}" not found`);
        }
        throw err;
      }

      const entries = await readdir(tmpDir);
      const matched = entries
        .map((name) => {
          const m = PAGE_PNG_PATTERN.exec(name);
          return m ? { name, pageIndex: Number(m[1]) } : null;
        })
        .filter((item): item is { name: string; pageIndex: number } => item !== null)
        .sort((a, b) => a.pageIndex - b.pageIndex);

      if (matched.length === 0) {
        throw new Error('LibreOffice render completed but pdftoppm produced no PNG pages');
      }

      const pages: Buffer[] = [];
      for (const item of matched) {
        pages.push(await readFile(path.join(tmpDir, item.name)));
      }

      return {
        sha256,
        dpi,
        pageCount: pages.length,
        kind,
        pages,
      };
    } finally {
      await rm(tmpDir, { recursive: true, force: true });
    }
  }
}
