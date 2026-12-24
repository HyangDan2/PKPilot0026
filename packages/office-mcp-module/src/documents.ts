/**
 * R2.0 Office MCP Module — 문서 세션 관리자.
 *
 * 실제 문서 연산은 하나도 새로 만들지 않는다. 열기·생성·편집은 모두 기존 Common Engine의
 * `DocumentSession`(`PptxDocument`·`DocxDocument`·`XlsxDocument`)과 생성 엔트리
 * (`createPptx`·`createDocx`, XLSX는 기존 `createWorkbook`+`writeXlsxBrowser`)만 쓴다.
 * 이 파일은 파일 경계·세션 바인딩·리비전·원본 digest·원자적 저장만 책임진다.
 */

import { randomUUID } from 'node:crypto';
import { link, mkdir, open, readFile, rename, unlink } from 'node:fs/promises';
import { basename, dirname, join } from 'node:path';

import type { DocumentFormat, DocumentSession } from '@pkpilot0026/contracts';
import { sha256Hex, validateSchema } from '@pkpilot0026/core';
import { DOCX_CREATE_INPUT_SCHEMA, DocxDocument } from '@pkpilot0026/docx';
import { createDocx } from '@pkpilot0026/docx/create';
import { detectFormat } from '@pkpilot0026/node-adapter';
import { PPTX_CREATE_INPUT_SCHEMA, PptxDocument } from '@pkpilot0026/pptx';
import { createPptx } from '@pkpilot0026/pptx/create';
import { createWorkbook, writeXlsxBrowser, type Cell, type Workbook } from '@pkpilot0026/xlsx';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';

import { OfficeModuleError } from './errors.js';
import { canonicalLockKey, withPathLock } from './path-lock.js';
import { XLSX_CREATE_SPEC_SCHEMA } from './registry.js';
import type {
  OfficeDocumentInfo,
  OfficeDocumentListEntry,
  OfficeDocumentValidation,
  OfficeWorkspaceDefinition,
} from './types.js';
import { fileRefFor, OfficeWorkspaceRegistry } from './workspace.js';

export const DEFAULT_MAX_DOCUMENT_BYTES = 64 * 1024 * 1024;

export interface OpenDocumentRecord {
  readonly documentId: string;
  readonly workspaceId: string;
  readonly root: string;
  readonly relativePath: string;
  readonly absolutePath: string;
  readonly fileRef: string;
  readonly format: DocumentFormat;
  readonly session: DocumentSession;
  /** 열기/생성 시점 원본 바이트 sha256(hex). */
  readonly originalDigest: string;
  /** 마지막 열기/저장 시점 디스크 바이트 sha256(hex). */
  savedDigest: string;
  /** 마지막 열기/저장 시점 세션 revision. */
  savedRevision: string;
}

export interface OpenDocumentResult {
  readonly info: OfficeDocumentInfo;
  readonly validation: OfficeDocumentValidation;
}

export interface CreateDocumentInput {
  readonly workspaceId: string;
  readonly path: string;
  readonly format: DocumentFormat;
  readonly documentId?: string;
  readonly spec?: unknown;
}

export interface SaveDocumentResult {
  readonly documentId: string;
  readonly fileRef: string;
  readonly workspaceId: string;
  readonly path: string;
  readonly format: DocumentFormat;
  readonly revision: string;
  readonly sha256: string;
  readonly byteLength: number;
  readonly previousDigest: string;
  readonly noOp: boolean;
}

export interface ValidateDocumentResult {
  readonly documentId: string;
  readonly revision: string;
  readonly validation: OfficeDocumentValidation;
  readonly parts: number;
  readonly objects: number;
  readonly unsupported: string[];
}

interface XlsxCreateSpec {
  meta?: { title?: string; creator?: string; createdAt?: string; generator?: string };
  sheets?: Array<{
    name: string;
    rows?: Array<Array<unknown>>;
    merges?: string[];
    frozen?: { rows: number; columns: number };
    tabColor?: string;
  }>;
}

function isCellObject(value: unknown): value is Cell {
  return typeof value === 'object' && value !== null && !Array.isArray(value) && 'value' in (value as Record<string, unknown>);
}

/** XLSX 생성 스펙을 기존 `Workbook` 모델로 변환한다(스키마 검증 통과 후에만 호출). */
export function workbookFromCreateSpec(spec: XlsxCreateSpec): Workbook {
  const sheets = (spec.sheets ?? []).map((sheet) => ({
    name: sheet.name,
    rows: (sheet.rows ?? []).map((row) => row.map((cell) => (isCellObject(cell) ? cell : { value: cell as Cell['value'] }))),
    ...(sheet.merges ? { merges: sheet.merges } : {}),
    ...(sheet.frozen ? { frozen: sheet.frozen } : {}),
    ...(sheet.tabColor ? { tabColor: sheet.tabColor } : {}),
  }));
  return createWorkbook({
    ...(spec.meta ? { meta: spec.meta } : {}),
    sheets,
  });
}

function formatOfSession(inspectResult: { format: DocumentFormat }): DocumentFormat {
  return inspectResult.format;
}

/** 임시 파일을 exclusive(`wx`)로 만들고 바이트를 쓴 뒤 fsync까지 마친다. */
async function writeTempFile(tempPath: string, bytes: Uint8Array): Promise<void> {
  const handle = await open(tempPath, 'wx');
  try {
    await handle.writeFile(bytes);
    await handle.sync();
  } finally {
    await handle.close().catch(() => undefined);
  }
}

/** 디렉터리 fsync(rename/link 메타데이터 영속화) — 지원하지 않는 환경(Windows 등)에서는 생략한다. */
async function syncDirectoryBestEffort(dirPath: string): Promise<void> {
  try {
    const handle = await open(dirPath, 'r');
    try {
      await handle.sync();
    } finally {
      await handle.close().catch(() => undefined);
    }
  } catch {
    // best effort
  }
}

function errnoCode(error: unknown): string | undefined {
  return (error as NodeJS.ErrnoException | undefined)?.code;
}

export class OfficeDocumentManager {
  private readonly workspaces: OfficeWorkspaceRegistry;
  private readonly maxDocumentBytes: number;
  private readonly sessions = new WeakMap<object, Map<string, OpenDocumentRecord>>();
  /** documentId → 소유 세션 키(다른 세션 접근을 `SESSION_MISMATCH`로 구분하기 위해). */
  private readonly owners = new Map<string, object>();

  constructor(workspaces: readonly OfficeWorkspaceDefinition[], options: { maxDocumentBytes?: number } = {}) {
    this.workspaces = new OfficeWorkspaceRegistry(workspaces);
    this.maxDocumentBytes = options.maxDocumentBytes ?? DEFAULT_MAX_DOCUMENT_BYTES;
  }

  workspaceIds(): string[] {
    return this.workspaces.ids();
  }

  private sessionMap(sessionKey: object): Map<string, OpenDocumentRecord> {
    let map = this.sessions.get(sessionKey);
    if (!map) {
      map = new Map();
      this.sessions.set(sessionKey, map);
    }
    return map;
  }

  /** 이 세션에 바인딩된 문서를 찾는다. 다른 세션 소유면 `SESSION_MISMATCH`. */
  requireDocument(sessionKey: object, documentId: unknown): OpenDocumentRecord {
    if (typeof documentId !== 'string' || documentId.length === 0) {
      throw new OfficeModuleError('INVALID_REQUEST', 'documentId must be a non-empty string', { field: 'documentId' });
    }
    const map = this.sessionMap(sessionKey);
    const record = map.get(documentId);
    if (record) return record;
    if (this.owners.has(documentId)) {
      throw new OfficeModuleError('SESSION_MISMATCH', `Document "${documentId}" is bound to a different MCP session`, {
        documentId,
      });
    }
    throw new OfficeModuleError('DOCUMENT_NOT_FOUND', `Document "${documentId}" is not open in this session`, { documentId });
  }

  private register(sessionKey: object, record: OpenDocumentRecord): void {
    const map = this.sessionMap(sessionKey);
    const existingOwner = this.owners.get(record.documentId);
    if (existingOwner) {
      if (existingOwner === sessionKey) {
        throw new OfficeModuleError('DOCUMENT_EXISTS', `Document id "${record.documentId}" is already open in this session`, {
          documentId: record.documentId,
        });
      }
      throw new OfficeModuleError('SESSION_MISMATCH', `Document id "${record.documentId}" is already bound to a different session`, {
        documentId: record.documentId,
      });
    }
    map.set(record.documentId, record);
    this.owners.set(record.documentId, sessionKey);
  }

  private info(record: OpenDocumentRecord): OfficeDocumentInfo {
    const revision = record.session.revision;
    return {
      documentId: record.documentId,
      fileRef: record.fileRef,
      workspaceId: record.workspaceId,
      path: record.relativePath,
      format: record.format,
      revision: revision.revision,
      originalDigest: record.originalDigest,
      savedDigest: record.savedDigest,
      byteLength: revision.byteLength,
      dirty: revision.revision !== record.savedRevision,
    };
  }

  private validationOf(record: OpenDocumentRecord): OfficeDocumentValidation {
    const validation = record.session.inspect().validation;
    return {
      ok: validation.ok,
      errors: [...validation.errors],
      warnings: [...(validation.warnings ?? [])],
    };
  }

  private openSession(bytes: Uint8Array, format: DocumentFormat, documentId: string): DocumentSession {
    if (format === 'pptx') return PptxDocument.open(bytes, { documentId });
    if (format === 'docx') return DocxDocument.open(bytes, { documentId });
    return XlsxDocument.open(bytes, { documentId });
  }

  private async readFileBytes(absolutePath: string): Promise<Uint8Array> {
    const bytes = new Uint8Array(await readFile(absolutePath));
    if (bytes.length > this.maxDocumentBytes) {
      throw new OfficeModuleError(
        'LIMIT_EXCEEDED',
        `Document is ${bytes.length} bytes (limit ${this.maxDocumentBytes})`,
        { byteLength: bytes.length, maxDocumentBytes: this.maxDocumentBytes },
      );
    }
    return bytes;
  }

  async open(sessionKey: object, input: { workspaceId: string; path: string; documentId?: string }): Promise<OpenDocumentResult> {
    const target = await this.workspaces.resolve(input.workspaceId, input.path);
    if (!target.exists) {
      throw new OfficeModuleError('FILE_NOT_FOUND', `File not found in workspace "${target.workspaceId}": ${target.relativePath}`, {
        workspaceId: target.workspaceId,
        path: target.relativePath,
      });
    }
    let bytes: Uint8Array;
    try {
      bytes = await this.readFileBytes(target.absolutePath);
    } catch (error) {
      if (error instanceof OfficeModuleError) throw error;
      const code = (error as NodeJS.ErrnoException).code;
      if (code === 'ENOENT') {
        throw new OfficeModuleError('FILE_NOT_FOUND', `File not found: ${target.relativePath}`, {
          workspaceId: target.workspaceId,
          path: target.relativePath,
        });
      }
      throw new OfficeModuleError('SAVE_FAILED', `Could not read ${target.relativePath}`, { reason: code ?? 'read-failed' });
    }
    let format: DocumentFormat | null = null;
    try {
      format = detectFormat(bytes);
    } catch {
      // OPC 컨테이너가 아니면 detectFormat이 PackageError를 던진다 — 미지원 형식으로 정규화한다.
      format = null;
    }
    if (format === null) {
      throw new OfficeModuleError('UNSUPPORTED_FORMAT', `File is not a PPTX/DOCX/XLSX OPC package: ${target.relativePath}`, {
        workspaceId: target.workspaceId,
        path: target.relativePath,
      });
    }
    const documentId =
      input.documentId !== undefined && input.documentId.length > 0 ? input.documentId : `doc_${randomUUID()}`;
    if (input.documentId !== undefined) {
      const existingOwner = this.owners.get(documentId);
      if (existingOwner) {
        throw new OfficeModuleError(
          existingOwner === sessionKey ? 'DOCUMENT_EXISTS' : 'SESSION_MISMATCH',
          existingOwner === sessionKey
            ? `Document id "${documentId}" is already open in this session`
            : `Document id "${documentId}" is already bound to a different session`,
          { documentId },
        );
      }
    }
    const session = this.openSession(bytes, format, documentId);
    const digest = sha256Hex(bytes);
    const record: OpenDocumentRecord = {
      documentId,
      workspaceId: target.workspaceId,
      root: target.root,
      relativePath: target.relativePath,
      absolutePath: target.absolutePath,
      fileRef: fileRefFor(target.workspaceId, target.relativePath),
      format: formatOfSession(session.inspect()),
      session,
      originalDigest: digest,
      savedDigest: digest,
      savedRevision: session.revision.revision,
    };
    this.register(sessionKey, record);
    return { info: this.info(record), validation: this.validationOf(record) };
  }

  private buildCreateBytes(format: DocumentFormat, spec: unknown): Promise<Uint8Array> | Uint8Array {
    if (format === 'pptx') {
      const candidate = spec ?? {};
      const validation = validateSchema(candidate, PPTX_CREATE_INPUT_SCHEMA);
      if (!validation.ok) {
        throw new OfficeModuleError('INVALID_REQUEST', 'pptx create spec violates pptx.presentation.create input schema', {
          violations: validation.violations,
        });
      }
      return createPptx(candidate as Parameters<typeof createPptx>[0]);
    }
    if (format === 'docx') {
      const candidate = spec ?? {};
      const validation = validateSchema(candidate, DOCX_CREATE_INPUT_SCHEMA);
      if (!validation.ok) {
        throw new OfficeModuleError('INVALID_REQUEST', 'docx create spec violates docx.document.create input schema', {
          violations: validation.violations,
        });
      }
      return createDocx(candidate as Parameters<typeof createDocx>[0]);
    }
    const candidate = spec ?? {};
    const validation = validateSchema(candidate, XLSX_CREATE_SPEC_SCHEMA);
    if (!validation.ok) {
      throw new OfficeModuleError('INVALID_REQUEST', 'xlsx create spec violates XlsxCreateSpec schema', {
        violations: validation.violations,
      });
    }
    const workbook = workbookFromCreateSpec(candidate as XlsxCreateSpec);
    return writeXlsxBrowser(workbook);
  }

  /** 같은 documentId가 이미 이 세션/다른 세션에 바인딩됐는지 확인한다. */
  private assertDocumentIdAvailable(sessionKey: object, documentId: string): void {
    const existingOwner = this.owners.get(documentId);
    if (!existingOwner) return;
    throw new OfficeModuleError(
      existingOwner === sessionKey ? 'DOCUMENT_EXISTS' : 'SESSION_MISMATCH',
      existingOwner === sessionKey
        ? `Document id "${documentId}" is already open in this session`
        : `Document id "${documentId}" is already bound to a different session`,
      { documentId },
    );
  }

  private fileExistsError(workspaceId: string, relativePath: string): OfficeModuleError {
    return new OfficeModuleError('FILE_EXISTS', `Target already exists: ${relativePath}`, {
      workspaceId,
      path: relativePath,
    });
  }

  /**
   * 새 파일을 OS 수준 exclusive create로 commit한다(P1-2).
   *  - 임시 파일에 전체 바이트를 쓰고 fsync한 뒤 `link(temp, target)` — 대상이 이미 있으면
   *    커널이 EEXIST로 거절하므로 선행/기존 파일을 절대 덮어쓰지 않는다(원자적).
   *  - 하드링크를 지원하지 않는 파일시스템이면 `open(target, 'wx')`(O_CREAT|O_EXCL) 직접 쓰기로
   *    대체하고, 쓰기 실패 시 우리가 만든 파일만 정리한다.
   */
  private async commitNewFile(workspaceId: string, relativePath: string, absolutePath: string, bytes: Uint8Array): Promise<void> {
    const dir = dirname(absolutePath);
    const temp = join(dir, `.${basename(absolutePath)}.${randomUUID()}.tmp`);
    try {
      await writeTempFile(temp, bytes);
      try {
        await link(temp, absolutePath);
      } catch (error) {
        const code = errnoCode(error);
        if (code === 'EEXIST') throw this.fileExistsError(workspaceId, relativePath);
        if (code === 'EPERM' || code === 'ENOSYS' || code === 'ENOTSUP' || code === 'EOPNOTSUPP' || code === 'EXDEV') {
          await this.commitNewFileExclusive(workspaceId, relativePath, absolutePath, bytes);
          return;
        }
        throw error;
      }
      await syncDirectoryBestEffort(dir);
    } finally {
      await unlink(temp).catch(() => undefined);
    }
  }

  private async commitNewFileExclusive(
    workspaceId: string,
    relativePath: string,
    absolutePath: string,
    bytes: Uint8Array,
  ): Promise<void> {
    let handle;
    try {
      handle = await open(absolutePath, 'wx');
    } catch (error) {
      if (errnoCode(error) === 'EEXIST') throw this.fileExistsError(workspaceId, relativePath);
      throw error;
    }
    let committed = false;
    try {
      await handle.writeFile(bytes);
      await handle.sync();
      committed = true;
    } finally {
      await handle.close().catch(() => undefined);
      if (!committed) await unlink(absolutePath).catch(() => undefined);
    }
    await syncDirectoryBestEffort(dirname(absolutePath));
  }

  async create(sessionKey: object, input: CreateDocumentInput): Promise<OpenDocumentResult> {
    if (input.format !== 'pptx' && input.format !== 'docx' && input.format !== 'xlsx') {
      throw new OfficeModuleError('INVALID_REQUEST', `Unsupported format: ${String(input.format)}`, { field: 'format' });
    }
    const target = await this.workspaces.resolve(input.workspaceId, input.path);
    if (target.exists) {
      throw new OfficeModuleError('FILE_EXISTS', `Target already exists: ${target.relativePath}`, {
        workspaceId: target.workspaceId,
        path: target.relativePath,
      });
    }
    const bytes = await this.buildCreateBytes(input.format, input.spec);
    if (bytes.length > this.maxDocumentBytes) {
      throw new OfficeModuleError('LIMIT_EXCEEDED', `Created document is ${bytes.length} bytes (limit ${this.maxDocumentBytes})`, {
        byteLength: bytes.length,
        maxDocumentBytes: this.maxDocumentBytes,
      });
    }
    const documentId =
      input.documentId !== undefined && input.documentId.length > 0 ? input.documentId : `doc_${randomUUID()}`;
    this.assertDocumentIdAvailable(sessionKey, documentId);
    // 새 파일 commit은 락 임계 구역 안에서 OS 배타적 생성으로만 한다(기존/선행 파일 덮어쓰기 금지).
    await mkdir(dirname(target.absolutePath), { recursive: true });
    const lockKey = await canonicalLockKey(target.absolutePath, false);
    try {
      await withPathLock(lockKey, async () => {
        // 락 획득 후 대상 경로를 실제 파일시스템에서 다시 해석한다(경로 경계·symlink·선점 생성 재검사).
        const fresh = await this.workspaces.resolve(input.workspaceId, input.path);
        if (fresh.exists) {
          throw new OfficeModuleError('FILE_EXISTS', `Target already exists: ${fresh.relativePath}`, {
            workspaceId: fresh.workspaceId,
            path: fresh.relativePath,
          });
        }
        this.assertDocumentIdAvailable(sessionKey, documentId);
        await this.commitNewFile(fresh.workspaceId, fresh.relativePath, fresh.absolutePath, bytes);
      });
    } catch (error) {
      if (error instanceof OfficeModuleError) throw error;
      if (errnoCode(error) === 'LOCK_TIMEOUT') {
        throw new OfficeModuleError('SAVE_FAILED', `Timed out waiting for the file lock: ${target.relativePath}`, {
          reason: 'lock-timeout',
        });
      }
      throw new OfficeModuleError('SAVE_FAILED', `Could not write ${target.relativePath}`, {
        reason: errnoCode(error) ?? 'write-failed',
      });
    }
    const session = this.openSession(bytes, input.format, documentId);
    const digest = sha256Hex(bytes);
    const record: OpenDocumentRecord = {
      documentId,
      workspaceId: target.workspaceId,
      root: target.root,
      relativePath: target.relativePath,
      absolutePath: target.absolutePath,
      fileRef: fileRefFor(target.workspaceId, target.relativePath),
      format: input.format,
      session,
      originalDigest: digest,
      savedDigest: digest,
      savedRevision: session.revision.revision,
    };
    this.register(sessionKey, record);
    return { info: this.info(record), validation: this.validationOf(record) };
  }

  async save(sessionKey: object, input: { documentId: string; expectedRevision: string }): Promise<SaveDocumentResult> {
    const initial = this.requireDocument(sessionKey, input.documentId);
    const lockKey = await canonicalLockKey(initial.absolutePath, true);
    try {
      return await withPathLock(lockKey, () => this.saveLocked(sessionKey, input, initial));
    } catch (error) {
      if (error instanceof OfficeModuleError) throw error;
      if (errnoCode(error) === 'LOCK_TIMEOUT') {
        throw new OfficeModuleError('SAVE_FAILED', `Timed out waiting for the file lock: ${initial.relativePath}`, {
          documentId: initial.documentId,
          reason: 'lock-timeout',
        });
      }
      throw error;
    }
  }

  /**
   * 저장 임계 구역(P1-3) — `withPathLock` 안에서만 호출한다.
   * 세션 유효성·리비전 → 실제 경로 재검사 → 디스크 sha256 vs `savedDigest` → 임시 파일 쓰기·fsync
   * → atomic rename → `savedDigest`/`savedRevision` 갱신을 하나로 묶는다. 검증과 commit 사이에
   * 다른 세션의 저장이 끼어들 수 없다.
   */
  private async saveLocked(
    sessionKey: object,
    input: { documentId: string; expectedRevision: string },
    initial: OpenDocumentRecord,
  ): Promise<SaveDocumentResult> {
    // 락을 기다리는 사이 세션 바인딩이 바뀌지 않았는지 다시 확인한다.
    const record = this.requireDocument(sessionKey, input.documentId);
    if (record !== initial) {
      throw new OfficeModuleError('STALE_REVISION', 'Document was closed and rebound while waiting to save', {
        documentId: record.documentId,
        expectedRevision: input.expectedRevision,
        currentRevision: record.session.revision.revision,
      });
    }
    const currentRevision = record.session.revision.revision;
    if (input.expectedRevision !== currentRevision) {
      throw new OfficeModuleError('STALE_REVISION', 'expectedRevision does not match current document revision', {
        documentId: record.documentId,
        expectedRevision: input.expectedRevision,
        currentRevision,
      });
    }
    // 실제 경로 재검사 — 락 대기 중 symlink·경로 경계가 바뀌지 않았는지 다시 해석한다.
    let target;
    try {
      target = await this.workspaces.resolve(record.workspaceId, record.relativePath);
    } catch (error) {
      if (error instanceof OfficeModuleError) throw error;
      throw new OfficeModuleError('EXTERNAL_MODIFICATION', `File on disk is no longer resolvable: ${record.relativePath}`, {
        documentId: record.documentId,
        reason: 'path-unresolved',
      });
    }
    if (target.absolutePath !== record.absolutePath) {
      throw new OfficeModuleError('EXTERNAL_MODIFICATION', `Target path changed while waiting to save: ${record.relativePath}`, {
        documentId: record.documentId,
        reason: 'path-changed',
      });
    }
    // 디스크 원본 digest 검증 — 외부 변경이나 다른 세션의 선행 저장이 있으면 덮어쓰지 않는다.
    let diskBytes: Uint8Array;
    try {
      diskBytes = new Uint8Array(await readFile(target.absolutePath));
    } catch (error) {
      const code = errnoCode(error);
      throw new OfficeModuleError('EXTERNAL_MODIFICATION', `File on disk is no longer readable: ${record.relativePath}`, {
        documentId: record.documentId,
        reason: code === 'ENOENT' ? 'file-missing' : 'read-failed',
      });
    }
    const diskDigest = sha256Hex(diskBytes);
    if (diskDigest !== record.savedDigest) {
      throw new OfficeModuleError(
        'EXTERNAL_MODIFICATION',
        'File on disk changed after open/last save (original digest mismatch) — refusing to overwrite',
        {
          documentId: record.documentId,
          expectedDigest: record.savedDigest,
          actualDigest: diskDigest,
        },
      );
    }
    const bytes = await record.session.export();
    const sha256 = sha256Hex(bytes);
    const temp = join(dirname(target.absolutePath), `.${basename(target.absolutePath)}.${randomUUID()}.tmp`);
    try {
      await writeTempFile(temp, bytes);
      await rename(temp, target.absolutePath);
      await syncDirectoryBestEffort(dirname(target.absolutePath));
    } catch (error) {
      await unlink(temp).catch(() => undefined);
      throw new OfficeModuleError('SAVE_FAILED', `Could not save ${record.relativePath}`, {
        reason: errnoCode(error) ?? 'write-failed',
      });
    }
    const previousDigest = record.savedDigest;
    record.savedDigest = sha256;
    record.savedRevision = record.session.revision.revision;
    return {
      documentId: record.documentId,
      fileRef: record.fileRef,
      workspaceId: record.workspaceId,
      path: record.relativePath,
      format: record.format,
      revision: record.session.revision.revision,
      sha256,
      byteLength: bytes.length,
      previousDigest,
      noOp: sha256 === previousDigest,
    };
  }

  close(sessionKey: object, documentId: string): { documentId: string; closed: true } {
    const record = this.requireDocument(sessionKey, documentId);
    this.sessionMap(sessionKey).delete(record.documentId);
    this.owners.delete(record.documentId);
    return { documentId: record.documentId, closed: true };
  }

  validate(sessionKey: object, documentId: string): ValidateDocumentResult {
    const record = this.requireDocument(sessionKey, documentId);
    const inventory = record.session.inspect();
    return {
      documentId: record.documentId,
      revision: record.session.revision.revision,
      validation: {
        ok: inventory.validation.ok,
        errors: [...inventory.validation.errors],
        warnings: [...(inventory.validation.warnings ?? [])],
      },
      parts: inventory.parts.length,
      objects: inventory.objects.length,
      unsupported: [...new Set(inventory.unsupported.map((entry) => entry.feature))].sort(),
    };
  }

  list(sessionKey: object): { workspaces: Array<{ id: string }>; documents: OfficeDocumentListEntry[] } {
    const map = this.sessionMap(sessionKey);
    const documents = [...map.values()]
      .map((record): OfficeDocumentListEntry => {
        const info = this.info(record);
        return {
          documentId: info.documentId,
          fileRef: info.fileRef,
          workspaceId: info.workspaceId,
          path: info.path,
          format: info.format,
          revision: info.revision,
          dirty: info.dirty,
        };
      })
      .sort((a, b) => (a.documentId < b.documentId ? -1 : a.documentId > b.documentId ? 1 : 0));
    return { workspaces: this.workspaces.ids().map((id) => ({ id })), documents };
  }
}
