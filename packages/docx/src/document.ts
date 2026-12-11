/**
 * DOCX 엔진 (WO-0000A 범위) — 열기 → 주소 지정 → 편집 → 내보내기.
 *
 * 본문 파트는 파일명이 아니라 패키지 루트 관계(`…/officeDocument`)로 찾는다.
 * 머리글·바닥글도 같은 관계 규칙으로 해석하며, 파트 이름을 직접 지정해 편집할 수 있다.
 *
 * 편집은 `w:t` 런 내부 구간만 바꾼다. 스타일·번호매기기·이미지·각주·customXml은
 * 손대지 않으므로 파트 매니페스트 diff에서 빠진다.
 */

import {
  DEFAULT_EXECUTION_LIMITS,
  type DocumentIdentity,
  type DocumentInventory,
  type DocumentRevision,
  type DocumentSession,
  type ExecutionContext,
  type ExecutionLimits,
  type ExecutionResult,
  type ObjectSummary,
  type OfficeCommand,
  type ExecutionMeta,
  type OperationError,
  type SchemaValidationResult,
  type UnsupportedFeatureReport,
} from '@pkpilot0026/contracts';
import {
  failResult,
  identityFor,
  metaFor,
  monotonicMs,
  okResult,
  operationError,
  revisionOf,
  unsupportedFeature,
  validateSchema,
} from '@pkpilot0026/core';
import {
  OoxmlPackage,
  PackageError,
  PackagePartStore,
  applyTextEdits,
  asPackageError,
  diffManifests,
  resolveTarget,
  scanDocxRuns,
  type PackageValidation,
  type PartRecord,
  type TableCellRef,
  type TextRunRecord,
} from '@pkpilot0026/opc';

import { DOCX_SET_TEXT_INPUT_SCHEMA } from './schemas.js';

export const DOCX_DOCUMENT_PART = 'word/document.xml' as const;
const FUNCTION_VERSION = '1.0.0';

export interface ParagraphAddress {
  kind: 'paragraph';
  partName?: string;
  paragraphIndex: number;
  runIndex: number;
}

export interface TableCellAddress {
  kind: 'tableCell';
  partName?: string;
  table: number;
  row: number;
  col: number;
  runIndex: number;
}

export type DocxAddress = ParagraphAddress | TableCellAddress;

export interface SetDocxTextRequest {
  kind: 'paragraph' | 'tableCell';
  partName?: string;
  paragraphIndex?: number;
  table?: number;
  row?: number;
  col?: number;
  runIndex: number;
  text: string;
  expectedText?: string;
}

export interface DocxRunView {
  partName: string;
  paragraphIndex: number;
  runIndex: number;
  text: string;
  cell: TableCellRef | null;
}

export interface SetDocxTextValue {
  partName: string;
  before: string;
  after: string;
  target: DocxAddress;
}

export interface DocxOpenOptions {
  documentId?: string;
  source?: DocumentIdentity['source'];
  limits?: ExecutionLimits;
  validatePackage?: boolean;
}

interface Snapshot {
  parts: Map<string, Uint8Array>;
  revision: DocumentRevision;
}

export class DocxDocument implements DocumentSession {
  readonly format = 'docx' as const;
  readonly identity: DocumentIdentity;

  private readonly pkg: OoxmlPackage;
  private readonly store: PackagePartStore;
  private readonly bytesIn: Uint8Array;
  private readonly limits: ExecutionLimits;
  private readonly mainPart: string;
  private current: DocumentRevision;

  private constructor(
    pkg: OoxmlPackage,
    bytes: Uint8Array,
    identity: DocumentIdentity,
    limits: ExecutionLimits,
    mainPart: string,
  ) {
    this.pkg = pkg;
    this.store = new PackagePartStore(pkg);
    this.bytesIn = bytes;
    this.identity = identity;
    this.limits = limits;
    this.mainPart = mainPart;
    this.current = revisionOf(bytes);
  }

  static open(bytes: Uint8Array, options: DocxOpenOptions = {}): DocxDocument {
    const limits = options.limits ?? DEFAULT_EXECUTION_LIMITS;
    const pkg = OoxmlPackage.open(bytes, { limits, validate: options.validatePackage ?? false });
    const main = pkg.mainDocumentPart();
    if (!main || !pkg.has(main)) {
      throw new PackageError('INVALID_PACKAGE', '메인 문서 파트(word/document.xml)를 찾을 수 없다');
    }
    if (options.validatePackage ?? true) {
      const validation = pkg.validate();
      if (!validation.ok) {
        throw new PackageError('INVALID_PACKAGE', validation.errors.join('; '), {
          details: { errors: validation.errors },
        });
      }
    }
    const identity = identityFor('docx', bytes, {
      ...(options.documentId ? { documentId: options.documentId } : {}),
      ...(options.source ? { source: options.source } : {}),
    });
    return new DocxDocument(pkg, bytes, identity, limits, main);
  }

  get revision(): DocumentRevision {
    return this.current;
  }

  /** 본문 파트 — 관계 그래프에서 해석한 값. */
  get bodyPartName(): string {
    return this.mainPart;
  }

  /** 머리글·바닥글 파트 목록(관계 그래프 기준, 중복 제거). */
  headerFooterParts(): string[] {
    const out = new Set<string>();
    for (const [source, rels] of this.pkg.relationships) {
      for (const rel of rels) {
        if (!rel.type.endsWith('/header') && !rel.type.endsWith('/footer')) continue;
        const target = resolveTarget(source, rel);
        if (target && this.pkg.has(target)) out.add(target);
      }
    }
    return [...out];
  }

  context(): ExecutionContext {
    return {
      document: this.identity,
      revision: this.current,
      parts: this.store,
      limits: this.limits,
      format: 'docx',
    };
  }

  /* ---------------------------------------------------------------- */
  /* 조회                                                              */
  /* ---------------------------------------------------------------- */

  runs(partName?: string): DocxRunView[] {
    const name = partName ?? this.bodyPartName;
    if (!this.pkg.has(name)) {
      throw new PackageError('PART_NOT_FOUND', `${name} 파트가 없다`, { partName: name });
    }
    return scanDocxRuns(this.pkg.xml(name), name).map((run) => ({
      partName: name,
      paragraphIndex: run.paragraphIndex,
      runIndex: run.runIndex,
      text: run.text,
      cell: run.cell,
    }));
  }

  /** 모든 편집 가능 파트(본문 + 머리글/바닥글)의 런. */
  allRuns(): DocxRunView[] {
    const parts = [this.bodyPartName, ...this.headerFooterParts()];
    return parts.flatMap((part) => (this.pkg.has(part) ? this.runs(part) : []));
  }

  findRuns(text: string, options: { exact?: boolean } = {}): DocxRunView[] {
    const exact = options.exact ?? true;
    return this.allRuns().filter((run) => (exact ? run.text.trim() === text : run.text.includes(text)));
  }

  /* ---------------------------------------------------------------- */
  /* 편집                                                              */
  /* ---------------------------------------------------------------- */

  setText(request: SetDocxTextRequest): ExecutionResult<SetDocxTextValue> {
    const context = this.context();
    const schema = validateSchema(request, DOCX_SET_TEXT_INPUT_SCHEMA);
    if (!schema.ok) {
      return this.fail('INVALID_REQUEST', describeViolations(schema), context, undefined, schema);
    }

    const partName = request.partName ?? this.bodyPartName;
    const snapshot = this.snapshot();
    try {
      if (!this.pkg.has(partName)) {
        return this.fail('PART_NOT_FOUND', `${partName} 파트가 이 패키지에 없다`, context, partName);
      }
      const runs = scanDocxRuns(this.pkg.xml(partName), partName);
      const target = resolveDocxTarget(runs, request);
      if (target.kind === 'none') return this.fail('TARGET_NOT_FOUND', target.message, context, partName);
      if (target.kind === 'many') {
        return this.fail('AMBIGUOUS_TARGET', `${target.count}개 런이 같은 주소를 가리킨다`, context, partName);
      }
      const run = target.run;
      if (request.expectedText !== undefined && run.text !== request.expectedText) {
        return this.fail(
          'STALE_REVISION',
          `현재 텍스트는 "${run.text}"이고 기대값은 "${request.expectedText}"다`,
          context,
          partName,
        );
      }

      const beforeManifest = this.pkg.manifest();
      const edited = applyTextEdits(this.pkg.xml(partName), [{ run, text: request.text }]);
      const changed = edited.results.some((result) => result.changedRange !== null);
      if (changed) this.pkg.setXml(partName, edited.xml);

      const committed = this.commitOrRollback(snapshot, context, partName, beforeManifest);
      if (!committed.ok) return committed;

      const address: DocxAddress =
        request.kind === 'paragraph'
          ? { kind: 'paragraph', partName, paragraphIndex: request.paragraphIndex ?? 0, runIndex: request.runIndex }
          : {
              kind: 'tableCell',
              partName,
              table: request.table ?? 0,
              row: request.row ?? 0,
              col: request.col ?? 0,
              runIndex: request.runIndex,
            };
      return okResult(
        { partName, before: run.text, after: request.text, target: address },
        this.meta('docx.text.set', context, committed.changedParts),
      );
    } catch (error) {
      this.rollback(snapshot);
      return this.failFromError(error, context);
    }
  }

  /* ---------------------------------------------------------------- */
  /* 내보내기·검증                                                     */
  /* ---------------------------------------------------------------- */

  export(): Promise<Uint8Array> {
    const diff = this.store.diffSinceOpen();
    return Promise.resolve(diff.identicalPayload ? this.bytesIn : this.pkg.save());
  }

  save(): Uint8Array {
    const diff = this.store.diffSinceOpen();
    return diff.identicalPayload ? this.bytesIn : this.pkg.save();
  }

  validate(): PackageValidation {
    return this.store.validate();
  }

  inspect(): DocumentInventory {
    const objects: ObjectSummary[] = [];
    objects.push({
      object: { partName: this.bodyPartName, kind: 'paragraph', locator: { partName: this.bodyPartName } },
    });
    for (const run of this.allRuns()) {
      const locator: Record<string, string | number | boolean> = run.cell
        ? { table: run.cell.table, row: run.cell.row, col: run.cell.col, runIndex: run.runIndex }
        : { partName: run.partName, paragraphIndex: run.paragraphIndex, runIndex: run.runIndex };
      objects.push({
        object: {
          partName: run.partName,
          kind: run.cell ? 'tableCell' : 'run',
          locator,
        },
        text: run.text,
      });
    }
    return {
      identity: this.identity,
      revision: this.current,
      format: 'docx',
      parts: this.pkg.manifest(),
      objects,
      validation: this.validate(),
      unsupported: this.unsupportedFeatures(),
    };
  }

  unsupportedFeatures(): UnsupportedFeatureReport[] {
    const reports: UnsupportedFeatureReport[] = [];
    const hasPrefix = (prefix: string) => [...this.pkg.parts.keys()].some((name) => name.startsWith(prefix));
    if (hasPrefix('word/footnotes')) {
      reports.push(unsupportedFeature('footnote.text', { detail: '각주 파트는 보존되며 편집 대상이 아니다' }));
    }
    if (hasPrefix('word/media/')) {
      reports.push(unsupportedFeature('media.image', { detail: '이미지는 바이트 그대로 보존된다' }));
    }
    if (hasPrefix('customXml/')) {
      reports.push(unsupportedFeature('customXml.item', { detail: 'customXml 파트는 보존된다' }));
    }
    if (hasPrefix('word/numbering')) {
      reports.push(unsupportedFeature('numbering.definition', { detail: '번호매기기 정의는 보존된다' }));
    }
    if ([...this.pkg.parts.keys()].some((name) => name.toLowerCase().endsWith('vbaproject.bin'))) {
      reports.push(unsupportedFeature('macro.vbaProject', { detail: '매크로는 실행하지 않으며 식별만 한다' }));
    }
    return reports;
  }

  async execute<Res = unknown>(command: OfficeCommand): Promise<ExecutionResult<Res>> {
    if (command.expectedRevision && command.expectedRevision !== this.current.revision) {
      return this.fail(
        'STALE_REVISION',
        `문서 리비전이 ${this.current.revision}이다(기대 ${command.expectedRevision})`,
        this.context(),
      ) as ExecutionResult<Res>;
    }
    switch (command.functionId) {
      case 'docx.text.set':
        return this.setText(command.request as SetDocxTextRequest) as ExecutionResult<Res>;
      default:
        return this.fail(
          'UNSUPPORTED_FEATURE',
          `${command.functionId} 함수는 이 엔진 버전에 없다`,
          this.context(),
        ) as ExecutionResult<Res>;
    }
  }

  /* ---------------------------------------------------------------- */
  /* 내부                                                              */
  /* ---------------------------------------------------------------- */

  private snapshot(): Snapshot {
    return { parts: this.store.snapshot(), revision: this.current };
  }

  private rollback(snapshot: Snapshot): void {
    this.store.restore(snapshot.parts);
    this.current = snapshot.revision;
  }

  /**
   * 쓰기 후 구조 검증 + 이번 호출의 변경 파트 계산.
   * `changedParts`는 **이 호출이** 바꾼 파트다(누적이 아니다). 그래야 같은 값을 다시 쓰는
   * 멱등 호출이 `[]`를 보고하고, Workbench가 "저장할 것이 없다"를 정확히 알 수 있다.
   */
  private commitOrRollback(
    snapshot: Snapshot,
    context: ExecutionContext,
    partName: string | undefined,
    beforeManifest: PartRecord[],
  ): { ok: true; changedParts: string[] } | { ok: false; error: OperationError; meta: ExecutionResult<unknown>['meta'] } {
    const validation = this.store.validate();
    if (!validation.ok) {
      this.rollback(snapshot);
      const failure = this.fail('INTERNAL', `패키지가 깨졌다: ${validation.errors.join('; ')}`, context, partName);
      return { ok: false, error: failure.error, meta: failure.meta };
    }
    const diff = diffManifests(beforeManifest, this.pkg.manifest());
    const changedParts = [...diff.changed, ...diff.added, ...diff.removed];
    if (changedParts.length > 0) this.current = revisionOf(this.pkg.save(), snapshot.revision);
    return { ok: true, changedParts };
  }

  private meta(functionId: string, context: ExecutionContext, changedParts: string[], started = monotonicMs()): ExecutionResult<unknown>['meta'] {
    const wrote = changedParts.length > 0;
    const bytesAfter = wrote ? this.pkg.save() : this.bytesIn;
    return metaFor({
      functionId,
      functionVersion: FUNCTION_VERSION,
      documentType: 'docx',
      revisionBefore: context.revision.revision,
      revisionAfter: wrote ? revisionOf(bytesAfter).revision : context.revision.revision,
      bytesBefore: this.bytesIn.length,
      bytesAfter: wrote ? bytesAfter.length : this.bytesIn.length,
      durationMs: Math.round((monotonicMs() - started) * 100) / 100,
      changedParts,
      unsupported: this.unsupportedFeatures(),
    });
  }

  private fail(
    code: Parameters<typeof operationError>[0],
    message: string,
    context: ExecutionContext,
    partName?: string,
    schema?: SchemaValidationResult,
  ): { ok: false; error: OperationError; meta: ExecutionMeta } {
    const error = operationError(code, message, {
      ...(partName ? { partName } : {}),
      ...(schema ? { details: { violations: schema.violations } } : {}),
    });
    return failResult<never>(error, this.meta('docx.text.set', context, [])) as { ok: false; error: OperationError; meta: ExecutionMeta };
  }

  private failFromError(error: unknown, context: ExecutionContext): { ok: false; error: OperationError; meta: ExecutionMeta } {
    const packageError = asPackageError(error);
    return this.fail(packageError.code, packageError.message, context, packageError.partName);
  }
}

type TargetResolution =
  | { kind: 'ok'; run: TextRunRecord }
  | { kind: 'none'; message: string }
  | { kind: 'many'; count: number };

function resolveDocxTarget(runs: TextRunRecord[], request: SetDocxTextRequest): TargetResolution {
  let candidates: TextRunRecord[];
  if (request.kind === 'paragraph') {
    candidates = runs.filter(
      (run) =>
        run.cell === null &&
        run.paragraphIndex === (request.paragraphIndex ?? -1) &&
        run.runIndex === request.runIndex,
    );
  } else {
    const cellRuns = runs.filter(
      (run) =>
        run.cell !== null &&
        run.cell.table === (request.table ?? -1) &&
        run.cell.row === (request.row ?? -1) &&
        run.cell.col === (request.col ?? -1),
    );
    candidates = cellRuns.filter((_, index) => index === request.runIndex);
  }
  if (candidates.length === 0) {
    return {
      kind: 'none',
      message:
        request.kind === 'paragraph'
          ? `paragraph=${request.paragraphIndex} run=${request.runIndex} 런이 없다`
          : `table=${request.table} row=${request.row} col=${request.col} run=${request.runIndex} 런이 없다`,
    };
  }
  const unique = candidates.filter(
    (run, index, list) => list.findIndex((other) => other.elementStart === run.elementStart) === index,
  );
  if (unique.length > 1) return { kind: 'many', count: unique.length };
  return { kind: 'ok', run: unique[0]! };
}

function describeViolations(result: SchemaValidationResult): string {
  return result.violations.map((violation) => `${violation.path}: ${violation.message}`).join('; ');
}
