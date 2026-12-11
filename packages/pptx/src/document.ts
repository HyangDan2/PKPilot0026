/**
 * PPTX 엔진 (WO-0000A 범위) — 열기 → 주소 지정 → 편집 → 내보내기.
 *
 * 편집 원칙: 생성 라이브러리로 문서를 다시 만들지 않는다. OPC 파트를 ZIP 수준에서 열고,
 * 대상 런의 텍스트만 바꾸고, 나머지는 바이트 그대로 재패키징한다. 그래야 미지원 객체
 * (차트·임베디드 워크북·customXml·노트)가 0건 유실된다.
 *
 * 변경 알림은 파트 매니페스트 diff 하나에서만 나온다(`meta.changedParts`).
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
  scanPptxRuns,
  type PackageValidation,
  type PartRecord,
  type TableCellRef,
  type TextRunRecord,
} from '@pkpilot0026/opc';

import { SET_TEXTS_INPUT_SCHEMA, SET_TEXT_INPUT_SCHEMA } from './schemas.js';

export const PPTX_PRESENTATION_PART = 'ppt/presentation.xml' as const;
const SLIDE_REL_SUFFIX = '/slide';
const NOTES_REL_SUFFIX = '/notesSlide';
const FUNCTION_VERSION = '1.0.0';

export interface SlideRef {
  /** `p:sldIdLst` 기준 1부터 시작하는 위치. */
  position: number;
  partName: string;
  notesPartName: string | null;
}

export interface PptxRunView {
  slideIndex: number;
  partName: string;
  shapeId: string;
  shapeName: string | null;
  paragraphIndex: number;
  runIndex: number;
  text: string;
  cell: TableCellRef | null;
}

export interface SetTextRequest {
  slideIndex: number;
  shapeId?: string;
  paragraphIndex: number;
  runIndex: number;
  text: string;
  expectedText?: string;
}

export interface SetTextValue {
  partName: string;
  slideIndex: number;
  shapeId: string;
  paragraphIndex: number;
  runIndex: number;
  before: string;
  after: string;
}

export interface SetTextsRequest {
  operations: SetTextRequest[];
  atomicity?: 'all-or-nothing' | 'best-effort';
}

export interface SetTextsValue {
  applied: SetTextValue[];
  partsChanged: string[];
}

export interface PptxOpenOptions {
  documentId?: string;
  source?: DocumentIdentity['source'];
  limits?: ExecutionLimits;
  /** 열 때 전체 구조 검증(기본 `true`). */
  validatePackage?: boolean;
}

interface Snapshot {
  parts: Map<string, Uint8Array>;
  revision: DocumentRevision;
}

export class PptxDocument implements DocumentSession {
  readonly format = 'pptx' as const;
  readonly identity: DocumentIdentity;

  private readonly pkg: OoxmlPackage;
  private readonly store: PackagePartStore;
  private readonly bytesIn: Uint8Array;
  private readonly limits: ExecutionLimits;
  private current: DocumentRevision;

  private constructor(pkg: OoxmlPackage, bytes: Uint8Array, identity: DocumentIdentity, limits: ExecutionLimits) {
    this.pkg = pkg;
    this.store = new PackagePartStore(pkg);
    this.bytesIn = bytes;
    this.identity = identity;
    this.limits = limits;
    this.current = revisionOf(bytes);
  }

  /** 바이트에서 연다. PPTX가 아니면 `INVALID_PACKAGE`. */
  static open(bytes: Uint8Array, options: PptxOpenOptions = {}): PptxDocument {
    const limits = options.limits ?? DEFAULT_EXECUTION_LIMITS;
    const pkg = OoxmlPackage.open(bytes, { limits, validate: options.validatePackage ?? false });
    if (!pkg.has(PPTX_PRESENTATION_PART)) {
      throw new PackageError('INVALID_PACKAGE', `${PPTX_PRESENTATION_PART}가 없다 — PPTX가 아니다`, {
        partName: PPTX_PRESENTATION_PART,
      });
    }
    if (options.validatePackage ?? true) {
      const validation = pkg.validate();
      if (!validation.ok) {
        throw new PackageError('INVALID_PACKAGE', validation.errors.join('; '), {
          details: { errors: validation.errors },
        });
      }
    }
    const identity = identityFor('pptx', bytes, {
      ...(options.documentId ? { documentId: options.documentId } : {}),
      ...(options.source ? { source: options.source } : {}),
    });
    return new PptxDocument(pkg, bytes, identity, limits);
  }

  get revision(): DocumentRevision {
    return this.current;
  }

  context(): ExecutionContext {
    return {
      document: this.identity,
      revision: this.current,
      parts: this.store,
      limits: this.limits,
      format: 'pptx',
    };
  }

  /* ---------------------------------------------------------------- */
  /* 조회                                                              */
  /* ---------------------------------------------------------------- */

  /** 슬라이드 순서는 파일명이 아니라 `p:sldIdLst` + 관계 그래프에서 나온다. */
  slides(): SlideRef[] {
    const xml = this.pkg.xml(PPTX_PRESENTATION_PART);
    const rels = this.pkg.relationshipsOf(PPTX_PRESENTATION_PART);
    const byId = new Map(rels.map((rel) => [rel.id, rel]));
    const slides: SlideRef[] = [];
    for (const match of xml.matchAll(/<p:sldId\b[^>]*>/g)) {
      const relId = /r:id="([^"]+)"/.exec(match[0])?.[1];
      const rel = relId ? byId.get(relId) : undefined;
      if (!rel || !rel.type.endsWith(SLIDE_REL_SUFFIX)) continue;
      const target = resolveTarget(PPTX_PRESENTATION_PART, rel);
      if (!target || !this.pkg.has(target)) continue;
      slides.push({ position: slides.length + 1, partName: target, notesPartName: this.notesPartName(target) });
    }
    return slides;
  }

  private notesPartName(slidePart: string): string | null {
    const rel = this.pkg.relationshipsOf(slidePart).find((entry) => entry.type.endsWith(NOTES_REL_SUFFIX));
    if (!rel) return null;
    return resolveTarget(slidePart, rel);
  }

  slideAt(slideIndex: number): SlideRef {
    const slide = this.slides()[slideIndex - 1];
    if (!slide) {
      throw new PackageError('TARGET_NOT_FOUND', `${slideIndex}번 슬라이드가 없다`, {
        details: { slideIndex },
      });
    }
    return slide;
  }

  runs(slideIndex: number): PptxRunView[] {
    const slide = this.slideAt(slideIndex);
    return scanPptxRuns(this.pkg.xml(slide.partName), slide.partName).map((run) => toView(slide.position, run));
  }

  allRuns(): PptxRunView[] {
    return this.slides().flatMap((slide) => this.runs(slide.position));
  }

  /** 텍스트로 런을 찾는다(기본: trim 후 완전 일치). */
  findRuns(text: string, options: { exact?: boolean } = {}): PptxRunView[] {
    const exact = options.exact ?? true;
    return this.allRuns().filter((run) => (exact ? run.text.trim() === text : run.text.includes(text)));
  }

  /* ---------------------------------------------------------------- */
  /* 편집                                                              */
  /* ---------------------------------------------------------------- */

  setText(request: SetTextRequest): ExecutionResult<SetTextValue> {
    const context = this.context();
    const schema = validateRequest(SET_TEXT_INPUT_SCHEMA, request);
    if (!schema.ok) return this.fail('INVALID_REQUEST', describeViolations(schema), context, undefined, schema);

    const snapshot = this.snapshot();
    try {
      const slide = this.slideAt(request.slideIndex);
      const candidates = scanPptxRuns(this.pkg.xml(slide.partName), slide.partName).filter(
        (run) =>
          run.paragraphIndex === request.paragraphIndex &&
          run.runIndex === request.runIndex &&
          (request.shapeId === undefined || run.shapeId === request.shapeId),
      );
      if (candidates.length === 0) {
        return this.fail(
          'TARGET_NOT_FOUND',
          `슬라이드 ${request.slideIndex}에 shape=${request.shapeId ?? '*'} paragraph=${request.paragraphIndex} run=${request.runIndex} 런이 없다`,
          context,
          slide.partName,
        );
      }
      if (candidates.length > 1) {
        return this.fail(
          'AMBIGUOUS_TARGET',
          `${candidates.length}개 런이 같은 주소를 가리킨다. shapeId를 지정해야 한다`,
          context,
          slide.partName,
        );
      }
      const run = candidates[0]!;
      if (request.expectedText !== undefined && run.text !== request.expectedText) {
        return this.fail(
          'STALE_REVISION',
          `현재 텍스트는 "${run.text}"이고 기대값은 "${request.expectedText}"다`,
          context,
          run.partName,
        );
      }

      const beforeManifest = this.pkg.manifest();
      const edited = applyTextEdits(this.pkg.xml(run.partName), [{ run, text: request.text }]);
      const changed = edited.results.some((result) => result.changedRange !== null);
      if (changed) this.pkg.setXml(run.partName, edited.xml);

      const committed = this.commitOrRollback(snapshot, context, run.partName, beforeManifest);
      if (!committed.ok) return committed;

      return okResult(
        {
          partName: run.partName,
          slideIndex: request.slideIndex,
          shapeId: run.shapeId ?? '',
          paragraphIndex: run.paragraphIndex,
          runIndex: run.runIndex,
          before: run.text,
          after: request.text,
        },
        this.meta('pptx.text.set', context, committed.changedParts),
      );
    } catch (error) {
      this.rollback(snapshot);
      return this.failFromError(error, context);
    }
  }

  /** 여러 런을 한 번에. `all-or-nothing`이면 하나라도 실패할 때 아무것도 쓰지 않는다. */
  setTexts(request: SetTextsRequest): ExecutionResult<SetTextsValue> {
    const context = this.context();
    const schema = validateRequest(SET_TEXTS_INPUT_SCHEMA, request);
    if (!schema.ok) return this.fail('INVALID_REQUEST', describeViolations(schema), context, undefined, schema);

    const before = this.current;
    const atomicity = request.atomicity ?? 'all-or-nothing';
    const snapshot = this.snapshot();
    const beforeManifest = this.pkg.manifest();
    const applied: SetTextValue[] = [];
    const changed = new Set<string>();

    for (const operation of request.operations) {
      const result = this.setText(operation);
      if (!result.ok) {
        if (atomicity === 'all-or-nothing') {
          this.rollback(snapshot);
          return {
            ok: false,
            error: { ...result.error, code: result.error.code === 'INVALID_REQUEST' ? 'INVALID_REQUEST' : 'BATCH_CONFLICT' },
            meta: this.meta('pptx.text.setBatch', { ...context, revision: before }, []),
          };
        }
        continue;
      }
      applied.push(result.value);
      for (const part of result.meta.changedParts) changed.add(part);
    }

    const diff = diffManifests(beforeManifest, this.pkg.manifest());
    const changedParts = [...new Set([...changed, ...diff.changed, ...diff.added, ...diff.removed])];
    return okResult(
      { applied, partsChanged: changedParts },
      this.meta('pptx.text.setBatch', context, changedParts),
    );
  }

  /* ---------------------------------------------------------------- */
  /* 내보내기·검증                                                     */
  /* ---------------------------------------------------------------- */

  /** 변경이 없으면 **원본 바이트를 그대로** 돌려준다(No-op 보존). */
  export(): Promise<Uint8Array> {
    const diff = this.store.diffSinceOpen();
    return Promise.resolve(diff.identicalPayload ? this.bytesIn : this.pkg.save());
  }

  /** 동기 내보내기 — CLI·테스트 편의. 규칙은 `export()`와 같다. */
  save(): Uint8Array {
    const diff = this.store.diffSinceOpen();
    return diff.identicalPayload ? this.bytesIn : this.pkg.save();
  }

  validate(): PackageValidation {
    return this.store.validate();
  }

  /** 문서·객체 인벤토리. Workbench 탐색기와 CLI `inspect`가 같은 값을 본다. */
  inspect(): DocumentInventory {
    const objects: ObjectSummary[] = [];
    for (const slide of this.slides()) {
      objects.push({
        object: {
          partName: slide.partName,
          kind: 'slide',
          locator: { slideIndex: slide.position },
        },
      });
      for (const run of this.runs(slide.position)) {
        objects.push({
          object: {
            partName: run.partName,
            kind: 'run',
            locator: {
              slideIndex: run.slideIndex,
              shapeId: run.shapeId,
              paragraphIndex: run.paragraphIndex,
              runIndex: run.runIndex,
            },
            ...(run.shapeId ? { objectId: run.shapeId } : {}),
          },
          text: run.text,
        });
      }
    }
    return {
      identity: this.identity,
      revision: this.current,
      format: 'pptx',
      parts: this.pkg.manifest(),
      objects,
      validation: this.validate(),
      unsupported: this.unsupportedFeatures(),
    };
  }

  /** 이 문서에 실제로 존재하지만 이 엔진이 모델링하지 않는 기능 — 항상 보존되고 보고된다. */
  unsupportedFeatures(): UnsupportedFeatureReport[] {
    const reports: UnsupportedFeatureReport[] = [];
    const has = (prefix: string) => [...this.pkg.parts.keys()].some((name) => name.startsWith(prefix));
    if (has('ppt/charts/')) {
      reports.push(unsupportedFeature('chart.part', { detail: '차트 파트는 읽지 않고 그대로 보존된다' }));
    }
    if (has('ppt/embeddings/')) {
      reports.push(unsupportedFeature('embedded.object', { detail: '임베디드 워크북/OLE는 바이트 그대로 보존된다' }));
    }
    if (has('ppt/notesSlides/')) {
      reports.push(unsupportedFeature('notes.text', { detail: '노트 슬라이드는 보존되며 편집 대상이 아니다' }));
    }
    if (has('customXml/')) {
      reports.push(unsupportedFeature('customXml.item', { detail: 'customXml 파트는 보존된다' }));
    }
    if (has('ppt/vbaProject.bin') || [...this.pkg.parts.keys()].some((name) => name.toLowerCase().endsWith('vbaproject.bin'))) {
      reports.push(unsupportedFeature('macro.vbaProject', { detail: '매크로는 실행하지 않으며 식별만 한다', action: 'preserved' }));
    }
    return reports;
  }

  /** 계약 명령 디스패치. 카탈로그에 없는 함수는 `UNSUPPORTED_FEATURE`. */
  async execute<Res = unknown>(command: OfficeCommand): Promise<ExecutionResult<Res>> {
    if (command.expectedRevision && command.expectedRevision !== this.current.revision) {
      return this.fail(
        'STALE_REVISION',
        `문서 리비전이 ${this.current.revision}이다(기대 ${command.expectedRevision})`,
        this.context(),
      ) as ExecutionResult<Res>;
    }
    switch (command.functionId) {
      case 'pptx.text.set':
        return this.setText(command.request as SetTextRequest) as ExecutionResult<Res>;
      case 'pptx.text.setBatch':
        return this.setTexts(command.request as SetTextsRequest) as ExecutionResult<Res>;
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

  /** 쓰기 후 구조 검증. 실패하면 스냅샷으로 되돌리고 `INTERNAL`. */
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
      documentType: 'pptx',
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
    return failResult<never>(error, this.meta('pptx.text.set', context, [])) as { ok: false; error: OperationError; meta: ExecutionMeta };
  }

  private failFromError(error: unknown, context: ExecutionContext): { ok: false; error: OperationError; meta: ExecutionMeta } {
    const packageError = asPackageError(error);
    return this.fail(packageError.code, packageError.message, context, packageError.partName);
  }
}

function toView(slideIndex: number, run: TextRunRecord): PptxRunView {
  return {
    slideIndex,
    partName: run.partName,
    shapeId: run.shapeId ?? '',
    shapeName: run.shapeName,
    paragraphIndex: run.paragraphIndex,
    runIndex: run.runIndex,
    text: run.text,
    cell: run.cell,
  };
}

function validateRequest(schema: Parameters<typeof validateSchema>[1], request: unknown): SchemaValidationResult {
  return validateSchema(request, schema);
}

function describeViolations(result: SchemaValidationResult): string {
  return result.violations.map((violation) => `${violation.path}: ${violation.message}`).join('; ');
}
