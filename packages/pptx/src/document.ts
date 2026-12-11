/**
 * PPTX 엔진 (WO-0001A 범위) — 열기 → 조회 → 주소 지정 → 편집 → 내보내기.
 *
 * 편집 원칙: 생성 라이브러리로 문서를 다시 만들지 않는다. OPC 파트를 ZIP 수준에서 열고,
 * 대상 런의 텍스트만 바꾸고, 나머지는 바이트 그대로 재패키징한다. 그래야 미지원 객체
 * (차트·임베디드 워크북·customXml·노트)가 0건 유실된다.
 *
 * 모든 실행은 `DocumentKernel`(packages/core)을 통과한다. 스키마 검증·낙관적 잠금·
 * 실패 시 스냅샷 복원·변경 파트 계산이 호출마다 같은 규칙으로 적용된다.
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
  type OperationError,
  type UnsupportedFeatureReport,
} from '@pkpilot0026/contracts';
import {
  DocumentKernel,
  digestParts,
  diffPartDigests,
  failResult,
  identityFor,
  metaFor,
  operationError,
  revisionOf,
  unsupportedFeature,
  type KernelOperation,
} from '@pkpilot0026/core';
import {
  OoxmlPackage,
  PackageError,
  PackagePartStore,
  applyTextEdits,
  scanPptxRuns,
  scanPptxShapes,
  resolveTarget,
  type PackageValidation,
  type ShapeRecord,
  type TableCellRef,
  type TextRunRecord,
} from '@pkpilot0026/opc';

import { toShapeView, type PptxShapeView } from './inventory.js';
import {
  FIND_TEXT_INPUT_SCHEMA,
  REPLACE_TEXT_INPUT_SCHEMA,
  SET_TEXTS_INPUT_SCHEMA,
  SET_TEXT_INPUT_SCHEMA,
  SLIDE_INSPECT_INPUT_SCHEMA,
} from './schemas.js';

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
  failed?: OperationError[];
}

export interface FindTextRequest {
  text: string;
  /** 전체 런 텍스트와 정확히 같은 것만 찾는다. 기본 `false`(부분 일치). */
  exact?: boolean;
  caseSensitive?: boolean;
  slideIndex?: number;
  shapeId?: string;
  limit?: number;
}

export interface PptxTextMatch {
  slideIndex: number;
  partName: string;
  shapeId: string;
  shapeName: string | null;
  paragraphIndex: number;
  runIndex: number;
  /** 매치가 시작하는 런 내부 오프셋. */
  offset: number;
  /** 런 전체 텍스트(찾은 구간만 보려면 `offset`과 `text`로 자른다). */
  runText: string;
  text: string;
}

export interface FindTextValue {
  matches: PptxTextMatch[];
  total: number;
  truncated: boolean;
}

export interface ReplaceTextRequest {
  find: string;
  replace: string;
  caseSensitive?: boolean;
  slideIndex?: number;
  shapeId?: string;
  maxReplacements?: number;
  /** 여러 런에 걸친 매치는 바꿀 수 없다. 기본은 건너뛰고 보고한다. */
  crossRun?: 'skip' | 'fail';
}

export interface PptxReplacement {
  slideIndex: number;
  partName: string;
  shapeId: string;
  paragraphIndex: number;
  runIndex: number;
  offset: number;
  before: string;
  after: string;
}

export interface PptxSkippedMatch {
  slideIndex: number;
  partName: string;
  shapeId: string;
  paragraphIndex: number;
  reason: 'split-across-runs';
  text: string;
  /** 이 문단에서 런 경계를 넘는 매치 수. */
  count: number;
}

export interface ReplaceTextValue {
  replacements: PptxReplacement[];
  skipped: PptxSkippedMatch[];
  partsChanged: string[];
}

export interface SlideInspectRequest {
  slideIndex?: number;
}

export interface SlideInspectValue {
  slides: Array<{
    index: number;
    partName: string;
    notesPartName: string | null;
    shapes: PptxShapeView[];
  }>;
}

export interface PptxOpenOptions {
  documentId?: string;
  source?: DocumentIdentity['source'];
  limits?: ExecutionLimits;
  /** 열 때 전체 구조 검증(기본 `true`). */
  validatePackage?: boolean;
}

function batchConflict(error: OperationError, operationIndex: number): PackageError {
  const code = error.code === 'INVALID_REQUEST' ? 'INVALID_REQUEST' : 'BATCH_CONFLICT';
  return new PackageError(code, `배치 ${operationIndex}번째 명령이 실패했다: ${error.message}`, {
    ...(error.partName ? { partName: error.partName } : {}),
    details: { operationIndex, error },
  });
}

function indexOf(haystack: string, needle: string, from: number, caseSensitive: boolean): number {
  if (caseSensitive) return haystack.indexOf(needle, from);
  return haystack.toLowerCase().indexOf(needle.toLowerCase(), from);
}

export class PptxDocument implements DocumentSession {
  readonly format = 'pptx' as const;
  readonly identity: DocumentIdentity;

  private readonly pkg: OoxmlPackage;
  private readonly store: PackagePartStore;
  private readonly kernel: DocumentKernel;
  private readonly operations: Map<string, KernelOperation<unknown, unknown>>;

  private constructor(pkg: OoxmlPackage, bytes: Uint8Array, identity: DocumentIdentity, limits: ExecutionLimits) {
    this.pkg = pkg;
    this.store = new PackagePartStore(pkg);
    this.kernel = new DocumentKernel({
      format: 'pptx',
      backend: {
        parts: pkg.parts,
        save: () => pkg.save(),
        validate: () => this.store.validate(),
      },
      bytes,
      identity,
      limits,
      unsupported: () => this.unsupportedFeatures(),
    });
    // DocumentKernel은 바이트에서 identity를 다시 계산하지 않고 넘겨받은 것을 쓴다.
    this.identity = this.kernel.identity;
    this.operations = this.buildOperations();
  }

  /** 바이트에서 연다. PPTX가 아니면 `INVALID_PACKAGE`. */
  static open(bytes: Uint8Array, options: PptxOpenOptions = {}): PptxDocument {
    const limits = options.limits ?? DEFAULT_EXECUTION_LIMITS;
    const pkg = OoxmlPackage.open(bytes, { limits, validate: false });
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
    return this.kernel.revision;
  }

  context(): ExecutionContext {
    return this.kernel.context(this.store);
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

  /** 슬라이드의 도형 인벤토리 — 위치·크기·텍스트·표·placeholder까지. */
  shapes(slideIndex: number): PptxShapeView[] {
    const slide = this.slideAt(slideIndex);
    return this.shapeViewsOf(slide.position, slide.partName);
  }

  private shapeViewsOf(slideIndex: number, partName: string): PptxShapeView[] {
    return this.shapeRecordsOf(partName).map((record) => toShapeView(slideIndex, record));
  }

  private shapeRecordsOf(partName: string): ShapeRecord[] {
    return scanPptxShapes(this.pkg.xml(partName), partName);
  }

  shapeAt(slideIndex: number, shapeId: string): PptxShapeView {
    const matches = this.shapes(slideIndex).filter((shape) => shape.shapeId === shapeId);
    if (matches.length === 0) {
      throw new PackageError('TARGET_NOT_FOUND', `슬라이드 ${slideIndex}에 shapeId=${shapeId} 도형이 없다`, {
        details: { slideIndex, shapeId },
      });
    }
    if (matches.length > 1) {
      throw new PackageError('AMBIGUOUS_TARGET', `shapeId=${shapeId} 도형이 ${matches.length}개다`, {
        details: { slideIndex, shapeId, count: matches.length },
      });
    }
    return matches[0]!;
  }

  runs(slideIndex: number): PptxRunView[] {
    const slide = this.slideAt(slideIndex);
    return scanPptxRuns(this.pkg.xml(slide.partName), slide.partName).map((run) => toRunView(slide.position, run));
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
  /* 계약 함수                                                          */
  /* ---------------------------------------------------------------- */

  setText(request: SetTextRequest): ExecutionResult<SetTextValue> {
    return this.run('pptx.text.set', request);
  }

  setTexts(request: SetTextsRequest): ExecutionResult<SetTextsValue> {
    return this.run('pptx.text.setBatch', request);
  }

  /** 읽기 전용 텍스트 검색 — 문서를 바꾸지 않는다. */
  findText(request: FindTextRequest): ExecutionResult<FindTextValue> {
    return this.run('pptx.text.find', request);
  }

  /** 런 하나 안에서만 치환한다. 여러 런에 걸친 매치는 건너뛰고 보고한다. */
  replaceText(request: ReplaceTextRequest): ExecutionResult<ReplaceTextValue> {
    return this.run('pptx.text.replace', request);
  }

  inspectSlides(request: SlideInspectRequest = {}): ExecutionResult<SlideInspectValue> {
    return this.run('pptx.slide.inspect', request);
  }

  private run<Req, Res>(functionId: string, request: Req): ExecutionResult<Res> {
    const operation = this.operations.get(functionId);
    if (!operation) {
      throw new Error(`등록되지 않은 함수 ${functionId}`);
    }
    return this.kernel.execute(operation as KernelOperation<Req, Res>, request);
  }

  /* ---------------------------------------------------------------- */
  /* 도메인 실행 (커널이 감싼다)                                          */
  /* ---------------------------------------------------------------- */

  private applySetText(request: SetTextRequest): SetTextValue {
    const slide = this.slideAt(request.slideIndex);
    const candidates = scanPptxRuns(this.pkg.xml(slide.partName), slide.partName).filter(
      (run) =>
        run.paragraphIndex === request.paragraphIndex &&
        run.runIndex === request.runIndex &&
        (request.shapeId === undefined || run.shapeId === request.shapeId),
    );
    if (candidates.length === 0) {
      throw new PackageError(
        'TARGET_NOT_FOUND',
        `슬라이드 ${request.slideIndex}에 shape=${request.shapeId ?? '*'} paragraph=${request.paragraphIndex} run=${request.runIndex} 런이 없다`,
        { partName: slide.partName },
      );
    }
    if (candidates.length > 1) {
      throw new PackageError(
        'AMBIGUOUS_TARGET',
        `${candidates.length}개 런이 같은 주소를 가리킨다. shapeId를 지정해야 한다`,
        { partName: slide.partName, details: { count: candidates.length } },
      );
    }
    const run = candidates[0]!;
    if (request.expectedText !== undefined && run.text !== request.expectedText) {
      throw new PackageError('STALE_REVISION', `현재 텍스트는 "${run.text}"이고 기대값은 "${request.expectedText}"다`, {
        partName: run.partName,
      });
    }

    const edited = applyTextEdits(this.pkg.xml(run.partName), [{ run, text: request.text }]);
    if (edited.results.some((result) => result.changedRange !== null)) {
      this.pkg.setXml(run.partName, edited.xml);
    }

    return {
      partName: run.partName,
      slideIndex: request.slideIndex,
      shapeId: run.shapeId ?? '',
      paragraphIndex: run.paragraphIndex,
      runIndex: run.runIndex,
      before: run.text,
      after: request.text,
    };
  }

  private applySetTexts(request: SetTextsRequest): SetTextsValue {
    const atomicity = request.atomicity ?? 'all-or-nothing';
    const before = digestParts(this.pkg.parts);
    const applied: SetTextValue[] = [];
    const failed: OperationError[] = [];

    for (const [index, operation] of request.operations.entries()) {
      const result = this.setText(operation);
      if (!result.ok) {
        if (atomicity === 'all-or-nothing') throw batchConflict(result.error, index);
        failed.push(result.error);
        continue;
      }
      applied.push(result.value);
    }

    const diff = diffPartDigests(before, digestParts(this.pkg.parts));
    return {
      applied,
      partsChanged: [...diff.added, ...diff.removed, ...diff.changed].sort(),
      ...(failed.length > 0 ? { failed } : {}),
    };
  }

  private applyFindText(request: FindTextRequest): FindTextValue {
    const caseSensitive = request.caseSensitive ?? true;
    const limit = request.limit ?? 200;
    const slides = request.slideIndex !== undefined ? [this.slideAt(request.slideIndex)] : this.slides();
    const matches: PptxTextMatch[] = [];
    let total = 0;

    for (const slide of slides) {
      for (const run of scanPptxRuns(this.pkg.xml(slide.partName), slide.partName)) {
        if (request.shapeId !== undefined && run.shapeId !== request.shapeId) continue;
        if (request.exact) {
          if (run.text !== request.text) continue;
          total += 1;
          if (matches.length < limit) matches.push(toMatch(slide.position, run, 0, run.text));
          continue;
        }
        let from = 0;
        while (from <= run.text.length) {
          const at = indexOf(run.text, request.text, from, caseSensitive);
          if (at < 0) break;
          total += 1;
          if (matches.length < limit) matches.push(toMatch(slide.position, run, at, request.text));
          from = at + Math.max(1, request.text.length);
        }
      }
    }

    return { matches, total, truncated: total > matches.length };
  }

  private applyReplaceText(request: ReplaceTextRequest): ReplaceTextValue {
    const caseSensitive = request.caseSensitive ?? true;
    const crossRun = request.crossRun ?? 'skip';
    let remaining = request.maxReplacements ?? Number.MAX_SAFE_INTEGER;
    const slides = request.slideIndex !== undefined ? [this.slideAt(request.slideIndex)] : this.slides();
    const replacements: PptxReplacement[] = [];
    const skipped: PptxSkippedMatch[] = [];
    const editsByPart = new Map<string, Array<{ run: TextRunRecord; text: string }>>();
    const partsTouchedBefore = digestParts(this.pkg.parts);

    for (const slide of slides) {
      const partName = slide.partName;
      const runs = scanPptxRuns(this.pkg.xml(partName), partName);
      const paragraphs = new Map<string, TextRunRecord[]>();

      for (const run of runs) {
        if (request.shapeId !== undefined && run.shapeId !== request.shapeId) continue;
        const key = `${run.shapeId ?? '*'}#${run.paragraphIndex}`;
        const group = paragraphs.get(key);
        if (group) group.push(run);
        else paragraphs.set(key, [run]);

        if (remaining <= 0) continue;
        let searchFrom = 0;
        let last = 0;
        let replaced = 0;
        let nextText = '';
        for (;;) {
          const at = indexOf(run.text, request.find, searchFrom, caseSensitive);
          if (at < 0 || remaining <= 0) break;
          nextText += run.text.slice(last, at) + request.replace;
          last = at + request.find.length;
          searchFrom = last;
          replaced += 1;
          remaining -= 1;
          replacements.push({
            slideIndex: slide.position,
            partName,
            shapeId: run.shapeId ?? '',
            paragraphIndex: run.paragraphIndex,
            runIndex: run.runIndex,
            offset: at,
            before: request.find,
            after: request.replace,
          });
        }
        if (replaced > 0) {
          nextText += run.text.slice(last);
          const list = editsByPart.get(partName) ?? [];
          list.push({ run, text: nextText });
          editsByPart.set(partName, list);
        }
      }

      // 여러 런에 걸친 매치: 단일 런 치환으로는 서식을 보존할 수 없어 보고만 한다.
      for (const group of paragraphs.values()) {
        if (group.length < 2) continue;
        const joined = group.map((run) => run.text).join('');
        const starts: number[] = [];
        let accumulated = 0;
        for (const run of group) {
          starts.push(accumulated);
          accumulated += run.text.length;
        }
        let splitCount = 0;
        let from = 0;
        for (;;) {
          const at = indexOf(joined, request.find, from, caseSensitive);
          if (at < 0) break;
          const end = at + request.find.length;
          const insideOneRun = group.some((run, i) => at >= starts[i]! && end <= starts[i]! + run.text.length);
          if (!insideOneRun) splitCount += 1;
          from = at + Math.max(1, request.find.length);
        }
        if (splitCount === 0) continue;
        skipped.push({
          slideIndex: slide.position,
          partName,
          shapeId: group[0]!.shapeId ?? '',
          paragraphIndex: group[0]!.paragraphIndex,
          reason: 'split-across-runs',
          text: joined,
          count: splitCount,
        });
      }
    }

    if (crossRun === 'fail' && skipped.length > 0) {
      throw new PackageError(
        'UNSUPPORTED_FEATURE',
        `${skipped.length}개 매치가 여러 런에 걸쳐 있다. 런 하나 안의 텍스트만 치환할 수 있다`,
        { details: { skipped } },
      );
    }

    for (const [partName, edits] of editsByPart) {
      const applied = applyTextEdits(this.pkg.xml(partName), edits);
      this.pkg.setXml(partName, applied.xml);
    }

    const diff = diffPartDigests(partsTouchedBefore, digestParts(this.pkg.parts));
    return {
      replacements,
      skipped,
      partsChanged: [...diff.added, ...diff.removed, ...diff.changed].sort(),
    };
  }

  private applySlideInspect(request: SlideInspectRequest): SlideInspectValue {
    const slides = request.slideIndex !== undefined ? [this.slideAt(request.slideIndex)] : this.slides();
    return {
      slides: slides.map((slide) => ({
        index: slide.position,
        partName: slide.partName,
        notesPartName: slide.notesPartName,
        shapes: this.shapeViewsOf(slide.position, slide.partName),
      })),
    };
  }

  private buildOperations(): Map<string, KernelOperation<unknown, unknown>> {
    const version = FUNCTION_VERSION;
    const operations: Array<KernelOperation<unknown, unknown>> = [
      {
        functionId: 'pptx.text.set',
        functionVersion: version,
        inputSchema: SET_TEXT_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applySetText(request as SetTextRequest),
      },
      {
        functionId: 'pptx.text.setBatch',
        functionVersion: version,
        inputSchema: SET_TEXTS_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applySetTexts(request as SetTextsRequest),
      },
      {
        functionId: 'pptx.text.find',
        functionVersion: version,
        inputSchema: FIND_TEXT_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyFindText(request as FindTextRequest),
      },
      {
        functionId: 'pptx.text.replace',
        functionVersion: version,
        inputSchema: REPLACE_TEXT_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyReplaceText(request as ReplaceTextRequest),
      },
      {
        functionId: 'pptx.slide.inspect',
        functionVersion: version,
        inputSchema: SLIDE_INSPECT_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applySlideInspect(request as SlideInspectRequest),
      },
    ];
    return new Map(operations.map((operation) => [operation.functionId, operation]));
  }

  /* ---------------------------------------------------------------- */
  /* 내보내기·검증                                                     */
  /* ---------------------------------------------------------------- */

  /** 변경이 없으면 **원본 바이트를 그대로** 돌려준다(No-op 보존). */
  export(): Promise<Uint8Array> {
    return Promise.resolve(this.kernel.exportBytes());
  }

  /** 동기 내보내기 — CLI·테스트 편의. 규칙은 `export()`와 같다. */
  save(): Uint8Array {
    return this.kernel.exportBytes();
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
      for (const shape of this.shapeViewsOf(slide.position, slide.partName)) {
        objects.push({
          object: {
            partName: shape.partName,
            kind: 'shape',
            locator: shape.locator,
            ...(shape.shapeId ? { objectId: shape.shapeId } : {}),
          },
          ...(shape.text ? { text: shape.text } : {}),
        });
        if (shape.table) {
          objects.push({
            object: {
              partName: shape.partName,
              kind: 'table',
              locator: { slideIndex: shape.slideIndex, shapeId: shape.shapeId },
              ...(shape.shapeId ? { objectId: shape.shapeId } : {}),
            },
          });
        }
      }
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
      revision: this.revision,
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
    const parts = [...this.pkg.parts.keys()];
    const has = (prefix: string) => parts.some((name) => name.startsWith(prefix));
    if (has('ppt/charts/')) {
      reports.push(unsupportedFeature('chart.part', { detail: '차트 파트는 읽지 않고 그대로 보존된다' }));
    }
    if (has('ppt/diagrams/')) {
      reports.push(unsupportedFeature('smartArt', { detail: 'SmartArt 다이어그램 파트는 보존된다' }));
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
    if (has('ppt/media/')) {
      reports.push(unsupportedFeature('media.image', { detail: '이미지 파트는 바이트 그대로 보존된다' }));
    }
    if (parts.some((name) => name.toLowerCase().endsWith('vbaproject.bin'))) {
      reports.push(unsupportedFeature('macro.vbaProject', { detail: '매크로는 실행하지 않으며 식별만 한다' }));
    }
    if (parts.includes('EncryptedPackage') || parts.includes('EncryptionInfo')) {
      reports.push(
        unsupportedFeature('encrypted.package', {
          detail: '암호화된 OOXML은 열지 않으며 바이트 그대로 유지된다',
          action: 'blocked',
        }),
      );
    }
    return reports;
  }

  /** 계약 명령 디스패치. 카탈로그에 없는 함수는 `UNSUPPORTED_FEATURE`. */
  async execute<Res = unknown>(command: OfficeCommand): Promise<ExecutionResult<Res>> {
    const operation = this.operations.get(command.functionId);
    if (!operation) {
      const error = operationError('UNSUPPORTED_FEATURE', `${command.functionId} 함수는 이 엔진 버전에 없다`);
      return failResult<Res>(
        error,
        metaFor({
          functionId: command.functionId,
          functionVersion: FUNCTION_VERSION,
          documentType: 'pptx',
          revisionBefore: this.revision.revision,
          revisionAfter: this.revision.revision,
          bytesBefore: this.revision.byteLength,
          bytesAfter: this.revision.byteLength,
          durationMs: 0,
          changedParts: [],
          unsupported: this.unsupportedFeatures(),
        }),
      );
    }
    return this.kernel.execute(operation as KernelOperation<unknown, Res>, command.request, {
      ...(command.expectedRevision ? { expectedRevision: command.expectedRevision } : {}),
    });
  }
}

function toRunView(slideIndex: number, run: TextRunRecord): PptxRunView {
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

function toMatch(slideIndex: number, run: TextRunRecord, offset: number, text: string): PptxTextMatch {
  return {
    slideIndex,
    partName: run.partName,
    shapeId: run.shapeId ?? '',
    shapeName: run.shapeName,
    paragraphIndex: run.paragraphIndex,
    runIndex: run.runIndex,
    offset,
    runText: run.text,
    text,
  };
}

/** 리비전을 바이트에서 다시 계산한다(어댑터·테스트 편의). */
export function revisionOfBytes(bytes: Uint8Array): DocumentRevision {
  return revisionOf(bytes);
}
