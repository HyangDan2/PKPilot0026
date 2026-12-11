/**
 * PPTX 엔진 (WO-0001A → WO-0002A) — 열기 → 조회 → 주소 지정 → 편집 → 내보내기.
 *
 * 편집 원칙: 생성 라이브러리로 문서를 다시 만들지 않는다. OPC 파트를 ZIP 수준에서 열고,
 * 대상 런·도형·표 행·슬라이드 항목만 바꾸고, 나머지는 바이트 그대로 재패키징한다. 그래야
 * 미지원 객체(차트·임베디드 워크북·customXml·노트)가 0건 유실된다.
 *
 * 모든 실행은 `DocumentKernel`(packages/core)을 통과한다. 스키마 검증·낙관적 잠금·
 * 실패 시 스냅샷 복원·변경 파트 계산이 호출마다 같은 규칙으로 적용된다.
 *
 * 객체 주소는 두 가지다:
 *  - 로케이터: `{ slideIndex, shapeId }` — 사람이 읽기 쉽다.
 *  - Stable Object Reference: `{ ref: 'pkref1:pptx:shape:ppt/slides/slide2.xml?slideIndex=2&shapeId=3' }`
 *    — 조회 결과(`inspect`)가 그대로 돌려주므로 편집 뒤에도 같은 객체를 다시 지목할 수 있다.
 */

import {
  DEFAULT_EXECUTION_LIMITS,
  objectRef,
  parseObjectRef,
  type DocumentIdentity,
  type DocumentInventory,
  type DocumentRevision,
  type DocumentSession,
  type ExecutionContext,
  type ExecutionLimits,
  type ExecutionResult,
  type ObjectLocator,
  type ObjectSummary,
  type OfficeCommand,
  type OperationError,
  type ResolvedObjectReference,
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
  assertImageMatchesContentType,
  decodeBase64,
  deleteTableRow,
  findElement,
  insertTableRow,
  moveSlideId,
  notesBodyShape,
  readSlideIdList,
  resolveTarget,
  scanPptxRuns,
  scanPptxShapes,
  setShapeAltText,
  setShapeGeometry,
  setShapeText,
  setTableCellTextInShape,
  tableCellRange,
  tableRowRanges,
  tableText,
  type ElementRange,
  type PackageValidation,
  type ShapeGeometry,
  type ShapeRecord,
  type TableCellRef,
  type TextRunRecord,
} from '@pkpilot0026/opc';

import { PPTX_PRESENTATION_PART, PPTX_FUNCTION_VERSION } from './constants.js';
import { toShapeView, type PptxShapeView } from './inventory.js';
import {
  FIND_TEXT_INPUT_SCHEMA,
  IMAGE_REPLACE_INPUT_SCHEMA,
  IMAGE_SET_ALT_TEXT_INPUT_SCHEMA,
  NOTES_INSPECT_INPUT_SCHEMA,
  NOTES_SET_TEXT_INPUT_SCHEMA,
  REPLACE_TEXT_INPUT_SCHEMA,
  SET_TEXTS_INPUT_SCHEMA,
  SET_TEXT_INPUT_SCHEMA,
  SHAPE_ADD_TEXTBOX_INPUT_SCHEMA,
  SHAPE_DELETE_INPUT_SCHEMA,
  SHAPE_SET_GEOMETRY_INPUT_SCHEMA,
  SHAPE_SET_TEXT_INPUT_SCHEMA,
  SLIDE_ADD_INPUT_SCHEMA,
  SLIDE_DELETE_INPUT_SCHEMA,
  SLIDE_DUPLICATE_INPUT_SCHEMA,
  SLIDE_INSPECT_INPUT_SCHEMA,
  SLIDE_MOVE_INPUT_SCHEMA,
  TABLE_DELETE_ROW_INPUT_SCHEMA,
  TABLE_INSERT_ROW_INPUT_SCHEMA,
  TABLE_SET_CELL_TEXT_INPUT_SCHEMA,
} from './schemas.js';
import {
  addSlide,
  appendTextBox,
  deleteSlide,
  duplicateSlide,
  ensureNotesSlide,
  layoutParts,
  setNotesText,
} from './structure.js';

export { PPTX_PRESENTATION_PART };
const FUNCTION_VERSION = PPTX_FUNCTION_VERSION;

export interface SlideRef {
  /** `p:sldIdLst` 기준 1부터 시작하는 위치. */
  position: number;
  partName: string;
  notesPartName: string | null;
  slideId: number;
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

export interface AddSlideRequest {
  position?: number;
  layoutPartName?: string;
  layoutIndex?: number;
  title?: string;
}

export interface AddSlideValue {
  slideIndex: number;
  partName: string;
  slideId: number;
  layoutPartName: string | null;
  notesPartName: string | null;
}

export interface DuplicateSlideRequest {
  slideIndex: number;
  position?: number;
}

export interface DeleteSlideValue {
  deletedPartName: string;
  removedParts: string[];
  retainedMedia: string[];
  slidesRemaining: number;
}

export interface MoveSlideRequest {
  slideIndex: number;
  toIndex: number;
}

export interface MoveSlideValue {
  from: number;
  to: number;
  order: Array<{ slideIndex: number; partName: string }>;
}

export interface ShapeTargetRequest {
  slideIndex?: number;
  shapeId?: string;
  ref?: string;
}

export interface AddTextBoxRequest extends ShapeTargetRequest {
  x: number;
  y: number;
  cx: number;
  cy: number;
  rotation?: number;
  text?: string;
  paragraphs?: string[];
  name?: string;
}

export interface ShapeRefValue {
  slideIndex: number;
  partName: string;
  shapeId: string;
  ref: string;
}

export interface DeleteShapeValue extends ShapeRefValue {
  elementKind: string;
  text: string;
}

export interface SetGeometryRequest extends ShapeTargetRequest {
  x?: number;
  y?: number;
  cx?: number;
  cy?: number;
  rotation?: number;
}

export interface SetGeometryValue extends ShapeRefValue {
  before: ShapeGeometry | null;
  after: ShapeGeometry | null;
}

export interface SetShapeTextRequest extends ShapeTargetRequest {
  text?: string;
  paragraphs?: string[];
}

export interface SetShapeTextValue extends ShapeRefValue {
  before: string;
  after: string;
}

export interface TableCellRequest extends ShapeTargetRequest {
  table?: number;
  row: number;
  col: number;
  text: string;
}

export interface TableCellValue {
  slideIndex: number;
  partName: string;
  table: number;
  row: number;
  col: number;
  before: string;
  after: string;
}

export interface TableRowRequest extends ShapeTargetRequest {
  table?: number;
  at?: number;
  templateRow?: number;
}

export interface TableRowsValue {
  slideIndex: number;
  partName: string;
  table: number;
  rows: number;
  deleted?: number;
}

export interface NotesSetTextRequest {
  slideIndex: number;
  text?: string;
  paragraphs?: string[];
}

export interface NotesValue {
  slideIndex: number;
  partName: string;
  before: string;
  after: string;
  created: boolean;
}

export interface NotesInspectRequest {
  slideIndex?: number;
}

export interface NotesInspectValue {
  notes: Array<{ slideIndex: number; partName: string | null; text: string | null }>;
}

export interface SetAltTextRequest extends ShapeTargetRequest {
  description: string;
}

export interface ReplaceImageRequest extends ShapeTargetRequest {
  dataBase64: string;
}

export interface ImageValue extends ShapeRefValue {
  partName: string;
  bytesBefore: number;
  bytesAfter: number;
  contentType: string | null;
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

interface ShapeTargetContext {
  slideIndex: number;
  partName: string;
  xml: string;
  record: ShapeRecord;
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
        afterRestore: () => pkg.reindex(),
      },
      bytes,
      identity,
      limits,
      unsupported: () => this.unsupportedFeatures(),
    });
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
    for (const entry of readSlideIdList(xml).entries) {
      const rel = byId.get(entry.relId);
      if (!rel || !rel.type.endsWith('/slide')) continue;
      const target = resolveTarget(PPTX_PRESENTATION_PART, rel);
      if (!target || !this.pkg.has(target)) continue;
      slides.push({
        position: slides.length + 1,
        partName: target,
        notesPartName: this.notesPartName(target),
        slideId: entry.id,
      });
    }
    return slides;
  }

  private notesPartName(slidePart: string): string | null {
    const rel = this.pkg.relationshipsOf(slidePart).find((entry) => entry.type.endsWith('/notesSlide'));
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

  /**
   * Stable Object Reference를 현재 문서에서 해석한다.
   * 슬라이드 이동·도형 삭제 뒤에도 **문자열 하나로** 객체를 다시 찾는 경로다.
   */
  resolveReference(ref: string): ResolvedObjectReference {
    const parsed = parseObjectRef(ref);
    if (!parsed || parsed.format !== 'pptx') {
      return { found: false, ref, partName: '', kind: 'unknown', slideIndex: null, shapeId: null, text: null };
    }
    if (parsed.kind === 'notes') {
      const index = parsed.locator['slideIndex'];
      const slide =
        this.slides().find((candidate) => candidate.notesPartName === parsed.partName) ??
        (index !== undefined ? this.slides()[Number(index) - 1] : undefined);
      const notesPart = slide?.notesPartName ?? null;
      return {
        found: notesPart !== null && this.pkg.has(notesPart),
        ref,
        partName: notesPart ?? parsed.partName,
        kind: parsed.kind,
        slideIndex: slide?.position ?? null,
        shapeId: null,
        text: notesPart && this.pkg.has(notesPart) ? this.notesText(notesPart).text : null,
      };
    }
    const slide = this.slideAtPartName(parsed.partName);
    if (!slide) {
      return {
        found: false,
        ref,
        partName: parsed.partName,
        kind: parsed.kind,
        slideIndex: null,
        shapeId: null,
        text: null,
      };
    }
    if (parsed.kind === 'slide') {
      return {
        found: true,
        ref,
        partName: parsed.partName,
        kind: parsed.kind,
        slideIndex: slide.position,
        shapeId: null,
        text: null,
      };
    }
    if (parsed.kind === 'shape' || parsed.kind === 'image' || parsed.kind === 'table') {
      const shapeId = String(parsed.locator['shapeId'] ?? '');
      const record = this.shapeRecordsOf(slide.partName).find((candidate) => candidate.shapeId === shapeId);
      return {
        found: record !== undefined,
        ref,
        partName: slide.partName,
        kind: parsed.kind,
        slideIndex: slide.position,
        shapeId: record?.shapeId ?? null,
        text: record?.text ?? null,
      };
    }
    if (parsed.kind === 'run') {
      const runs = scanPptxRuns(this.pkg.xml(slide.partName), slide.partName).filter(
        (run) =>
          (parsed.locator['shapeId'] === undefined || run.shapeId === String(parsed.locator['shapeId'])) &&
          run.paragraphIndex === Number(parsed.locator['paragraphIndex'] ?? -1) &&
          run.runIndex === Number(parsed.locator['runIndex'] ?? -1),
      );
      return {
        found: runs.length > 0,
        ref,
        partName: slide.partName,
        kind: parsed.kind,
        slideIndex: slide.position,
        shapeId: runs[0]?.shapeId ?? null,
        text: runs[0]?.text ?? null,
      };
    }
    return {
      found: false,
      ref,
      partName: parsed.partName,
      kind: parsed.kind,
      slideIndex: slide.position,
      shapeId: null,
      text: null,
    };
  }

  private slideAtPartName(partName: string): SlideRef | null {
    return this.slides().find((slide) => slide.partName === partName) ?? null;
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

  addSlide(request: AddSlideRequest = {}): ExecutionResult<AddSlideValue> {
    return this.run('pptx.slide.add', request);
  }

  duplicateSlide(request: DuplicateSlideRequest): ExecutionResult<AddSlideValue> {
    return this.run('pptx.slide.duplicate', request);
  }

  deleteSlide(request: { slideIndex: number }): ExecutionResult<DeleteSlideValue> {
    return this.run('pptx.slide.delete', request);
  }

  moveSlide(request: MoveSlideRequest): ExecutionResult<MoveSlideValue> {
    return this.run('pptx.slide.move', request);
  }

  addTextBox(request: AddTextBoxRequest): ExecutionResult<ShapeRefValue> {
    return this.run('pptx.shape.addTextBox', request);
  }

  deleteShape(request: ShapeTargetRequest): ExecutionResult<DeleteShapeValue> {
    return this.run('pptx.shape.delete', request);
  }

  setShapeGeometry(request: SetGeometryRequest): ExecutionResult<SetGeometryValue> {
    return this.run('pptx.shape.setGeometry', request);
  }

  setShapeText(request: SetShapeTextRequest): ExecutionResult<SetShapeTextValue> {
    return this.run('pptx.shape.setText', request);
  }

  setTableCellText(request: TableCellRequest): ExecutionResult<TableCellValue> {
    return this.run('pptx.table.setCellText', request);
  }

  insertTableRow(request: TableRowRequest): ExecutionResult<TableRowsValue> {
    return this.run('pptx.table.insertRow', request);
  }

  deleteTableRow(request: TableRowRequest & { row: number }): ExecutionResult<TableRowsValue> {
    return this.run('pptx.table.deleteRow', request);
  }

  setNotesText(request: NotesSetTextRequest): ExecutionResult<NotesValue> {
    return this.run('pptx.notes.setText', request);
  }

  inspectNotes(request: NotesInspectRequest = {}): ExecutionResult<NotesInspectValue> {
    return this.run('pptx.notes.inspect', request);
  }

  setImageAltText(request: SetAltTextRequest): ExecutionResult<ShapeRefValue> {
    return this.run('pptx.image.setAltText', request);
  }

  replaceImage(request: ReplaceImageRequest): ExecutionResult<ImageValue> {
    return this.run('pptx.image.replace', request);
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

  private applyAddSlide(request: AddSlideRequest): AddSlideValue {
    if (request.layoutPartName !== undefined && !layoutParts(this.pkg).includes(request.layoutPartName)) {
      throw new PackageError('TARGET_NOT_FOUND', `${request.layoutPartName} 레이아웃이 없다`, {
        partName: request.layoutPartName,
      });
    }
    if (request.layoutIndex !== undefined && layoutParts(this.pkg)[request.layoutIndex - 1] === undefined) {
      throw new PackageError('TARGET_NOT_FOUND', `레이아웃 ${request.layoutIndex}번이 없다`, {
        details: { layoutIndex: request.layoutIndex, layouts: layoutParts(this.pkg).length },
      });
    }
    let result;
    try {
      result = addSlide(this.pkg, {
        ...(request.position !== undefined ? { position: request.position } : {}),
        ...(request.layoutPartName !== undefined ? { layoutPartName: request.layoutPartName } : {}),
        ...(request.layoutIndex !== undefined ? { layoutIndex: request.layoutIndex } : {}),
        ...(request.title !== undefined ? { title: request.title } : {}),
      });
    } catch (error) {
      throw new PackageError('INVALID_REQUEST', error instanceof Error ? error.message : String(error));
    }
    const slide = this.slides().find((candidate) => candidate.partName === result.partName);
    return {
      slideIndex: slide?.position ?? -1,
      partName: result.partName,
      slideId: result.slideId,
      layoutPartName: result.layoutPartName,
      notesPartName: result.notesPartName,
    };
  }

  private applyDuplicateSlide(request: DuplicateSlideRequest): AddSlideValue {
    const source = this.slideAt(request.slideIndex);
    let result;
    try {
      result = duplicateSlide(this.pkg, source.partName, {
        ...(request.position !== undefined ? { position: request.position } : {}),
      });
    } catch (error) {
      throw new PackageError('INVALID_REQUEST', error instanceof Error ? error.message : String(error));
    }
    const slide = this.slides().find((candidate) => candidate.partName === result.partName);
    return {
      slideIndex: slide?.position ?? -1,
      partName: result.partName,
      slideId: result.slideId,
      layoutPartName: result.layoutPartName,
      notesPartName: result.notesPartName,
    };
  }

  private applyDeleteSlide(request: { slideIndex: number }): DeleteSlideValue {
    const slide = this.slideAt(request.slideIndex);
    if (this.slides().length <= 1) {
      throw new PackageError('INVALID_REQUEST', '프레젠테이션의 마지막 슬라이드는 삭제할 수 없다', {
        partName: slide.partName,
      });
    }
    const result = deleteSlide(this.pkg, slide.partName);
    return {
      deletedPartName: slide.partName,
      removedParts: result.removedParts,
      retainedMedia: result.retainedMedia,
      slidesRemaining: this.slides().length,
    };
  }

  private applyMoveSlide(request: MoveSlideRequest): MoveSlideValue {
    const count = this.slides().length;
    if (request.slideIndex < 1 || request.slideIndex > count) {
      throw new PackageError('TARGET_NOT_FOUND', `${request.slideIndex}번 슬라이드가 없다`, {
        details: { slideIndex: request.slideIndex, slides: count },
      });
    }
    if (request.toIndex < 1 || request.toIndex > count) {
      throw new PackageError('INVALID_REQUEST', `이동 위치 ${request.toIndex}이 범위를 벗어났다(1~${count})`);
    }
    if (request.slideIndex !== request.toIndex) {
      this.pkg.setXml(PPTX_PRESENTATION_PART, moveSlideId(this.pkg.xml(PPTX_PRESENTATION_PART), request.slideIndex, request.toIndex));
    }
    return {
      from: request.slideIndex,
      to: request.toIndex,
      order: this.slides().map((slide) => ({ slideIndex: slide.position, partName: slide.partName })),
    };
  }

  /* --- 도형 ------------------------------------------------------- */

  private shapeTarget(request: ShapeTargetRequest): ShapeTargetContext {
    let slideIndex: number;
    let shapeId: string;
    if (request.ref !== undefined) {
      if (request.slideIndex !== undefined || request.shapeId !== undefined) {
        throw new PackageError('INVALID_REQUEST', 'ref와 slideIndex/shapeId를 함께 지정할 수 없다');
      }
      const parsed = parseObjectRef(request.ref);
      if (!parsed || parsed.format !== 'pptx') {
        throw new PackageError('INVALID_REQUEST', `참조 형식이 아니다: ${request.ref}`);
      }
      const slide = this.slideAtPartName(parsed.partName);
      if (!slide) {
        throw new PackageError('TARGET_NOT_FOUND', `${parsed.partName} 슬라이드가 이 문서에 없다`, {
          partName: parsed.partName,
          details: { ref: request.ref },
        });
      }
      slideIndex = slide.position;
      shapeId = String(parsed.locator['shapeId'] ?? '');
      if (shapeId.length === 0) {
        throw new PackageError('INVALID_REQUEST', '참조에 shapeId가 없다', { details: { ref: request.ref } });
      }
    } else {
      if (request.slideIndex === undefined || request.shapeId === undefined) {
        throw new PackageError('INVALID_REQUEST', 'slideIndex+shapeId 또는 ref가 필요하다');
      }
      slideIndex = request.slideIndex;
      shapeId = request.shapeId;
    }
    const slide = this.slideAt(slideIndex);
    const xml = this.pkg.xml(slide.partName);
    const matches = scanPptxShapes(xml, slide.partName).filter((record) => record.shapeId === shapeId);
    if (matches.length === 0) {
      throw new PackageError('TARGET_NOT_FOUND', `슬라이드 ${slideIndex}에 shapeId=${shapeId} 도형이 없다`, {
        partName: slide.partName,
        details: { slideIndex, shapeId },
      });
    }
    if (matches.length > 1) {
      throw new PackageError('AMBIGUOUS_TARGET', `shapeId=${shapeId} 도형이 ${matches.length}개다`, {
        partName: slide.partName,
      });
    }
    return { slideIndex, partName: slide.partName, xml, record: matches[0]! };
  }

  private shapeRefValue(context: ShapeTargetContext): ShapeRefValue {
    return {
      slideIndex: context.slideIndex,
      partName: context.partName,
      shapeId: context.record.shapeId ?? '',
      ref: objectRef('pptx', {
        partName: context.partName,
        kind: 'shape',
        locator: { slideIndex: context.slideIndex, shapeId: context.record.shapeId ?? '' },
      }),
    };
  }

  private applyAddTextBox(request: AddTextBoxRequest): ShapeRefValue {
    const slide = this.slideAt(request.slideIndex!);
    const paragraphs =
      request.paragraphs ?? (request.text !== undefined ? [request.text] : ['']);
    const appended = appendTextBox(this.pkg.xml(slide.partName), {
      text: paragraphs[0] ?? '',
      x: request.x,
      y: request.y,
      cx: request.cx,
      cy: request.cy,
      ...(request.rotation !== undefined ? { rotation: request.rotation } : {}),
      ...(request.name !== undefined ? { name: request.name } : {}),
    });
    let xml = appended.xml;
    if (paragraphs.length > 1) {
      const record = scanPptxShapes(xml, slide.partName).find((candidate) => candidate.shapeId === appended.shapeId);
      if (record) xml = setShapeText(xml, record, paragraphs);
    }
    this.pkg.setXml(slide.partName, xml);
    return {
      slideIndex: slide.position,
      partName: slide.partName,
      shapeId: appended.shapeId,
      ref: objectRef('pptx', {
        partName: slide.partName,
        kind: 'shape',
        locator: { slideIndex: slide.position, shapeId: appended.shapeId },
      }),
    };
  }

  private applyDeleteShape(request: ShapeTargetRequest): DeleteShapeValue {
    const context = this.shapeTarget(request);
    const xml = context.xml.slice(0, context.record.start) + context.xml.slice(context.record.end);
    this.pkg.setXml(context.partName, xml);
    return {
      ...this.shapeRefValue(context),
      elementKind: context.record.elementKind,
      text: context.record.text,
    };
  }

  private applySetGeometry(request: SetGeometryRequest): SetGeometryValue {
    const context = this.shapeTarget(request);
    if (context.record.elementKind === 'group') {
      throw new PackageError('UNSUPPORTED_FEATURE', '그룹 도형의 좌표계는 개별 도형과 달라 위치/크기를 바꿀 수 없다', {
        partName: context.partName,
        object: {
          partName: context.partName,
          kind: 'shape',
          locator: { slideIndex: context.slideIndex, shapeId: context.record.shapeId ?? '' },
        },
      });
    }
    const next = setShapeGeometry(context.xml, context.record, {
      ...(request.x !== undefined ? { x: request.x } : {}),
      ...(request.y !== undefined ? { y: request.y } : {}),
      ...(request.cx !== undefined ? { cx: request.cx } : {}),
      ...(request.cy !== undefined ? { cy: request.cy } : {}),
      ...(request.rotation !== undefined ? { rotation: request.rotation } : {}),
    });
    if (next !== context.xml) this.pkg.setXml(context.partName, next);
    const after = scanPptxShapes(this.pkg.xml(context.partName), context.partName).find(
      (candidate) => candidate.shapeId === context.record.shapeId,
    );
    return { ...this.shapeRefValue(context), before: context.record.geometry, after: after?.geometry ?? null };
  }

  private applySetShapeText(request: SetShapeTextRequest): SetShapeTextValue {
    const context = this.shapeTarget(request);
    if (context.record.elementKind !== 'shape' && context.record.elementKind !== 'connector') {
      throw new PackageError(
        'UNSUPPORTED_FEATURE',
        `${context.record.elementKind}에는 텍스트 본문을 만들지 않는다(그림·표·차트 프레임)`,
        { partName: context.partName },
      );
    }
    const paragraphs = request.paragraphs ?? (request.text !== undefined ? [request.text] : undefined);
    if (!paragraphs) throw new PackageError('INVALID_REQUEST', 'text 또는 paragraphs가 필요하다');
    const next = setShapeText(context.xml, context.record, paragraphs);
    if (next !== context.xml) this.pkg.setXml(context.partName, next);
    const after = scanPptxShapes(this.pkg.xml(context.partName), context.partName).find(
      (candidate) => candidate.shapeId === context.record.shapeId,
    );
    return { ...this.shapeRefValue(context), before: context.record.text, after: after?.text ?? paragraphs.join('\n') };
  }

  /* --- 표 --------------------------------------------------------- */

  private tableContext(request: ShapeTargetRequest & { table?: number }): ShapeTargetContext {
    const context = this.shapeTarget(request);
    const tableIndex = request.table ?? 0;
    if (tableIndex !== 0) {
      throw new PackageError('TARGET_NOT_FOUND', `도형 안 표 ${tableIndex}번이 없다(표 1개)`, {
        partName: context.partName,
      });
    }
    if (context.record.table === null) {
      throw new PackageError('TARGET_NOT_FOUND', `shapeId=${context.record.shapeId ?? ''}는 표가 아니다`, {
        partName: context.partName,
      });
    }
    return context;
  }

  private applySetTableCellText(request: TableCellRequest): TableCellValue {
    const context = this.tableContext(request);
    const rows = tableRowRanges(context.xml, context.record);
    const row = rows[request.row];
    if (!row) throw new PackageError('TARGET_NOT_FOUND', `표에 row=${request.row} 행이 없다`, { partName: context.partName });
    if (!tableCellRange(context.xml, row, request.col)) {
      throw new PackageError('TARGET_NOT_FOUND', `표에 col=${request.col} 열이 없다`, { partName: context.partName });
    }
    const before = tableText(context.xml, context.record)[request.row]?.[request.col] ?? '';
    const next = setTableCellTextInShape(context.xml, context.partName, context.record, request.row, request.col, request.text);
    if (next !== context.xml) this.pkg.setXml(context.partName, next);
    return {
      slideIndex: context.slideIndex,
      partName: context.partName,
      table: 0,
      row: request.row,
      col: request.col,
      before,
      after: request.text,
    };
  }

  private applyInsertTableRow(request: TableRowRequest): TableRowsValue {
    const context = this.tableContext(request);
    const rows = tableRowRanges(context.xml, context.record).length;
    if (request.at !== undefined && (request.at < 0 || request.at >= rows)) {
      throw new PackageError('TARGET_NOT_FOUND', `at=${request.at} 행이 없다(총 ${rows}행)`, { partName: context.partName });
    }
    if (request.templateRow !== undefined && (request.templateRow < 0 || request.templateRow >= rows)) {
      throw new PackageError('TARGET_NOT_FOUND', `templateRow=${request.templateRow} 행이 없다`, {
        partName: context.partName,
      });
    }
    const result = insertTableRow(context.xml, context.record, {
      ...(request.at !== undefined ? { at: request.at } : {}),
      ...(request.templateRow !== undefined ? { templateRow: request.templateRow } : {}),
    });
    if (result.xml !== context.xml) this.pkg.setXml(context.partName, result.xml);
    return { slideIndex: context.slideIndex, partName: context.partName, table: 0, rows: result.rowCount };
  }

  private applyDeleteTableRow(request: TableRowRequest & { row: number }): TableRowsValue {
    const context = this.tableContext(request);
    const rows = tableRowRanges(context.xml, context.record).length;
    if (request.row < 0 || request.row >= rows) {
      throw new PackageError('TARGET_NOT_FOUND', `row=${request.row} 행이 없다(총 ${rows}행)`, { partName: context.partName });
    }
    if (rows <= 1) throw new PackageError('INVALID_REQUEST', '표의 마지막 행은 삭제할 수 없다', { partName: context.partName });
    const result = deleteTableRow(context.xml, context.record, request.row);
    if (result.xml !== context.xml) this.pkg.setXml(context.partName, result.xml);
    return {
      slideIndex: context.slideIndex,
      partName: context.partName,
      table: 0,
      rows: result.rowCount,
      deleted: request.row,
    };
  }

  /* --- 노트 ------------------------------------------------------- */

  private notesText(notesPartName: string): { body: ShapeRecord | null; text: string } {
    const xml = this.pkg.xml(notesPartName);
    const body = notesBodyShape(xml, notesPartName);
    return { body: body ?? null, text: body?.text ?? '' };
  }

  private applySetNotesText(request: NotesSetTextRequest): NotesValue {
    const slide = this.slideAt(request.slideIndex);
    const paragraphs = request.paragraphs ?? (request.text !== undefined ? [request.text] : undefined);
    if (!paragraphs) throw new PackageError('INVALID_REQUEST', 'text 또는 paragraphs가 필요하다');
    let notesPartName = slide.notesPartName;
    let created = false;
    if (!notesPartName || !this.pkg.has(notesPartName)) {
      try {
        notesPartName = ensureNotesSlide(this.pkg, slide.partName);
        created = true;
      } catch (error) {
        throw new PackageError('UNSUPPORTED_FEATURE', error instanceof Error ? error.message : String(error), {
          partName: slide.partName,
        });
      }
    }
    const before = this.notesText(notesPartName).text;
    const body = this.notesText(notesPartName).body;
    if (!body) {
      throw new PackageError('UNSUPPORTED_FEATURE', `${notesPartName}에 본문 placeholder가 없다`, {
        partName: notesPartName,
      });
    }
    const next = setNotesText(this.pkg.xml(notesPartName), notesPartName, paragraphs);
    if (next !== this.pkg.xml(notesPartName)) this.pkg.setXml(notesPartName, next);
    return {
      slideIndex: slide.position,
      partName: notesPartName,
      before,
      after: paragraphs.join('\n'),
      created,
    };
  }

  private applyNotesInspect(request: NotesInspectRequest): NotesInspectValue {
    const slides = request.slideIndex !== undefined ? [this.slideAt(request.slideIndex)] : this.slides();
    return {
      notes: slides.map((slide) => ({
        slideIndex: slide.position,
        partName: slide.notesPartName,
        text: slide.notesPartName && this.pkg.has(slide.notesPartName) ? this.notesText(slide.notesPartName).text : null,
      })),
    };
  }

  /* --- 그림 ------------------------------------------------------- */

  private pictureContext(request: ShapeTargetRequest): ShapeTargetContext {
    const context = this.shapeTarget(request);
    if (context.record.elementKind !== 'picture') {
      throw new PackageError('TARGET_NOT_FOUND', `shapeId=${context.record.shapeId ?? ''}는 그림이 아니다`, {
        partName: context.partName,
      });
    }
    return context;
  }

  private applySetImageAltText(request: SetAltTextRequest): ShapeRefValue {
    const context = this.pictureContext(request);
    const next = setShapeAltText(context.xml, context.record, request.description);
    if (next !== context.xml) this.pkg.setXml(context.partName, next);
    return this.shapeRefValue(context);
  }

  private applyReplaceImage(request: ReplaceImageRequest): ImageValue {
    const context = this.pictureContext(request);
    const blip = findElement(context.xml, 'a:blip', context.record.start);
    const embed = blip && blip.end <= context.record.end ? /\br:embed="([^"]+)"/.exec(blip.openTag)?.[1] : undefined;
    if (!embed) throw new PackageError('TARGET_NOT_FOUND', '그림에 r:embed 관계가 없다', { partName: context.partName });
    const rel = this.pkg.relationshipsOf(context.partName).find((candidate) => candidate.id === embed);
    const target = rel ? resolveTarget(context.partName, rel) : null;
    if (!target || !this.pkg.has(target)) {
      throw new PackageError('PART_NOT_FOUND', `그림 관계 ${embed}의 대상 파트가 없다`, { partName: context.partName });
    }
    const contentType = this.pkg.contentTypeOf(target);
    if (!contentType || !contentType.startsWith('image/')) {
      throw new PackageError('UNSUPPORTED_FEATURE', `${target}는 이미지 파트가 아니다`, { partName: target });
    }
    const bytes = decodeBase64(request.dataBase64);
    assertImageMatchesContentType(bytes, contentType);
    const before = this.pkg.parts.get(target)!.length;
    this.pkg.setPart(target, bytes);
    return {
      ...this.shapeRefValue(context),
      partName: target,
      bytesBefore: before,
      bytesAfter: bytes.length,
      contentType,
    };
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
      const slideRef = objectRef('pptx', {
        partName: slide.partName,
        kind: 'slide',
        locator: { slideIndex: slide.position },
      });
      objects.push({
        object: {
          partName: slide.partName,
          kind: 'slide',
          locator: { slideIndex: slide.position },
        },
        ref: slideRef,
        attributes: { slideId: slide.slideId, notes: slide.notesPartName !== null },
      });
      for (const shape of this.shapeViewsOf(slide.position, slide.partName)) {
        const ref = objectRef('pptx', {
          partName: shape.partName,
          kind: shape.elementKind === 'picture' ? 'image' : 'shape',
          locator: shape.locator,
        });
        objects.push({
          object: {
            partName: shape.partName,
            kind: 'shape',
            locator: shape.locator,
            ...(shape.shapeId ? { objectId: shape.shapeId } : {}),
          },
          ...(shape.text ? { text: shape.text } : {}),
          ref,
          attributes: {
            elementKind: shape.elementKind,
            x: shape.geometry?.x ?? null,
            y: shape.geometry?.y ?? null,
            cx: shape.geometry?.cx ?? null,
            cy: shape.geometry?.cy ?? null,
            rotation: shape.geometry?.rotation ?? null,
            tableRows: shape.table?.rows ?? null,
            tableCols: shape.table?.cols ?? null,
            embedId: shape.embedId,
          },
        });
        if (shape.elementKind === 'picture') {
          objects.push({
            object: {
              partName: shape.partName,
              kind: 'image',
              locator: { slideIndex: shape.slideIndex, shapeId: shape.shapeId },
              ...(shape.shapeId ? { objectId: shape.shapeId } : {}),
            },
            ref,
            attributes: { embedId: shape.embedId },
          });
        }
        if (shape.table) {
          objects.push({
            object: {
              partName: shape.partName,
              kind: 'table',
              locator: { slideIndex: shape.slideIndex, shapeId: shape.shapeId },
              ...(shape.shapeId ? { objectId: shape.shapeId } : {}),
            },
            ref,
            attributes: { rows: shape.table.rows, cols: shape.table.cols },
          });
        }
      }
      for (const run of this.runs(slide.position)) {
        const locator = {
          slideIndex: run.slideIndex,
          shapeId: run.shapeId,
          paragraphIndex: run.paragraphIndex,
          runIndex: run.runIndex,
        };
        objects.push({
          object: {
            partName: run.partName,
            kind: 'run',
            locator,
            ...(run.shapeId ? { objectId: run.shapeId } : {}),
          },
          text: run.text,
          ref: objectRef('pptx', { partName: run.partName, kind: 'run', locator }),
        });
      }
      if (slide.notesPartName && this.pkg.has(slide.notesPartName)) {
        const notes = this.notesText(slide.notesPartName);
        objects.push({
          object: {
            partName: slide.notesPartName,
            kind: 'notes',
            locator: { slideIndex: slide.position },
          },
          text: notes.text,
          ref: objectRef('pptx', {
            partName: slide.notesPartName,
            kind: 'notes',
            locator: { slideIndex: slide.position },
          }),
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
      reports.push(unsupportedFeature('chart.part', { detail: '차트 파트는 읽지 않고 그대로 보존된다(슬라이드 복제 시 공유)' }));
    }
    if (has('ppt/diagrams/')) {
      reports.push(unsupportedFeature('smartArt', { detail: 'SmartArt 다이어그램 파트는 보존된다' }));
    }
    if (has('ppt/embeddings/')) {
      reports.push(unsupportedFeature('embedded.object', { detail: '임베디드 워크북/OLE는 바이트 그대로 보존된다' }));
    }
    if (has('ppt/media/')) {
      reports.push(unsupportedFeature('media.image', { detail: '이미지 파트는 바이트 그대로 보존된다(교체는 명시적 요청 시에만)' }));
    }
    if (has('customXml/')) {
      reports.push(unsupportedFeature('customXml.item', { detail: 'customXml 파트는 보존된다' }));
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
    if (has('ppt/notesSlides/')) {
      reports.push(
        unsupportedFeature('notes.placeholder', {
          detail: '발표자 노트 본문만 편집한다 — 슬라이드 이미지·슬라이드 번호 placeholder는 보존',
        }),
      );
    }
    if (has('ppt/slideMasters/') || has('ppt/theme/')) {
      reports.push(unsupportedFeature('theme.master.layout', { detail: '마스터·테마·레이아웃 파트는 바이트 그대로 보존된다' }));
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

  private buildOperations(): Map<string, KernelOperation<unknown, unknown>> {
    const unsupported = () => this.unsupportedFeatures();
    const operation = <Req, Res>(
      functionId: string,
      inputSchema: KernelOperation<Req, Res>['inputSchema'],
      run: (request: Req) => Res,
      checkRequest?: KernelOperation<Req, Res>['checkRequest'],
    ): KernelOperation<Req, Res> => ({
      functionId,
      functionVersion: FUNCTION_VERSION,
      ...(inputSchema ? { inputSchema } : {}),
      ...(checkRequest ? { checkRequest } : {}),
      unsupported,
      run,
    });

    const atLeastOneGeometryField = (request: unknown) => {
      const value = request as SetGeometryRequest;
      const has =
        value.x !== undefined ||
        value.y !== undefined ||
        value.cx !== undefined ||
        value.cy !== undefined ||
        value.rotation !== undefined;
      return has
        ? { ok: true as const, violations: [] }
        : { ok: false as const, violations: [{ path: '(root)', message: '바꿀 값이 하나 필요하다' }] };
    };

    const operations: Array<KernelOperation<unknown, unknown>> = [
      operation('pptx.text.set', SET_TEXT_INPUT_SCHEMA, (request) => this.applySetText(request as SetTextRequest)),
      operation('pptx.text.setBatch', SET_TEXTS_INPUT_SCHEMA, (request) => this.applySetTexts(request as SetTextsRequest)),
      operation('pptx.text.find', FIND_TEXT_INPUT_SCHEMA, (request) => this.applyFindText(request as FindTextRequest)),
      operation('pptx.text.replace', REPLACE_TEXT_INPUT_SCHEMA, (request) =>
        this.applyReplaceText(request as ReplaceTextRequest),
      ),
      operation('pptx.slide.inspect', SLIDE_INSPECT_INPUT_SCHEMA, (request) =>
        this.applySlideInspect(request as SlideInspectRequest),
      ),
      operation('pptx.slide.add', SLIDE_ADD_INPUT_SCHEMA, (request) => this.applyAddSlide(request as AddSlideRequest)),
      operation('pptx.slide.duplicate', SLIDE_DUPLICATE_INPUT_SCHEMA, (request) =>
        this.applyDuplicateSlide(request as DuplicateSlideRequest),
      ),
      operation('pptx.slide.delete', SLIDE_DELETE_INPUT_SCHEMA, (request) =>
        this.applyDeleteSlide(request as { slideIndex: number }),
      ),
      operation('pptx.slide.move', SLIDE_MOVE_INPUT_SCHEMA, (request) => this.applyMoveSlide(request as MoveSlideRequest)),
      operation(
        'pptx.shape.addTextBox',
        SHAPE_ADD_TEXTBOX_INPUT_SCHEMA,
        (request) => this.applyAddTextBox(request as AddTextBoxRequest),
        (request) => {
          const value = request as AddTextBoxRequest;
          return (value.text !== undefined) !== (value.paragraphs !== undefined) || (value.text === undefined && value.paragraphs === undefined)
            ? { ok: true, violations: [] }
            : { ok: false, violations: [{ path: '(root)', message: 'text와 paragraphs 중 하나만 지정한다' }] };
        },
      ),
      operation('pptx.shape.delete', SHAPE_DELETE_INPUT_SCHEMA, (request) =>
        this.applyDeleteShape(request as ShapeTargetRequest),
      ),
      operation('pptx.shape.setGeometry', SHAPE_SET_GEOMETRY_INPUT_SCHEMA, (request) =>
        this.applySetGeometry(request as SetGeometryRequest), atLeastOneGeometryField),
      operation(
        'pptx.shape.setText',
        SHAPE_SET_TEXT_INPUT_SCHEMA,
        (request) => this.applySetShapeText(request as SetShapeTextRequest),
        (request) => {
          const value = request as SetShapeTextRequest;
          return value.text !== undefined || value.paragraphs !== undefined
            ? { ok: true, violations: [] }
            : { ok: false, violations: [{ path: '(root)', message: 'text 또는 paragraphs가 필요하다' }] };
        },
      ),
      operation('pptx.table.setCellText', TABLE_SET_CELL_TEXT_INPUT_SCHEMA, (request) =>
        this.applySetTableCellText(request as TableCellRequest),
      ),
      operation('pptx.table.insertRow', TABLE_INSERT_ROW_INPUT_SCHEMA, (request) =>
        this.applyInsertTableRow(request as TableRowRequest),
      ),
      operation('pptx.table.deleteRow', TABLE_DELETE_ROW_INPUT_SCHEMA, (request) =>
        this.applyDeleteTableRow(request as TableRowRequest & { row: number }),
      ),
      operation(
        'pptx.notes.setText',
        NOTES_SET_TEXT_INPUT_SCHEMA,
        (request) => this.applySetNotesText(request as NotesSetTextRequest),
        (request) => {
          const value = request as NotesSetTextRequest;
          return value.text !== undefined || value.paragraphs !== undefined
            ? { ok: true, violations: [] }
            : { ok: false, violations: [{ path: '(root)', message: 'text 또는 paragraphs가 필요하다' }] };
        },
      ),
      operation('pptx.notes.inspect', NOTES_INSPECT_INPUT_SCHEMA, (request) =>
        this.applyNotesInspect(request as NotesInspectRequest),
      ),
      operation('pptx.image.setAltText', IMAGE_SET_ALT_TEXT_INPUT_SCHEMA, (request) =>
        this.applySetImageAltText(request as SetAltTextRequest),
      ),
      operation('pptx.image.replace', IMAGE_REPLACE_INPUT_SCHEMA, (request) =>
        this.applyReplaceImage(request as ReplaceImageRequest),
      ),
    ];
    return new Map(operations.map((entry) => [entry.functionId, entry]));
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

export type { ObjectLocator, ElementRange };
