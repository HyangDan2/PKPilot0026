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
  CONTRACT_VERSION,
  DEFAULT_EXECUTION_LIMITS,
  objectRef,
  parseObjectRef,
  type BatchResult,
  type DocumentIdentity,
  type DocumentInventory,
  type DocumentRevision,
  type DocumentSession,
  type ExecutionContext,
  type ExecutionLimits,
  type ExecutionResult,
  type FunctionInventoryEntry,
  type HistoryOptions,
  type HistoryState,
  type HistoryStep,
  type ObjectLocator,
  type ObjectReferenceCheck,
  type ObjectSummary,
  type OfficeCommand,
  type OperationError,
  type RasterMediaPartView,
  type ResolvedObjectReference,
  type TransactionCommitResult,
  type TransactionStatus,
  type UndoRedoResult,
  type UnsupportedFeatureReport,
} from '@pkpilot0026/contracts';
import {
  DocumentKernel,
  ReferenceLedger,
  TransactionManager,
  checkReference,
  digestParts,
  diffPartDigests,
  executeKernelBatch,
  failResult,
  identityFor,
  metaFor,
  okResult,
  operationError,
  revisionOf,
  unsupportedFeature,
  type KernelBatchEntry,
  type KernelOperation,
} from '@pkpilot0026/core';
import {
  OoxmlPackage,
  PackageError,
  PackagePartStore,
  appendShape,
  applyTextEdits,
  assertImageMatchesContentType,
  decodeBase64,
  deleteTableRow,
  duplicateShapeInXml,
  formatShapeTextInXml,
  setShapeFillInXml,
  setShapeLineInXml,
  type PptxBasicShapePreset,
  type PptxLineOptions,
  type PptxTextAlign,
  editPptxParagraph,
  fillTemplate,
  findElement,
  insertPptxParagraph,
  insertTableRow,
  mergePptxParagraph,
  moveSlideId,
  notesBodyShape,
  pptxZOrderSiblings,
  readChart,
  readLayout,
  readSlideIdList,
  readRasterMediaPart,
  replaceAcrossRuns,
  resolveTarget,
  scanPptxRuns,
  scanPptxShapes,
  scanTemplateTokens,
  setChartSeries,
  setChartTitle,
  setShapeAltText,
  setShapeGeometry,
  setShapeText,
  setShapeZOrderInXml,
  setTableCellTextInShape,
  splitPptxParagraph,
  tableCellRange,
  tableRowRanges,
  tableText,
  type ChartSeriesView,
  type ElementRange,
  type LayoutView,
  type PackageValidation,
  type PptxZOrder,
  type ShapeGeometry,
  type ShapeRecord,
  type TableCellRef,
  type TextRunRecord,
} from '@pkpilot0026/opc';

import { PPTX_PRESENTATION_PART, PPTX_FUNCTION_VERSION } from './constants.js';
import { PPTX_CAPABILITY, PPTX_UNSUPPORTED } from './capability.js';
import { PPTX_FUNCTIONS } from './schemas.js';
import { toShapeView, type PptxShapeView } from './inventory.js';
import {
  FIND_TEXT_INPUT_SCHEMA,
  LAYOUT_INSPECT_INPUT_SCHEMA,
  CHART_INSPECT_INPUT_SCHEMA,
  CHART_SET_SERIES_INPUT_SCHEMA,
  CHART_SET_TITLE_INPUT_SCHEMA,
  CROSS_RUN_REPLACE_INPUT_SCHEMA,
  TEMPLATE_INSPECT_INPUT_SCHEMA,
  TEMPLATE_FILL_INPUT_SCHEMA,
  BATCH_EXECUTE_INPUT_SCHEMA,
  TRANSACTION_APPLY_INPUT_SCHEMA,
  TRANSACTION_ID_INPUT_SCHEMA,
  TRANSACTION_STATUS_INPUT_SCHEMA,
  EMPTY_INPUT_SCHEMA,
  REF_CHECK_INPUT_SCHEMA,
  CAPABILITY_INVENTORY_INPUT_SCHEMA,
  IMAGE_REPLACE_INPUT_SCHEMA,
  IMAGE_INSERT_INPUT_SCHEMA,
  IMAGE_SET_ALT_TEXT_INPUT_SCHEMA,
  NOTES_INSPECT_INPUT_SCHEMA,
  NOTES_SET_TEXT_INPUT_SCHEMA,
  REPLACE_TEXT_INPUT_SCHEMA,
  SET_TEXTS_INPUT_SCHEMA,
  SET_TEXT_INPUT_SCHEMA,
  SHAPE_ADD_TEXTBOX_INPUT_SCHEMA,
  SHAPE_ADD_INPUT_SCHEMA,
  SHAPE_SET_FILL_INPUT_SCHEMA,
  SHAPE_SET_LINE_INPUT_SCHEMA,
  TEXT_FORMAT_INPUT_SCHEMA,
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
  TEXT_EDIT_INPUT_SCHEMA,
  PARAGRAPH_INSERT_INPUT_SCHEMA,
  PARAGRAPH_SPLIT_INPUT_SCHEMA,
  PARAGRAPH_MERGE_INPUT_SCHEMA,
  SHAPE_SET_ZORDER_INPUT_SCHEMA,
  SHAPE_DUPLICATE_INPUT_SCHEMA,
  RENDER_INSPECT_INPUT_SCHEMA,
} from './schemas.js';
import { pptxRenderInspect, type PptxRenderInspectRequest, type PptxRenderInspectValue } from './render-inspect.js';
import { resolvePlaceholderGeometryForRecord } from './placeholder-geometry.js';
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

/**
 * Undo 단위를 스스로 관리하는 함수 — 커널이 개별 Undo 지점을 만들면 안 된다.
 * 트랜잭션은 커밋에서, 배치는 실행 끝에서, Undo/Redo는 스택 자체가 단위다.
 */
const NO_SELF_HISTORY = new Set([
  'pptx.transaction.begin',
  'pptx.transaction.apply',
  'pptx.transaction.commit',
  'pptx.transaction.abort',
  'pptx.batch.execute',
  'pptx.history.undo',
  'pptx.history.redo',
]);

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
  materializePlaceholders?: boolean;
  includeUtilityPlaceholders?: boolean;
}

export interface AddSlideValue {
  slideIndex: number;
  partName: string;
  slideId: number;
  layoutPartName: string | null;
  notesPartName: string | null;
  /** A301 — materialize된 placeholder(요청하지 않았으면 없음). */
  placeholders?: Array<{ type: string; shapeId: string; name: string | null; hasTitleText: boolean }>;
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

export interface AddShapeRequest {
  slideIndex?: number;
  prst: PptxBasicShapePreset;
  x: number;
  y: number;
  cx: number;
  cy: number;
  rotation?: number;
  name?: string;
  text?: string;
  paragraphs?: string[];
  fill?: string;
  line?: PptxLineOptions;
}

export interface SetShapeFillRequest extends ShapeTargetRequest {
  fill: { kind: 'solid'; color?: string } | { kind: 'none' };
}

export interface SetShapeLineRequest extends ShapeTargetRequest {
  line: PptxLineOptions;
}

export interface TextFormatRequest extends ShapeTargetRequest {
  paragraphIndex?: number;
  runIndex?: number;
  align?: PptxTextAlign;
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string;
  fontFamily?: string;
}

export interface ShapeFormatValue extends ShapeRefValue {
  changed: boolean;
}

export interface TextFormatValue extends ShapeFormatValue {
  paragraphs: number;
  runs: number;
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

/* ------------------------------------------------------------------------- */
/* WO-0003A — 레이아웃 · 차트 · 템플릿 · 배치 · 트랜잭션                        */
/* ------------------------------------------------------------------------- */

export interface LayoutInspectRequest {
  /** 특정 슬라이드가 쓰는 레이아웃만 볼 때. */
  slideIndex?: number;
  /** 레이아웃 placeholder 상세 포함(기본 true). */
  includePlaceholders?: boolean;
}

export interface LayoutInspectValue {
  masters: Array<{
    masterIndex: number;
    partName: string;
    themePartName: string | null;
    layoutCount: number;
  }>;
  layouts: Array<LayoutView & { layoutIndex: number; masterPartName: string }>;
  /** 슬라이드별 사용 레이아웃. */
  usedBy: Array<{ slideIndex: number; partName: string; layoutPartName: string | null }>;
  themes: Array<{ partName: string; masterPartName: string }>;
}

export interface ChartTargetRequest {
  slideIndex: number;
  shapeId?: string;
  ref?: string;
}

export interface ChartInspectRequest extends Partial<ChartTargetRequest> {}

export interface ChartEntryView {
  slideIndex: number;
  partName: string;
  shapeId: string;
  ref: string;
  chartPartName: string;
  chartType: string | null;
  title: string | null;
  hasLegend: boolean;
  externalDataRelId: string | null;
  embeddedWorkbookPart: string | null;
  series: ChartSeriesView[];
}

export interface ChartInspectValue {
  charts: ChartEntryView[];
}

export interface ChartSetSeriesRequest extends ChartTargetRequest {
  seriesIndex: number;
  name?: string | null;
  categories?: string[];
  values?: Array<number | string>;
  valueFormat?: string;
}

export interface ChartSetSeriesValue {
  slideIndex: number;
  shapeId: string;
  chartPartName: string;
  seriesIndex: number;
  before: ChartSeriesView | null;
  after: ChartSeriesView | null;
  /** 임베디드 워크북을 함께 쓰지 않았으므로 true — `meta.unsupported`로 보고된다. */
  embeddedWorkbookStale: boolean;
}

export interface ChartSetTitleRequest extends ChartTargetRequest {
  /** `null`이면 제목 제거. */
  title: string | null;
}

export interface ChartSetTitleValue {
  slideIndex: number;
  shapeId: string;
  chartPartName: string;
  before: string | null;
  after: string | null;
}

export interface CrossRunReplaceRequest {
  find: string;
  replace: string;
  slideIndex?: number;
  shapeId?: string;
  caseSensitive?: boolean;
  maxReplacements?: number;
}

export interface CrossRunReplaceValue {
  replacements: Array<{
    slideIndex: number;
    partName: string;
    shapeId: string;
    paragraphIndex: number;
    runIndex: number;
    offset: number;
    before: string;
    after: string;
    runSpan: number;
  }>;
  partsChanged: string[];
}

export interface TemplateFillRequest {
  values: Record<string, string | number | boolean | null>;
  slideIndex?: number;
  open?: string;
  close?: string;
  missing?: 'keep' | 'empty' | 'fail';
}

export interface TemplateInspectRequest {
  slideIndex?: number;
  open?: string;
  close?: string;
}

export interface TemplateInspectValue {
  tokens: Array<{ key: string; count: number; locations: Array<Record<string, unknown>> }>;
  parts: string[];
}

export interface TemplateFillValue {
  filled: Array<{ key: string; value: string; count: number }>;
  missing: string[];
  /** 값을 받았지만 문서에 그 칸이 없어 쓰지 않은 키. */
  unused: string[];
  partsChanged: string[];
}

export interface BatchOperationRequest {
  operationId: string;
  functionId: string;
  request: unknown;
  expectedRevision?: string;
}

export interface BatchExecuteRequest {
  batchId?: string;
  operations: BatchOperationRequest[];
  atomicity?: 'all-or-nothing' | 'best-effort';
  conflictScope?: 'object' | 'part';
}

export interface TransactionApplyRequest {
  transactionId: string;
  operationId?: string;
  functionId: string;
  request: unknown;
  expectedRevision?: string;
}

export interface TransactionApplyValue {
  transactionId: string;
  operationId: string;
  functionId: string;
  result: unknown;
  changedParts: string[];
  revision: string;
}

export interface TransactionIdRequest {
  transactionId: string;
}

export interface CapabilityInventoryValue {
  contractVersion: string;
  format: 'pptx';
  functions: Array<{ functionId: string; displayName: { en: string; ko: string }; preservation: string }>;
  capability: Record<string, unknown>;
  unsupported: { policy: string; known: string[] };
  transaction: boolean;
  batch: boolean;
  undoRedo: boolean;
  references: 'canonical' | 'lifecycle';
}

/* ── R1.1 Contract v1.1.0 신규 6함수 요청·응답 ─────────────────────────── */

export interface TextEditRequest extends ShapeTargetRequest {
  paragraphIndex: number;
  start: number;
  end: number;
  text: string;
  expectedText?: string;
}

export interface TextEditValue {
  partName: string;
  slideIndex: number;
  shapeId: string;
  paragraphIndex: number;
  before: string;
  after: string;
}

export interface ParagraphInsertRequest extends ShapeTargetRequest {
  paragraphIndex?: number;
  text?: string;
  templateParagraphIndex?: number;
}

export interface ParagraphInsertValue {
  partName: string;
  slideIndex: number;
  shapeId: string;
  paragraphIndex: number;
  paragraphCount: number;
}

export interface ParagraphSplitRequest extends ShapeTargetRequest {
  paragraphIndex: number;
  offset: number;
  expectedText?: string;
}

export interface ParagraphSplitValue {
  partName: string;
  slideIndex: number;
  shapeId: string;
  paragraphIndex: number;
  before: string;
  left: string;
  right: string;
}

export interface ParagraphMergeRequest extends ShapeTargetRequest {
  paragraphIndex: number;
}

export interface ParagraphMergeValue {
  partName: string;
  slideIndex: number;
  shapeId: string;
  paragraphIndex: number;
  beforeLeft: string;
  beforeRight: string;
  after: string;
}

export interface SetZOrderRequest extends ShapeTargetRequest {
  order: PptxZOrder;
}

export interface SetZOrderValue extends ShapeRefValue {
  order: PptxZOrder;
  zIndexBefore: number;
  zIndexAfter: number;
  siblingCount: number;
}

export interface DuplicateShapeRequest extends ShapeTargetRequest {
  dx?: number;
  dy?: number;
}

export interface DuplicateShapeValue {
  partName: string;
  slideIndex: number;
  sourceShapeId: string;
  shapeId: string;
  ref: string;
  geometry: ShapeGeometry | null;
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
  private readonly references = new ReferenceLedger();
  private readonly transactions: TransactionManager;
  /** 차트 캐시를 바꿨지만 임베디드 워크북은 그대로인 파트 — 미지원 보고용. */
  private readonly staleChartParts = new Set<string>();
  /** `execute()`로 들어온 선택 히스토리 힌트 — 트랜잭션 커밋·배치 커밋에 전달한다. */
  private pendingHistory: HistoryOptions | undefined;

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
    this.transactions = new TransactionManager(this.kernel);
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
    // A408 — 암호화된 OOXML은 편집·보존이 불가능하다. 열어 놓고 "차단됨"만 보고하면
    // 성공으로 오해되므로 열기 자체를 거부한다(문서는 손대지 않는다).
    if (pkg.has('EncryptedPackage') || pkg.has('EncryptionInfo')) {
      throw new PackageError('UNSUPPORTED_FEATURE', '암호화된 OOXML 패키지는 열지 않는다', {
        details: { reason: 'encrypted.package' },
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

  /** R1.3 FINAL additive 읽기 계약 — 렌더용 래스터 이미지 파트 읽기(읽기 전용). */
  async readMediaPart(partName: string): Promise<ExecutionResult<RasterMediaPartView>> {
    const outcome = readRasterMediaPart({ parts: this.pkg.parts, contentTypeOf: (name) => this.pkg.contentTypeOf(name) }, partName);
    const rev = this.kernel.revision;
    const meta = metaFor({
      functionId: 'media.read',
      functionVersion: FUNCTION_VERSION,
      documentType: 'pptx',
      revisionBefore: rev.revision,
      revisionAfter: rev.revision,
      bytesBefore: rev.byteLength,
      bytesAfter: rev.byteLength,
      durationMs: 0,
      changedParts: [],
    });
    if (!outcome.ok) {
      return failResult<RasterMediaPartView>(operationError(outcome.code, outcome.message, { partName, details: { reason: outcome.reason } }), meta);
    }
    return okResult<RasterMediaPartView>(
      { partName: outcome.partName, contentType: outcome.contentType, mimeType: outcome.mimeType, byteLength: outcome.byteLength, dataBase64: outcome.dataBase64 },
      meta,
    );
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

  private slideSizeEmu(): { cx: number; cy: number } {
    const presXml = this.pkg.xml(PPTX_PRESENTATION_PART);
    const sldSz = findElement(presXml, 'p:sldSz');
    return {
      cx: Number(sldSz?.attrs['cx'] ?? 0),
      cy: Number(sldSz?.attrs['cy'] ?? 0),
    };
  }

  private shapeViewsOf(slideIndex: number, partName: string): PptxShapeView[] {
    const records = this.shapeRecordsOf(partName);
    const needsPlaceholderFallback = records.some(
      (record) => record.geometry === null && record.placeholderType !== null,
    );
    if (!needsPlaceholderFallback) {
      return records.map((record) => toShapeView(slideIndex, record));
    }
    const layoutRel = this.pkg.relationshipsOf(partName).find((rel) => rel.type.endsWith('/slideLayout'));
    const layoutPartName = layoutRel ? resolveTarget(partName, layoutRel) : null;
    const layoutPlaceholders =
      layoutPartName !== null && this.pkg.has(layoutPartName)
        ? scanPptxShapes(this.pkg.xml(layoutPartName), layoutPartName).filter(
            (shape) => shape.placeholderType !== null,
          )
        : [];
    const masterRel =
      layoutPartName !== null
        ? this.pkg.relationshipsOf(layoutPartName).find((rel) => rel.type.endsWith('/slideMaster'))
        : undefined;
    const masterPartName = masterRel && layoutPartName !== null ? resolveTarget(layoutPartName, masterRel) : null;
    const masterPlaceholders =
      masterPartName !== null && this.pkg.has(masterPartName)
        ? scanPptxShapes(this.pkg.xml(masterPartName), masterPartName).filter(
            (shape) => shape.placeholderType !== null,
          )
        : [];
    const slideSize = this.slideSizeEmu();
    return records.map((record) => {
      if (record.geometry !== null || record.placeholderType === null) {
        return toShapeView(slideIndex, record);
      }
      const resolved = resolvePlaceholderGeometryForRecord(
        record,
        layoutPlaceholders,
        masterPlaceholders,
        slideSize,
      );
      if (resolved === null) return toShapeView(slideIndex, record);
      return toShapeView(slideIndex, { ...record, geometry: resolved.geometry });
    });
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

  insertImage(request: {
    slideIndex: number;
    dataBase64: string;
    mimeType?: 'image/png' | 'image/jpeg';
    x?: number;
    y?: number;
    cx?: number;
    cy?: number;
    name?: string;
    description?: string;
  }): ExecutionResult<{
    slideIndex: number;
    partName: string;
    shapeId: string;
    relId: string;
    mimeType: string;
    bytesAfter: number;
    ref: string;
  }> {
    return this.run('pptx.image.insert', request);
  }

  /* ── R1.1 Contract v1.1.0 신규 6함수 ───────────────────────────────── */

  /** 문단 문자 범위 편집 — 혼합 서식 보존(런 분할/병합). */
  editText(request: TextEditRequest): ExecutionResult<TextEditValue> {
    return this.run('pptx.text.edit', request);
  }

  insertParagraph(request: ParagraphInsertRequest): ExecutionResult<ParagraphInsertValue> {
    return this.run('pptx.paragraph.insert', request);
  }

  splitParagraph(request: ParagraphSplitRequest): ExecutionResult<ParagraphSplitValue> {
    return this.run('pptx.paragraph.split', request);
  }

  mergeParagraph(request: ParagraphMergeRequest): ExecutionResult<ParagraphMergeValue> {
    return this.run('pptx.paragraph.merge', request);
  }

  setShapeZOrder(request: SetZOrderRequest): ExecutionResult<SetZOrderValue> {
    return this.run('pptx.shape.setZOrder', request);
  }

  duplicateShape(request: DuplicateShapeRequest): ExecutionResult<DuplicateShapeValue> {
    return this.run('pptx.shape.duplicate', request);
  }

  /** 저장 지점 알림 — 새 Undo 단위 없이 열린 병합 체인만 닫는다(R1.1). */
  markSaved(revision?: string): void {
    this.kernel.markSaved(revision);
  }

  private run<Req, Res>(functionId: string, request: Req): ExecutionResult<Res> {
    const operation = this.operations.get(functionId);
    if (!operation) {
      throw new Error(`등록되지 않은 함수 ${functionId}`);
    }
    // 트랜잭션·배치·Undo/Redo는 자체적으로 Undo 단위를 관리한다(A306).
    const recordHistory = !NO_SELF_HISTORY.has(functionId);
    return this.kernel.execute(operation as KernelOperation<Req, Res>, request, { recordHistory });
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
        ...(request.materializePlaceholders !== undefined
          ? { materializePlaceholders: request.materializePlaceholders }
          : {}),
        ...(request.includeUtilityPlaceholders !== undefined
          ? { includeUtilityPlaceholders: request.includeUtilityPlaceholders }
          : {}),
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
      ...(result.placeholders.length > 0 ? { placeholders: result.placeholders } : {}),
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

  private applyAddShape(request: AddShapeRequest): ShapeRefValue {
    const slide = this.slideAt(request.slideIndex!);
    const paragraphs = request.paragraphs ?? (request.text !== undefined ? [request.text] : ['']);
    const appended = appendShape(this.pkg.xml(slide.partName), {
      prst: request.prst,
      x: request.x,
      y: request.y,
      cx: request.cx,
      cy: request.cy,
      ...(request.rotation !== undefined ? { rotation: request.rotation } : {}),
      ...(request.name !== undefined ? { name: request.name } : {}),
      paragraphs,
      ...(request.fill !== undefined ? { fill: request.fill } : {}),
      ...(request.line !== undefined ? { line: request.line } : {}),
    });
    this.pkg.setXml(slide.partName, appended.xml);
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

  private applySetShapeFill(request: SetShapeFillRequest): ShapeFormatValue {
    const context = this.shapeTarget(request);
    const fill =
      request.fill.kind === 'none'
        ? ({ kind: 'none' } as const)
        : ({ kind: 'solid', color: request.fill.color ?? '' } as const);
    if (fill.kind === 'solid' && fill.color === '') {
      throw new PackageError('INVALID_REQUEST', 'solid 채우기에는 color(#RRGGBB)가 필요하다');
    }
    const outcome = setShapeFillInXml(context.xml, context.record, fill);
    if (outcome.changed) this.pkg.setXml(context.partName, outcome.xml);
    return { ...this.shapeRefValue(context), changed: outcome.changed };
  }

  private applySetShapeLine(request: SetShapeLineRequest): ShapeFormatValue {
    const context = this.shapeTarget(request);
    const outcome = setShapeLineInXml(context.xml, context.record, request.line);
    if (outcome.changed) this.pkg.setXml(context.partName, outcome.xml);
    return { ...this.shapeRefValue(context), changed: outcome.changed };
  }

  private applyFormatText(request: TextFormatRequest): TextFormatValue {
    const context = this.shapeTarget(request);
    const outcome = formatShapeTextInXml(context.xml, context.record, {
      ...(request.paragraphIndex !== undefined ? { paragraphIndex: request.paragraphIndex } : {}),
      ...(request.runIndex !== undefined ? { runIndex: request.runIndex } : {}),
      ...(request.align !== undefined ? { align: request.align } : {}),
      ...(request.fontSizePt !== undefined ? { fontSizePt: request.fontSizePt } : {}),
      ...(request.bold !== undefined ? { bold: request.bold } : {}),
      ...(request.italic !== undefined ? { italic: request.italic } : {}),
      ...(request.underline !== undefined ? { underline: request.underline } : {}),
      ...(request.color !== undefined ? { color: request.color } : {}),
      ...(request.fontFamily !== undefined ? { fontFamily: request.fontFamily } : {}),
    });
    if (outcome.changed) this.pkg.setXml(context.partName, outcome.xml);
    return {
      ...this.shapeRefValue(context),
      changed: outcome.changed,
      paragraphs: outcome.paragraphs,
      runs: outcome.runs,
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

  private applyRenderInspect(request: PptxRenderInspectRequest): PptxRenderInspectValue {
    return pptxRenderInspect(this.pkg, this.slides(), request);
  }

  private applySetGeometry(request: SetGeometryRequest): SetGeometryValue {
    const context = this.shapeTarget(request);
    if (context.record.elementKind === 'group') {
      // R1.2 — 그룹의 p:grpSpPr/a:xfrm을 수정한다. chExt가 0인 퇴화 그룹은 거부(문서 무변경).
      // m-9: chExt 검사는 서브트리 전체가 아니라 대상 그룹 자신의 p:grpSpPr/a:xfrm 안으로 한정한다.
      // (자신의 chExt가 없고 중첩 그룹의 chExt가 0이어도 정상 그룹을 퇴화로 잘못 거부하지 않는다.)
      const raw = context.xml.slice(context.record.start, context.record.end);
      const grpSpPr = findElement(raw, 'p:grpSpPr');
      const ownXfrm = grpSpPr ? findElement(raw, 'a:xfrm', grpSpPr.start) : null;
      const ownXfrmScope = grpSpPr && ownXfrm && ownXfrm.end <= grpSpPr.end ? ownXfrm : null;
      const chExtMatch = ownXfrmScope
        ? /<a:chExt\b[^>]*>/.exec(raw.slice(ownXfrmScope.start, ownXfrmScope.end))
        : null;
      if (chExtMatch) {
        const cx = /\bcx="(-?\d+)"/.exec(chExtMatch[0])?.[1];
        const cy = /\bcy="(-?\d+)"/.exec(chExtMatch[0])?.[1];
        if (cx !== undefined && Number(cx) === 0) {
          throw new PackageError('UNSUPPORTED_FEATURE', '퇴화한 그룹(chExt.cx=0)의 좌표계는 편집할 수 없다', {
            partName: context.partName,
            details: { shapeId: context.record.shapeId ?? '', axis: 'cx' },
          });
        }
        if (cy !== undefined && Number(cy) === 0) {
          throw new PackageError('UNSUPPORTED_FEATURE', '퇴화한 그룹(chExt.cy=0)의 좌표계는 편집할 수 없다', {
            partName: context.partName,
            details: { shapeId: context.record.shapeId ?? '', axis: 'cy' },
          });
        }
      }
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

  /* --- R1.1 문단 직접 편집 · z-order · 복제 ----------------------- */

  private applyEditText(request: TextEditRequest): TextEditValue {
    const context = this.shapeTarget(request);
    const outcome = editPptxParagraph(
      context.xml,
      context.record,
      request.paragraphIndex,
      request.start,
      request.end,
      request.text,
      request.expectedText,
    );
    if (outcome.changed) this.pkg.setXml(context.partName, outcome.xml);
    return {
      partName: context.partName,
      slideIndex: context.slideIndex,
      shapeId: context.record.shapeId ?? '',
      paragraphIndex: request.paragraphIndex,
      before: outcome.before,
      after: outcome.after,
    };
  }

  private applyInsertParagraph(request: ParagraphInsertRequest): ParagraphInsertValue {
    const context = this.shapeTarget(request);
    const outcome = insertPptxParagraph(context.xml, context.record, {
      ...(request.paragraphIndex !== undefined ? { paragraphIndex: request.paragraphIndex } : {}),
      ...(request.text !== undefined ? { text: request.text } : {}),
      ...(request.templateParagraphIndex !== undefined ? { templateParagraphIndex: request.templateParagraphIndex } : {}),
    });
    if (outcome.xml !== context.xml) this.pkg.setXml(context.partName, outcome.xml);
    return {
      partName: context.partName,
      slideIndex: context.slideIndex,
      shapeId: context.record.shapeId ?? '',
      paragraphIndex: outcome.paragraphIndex,
      paragraphCount: outcome.paragraphCount,
    };
  }

  private applySplitParagraph(request: ParagraphSplitRequest): ParagraphSplitValue {
    const context = this.shapeTarget(request);
    const outcome = splitPptxParagraph(
      context.xml,
      context.record,
      request.paragraphIndex,
      request.offset,
      request.expectedText,
    );
    if (outcome.xml !== context.xml) this.pkg.setXml(context.partName, outcome.xml);
    return {
      partName: context.partName,
      slideIndex: context.slideIndex,
      shapeId: context.record.shapeId ?? '',
      paragraphIndex: request.paragraphIndex,
      before: outcome.before,
      left: outcome.left,
      right: outcome.right,
    };
  }

  private applyMergeParagraph(request: ParagraphMergeRequest): ParagraphMergeValue {
    const context = this.shapeTarget(request);
    const outcome = mergePptxParagraph(context.xml, context.record, request.paragraphIndex);
    if (outcome.xml !== context.xml) this.pkg.setXml(context.partName, outcome.xml);
    return {
      partName: context.partName,
      slideIndex: context.slideIndex,
      shapeId: context.record.shapeId ?? '',
      paragraphIndex: request.paragraphIndex,
      beforeLeft: outcome.beforeLeft,
      beforeRight: outcome.beforeRight,
      after: outcome.after,
    };
  }

  /** z-order 대상 검증 — 직접 `p:spTree` 자식(Z)이고 placeholder가 아니어야 한다. 그룹 내부·중첩 그룹은 R1.2에서도 거부한다. */
  private assertZOrderTarget(context: ShapeTargetContext): void {
    if (context.record.placeholderType !== null) {
      throw new PackageError('UNSUPPORTED_FEATURE', 'placeholder 도형은 z-order 대상이 아니다', {
        partName: context.partName,
        details: { shapeId: context.record.shapeId ?? '' },
      });
    }
    if (context.record.depth > 0 || context.record.parentShapeId !== null) {
      throw new PackageError('UNSUPPORTED_FEATURE', '그룹 내부 도형·중첩 그룹은 z-order 대상이 아니다', {
        partName: context.partName,
        details: { shapeId: context.record.shapeId ?? '' },
      });
    }
    const inZ = pptxZOrderSiblings(context.xml).some((range) => range.start === context.record.start);
    if (!inZ) {
      throw new PackageError('UNSUPPORTED_FEATURE', 'p:spTree 직계 도형(Z 형제 목록) 밖의 요소는 z-order 대상이 아니다', {
        partName: context.partName,
        details: { shapeId: context.record.shapeId ?? '' },
      });
    }
  }

  private applySetShapeZOrder(request: SetZOrderRequest): SetZOrderValue {
    const context = this.shapeTarget(request);
    this.assertZOrderTarget(context);
    const outcome = setShapeZOrderInXml(context.xml, context.record, request.order);
    if (outcome.changed) this.pkg.setXml(context.partName, outcome.xml);
    return {
      ...this.shapeRefValue(context),
      order: request.order,
      zIndexBefore: outcome.zIndexBefore,
      zIndexAfter: outcome.zIndexAfter,
      siblingCount: outcome.siblingCount,
    };
  }

  private applyDuplicateShape(request: DuplicateShapeRequest): DuplicateShapeValue {
    const context = this.shapeTarget(request);
    const record = context.record;
    if (record.placeholderType !== null) {
      throw new PackageError('UNSUPPORTED_FEATURE', 'placeholder 도형은 복제할 수 없다(p:ph)', {
        partName: context.partName,
        details: { shapeId: record.shapeId ?? '' },
      });
    }
    if (record.depth > 0 || record.parentShapeId !== null) {
      throw new PackageError('UNSUPPORTED_FEATURE', '그룹 내부 도형·중첩 그룹은 복제할 수 없다', {
        partName: context.partName,
        details: { shapeId: record.shapeId ?? '' },
      });
    }
    const inZ = pptxZOrderSiblings(context.xml).some((range) => range.start === record.start);
    if (!inZ) {
      throw new PackageError('UNSUPPORTED_FEATURE', 'p:spTree 직계 도형 밖의 요소는 복제할 수 없다(mc:AlternateContent 내부 등)', {
        partName: context.partName,
        details: { shapeId: record.shapeId ?? '' },
      });
    }
    if (record.elementKind === 'graphicFrame' && record.table === null) {
      throw new PackageError('UNSUPPORTED_FEATURE', '차트·SmartArt·OLE 등 비표 graphicFrame은 복제할 수 없다(R1.2)', {
        partName: context.partName,
        details: { shapeId: record.shapeId ?? '' },
      });
    }
    if (
      record.elementKind !== 'shape' &&
      record.elementKind !== 'picture' &&
      record.elementKind !== 'connector' &&
      record.elementKind !== 'graphicFrame' &&
      record.elementKind !== 'group'
    ) {
      throw new PackageError('UNSUPPORTED_FEATURE', `${record.elementKind} 도형은 복제할 수 없다`, {
        partName: context.partName,
        details: { shapeId: record.shapeId ?? '' },
      });
    }
    const dx = request.dx ?? 0;
    const dy = request.dy ?? 0;
    if (!Number.isInteger(dx) || !Number.isInteger(dy)) {
      throw new PackageError('INVALID_REQUEST', 'dx/dy는 정수여야 한다', { details: { x: dx, y: dy } });
    }
    if (record.geometry === null) {
      if (dx !== 0 || dy !== 0) {
        throw new PackageError('UNSUPPORTED_FEATURE', '위치가 없는 도형에는 0이 아닌 dx/dy를 적용할 수 없다', {
          partName: context.partName,
          details: { shapeId: record.shapeId ?? '' },
        });
      }
    } else {
      const newX = record.geometry.x + dx;
      const newY = record.geometry.y + dy;
      const limit = 2147483648;
      if (!Number.isSafeInteger(newX) || newX < -limit || newX > limit) {
        throw new PackageError('INVALID_REQUEST', `복제된 도형 x 좌표 ${newX}가 범위 [-2147483648, 2147483648] 밖이다`, {
          details: { axis: 'x', x: newX, y: newY },
        });
      }
      if (!Number.isSafeInteger(newY) || newY < -limit || newY > limit) {
        throw new PackageError('INVALID_REQUEST', `복제된 도형 y 좌표 ${newY}가 범위 [-2147483648, 2147483648] 밖이다`, {
          details: { axis: 'y', x: newX, y: newY },
        });
      }
    }
    const outcome = duplicateShapeInXml(context.xml, context.partName, record, dx, dy);
    this.pkg.setXml(context.partName, outcome.xml);
    return {
      partName: context.partName,
      slideIndex: context.slideIndex,
      sourceShapeId: record.shapeId ?? '',
      shapeId: outcome.shapeId,
      ref: objectRef('pptx', {
        partName: context.partName,
        kind: 'shape',
        locator: { slideIndex: context.slideIndex, shapeId: outcome.shapeId },
      }),
      geometry: outcome.geometry,
    };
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

  private applyInsertImage(request: {
    slideIndex: number;
    dataBase64: string;
    mimeType?: 'image/png' | 'image/jpeg';
    x?: number;
    y?: number;
    cx?: number;
    cy?: number;
    name?: string;
    description?: string;
  }): {
    slideIndex: number;
    partName: string;
    shapeId: string;
    relId: string;
    mimeType: string;
    bytesAfter: number;
    ref: string;
  } {
    const slide = this.slideAt(request.slideIndex);
    const bytes = decodeBase64(request.dataBase64);
    if (bytes.length === 0) {
      throw new PackageError('INVALID_REQUEST', '이미지 바이트가 비어 있다');
    }
    const isPng =
      bytes.length >= 8 &&
      bytes[0] === 0x89 &&
      bytes[1] === 0x50 &&
      bytes[2] === 0x4e &&
      bytes[3] === 0x47 &&
      bytes[4] === 0x0d &&
      bytes[5] === 0x0a &&
      bytes[6] === 0x1a &&
      bytes[7] === 0x0a;
    const isJpeg = bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff;
    if (!isPng && !isJpeg) {
      throw new PackageError('UNSUPPORTED_VALUE', 'PNG 또는 JPEG 래스터 이미지만 지원한다');
    }
    const detectedMime: 'image/png' | 'image/jpeg' = isPng ? 'image/png' : 'image/jpeg';
    const ext = isPng ? 'png' : 'jpeg';
    if (request.mimeType !== undefined && request.mimeType !== detectedMime) {
      throw new PackageError('INVALID_REQUEST', `mimeType(${request.mimeType})이 실제 이미지 바이트(${detectedMime})와 다르다`);
    }
    assertImageMatchesContentType(bytes, detectedMime);

    let mediaIndex = 1;
    while (this.pkg.has(`ppt/media/image${mediaIndex}.${ext}`)) mediaIndex += 1;
    const mediaPartName = `ppt/media/image${mediaIndex}.${ext}`;
    this.pkg.registerDefault(ext, detectedMime);
    this.pkg.setPart(mediaPartName, bytes);

    const rel = this.pkg.addRelationship(slide.partName, {
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
      target: `../media/image${mediaIndex}.${ext}`,
    });

    const slideXml = this.pkg.xml(slide.partName);
    let maxId = 1;
    for (const match of slideXml.matchAll(/\bid="(\d+)"/g)) {
      const n = Number(match[1]);
      if (Number.isFinite(n) && n > maxId) maxId = n;
    }
    const shapeId = String(maxId + 1);
    const x = request.x ?? 5_029_200;
    const y = request.y ?? 1_828_800;
    const cx = request.cx ?? 3_657_600;
    const cy = request.cy ?? 2_743_200;
    const esc = (s: string) =>
      s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');
    const picName = esc((request.name?.trim() || `Picture ${shapeId}`).slice(0, 128));
    const picDescr = esc((request.description ?? '').slice(0, 1024));
    const picXml =
      '<p:pic>' +
      `<p:nvPicPr><p:cNvPr id="${shapeId}" name="${picName}" descr="${picDescr}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>` +
      `<p:blipFill><a:blip r:embed="${esc(rel.id)}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
      `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
      '</p:pic>';

    const closeTree = slideXml.lastIndexOf('</p:spTree>');
    if (closeTree < 0) {
      throw new PackageError('INVALID_PACKAGE', `${slide.partName}에 </p:spTree>가 없다`, { partName: slide.partName });
    }
    const nextSlideXml = `${slideXml.slice(0, closeTree)}${picXml}${slideXml.slice(closeTree)}`;
    this.pkg.setXml(slide.partName, nextSlideXml);
    return {
      slideIndex: slide.position,
      partName: mediaPartName,
      shapeId,
      relId: rel.id,
      mimeType: detectedMime,
      bytesAfter: bytes.length,
      ref: objectRef('pptx', {
        partName: slide.partName,
        kind: 'shape',
        locator: { slideIndex: slide.position, shapeId },
      }),
    };
  }

  /* ---------------------------------------------------------------- */
  /* A301 — 레이아웃 / 마스터 / 테마                                    */
  /* ---------------------------------------------------------------- */

  private masterParts(): string[] {
    return this.pkg.relatedTargets(PPTX_PRESENTATION_PART, 'slideMaster');
  }

  private themeOfMaster(masterPart: string): string | null {
    return this.pkg.relatedTargets(masterPart, 'theme')[0] ?? null;
  }

  private allLayouts(): Array<{ layoutIndex: number; partName: string; masterPartName: string }> {
    const out: Array<{ layoutIndex: number; partName: string; masterPartName: string }> = [];
    for (const master of this.masterParts()) {
      for (const layout of this.pkg.relatedTargets(master, 'slideLayout')) {
        if (!this.pkg.has(layout)) continue;
        out.push({ layoutIndex: out.length + 1, partName: layout, masterPartName: master });
      }
    }
    return out;
  }

  private layoutOfSlide(slidePart: string): string | null {
    const rel = this.pkg.relationshipsOf(slidePart).find((entry) => entry.type.endsWith('/slideLayout'));
    return rel ? resolveTarget(slidePart, rel) : null;
  }

  /** 마스터·레이아웃·테마와 placeholder 구조. 읽기 전용이며 파트를 쓰지 않는다. */
  layoutInspect(request: LayoutInspectRequest = {}): LayoutInspectValue {
    const layouts = this.allLayouts();
    const masters = this.masterParts().map((partName, index) => ({
      masterIndex: index + 1,
      partName,
      themePartName: this.themeOfMaster(partName),
      layoutCount: layouts.filter((layout) => layout.masterPartName === partName).length,
    }));
    const usedBy = this.slides().map((slide) => ({
      slideIndex: slide.position,
      partName: slide.partName,
      layoutPartName: this.layoutOfSlide(slide.partName),
    }));
    const slideFilter = request.slideIndex;
    const relevantLayouts =
      slideFilter === undefined
        ? layouts
        : layouts.filter((layout) => usedBy.some((entry) => entry.slideIndex === slideFilter && entry.layoutPartName === layout.partName));
    const includePlaceholders = request.includePlaceholders ?? true;
    return {
      masters,
      layouts: relevantLayouts.map((layout) => {
        const view = readLayout(this.pkg.xml(layout.partName), layout.partName);
        return {
          ...view,
          layoutIndex: layout.layoutIndex,
          masterPartName: layout.masterPartName,
          ...(includePlaceholders ? {} : { placeholders: [] }),
        };
      }),
      usedBy,
      themes: masters
        .filter((master) => master.themePartName !== null)
        .map((master) => ({ partName: master.themePartName!, masterPartName: master.partName })),
    };
  }

  /* ---------------------------------------------------------------- */
  /* A302 — 차트                                                        */
  /* ---------------------------------------------------------------- */

  private chartFrames(slideIndex: number): Array<{ shapeId: string; record: ShapeRecord; chartPartName: string; relId: string }> {
    const slide = this.slideAt(slideIndex);
    const xml = this.pkg.xml(slide.partName);
    const out: Array<{ shapeId: string; record: ShapeRecord; chartPartName: string; relId: string }> = [];
    for (const record of scanPptxShapes(xml, slide.partName)) {
      if (record.elementKind !== 'graphicFrame') continue;
      const raw = xml.slice(record.start, record.end);
      const relId = /<c:chart\b[^>]*\br:id="([^"]+)"/.exec(raw)?.[1];
      if (!relId) continue;
      const rel = this.pkg.relationshipsOf(slide.partName).find((candidate) => candidate.id === relId);
      const target = rel ? resolveTarget(slide.partName, rel) : null;
      if (!target || !target.startsWith('ppt/charts/') || !this.pkg.has(target)) continue;
      out.push({ shapeId: record.shapeId ?? '', record, chartPartName: target, relId });
    }
    return out;
  }

  private chartFrame(request: ChartTargetRequest): { slideIndex: number; shapeId: string; chartPartName: string } {
    const target = this.shapeTarget(request);
    const frames = this.chartFrames(target.slideIndex);
    const frame = frames.find((entry) => entry.shapeId === target.record.shapeId);
    if (!frame) {
      throw new PackageError('TARGET_NOT_FOUND', `shapeId=${target.record.shapeId ?? ''}는 차트가 아니다`, {
        partName: target.partName,
        details: { slideIndex: target.slideIndex, shapeId: target.record.shapeId ?? '' },
      });
    }
    return { slideIndex: target.slideIndex, shapeId: frame.shapeId, chartPartName: frame.chartPartName };
  }

  private chartEntry(slideIndex: number, frame: { shapeId: string; chartPartName: string }): ChartEntryView {
    const slide = this.slideAt(slideIndex);
    const view = readChart(this.pkg.xml(frame.chartPartName));
    const rel = view.externalDataRelId
      ? this.pkg.relationshipsOf(frame.chartPartName).find((candidate) => candidate.id === view.externalDataRelId)
      : undefined;
    const workbook = rel ? resolveTarget(frame.chartPartName, rel) : null;
    return {
      slideIndex,
      partName: slide.partName,
      shapeId: frame.shapeId,
      ref: objectRef('pptx', {
        partName: slide.partName,
        kind: 'chart',
        locator: { slideIndex, shapeId: frame.shapeId },
      }),
      chartPartName: frame.chartPartName,
      chartType: view.chartTypeName,
      title: view.title,
      hasLegend: view.hasLegend,
      externalDataRelId: view.externalDataRelId,
      embeddedWorkbookPart: workbook !== null && this.pkg.has(workbook) ? workbook : null,
      series: view.series,
    };
  }

  chartInspect(request: ChartInspectRequest = {}): ChartInspectValue {
    const slides = request.slideIndex !== undefined ? [this.slideAt(request.slideIndex)] : this.slides();
    const charts: ChartEntryView[] = [];
    for (const slide of slides) {
      for (const frame of this.chartFrames(slide.position)) {
        if (request.shapeId !== undefined && frame.shapeId !== request.shapeId) continue;
        charts.push(this.chartEntry(slide.position, frame));
      }
    }
    return { charts };
  }

  applyChartSetSeries(request: ChartSetSeriesRequest): ChartSetSeriesValue {
    const frame = this.chartFrame(request);
    const beforeXml = this.pkg.xml(frame.chartPartName);
    const result = setChartSeries(beforeXml, request.seriesIndex, {
      ...(request.name !== undefined ? { name: request.name } : {}),
      ...(request.categories !== undefined ? { categories: request.categories } : {}),
      ...(request.values !== undefined ? { values: request.values } : {}),
      ...(request.valueFormat !== undefined ? { valueFormat: request.valueFormat } : {}),
    });
    if (result.changed) {
      this.pkg.setXml(frame.chartPartName, result.xml);
      this.staleChartParts.add(frame.chartPartName);
    }
    const after = readChart(this.pkg.xml(frame.chartPartName)).series[request.seriesIndex] ?? null;
    return {
      slideIndex: frame.slideIndex,
      shapeId: frame.shapeId,
      chartPartName: frame.chartPartName,
      seriesIndex: request.seriesIndex,
      before: result.previous,
      after,
      embeddedWorkbookStale: result.changed,
    };
  }

  applyChartSetTitle(request: ChartSetTitleRequest): ChartSetTitleValue {
    const frame = this.chartFrame(request);
    const beforeXml = this.pkg.xml(frame.chartPartName);
    const result = setChartTitle(beforeXml, request.title);
    if (result.changed) this.pkg.setXml(frame.chartPartName, result.xml);
    return {
      slideIndex: frame.slideIndex,
      shapeId: frame.shapeId,
      chartPartName: frame.chartPartName,
      before: result.before,
      after: result.changed ? request.title : result.before,
    };
  }

  /* ---------------------------------------------------------------- */
  /* A304 — Cross-run 텍스트 · 템플릿                                  */
  /* ---------------------------------------------------------------- */

  applyCrossRunReplace(request: CrossRunReplaceRequest): CrossRunReplaceValue {
    const slides = request.slideIndex !== undefined ? [this.slideAt(request.slideIndex)] : this.slides();
    const replacements: CrossRunReplaceValue['replacements'] = [];
    const partsBefore = digestParts(this.pkg.parts);
    for (const slide of slides) {
      const xml = this.pkg.xml(slide.partName);
      const runs = scanPptxRuns(xml, slide.partName).filter(
        (run) => request.shapeId === undefined || run.shapeId === request.shapeId,
      );
      const result = replaceAcrossRuns(xml, runs, request.find, request.replace, {
        ...(request.caseSensitive !== undefined ? { caseSensitive: request.caseSensitive } : {}),
        ...(request.maxReplacements !== undefined ? { maxReplacements: request.maxReplacements } : {}),
      });
      if (result.xml !== xml) this.pkg.setXml(slide.partName, result.xml);
      for (const entry of result.replacements) {
        replacements.push({ ...entry, shapeId: entry.shapeId ?? '', slideIndex: slide.position });
      }
    }
    const diff = diffPartDigests(partsBefore, digestParts(this.pkg.parts));
    return {
      replacements,
      partsChanged: [...diff.added, ...diff.removed, ...diff.changed].sort(),
    };
  }

  templateInspect(request: TemplateInspectRequest = {}): TemplateInspectValue {
    const slides = request.slideIndex !== undefined ? [this.slideAt(request.slideIndex)] : this.slides();
    const byKey = new Map<string, { key: string; count: number; locations: Array<Record<string, unknown>> }>();
    const parts: string[] = [];
    for (const slide of slides) {
      parts.push(slide.partName);
      const runs = scanPptxRuns(this.pkg.xml(slide.partName), slide.partName);
      for (const token of scanTemplateTokens(runs, {
        ...(request.open !== undefined ? { open: request.open } : {}),
        ...(request.close !== undefined ? { close: request.close } : {}),
      })) {
        const entry = byKey.get(token.key) ?? { key: token.key, count: 0, locations: [] };
        entry.count += token.count;
        for (const location of token.locations) {
          entry.locations.push({ slideIndex: slide.position, ...location });
        }
        byKey.set(token.key, entry);
      }
    }
    return { tokens: [...byKey.values()].sort((a, b) => (a.key < b.key ? -1 : 1)), parts };
  }

  applyTemplateFill(request: TemplateFillRequest): TemplateFillValue {
    const slides = request.slideIndex !== undefined ? [this.slideAt(request.slideIndex)] : this.slides();
    const filled: TemplateFillValue['filled'] = [];
    const missing = new Set<string>();
    const found = new Set<string>();
    const partsBefore = digestParts(this.pkg.parts);
    for (const slide of slides) {
      const xml = this.pkg.xml(slide.partName);
      const runs = scanPptxRuns(xml, slide.partName);
      for (const token of scanTemplateTokens(runs, {
        ...(request.open !== undefined ? { open: request.open } : {}),
        ...(request.close !== undefined ? { close: request.close } : {}),
      })) found.add(token.key);
      const result = fillTemplate(xml, runs, request.values, {
        ...(request.open !== undefined ? { open: request.open } : {}),
        ...(request.close !== undefined ? { close: request.close } : {}),
        ...(request.missing !== undefined ? { missing: request.missing } : {}),
      });
      if (result.xml !== xml) this.pkg.setXml(slide.partName, result.xml);
      filled.push(...result.filled);
      for (const key of result.missing) missing.add(key);
    }
    const diff = diffPartDigests(partsBefore, digestParts(this.pkg.parts));
    return {
      filled,
      missing: [...missing].sort(),
      unused: Object.keys(request.values).filter((key) => !found.has(key)).sort(),
      partsChanged: [...diff.added, ...diff.removed, ...diff.changed].sort(),
    };
  }

  /* ---------------------------------------------------------------- */
  /* A305 — 배치                                                        */
  /* ---------------------------------------------------------------- */

  chartSetSeries(request: ChartSetSeriesRequest): ExecutionResult<ChartSetSeriesValue> {
    return this.run('pptx.chart.setSeries', request);
  }

  chartSetTitle(request: ChartSetTitleRequest): ExecutionResult<ChartSetTitleValue> {
    return this.run('pptx.chart.setTitle', request);
  }

  crossRunReplace(request: CrossRunReplaceRequest): ExecutionResult<CrossRunReplaceValue> {
    return this.run('pptx.text.replaceCrossRun', request);
  }

  templateFill(request: TemplateFillRequest): ExecutionResult<TemplateFillValue> {
    return this.run('pptx.template.fill', request);
  }

  batchExecute(request: BatchExecuteRequest): ExecutionResult<BatchResult<unknown>> {
    return this.run('pptx.batch.execute', request);
  }

  private batchKeys(entry: KernelBatchEntry, scope: 'object' | 'part'): string[] {
    const request = (entry.request ?? {}) as Record<string, unknown>;
    const slideIndex = typeof request['slideIndex'] === 'number' ? request['slideIndex'] : undefined;
    // WO-0006A A610 — 생성 연산은 **기존** 파트를 대상으로 하지 않는다.
    // `slide.add`/`duplicate`는 새 슬라이드 파트를 만들고 `presentation.xml`의 `sldIdLst`에
    // 덧붙이기만 한다(추가끼리는 순서가 바뀌어도 결과가 같다). 그래서 'part' 범위에서도
    // 충돌 키를 갖지 않는다 — 예전에는 같은 `presentation.xml`를 건드린다는 이유로 정상적인
    // 슬라이드 2장 추가가 BATCH_CONFLICT로 막혔다(B의 WO-0003B 보고).
    // 삭제·이동은 기존 인덱스 주소를 무효화하므로 그대로 파트 키를 갖는다.
    if (scope === 'part' && (entry.functionId === 'pptx.slide.add' || entry.functionId === 'pptx.slide.duplicate')) {
      return [];
    }
    let part: string | null = null;
    if (entry.functionId.startsWith('pptx.slide.')) part = PPTX_PRESENTATION_PART;
    else if (entry.functionId.startsWith('pptx.chart.')) {
      try {
        part = this.chartFrame(request as unknown as ChartTargetRequest).chartPartName;
      } catch {
        part = null;
      }
    } else if (entry.functionId.startsWith('pptx.notes.')) {
      part = slideIndex !== undefined ? this.slideAt(slideIndex).notesPartName : null;
    } else if (slideIndex !== undefined) {
      part = this.slideAt(slideIndex).partName;
    }
    const keys: string[] = [];
    if (scope === 'part') {
      if (part) keys.push(`part:${part}`);
      if (entry.functionId === 'pptx.template.fill' || entry.functionId === 'pptx.template.inspect') {
        for (const slide of this.slides()) keys.push(`part:${slide.partName}`);
      }
      return keys;
    }
    if (slideIndex !== undefined) {
      if (typeof request['shapeId'] === 'string') keys.push(`shape:${part ?? ''}:${request['shapeId']}`);
      if (typeof request['ref'] === 'string') keys.push(`ref:${request['ref']}`);
      keys.push(`slide:${slideIndex}`);
      if (typeof request['paragraphIndex'] === 'number' && typeof request['runIndex'] === 'number') {
        keys.push(`run:${part ?? ''}:${request['shapeId'] ?? '*'}:${request['paragraphIndex']}:${request['runIndex']}`);
      }
    }
    if (entry.functionId === 'pptx.template.fill') keys.push('template:pptx');
    return keys.length > 0 ? keys : [`op:${entry.operationId}`];
  }

  applyBatchExecute(request: BatchExecuteRequest): BatchResult<unknown> {
    const atomicity = request.atomicity ?? 'all-or-nothing';
    const conflictScope = request.conflictScope ?? 'object';
    const entries: KernelBatchEntry[] = request.operations.map((operation, index) => {
      const registered = this.operations.get(operation.functionId);
      if (!registered) {
        throw new PackageError('UNSUPPORTED_FEATURE', `${operation.functionId} 함수는 이 엔진 버전에 없다`, {
          details: { operationIndex: index },
        });
      }
      if (operation.functionId.startsWith('pptx.batch.') || operation.functionId.startsWith('pptx.transaction.')) {
        throw new PackageError('INVALID_REQUEST', `배치 안에 ${operation.functionId}를 넣을 수 없다`, {
          details: { operationIndex: index },
        });
      }
      return {
        operationId: operation.operationId,
        functionId: operation.functionId,
        operation: registered,
        request: operation.request,
        ...(operation.expectedRevision ? { expectedRevision: operation.expectedRevision } : {}),
      };
    });
    const batchId = request.batchId ?? `batch:${this.revision.revision.slice(-12)}:${entries.length}`;
    const outcome = executeKernelBatch(
      this.kernel,
      {
        batchId,
        atomicity,
        conflictScope,
        entries,
        keysOf: (entry) => this.batchKeys(entry, conflictScope),
      },
      {
        functionId: 'pptx.batch.execute',
        functionVersion: FUNCTION_VERSION,
        unsupported: () => this.unsupportedFeatures(),
        ...(this.pendingHistory ? { history: this.pendingHistory } : {}),
      },
    );
    return outcome.result;
  }

  /* ---------------------------------------------------------------- */
  /* A306 — 트랜잭션 · Undo/Redo                                        */
  /* ---------------------------------------------------------------- */

  transactionBegin(): TransactionStatus {
    return this.transactions.begin();
  }

  transactionApply(request: TransactionApplyRequest): TransactionApplyValue {
    const operation = this.operations.get(request.functionId);
    if (!operation) {
      throw new PackageError('UNSUPPORTED_FEATURE', `${request.functionId} 함수는 이 엔진 버전에 없다`);
    }
    if (request.functionId.startsWith('pptx.transaction.') || request.functionId.startsWith('pptx.batch.')) {
      throw new PackageError('INVALID_REQUEST', `트랜잭션 안에 ${request.functionId}를 넣을 수 없다`);
    }
    const operationId = request.operationId ?? `${request.functionId}#${Date.now()}`;
    const result = this.transactions.apply(request.transactionId, operationId, operation, request.request, {
      ...(request.expectedRevision ? { expectedRevision: request.expectedRevision } : {}),
    });
    if (!result.ok) {
      throw Object.assign(new Error(result.error.message), {
        code: result.error.code,
        recoverable: result.error.recoverable,
        ...(result.error.partName ? { partName: result.error.partName } : {}),
        ...(result.error.object ? { object: result.error.object } : {}),
        ...(result.error.details ? { details: result.error.details } : {}),
      });
    }
    return {
      transactionId: request.transactionId,
      operationId,
      functionId: request.functionId,
      result: result.value,
      changedParts: result.meta.changedParts,
      revision: result.meta.revisionAfter,
    };
  }

  transactionCommit(request: TransactionIdRequest): TransactionCommitResult {
    return this.transactions.commit(request.transactionId, this.pendingHistory);
  }

  transactionAbort(request: TransactionIdRequest): TransactionCommitResult {
    return this.transactions.abort(request.transactionId);
  }

  transactionStatus(request: { transactionId?: string } = {}): TransactionStatus | { transactions: TransactionStatus[] } {
    return request.transactionId !== undefined
      ? this.transactions.status(request.transactionId)
      : { transactions: this.transactions.list() };
  }

  undo(): UndoRedoResult {
    return this.kernel.undo();
  }

  redo(): UndoRedoResult {
    return this.kernel.redo();
  }

  historyState(): HistoryState {
    return this.kernel.historyState();
  }

  /** 리비전 계보와 선택 메타데이터(라벨·functionId·targetRef·operationCount). R1.1 additive. */
  historySteps(): HistoryStep[] {
    return this.kernel.historySteps();
  }

  /* ---------------------------------------------------------------- */
  /* A307 — 참조 수명주기                                               */
  /* ---------------------------------------------------------------- */

  private canonicalRef(resolved: ResolvedObjectReference): string | null {
    if (!resolved.found) return null;
    const parsed = parseObjectRef(resolved.ref);
    const locator: Record<string, string | number | boolean> = { ...(parsed?.locator ?? {}) };
    if (resolved.slideIndex !== null) locator['slideIndex'] = resolved.slideIndex;
    if (resolved.shapeId !== null) locator['shapeId'] = resolved.shapeId;
    return objectRef('pptx', {
      partName: resolved.partName,
      kind: resolved.kind as never,
      locator,
    });
  }

  referenceCheck(ref: string): ObjectReferenceCheck {
    return checkReference({
      ref,
      revision: this.revision.revision,
      resolve: (value) => this.resolveReference(value),
      objects: () => this.inspect().objects,
      canonicalRef: (resolved) => this.canonicalRef(resolved),
      ledger: this.references,
    });
  }

  referenceRefresh(ref: string): ObjectReferenceCheck & { changed: boolean } {
    const check = this.referenceCheck(ref);
    const next = check.canonicalRef ?? ref;
    return { ...check, ref: next, changed: next !== ref, outdated: next !== ref };
  }

  /* ---------------------------------------------------------------- */
  /* A308 — Capability Inventory                                        */
  /* ---------------------------------------------------------------- */

  capabilityInventory(): CapabilityInventoryValue {
    return {
      contractVersion: CONTRACT_VERSION,
      format: 'pptx',
      functions: PPTX_FUNCTIONS.map((entry) => ({
        functionId: entry.identity.functionId,
        displayName: entry.identity.displayName,
        preservation: entry.preservation,
      })),
      capability: {
        preservation: PPTX_CAPABILITY.preservation,
        creates: PPTX_CAPABILITY.creates,
        supports: PPTX_CAPABILITY.supports.map((entry) => entry.feature),
        preserves: PPTX_CAPABILITY.preserves.map((entry) => entry.feature),
      },
      unsupported: { policy: PPTX_UNSUPPORTED.policy, known: PPTX_UNSUPPORTED.known },
      transaction: true,
      batch: true,
      undoRedo: true,
      references: 'lifecycle',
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
      // A302 — 차트 시리즈도 주소를 갖는다(시리즈 편집·참조 수명주기).
      for (const frame of this.chartFrames(slide.position)) {
        const view = readChart(this.pkg.xml(frame.chartPartName));
        objects.push({
          object: {
            partName: slide.partName,
            kind: 'chart',
            locator: { slideIndex: slide.position, shapeId: frame.shapeId },
            ...(frame.shapeId ? { objectId: frame.shapeId } : {}),
          },
          ref: objectRef('pptx', {
            partName: slide.partName,
            kind: 'chart',
            locator: { slideIndex: slide.position, shapeId: frame.shapeId },
          }),
          attributes: {
            chartPartName: frame.chartPartName,
            chartType: view.chartTypeName,
            seriesCount: view.series.length,
          },
        });
        for (const series of view.series) {
          const locator = {
            slideIndex: slide.position,
            shapeId: frame.shapeId,
            seriesIndex: series.seriesIndex,
          };
          objects.push({
            object: { partName: slide.partName, kind: 'chartSeries', locator },
            ...(series.name !== null ? { text: series.name } : {}),
            ref: objectRef('pptx', { partName: slide.partName, kind: 'chartSeries', locator }),
            attributes: { chartPartName: frame.chartPartName, valueFormula: series.valueFormula },
          });
        }
      }
    }
    // A301 — 마스터·레이아웃·테마(문서 수준 객체).
    for (const master of this.masterParts()) {
      const index = this.masterParts().indexOf(master) + 1;
      objects.push({
        object: { partName: master, kind: 'master', locator: { masterIndex: index } },
        ref: objectRef('pptx', { partName: master, kind: 'master', locator: { masterIndex: index } }),
        attributes: { themePartName: this.themeOfMaster(master) },
      });
    }
    for (const layout of this.allLayouts()) {
      const view = readLayout(this.pkg.xml(layout.partName), layout.partName);
      objects.push({
        object: { partName: layout.partName, kind: 'layout', locator: { layoutIndex: layout.layoutIndex } },
        ref: objectRef('pptx', {
          partName: layout.partName,
          kind: 'layout',
          locator: { layoutIndex: layout.layoutIndex },
        }),
        attributes: {
          name: view.name,
          type: view.type,
          masterPartName: layout.masterPartName,
          placeholders: view.placeholders.length,
        },
      });
    }
    for (const master of this.masterParts()) {
      const theme = this.themeOfMaster(master);
      if (!theme) continue;
      objects.push({
        object: { partName: theme, kind: 'theme', locator: {} },
        ref: objectRef('pptx', { partName: theme, kind: 'theme', locator: {} }),
      });
    }
    this.references.rememberAll(objects);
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
      reports.push(unsupportedFeature('chart.part', { detail: '차트 파트는 대상 슬라이드의 관계로만 편집한다(다른 차트 파트 불변)' }));
    }
    for (const chartPart of this.staleChartParts) {
      reports.push(
        unsupportedFeature('chart.embeddedWorkbookSync', {
          partName: chartPart,
          action: 'ignored',
          detail: '시리즈 캐시만 갱신했다 — 임베디드 워크북 데이터는 원본 그대로다',
        }),
      );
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
    const previousHistory = this.pendingHistory;
    this.pendingHistory = command.history;
    try {
      return this.kernel.execute(operation as KernelOperation<unknown, Res>, command.request, {
        ...(command.expectedRevision ? { expectedRevision: command.expectedRevision } : {}),
        recordHistory: !NO_SELF_HISTORY.has(command.functionId),
        ...(command.history ? { history: command.history } : {}),
      });
    } finally {
      this.pendingHistory = previousHistory;
    }
  }

  private buildOperations(): Map<string, KernelOperation<unknown, unknown>> {
    const unsupported = () => this.unsupportedFeatures();
    const operation = <Req, Res>(
      functionId: string,
      inputSchema: KernelOperation<Req, Res>['inputSchema'],
      run: (request: Req) => Res,
      checkRequest?: KernelOperation<Req, Res>['checkRequest'],
      options: { readonly mutates?: boolean } = {},
    ): KernelOperation<Req, Res> => ({
      functionId,
      functionVersion: FUNCTION_VERSION,
      ...(options.mutates === false ? { mutates: false } : {}),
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
      operation('pptx.image.insert', IMAGE_INSERT_INPUT_SCHEMA, (request) =>
        this.applyInsertImage(
          request as {
            slideIndex: number;
            dataBase64: string;
            mimeType?: 'image/png' | 'image/jpeg';
            x?: number;
            y?: number;
            cx?: number;
            cy?: number;
            name?: string;
            description?: string;
          },
        ),
      ),
      operation('pptx.layout.inspect', LAYOUT_INSPECT_INPUT_SCHEMA, (request) =>
        this.layoutInspect(request as LayoutInspectRequest),
      ),
      operation('pptx.chart.inspect', CHART_INSPECT_INPUT_SCHEMA, (request) =>
        this.chartInspect(request as ChartInspectRequest),
      ),
      operation('pptx.chart.setSeries', CHART_SET_SERIES_INPUT_SCHEMA, (request) =>
        this.applyChartSetSeries(request as ChartSetSeriesRequest),
      ),
      operation('pptx.chart.setTitle', CHART_SET_TITLE_INPUT_SCHEMA, (request) =>
        this.applyChartSetTitle(request as ChartSetTitleRequest),
      ),
      operation('pptx.text.replaceCrossRun', CROSS_RUN_REPLACE_INPUT_SCHEMA, (request) =>
        this.applyCrossRunReplace(request as CrossRunReplaceRequest),
      ),
      operation('pptx.template.inspect', TEMPLATE_INSPECT_INPUT_SCHEMA, (request) =>
        this.templateInspect(request as TemplateInspectRequest),
      ),
      operation('pptx.template.fill', TEMPLATE_FILL_INPUT_SCHEMA, (request) =>
        this.applyTemplateFill(request as TemplateFillRequest),
      ),
      operation('pptx.batch.execute', BATCH_EXECUTE_INPUT_SCHEMA, (request) =>
        this.applyBatchExecute(request as BatchExecuteRequest),
      ),
      operation('pptx.transaction.begin', EMPTY_INPUT_SCHEMA, () => this.transactionBegin()),
      operation('pptx.transaction.apply', TRANSACTION_APPLY_INPUT_SCHEMA, (request) =>
        this.transactionApply(request as TransactionApplyRequest),
      ),
      operation('pptx.transaction.commit', TRANSACTION_ID_INPUT_SCHEMA, (request) =>
        this.transactionCommit(request as TransactionIdRequest),
      ),
      operation('pptx.transaction.abort', TRANSACTION_ID_INPUT_SCHEMA, (request) =>
        this.transactionAbort(request as TransactionIdRequest),
      ),
      operation('pptx.transaction.status', TRANSACTION_STATUS_INPUT_SCHEMA, (request) =>
        this.transactionStatus(request as { transactionId?: string }),
      ),
      operation('pptx.history.undo', EMPTY_INPUT_SCHEMA, () => this.undo()),
      operation('pptx.history.redo', EMPTY_INPUT_SCHEMA, () => this.redo()),
      operation('pptx.history.state', EMPTY_INPUT_SCHEMA, () => this.historyState()),
      operation('pptx.ref.check', REF_CHECK_INPUT_SCHEMA, (request) =>
        this.referenceCheck((request as { ref: string }).ref),
      ),
      operation('pptx.ref.refresh', REF_CHECK_INPUT_SCHEMA, (request) =>
        this.referenceRefresh((request as { ref: string }).ref),
      ),
      operation('pptx.capability.inventory', CAPABILITY_INVENTORY_INPUT_SCHEMA, () => this.capabilityInventory()),
      operation('pptx.text.edit', TEXT_EDIT_INPUT_SCHEMA, (request) => this.applyEditText(request as TextEditRequest)),
      operation('pptx.paragraph.insert', PARAGRAPH_INSERT_INPUT_SCHEMA, (request) =>
        this.applyInsertParagraph(request as ParagraphInsertRequest),
      ),
      operation('pptx.paragraph.split', PARAGRAPH_SPLIT_INPUT_SCHEMA, (request) =>
        this.applySplitParagraph(request as ParagraphSplitRequest),
      ),
      operation('pptx.paragraph.merge', PARAGRAPH_MERGE_INPUT_SCHEMA, (request) =>
        this.applyMergeParagraph(request as ParagraphMergeRequest),
      ),
      operation('pptx.shape.setZOrder', SHAPE_SET_ZORDER_INPUT_SCHEMA, (request) =>
        this.applySetShapeZOrder(request as SetZOrderRequest),
      ),
      operation('pptx.shape.duplicate', SHAPE_DUPLICATE_INPUT_SCHEMA, (request) =>
        this.applyDuplicateShape(request as DuplicateShapeRequest),
      ),
      operation(
        'pptx.render.inspect',
        RENDER_INSPECT_INPUT_SCHEMA,
        (request) => this.applyRenderInspect(request as PptxRenderInspectRequest),
        undefined,
        { mutates: false },
      ),
      operation(
        'pptx.shape.add',
        SHAPE_ADD_INPUT_SCHEMA,
        (request) => this.applyAddShape(request as AddShapeRequest),
        (request) => {
          const value = request as AddShapeRequest;
          return value.text !== undefined && value.paragraphs !== undefined
            ? { ok: false, violations: [{ path: '(root)', message: 'text와 paragraphs는 하나만 지정한다' }] }
            : { ok: true, violations: [] };
        },
      ),
      operation(
        'pptx.shape.setFill',
        SHAPE_SET_FILL_INPUT_SCHEMA,
        (request) => this.applySetShapeFill(request as SetShapeFillRequest),
        (request) => {
          const value = request as SetShapeFillRequest;
          if (value.fill?.kind === 'solid' && value.fill.color === undefined) {
            return { ok: false, violations: [{ path: 'fill.color', message: 'solid 채우기에는 color가 필요하다' }] };
          }
          return { ok: true, violations: [] };
        },
      ),
      operation(
        'pptx.shape.setLine',
        SHAPE_SET_LINE_INPUT_SCHEMA,
        (request) => this.applySetShapeLine(request as SetShapeLineRequest),
        (request) => {
          const line = (request as SetShapeLineRequest).line;
          const has = line && (line.color !== undefined || line.widthPt !== undefined || line.none !== undefined);
          return has
            ? { ok: true, violations: [] }
            : { ok: false, violations: [{ path: 'line', message: 'color·widthPt·none 중 하나가 필요하다' }] };
        },
      ),
      operation(
        'pptx.text.format',
        TEXT_FORMAT_INPUT_SCHEMA,
        (request) => this.applyFormatText(request as TextFormatRequest),
        (request) => {
          const value = request as TextFormatRequest;
          const has =
            value.align !== undefined ||
            value.fontSizePt !== undefined ||
            value.bold !== undefined ||
            value.italic !== undefined ||
            value.underline !== undefined ||
            value.color !== undefined ||
            value.fontFamily !== undefined;
          return has
            ? { ok: true, violations: [] }
            : { ok: false, violations: [{ path: '(root)', message: '바꿀 서식 필드가 하나 필요하다' }] };
        },
      ),
    ];
    // A504 — 카탈로그가 선언한 입력 스키마 id를 등록된 연산에 붙인다. 스키마 객체는
    // 실행 검증에 쓰는 그 객체이므로, export와 실행이 구조적으로 갈라질 수 없다.
    const schemaIds = new Map(PPTX_FUNCTIONS.map((entry) => [entry.identity.functionId, entry.inputSchemaId]));
    for (const entry of operations) {
      const schemaId = schemaIds.get(entry.functionId);
      if (schemaId === undefined) throw new Error(`카탈로그에 없는 연산: ${entry.functionId}`);
      entry.schemaId = schemaId;
    }
    return new Map(operations.map((entry) => [entry.functionId, entry]));
  }

  /**
   * 함수 인벤토리 (A502) — 이 엔진이 받아들이는 함수와 **실제 입력 스키마**.
   * CLI `functions`·MCP `tools/list`·manifest 검증이 같은 값을 본다.
   */
  functionInventory(): FunctionInventoryEntry[] {
    return [...this.operations.values()]
      .map((entry) => ({
        functionId: entry.functionId,
        schemaId: entry.schemaId ?? '',
        inputSchema: entry.inputSchema ?? {},
      }))
      .sort((a, b) => (a.functionId < b.functionId ? -1 : a.functionId > b.functionId ? 1 : 0));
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
