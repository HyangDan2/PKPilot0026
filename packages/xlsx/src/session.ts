/**
 * `XlsxDocument` — XLSX 계약 세션 (R1.0 CC-08 → R1.1 Contract v1.1.0 B 구현).
 *
 * R1.1에서 XLSX 세션은 공용 `DocumentKernel` + `TransactionManager` + `executeKernelBatch` 위로
 * 올라간다(PPTX·DOCX와 같은 스키마 검증·낙관적 잠금·실패 시 스냅샷 복원·`changedParts` 다이제스트
 * diff·콘텐츠 주소 리비전·Undo 깊이 100을 **같은 코드**로 강제).
 *
 * 쓰기 경로는 R1.0의 모델 전체 재작성(`writeXlsxParts`)을 쓰지 않는다. B가 R1.0에서 만든 패키지
 * 외과 경로(`buildWorkbookPackageParts` = `exportWorkbookPackage` 핵심 + `patchWorksheetXml` +
 * `StylesPatcher`)를 커널 실행 안에서 그대로 쓴다:
 *  - 바뀐 시트만 다시 쓰고 비대상 시트 파트는 바이트 보존.
 *  - `xl/sharedStrings.xml`은 재번호하지 않는다 — 다시 쓴 시트는 `inlineStr`로 기록(다른 시트 `t="s"`
 *    인덱스 불변). R1.0 세션 경로의 sharedStrings 밀림 결함 제거.
 *  - `xl/styles.xml`은 `StylesPatcher`로 append-only(새 서식만 뒤에 추가, 기존 `s="N"` 불변).
 *  - 수식 시트 재작성·시트 구조 변경 시 `xl/calcChain.xml` 제거 + `<calcPr fullCalcOnLoad="1">`
 *    + `meta.unsupported {feature:'calcChain'}` 보고.
 *  - 표(table) 머리글 행 셀이 바뀌면 `xl/tables/tableN.xml`의 `tableColumn@name`을 새 머리글로
 *    동기화(빈 값·중복은 `ColumnN` 결정 보정)하고 표 파트를 `changedParts`에 포함.
 *  - `xlsx.sheet.add`(index 삽입)·`rename`·`remove`는 `definedNames@localSheetId` 재매핑/제거,
 *    `workbookView@activeTab/@firstSheet` 보정, 참조/고아 파트/외부 링크 보고를 수행(D-6/L-1).
 */
import {
  CONTRACT_VERSION,
  DEFAULT_EXECUTION_LIMITS,
  type BatchResult,
  type Capability,
  type CellRef,
  type CellValue as OfficeCellValue,
  type DocumentIdentity,
  type DocumentInventory,
  type DocumentOpenOptions,
  type DocumentRevision,
  type DocumentSession,
  type ExecutionContext,
  type ExecutionLimits,
  type ExecutionMeta,
  type ExecutionResult,
  type HistoryOptions,
  type HistoryState,
  type HistoryStep,
  type ObjectSummary,
  type OfficeCommand,
  type OfficeEngine,
  type PartInventoryEntry,
  type RangeView,
  type RasterMediaPartView,
  type TransactionCommitResult,
  type TransactionStatus,
  type UndoRedoResult,
  type UnsupportedFeatureReport,
  type UnsupportedHandling,
  type XlsxEngineSurface,
} from '@pkpilot0026/contracts';
import {
  DocumentKernel,
  TransactionManager,
  digestParts,
  executeKernelBatch,
  failResult,
  identityFor,
  metaFor,
  okResult,
  operationError,
  unsupportedFeature,
  type KernelBatchEntry,
  type KernelOperation,
} from '@pkpilot0026/core';
import { OoxmlPackage, PackageError, PackagePartStore, readRasterMediaPart } from '@pkpilot0026/opc';

import { normalizeFormula, isFormula } from './model.js';
import type { CellScalar, CellValue as ModelCellValue, Sheet, Workbook } from './model.js';
import { cellAddress, parseCellAddress } from './address.js';
import { strFromU8, strToU8 } from 'fflate';

import { readXlsxSync } from './browser/reader.js';
import {
  addSheetAt,
  removeSheet as removeModelSheet,
  renameSheet as renameModelSheet,
  setCellValue as setModelCellValue,
  validateSheetName,
} from './browser/edit.js';
import {
  RangeInputError,
  clearRangeValues,
  mergeRange,
  mergesIntersecting,
  parseRange,
  rangeAddress,
  styleRangeValues,
  unmergeRange,
  writeRangeValues,
  type CellStylePatch,
  type RangeClearMode,
} from './browser/range.js';
import {
  addSheetToPackage,
  buildWorkbookPackageParts,
  deleteSheetFromPackage,
  renameSheetInPackage,
  replacePartInPackage,
  workbookPackageFromParts,
  withBaseFingerprints,
  type WorkbookPackage,
  type WorkbookPackageBuildOptions,
} from './browser/package.js';
import { syncSheetTableHeaders, type ChangedRange } from './browser/table-patch.js';
import { scanSheetReferences, sheetReferenceDetail } from './browser/reference-scan.js';
import { rewriteSheetReferences, SheetReferenceRewriteError, type RewrittenReport } from './browser/reference-rewrite.js';
import { compactStyles, StylesCompactError, type StylesCompactValue } from './browser/styles-compact.js';
import {
  shiftWorkbookStructure,
  StructureShiftError,
  type ShiftAxis,
  type ShiftOp,
} from './browser/structure-shift.js';
import { planStructureShiftXml, type StructureShiftSpec } from './browser/structure-shift-xml.js';
import { readSheetDrawings } from './browser/sheet-drawings.js';
import {
  insertXlsxImage,
  replaceXlsxImage,
  type XlsxImageInsertRequest,
  type XlsxImageInsertValue,
  type XlsxImageReplaceRequest,
  type XlsxImageReplaceValue,
} from './browser/image-edit.js';
import {
  summarizeSheetNative,
  type NativeSheetSummary,
  type NativeSheetSummaryOptions,
} from './browser/summary.js';
import type { SheetDrawingAnchorView } from '@pkpilot0026/contracts';
import {
  XLSX_FUNCTIONS,
  XLSX_FUNCTION_IDS,
  LIST_SHEETS_INPUT_SCHEMA,
  READ_RANGE_INPUT_SCHEMA,
  SET_CELL_INPUT_SCHEMA,
  RANGE_SET_INPUT_SCHEMA,
  RANGE_CLEAR_INPUT_SCHEMA,
  RANGE_STYLE_INPUT_SCHEMA,
  RANGE_MERGE_INPUT_SCHEMA,
  RANGE_UNMERGE_INPUT_SCHEMA,
  SHEET_ADD_INPUT_SCHEMA,
  SHEET_RENAME_INPUT_SCHEMA,
  SHEET_REMOVE_INPUT_SCHEMA,
  HISTORY_UNDO_INPUT_SCHEMA,
  HISTORY_REDO_INPUT_SCHEMA,
  EMPTY_INPUT_SCHEMA,
  TRANSACTION_BEGIN_INPUT_SCHEMA,
  TRANSACTION_APPLY_INPUT_SCHEMA,
  TRANSACTION_COMMIT_INPUT_SCHEMA,
  TRANSACTION_ABORT_INPUT_SCHEMA,
  TRANSACTION_STATUS_INPUT_SCHEMA,
  BATCH_EXECUTE_INPUT_SCHEMA,
  STYLES_COMPACT_INPUT_SCHEMA,
  ROWS_INSERT_INPUT_SCHEMA,
  ROWS_DELETE_INPUT_SCHEMA,
  COLS_INSERT_INPUT_SCHEMA,
  COLS_DELETE_INPUT_SCHEMA,
  IMAGE_REPLACE_INPUT_SCHEMA,
  IMAGE_INSERT_INPUT_SCHEMA,
} from './schemas.js';
import {
  XlsxModelCache,
  markXlsxKernelSaved,
  xlsxExecuteOptions,
  type XlsxKernelWithR11,
} from './kernel-adapter.js';

export { XLSX_FUNCTION_IDS };
export type XlsxFunctionId = string;

const FUNCTION_VERSION = '1.0.0';
const SHEET_PART_PATTERN = /^xl\/worksheets\/sheet\d+\.xml$/;
const MAX_RANGE_CELLS = 100_000;
const MAX_RANGE_PAYLOAD_BYTES = 1024 * 1024;

/** 엔진 수준 Capability — 워크벤치가 기능 안내·비활성화에 쓴다. */
export const XLSX_CAPABILITY: Capability = {
  documentFormats: ['xlsx'],
  supports: [
    { feature: 'cell.value', status: 'supported', note: '값·수식·불리언·빈 셀' },
    { feature: 'cell.formula', status: 'supported', note: '수식 텍스트와 캐시 결과(계산은 부분집합)' },
    { feature: 'cell.style', status: 'supported', note: '표시 형식·글꼴(굵게/기울임/밑줄/색/글꼴명/크기)·채움·정렬·기본 테두리(append-only StylesPatcher)' },
    { feature: 'sheet.structure', status: 'supported', note: '시트 추가·이름 변경·삭제, 병합·틀 고정·열 너비·탭 색' },
    { feature: 'range.edit', status: 'supported', note: '범위 값·지우기·서식·병합(병합 슬레이브 skip)' },
    { feature: 'table.header', status: 'supported', note: '표 머리글 셀 변경 시 tableColumn@name 동기화' },
    { feature: 'sheet.referenceRewrite', status: 'supported', note: 'R1.2 — 시트 이름 변경 시 수식·definedName·차트·하이퍼링크 내부 참조 재작성(범위 밖은 preserve-and-report)' },
    { feature: 'styles.compact', status: 'supported', note: 'R1.2 — 미사용 cellXfs 정리 + 전 시트 s 인덱스 재매핑' },
    { feature: 'structure.rowColShift', status: 'supported', note: 'R1.3 — 행·열 삽입/삭제, 셀·수식 참조(같은/다른 시트)·병합·열 너비 정합. 표·조건부 서식 등 보존 블록이 있으면 명시 거부' },
  ],
  preserves: [
    { feature: 'theme.master', status: 'preserved-untouched' },
    { feature: 'chart.part', status: 'preserved-untouched' },
    { feature: 'chart.embeddedWorkbook', status: 'preserved-untouched' },
    { feature: 'media.image', status: 'preserved-untouched' },
    { feature: 'customXml.item', status: 'preserved-untouched' },
    { feature: 'macro.vbaProject', status: 'preserved-untouched', note: '실행하지 않고 식별만 한다' },
    { feature: 'conditionalFormatting', status: 'preserved-untouched', note: '시트 파트 외과 패치로 보존' },
    { feature: 'dataValidation', status: 'preserved-untouched', note: '시트 파트 외과 패치로 보존' },
  ],
  // 바뀐 시트 파트는 외과 패치로만 다시 쓰고, 그 밖의 파트는 바이트 동일이다.
  preservation: 'part-preserving',
  idempotent: true,
  requiresFullParse: true,
  creates: false,
};

export const XLSX_UNSUPPORTED: UnsupportedHandling = {
  policy: 'preserve-and-report',
  known: [
    'chart.seriesData',
    'chart.part',
    'media.image',
    'notes.text',
    'pivotTable',
    'macro.vbaProject',
    'customXml.item',
    'conditionalFormatting',
    'dataValidation',
    'autofilter.definition',
    'definedName.formula',
    'notes.edit',
    'calcChain',
    'externalLink',
    'sheet.formulaReference',
    'sheet.orphanedParts',
    'table.headerCell',
  ],
  reportIn: 'meta.unsupported',
};

export interface XlsxOpenOptions extends DocumentOpenOptions {
  readonly limits?: ExecutionLimits;
}

interface SheetPart {
  readonly name: string;
  readonly partName: string;
}

/** OOXML로 표현할 수 없는 값(오류 값 등) — `UNSUPPORTED_VALUE`. */
class UnsupportedValueError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'UnsupportedValueError';
  }
}

/** 요청 모양이 계약과 다른 값 — `INVALID_REQUEST`. */
class InvalidValueError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'InvalidValueError';
  }
}

/* ── 계약 CellValue ↔ 모델 값 ─────────────────────────────────────── */

function toOfficeValue(value: ModelCellValue): OfficeCellValue {
  if (isFormula(value)) {
    return {
      kind: 'formula',
      formula: value.formula,
      ...(value.result === undefined || value.result === null
        ? {}
        : { result: toOfficeScalar(value.result) }),
    };
  }
  if (value === null) return { kind: 'empty' };
  return toOfficeScalar(value);
}

function toOfficeScalar(value: CellScalar): OfficeCellValue {
  if (value === null) return { kind: 'empty' };
  if (typeof value === 'string') return { kind: 'string', value };
  if (typeof value === 'number') return { kind: 'number', value };
  return { kind: 'boolean', value };
}

function fromOfficeValue(value: OfficeCellValue): ModelCellValue {
  if (typeof value !== 'object' || value === null || typeof value.kind !== 'string') {
    throw new InvalidValueError('value는 kind를 가진 CellValue여야 합니다.');
  }
  switch (value.kind) {
    case 'empty':
      return null;
    case 'string':
      if (typeof value.value !== 'string') throw new InvalidValueError('string 값에는 문자열 value가 필요합니다.');
      return value.value;
    case 'number':
      if (typeof value.value !== 'number') throw new InvalidValueError('number 값에는 숫자 value가 필요합니다.');
      if (!Number.isFinite(value.value)) throw new UnsupportedValueError('유한한 숫자만 쓸 수 있습니다.');
      return value.value;
    case 'boolean':
      if (typeof value.value !== 'boolean') throw new InvalidValueError('boolean 값에는 논리 value가 필요합니다.');
      return value.value;
    case 'formula': {
      if (typeof value.formula !== 'string') {
        throw new InvalidValueError('formula 값에는 formula 문자열이 필요합니다.');
      }
      // 선행 `=` 접두사 허용·정규화(SpreadsheetML `<f>`에는 `=`가 없다). 빈 수식은 INVALID_REQUEST.
      const formula = normalizeFormula(value.formula);
      if (formula === '') throw new InvalidValueError('수식이 비어 있습니다.');
      const rawResult: unknown = value.result;
      if (rawResult === undefined) return { formula };
      // 계약 타입 `CellValue`(`formula.result?: CellValue`) — 결과는 태그드 CellValue다(원시 스칼라 아님).
      if (typeof rawResult !== 'object' || rawResult === null || typeof (rawResult as OfficeCellValue).kind !== 'string') {
        throw new InvalidValueError('수식 결과(result)는 태그드 CellValue여야 합니다.');
      }
      const tagged = rawResult as OfficeCellValue;
      if (tagged.kind === 'empty') return { formula };
      return { formula, result: scalarFromOffice(tagged) };
    }
    case 'error':
      throw new UnsupportedValueError('오류 값을 셀에 쓸 수 없다(수식 결과로만 존재).');
    default:
      throw new InvalidValueError(`알 수 없는 CellValue kind: ${String((value as { kind: unknown }).kind)}`);
  }
}

function scalarFromOffice(value: OfficeCellValue): CellScalar {
  switch (value.kind) {
    case 'empty':
      return null;
    case 'string':
      return value.value;
    case 'number':
      return value.value;
    case 'boolean':
      return value.value;
    case 'formula':
      return value.result === undefined ? null : scalarFromOffice(value.result);
    case 'error':
      return value.value;
  }
}

/** 시트 이름의 XML 엔티티를 되돌린다. */
function decodeXmlText(input: string): string {
  return input
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function sheetPartsOf(pkg: OoxmlPackage, mainPart: string): SheetPart[] {
  const xml = pkg.xml(mainPart);
  const rels = pkg.relationshipsOf(mainPart);
  const byId = new Map(rels.map((rel) => [rel.id, rel]));
  const out: SheetPart[] = [];
  for (const match of xml.matchAll(/<sheet\b[^>]*>/g)) {
    const tag = match[0];
    const name = /name="([^"]*)"/.exec(tag)?.[1];
    const relId = /r:id="([^"]*)"/.exec(tag)?.[1];
    if (name === undefined || relId === undefined) continue;
    const rel = byId.get(relId);
    if (rel === undefined) continue;
    const target = rel.target.startsWith('/')
      ? rel.target.slice(1)
      : rel.target.replace(/^\.\//, '').replace(/^worksheet(s)?\//, 'xl/worksheets/');
    const partName = rel.target.startsWith('/') ? rel.target.slice(1) : `xl/${rel.target}`.replace(/\/\.\//g, '/');
    out.push({ name: decodeXmlText(name), partName: pkg.has(target) ? target : partName });
  }
  return out;
}

/** 미지원 기능 탐지 — 실물 문서에 있으면 성공 응답에도 보고한다. */
function detectUnsupported(pkg: OoxmlPackage): UnsupportedFeatureReport[] {
  const reports: UnsupportedFeatureReport[] = [];
  const parts = [...pkg.parts.keys()];
  const add = (feature: string, matches: string[], action: UnsupportedFeatureReport['action'], detail?: string): void => {
    if (matches.length === 0) return;
    reports.push(
      unsupportedFeature(feature, {
        partName: matches[0] ?? '',
        action,
        ...(detail === undefined ? {} : { detail }),
      }),
    );
  };

  add('chart.part', parts.filter((name) => name.startsWith('xl/charts/')), 'preserved');
  add('media.image', parts.filter((name) => name.startsWith('xl/media/')), 'preserved');
  add('notes.text', parts.filter((name) => /^xl\/(threadedC|c)omments/.test(name)), 'preserved');
  add('pivotTable', parts.filter((name) => name.startsWith('xl/pivot')), 'preserved');
  add('macro.vbaProject', parts.filter((name) => name.endsWith('vbaProject.bin')), 'preserved');
  add('customXml.item', parts.filter((name) => name.startsWith('customXml/')), 'preserved');

  let conditional = 0;
  let validation = 0;
  for (const name of parts) {
    if (!SHEET_PART_PATTERN.test(name)) continue;
    const xml = pkg.xml(name);
    if (/<conditionalFormatting\b/.test(xml)) conditional += 1;
    if (/<dataValidations?\b/.test(xml)) validation += 1;
  }
  if (conditional > 0) {
    reports.push(
      unsupportedFeature('conditionalFormatting', {
        action: 'preserved',
        detail: `시트 파트 ${conditional}개에 존재 — 시트 파트 외과 패치로 원본 블록이 보존된다`,
      }),
    );
  }
  if (validation > 0) {
    reports.push(
      unsupportedFeature('dataValidation', {
        action: 'preserved',
        detail: `시트 파트 ${validation}개에 존재 — 시트 파트 외과 패치로 원본 블록이 보존된다`,
      }),
    );
  }
  return reports;
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a === b) return true;
  if (a.length !== b.length) return false;
  for (let index = 0; index < a.length; index += 1) if (a[index] !== b[index]) return false;
  return true;
}

function columnLetter(index: number): string {
  let n = index;
  let label = '';
  do {
    label = String.fromCharCode(65 + (n % 26)) + label;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return label;
}

/* ── 요청 타입 ─────────────────────────────────────────────────────── */

interface CellSetRequest {
  sheet: string;
  address: string;
  value: OfficeCellValue;
}

interface RangeSetRequest {
  sheet: string;
  range: string;
  values: OfficeCellValue[][];
}

interface RangeClearRequest {
  sheet: string;
  range: string;
  what?: RangeClearMode;
}

interface RangeStyleRequest {
  sheet: string;
  range: string;
  style: CellStylePatch;
}

interface RangeMergeRequest {
  sheet: string;
  range: string;
}

interface SheetAddRequest {
  name?: string;
  index?: number;
}

interface SheetRenameRequest {
  sheet: string;
  name: string;
}

interface SheetRemoveRequest {
  sheet: string;
}

interface TransactionApplyRequest {
  transactionId: string;
  operationId?: string;
  functionId: string;
  request: unknown;
  expectedRevision?: string;
}

interface BatchExecuteRequest {
  batchId?: string;
  atomicity?: 'all-or-nothing' | 'best-effort';
  conflictScope?: 'object' | 'part';
  operations: Array<{
    operationId: string;
    functionId: string;
    request: unknown;
    expectedRevision?: string;
  }>;
}

interface TransactionApplyValue {
  transactionId: string;
  operationId: string;
  functionId: string;
  result: unknown;
  changedParts: string[];
  revision: string;
}

/* ── 세션 ──────────────────────────────────────────────────────────── */

/**
 * XLSX 세션. 공용 커널(`DocumentKernel`) 위에서 모델 편집 → 패키지 외과 패치 → 파트 반영을
 * 한 실행 단위로 처리한다.
 */
export class XlsxDocument implements DocumentSession, XlsxEngineSurface {
  readonly format = 'xlsx' as const;
  readonly identity: DocumentIdentity;

  readonly #pkg: OoxmlPackage;
  readonly #store: PackagePartStore;
  readonly #kernel: DocumentKernel;
  readonly #transactions: TransactionManager;
  readonly #operations: Map<string, KernelOperation<unknown, unknown>>;
  readonly #model: XlsxModelCache;
  readonly #limits: ExecutionLimits;
  readonly #mainPart: string;
  /** 이번 실행에서만 유효한 미지원 보고(calcChain 제거·시트 참조·고아 파트 등). */
  #transientUnsupported: UnsupportedFeatureReport[] = [];
  /** 이번 `execute()` 명령의 히스토리 힌트 — 트랜잭션 커밋·배치 커밋 메타가 읽는다(PPTX·DOCX와 동일). */
  #pendingHistory: HistoryOptions | undefined;

  private constructor(
    pkg: OoxmlPackage,
    bytes: Uint8Array,
    identity: DocumentIdentity,
    limits: ExecutionLimits,
    mainPart: string,
    workbook: Workbook,
  ) {
    this.#pkg = pkg;
    this.#store = new PackagePartStore(pkg);
    this.#limits = limits;
    this.#mainPart = mainPart;
    this.#model = new XlsxModelCache(workbook);
    this.#kernel = new DocumentKernel({
      format: 'xlsx',
      backend: {
        parts: pkg.parts,
        save: () => pkg.save(),
        validate: () => this.#store.validate(),
        afterRestore: () => {
          // D-6 — ZIP 재압축 없이 파트 맵에서 바로 재파싱한다. 실패는 stale 플래그로만 남긴다.
          this.#model.restoreFromParts(this.#pkg.parts, this.#mainPart, () => this.#pkg.reindex());
        },
      },
      bytes,
      identity,
      limits,
      unsupported: () => this.#unsupported(),
    });
    this.identity = this.#kernel.identity;
    this.#transactions = new TransactionManager(this.#kernel);
    this.#operations = this.buildOperations();
  }

  /** 실제 `.xlsx` 바이트를 연다. XLSX가 아니면 `PackageError(INVALID_PACKAGE)`. */
  static open(bytes: Uint8Array, options: XlsxOpenOptions = {}): XlsxDocument {
    const limits = options.limits ?? DEFAULT_EXECUTION_LIMITS;
    if (bytes.length === 0) throw new PackageError('INVALID_PACKAGE', '빈 입력이다');
    const pkg = OoxmlPackage.open(bytes, { limits, validate: options.validatePackage ?? false });
    const mainPart = pkg.mainDocumentPart() ?? 'xl/workbook.xml';
    if (!pkg.has(mainPart)) {
      throw new PackageError('INVALID_PACKAGE', `${mainPart}가 없다 — XLSX가 아니다`, { partName: mainPart });
    }
    if (options.validatePackage ?? true) {
      const validation = pkg.validate();
      if (!validation.ok) {
        throw new PackageError('INVALID_PACKAGE', validation.errors.join('; '), {
          details: { errors: validation.errors },
        });
      }
    }
    const workbook = readXlsxSync(bytes);
    const identity = identityFor('xlsx', bytes, {
      ...(options.documentId === undefined ? {} : { documentId: options.documentId }),
      ...(options.source === undefined ? {} : { source: options.source }),
    });
    return new XlsxDocument(pkg, bytes, identity, limits, mainPart, workbook);
  }

  get revision(): DocumentRevision {
    return this.#kernel.revision;
  }

  /** 현재 모델(불변) — 워크벤치가 화면을 그릴 때 쓴다. */
  model(): Workbook {
    return this.#model.current;
  }

  /** 단일 패스 네이티브 시트 요약 — 캐시된 모델에서 즉시 계산한다. 시트가 없으면 `null`. */
  summarizeSheet(sheetName: string, options?: NativeSheetSummaryOptions): NativeSheetSummary | null {
    const sheet = this.#model.current.sheets.find((entry) => entry.name === sheetName);
    if (sheet === undefined) return null;
    return summarizeSheetNative(sheet, options);
  }

  /** 현재 리비전의 바이트. */
  bytes(): Uint8Array {
    return this.#kernel.bytes;
  }

  context(): ExecutionContext {
    return {
      document: this.identity,
      revision: this.#kernel.revision,
      parts: this.#store,
      limits: this.#limits,
      format: 'xlsx',
    };
  }

  /* ── 조회 ──────────────────────────────────────────────────────── */

  inspect(): DocumentInventory {
    const validation = this.#store.validate();
    const workbook = this.#model.current;
    const currentSheetParts = this.#sheetPartsNow();
    const objects: ObjectSummary[] = workbook.sheets.map((sheet, index) => {
      const rows = sheet.rows.length;
      const columns = sheet.rows.reduce((max, row) => Math.max(max, row.length), 0);
      const formulas = sheet.rows.reduce(
        (count, row) => count + row.filter((cell) => isFormula(cell.value)).length,
        0,
      );
      const partName = currentSheetParts[index]?.partName ?? `xl/worksheets/sheet${index + 1}.xml`;
      return {
        object: { partName, kind: 'sheet', locator: { sheet: sheet.name, index } },
        text: `${rows}행 × ${columns}열 · 수식 ${formulas}`,
      };
    });
    return {
      identity: this.identity,
      revision: this.#kernel.revision,
      format: 'xlsx',
      parts: this.partsInventory(),
      objects,
      validation: {
        ok: validation.ok,
        errors: validation.errors,
        stats: validation.stats,
      },
      unsupported: detectUnsupported(this.#pkg),
    };
  }

  partsInventory(): PartInventoryEntry[] {
    return this.#pkg.manifest();
  }

  async preservedParts(_ctx: ExecutionContext): Promise<string[]> {
    return this.#store.diffSinceOpen().unchanged;
  }

  async readUsedRange(ctx: ExecutionContext, sheetName: string): Promise<ExecutionResult<RangeView>> {
    if (this.#model.stale) return this.#staleResult<RangeView>('xlsx.sheet.read');
    if (ctx.signal?.aborted === true) {
      return failResult(
        operationError('INTERNAL', '작업이 취소되었습니다(CancellationSignal).', { recoverable: true }),
        this.#failureMeta('xlsx.sheet.read'),
      );
    }
    if (ctx.document.documentId !== this.identity.documentId) {
      return failResult(
        operationError('INVALID_REQUEST', '다른 문서의 문맥으로 호출됐다'),
        this.#failureMeta('xlsx.sheet.read'),
      );
    }
    return this.#run<{ sheet: string }, RangeView>('xlsx.sheet.read', { sheet: sheetName });
  }

  /* ── 편집 헬퍼 (XlsxEngineSurface) ──────────────────────────────── */

  async setCellValue(
    ctx: ExecutionContext,
    ref: CellRef,
    value: OfficeCellValue,
  ): Promise<ExecutionResult<CellRef>> {
    if (this.#model.stale) return this.#staleResult<CellRef>('xlsx.cell.set');
    if (ctx.signal?.aborted === true) {
      return failResult(
        operationError('INTERNAL', '작업이 취소되었습니다(CancellationSignal).', { recoverable: true }),
        this.#failureMeta('xlsx.cell.set'),
      );
    }
    if (ctx.document.documentId !== this.identity.documentId) {
      return failResult(
        operationError('INVALID_REQUEST', '다른 문서의 문맥으로 호출됐다'),
        this.#failureMeta('xlsx.cell.set'),
      );
    }
    return this.#run<CellSetRequest, CellRef>('xlsx.cell.set', {
      sheet: ref.sheet,
      address: ref.address,
      value,
    });
  }

  /* ── 계약 명령 디스패치 ─────────────────────────────────────────── */

  async execute<Res = unknown>(command: OfficeCommand): Promise<ExecutionResult<Res>> {
    if (this.#model.stale) return this.#staleResult<Res>(command.functionId);
    const operation = this.#operations.get(command.functionId);
    if (!operation) {
      return failResult<Res>(
        operationError('UNSUPPORTED_FEATURE', `${command.functionId} 함수는 이 엔진 버전에 없다`),
        this.#failureMeta(command.functionId),
      );
    }
    this.#transientUnsupported = [];
    const options = xlsxExecuteOptions({
      functionId: command.functionId,
      ...(command.expectedRevision === undefined ? {} : { expectedRevision: command.expectedRevision }),
      ...(command.history === undefined ? {} : { history: command.history }),
    });
    const previousHistory = this.#pendingHistory;
    this.#pendingHistory = command.history;
    try {
      return this.#kernel.execute<unknown, Res>(operation as KernelOperation<unknown, Res>, command.request, options);
    } finally {
      this.#pendingHistory = previousHistory;
    }
  }

  #run<Req, Res>(functionId: string, request: Req): ExecutionResult<Res> {
    if (this.#model.stale) return this.#staleResult<Res>(functionId);
    const operation = this.#operations.get(functionId);
    if (!operation) {
      return failResult<Res>(
        operationError('UNSUPPORTED_FEATURE', `${functionId} 함수는 이 엔진 버전에 없다`),
        this.#failureMeta(functionId),
      );
    }
    this.#transientUnsupported = [];
    return this.#kernel.execute<Req, Res>(
      operation as KernelOperation<Req, Res>,
      request,
      xlsxExecuteOptions({ functionId }),
    );
  }

  /* ── 내보내기·검증 ─────────────────────────────────────────────── */

  /** 변경이 없으면 **입력 바이트를 그대로** 돌려준다(No-op 보존). */
  async export(): Promise<Uint8Array> {
    return this.#kernel.exportBytes();
  }

  /** 동기 내보내기 — 테스트·CLI 편의. 규칙은 `export()`와 같다. */
  save(): Uint8Array {
    return this.#kernel.exportBytes();
  }

  /**
   * D-7 저장 경계(선택 메서드 — 계약 `DocumentSession` 필수 멤버가 아니다).
   * Workbench가 저장 성공 뒤 호출하면 열린 병합 체인(`mergeKey`)을 닫는다(커널 `markSaved`).
   */
  markSaved(revision?: string): boolean {
    return markXlsxKernelSaved(this.#kernel as XlsxKernelWithR11, revision);
  }

  /** 커널 히스토리 상태 — `xlsx.history.state`와 같은 값(세션 편의 메서드, PPTX·DOCX와 동일). */
  historyState(): HistoryState {
    return this.#kernel.historyState();
  }

  /** 열었을 때부터 지금까지의 리비전 계보(선택 메타 포함) — 커널 `historySteps()` 그대로. */
  historySteps(): HistoryStep[] {
    return this.#kernel.historySteps();
  }

  /**
   * 파트 내용 지문 — 파트 이름·SHA-256 목록. 엔진 리비전은 ZIP 컨테이너 바이트 해시라서
   * undo 직후처럼 내용은 저장본과 같은데 재직렬화 바이트만 다른 경우를 잡지 못한다.
   * 저장 배지 판정(workbench `isOfficeDirty`)이 리비전 대신 이 지문으로 같은 내용을 확인한다.
   */
  contentDigest(): string {
    return digestParts(this.#pkg.parts)
      .map((entry) => `${entry.partName}:${entry.sha256}`)
      .join('|');
  }

  /**
   * 현재 파트 맵에서 워크벤치의 패키지 상태(`WorkbookPackage`)를 만든다.
   * 기준 지문은 현재 모델이므로 이후 모델 편집만 증분 렌더되고, 지금 파트는 그대로 ZIP이 된다.
   */
  workbookPackage(fileName = 'workbook.xlsx'): WorkbookPackage {
    return withBaseFingerprints(
      workbookPackageFromParts(this.#pkg.parts, { mainPart: this.#mainPart, fileName }),
      this.#model.current,
    );
  }

  validate() {
    return this.#store.validate();
  }

  /* ── 내부 공용 ─────────────────────────────────────────────────── */

  #sheetPartsNow(): SheetPart[] {
    return sheetPartsOf(this.#pkg, this.#mainPart);
  }

  #unsupported(): UnsupportedFeatureReport[] {
    return [...detectUnsupported(this.#pkg), ...this.#transientUnsupported];
  }

  #meta(functionId: string): ExecutionMeta {
    const revision = this.#kernel.revision;
    return metaFor({
      functionId,
      functionVersion: FUNCTION_VERSION,
      documentType: 'xlsx',
      revisionBefore: revision.revision,
      revisionAfter: revision.revision,
      bytesBefore: revision.byteLength,
      bytesAfter: revision.byteLength,
      durationMs: 0,
      changedParts: [],
      unsupported: this.#unsupported(),
    });
  }

  #failureMeta(functionId: string): ExecutionMeta {
    return this.#meta(functionId);
  }

  #staleResult<Res>(functionId: string): ExecutionResult<Res> {
    return xlsxStaleModelFailure<Res>(functionId, this.#kernel.revision, this.#unsupported());
  }

  #requireSheet(name: string): { sheet: Sheet; index: number } {
    const workbook = this.#model.current;
    const index = workbook.sheets.findIndex((candidate) => candidate.name === name);
    if (index < 0) {
      throw new PackageError('TARGET_NOT_FOUND', `시트가 없다: ${name}`);
    }
    const sheet = workbook.sheets[index];
    if (sheet === undefined) throw new PackageError('TARGET_NOT_FOUND', `시트가 없다: ${name}`);
    return { sheet, index };
  }

  #parseRangeFor(sheetName: string, input: string) {
    let parsed;
    try {
      parsed = parseRange(input);
    } catch (cause) {
      throw this.#mapRangeError(cause);
    }
    if (parsed.sheet !== undefined && parsed.sheet !== sheetName) {
      throw new PackageError('INVALID_REQUEST', `범위의 시트(${parsed.sheet})가 요청 시트(${sheetName})와 다르다`);
    }
    return parsed;
  }

  #mapRangeError(cause: unknown): PackageError {
    if (cause instanceof PackageError) return cause;
    if (cause instanceof RangeInputError) {
      if (cause.code === 'no-sheet') return new PackageError('TARGET_NOT_FOUND', cause.message);
      return new PackageError('INVALID_REQUEST', cause.message, { details: { reason: cause.code } });
    }
    return new PackageError('INVALID_REQUEST', cause instanceof Error ? cause.message : String(cause));
  }

  #sheetsList(): Array<{ sheet: string; index: number }> {
    return this.#model.current.sheets.map((sheet, index) => ({ sheet: sheet.name, index }));
  }

  #basePackage(): WorkbookPackage {
    const base = workbookPackageFromParts(this.#pkg.parts, { mainPart: this.#mainPart });
    return withBaseFingerprints(base, this.#model.current);
  }

  /**
   * 다음 모델을 외과 경로로 패키지 파트에 반영한다.
   *
   * 바뀐 파트만 `OoxmlPackage.parts`에 쓴다. 실패하면 예외를 던져 커널이 스냅샷을 복원하고
   * `afterRestore`가 파트에서 모델을 다시 만든다.
   */
  #materialize(wpkg: WorkbookPackage, nextWorkbook: Workbook, options: WorkbookPackageBuildOptions = {}): void {
    const built = buildWorkbookPackageParts(wpkg, nextWorkbook, options);
    let wrote = false;
    for (const [name, data] of built.entries) {
      const previous = this.#pkg.parts.get(name);
      if (previous !== undefined && sameBytes(previous, data)) continue;
      this.#pkg.parts.set(name, data);
      wrote = true;
    }
    for (const name of [...this.#pkg.parts.keys()]) {
      if (!built.entries.has(name)) {
        this.#pkg.parts.delete(name);
        wrote = true;
      }
    }
    if (wrote) this.#pkg.reindex();
    // 외과 경로는 저장할 시트를 쓸 때 부분 재계산 결과를 함께 기록한다 — 모델의 수식 캐시도
    // 같은 값으로 맞춰야 모델·파트·재개방 검증이 서로 다르다고 보지 않는다.
    const effectiveWorkbook: Workbook =
      built.expectedSheets.length === nextWorkbook.sheets.length
        ? { ...nextWorkbook, sheets: [...built.expectedSheets] }
        : nextWorkbook;
    this.#model.replace(effectiveWorkbook);
    if (built.calcChainRemoved) {
      this.#transientUnsupported.push(
        unsupportedFeature('calcChain', {
          partName: 'xl/calcChain.xml',
          action: 'ignored',
          detail: '수식 시트 편집 또는 시트 구조 변경으로 제거 — Excel이 열 때 다시 생성한다',
        }),
      );
    }
  }

  /** 표 머리글 동기화를 적용한 작업 패키지를 돌려준다. 변경이 없으면 같은 패키지. */
  #withTableHeaderSync(
    wpkg: WorkbookPackage,
    sheetPartName: string,
    nextSheet: Sheet,
    changedRange: ChangedRange,
  ): WorkbookPackage {
    const sync = syncSheetTableHeaders({
      parts: this.#pkg.parts,
      sheetPartName,
      sheet: nextSheet,
      changedRange,
    });
    let next = wpkg;
    for (const [partName, data] of sync.patched) next = replacePartInPackage(next, partName, data);
    if (sync.warnings.length > 0) {
      this.#transientUnsupported.push(
        unsupportedFeature('table.headerCell', {
          action: 'ignored',
          detail: sync.warnings.join(' '),
        }),
      );
    }
    return next;
  }

  #externalLinkReports(): void {
    for (const name of [...this.#pkg.parts.keys()]
      .filter((part) => /^xl\/externalLinks\/[^/]+\.xml$/.test(part))
      .sort()) {
      this.#transientUnsupported.push(
        unsupportedFeature('externalLink', {
          partName: name,
          action: 'preserved',
          detail: '외부 참조 파트·관계는 구조 편집에서 바이트 그대로 보존한다(해석·접근하지 않음)',
        }),
      );
    }
  }

  /* ── 도메인 실행 (커널이 감싼다) ───────────────────────────────── */

  private applyListSheets(): { sheets: Array<{ sheet: string; index: number }> } {
    return { sheets: this.#sheetsList() };
  }

  private applySheetRead(request: { sheet: string }): RangeView {
    const { sheet, index } = this.#requireSheet(request.sheet);
    const sheetPart = this.#sheetPartsNow()[index]?.partName ?? `xl/worksheets/sheet${index + 1}.xml`;
    const drawings = readSheetDrawings({
      parts: this.#pkg.parts,
      contentTypeOf: (partName) => this.#pkg.contentTypeOf(partName),
      sheetPartName: sheetPart,
    });
    return readRangeView(sheet, drawings);
  }

  /** R1.3 FINAL additive 읽기 계약 — 렌더용 래스터 이미지 파트 읽기(읽기 전용). */
  async readMediaPart(partName: string): Promise<ExecutionResult<RasterMediaPartView>> {
    const outcome = readRasterMediaPart({ parts: this.#pkg.parts, contentTypeOf: (name) => this.#pkg.contentTypeOf(name) }, partName);
    const rev = this.#kernel.revision;
    const meta = metaFor({
      functionId: 'media.read',
      functionVersion: FUNCTION_VERSION,
      documentType: 'xlsx',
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

  private applyCellSet(request: CellSetRequest): CellRef {
    const { sheet, index } = this.#requireSheet(request.sheet);
    let position;
    try {
      position = parseCellAddress(request.address);
    } catch {
      throw new PackageError('INVALID_REQUEST', `셀 주소가 아니다: ${request.address}`);
    }
    const address = cellAddress(position.row, position.column);
    let modelValue: ModelCellValue;
    try {
      modelValue = fromOfficeValue(request.value);
    } catch (cause) {
      if (cause instanceof InvalidValueError) {
        throw new PackageError('INVALID_REQUEST', cause.message);
      }
      throw new PackageError('UNSUPPORTED_VALUE', cause instanceof Error ? cause.message : String(cause));
    }
    const current = this.#model.current;
    const next = setModelCellValue(current, sheet.name, address, modelValue);
    const sheetPartName = this.#sheetPartsNow()[index]?.partName ?? `xl/worksheets/sheet${index + 1}.xml`;
    const nextSheet = next.sheets[index] as Sheet;
    let wpkg = this.#basePackage();
    wpkg = this.#withTableHeaderSync(wpkg, sheetPartName, nextSheet, {
      fromRow: position.row,
      fromColumn: position.column,
      toRow: position.row,
      toColumn: position.column,
    });
    this.#materialize(wpkg, next);
    return { sheet: sheet.name, address };
  }

  private applyRangeSet(request: RangeSetRequest): {
    sheet: string;
    range: string;
    rows: number;
    cols: number;
    cells: number;
    skipped: number;
  } {
    const { sheet, index } = this.#requireSheet(request.sheet);
    const parsed = this.#parseRangeFor(sheet.name, request.range);
    const rows = parsed.to.row - parsed.from.row + 1;
    const cols = parsed.to.column - parsed.from.column + 1;
    if (rows * cols > MAX_RANGE_CELLS) {
      throw new PackageError('LIMIT_EXCEEDED', `범위 셀 수 ${rows * cols}가 한도 ${MAX_RANGE_CELLS}를 넘는다`, {
        details: { cells: rows * cols, limit: MAX_RANGE_CELLS },
      });
    }
    const values = request.values;
    if (!Array.isArray(values) || values.length !== rows || values.some((row) => !Array.isArray(row) || row.length !== cols)) {
      throw new PackageError('INVALID_REQUEST', `값 행렬 크기가 범위 ${rangeAddress(parsed)}(${rows}×${cols})와 맞지 않는다`);
    }
    let matrix: ModelCellValue[][];
    try {
      matrix = values.map((row) => row.map((value) => fromOfficeValue(value)));
    } catch (cause) {
      if (cause instanceof InvalidValueError) throw new PackageError('INVALID_REQUEST', cause.message);
      throw new PackageError('UNSUPPORTED_VALUE', cause instanceof Error ? cause.message : String(cause));
    }
    const current = this.#model.current;
    let written;
    try {
      written = writeRangeValues(current, sheet.name, parsed, matrix);
    } catch (cause) {
      throw this.#mapRangeError(cause);
    }
    if (written.changed > 0) {
      const sheetPartName = this.#sheetPartsNow()[index]?.partName ?? `xl/worksheets/sheet${index + 1}.xml`;
      const nextSheet = written.workbook.sheets[index] as Sheet;
      let wpkg = this.#basePackage();
      wpkg = this.#withTableHeaderSync(wpkg, sheetPartName, nextSheet, {
        fromRow: parsed.from.row,
        fromColumn: parsed.from.column,
        toRow: parsed.to.row,
        toColumn: parsed.to.column,
      });
      this.#materialize(wpkg, written.workbook);
    }
    return {
      sheet: sheet.name,
      range: written.address,
      rows,
      cols,
      cells: written.changed,
      skipped: written.skipped,
    };
  }

  private applyRangeClear(request: RangeClearRequest): { sheet: string; range: string; cells: number; skipped: number } {
    const { sheet, index } = this.#requireSheet(request.sheet);
    const parsed = this.#parseRangeFor(sheet.name, request.range);
    const mode = request.what ?? 'all';
    const current = this.#model.current;
    let cleared;
    try {
      cleared = clearRangeValues(current, sheet.name, parsed, mode);
    } catch (cause) {
      throw this.#mapRangeError(cause);
    }
    if (cleared.changed > 0) {
      const sheetPartName = this.#sheetPartsNow()[index]?.partName ?? `xl/worksheets/sheet${index + 1}.xml`;
      const nextSheet = cleared.workbook.sheets[index] as Sheet;
      let wpkg = this.#basePackage();
      wpkg = this.#withTableHeaderSync(wpkg, sheetPartName, nextSheet, {
        fromRow: parsed.from.row,
        fromColumn: parsed.from.column,
        toRow: parsed.to.row,
        toColumn: parsed.to.column,
      });
      this.#materialize(wpkg, cleared.workbook);
    }
    return { sheet: sheet.name, range: cleared.address, cells: cleared.changed, skipped: cleared.skipped };
  }

  private applyRangeStyle(request: RangeStyleRequest): { sheet: string; range: string; cells: number; skipped: number } {
    const { sheet } = this.#requireSheet(request.sheet);
    const parsed = this.#parseRangeFor(sheet.name, request.range);
    const current = this.#model.current;
    let styled;
    try {
      styled = styleRangeValues(current, sheet.name, parsed, request.style);
    } catch (cause) {
      throw this.#mapRangeError(cause);
    }
    if (styled.changed > 0) {
      this.#materialize(this.#basePackage(), styled.workbook);
    }
    return { sheet: sheet.name, range: styled.address, cells: styled.changed, skipped: styled.skipped };
  }

  private applyRangeMerge(request: RangeMergeRequest): { sheet: string; range: string; merges: string[] } {
    const { sheet } = this.#requireSheet(request.sheet);
    const parsed = this.#parseRangeFor(sheet.name, request.range);
    let merged;
    try {
      merged = mergeRange(this.#model.current, sheet.name, rangeAddress(parsed));
    } catch (cause) {
      throw this.#mapRangeError(cause);
    }
    this.#materialize(this.#basePackage(), merged.workbook);
    return { sheet: sheet.name, range: merged.address, merges: [...merged.merges] };
  }

  private applyRangeUnmerge(request: RangeMergeRequest): {
    sheet: string;
    range: string;
    removed: string[];
    merges: string[];
  } {
    const { sheet } = this.#requireSheet(request.sheet);
    const parsed = this.#parseRangeFor(sheet.name, request.range);
    const address = rangeAddress(parsed);
    const current = this.#model.current;
    const matches = mergesIntersecting(sheet, parsed);
    if (matches.length === 0) {
      // A 명세대로 No-op — 기존 명령 `unmerge-cells`의 `no-merge` 오류와 다른 계약 동작.
      return { sheet: sheet.name, range: address, removed: [], merges: [...(sheet.merges ?? [])] };
    }
    let unmerged;
    try {
      unmerged = unmergeRange(current, sheet.name, address);
    } catch (cause) {
      throw this.#mapRangeError(cause);
    }
    this.#materialize(this.#basePackage(), unmerged.workbook);
    return {
      sheet: sheet.name,
      range: address,
      removed: matches.map((merge) => merge.reference),
      merges: [...unmerged.merges],
    };
  }

  private applySheetAdd(request: SheetAddRequest): { sheet: string; index: number; sheets: Array<{ sheet: string; index: number }> } {
    const current = this.#model.current;
    const requestedIndex = request.index;
    if (requestedIndex !== undefined && (requestedIndex < 0 || requestedIndex > current.sheets.length)) {
      throw new PackageError('INVALID_REQUEST', `index ${requestedIndex}가 시트 수 ${current.sheets.length} 범위 밖이다`);
    }
    const added = addSheetAt(current, request.name ?? '', requestedIndex ?? current.sheets.length);
    let wpkg = this.#basePackage();
    const result = addSheetToPackage(wpkg, added.name, added.index);
    wpkg = result.pkg;
    this.#externalLinkReports();
    this.#materialize(wpkg, added.workbook);
    return { sheet: added.name, index: added.index, sheets: this.#sheetsList() };
  }

  private applySheetRename(request: SheetRenameRequest): {
    from: string;
    sheet: string;
    sheets: Array<{ sheet: string; index: number }>;
    rewritten?: RewrittenReport;
  } {
    const { sheet } = this.#requireSheet(request.sheet);
    const from = sheet.name;
    const to = request.name.trim();
    if (to === from) {
      return { from, sheet: from, sheets: this.#sheetsList() };
    }
    const others = this.#model.current.sheets.filter((candidate) => candidate.name !== from).map((candidate) => candidate.name);
    const problem = validateSheetName(to, others);
    if (problem !== null) {
      throw new PackageError('INVALID_REQUEST', `시트 이름을 쓸 수 없다: ${problem}`, { details: { problem } });
    }
    // R1.2 — in-scope 시트 참조 재작성. 분류 불가 토큰이 있으면 부분 재작성 없이 요청 전체를 거부한다(문서 무변경).
    try {
      rewriteSheetReferences(this.#pkg.parts, from, to, { mainPart: this.#mainPart });
    } catch (error) {
      if (error instanceof SheetReferenceRewriteError) {
        throw new PackageError('UNSUPPORTED_FEATURE', `시트 참조를 안전하게 재작성할 수 없다(${error.reason})`, {
          partName: error.partName,
          details: { partName: error.partName, reason: error.reason },
        });
      }
      throw error;
    }
    let renamed;
    try {
      renamed = renameModelSheet(this.#model.current, from, to);
    } catch (cause) {
      throw new PackageError('INVALID_REQUEST', cause instanceof Error ? cause.message : String(cause));
    }
    let wpkg = this.#basePackage();
    try {
      wpkg = renameSheetInPackage(wpkg, from, to);
    } catch (cause) {
      throw new PackageError('INVALID_REQUEST', cause instanceof Error ? cause.message : String(cause));
    }
    this.#externalLinkReports();
    const unsupportedMark = this.#transientUnsupported.length;
    this.#materialize(wpkg, renamed);
    // materialize 뒤 파트 기준으로 in-scope 참조를 재작성한다(정의된 이름·수식·차트·하이퍼링크).
    let applied;
    try {
      applied = rewriteSheetReferences(this.#pkg.parts, from, to, { mainPart: this.#mainPart });
    } catch (error) {
      this.#transientUnsupported.length = unsupportedMark;
      if (error instanceof SheetReferenceRewriteError) {
        throw new PackageError('UNSUPPORTED_FEATURE', `시트 참조를 안전하게 재작성할 수 없다(${error.reason})`, {
          partName: error.partName,
          details: { partName: error.partName, reason: error.reason },
        });
      }
      throw error;
    }
    for (const [partName, bytes] of applied.patched) this.#pkg.parts.set(partName, bytes);
    if (applied.patched.size > 0) this.#pkg.reindex();
    if (applied.rewritten.outOfScope.total > 0) {
      this.#transientUnsupported.push(
        unsupportedFeature('sheet.formulaReference', {
          partName: this.#mainPart,
          action: 'ignored',
          detail: `범위 밖 시트 참조 ${applied.rewritten.outOfScope.total}건(${applied.rewritten.outOfScope.kinds.join(', ')})은 재작성하지 않았다 — 파트: ${applied.rewritten.outOfScope.parts.join(', ')}`,
        }),
      );
    }
    return { from, sheet: to, sheets: this.#sheetsList(), rewritten: applied.rewritten };
  }

  /**
   * R1.3 — 행·열 삽입/삭제. 대상 시트의 보존 블록과 다른 파트 참조를 **결정적으로 다시 쓸 수 있는
   * 범위만** `planStructureShiftXml`이 계획하고, 안전하지 않은 구조는 `UNSUPPORTED_FEATURE`로
   * 전체 무변경 거절한다.
   */
  private applyStructureShift(
    axis: ShiftAxis,
    op: ShiftOp,
    request: { sheet: string; at: number; count?: number },
  ): {
    sheet: string;
    kind: ShiftAxis;
    op: ShiftOp;
    at: number;
    count: number;
    movedCells: number;
    removedCells: number;
    formulaCells: number;
    merges: number;
    changedParts: string[];
  } {
    const { sheet, index } = this.#requireSheet(request.sheet);
    const at = request.at;
    const count = request.count ?? 1;
    if (!Number.isInteger(at) || at < 1) {
      throw new PackageError('INVALID_REQUEST', `at은 1 이상의 정수여야 한다: ${at}`);
    }
    if (!Number.isInteger(count) || count < 1 || count > 1000) {
      throw new PackageError('INVALID_REQUEST', `count는 1..1000 정수여야 한다: ${count}`);
    }
    const sheetPart = this.#sheetPartsNow()[index]?.partName ?? `xl/worksheets/sheet${index + 1}.xml`;
    const spec: StructureShiftSpec = { axis, op, at0: at - 1, count };
    let plan;
    try {
      plan = planStructureShiftXml({
        sheetName: sheet.name,
        sheetPartName: sheetPart,
        sheetOrder: this.#model.current.sheets.map((candidate) => candidate.name),
        mainPart: this.#mainPart,
        parts: this.#pkg.parts,
        spec,
      });
    } catch (error) {
      if (error instanceof StructureShiftError) {
        const code = error.code === 'unsupported-feature' ? 'UNSUPPORTED_FEATURE' : error.code === 'limit' ? 'LIMIT_EXCEEDED' : 'INVALID_REQUEST';
        throw new PackageError(code, error.message, {
          partName: sheetPart,
          details: { reason: error.detailReason ?? error.code, ...(error.feature === undefined ? {} : { feature: error.feature }) },
        });
      }
      throw error;
    }
    let outcome;
    try {
      outcome = shiftWorkbookStructure(this.#model.current, sheet.name, axis, op, at, count);
    } catch (error) {
      if (error instanceof StructureShiftError) {
        const code =
          error.code === 'unsupported-feature'
            ? 'UNSUPPORTED_FEATURE'
            : error.code === 'limit'
              ? 'LIMIT_EXCEEDED'
              : 'INVALID_REQUEST';
        throw new PackageError(code, error.message, {
          details: {
            reason: error.detailReason ?? error.code,
            ...(error.feature === undefined ? {} : { feature: error.feature }),
          },
        });
      }
      throw error;
    }
    const before = new Map<string, Uint8Array>();
    for (const [name, bytes] of this.#pkg.parts) before.set(name, bytes);
    let wpkg = this.#basePackage();
    for (const [partName, bytes] of plan.patchedParts) wpkg = replacePartInPackage(wpkg, partName, bytes);
    this.#materialize(wpkg, outcome.workbook, {
      sheetShifts: new Map([
        [
          sheetPart,
          {
            shift: spec,
            transformBlock: plan.transformBlock,
            transformedLocalNames: plan.transformedLocalNames,
          },
        ],
      ]),
    });
    // calcChain은 어느 시트든 수식 참조가 바뀌면 무효다 — 남아 있으면 제거(Excel이 재생성).
    if (this.#pkg.parts.has('xl/calcChain.xml')) {
      this.#pkg.parts.delete('xl/calcChain.xml');
      this.#pkg.reindex();
      this.#transientUnsupported.push(
        unsupportedFeature('calcChain', {
          partName: 'xl/calcChain.xml',
          action: 'ignored',
          detail: '행·열 이동으로 수식 참조가 바뀌어 calcChain.xml을 제거 — Excel이 열 때 다시 생성한다',
        }),
      );
    }
    const changedParts: string[] = [];
    for (const [name, bytes] of this.#pkg.parts) {
      const previous = before.get(name);
      if (previous === undefined || !sameBytes(previous, bytes)) changedParts.push(name);
    }
    for (const name of before.keys()) {
      if (!this.#pkg.parts.has(name)) changedParts.push(name);
    }
    changedParts.sort();
    return {
      sheet: sheet.name,
      kind: axis,
      op,
      at,
      count,
      movedCells: outcome.movedCells,
      removedCells: outcome.removedCells,
      formulaCells: outcome.formulaCells,
      merges: outcome.merges,
      changedParts,
    };
  }

  private applyStylesCompact(request: { dryRun?: boolean }): StylesCompactValue {
    const dryRun = request?.dryRun === true;
    let result;
    try {
      result = compactStyles(this.#pkg.parts, { dryRun });
    } catch (error) {
      if (error instanceof StylesCompactError) {
        throw new PackageError('UNSUPPORTED_FEATURE', `스타일 시트를 정리할 수 없다(${error.reason})`, {
          details: { reason: error.reason },
        });
      }
      throw error;
    }
    if (!dryRun && result.patched.size > 0) {
      for (const [partName, bytes] of result.patched) this.#pkg.parts.set(partName, bytes);
      this.#pkg.reindex();
    }
    return result.value;
  }

  private applySheetRemove(request: SheetRemoveRequest): { removed: string; sheets: Array<{ sheet: string; index: number }> } {
    const { sheet, index } = this.#requireSheet(request.sheet);
    const workbook = this.#model.current;
    if (workbook.sheets.length <= 1) {
      throw new PackageError('INVALID_REQUEST', '마지막 시트는 지울 수 없다');
    }
    const sheetPartName = this.#sheetPartsNow()[index]?.partName;
    const excluded = new Set<string>(sheetPartName === undefined ? [] : [sheetPartName]);

    // 1) 다른 시트 수식·정의된 이름·차트의 삭제 시트 참조 보고(재작성하지 않음).
    const scan = scanSheetReferences(this.#pkg.parts, sheet.name, {
      excludeParts: excluded,
      mainPart: this.#mainPart,
    });
    if (scan.total > 0) {
      this.#transientUnsupported.push(
        unsupportedFeature('sheet.formulaReference', {
          partName: this.#mainPart,
          action: 'ignored',
          detail: sheetReferenceDetail(scan, 'remove'),
        }),
      );
    }

    // 2) 시트 소유 파생 파트(그림·차트·표·메모)는 삭제하지 않고 고아 파트로 보존 — 보고한다.
    if (sheetPartName !== undefined) {
      const orphaned = this.#sheetOwnedParts(sheetPartName);
      if (orphaned.length > 0) {
        this.#transientUnsupported.push(
          unsupportedFeature('sheet.orphanedParts', {
            partName: sheetPartName,
            action: 'preserved',
            detail: `삭제한 시트의 파생 파트 ${orphaned.length}개 보존: ${orphaned.join(', ')}`,
          }),
        );
      }
    }
    this.#externalLinkReports();

    let nextWorkbook: Workbook;
    try {
      nextWorkbook = removeModelSheet(workbook, sheet.name);
    } catch (cause) {
      throw new PackageError('INVALID_REQUEST', cause instanceof Error ? cause.message : String(cause));
    }
    let wpkg: WorkbookPackage;
    try {
      wpkg = deleteSheetFromPackage(this.#basePackage(), sheet.name);
    } catch (cause) {
      throw new PackageError('INVALID_REQUEST', cause instanceof Error ? cause.message : String(cause));
    }
    this.#materialize(wpkg, nextWorkbook);
    return { removed: sheet.name, sheets: this.#sheetsList() };
  }

  /** 삭제할 시트의 관계 파트가 가리키는 패키지 파트(내부 대상) — 관계를 따라 그리기·차트까지 모은다. */
  #sheetOwnedParts(sheetPartName: string): string[] {
    const owned = new Set<string>();
    const visited = new Set<string>();
    const queue: string[] = [sheetPartName];
    while (queue.length > 0) {
      const source = queue.pop() as string;
      if (visited.has(source)) continue;
      visited.add(source);
      const dir = source.slice(0, source.lastIndexOf('/') + 1);
      const file = source.slice(dir.length);
      const relsName = `${dir}_rels/${file}.rels`;
      const relsBytes = this.#pkg.parts.get(relsName);
      if (relsBytes === undefined) continue;
      const xml = strFromU8(relsBytes);
      for (const match of xml.matchAll(/<Relationship\b[^>]*\/?>/g)) {
        const tag = match[0];
        if (/TargetMode="External"/.test(tag)) continue;
        const target = /\bTarget="([^"]*)"/.exec(tag)?.[1];
        if (target === undefined) continue;
        const resolved = target.startsWith('/') ? target.slice(1) : resolveRelative(dir, target);
        if (!this.#pkg.parts.has(resolved) || SHEET_PART_PATTERN.test(resolved)) continue;
        if (visited.has(resolved)) continue;
        owned.add(resolved);
        queue.push(resolved);
      }
    }
    return [...owned].sort();
  }

  private applyImageReplace(request: XlsxImageReplaceRequest): XlsxImageReplaceValue {
    return replaceXlsxImage(this.#pkg, request);
  }

  private applyImageInsert(request: XlsxImageInsertRequest): XlsxImageInsertValue {
    const { sheet, index } = this.#requireSheet(request.sheet);
    const sheetPartName = this.#sheetPartsNow()[index]?.partName ?? `xl/worksheets/sheet${index + 1}.xml`;
    const usedCols = sheet.rows.reduce((max, row) => Math.max(max, row.length), 0);
    return insertXlsxImage(this.#pkg, {
      sheetName: sheet.name,
      sheetPartName,
      usedCols,
      request,
    });
  }

  private applyUndo(): UndoRedoResult {
    return this.#kernel.undo();
  }

  private applyRedo(): UndoRedoResult {
    return this.#kernel.redo();
  }

  private applyHistoryState(): HistoryState {
    return this.#kernel.historyState();
  }

  private applyTransactionBegin(): TransactionStatus {
    return this.#transactions.begin();
  }

  private applyTransactionApply(request: TransactionApplyRequest): TransactionApplyValue {
    const operation = this.#operations.get(request.functionId);
    if (!operation) {
      throw new PackageError('UNSUPPORTED_FEATURE', `${request.functionId} 함수는 이 엔진 버전에 없다`);
    }
    if (
      request.functionId.startsWith('xlsx.transaction.') ||
      request.functionId.startsWith('xlsx.batch.') ||
      request.functionId.startsWith('xlsx.history.')
    ) {
      throw new PackageError('INVALID_REQUEST', `트랜잭션 안에 ${request.functionId}를 넣을 수 없다`);
    }
    const operationId = request.operationId ?? `${request.functionId}#${Date.now()}`;
    this.#transientUnsupported = [];
    const result = this.#transactions.apply(request.transactionId, operationId, operation, request.request, {
      ...(request.expectedRevision === undefined ? {} : { expectedRevision: request.expectedRevision }),
    });
    if (!result.ok) {
      throw Object.assign(new Error(result.error.message), {
        code: result.error.code,
        recoverable: result.error.recoverable,
        ...(result.error.partName === undefined ? {} : { partName: result.error.partName }),
        ...(result.error.object === undefined ? {} : { object: result.error.object }),
        ...(result.error.details === undefined ? {} : { details: result.error.details }),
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

  private applyTransactionCommit(request: { transactionId: string }): TransactionCommitResult {
    return this.#transactions.commit(request.transactionId, this.#pendingHistory);
  }

  private applyTransactionAbort(request: { transactionId: string }): TransactionCommitResult {
    return this.#transactions.abort(request.transactionId);
  }

  private applyTransactionStatus(request: { transactionId?: string }): TransactionStatus | { transactions: TransactionStatus[] } {
    return request.transactionId !== undefined
      ? this.#transactions.status(request.transactionId)
      : { transactions: this.#transactions.list() };
  }

  private applyBatchExecute(request: BatchExecuteRequest): BatchResult<unknown> {
    const atomicity = request.atomicity ?? 'all-or-nothing';
    const conflictScope = request.conflictScope ?? 'object';
    const entries: KernelBatchEntry[] = request.operations.map((operation, index) => {
      const registered = this.#operations.get(operation.functionId);
      if (!registered) {
        throw new PackageError('UNSUPPORTED_FEATURE', `${operation.functionId} 함수는 이 엔진 버전에 없다`, {
          details: { operationIndex: index },
        });
      }
      if (
        operation.functionId.startsWith('xlsx.batch.') ||
        operation.functionId.startsWith('xlsx.transaction.') ||
        operation.functionId.startsWith('xlsx.history.')
      ) {
        throw new PackageError('INVALID_REQUEST', `배치 안에 ${operation.functionId}를 넣을 수 없다`, {
          details: { operationIndex: index },
        });
      }
      return {
        operationId: operation.operationId,
        functionId: operation.functionId,
        operation: registered,
        request: operation.request,
        ...(operation.expectedRevision === undefined ? {} : { expectedRevision: operation.expectedRevision }),
      };
    });
    const batchId = request.batchId ?? `batch:${this.#kernel.revision.revision.slice(-12)}:${entries.length}`;
    const outcome = executeKernelBatch(
      this.#kernel,
      {
        batchId,
        atomicity,
        conflictScope,
        entries,
        keysOf: (entry) => this.#batchKeys(entry, conflictScope),
      },
      {
        functionId: 'xlsx.batch.execute',
        functionVersion: FUNCTION_VERSION,
        unsupported: () => this.#unsupported(),
        ...(this.#pendingHistory === undefined ? {} : { history: this.#pendingHistory }),
      },
    );
    return outcome.result;
  }

  /** 배치 충돌 키 — `object`는 셀 주소(범위는 펼침), `part`는 시트/워크북 파트. */
  #batchKeys(entry: KernelBatchEntry, scope: 'object' | 'part'): string[] {
    const request = (entry.request ?? {}) as Record<string, unknown>;
    const functionId = entry.functionId;
    const sheetName = typeof request['sheet'] === 'string' ? request['sheet'] : undefined;
    const sheetPartOf = (): string | null => {
      if (sheetName === undefined) return null;
      const parts = this.#sheetPartsNow();
      const index = this.#model.current.sheets.findIndex((sheet) => sheet.name === sheetName);
      return index >= 0 ? (parts[index]?.partName ?? null) : null;
    };

    if (scope === 'part') {
      const keys: string[] = [];
      if (functionId === 'xlsx.sheet.add' || functionId === 'xlsx.sheet.remove' || functionId === 'xlsx.sheet.rename') {
        keys.push(`part:${this.#mainPart}`);
      }
      const sheetPart = sheetPartOf();
      if (sheetPart !== null) keys.push(`part:${sheetPart}`);
      if (functionId === 'xlsx.range.style') keys.push('part:xl/styles.xml');
      if (
        functionId === 'xlsx.rows.insert' ||
        functionId === 'xlsx.rows.delete' ||
        functionId === 'xlsx.cols.insert' ||
        functionId === 'xlsx.cols.delete'
      ) {
        keys.push(`part:${this.#mainPart}`);
        for (const partName of this.#pkg.parts.keys()) {
          if (/^xl\/worksheets\/[^/]+\.xml$/.test(partName)) keys.push(`part:${partName}`);
        }
      }
      if (functionId === 'xlsx.styles.compact') {
        keys.push('part:xl/styles.xml');
        for (const partName of this.#pkg.parts.keys()) {
          if (/^xl\/worksheets\/[^/]+\.xml$/.test(partName)) keys.push(`part:${partName}`);
        }
      }
      return keys.length > 0 ? keys : [`op:${entry.operationId}`];
    }

    // object scope
    if (functionId === 'xlsx.cell.set') {
      const address = typeof request['address'] === 'string' ? request['address'].toUpperCase() : '';
      return [`cell:${sheetName ?? ''}:${address}`];
    }
    if (
      functionId === 'xlsx.range.set' ||
      functionId === 'xlsx.range.clear' ||
      functionId === 'xlsx.range.style' ||
      functionId === 'xlsx.range.merge' ||
      functionId === 'xlsx.range.unmerge'
    ) {
      const rangeText = typeof request['range'] === 'string' ? request['range'] : '';
      try {
        const parsed = parseRange(rangeText);
        const keys: string[] = [];
        for (let row = parsed.from.row; row <= parsed.to.row; row += 1) {
          for (let column = parsed.from.column; column <= parsed.to.column; column += 1) {
            keys.push(`cell:${sheetName ?? ''}:${cellAddress(row, column)}`);
          }
        }
        return keys.length > 0 ? keys : [`op:${entry.operationId}`];
      } catch {
        return [`range:${sheetName ?? ''}:${rangeText}`];
      }
    }
    if (functionId === 'xlsx.sheet.rename' || functionId === 'xlsx.sheet.remove') {
      return [`sheet:${sheetName ?? ''}`, 'sheet-structure'];
    }
    if (functionId === 'xlsx.sheet.add') return ['sheet-structure'];
    if (
      functionId === 'xlsx.rows.insert' ||
      functionId === 'xlsx.rows.delete' ||
      functionId === 'xlsx.cols.insert' ||
      functionId === 'xlsx.cols.delete'
    ) {
      return ['sheet-structure', `sheet:${sheetName ?? ''}`];
    }
    return [`op:${entry.operationId}`];
  }

  /* ── 연산 등록 ─────────────────────────────────────────────────── */

  private buildOperations(): Map<string, KernelOperation<unknown, unknown>> {
    const unsupported = () => this.#unsupported();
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

    const operations: Array<KernelOperation<unknown, unknown>> = [
      // D-8 — 읽기 4함수는 `mutates:false`: 커널이 스냅샷·digest·validate·save를 생략한다.
      operation('xlsx.sheet.list', LIST_SHEETS_INPUT_SCHEMA.schema, () => this.applyListSheets(), undefined, {
        mutates: false,
      }),
      operation(
        'xlsx.sheet.read',
        READ_RANGE_INPUT_SCHEMA.schema,
        (request) => this.applySheetRead(request as { sheet: string }),
        undefined,
        { mutates: false },
      ),
      operation('xlsx.cell.set', SET_CELL_INPUT_SCHEMA.schema, (request) =>
        this.applyCellSet(request as CellSetRequest),
      ),
      operation(
        'xlsx.range.set',
        RANGE_SET_INPUT_SCHEMA.schema,
        (request) => this.applyRangeSet(request as RangeSetRequest),
        (request) => {
          // validateSchema는 maxPayloadBytes를 강제하지 않는다 — 요청 JSON 바이트 길이를 직접 검사한다.
          const bytes = strToU8(JSON.stringify(request ?? {})).length;
          return bytes <= MAX_RANGE_PAYLOAD_BYTES
            ? { ok: true as const, violations: [] }
            : { ok: false as const, violations: [{ path: '(root)', message: `요청 페이로드 ${bytes}바이트가 한도 ${MAX_RANGE_PAYLOAD_BYTES}를 넘는다` }] };
        },
      ),
      operation('xlsx.range.clear', RANGE_CLEAR_INPUT_SCHEMA.schema, (request) =>
        this.applyRangeClear(request as RangeClearRequest),
      ),
      operation('xlsx.range.style', RANGE_STYLE_INPUT_SCHEMA.schema, (request) =>
        this.applyRangeStyle(request as RangeStyleRequest),
      ),
      operation('xlsx.range.merge', RANGE_MERGE_INPUT_SCHEMA.schema, (request) =>
        this.applyRangeMerge(request as RangeMergeRequest),
      ),
      operation('xlsx.range.unmerge', RANGE_UNMERGE_INPUT_SCHEMA.schema, (request) =>
        this.applyRangeUnmerge(request as RangeMergeRequest),
      ),
      operation('xlsx.sheet.add', SHEET_ADD_INPUT_SCHEMA.schema, (request) =>
        this.applySheetAdd((request ?? {}) as SheetAddRequest),
      ),
      operation('xlsx.sheet.rename', SHEET_RENAME_INPUT_SCHEMA.schema, (request) =>
        this.applySheetRename(request as SheetRenameRequest),
      ),
      operation('xlsx.sheet.remove', SHEET_REMOVE_INPUT_SCHEMA.schema, (request) =>
        this.applySheetRemove(request as SheetRemoveRequest),
      ),
      operation('xlsx.history.undo', HISTORY_UNDO_INPUT_SCHEMA.schema, () => this.applyUndo()),
      operation('xlsx.history.redo', HISTORY_REDO_INPUT_SCHEMA.schema, () => this.applyRedo()),
      operation('xlsx.history.state', EMPTY_INPUT_SCHEMA.schema, () => this.applyHistoryState(), undefined, {
        mutates: false,
      }),
      operation('xlsx.transaction.begin', TRANSACTION_BEGIN_INPUT_SCHEMA.schema, () => this.applyTransactionBegin()),
      operation('xlsx.transaction.apply', TRANSACTION_APPLY_INPUT_SCHEMA.schema, (request) =>
        this.applyTransactionApply(request as TransactionApplyRequest),
      ),
      operation('xlsx.transaction.commit', TRANSACTION_COMMIT_INPUT_SCHEMA.schema, (request) =>
        this.applyTransactionCommit(request as { transactionId: string }),
      ),
      operation('xlsx.transaction.abort', TRANSACTION_ABORT_INPUT_SCHEMA.schema, (request) =>
        this.applyTransactionAbort(request as { transactionId: string }),
      ),
      operation(
        'xlsx.transaction.status',
        TRANSACTION_STATUS_INPUT_SCHEMA.schema,
        (request) => this.applyTransactionStatus((request ?? {}) as { transactionId?: string }),
        undefined,
        { mutates: false },
      ),
      operation('xlsx.batch.execute', BATCH_EXECUTE_INPUT_SCHEMA.schema, (request) =>
        this.applyBatchExecute(request as BatchExecuteRequest),
      ),
      operation('xlsx.styles.compact', STYLES_COMPACT_INPUT_SCHEMA.schema, (request) =>
        this.applyStylesCompact((request ?? {}) as { dryRun?: boolean }),
      ),
      operation('xlsx.rows.insert', ROWS_INSERT_INPUT_SCHEMA.schema, (request) =>
        this.applyStructureShift('rows', 'insert', request as { sheet: string; at: number; count?: number }),
      ),
      operation('xlsx.rows.delete', ROWS_DELETE_INPUT_SCHEMA.schema, (request) =>
        this.applyStructureShift('rows', 'delete', request as { sheet: string; at: number; count?: number }),
      ),
      operation('xlsx.cols.insert', COLS_INSERT_INPUT_SCHEMA.schema, (request) =>
        this.applyStructureShift('cols', 'insert', request as { sheet: string; at: number; count?: number }),
      ),
      operation('xlsx.cols.delete', COLS_DELETE_INPUT_SCHEMA.schema, (request) =>
        this.applyStructureShift('cols', 'delete', request as { sheet: string; at: number; count?: number }),
      ),
      operation('xlsx.image.replace', IMAGE_REPLACE_INPUT_SCHEMA.schema, (request) =>
        this.applyImageReplace(request as XlsxImageReplaceRequest),
      ),
      operation('xlsx.image.insert', IMAGE_INSERT_INPUT_SCHEMA.schema, (request) =>
        this.applyImageInsert(request as XlsxImageInsertRequest),
      ),
    ];
    // 카탈로그가 선언한 입력 스키마 id를 등록 연산에 붙인다 — export와 실행이 갈라질 수 없다.
    const schemaIds = new Map(XLSX_FUNCTIONS.map((entry) => [entry.identity.functionId, entry.inputSchemaId]));
    for (const entry of operations) {
      const schemaId = schemaIds.get(entry.functionId);
      if (schemaId === undefined) throw new Error(`카탈로그에 없는 연산: ${entry.functionId}`);
      entry.schemaId = schemaId;
    }
    return new Map(operations.map((entry) => [entry.functionId, entry]));
  }
}

/** D-6 — `afterRestore` 재파싱 실패 뒤 다음 함수 실행이 돌려주는 구조화 실패(순수 함수·테스트 고정). */
export function xlsxStaleModelFailure<Res>(
  functionId: string,
  revision: DocumentRevision,
  unsupported: UnsupportedFeatureReport[] = [],
): ExecutionResult<Res> {
  return failResult<Res>(
    operationError('INVALID_PACKAGE', '스냅샷 복원 뒤 모델 재파싱에 실패했다 — 문서를 다시 열어야 한다', {
      details: { reason: 'model-stale' },
    }),
    metaFor({
      functionId,
      functionVersion: FUNCTION_VERSION,
      documentType: 'xlsx',
      revisionBefore: revision.revision,
      revisionAfter: revision.revision,
      bytesBefore: revision.byteLength,
      bytesAfter: revision.byteLength,
      durationMs: 0,
      changedParts: [],
      unsupported,
    }),
  );
}

function resolveRelative(baseDir: string, target: string): string {
  const stack: string[] = [];
  for (const segment of `${baseDir}${target}`.split('/')) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') stack.pop();
    else stack.push(segment);
  }
  return stack.join('/');
}

function readRangeView(sheet: Sheet, drawings: SheetDrawingAnchorView[] = []): RangeView {
  let lastRow = 0;
  let lastColumn = 0;
  sheet.rows.forEach((row, rowIndex) => {
    row.forEach((cell, columnIndex) => {
      if (cell.value === null) return;
      lastRow = Math.max(lastRow, rowIndex);
      lastColumn = Math.max(lastColumn, columnIndex);
    });
  });
  const rows: OfficeCellValue[][] = [];
  for (let rowIndex = 0; rowIndex <= lastRow; rowIndex += 1) {
    const row = sheet.rows[rowIndex] ?? [];
    const cells: OfficeCellValue[] = [];
    for (let columnIndex = 0; columnIndex <= lastColumn; columnIndex += 1) {
      const cell = row[columnIndex];
      cells.push(cell === undefined ? { kind: 'empty' } : toOfficeValue(cell.value));
    }
    rows.push(cells);
  }
  const address = `A1:${columnLetter(lastColumn)}${lastRow + 1}`;
  return { sheet: sheet.name, address, rows, ...(drawings.length === 0 ? {} : { drawings }) };
}

/** `OfficeEngine` 바인딩 — 워크벤치 엔진 레지스트리가 포맷으로 찾는다. */
export const xlsxEngine: OfficeEngine = {
  format: 'xlsx',
  contractVersion: CONTRACT_VERSION,
  async open(input: Uint8Array, options?: DocumentOpenOptions) {
    return XlsxDocument.open(input, options ?? {});
  },
};
