/**
 * `XlsxDocument` — XLSX 엔진의 계약 v0.2.0 세션 (CC-08).
 *
 * WO-0000A Gate A0의 `DocumentSession`·`XlsxEngineSurface`를 구현한다:
 *  - 정체성: `documentId`는 **호출자가 발급**하고(없으면 콘텐츠 주소로 유도) 엔진은 `contentHash`로 검증만 한다.
 *  - 리비전: `sha256:<12hex>:<byteLength>` — 내보낸 바이트와 항상 일치한다(CC-05).
 *  - PartStore: Pickle A의 `PackagePartStore`를 그대로 쓴다. 건드리지 않은 파트는 바이트 동일(CC-03).
 *  - 결과: 모든 호출은 `ExecutionResult`(meta.changedParts 포함) — 실패는 문서를 바꾸지 않는다(CC-06).
 *
 * 편집은 모델(`model.ts`)로 하고, **바뀐 파트만** 다시 써서 원본의 테마·차트·이미지·customXml을 살린다.
 * 시트 파트는 모델 수준 편집이므로 그 파트 안에서 미지원 기능(조건부 서식 등)은 보존되지 않는다 —
 * `meta.unsupported`로 보고한다.
 */
import {
  CONTRACT_VERSION,
  DEFAULT_EXECUTION_LIMITS,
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
  type ObjectSummary,
  type OfficeCommand,
  type OfficeEngine,
  type PartInventoryEntry,
  type RangeView,
  type UnsupportedFeatureReport,
  type UnsupportedHandling,
  type XlsxEngineSurface,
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
  type MetaInput,
} from '@pkpilot0026/core';
import { OoxmlPackage, PackageError, PackagePartStore, buildManifest, diffManifests } from '@pkpilot0026/opc';

import { parseCellAddress } from './address.js';
import { isFormula } from './model.js';
import type { CellScalar, CellValue as ModelCellValue, Sheet, Workbook } from './model.js';
import { readXlsxSync } from './browser/reader.js';
import { writeXlsxParts } from './browser/writer.js';
import { findSheet, setCellValue as setModelCellValue } from './browser/edit.js';
import { LIST_SHEETS_INPUT_SCHEMA, READ_RANGE_INPUT_SCHEMA, SET_CELL_INPUT_SCHEMA } from './schemas.js';

export const XLSX_FUNCTION_IDS = ['xlsx.sheet.list', 'xlsx.sheet.read', 'xlsx.cell.set'] as const;
export type XlsxFunctionId = (typeof XLSX_FUNCTION_IDS)[number];

const FUNCTION_VERSION = '1.0.0';
const SHEET_PART_PATTERN = /^xl\/worksheets\/sheet\d+\.xml$/;

/** 엔진 수준 Capability — 워크벤치가 기능 안내·비활성화에 쓴다. */
export const XLSX_CAPABILITY: Capability = {
  documentFormats: ['xlsx'],
  supports: [
    { feature: 'cell.value', status: 'supported', note: '값·수식·불리언·빈 셀' },
    { feature: 'cell.formula', status: 'supported', note: '수식 텍스트와 캐시 결과(계산은 부분집합)' },
    { feature: 'cell.style', status: 'supported', note: '표시 형식·글꼴·채움·정렬(시트 파트 재작성)' },
    { feature: 'sheet.structure', status: 'supported', note: '병합·틀 고정·열 너비·탭 색' },
  ],
  preserves: [
    { feature: 'theme.master', status: 'preserved-untouched' },
    { feature: 'chart.part', status: 'preserved-untouched' },
    { feature: 'chart.embeddedWorkbook', status: 'preserved-untouched' },
    { feature: 'media.image', status: 'preserved-untouched' },
    { feature: 'customXml.item', status: 'preserved-untouched' },
    { feature: 'macro.vbaProject', status: 'preserved-untouched', note: '실행하지 않고 식별만 한다' },
    { feature: 'conditionalFormatting', status: 'unsupported', note: '편집한 시트 파트에서는 사라질 수 있음' },
  ],
  // 바뀐 시트 파트는 모델에서 다시 쓰지만, 그 밖의 파트는 바이트 동일이다.
  preservation: 'part-preserving',
  idempotent: true,
  requiresFullParse: true,
  creates: true,
};

export const XLSX_UNSUPPORTED: UnsupportedHandling = {
  policy: 'preserve-and-report',
  known: [
    'chart.seriesData',
    'conditionalFormatting',
    'dataValidation',
    'notes.edit',
    'pivotTable',
    'autofilter.definition',
    'definedName.formula',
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
    case 'formula':
      if (typeof value.formula !== 'string' || value.formula.trim() === '') {
        throw new InvalidValueError('formula 값에는 formula 문자열이 필요합니다.');
      }
      return value.result === undefined || value.result.kind === 'empty'
        ? { formula: value.formula }
        : { formula: value.formula, result: scalarFromOffice(value.result) };
    case 'error':
      throw new UnsupportedValueError('오류 값을 셀에 쓸 수 없습니다(수식 결과로만 존재).');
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
        action: 'ignored',
        detail: `시트 파트 ${conditional}개에 존재 — 그 시트를 편집하면 조건부 서식이 사라진다`,
      }),
    );
  }
  if (validation > 0) {
    reports.push(
      unsupportedFeature('dataValidation', {
        action: 'ignored',
        detail: `시트 파트 ${validation}개에 존재 — 그 시트를 편집하면 데이터 유효성 검사가 사라진다`,
      }),
    );
  }
  return reports;
}

/**
 * XLSX 세션. 한 번 열면 모델·리비전·파트 저장소를 함께 들고 다니며,
 * 편집은 바뀐 파트만 다시 쓴다.
 */
export class XlsxDocument implements DocumentSession, XlsxEngineSurface {
  readonly format = 'xlsx' as const;
  readonly identity: DocumentIdentity;

  readonly #pkg: OoxmlPackage;
  readonly #store: PackagePartStore;
  readonly #bytesIn: Uint8Array;
  readonly #limits: ExecutionLimits;
  readonly #mainPart: string;
  readonly #sheetParts: readonly SheetPart[];
  #workbook: Workbook;
  #current: DocumentRevision;
  #currentBytes: Uint8Array;

  private constructor(
    pkg: OoxmlPackage,
    bytes: Uint8Array,
    identity: DocumentIdentity,
    limits: ExecutionLimits,
    mainPart: string,
    workbook: Workbook,
  ) {
    this.identity = identity;
    this.#pkg = pkg;
    this.#store = new PackagePartStore(pkg);
    this.#bytesIn = bytes;
    this.#limits = limits;
    this.#mainPart = mainPart;
    this.#sheetParts = sheetPartsOf(pkg, mainPart);
    this.#workbook = workbook;
    this.#current = revisionOf(bytes);
    this.#currentBytes = bytes;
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
    // 모델은 리더 하나만 쓴다(브라우저 엔진과 같은 파서).
    const workbook = readWorkbookSync(bytes);
    const identity = identityFor('xlsx', bytes, {
      ...(options.documentId === undefined ? {} : { documentId: options.documentId }),
      ...(options.source === undefined ? {} : { source: options.source }),
    });
    return new XlsxDocument(pkg, bytes, identity, limits, mainPart, workbook);
  }

  get revision(): DocumentRevision {
    return this.#current;
  }

  /** 현재 모델(불변) — 워크벤치가 화면을 그릴 때 쓴다. */
  model(): Workbook {
    return this.#workbook;
  }

  /** 현재 리비전의 바이트. */
  bytes(): Uint8Array {
    return this.#currentBytes;
  }

  context(): ExecutionContext {
    return {
      document: this.identity,
      revision: this.#current,
      parts: this.#store,
      limits: this.#limits,
      format: 'xlsx',
    };
  }

  /* ── 조회 ──────────────────────────────────────────────────────── */

  inspect(): DocumentInventory {
    const validation = this.#store.validate();
    const objects: ObjectSummary[] = this.#workbook.sheets.map((sheet, index) => {
      const rows = sheet.rows.length;
      const columns = sheet.rows.reduce((max, row) => Math.max(max, row.length), 0);
      const formulas = sheet.rows.reduce(
        (count, row) => count + row.filter((cell) => isFormula(cell.value)).length,
        0,
      );
      const partName = this.#sheetParts[index]?.partName ?? `xl/worksheets/sheet${index + 1}.xml`;
      return {
        object: { partName, kind: 'sheet', locator: { sheet: sheet.name, index } },
        text: `${rows}행 × ${columns}열 · 수식 ${formulas}`,
      };
    });
    return {
      identity: this.identity,
      revision: this.#current,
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

  async readUsedRange(_ctx: ExecutionContext, sheetName: string): Promise<ExecutionResult<RangeView>> {
    const started = monotonicMs();
    const context = this.context();
    if (_ctx.signal?.aborted === true) {
      return failResult(
        operationError('INTERNAL', '작업이 취소되었습니다(CancellationSignal).', { recoverable: true }),
        this.#meta('xlsx.sheet.read', context, [], started),
      );
    }
    const sheet = findSheet(this.#workbook, sheetName);
    if (sheet === undefined) {
      return failResult(
        operationError('TARGET_NOT_FOUND', `시트가 없다: ${sheetName}`),
        this.#meta('xlsx.sheet.read', context, [], started),
      );
    }
    return okResult(readRangeView(sheet), this.#meta('xlsx.sheet.read', context, [], started), this.#currentBytes);
  }

  /* ── 편집 ──────────────────────────────────────────────────────── */

  async setCellValue(
    ctx: ExecutionContext,
    ref: CellRef,
    value: OfficeCellValue,
  ): Promise<ExecutionResult<CellRef>> {
    return this.#applyCellSet(ctx, { sheet: ref.sheet, address: ref.address, value }, 'xlsx.cell.set');
  }

  async execute<Res = unknown>(command: OfficeCommand): Promise<ExecutionResult<Res>> {
    const context = this.context();
    const started = monotonicMs();
    const functionId = command.functionId;

    if (functionId === 'xlsx.sheet.list') {
      const validation = validateSchema(command.request ?? {}, LIST_SHEETS_INPUT_SCHEMA.schema);
      if (!validation.ok) {
        return failResult(
          operationError('INVALID_REQUEST', describe(validation), { details: { violations: validation.violations } }),
          this.#meta(functionId, context, [], started),
        );
      }
      const value = { sheets: this.#workbook.sheets.map((sheet, index) => ({ sheet: sheet.name, index })) };
      return okResult(value as Res, this.#meta(functionId, context, [], started), this.#currentBytes);
    }

    if (functionId === 'xlsx.sheet.read') {
      const validation = validateSchema(command.request ?? {}, READ_RANGE_INPUT_SCHEMA.schema);
      if (!validation.ok) {
        return failResult(
          operationError('INVALID_REQUEST', describe(validation), { details: { violations: validation.violations } }),
          this.#meta(functionId, context, [], started),
        );
      }
      const request = command.request as { sheet: string };
      return (await this.readUsedRange(context, request.sheet)) as unknown as ExecutionResult<Res>;
    }

    if (functionId === 'xlsx.cell.set') {
      const validation = validateSchema(command.request ?? {}, SET_CELL_INPUT_SCHEMA.schema);
      if (!validation.ok) {
        return failResult(
          operationError('INVALID_REQUEST', describe(validation), { details: { violations: validation.violations } }),
          this.#meta(functionId, context, [], started),
        );
      }
      const request = command.request as { sheet: string; address: string; value: OfficeCellValue };
      return (await this.#applyCellSet(context, request, functionId, command.expectedRevision)) as unknown as ExecutionResult<Res>;
    }

    return failResult(
      operationError('UNSUPPORTED_FEATURE', `XLSX 엔진이 모르는 함수다: ${functionId}`, { recoverable: false }),
      this.#meta(functionId, context, [], started),
    );
  }

  async #applyCellSet(
    ctx: ExecutionContext,
    request: { sheet: string; address: string; value: OfficeCellValue },
    functionId: string,
    expectedRevision?: string,
  ): Promise<ExecutionResult<CellRef>> {
    const started = monotonicMs();
    const context = this.context();
    const before = this.#current;

    if (ctx.signal?.aborted === true) {
      return failResult(
        operationError('INTERNAL', '작업이 취소되었습니다(CancellationSignal).', { recoverable: true }),
        this.#meta(functionId, context, [], started),
      );
    }
    if (ctx.document.documentId !== this.identity.documentId) {
      return failResult(
        operationError('INVALID_REQUEST', '다른 문서의 문맥으로 호출됐다'),
        this.#meta(functionId, context, [], started),
      );
    }
    if (expectedRevision !== undefined && expectedRevision !== before.revision) {
      return failResult(
        operationError('STALE_REVISION', `기대 리비전 ${expectedRevision} ≠ 현재 ${before.revision}`),
        this.#meta(functionId, context, [], started),
      );
    }

    const sheet = findSheet(this.#workbook, request.sheet);
    if (sheet === undefined) {
      return failResult(
        operationError('TARGET_NOT_FOUND', `시트가 없다: ${request.sheet}`),
        this.#meta(functionId, context, [], started),
      );
    }
    let modelValue: ModelCellValue;
    try {
      modelValue = fromOfficeValue(request.value);
    } catch (cause) {
      const code = cause instanceof InvalidValueError ? 'INVALID_REQUEST' : 'UNSUPPORTED_VALUE';
      return failResult(
        operationError(code, cause instanceof Error ? cause.message : String(cause), {
          partName: this.#sheetParts[this.#workbook.sheets.indexOf(sheet)]?.partName,
        }),
        this.#meta(functionId, context, [], started),
      );
    }
    // 주소 검증은 모델 편집기가 한다(RangeError).
    const position = (() => {
      try {
        return parseCellAddress(request.address);
      } catch {
        return null;
      }
    })();
    if (position === null) {
      return failResult(
        operationError('INVALID_REQUEST', `셀 주소가 아니다: ${request.address}`),
        this.#meta(functionId, context, [], started),
      );
    }

    const snapshot = this.#store.snapshot();
    const sheetIndex = this.#workbook.sheets.indexOf(sheet);
    try {
      const next = setModelCellValue(this.#workbook, sheet.name, request.address, modelValue);
      const written = writeXlsxParts(next);
      const changedPartNames = await this.#writeChangedParts(written, sheetIndex, next);
      const out = await this.#store.toPackage();
      const after = revisionOf(out, before);
      this.#workbook = next;
      this.#current = after;
      this.#currentBytes = out;
      // G04 — `#writeChangedParts`는 이 호출 전후 매니페스트 차이를 정확히 돌려준다.
      // 비어 있으면 "이 호출은 아무 파트도 바꾸지 않았다"는 뜻이므로 열 때부터의 누적 diff로
      // 대체하지 않는다(같은 값을 다시 쓰면 changedParts가 비어야 한다).
      const changed = changedPartNames;
      return okResult(
        { sheet: sheet.name, address: request.address.toUpperCase() },
        this.#meta(functionId, context, changed, started, after, before),
        out,
      );
    } catch (cause) {
      this.#store.restore(snapshot);
      if (cause instanceof PackageError) {
        return failResult(
          operationError(cause.code as never, cause.message),
          this.#meta(functionId, context, [], started),
        );
      }
      return failResult(
        operationError('INTERNAL', cause instanceof Error ? cause.message : String(cause), { recoverable: true }),
        this.#meta(functionId, context, [], started),
      );
    }
  }

  /** 바뀐 파트만 PartStore에 쓴다 — 나머지는 원본 바이트 유지(CC-03). */
  async #writeChangedParts(
    written: ReturnType<typeof writeXlsxParts>,
    sheetIndex: number,
    next: Workbook,
  ): Promise<string[]> {
    const changed: string[] = [];
    // G04 — 이 호출이 실제로 바꾼 파트만 보고하기 위한 호출 전 매니페스트.
    const manifestBefore = buildManifest(this.#pkg.parts);
    const sheetEntries = written.entries.filter((entry) => SHEET_PART_PATTERN.test(entry.name));
    const targetSheetPart = this.#sheetParts[sheetIndex]?.partName;
    const targetEntry = sheetEntries[sheetIndex];

    if (targetSheetPart !== undefined && targetEntry !== undefined) {
      const previous = this.#pkg.has(targetSheetPart) ? this.#pkg.parts.get(targetSheetPart) : undefined;
      if (previous === undefined || !sameBytes(previous, targetEntry.data)) {
        await this.#store.writePart(targetSheetPart, targetEntry.data);
        changed.push(targetSheetPart);
      }
    }

    for (const name of ['xl/styles.xml', 'xl/sharedStrings.xml'] as const) {
      const entry = written.entries.find((candidate) => candidate.name === name);
      if (entry === undefined) continue;
      const previous = this.#pkg.parts.get(name);
      if (previous !== undefined && sameBytes(previous, entry.data)) continue;
      if (previous === undefined) {
        const contentType = name.endsWith('styles.xml')
          ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml'
          : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml';
        this.#pkg.setPart(name, entry.data, contentType);
      } else {
        await this.#store.writePart(name, entry.data);
      }
      changed.push(name);
    }

    // 시트 구조(이름/순서)가 바뀌면 workbook 파트도 갱신한다.
    const workbookEntry = written.entries.find((entry) => entry.name === 'xl/workbook.xml');
    const currentNames = this.#sheetParts.map((entry) => entry.name).join('|');
    const nextNames = next.sheets.map((sheet) => sheet.name).join('|');
    if (workbookEntry !== undefined && currentNames !== nextNames) {
      await this.#store.writePart(this.#mainPart, workbookEntry.data);
      changed.push(this.#mainPart);
    }

    // G04(WO-0006A §3.1) — 새 파트를 만들면 `[Content_Types].xml`도 다시 쓰인다.
    // 수동 목록 대신 **이 호출 전후의 파트 매니페스트 차이**를 유일한 원천으로 삼는다.
    // 그러면 콘텐츠 타입 갱신 같은 부수 변경이 포함되고, 바이트가 같은 파트는 과다 보고되지 않는다.
    const diff = diffManifests(manifestBefore, buildManifest(this.#pkg.parts));
    const actual = new Set<string>([...diff.added, ...diff.changed, ...diff.removed]);
    return [...actual];
  }

  #changedPartsSinceOpen(): string[] {
    const diff = this.#store.diffSinceOpen();
    return [...diff.added, ...diff.removed, ...diff.changed];
  }

  /* ── 내보내기 ──────────────────────────────────────────────────── */

  /** 변경이 없으면 **입력 바이트를 그대로** 돌려준다(No-op 보존). */
  async export(): Promise<Uint8Array> {
    const diff = this.#store.diffSinceOpen();
    if (diff.identicalPayload) return this.#bytesIn;
    const out = await this.#store.toPackage();
    this.#current = revisionOf(out, this.#current);
    this.#currentBytes = out;
    return out;
  }

  validate() {
    return this.#store.validate();
  }

  #meta(
    functionId: string,
    _context: ExecutionContext,
    changedParts: string[],
    started: number,
    after?: DocumentRevision,
    before?: DocumentRevision,
  ): ExecutionMeta {
    const revisionAfter = after ?? this.#current;
    const revisionBefore = before ?? this.#current;
    const input: MetaInput = {
      functionId,
      functionVersion: FUNCTION_VERSION,
      documentType: 'xlsx',
      revisionBefore: revisionBefore.revision,
      revisionAfter: revisionAfter.revision,
      bytesBefore: before?.byteLength ?? this.#currentBytes.length,
      bytesAfter: revisionAfter.byteLength,
      durationMs: Math.round(monotonicMs() - started),
      changedParts,
      unsupported: detectUnsupported(this.#pkg),
    };
    return metaFor(input);
  }
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let index = 0; index < a.length; index += 1) if (a[index] !== b[index]) return false;
  return true;
}

function describe(validation: { violations: ReadonlyArray<{ path: string; message: string }> }): string {
  return validation.violations.map((violation) => `${violation.path}: ${violation.message}`).join('; ');
}

/** 세션 생성 경로 — 파서가 동기이므로 생성자에서 바로 모델을 만든다. */
function readWorkbookSync(bytes: Uint8Array): Workbook {
  return readXlsxSync(bytes);
}

/* ── 범위 읽기 ─────────────────────────────────────────────────────── */

function readRangeView(sheet: Sheet): RangeView {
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
  return { sheet: sheet.name, address, rows };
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

/** `OfficeEngine` 바인딩 — 워크벤치 엔진 레지스트리가 포맷으로 찾는다. */
export const xlsxEngine: OfficeEngine = {
  format: 'xlsx',
  contractVersion: CONTRACT_VERSION,
  async open(input: Uint8Array, options?: DocumentOpenOptions) {
    return XlsxDocument.open(input, options ?? {});
  },
};
