/**
 * DOCX 엔진 (WO-0000A ~ WO-0002A) — 열기 → 주소 지정 → 편집 → 내보내기.
 *
 * 본문 파트는 파일명이 아니라 패키지 루트 관계(`…/officeDocument`)로 찾는다.
 * 머리글·바닥글·각주도 같은 관계 규칙으로 해석하며, 파트 이름을 직접 지정해 편집할 수 있다.
 *
 * 편집은 `w:t` 런 내부 구간이나 대상 문단·표 행의 XML 구간만 바꾼다. 스타일·번호매기기·
 * 이미지·각주·customXml은 손대지 않으므로 파트 매니페스트 diff에서 빠진다.
 *
 * 모든 실행은 `DocumentKernel`(packages/core)을 통과한다 — 스키마 선검증, 낙관적 잠금,
 * 실패 시 스냅샷 복원, 변경 파트 계산, 콘텐츠 주소 리비전, No-op 원본 보존.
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
  type ObjectReferenceCheck,
  type ObjectSummary,
  type OfficeCommand,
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
  fingerprintOf,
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
  addSectionReference,
  readRasterMediaPart,
  applyTextEdits,
  assertImageMatchesContentType,
  buildHeaderFooterXml,
  decodeBase64,
  docxDeleteTableColumn,
  docxDeleteTableRow,
  docxInsertTableColumn,
  docxInsertTableRow,
  formatDocxParagraphInXml,
  insertDocxPageBreak,
  docxSetTableCellText,
  directChildren,
  editDocxParagraph,
  fillTemplate,
  isTrackRevisionsEnabled,
  mergeDocxParagraphs,
  removeSectionReference,
  resolveTarget,
  replaceAcrossRuns,
  scanTemplateTokens,
  setSectionColumns,
  setSectionPageNumbering,
  splitDocxParagraph,
  textBytes,
  scanDocxRuns,
  bodyRange as docxBodyRange,
  listParagraphs as listBodyParagraphs,
  listSections,
  listTables,
  setParagraphText as setParagraphTextXml,
  setSectionPage as setSectionPageXml,
  insertParagraph as insertParagraphXml,
  findParagraph as findParagraphXml,
  removeParagraph as removeParagraphXml,
  type DocxParagraphFormatOptions,
  type ElementRange,
  type PackageValidation,
  type ParagraphRecord,
  type TableCellRef,
  type TableRecord,
  type TextRunRecord,
} from '@pkpilot0026/opc';

import {
  BATCH_EXECUTE_INPUT_SCHEMA,
  CAPABILITY_INVENTORY_INPUT_SCHEMA,
  DOCX_CROSS_RUN_REPLACE_INPUT_SCHEMA,
  DOCX_HEADER_FOOTER_CREATE_INPUT_SCHEMA,
  DOCX_HEADER_FOOTER_INSPECT_INPUT_SCHEMA,
  DOCX_HEADER_FOOTER_REMOVE_INPUT_SCHEMA,
  DOCX_SECTION_COLUMNS_INPUT_SCHEMA,
  DOCX_SECTION_PAGE_NUMBERING_INPUT_SCHEMA,
  DOCX_TEMPLATE_FILL_INPUT_SCHEMA,
  DOCX_TEMPLATE_INSPECT_INPUT_SCHEMA,
  EMPTY_INPUT_SCHEMA,
  REF_CHECK_INPUT_SCHEMA,
  TRANSACTION_APPLY_INPUT_SCHEMA,
  TRANSACTION_ID_INPUT_SCHEMA,
  TRANSACTION_STATUS_INPUT_SCHEMA,
  DOCX_HEADER_FOOTER_SET_TEXT_INPUT_SCHEMA,
  DOCX_IMAGE_INSPECT_INPUT_SCHEMA,
  DOCX_IMAGE_REPLACE_INPUT_SCHEMA,
  DOCX_IMAGE_INSERT_INPUT_SCHEMA,
  DOCX_PARAGRAPH_INSERT_INPUT_SCHEMA,
  DOCX_PARAGRAPH_LIST_INPUT_SCHEMA,
  DOCX_SECTION_INSPECT_INPUT_SCHEMA,
  DOCX_SECTION_SET_PAGE_INPUT_SCHEMA,
  DOCX_TEXT_SET_V2_INPUT_SCHEMA,
  DOCX_PARAGRAPH_SET_TEXT_V2_INPUT_SCHEMA,
  DOCX_PARAGRAPH_DELETE_V2_INPUT_SCHEMA,
  DOCX_TABLE_SET_CELL_TEXT_V2_INPUT_SCHEMA,
  DOCX_TABLE_INSERT_ROW_V2_INPUT_SCHEMA,
  DOCX_TABLE_DELETE_ROW_V2_INPUT_SCHEMA,
  DOCX_TEXT_EDIT_INPUT_SCHEMA,
  DOCX_PARAGRAPH_SPLIT_INPUT_SCHEMA,
  DOCX_PARAGRAPH_MERGE_INPUT_SCHEMA,
  RENDER_INSPECT_INPUT_SCHEMA as DOCX_RENDER_INSPECT_INPUT_SCHEMA,
  DOCX_PARAGRAPH_FORMAT_INPUT_SCHEMA,
  DOCX_PAGE_BREAK_INSERT_INPUT_SCHEMA,
  DOCX_TABLE_INSERT_COLUMN_INPUT_SCHEMA,
  DOCX_TABLE_DELETE_COLUMN_INPUT_SCHEMA,
} from './schemas.js';
import { docxRenderInspect, type DocxRenderInspectRequest } from './render-inspect.js';

import { DOCX_CAPABILITY, DOCX_UNSUPPORTED } from './capability.js';
import {
  DOCX_DOCUMENT_PART,
  DOCX_FUNCTION_VERSION,
  FOOTER_CONTENT_TYPE,
  FOOTER_REL_TYPE,
  HEADER_CONTENT_TYPE,
  HEADER_REL_TYPE,
} from './constants.js';
import { DOCX_FUNCTIONS } from './schemas.js';

export { DOCX_DOCUMENT_PART };
const FUNCTION_VERSION = DOCX_FUNCTION_VERSION;

/** Undo 단위를 스스로 관리하는 함수 — 커널이 개별 Undo 지점을 만들면 안 된다. */
const NO_SELF_HISTORY = new Set([
  'docx.transaction.begin',
  'docx.transaction.apply',
  'docx.transaction.commit',
  'docx.transaction.abort',
  'docx.batch.execute',
  'docx.history.undo',
  'docx.history.redo',
]);

/** ref로 지목한 대상을 제거해 같은 주소에 다른 객체가 밀려들게 하는 함수 — 실행 뒤 ref 지문을 새 점유자로 덮어쓰지 않는다. */
const REF_REMOVING_FUNCTIONS = new Set(['docx.paragraph.delete']);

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

export interface ParagraphFormatRequest {
  partName?: string;
  index?: number;
  ref?: string;
  align?: 'left' | 'center' | 'right' | 'both';
  styleId?: string | null;
  fontFamily?: string;
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  color?: string | null;
}

export interface PageBreakInsertRequest {
  index?: number;
}

export interface TableInsertColumnRequest {
  partName?: string;
  table?: number;
  ref?: string;
  at?: number;
  templateCol?: number;
}

export interface TableDeleteColumnRequest {
  partName?: string;
  table?: number;
  ref?: string;
  col: number;
}

export interface SetDocxTextRequest {
  kind?: 'paragraph' | 'tableCell';
  /** R1.1 /input@2 — Stable Object Reference(run | tableCell). 있으면 주소 필드를 쓰지 않는다. */
  ref?: string;
  partName?: string;
  paragraphIndex?: number;
  table?: number;
  row?: number;
  col?: number;
  runIndex?: number;
  text: string;
  expectedText?: string;
}

export interface SetParagraphTextRequestV2 {
  index?: number;
  ref?: string;
  text: string;
}

export interface DeleteParagraphRequestV2 {
  index?: number;
  ref?: string;
}

export interface TableSetCellTextRequest {
  table?: number;
  ref?: string;
  row: number;
  col: number;
  text: string;
}

export interface TableInsertRowRequest {
  table?: number;
  ref?: string;
  at?: number;
  templateRow?: number;
}

export interface TableDeleteRowRequest {
  table?: number;
  ref?: string;
  row: number;
}

export interface DocxTextEditRequest {
  kind?: 'paragraph' | 'tableCell';
  ref?: string;
  partName?: string;
  paragraphIndex?: number;
  table?: number;
  row?: number;
  col?: number;
  cellParagraphIndex?: number;
  start: number;
  end: number;
  text: string;
  expectedText?: string;
}

export interface DocxTextEditValue {
  partName: string;
  before: string;
  after: string;
  target:
    | { kind: 'paragraph'; partName: string; paragraphIndex: number; runIndex: number }
    | { kind: 'tableCell'; partName: string; table: number; row: number; col: number; runIndex: number };
}

export interface DocxParagraphSplitRequest {
  index?: number;
  ref?: string;
  offset: number;
  expectedText?: string;
}

export interface DocxParagraphSplitValue {
  partName: string;
  index: number;
  before: string;
  left: string;
  right: string;
  insertedIndex: number;
}

export interface DocxParagraphMergeRequest {
  index?: number;
  ref?: string;
}

export interface DocxParagraphMergeValue {
  partName: string;
  index: number;
  beforeLeft: string;
  beforeRight: string;
  after: string;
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

export interface ParagraphView {
  index: number;
  text: string;
  style: string | null;
  hasSectionBreak: boolean;
  ref: string;
}

export interface InsertParagraphRequest {
  text: string;
  index?: number;
  style?: string;
}

export interface DeleteParagraphRequest {
  index?: number;
  ref?: string;
}

export interface SetParagraphTextRequest {
  index?: number;
  ref?: string;
  text: string;
}

export interface SectionPageSizeView {
  width: number;
  height: number;
  orientation: string | null;
}

export interface SectionView {
  index: number;
  pageSize: SectionPageSizeView | null;
  margins: Record<string, number> | null;
  headerReferences: Array<{ type: string; relId: string; partName: string | null }>;
  footerReferences: Array<{ type: string; relId: string; partName: string | null }>;
  ref: string;
}

export interface SetSectionPageRequest {
  sectionIndex?: number;
  width?: number;
  height?: number;
  orientation?: 'portrait' | 'landscape';
  margins?: Partial<Record<'top' | 'right' | 'bottom' | 'left' | 'header' | 'footer' | 'gutter', number>>;
}

export interface HeaderFooterEntry {
  partName: string;
  role: 'header' | 'footer';
  type: string;
  section: number;
  relId: string;
  paragraphCount: number;
  text: string;
  ref: string;
}

export interface HeaderFooterTextRequest {
  role: 'header' | 'footer';
  type?: 'default' | 'first' | 'even';
  section?: number;
  paragraphIndex: number;
  runIndex: number;
  text: string;
  expectedText?: string;
}

export interface DocxImageEntry {
  partName: string;
  contentType: string | null;
  bytes: number;
  usedBy: string[];
  ref: string;
}

export interface ReplaceImageRequest {
  partName: string;
  dataBase64: string;
}

export interface DocxOpenOptions {
  documentId?: string;
  source?: DocumentIdentity['source'];
  limits?: ExecutionLimits;
  validatePackage?: boolean;
}

/* ------------------------------------------------------------------------- */
/* WO-0003A — 머리글/바닥글 · 페이지 레이아웃 · 템플릿 · 배치 · 트랜잭션       */
/* ------------------------------------------------------------------------- */

export interface HeaderFooterCreateRequest {
  role: 'header' | 'footer';
  type?: 'default' | 'first' | 'even';
  section?: number;
  text?: string;
  paragraphs?: string[];
}

export interface HeaderFooterCreateValue {
  partName: string;
  role: 'header' | 'footer';
  type: string;
  section: number;
  relId: string;
  created: boolean;
  /** 같은 참조가 이미 있어 새 파트를 만들지 않았는가. */
  reused: boolean;
}

export interface HeaderFooterRemoveRequest {
  role: 'header' | 'footer';
  type?: 'default' | 'first' | 'even';
  section?: number;
  deletePart?: boolean;
}

export interface HeaderFooterRemoveValue {
  removed: boolean;
  partName: string | null;
  relId: string | null;
  section: number;
  partDeleted: boolean;
}

export interface SectionColumnsRequest {
  sectionIndex?: number;
  count?: number;
  space?: number;
  separator?: boolean;
  widths?: number[];
}

export interface SectionPageNumberingRequest {
  sectionIndex?: number;
  start?: number;
  format?: string;
}

export interface DocxTemplateInspectRequest {
  partName?: string;
  open?: string;
  close?: string;
}

export interface DocxTemplateInspectValue {
  tokens: Array<{ key: string; count: number; locations: Array<Record<string, unknown>> }>;
  parts: string[];
}

export interface DocxTemplateFillRequest {
  values: Record<string, string | number | boolean | null>;
  partName?: string;
  open?: string;
  close?: string;
  missing?: 'keep' | 'empty' | 'fail';
}

export interface DocxTemplateFillValue {
  filled: Array<{ key: string; value: string; count: number }>;
  missing: string[];
  /** 값을 받았지만 문서에 그 칸이 없어 쓰지 않은 키. */
  unused: string[];
  partsChanged: string[];
}

export interface DocxCrossRunReplaceRequest {
  find: string;
  replace: string;
  partName?: string;
  caseSensitive?: boolean;
  maxReplacements?: number;
}

export interface DocxCrossRunReplaceValue {
  replacements: Array<{
    partName: string;
    paragraphIndex: number;
    runIndex: number;
    offset: number;
    before: string;
    after: string;
    runSpan: number;
  }>;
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

export interface DocxCapabilityInventoryValue {
  contractVersion: string;
  format: 'docx';
  functions: Array<{ functionId: string; displayName: { en: string; ko: string }; preservation: string }>;
  capability: Record<string, unknown>;
  unsupported: { policy: string; known: string[] };
  transaction: boolean;
  batch: boolean;
  undoRedo: boolean;
  references: 'canonical' | 'lifecycle';
}

export class DocxDocument implements DocumentSession {
  readonly format = 'docx' as const;
  readonly identity: DocumentIdentity;

  private readonly pkg: OoxmlPackage;
  private readonly store: PackagePartStore;
  private readonly kernel: DocumentKernel;
  private readonly mainPart: string;
  private readonly operations: Map<string, KernelOperation<unknown, unknown>>;
  private readonly references = new ReferenceLedger();
  private readonly transactions: TransactionManager;
  /** `execute()`로 들어온 선택 히스토리 힌트 — 트랜잭션·배치 커밋에 전달한다. */
  private pendingHistory: HistoryOptions | undefined;

  private constructor(pkg: OoxmlPackage, bytes: Uint8Array, identity: DocumentIdentity, limits: ExecutionLimits, mainPart: string) {
    this.pkg = pkg;
    this.store = new PackagePartStore(pkg);
    this.mainPart = mainPart;
    this.kernel = new DocumentKernel({
      format: 'docx',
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

  static open(bytes: Uint8Array, options: DocxOpenOptions = {}): DocxDocument {
    const limits = options.limits ?? DEFAULT_EXECUTION_LIMITS;
    const pkg = OoxmlPackage.open(bytes, { limits, validate: false });
    const main = pkg.mainDocumentPart();
    if (!main || !pkg.has(main)) {
      throw new PackageError('INVALID_PACKAGE', '메인 문서 파트(word/document.xml)를 찾을 수 없다');
    }
    // A408 — 암호화된 OOXML은 편집·보존이 불가능하므로 열지 않는다.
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
    const identity = identityFor('docx', bytes, {
      ...(options.documentId ? { documentId: options.documentId } : {}),
      ...(options.source ? { source: options.source } : {}),
    });
    return new DocxDocument(pkg, bytes, identity, limits, main);
  }

  get revision(): DocumentRevision {
    return this.kernel.revision;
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
    return this.kernel.context(this.store);
  }

  /** R1.3 FINAL additive 읽기 계약 — 렌더용 래스터 이미지 파트 읽기(읽기 전용). */
  async readMediaPart(partName: string): Promise<ExecutionResult<RasterMediaPartView>> {
    const outcome = readRasterMediaPart({ parts: this.pkg.parts, contentTypeOf: (name) => this.pkg.contentTypeOf(name) }, partName);
    const rev = this.kernel.revision;
    const meta = metaFor({
      functionId: 'media.read',
      functionVersion: FUNCTION_VERSION,
      documentType: 'docx',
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

  /** 본문 문단(직계 `w:p`) 목록. */
  paragraphs(): ParagraphView[] {
    return listBodyParagraphs(this.pkg.xml(this.bodyPartName)).map((paragraph) => ({
      index: paragraph.index,
      text: paragraph.text,
      style: paragraph.style,
      hasSectionBreak: paragraph.hasSectionBreak,
      ref: objectRef('docx', {
        partName: this.bodyPartName,
        kind: 'paragraph',
        locator: { paragraphIndex: paragraph.index },
      }),
    }));
  }

  /** 섹션 목록 — `w:pgSz`·`w:pgMar`·머리글/바닥글 참조까지. */
  sections(): SectionView[] {
    return listSections(this.pkg.xml(this.bodyPartName)).map((section) => ({
      index: section.index,
      pageSize: section.pageSize,
      margins: section.margins,
      headerReferences: section.headerReferences.map((reference) => ({
        ...reference,
        partName: this.resolveReferencePart('header', reference.relId),
      })),
      footerReferences: section.footerReferences.map((reference) => ({
        ...reference,
        partName: this.resolveReferencePart('footer', reference.relId),
      })),
      ref: objectRef('docx', {
        partName: this.bodyPartName,
        kind: 'section',
        locator: { sectionIndex: section.index },
      }),
    }));
  }

  private resolveReferencePart(role: 'header' | 'footer', relId: string): string | null {
    void role;
    const rel = this.pkg.relationshipsOf(this.bodyPartName).find((candidate) => candidate.id === relId);
    if (!rel) return null;
    return resolveTarget(this.bodyPartName, rel);
  }

  /** 머리글·바닥글 파트와 문단 텍스트. */
  headerFooters(): HeaderFooterEntry[] {
    const entries: HeaderFooterEntry[] = [];
    for (const section of this.sections()) {
      for (const role of ['header', 'footer'] as const) {
        const references = role === 'header' ? section.headerReferences : section.footerReferences;
        for (const reference of references) {
          if (!reference.partName || !this.pkg.has(reference.partName)) continue;
          const runs = scanDocxRuns(this.pkg.xml(reference.partName), reference.partName);
          const paragraphs = new Set(runs.map((run) => run.paragraphIndex));
          entries.push({
            partName: reference.partName,
            role,
            type: reference.type,
            section: section.index,
            relId: reference.relId,
            paragraphCount: paragraphs.size,
            text: [...paragraphs].sort((a, b) => a - b).map((index) => runs.filter((run) => run.paragraphIndex === index).map((run) => run.text).join('')).join('\n'),
            ref: objectRef('docx', {
              partName: reference.partName,
              kind: 'headerFooter',
              locator: { role, type: reference.type },
            }),
          });
        }
      }
    }
    return entries;
  }

  /** 패키지 안의 이미지 파트(중복 제거)와 이를 참조하는 파트. */
  images(): DocxImageEntry[] {
    const byPart = new Map<string, { usedBy: Set<string>; contentType: string | null; bytes: number }>();
    for (const [source, rels] of this.pkg.relationships) {
      for (const rel of rels) {
        if (!rel.type.endsWith('/image')) continue;
        const target = resolveTarget(source, rel);
        if (!target || !this.pkg.has(target)) continue;
        const entry = byPart.get(target) ?? {
          usedBy: new Set<string>(),
          contentType: this.pkg.contentTypeOf(target),
          bytes: this.pkg.parts.get(target)!.length,
        };
        entry.usedBy.add(source || '/');
        byPart.set(target, entry);
      }
    }
    return [...byPart.entries()]
      .sort(([a], [b]) => (a < b ? -1 : 1))
      .map(([partName, entry]) => ({
        partName,
        contentType: entry.contentType,
        bytes: entry.bytes,
        usedBy: [...entry.usedBy].sort(),
        ref: objectRef('docx', { partName, kind: 'image', locator: { partName } }),
      }));
  }

  /** Stable Object Reference를 현재 문서에서 해석한다. */
  resolveReference(ref: string): ResolvedObjectReference {
    const parsed = parseObjectRef(ref);
    if (!parsed || parsed.format !== 'docx') {
      return { found: false, ref, partName: '', kind: 'unknown', slideIndex: null, shapeId: null, text: null };
    }
    if (!this.pkg.has(parsed.partName)) {
      return { found: false, ref, partName: parsed.partName, kind: parsed.kind, slideIndex: null, shapeId: null, text: null };
    }
    const base = { ref, partName: parsed.partName, kind: parsed.kind, slideIndex: null, shapeId: null };
    if (parsed.kind === 'paragraph') {
      const index = Number(parsed.locator['paragraphIndex']);
      const paragraph = listBodyParagraphs(this.pkg.xml(parsed.partName)).find((candidate) => candidate.index === index);
      return { ...base, found: paragraph !== undefined, text: paragraph?.text ?? null };
    }
    if (parsed.kind === 'run') {
      const runs = scanDocxRuns(this.pkg.xml(parsed.partName), parsed.partName).filter(
        (run) =>
          run.cell === null &&
          run.paragraphIndex === Number(parsed.locator['paragraphIndex'] ?? -1) &&
          run.runIndex === Number(parsed.locator['runIndex']),
      );
      return { ...base, found: runs.length > 0, text: runs[0]?.text ?? null };
    }
    if (parsed.kind === 'tableCell') {
      const runs = scanDocxRuns(this.pkg.xml(parsed.partName), parsed.partName).filter(
        (run) =>
          run.cell !== null &&
          run.cell.table === Number(parsed.locator['table']) &&
          run.cell.row === Number(parsed.locator['row']) &&
          run.cell.col === Number(parsed.locator['col']) &&
          run.runIndex === Number(parsed.locator['runIndex']),
      );
      return { ...base, found: runs.length > 0, text: runs[0]?.text ?? null };
    }
    if (parsed.kind === 'table') {
      const xml = this.pkg.xml(parsed.partName);
      const table = listTables(xml)[Number(parsed.locator['table'])];
      return { ...base, found: table !== undefined, text: table ? docxTableStructure(xml, table).summary : null };
    }
    if (parsed.kind === 'section') {
      const section = this.sections().find((candidate) => candidate.index === Number(parsed.locator['sectionIndex']));
      return { ...base, found: section !== undefined, text: null };
    }
    if (parsed.kind === 'headerFooter') {
      const entry = this.headerFooters().find((candidate) => candidate.partName === parsed.partName);
      return { ...base, found: entry !== undefined, text: entry?.text ?? null };
    }
    if (parsed.kind === 'image') {
      const image = this.images().find((candidate) => candidate.partName === parsed.partName);
      return { ...base, found: image !== undefined, text: null };
    }
    return { ...base, found: false, text: null };
  }

  /* ---------------------------------------------------------------- */
  /* 계약 함수                                                          */
  /* ---------------------------------------------------------------- */

  setText(request: SetDocxTextRequest): ExecutionResult<SetDocxTextValue> {
    return this.run('docx.text.set', request);
  }

  insertParagraph(request: InsertParagraphRequest): ExecutionResult<{ index: number; partName: string }> {
    return this.run('docx.paragraph.insert', request);
  }

  deleteParagraph(request: DeleteParagraphRequest): ExecutionResult<{ index: number; partName: string }> {
    return this.run('docx.paragraph.delete', request);
  }

  setParagraphText(request: SetParagraphTextRequest): ExecutionResult<{ index: number; before: string; after: string }> {
    return this.run('docx.paragraph.setText', request);
  }

  setSectionPage(request: SetSectionPageRequest): ExecutionResult<SectionView> {
    return this.run('docx.section.setPage', request);
  }

  setTableCellText(request: TableSetCellTextRequest): ExecutionResult<{ table: number; row: number; col: number; before: string; after: string }> {
    return this.run('docx.table.setCellText', request);
  }

  insertTableRow(request: TableInsertRowRequest): ExecutionResult<{ table: number; rows: number }> {
    return this.run('docx.table.insertRow', request);
  }

  deleteTableRow(request: TableDeleteRowRequest): ExecutionResult<{ table: number; rows: number; deleted: number }> {
    return this.run('docx.table.deleteRow', request);
  }

  /* ── R1.1 Contract v1.1.0 신규 3함수 ───────────────────────────────── */

  /** 문단 문자 범위 편집 — 혼합 서식 보존(런 분할/병합). */
  editText(request: DocxTextEditRequest): ExecutionResult<DocxTextEditValue> {
    return this.run('docx.text.edit', request);
  }

  splitParagraph(request: DocxParagraphSplitRequest): ExecutionResult<DocxParagraphSplitValue> {
    return this.run('docx.paragraph.split', request);
  }

  mergeParagraph(request: DocxParagraphMergeRequest): ExecutionResult<DocxParagraphMergeValue> {
    return this.run('docx.paragraph.merge', request);
  }

  /** 저장 지점 알림 — 새 Undo 단위 없이 열린 병합 체인만 닫는다(R1.1). */
  markSaved(revision?: string): void {
    this.kernel.markSaved(revision);
  }

  setHeaderFooterText(request: HeaderFooterTextRequest): ExecutionResult<{ partName: string; before: string; after: string }> {
    return this.run('docx.headerFooter.setText', request);
  }

  replaceImage(request: ReplaceImageRequest): ExecutionResult<{ partName: string; bytesBefore: number; bytesAfter: number }> {
    return this.run('docx.image.replace', request);
  }

  insertImage(request: {
    dataBase64: string;
    mimeType?: 'image/png' | 'image/jpeg';
    widthEmu?: number;
    heightEmu?: number;
    name?: string;
    description?: string;
    index?: number;
  }): ExecutionResult<{ partName: string; relId: string; mimeType: string; bytesAfter: number }> {
    return this.run('docx.image.insert', request);
  }

  createHeaderFooter(request: HeaderFooterCreateRequest): ExecutionResult<HeaderFooterCreateValue> {
    return this.run('docx.headerFooter.create', request);
  }

  removeHeaderFooter(request: HeaderFooterRemoveRequest): ExecutionResult<HeaderFooterRemoveValue> {
    return this.run('docx.headerFooter.remove', request);
  }

  setSectionColumns(request: SectionColumnsRequest): ExecutionResult<SectionView> {
    return this.run('docx.section.setColumns', request);
  }

  setSectionPageNumbering(request: SectionPageNumberingRequest): ExecutionResult<SectionView> {
    return this.run('docx.section.setPageNumbering', request);
  }

  templateFill(request: DocxTemplateFillRequest): ExecutionResult<DocxTemplateFillValue> {
    return this.run('docx.template.fill', request);
  }

  crossRunReplace(request: DocxCrossRunReplaceRequest): ExecutionResult<DocxCrossRunReplaceValue> {
    return this.run('docx.text.replaceCrossRun', request);
  }

  batchExecute(request: BatchExecuteRequest): ExecutionResult<BatchResult<unknown>> {
    return this.run('docx.batch.execute', request);
  }

  private run<Req, Res>(functionId: string, request: Req): ExecutionResult<Res> {
    const operation = this.operations.get(functionId);
    if (!operation) throw new Error(`등록되지 않은 함수 ${functionId}`);
    const result = this.kernel.execute(operation as KernelOperation<Req, Res>, request, {
      recordHistory: !NO_SELF_HISTORY.has(functionId),
    });
    this.refreshUsedRef(functionId, request, result);
    return result;
  }

  /**
   * ref로 대상 객체를 실제로 바꾼 성공 실행 뒤, 그 ref의 세션 지문을 현재 구조로 갱신한다.
   * 발급 당시 지문을 유지하는 이유는 밖에서 밀린 객체를 moved로 잡기 위해서다 — 엔진이
   * 이번 요청으로 직접 바꾼 객체는 같은 객체이므로 갱신해야 연이은 ref 편집이 막히지 않는다.
   * 변경이 없는 호출(예: docx.ref.check)은 지문을 건드리지 않는다.
   *
   * 단, 대상을 제거하는 함수(문단 삭제)는 예외다 — 삭제 뒤 같은 주소에는 **다른 객체**가
   * 밀려 들어오므로, 그 새 점유자로 지문을 덮어쓰면 잃은 참조가 유효한 것처럼 바뀐다.
   * 이때는 발급 지문을 그대로 두어 다음 `ref.check`가 invalidated/moved를 판정하게 한다.
   * (배치·트랜잭션 내부 명령의 ref는 여기서 갱신되지 않는다 — 필요 시 `ref.refresh`/재판독.)
   */
  private refreshUsedRef(functionId: string, request: unknown, result: ExecutionResult<unknown>): void {
    if (!result.ok || result.meta.changedParts.length === 0) return;
    if (REF_REMOVING_FUNCTIONS.has(functionId)) return;
    const ref = (request as { ref?: unknown } | null)?.ref;
    if (typeof ref !== 'string') return;
    const summary = this.inspect().objects.find((entry) => entry.ref === ref);
    if (summary) this.references.rebind(ref, fingerprintOf(summary));
  }

  /* ---------------------------------------------------------------- */
  /* 도메인 실행 (커널이 감싼다)                                          */
  /* ---------------------------------------------------------------- */

  private applySetText(request: SetDocxTextRequest): SetDocxTextValue {
    if (typeof request.ref === 'string') {
      const parsed = this.resolveLiveRef(request.ref, ['run', 'tableCell']);
      const partName = parsed.partName;
      if (!this.pkg.has(partName)) throw new PackageError('PART_NOT_FOUND', `${partName} 파트가 이 패키지에 없다`, { partName });
      const runs = scanDocxRuns(this.pkg.xml(partName), partName);
      const loc = parsed.locator;
      const converted: SetDocxTextRequest =
        parsed.kind === 'run'
          ? {
              kind: 'paragraph',
              partName,
              paragraphIndex: Number(loc['paragraphIndex']),
              runIndex: Number(loc['runIndex']),
              text: request.text,
            }
          : {
              kind: 'tableCell',
              partName,
              table: Number(loc['table']),
              row: Number(loc['row']),
              col: Number(loc['col']),
              runIndex: Number(loc['runIndex']),
              text: request.text,
            };
      const target = resolveDocxTarget(runs, converted);
      if (target.kind === 'none') {
        throw new PackageError('TARGET_NOT_FOUND', `${target.message}(ref=${request.ref})`, {
          partName,
          details: { ref: request.ref },
        });
      }
      if (target.kind === 'many') {
        throw new PackageError('AMBIGUOUS_TARGET', `${target.count}개 런이 같은 주소를 가리킨다`, {
          partName,
          details: { ref: request.ref },
        });
      }
      return this.applyTextEditToRun(converted, target.run, partName, request.expectedText);
    }
    const partName = request.partName ?? this.bodyPartName;
    if (!this.pkg.has(partName)) throw new PackageError('PART_NOT_FOUND', `${partName} 파트가 이 패키지에 없다`, { partName });
    const runs = scanDocxRuns(this.pkg.xml(partName), partName);
    const target = resolveDocxTarget(runs, request);
    if (target.kind === 'none') throw new PackageError('TARGET_NOT_FOUND', target.message, { partName });
    if (target.kind === 'many') {
      throw new PackageError('AMBIGUOUS_TARGET', `${target.count}개 런이 같은 주소를 가리킨다`, { partName });
    }
    return this.applyTextEditToRun(request, target.run, partName, request.expectedText);
  }

  private applyTextEditToRun(
    addressRequest: SetDocxTextRequest,
    run: TextRunRecord,
    partName: string,
    expectedText?: string,
  ): SetDocxTextValue {
    if (expectedText !== undefined && run.text !== expectedText) {
      throw new PackageError('STALE_REVISION', `현재 텍스트는 "${run.text}"이고 기대값은 "${expectedText}"다`, {
        partName,
      });
    }
    const edited = applyTextEdits(this.pkg.xml(partName), [{ run, text: addressRequest.text }]);
    if (edited.results.some((result) => result.changedRange !== null)) {
      this.pkg.setXml(partName, edited.xml);
    }
    const address: DocxAddress =
      addressRequest.kind === 'paragraph'
        ? { kind: 'paragraph', partName, paragraphIndex: addressRequest.paragraphIndex ?? 0, runIndex: addressRequest.runIndex ?? 0 }
        : {
            kind: 'tableCell',
            partName,
            table: addressRequest.table ?? 0,
            row: addressRequest.row ?? 0,
            col: addressRequest.col ?? 0,
            runIndex: addressRequest.runIndex ?? 0,
          };
    return { partName, before: run.text, after: addressRequest.text, target: address };
  }

  private applyInsertParagraph(request: InsertParagraphRequest): { index: number; partName: string } {
    const xml = this.pkg.xml(this.bodyPartName);
    const before = listBodyParagraphs(xml).length;
    if (request.index !== undefined && (request.index < 0 || request.index > before)) {
      throw new PackageError('TARGET_NOT_FOUND', `문단 ${request.index}번이 없다(총 ${before}개)`, {
        partName: this.bodyPartName,
      });
    }
    let next: string;
    try {
      next = insertParagraphXml(xml, request.text, {
        ...(request.index !== undefined ? { index: request.index } : {}),
        ...(request.style !== undefined ? { style: request.style } : {}),
      });
    } catch (error) {
      throw new PackageError('INVALID_REQUEST', error instanceof Error ? error.message : String(error));
    }
    if (next === xml) throw new PackageError('INTERNAL', '문단을 삽입하지 못했다');
    this.pkg.setXml(this.bodyPartName, next);
    return { index: request.index ?? before, partName: this.bodyPartName };
  }

  private applyDeleteParagraph(request: DeleteParagraphRequest): { index: number; partName: string } {
    let partName = this.bodyPartName;
    let index = request.index;
    if (typeof request.ref === 'string') {
      const resolved = this.resolveParagraphRefTarget(request.ref);
      partName = resolved.partName;
      index = resolved.index;
    }
    if (index === undefined) throw new PackageError('INVALID_REQUEST', 'index가 필요하다');
    const xml = this.pkg.xml(partName);
    const paragraph = findParagraphXml(xml, index);
    if (!paragraph) throw new PackageError('TARGET_NOT_FOUND', `문단 ${index}번이 없다`, { partName });
    if (paragraph.hasSectionBreak) {
      throw new PackageError('UNSUPPORTED_FEATURE', '섹션 나누기가 있는 문단은 삭제할 수 없다', {
        partName,
      });
    }
    if (paragraph.hasRichContent) {
      throw new PackageError('UNSUPPORTED_FEATURE', '그림·하이퍼링크·필드가 있는 문단은 삭제할 수 없다', {
        partName,
      });
    }
    if (listBodyParagraphs(xml).length <= 1) {
      throw new PackageError('INVALID_REQUEST', '문서의 마지막 문단은 삭제할 수 없다', { partName });
    }
    const result = removeParagraphXml(xml, index);
    if (!result.removed) throw new PackageError('INTERNAL', '문단을 삭제하지 못했다');
    this.pkg.setXml(partName, result.xml);
    return { index, partName };
  }

  private applySetParagraphText(request: SetParagraphTextRequest): { index: number; before: string; after: string } {
    let partName = this.bodyPartName;
    let index = request.index;
    if (typeof request.ref === 'string') {
      const resolved = this.resolveParagraphRefTarget(request.ref);
      partName = resolved.partName;
      index = resolved.index;
    }
    if (index === undefined) throw new PackageError('INVALID_REQUEST', 'index가 필요하다');
    const xml = this.pkg.xml(partName);
    const paragraph: ParagraphRecord | null = findParagraphXml(xml, index);
    if (!paragraph) throw new PackageError('TARGET_NOT_FOUND', `문단 ${index}번이 없다`, { partName });
    if (paragraph.hasRichContent) {
      throw new PackageError('UNSUPPORTED_FEATURE', '그림·하이퍼링크·필드가 있는 문단은 통째로 바꿀 수 없다', {
        partName,
      });
    }
    const next = setParagraphTextXml(xml, paragraph, request.text);
    if (next !== xml) this.pkg.setXml(partName, next);
    return { index, before: paragraph.text, after: request.text };
  }

  /* --- R1.3 문단 서식 · 페이지 나누기 · 표 열 ----------------------- */

  private applyParagraphFormat(request: ParagraphFormatRequest): {
    partName: string;
    index: number;
    changed: boolean;
    runs: number;
  } {
    let partName = request.partName ?? this.bodyPartName;
    let index = request.index;
    if (typeof request.ref === 'string') {
      const resolved = this.resolveParagraphRefTarget(request.ref);
      partName = resolved.partName;
      index = resolved.index;
    }
    if (index === undefined) throw new PackageError('INVALID_REQUEST', 'index 또는 ref가 필요하다');
    if (!this.pkg.has(partName)) throw new PackageError('PART_NOT_FOUND', `${partName} 파트가 이 패키지에 없다`, { partName });
    const xml = this.pkg.xml(partName);
    const paragraph = listBodyParagraphs(xml).find((candidate) => candidate.index === index);
    if (!paragraph) throw new PackageError('TARGET_NOT_FOUND', `문단 ${index}번이 없다`, { partName });
    const options: DocxParagraphFormatOptions = {
      ...(request.align !== undefined ? { align: request.align } : {}),
      ...(request.styleId !== undefined ? { styleId: request.styleId } : {}),
      ...(request.fontFamily !== undefined ? { fontFamily: request.fontFamily } : {}),
      ...(request.fontSizePt !== undefined ? { fontSizePt: request.fontSizePt } : {}),
      ...(request.bold !== undefined ? { bold: request.bold } : {}),
      ...(request.italic !== undefined ? { italic: request.italic } : {}),
      ...(request.underline !== undefined ? { underline: request.underline } : {}),
      ...(request.color !== undefined ? { color: request.color } : {}),
    };
    const outcome = formatDocxParagraphInXml(xml, paragraph.range, options);
    if (outcome.changed) this.pkg.setXml(partName, outcome.xml);
    return { partName, index, changed: outcome.changed, runs: outcome.runs };
  }

  private applyPageBreakInsert(request: PageBreakInsertRequest): { partName: string; index: number; changed: boolean } {
    const xml = this.pkg.xml(this.bodyPartName);
    const outcome = insertDocxPageBreak(xml, request.index ?? null);
    if (outcome.xml !== xml) this.pkg.setXml(this.bodyPartName, outcome.xml);
    return { partName: this.bodyPartName, index: outcome.index, changed: outcome.xml !== xml };
  }

  private applyInsertTableColumn(request: TableInsertColumnRequest): { table: number; cols: number } {
    let partName = request.partName ?? this.bodyPartName;
    let tableIndex = request.table;
    if (typeof request.ref === 'string') {
      const resolved = this.resolveTableRefTarget(request.ref);
      partName = resolved.partName;
      tableIndex = resolved.tableIndex;
    }
    if (tableIndex === undefined) throw new PackageError('INVALID_REQUEST', 'table 또는 ref가 필요하다');
    if (!this.pkg.has(partName)) throw new PackageError('PART_NOT_FOUND', `${partName} 파트가 이 패키지에 없다`, { partName });
    const xml = this.pkg.xml(partName);
    const result = docxInsertTableColumn(xml, tableIndex, {
      ...(request.at !== undefined ? { at: request.at } : {}),
      ...(request.templateCol !== undefined ? { templateCol: request.templateCol } : {}),
    });
    if (result.xml !== xml) this.pkg.setXml(partName, result.xml);
    return { table: tableIndex, cols: result.cols };
  }

  private applyDeleteTableColumn(request: TableDeleteColumnRequest): { table: number; cols: number; deleted: number } {
    let partName = request.partName ?? this.bodyPartName;
    let tableIndex = request.table;
    if (typeof request.ref === 'string') {
      const resolved = this.resolveTableRefTarget(request.ref);
      partName = resolved.partName;
      tableIndex = resolved.tableIndex;
    }
    if (tableIndex === undefined) throw new PackageError('INVALID_REQUEST', 'table 또는 ref가 필요하다');
    if (!this.pkg.has(partName)) throw new PackageError('PART_NOT_FOUND', `${partName} 파트가 이 패키지에 없다`, { partName });
    const xml = this.pkg.xml(partName);
    const result = docxDeleteTableColumn(xml, tableIndex, request.col);
    if (result.xml !== xml) this.pkg.setXml(partName, result.xml);
    return { table: tableIndex, cols: result.cols, deleted: request.col };
  }

  private applySetSectionPage(request: SetSectionPageRequest): SectionView {
    const sectionIndex = request.sectionIndex ?? 1;
    const before = this.sections().find((section) => section.index === sectionIndex);
    if (!before) throw new PackageError('TARGET_NOT_FOUND', `섹션 ${sectionIndex}이 없다`, { partName: this.bodyPartName });
    const next = setSectionPageXml(this.pkg.xml(this.bodyPartName), sectionIndex, {
      ...(request.width !== undefined ? { width: request.width } : {}),
      ...(request.height !== undefined ? { height: request.height } : {}),
      ...(request.orientation !== undefined ? { orientation: request.orientation } : {}),
      ...(request.margins !== undefined ? { margins: request.margins } : {}),
    });
    if (next !== this.pkg.xml(this.bodyPartName)) this.pkg.setXml(this.bodyPartName, next);
    const after = this.sections().find((section) => section.index === sectionIndex)!;
    return after;
  }

  private applySetTableCellText(request: TableSetCellTextRequest): {
    table: number;
    row: number;
    col: number;
    before: string;
    after: string;
  } {
    let partName = this.bodyPartName;
    let tableIndex = request.table;
    if (typeof request.ref === 'string') {
      const resolved = this.resolveTableRefTarget(request.ref);
      partName = resolved.partName;
      tableIndex = resolved.tableIndex;
    }
    if (tableIndex === undefined) throw new PackageError('INVALID_REQUEST', 'table이 필요하다');
    const xml = this.pkg.xml(partName);
    const table = listTables(xml)[tableIndex];
    if (!table) throw new PackageError('TARGET_NOT_FOUND', `표 ${tableIndex}번이 없다`, { partName });
    const before = this.cellText(xml, tableIndex, request.row, request.col);
    if (before === null) {
      throw new PackageError('TARGET_NOT_FOUND', `표 ${tableIndex} row=${request.row} col=${request.col} 셀이 없다`, {
        partName,
      });
    }
    const result = docxSetTableCellText(xml, tableIndex, request.row, request.col, request.text);
    if (result.changed) this.pkg.setXml(partName, result.xml);
    return { table: tableIndex, row: request.row, col: request.col, before, after: request.text };
  }

  private cellText(xml: string, table: number, row: number, col: number): string | null {
    const record = listTables(xml)[table];
    if (!record) return null;
    const rows = docxRowRanges(xml, record.range);
    const targetRow = rows[row];
    if (!targetRow) return null;
    const cells = docxCellRanges(xml, targetRow);
    const cell = cells[col];
    if (!cell) return null;
    return scanDocxRuns(xml.slice(cell.start, cell.end), 'cell')
      .map((run) => run.text)
      .join('');
  }

  private applyInsertTableRow(request: TableInsertRowRequest): { table: number; rows: number } {
    let partName = this.bodyPartName;
    let tableIndex = request.table;
    if (typeof request.ref === 'string') {
      const resolved = this.resolveTableRefTarget(request.ref);
      partName = resolved.partName;
      tableIndex = resolved.tableIndex;
    }
    if (tableIndex === undefined) throw new PackageError('INVALID_REQUEST', 'table이 필요하다');
    const xml = this.pkg.xml(partName);
    const table = listTables(xml)[tableIndex];
    if (!table) throw new PackageError('TARGET_NOT_FOUND', `표 ${tableIndex}번이 없다`, { partName });
    const result = docxInsertTableRow(xml, tableIndex, {
      ...(request.at !== undefined ? { at: request.at } : {}),
      ...(request.templateRow !== undefined ? { templateRow: request.templateRow } : {}),
    });
    if (result.xml === xml) throw new PackageError('TARGET_NOT_FOUND', '행을 넣을 수 없는 표다', { partName });
    this.pkg.setXml(partName, result.xml);
    return { table: tableIndex, rows: result.rows };
  }

  private applyDeleteTableRow(request: TableDeleteRowRequest): { table: number; rows: number; deleted: number } {
    let partName = this.bodyPartName;
    let tableIndex = request.table;
    if (typeof request.ref === 'string') {
      const resolved = this.resolveTableRefTarget(request.ref);
      partName = resolved.partName;
      tableIndex = resolved.tableIndex;
    }
    if (tableIndex === undefined) throw new PackageError('INVALID_REQUEST', 'table이 필요하다');
    const xml = this.pkg.xml(partName);
    const table = listTables(xml)[tableIndex];
    if (!table) throw new PackageError('TARGET_NOT_FOUND', `표 ${tableIndex}번이 없다`, { partName });
    if (table.rows <= 1) throw new PackageError('INVALID_REQUEST', '표의 마지막 행은 삭제할 수 없다', { partName });
    if (request.row < 0 || request.row >= table.rows) {
      throw new PackageError('TARGET_NOT_FOUND', `row=${request.row} 행이 없다`, { partName });
    }
    const result = docxDeleteTableRow(xml, tableIndex, request.row);
    if (result.xml === xml) throw new PackageError('INTERNAL', '행을 삭제하지 못했다');
    this.pkg.setXml(partName, result.xml);
    return { table: tableIndex, rows: result.rows, deleted: request.row };
  }

  /* --- R1.1 문단 직접 편집 · split/merge --------------------------- */

  private assertNoTrackRevisions(): void {
    if (this.pkg.has('word/settings.xml') && isTrackRevisionsEnabled(this.pkg.xml('word/settings.xml'))) {
      throw new PackageError('UNSUPPORTED_FEATURE', '변경 추적이 켜져 있는 문서는 편집할 수 없다(w:trackRevisions, D-2)', {
        partName: 'word/settings.xml',
        details: { reason: 'tracked-changes' },
      });
    }
  }

  private applyEditText(request: DocxTextEditRequest): DocxTextEditValue {
    this.assertNoTrackRevisions();
    let partName = this.bodyPartName;
    let xml: string;
    let paragraphRange: ElementRange;
    let target: DocxTextEditValue['target'];
    let paragraphLabel: string;
    if (typeof request.ref === 'string') {
      const resolved = this.resolveParagraphRefTarget(request.ref);
      partName = resolved.partName;
      xml = this.pkg.xml(partName);
      paragraphRange = resolved.paragraph.range;
      target = { kind: 'paragraph', partName, paragraphIndex: resolved.index, runIndex: 0 };
      paragraphLabel = `문단 ${resolved.index}`;
    } else if (request.kind === 'paragraph') {
      if (request.paragraphIndex === undefined) throw new PackageError('INVALID_REQUEST', 'kind:paragraph에는 paragraphIndex가 필요하다');
      partName = request.partName ?? this.bodyPartName;
      xml = this.pkg.xml(partName);
      const paragraph = findParagraphXml(xml, request.paragraphIndex);
      if (!paragraph) throw new PackageError('TARGET_NOT_FOUND', `문단 ${request.paragraphIndex}번이 없다`, { partName });
      paragraphRange = paragraph.range;
      target = { kind: 'paragraph', partName, paragraphIndex: request.paragraphIndex, runIndex: 0 };
      paragraphLabel = `문단 ${request.paragraphIndex}`;
    } else if (request.kind === 'tableCell') {
      if (request.table === undefined || request.row === undefined || request.col === undefined) {
        throw new PackageError('INVALID_REQUEST', 'kind:tableCell에는 table·row·col이 필요하다');
      }
      partName = this.bodyPartName;
      xml = this.pkg.xml(partName);
      const table = listTables(xml)[request.table];
      if (!table) throw new PackageError('TARGET_NOT_FOUND', `표 ${request.table}번이 없다`, { partName });
      const row = docxRowRanges(xml, table.range)[request.row];
      if (!row) throw new PackageError('TARGET_NOT_FOUND', `표 ${request.table} row=${request.row}가 없다`, { partName });
      const cell = docxCellRanges(xml, row)[request.col];
      if (!cell) throw new PackageError('TARGET_NOT_FOUND', `표 ${request.table} row=${request.row} col=${request.col} 셀이 없다`, { partName });
      const cellParagraphs = directChildren(xml, cell, new Set(['w:p']));
      const cellParagraphIndex = request.cellParagraphIndex ?? 0;
      const paragraphRangeRaw = cellParagraphs[cellParagraphIndex];
      if (!paragraphRangeRaw) {
        throw new PackageError('TARGET_NOT_FOUND', `셀 문단 ${cellParagraphIndex}번이 없다(총 ${cellParagraphs.length}개)`, {
          partName,
          details: { table: request.table, row: request.row, col: request.col, cellParagraphIndex },
        });
      }
      paragraphRange = paragraphRangeRaw;
      target = {
        kind: 'tableCell',
        partName,
        table: request.table,
        row: request.row,
        col: request.col,
        runIndex: 0,
      };
      paragraphLabel = `표 ${request.table} row=${request.row} col=${request.col} 셀 문단 ${cellParagraphIndex}`;
    } else {
      throw new PackageError('INVALID_REQUEST', 'kind 또는 ref가 필요하다');
    }
    const outcome = editDocxParagraph(
      xml,
      paragraphRange,
      request.start,
      request.end,
      request.text,
      request.expectedText,
    );
    if (outcome.changed) this.pkg.setXml(partName, outcome.xml);
    if (target.kind === 'paragraph') target = { ...target, runIndex: outcome.runIndex };
    else target = { ...target, runIndex: outcome.runIndex };
    void paragraphLabel;
    return { partName, before: outcome.before, after: outcome.after, target };
  }

  private applySplitParagraph(request: DocxParagraphSplitRequest): DocxParagraphSplitValue {
    this.assertNoTrackRevisions();
    let partName = this.bodyPartName;
    let index = request.index;
    if (typeof request.ref === 'string') {
      const resolved = this.resolveParagraphRefTarget(request.ref);
      partName = resolved.partName;
      index = resolved.index;
    }
    if (index === undefined) throw new PackageError('INVALID_REQUEST', 'index가 필요하다');
    const xml = this.pkg.xml(partName);
    const paragraphs = listBodyParagraphs(xml);
    const paragraph = paragraphs[index];
    if (!paragraph) throw new PackageError('TARGET_NOT_FOUND', `문단 ${index}번이 없다`, { partName });
    const outcome = splitDocxParagraph(xml, paragraph, request.offset, request.expectedText);
    if (outcome.xml !== xml) this.pkg.setXml(partName, outcome.xml);
    return {
      partName,
      index,
      before: outcome.before,
      left: outcome.left,
      right: outcome.right,
      insertedIndex: index + 1,
    };
  }

  private applyMergeParagraph(request: DocxParagraphMergeRequest): DocxParagraphMergeValue {
    this.assertNoTrackRevisions();
    let partName = this.bodyPartName;
    let index = request.index;
    if (typeof request.ref === 'string') {
      const resolved = this.resolveParagraphRefTarget(request.ref);
      partName = resolved.partName;
      index = resolved.index;
    }
    if (index === undefined) throw new PackageError('INVALID_REQUEST', 'index가 필요하다');
    const xml = this.pkg.xml(partName);
    const body = docxBodyRange(xml);
    if (!body) throw new PackageError('INVALID_PACKAGE', '본문 w:body를 찾을 수 없다', { partName });
    const paragraphs = listBodyParagraphs(xml);
    const outcome = mergeDocxParagraphs(xml, body, paragraphs, index);
    if (outcome.xml !== xml) this.pkg.setXml(partName, outcome.xml);
    return {
      partName,
      index,
      beforeLeft: outcome.beforeLeft,
      beforeRight: outcome.beforeRight,
      after: outcome.after,
    };
  }

  private applySetHeaderFooterText(request: HeaderFooterTextRequest): { partName: string; before: string; after: string } {
    const sectionIndex = request.section ?? 1;
    const section = this.sections().find((candidate) => candidate.index === sectionIndex);
    if (!section) throw new PackageError('TARGET_NOT_FOUND', `섹션 ${sectionIndex}이 없다`, { partName: this.bodyPartName });
    const references = request.role === 'header' ? section.headerReferences : section.footerReferences;
    const type = request.type ?? 'default';
    // 기존 동작 유지: 지정 타입이 없으면 그 역할의 첫 참조를 쓴다(WO-0002A 계약).
    const reference = references.find((candidate) => candidate.type === type) ?? references[0];
    if (!reference || !reference.partName || !this.pkg.has(reference.partName)) {
      throw new PackageError('TARGET_NOT_FOUND', `섹션 ${sectionIndex}에 ${request.role}(${type}) 참조가 없다`, {
        partName: this.bodyPartName,
      });
    }
    const partName = reference.partName;
    const runs = scanDocxRuns(this.pkg.xml(partName), partName).filter(
      (run) => run.cell === null && run.paragraphIndex === request.paragraphIndex && run.runIndex === request.runIndex,
    );
    if (runs.length === 0) {
      throw new PackageError('TARGET_NOT_FOUND', `${partName} paragraph=${request.paragraphIndex} run=${request.runIndex} 런이 없다`, {
        partName,
      });
    }
    if (runs.length > 1) throw new PackageError('AMBIGUOUS_TARGET', `${runs.length}개 런이 같은 주소를 가리킨다`, { partName });
    const run = runs[0]!;
    if (request.expectedText !== undefined && run.text !== request.expectedText) {
      throw new PackageError('STALE_REVISION', `현재 텍스트는 "${run.text}"이다`, { partName });
    }
    const edited = applyTextEdits(this.pkg.xml(partName), [{ run, text: request.text }]);
    if (edited.results.some((result) => result.changedRange !== null)) this.pkg.setXml(partName, edited.xml);
    return { partName, before: run.text, after: request.text };
  }

  private applyReplaceImage(request: ReplaceImageRequest): { partName: string; bytesBefore: number; bytesAfter: number } {
    if (!this.pkg.has(request.partName)) {
      throw new PackageError('PART_NOT_FOUND', `${request.partName} 파트가 없다`, { partName: request.partName });
    }
    const contentType = this.pkg.contentTypeOf(request.partName);
    if (!contentType || !contentType.startsWith('image/')) {
      throw new PackageError('UNSUPPORTED_FEATURE', `${request.partName}는 이미지 파트가 아니다(${contentType ?? '타입 없음'})`, {
        partName: request.partName,
      });
    }
    const bytes = decodeBase64(request.dataBase64);
    assertImageMatchesContentType(bytes, contentType);
    const before = this.pkg.parts.get(request.partName)!.length;
    this.pkg.setPart(request.partName, bytes);
    return { partName: request.partName, bytesBefore: before, bytesAfter: bytes.length };
  }

  private applyInsertImage(request: {
    dataBase64: string;
    mimeType?: 'image/png' | 'image/jpeg';
    widthEmu?: number;
    heightEmu?: number;
    name?: string;
    description?: string;
    index?: number;
  }): { partName: string; relId: string; mimeType: string; bytesAfter: number } {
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
    while (this.pkg.has(`word/media/image${mediaIndex}.${ext}`)) mediaIndex += 1;
    const mediaPartName = `word/media/image${mediaIndex}.${ext}`;
    this.pkg.registerDefault(ext, detectedMime);
    this.pkg.setPart(mediaPartName, bytes);

    const rel = this.pkg.addRelationship(this.bodyPartName, {
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
      target: `media/image${mediaIndex}.${ext}`,
    });

    let xml = this.pkg.xml(this.bodyPartName);
    if (!/<w:document\b[^>]*\bxmlns:wp=/.test(xml)) {
      xml = xml.replace(/<w:document\b/, '<w:document xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"');
    }
    if (!/<w:document\b[^>]*\bxmlns:r=/.test(xml)) {
      xml = xml.replace(/<w:document\b/, '<w:document xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"');
    }
    let maxId = 1;
    for (const match of xml.matchAll(/\bid="(\d+)"/g)) {
      const n = Number(match[1]);
      if (Number.isFinite(n) && n > maxId) maxId = n;
    }
    const docPrId = maxId + 1;
    const cx = request.widthEmu ?? 4_572_000;
    const cy = request.heightEmu ?? 2_743_200;
    const esc = (s: string) =>
      s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');
    const picName = esc((request.name?.trim() || `Picture ${docPrId}`).slice(0, 128));
    const picDescr = esc((request.description ?? '').slice(0, 1024));
    const drawingParagraph =
      '<w:p><w:r><w:drawing>' +
      '<wp:inline distT="0" distB="0" distL="0" distR="0">' +
      `<wp:extent cx="${cx}" cy="${cy}"/>` +
      `<wp:docPr id="${docPrId}" name="${picName}" descr="${picDescr}"/>` +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      `<pic:nvPicPr><pic:cNvPr id="${docPrId}" name="${picName}"/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="${esc(rel.id)}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
      '</pic:pic>' +
      '</a:graphicData></a:graphic>' +
      '</wp:inline></w:drawing></w:r></w:p>';

    const body = docxBodyRange(xml);
    if (body === null) throw new PackageError('INVALID_PACKAGE', 'word/document.xml에 w:body가 없다', { partName: this.bodyPartName });
    let insertAt = body.innerEnd;
    if (request.index !== undefined) {
      const paragraphs = listBodyParagraphs(xml);
      if (request.index < 0 || request.index > paragraphs.length) {
        throw new PackageError('TARGET_NOT_FOUND', `문단 ${request.index}번이 없다(총 ${paragraphs.length}개)`, {
          partName: this.bodyPartName,
        });
      }
      if (request.index < paragraphs.length) {
        insertAt = paragraphs[request.index]!.range.start;
      } else {
        const sectPr = directChildren(xml, body).find((child) => child.name === 'w:sectPr');
        if (sectPr) insertAt = sectPr.start;
      }
    } else {
      const sectPr = directChildren(xml, body).find((child) => child.name === 'w:sectPr');
      if (sectPr) insertAt = sectPr.start;
    }
    const nextXml = `${xml.slice(0, insertAt)}${drawingParagraph}${xml.slice(insertAt)}`;
    this.pkg.setXml(this.bodyPartName, nextXml);
    return { partName: mediaPartName, relId: rel.id, mimeType: detectedMime, bytesAfter: bytes.length };
  }

  /* ---------------------------------------------------------------- */
  /* A303 — 머리글/바닥글 · 페이지 레이아웃                            */
  /* ---------------------------------------------------------------- */

  private headerFooterReference(
    role: 'header' | 'footer',
    type: string,
    sectionIndex: number,
  ): { relId: string; partName: string | null } | null {
    const section = this.sections().find((candidate) => candidate.index === sectionIndex);
    if (!section) return null;
    const references = role === 'header' ? section.headerReferences : section.footerReferences;
    const reference = references.find((candidate) => candidate.type === type);
    return reference ? { relId: reference.relId, partName: reference.partName } : null;
  }

  private applyHeaderFooterCreate(request: HeaderFooterCreateRequest): HeaderFooterCreateValue {
    const sectionIndex = request.section ?? 1;
    const section = this.sections().find((candidate) => candidate.index === sectionIndex);
    if (!section) {
      throw new PackageError('TARGET_NOT_FOUND', `섹션 ${sectionIndex}이 없다`, { partName: this.bodyPartName });
    }
    const type = request.type ?? 'default';
    const role = request.role;
    const existing = this.headerFooterReference(role, type, sectionIndex);
    const hadReference = existing !== null;
    if (existing && existing.partName && this.pkg.has(existing.partName)) {
      return {
        partName: existing.partName,
        role,
        type,
        section: sectionIndex,
        relId: existing.relId,
        created: false,
        reused: true,
      };
    }

    const paragraphs = request.paragraphs ?? (request.text !== undefined ? [request.text] : ['']);
    const partName = nextWordPart(this.pkg, role === 'header' ? 'header' : 'footer');
    this.pkg.setPart(
      partName,
      textBytes(buildHeaderFooterXml(role, paragraphs)),
      role === 'header' ? HEADER_CONTENT_TYPE : FOOTER_CONTENT_TYPE,
    );
    const rel = this.pkg.addRelationship(this.bodyPartName, {
      type: role === 'header' ? HEADER_REL_TYPE : FOOTER_REL_TYPE,
      target: partName.slice(partName.lastIndexOf('/') + 1),
    });
    const updated = addSectionReference(this.pkg.xml(this.bodyPartName), sectionIndex, {
      role,
      type,
      relId: rel.id,
    });
    if (!updated.added && !hadReference) {
      // 참조 자리가 없으면 만든 파트·관계도 되돌린다(부분 쓰기 금지).
      throw new PackageError('INTERNAL', `섹션 ${sectionIndex}에 ${role} 참조를 넣지 못했다`, {
        partName: this.bodyPartName,
      });
    }
    this.pkg.setXml(this.bodyPartName, updated.xml);
    return {
      partName,
      role,
      type,
      section: sectionIndex,
      relId: rel.id,
      created: true,
      reused: false,
    };
  }

  private applyHeaderFooterRemove(request: HeaderFooterRemoveRequest): HeaderFooterRemoveValue {
    const sectionIndex = request.section ?? 1;
    if (!this.sections().some((candidate) => candidate.index === sectionIndex)) {
      throw new PackageError('TARGET_NOT_FOUND', `섹션 ${sectionIndex}이 없다`, { partName: this.bodyPartName });
    }
    const type = request.type ?? 'default';
    const role = request.role;
    const reference = this.headerFooterReference(role, type, sectionIndex);
    if (!reference) {
      return { removed: false, partName: null, relId: null, section: sectionIndex, partDeleted: false };
    }
    const result = removeSectionReference(this.pkg.xml(this.bodyPartName), sectionIndex, {
      role,
      type,
      relId: reference.relId,
    });
    if (!result.removed) {
      return { removed: false, partName: reference.partName, relId: reference.relId, section: sectionIndex, partDeleted: false };
    }
    this.pkg.setXml(this.bodyPartName, result.xml);

    // 다른 섹션이 같은 관계를 쓰지 않으면 관계를 정리한다(참조 정합성).
    const stillReferenced = this.sections().some((candidate) =>
      [...candidate.headerReferences, ...candidate.footerReferences].some(
        (entry) => entry.relId === reference.relId,
      ),
    );
    if (!stillReferenced) this.pkg.removeRelationship(this.bodyPartName, reference.relId);

    let partDeleted = false;
    if (request.deletePart === true && reference.partName !== null && this.pkg.has(reference.partName)) {
      const referencedElsewhere = [...this.pkg.relationships.entries()].some(([source, rels]) =>
        rels.some((rel) => {
          if (rel.targetMode === 'External') return false;
          const target = resolveTarget(source, rel);
          return target === reference.partName;
        }),
      );
      if (!referencedElsewhere) {
        this.pkg.removePart(reference.partName);
        partDeleted = true;
      }
    }
    return {
      removed: true,
      partName: reference.partName,
      relId: reference.relId,
      section: sectionIndex,
      partDeleted,
    };
  }

  private applySectionColumns(request: SectionColumnsRequest): SectionView {
    const sectionIndex = request.sectionIndex ?? 1;
    if (!this.sections().some((section) => section.index === sectionIndex)) {
      throw new PackageError('TARGET_NOT_FOUND', `섹션 ${sectionIndex}이 없다`, { partName: this.bodyPartName });
    }
    const result = setSectionColumns(this.pkg.xml(this.bodyPartName), sectionIndex, {
      ...(request.count !== undefined ? { count: request.count } : {}),
      ...(request.space !== undefined ? { space: request.space } : {}),
      ...(request.separator !== undefined ? { separator: request.separator } : {}),
      ...(request.widths !== undefined ? { widths: request.widths } : {}),
    });
    if (result.changed) this.pkg.setXml(this.bodyPartName, result.xml);
    return this.sections().find((section) => section.index === sectionIndex)!;
  }

  private applySectionPageNumbering(request: SectionPageNumberingRequest): SectionView {
    const sectionIndex = request.sectionIndex ?? 1;
    if (!this.sections().some((section) => section.index === sectionIndex)) {
      throw new PackageError('TARGET_NOT_FOUND', `섹션 ${sectionIndex}이 없다`, { partName: this.bodyPartName });
    }
    const result = setSectionPageNumbering(this.pkg.xml(this.bodyPartName), sectionIndex, {
      ...(request.start !== undefined ? { start: request.start } : {}),
      ...(request.format !== undefined ? { format: request.format } : {}),
    });
    if (result.changed) this.pkg.setXml(this.bodyPartName, result.xml);
    return this.sections().find((section) => section.index === sectionIndex)!;
  }

  /* ---------------------------------------------------------------- */
  /* A304 — 템플릿 · Cross-run                                          */
  /* ---------------------------------------------------------------- */

  private templateParts(partName?: string): string[] {
    if (partName !== undefined) {
      if (!this.pkg.has(partName)) {
        throw new PackageError('PART_NOT_FOUND', `${partName} 파트가 없다`, { partName });
      }
      return [partName];
    }
    return [this.bodyPartName, ...this.headerFooterParts()];
  }

  templateInspect(request: DocxTemplateInspectRequest = {}): DocxTemplateInspectValue {
    const byKey = new Map<string, { key: string; count: number; locations: Array<Record<string, unknown>> }>();
    const parts: string[] = [];
    for (const partName of this.templateParts(request.partName)) {
      parts.push(partName);
      const runs = scanDocxRuns(this.pkg.xml(partName), partName);
      const tokens = scanTemplateTokens(runs, {
        ...(request.open !== undefined ? { open: request.open } : {}),
        ...(request.close !== undefined ? { close: request.close } : {}),
      });
      for (const token of tokens) {
        const entry = byKey.get(token.key) ?? { key: token.key, count: 0, locations: [] };
        entry.count += token.count;
        for (const location of token.locations) {
          entry.locations.push({ partName: location.partName, paragraphIndex: location.paragraphIndex, runIndex: location.runIndex, cell: location.cell, offset: location.offset });
        }
        byKey.set(token.key, entry);
      }
    }
    return { tokens: [...byKey.values()].sort((a, b) => (a.key < b.key ? -1 : 1)), parts };
  }

  private applyTemplateFill(request: DocxTemplateFillRequest): DocxTemplateFillValue {
    const filled: DocxTemplateFillValue['filled'] = [];
    const missing = new Set<string>();
    const found = new Set<string>();
    const partsBefore = digestParts(this.pkg.parts);
    for (const partName of this.templateParts(request.partName)) {
      const xml = this.pkg.xml(partName);
      const runs = scanDocxRuns(xml, partName);
      for (const token of scanTemplateTokens(runs, {
        ...(request.open !== undefined ? { open: request.open } : {}),
        ...(request.close !== undefined ? { close: request.close } : {}),
      })) found.add(token.key);
      const result = fillTemplate(xml, runs, request.values, {
        ...(request.open !== undefined ? { open: request.open } : {}),
        ...(request.close !== undefined ? { close: request.close } : {}),
        ...(request.missing !== undefined ? { missing: request.missing } : {}),
      });
      if (result.xml !== xml) this.pkg.setXml(partName, result.xml);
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

  private applyCrossRunReplace(request: DocxCrossRunReplaceRequest): DocxCrossRunReplaceValue {
    const parts = this.templateParts(request.partName);
    const replacements: DocxCrossRunReplaceValue['replacements'] = [];
    const partsBefore = digestParts(this.pkg.parts);
    for (const partName of parts) {
      const xml = this.pkg.xml(partName);
      const runs = scanDocxRuns(xml, partName);
      const result = replaceAcrossRuns(xml, runs, request.find, request.replace, {
        ...(request.caseSensitive !== undefined ? { caseSensitive: request.caseSensitive } : {}),
        ...(request.maxReplacements !== undefined ? { maxReplacements: request.maxReplacements } : {}),
      });
      if (result.xml !== xml) this.pkg.setXml(partName, result.xml);
      for (const entry of result.replacements) {
        replacements.push({
          partName: entry.partName,
          paragraphIndex: entry.paragraphIndex,
          runIndex: entry.runIndex,
          offset: entry.offset,
          before: entry.before,
          after: entry.after,
          runSpan: entry.runSpan,
        });
      }
    }
    const diff = diffPartDigests(partsBefore, digestParts(this.pkg.parts));
    return { replacements, partsChanged: [...diff.added, ...diff.removed, ...diff.changed].sort() };
  }

  /* ---------------------------------------------------------------- */
  /* A305 — 배치                                                        */
  /* ---------------------------------------------------------------- */

  private batchPart(functionId: string, request: Record<string, unknown>): string | null {
    if (functionId === 'docx.headerFooter.setText') {
      const role = request['role'] === 'footer' ? 'footer' : 'header';
      const type = typeof request['type'] === 'string' ? (request['type'] as string) : 'default';
      const section = typeof request['section'] === 'number' ? (request['section'] as number) : 1;
      return this.headerFooterReference(role, type, section)?.partName ?? null;
    }
    if (functionId === 'docx.image.replace' && typeof request['partName'] === 'string') {
      return request['partName'] as string;
    }
    if (functionId === 'docx.template.fill' || functionId === 'docx.text.replaceCrossRun') {
      if (typeof request['partName'] === 'string') return request['partName'] as string;
      return this.bodyPartName;
    }
    if (functionId === 'docx.headerFooter.create' || functionId === 'docx.headerFooter.remove') {
      return this.bodyPartName;
    }
    return this.bodyPartName;
  }

  private batchKeys(entry: KernelBatchEntry, scope: 'object' | 'part'): string[] {
    const request = (entry.request ?? {}) as Record<string, unknown>;
    const part = this.batchPart(entry.functionId, request);
    if (scope === 'part') return part ? [`part:${part}`] : [];
    const keys: string[] = [];
    const num = (key: string): number | undefined =>
      typeof request[key] === 'number' ? (request[key] as number) : undefined;
    if (entry.functionId.startsWith('docx.paragraph.') || entry.functionId === 'docx.text.set') {
      const paragraphIndex = num('paragraphIndex');
      const runIndex = num('runIndex');
      if (paragraphIndex !== undefined) keys.push(`paragraph:${part ?? ''}:${paragraphIndex}`);
      if (paragraphIndex !== undefined && runIndex !== undefined) {
        keys.push(`run:${part ?? ''}:${paragraphIndex}:${runIndex}`);
      }
    }
    if (entry.functionId.startsWith('docx.table.') && num('table') !== undefined) {
      keys.push(`table:${part ?? ''}:${num('table')}`);
      if (num('row') !== undefined && num('col') !== undefined) {
        keys.push(`cell:${part ?? ''}:${num('table')}:${num('row')}:${num('col')}`);
      }
    }
    if (entry.functionId.startsWith('docx.section.') && num('sectionIndex') !== undefined) {
      keys.push(`section:${num('sectionIndex')}`);
    }
    if (entry.functionId.startsWith('docx.headerFooter.')) {
      keys.push(`headerFooter:${part ?? ''}:${String(request['role'] ?? '*')}:${String(request['type'] ?? 'default')}`);
    }
    if (entry.functionId === 'docx.paragraph.format' && num('index') !== undefined) {
      keys.push(`paragraph:${part ?? ''}:${num('index')}`);
    }
    if (entry.functionId === 'docx.pageBreak.insert') keys.push(`paragraph-structure:${part ?? ''}`);
    if (entry.functionId === 'docx.template.fill') keys.push('template:docx');
    if (entry.functionId === 'docx.image.replace' && part) keys.push(`image:${part}`);
    return keys.length > 0 ? keys : [`op:${entry.operationId}`];
  }

  private applyBatchExecute(request: BatchExecuteRequest): BatchResult<unknown> {
    const atomicity = request.atomicity ?? 'all-or-nothing';
    const conflictScope = request.conflictScope ?? 'object';
    const entries: KernelBatchEntry[] = request.operations.map((operation, index) => {
      const registered = this.operations.get(operation.functionId);
      if (!registered) {
        throw new PackageError('UNSUPPORTED_FEATURE', `${operation.functionId} 함수는 이 엔진 버전에 없다`, {
          details: { operationIndex: index },
        });
      }
      if (operation.functionId.startsWith('docx.batch.') || operation.functionId.startsWith('docx.transaction.')) {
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
        functionId: 'docx.batch.execute',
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

  private applyTransactionApply(request: TransactionApplyRequest): TransactionApplyValue {
    const operation = this.operations.get(request.functionId);
    if (!operation) {
      throw new PackageError('UNSUPPORTED_FEATURE', `${request.functionId} 함수는 이 엔진 버전에 없다`);
    }
    if (request.functionId.startsWith('docx.transaction.') || request.functionId.startsWith('docx.batch.')) {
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

  transactionBegin(): TransactionStatus {
    return this.transactions.begin();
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

  private canonicalReference(resolved: ResolvedObjectReference): string | null {
    return resolved.found ? resolved.ref : null;
  }

  /**
   * ref 정적 검증(허용 kind·docx 포맷)과 현재 문서 기준 생존 판정(R1.1).
   *  - 장부 지문 valid → 진행
   *  - moved → STALE_REVISION + details{ref, canonicalRef, status:'moved', reason:'index-shifted'}
   *  - invalidated → TARGET_NOT_FOUND + details{ref, status:'invalidated', reason}
   *  - 장부 무지문(unknown-reference) → 주소 해석만: found면 진행, not found면 TARGET_NOT_FOUND{ref}
   */
  private resolveLiveRef(ref: string, allowedKinds: readonly string[]): NonNullable<ReturnType<typeof parseObjectRef>> {
    const parsed = parseObjectRef(ref);
    if (!parsed || parsed.format !== 'docx' || !allowedKinds.includes(parsed.kind)) {
      throw new PackageError('INVALID_REQUEST', `허용되지 않는 참조다: ${ref}`, {
        details: { violations: [{ path: 'ref', message: '허용되지 않는 참조다' }] },
      });
    }
    const check = this.referenceCheck(ref);
    if (check.status === 'valid') return parsed;
    if (check.status === 'moved') {
      const canonical = check.canonicalRef ?? null;
      // 호출자가 갱신 ref로 바로 재시도할 수 있게 세션 장부를 새 주소로 되돌린다(문서는 그대로).
      if (canonical) {
        const summary = this.inspect().objects.find((entry) => entry.ref === canonical);
        if (summary) this.references.rebind(ref, fingerprintOf(summary));
      }
      throw new PackageError('STALE_REVISION', `참조 대상이 이동했다: ${ref} → ${canonical ?? ''}`, {
        details: { ref, canonicalRef: canonical, status: 'moved', reason: 'index-shifted' },
      });
    }
    if (check.reason === 'unknown-reference') {
      if (check.found) return parsed;
      throw new PackageError('TARGET_NOT_FOUND', `참조 대상을 찾을 수 없다: ${ref}`, { details: { ref } });
    }
    throw new PackageError('TARGET_NOT_FOUND', `참조 대상을 찾을 수 없다: ${ref} (${check.reason ?? 'not-found'})`, {
      details: { ref, status: 'invalidated', reason: check.reason ?? 'not-found' },
    });
  }

  private resolveParagraphRefTarget(ref: string): { partName: string; index: number; paragraph: ParagraphRecord } {
    const parsed = this.resolveLiveRef(ref, ['paragraph']);
    const partName = parsed.partName;
    if (!this.pkg.has(partName)) {
      throw new PackageError('TARGET_NOT_FOUND', `참조 파트가 없다: ${partName}`, { details: { ref } });
    }
    const index = Number(parsed.locator['paragraphIndex']);
    const paragraph = listBodyParagraphs(this.pkg.xml(partName)).find((candidate) => candidate.index === index);
    if (!paragraph) {
      throw new PackageError('TARGET_NOT_FOUND', `참조 문단 ${index}번이 없다`, { details: { ref } });
    }
    return { partName, index, paragraph };
  }

  private resolveTableRefTarget(ref: string): { partName: string; tableIndex: number } {
    const parsed = this.resolveLiveRef(ref, ['table']);
    const partName = parsed.partName;
    const tableIndex = Number(parsed.locator['table']);
    const table = this.pkg.has(partName) ? listTables(this.pkg.xml(partName))[tableIndex] : undefined;
    if (!table) {
      throw new PackageError('TARGET_NOT_FOUND', `참조 표 ${tableIndex}번이 없다`, { details: { ref } });
    }
    return { partName, tableIndex };
  }

  referenceCheck(ref: string): ObjectReferenceCheck {
    return checkReference({
      ref,
      revision: this.revision.revision,
      resolve: (value) => this.resolveReference(value),
      objects: () => this.inspect().objects,
      canonicalRef: (resolved) => this.canonicalReference(resolved),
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

  capabilityInventory(): DocxCapabilityInventoryValue {
    return {
      contractVersion: CONTRACT_VERSION,
      format: 'docx',
      functions: DOCX_FUNCTIONS.map((entry) => ({
        functionId: entry.identity.functionId,
        displayName: entry.identity.displayName,
        preservation: entry.preservation,
      })),
      capability: {
        preservation: DOCX_CAPABILITY.preservation,
        creates: DOCX_CAPABILITY.creates,
        supports: DOCX_CAPABILITY.supports.map((entry) => entry.feature),
        preserves: DOCX_CAPABILITY.preserves.map((entry) => entry.feature),
      },
      unsupported: { policy: DOCX_UNSUPPORTED.policy, known: DOCX_UNSUPPORTED.known },
      transaction: true,
      batch: true,
      undoRedo: true,
      references: 'lifecycle',
    };
  }

  /* ---------------------------------------------------------------- */
  /* 내보내기·검증                                                     */
  /* ---------------------------------------------------------------- */

  export(): Promise<Uint8Array> {
    return Promise.resolve(this.kernel.exportBytes());
  }

  save(): Uint8Array {
    return this.kernel.exportBytes();
  }

  validate(): PackageValidation {
    return this.store.validate();
  }

  inspect(): DocumentInventory {
    const objects: ObjectSummary[] = [];
    for (const paragraph of this.paragraphs()) {
      objects.push({
        object: {
          partName: this.bodyPartName,
          kind: 'paragraph',
          locator: { paragraphIndex: paragraph.index },
        },
        text: paragraph.text,
        ref: paragraph.ref,
        attributes: {
          style: paragraph.style,
          sectionBreak: paragraph.hasSectionBreak,
        },
      });
    }
    for (const table of this.tablesForInventory()) {
      objects.push({
        object: {
          partName: this.bodyPartName,
          kind: 'table',
          locator: { table: table.index },
        },
        // 표는 objectId가 없으므로 구조 요약(행·열 수 + 첫 셀 텍스트)이 지문의 신원이다(m-1).
        // 앞에 다른 표가 생기면 `table=0` ref는 새 표를 valid로 보지 않고 moved/invalidated로 판정된다.
        text: table.summary,
        ref: objectRef('docx', {
          partName: this.bodyPartName,
          kind: 'table',
          locator: { table: table.index },
        }),
        attributes: { rows: table.rows, cols: table.cols, firstCellText: table.firstCellText },
      });
    }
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
        ref: objectRef('docx', {
          partName: run.partName,
          kind: run.cell ? 'tableCell' : 'run',
          locator,
        }),
      });
    }
    for (const section of this.sections()) {
      objects.push({
        object: {
          partName: this.bodyPartName,
          kind: 'section',
          locator: { sectionIndex: section.index },
        },
        ref: section.ref,
        attributes: {
          orientation: section.pageSize?.orientation ?? null,
          width: section.pageSize?.width ?? null,
          height: section.pageSize?.height ?? null,
        },
      });
    }
    for (const entry of this.headerFooters()) {
      objects.push({
        object: {
          partName: entry.partName,
          kind: 'headerFooter',
          locator: { role: entry.role, type: entry.type },
        },
        text: entry.text,
        ref: entry.ref,
      });
    }
    for (const image of this.images()) {
      objects.push({
        object: { partName: image.partName, kind: 'image', locator: { partName: image.partName } },
        ref: image.ref,
        attributes: { bytes: image.bytes, contentType: image.contentType ?? null },
      });
    }
    this.references.rememberAll(objects);
    return {
      identity: this.identity,
      revision: this.revision,
      format: 'docx',
      parts: this.pkg.manifest(),
      objects,
      validation: this.validate(),
      unsupported: this.unsupportedFeatures(),
    };
  }

  private tablesForInventory(): Array<{ index: number; rows: number; cols: number; firstCellText: string; summary: string }> {
    const xml = this.pkg.xml(this.bodyPartName);
    return listTables(xml).map((table) => ({ index: table.index, ...docxTableStructure(xml, table) }));
  }

  unsupportedFeatures(): UnsupportedFeatureReport[] {
    const reports: UnsupportedFeatureReport[] = [];
    const hasPrefix = (prefix: string) => [...this.pkg.parts.keys()].some((name) => name.startsWith(prefix));
    if (hasPrefix('word/footnotes')) {
      reports.push(unsupportedFeature('footnote.text', { detail: '각주 파트는 보존되며 편집 대상이 아니다' }));
    }
    if (hasPrefix('word/comments')) {
      reports.push(unsupportedFeature('comment.text', { detail: '주석 파트는 보존되며 편집 대상이 아니다' }));
    }
    if (hasPrefix('word/media/')) {
      reports.push(unsupportedFeature('media.image', { detail: '이미지는 바이트 그대로 보존된다(교체는 명시적 요청 시에만)' }));
    }
    if (hasPrefix('customXml/')) {
      reports.push(unsupportedFeature('customXml.item', { detail: 'customXml 파트는 보존된다' }));
    }
    if (hasPrefix('word/numbering')) {
      reports.push(unsupportedFeature('numbering.definition', { detail: '번호매기기 정의는 보존된다' }));
    }
    if (hasPrefix('word/styles')) {
      reports.push(unsupportedFeature('style.definition', { detail: '스타일 정의는 보존되며 편집 대상이 아니다' }));
    }
    if ([...this.pkg.parts.keys()].some((name) => name.toLowerCase().endsWith('vbaproject.bin'))) {
      reports.push(unsupportedFeature('macro.vbaProject', { detail: '매크로는 실행하지 않으며 식별만 한다' }));
    }
    if (this.pkg.parts.has('EncryptedPackage') || this.pkg.parts.has('EncryptionInfo')) {
      reports.push(unsupportedFeature('encrypted.package', { detail: '암호화된 OOXML은 열지 않는다', action: 'blocked' }));
    }
    return reports;
  }

  async execute<Res = unknown>(command: OfficeCommand): Promise<ExecutionResult<Res>> {
    const operation = this.operations.get(command.functionId);
    if (!operation) {
      return this.runUnknown<Res>(command);
    }
    const previousHistory = this.pendingHistory;
    this.pendingHistory = command.history;
    try {
      const result = this.kernel.execute(operation as KernelOperation<unknown, Res>, command.request, {
        ...(command.expectedRevision ? { expectedRevision: command.expectedRevision } : {}),
        recordHistory: !NO_SELF_HISTORY.has(command.functionId),
        ...(command.history ? { history: command.history } : {}),
      });
      this.refreshUsedRef(command.functionId, command.request, result);
      return result;
    } finally {
      this.pendingHistory = previousHistory;
    }
  }

  private runUnknown<Res>(command: OfficeCommand): ExecutionResult<Res> {
    return {
      ok: false,
      error: {
        code: 'UNSUPPORTED_FEATURE',
        message: `${command.functionId} 함수는 이 엔진 버전에 없다`,
        recoverable: false,
      },
      meta: {
        functionId: command.functionId,
        functionVersion: FUNCTION_VERSION,
        documentType: 'docx',
        revisionBefore: this.revision.revision,
        revisionAfter: this.revision.revision,
        bytesBefore: this.revision.byteLength,
        bytesAfter: this.revision.byteLength,
        durationMs: 0,
        changedParts: [],
        unsupported: this.unsupportedFeatures(),
      },
    };
  }

  private buildOperations(): Map<string, KernelOperation<unknown, unknown>> {
    const operations: Array<KernelOperation<unknown, unknown>> = [
      {
        functionId: 'docx.text.set',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_TEXT_SET_V2_INPUT_SCHEMA,
        checkRequest: (request) =>
          checkDocxRefRequest(request as Record<string, unknown>, DOCX_REF_RULE_TEXT_SET),
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applySetText(request as SetDocxTextRequest),
      },
      {
        functionId: 'docx.paragraph.list',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_PARAGRAPH_LIST_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: () => ({ paragraphs: this.paragraphs() }),
      },
      {
        functionId: 'docx.paragraph.insert',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_PARAGRAPH_INSERT_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyInsertParagraph(request as InsertParagraphRequest),
      },
      {
        functionId: 'docx.paragraph.delete',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_PARAGRAPH_DELETE_V2_INPUT_SCHEMA,
        checkRequest: (request) =>
          checkDocxRefRequest(request as Record<string, unknown>, DOCX_REF_RULE_PARAGRAPH_INDEX),
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyDeleteParagraph(request as DeleteParagraphRequest),
      },
      {
        functionId: 'docx.paragraph.setText',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_PARAGRAPH_SET_TEXT_V2_INPUT_SCHEMA,
        checkRequest: (request) =>
          checkDocxRefRequest(request as Record<string, unknown>, DOCX_REF_RULE_PARAGRAPH_INDEX),
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applySetParagraphText(request as SetParagraphTextRequest),
      },
      {
        functionId: 'docx.section.inspect',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_SECTION_INSPECT_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: () => ({ sections: this.sections() }),
      },
      {
        functionId: 'docx.section.setPage',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_SECTION_SET_PAGE_INPUT_SCHEMA,
        checkRequest: (request) => {
          const value = request as SetSectionPageRequest;
          const hasField =
            value.width !== undefined ||
            value.height !== undefined ||
            value.orientation !== undefined ||
            value.margins !== undefined;
          return hasField
            ? { ok: true, violations: [] }
            : { ok: false, violations: [{ path: '(root)', message: '바꿀 페이지 속성이 하나 필요하다' }] };
        },
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applySetSectionPage(request as SetSectionPageRequest),
      },
      {
        functionId: 'docx.table.setCellText',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_TABLE_SET_CELL_TEXT_V2_INPUT_SCHEMA,
        checkRequest: (request) =>
          checkDocxRefRequest(request as Record<string, unknown>, DOCX_REF_RULE_TABLE),
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applySetTableCellText(request as TableSetCellTextRequest),
      },
      {
        functionId: 'docx.table.insertRow',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_TABLE_INSERT_ROW_V2_INPUT_SCHEMA,
        checkRequest: (request) =>
          checkDocxRefRequest(request as Record<string, unknown>, DOCX_REF_RULE_TABLE),
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyInsertTableRow(request as TableInsertRowRequest),
      },
      {
        functionId: 'docx.table.deleteRow',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_TABLE_DELETE_ROW_V2_INPUT_SCHEMA,
        checkRequest: (request) =>
          checkDocxRefRequest(request as Record<string, unknown>, DOCX_REF_RULE_TABLE),
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyDeleteTableRow(request as TableDeleteRowRequest),
      },
      {
        functionId: 'docx.headerFooter.inspect',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_HEADER_FOOTER_INSPECT_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: () => ({ entries: this.headerFooters() }),
      },
      {
        functionId: 'docx.headerFooter.setText',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_HEADER_FOOTER_SET_TEXT_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applySetHeaderFooterText(request as HeaderFooterTextRequest),
      },
      {
        functionId: 'docx.image.inspect',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_IMAGE_INSPECT_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: () => ({ images: this.images() }),
      },
      {
        functionId: 'docx.image.replace',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_IMAGE_REPLACE_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyReplaceImage(request as ReplaceImageRequest),
      },
      {
        functionId: 'docx.image.insert',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_IMAGE_INSERT_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) =>
          this.applyInsertImage(
            request as {
              dataBase64: string;
              mimeType?: 'image/png' | 'image/jpeg';
              widthEmu?: number;
              heightEmu?: number;
              name?: string;
              description?: string;
              index?: number;
            },
          ),
      },
      {
        functionId: 'docx.headerFooter.create',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_HEADER_FOOTER_CREATE_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyHeaderFooterCreate(request as HeaderFooterCreateRequest),
      },
      {
        functionId: 'docx.headerFooter.remove',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_HEADER_FOOTER_REMOVE_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyHeaderFooterRemove(request as HeaderFooterRemoveRequest),
      },
      {
        functionId: 'docx.section.setColumns',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_SECTION_COLUMNS_INPUT_SCHEMA,
        checkRequest: (request) => {
          const value = request as SectionColumnsRequest;
          const hasField =
            value.count !== undefined ||
            value.space !== undefined ||
            value.separator !== undefined ||
            value.widths !== undefined;
          return hasField
            ? { ok: true, violations: [] }
            : { ok: false, violations: [{ path: '(root)', message: '바꿀 단 설정이 하나 필요하다' }] };
        },
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applySectionColumns(request as SectionColumnsRequest),
      },
      {
        functionId: 'docx.section.setPageNumbering',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_SECTION_PAGE_NUMBERING_INPUT_SCHEMA,
        checkRequest: (request) => {
          const value = request as SectionPageNumberingRequest;
          const hasField = value.start !== undefined || value.format !== undefined;
          return hasField
            ? { ok: true, violations: [] }
            : { ok: false, violations: [{ path: '(root)', message: '페이지 번호 설정이 하나 필요하다' }] };
        },
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applySectionPageNumbering(request as SectionPageNumberingRequest),
      },
      {
        functionId: 'docx.template.inspect',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_TEMPLATE_INSPECT_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.templateInspect(request as DocxTemplateInspectRequest),
      },
      {
        functionId: 'docx.template.fill',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_TEMPLATE_FILL_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyTemplateFill(request as DocxTemplateFillRequest),
      },
      {
        functionId: 'docx.text.replaceCrossRun',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_CROSS_RUN_REPLACE_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyCrossRunReplace(request as DocxCrossRunReplaceRequest),
      },
      {
        functionId: 'docx.render.inspect',
        functionVersion: FUNCTION_VERSION,
        mutates: false,
        inputSchema: DOCX_RENDER_INSPECT_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => docxRenderInspect(this.pkg, this.mainPart, request as DocxRenderInspectRequest),
      },
      {
        functionId: 'docx.batch.execute',
        functionVersion: FUNCTION_VERSION,
        inputSchema: BATCH_EXECUTE_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyBatchExecute(request as BatchExecuteRequest),
      },
      {
        functionId: 'docx.transaction.begin',
        functionVersion: FUNCTION_VERSION,
        inputSchema: EMPTY_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: () => this.transactionBegin(),
      },
      {
        functionId: 'docx.transaction.apply',
        functionVersion: FUNCTION_VERSION,
        inputSchema: TRANSACTION_APPLY_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyTransactionApply(request as TransactionApplyRequest),
      },
      {
        functionId: 'docx.transaction.commit',
        functionVersion: FUNCTION_VERSION,
        inputSchema: TRANSACTION_ID_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.transactionCommit(request as TransactionIdRequest),
      },
      {
        functionId: 'docx.transaction.abort',
        functionVersion: FUNCTION_VERSION,
        inputSchema: TRANSACTION_ID_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.transactionAbort(request as TransactionIdRequest),
      },
      {
        functionId: 'docx.transaction.status',
        functionVersion: FUNCTION_VERSION,
        inputSchema: TRANSACTION_STATUS_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.transactionStatus(request as { transactionId?: string }),
      },
      {
        functionId: 'docx.history.undo',
        functionVersion: FUNCTION_VERSION,
        inputSchema: EMPTY_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: () => this.undo(),
      },
      {
        functionId: 'docx.history.redo',
        functionVersion: FUNCTION_VERSION,
        inputSchema: EMPTY_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: () => this.redo(),
      },
      {
        functionId: 'docx.history.state',
        functionVersion: FUNCTION_VERSION,
        inputSchema: EMPTY_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: () => this.historyState(),
      },
      {
        functionId: 'docx.ref.check',
        functionVersion: FUNCTION_VERSION,
        inputSchema: REF_CHECK_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.referenceCheck((request as { ref: string }).ref),
      },
      {
        functionId: 'docx.ref.refresh',
        functionVersion: FUNCTION_VERSION,
        inputSchema: REF_CHECK_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.referenceRefresh((request as { ref: string }).ref),
      },
      {
        functionId: 'docx.capability.inventory',
        functionVersion: FUNCTION_VERSION,
        inputSchema: CAPABILITY_INVENTORY_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: () => this.capabilityInventory(),
      },
      {
        functionId: 'docx.text.edit',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_TEXT_EDIT_INPUT_SCHEMA,
        checkRequest: (request) => checkDocxTextEditRequest(request as Record<string, unknown>),
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyEditText(request as DocxTextEditRequest),
      },
      {
        functionId: 'docx.paragraph.split',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_PARAGRAPH_SPLIT_INPUT_SCHEMA,
        checkRequest: (request) =>
          checkDocxRefRequest(request as Record<string, unknown>, DOCX_REF_RULE_PARAGRAPH_INDEX),
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applySplitParagraph(request as DocxParagraphSplitRequest),
      },
      {
        functionId: 'docx.paragraph.merge',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_PARAGRAPH_MERGE_INPUT_SCHEMA,
        checkRequest: (request) =>
          checkDocxRefRequest(request as Record<string, unknown>, DOCX_REF_RULE_PARAGRAPH_INDEX),
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyMergeParagraph(request as DocxParagraphMergeRequest),
      },
      {
        functionId: 'docx.paragraph.format',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_PARAGRAPH_FORMAT_INPUT_SCHEMA,
        checkRequest: (request) => {
          const value = (request ?? {}) as Record<string, unknown>;
          const violations: Array<{ path: string; message: string }> = [];
          if (value['ref'] !== undefined && value['index'] !== undefined) {
            violations.push({ path: 'ref', message: 'ref와 index를 함께 지정할 수 없다' });
          }
          if (value['ref'] === undefined && value['index'] === undefined) {
            violations.push({ path: '(root)', message: 'index 또는 ref가 필요하다' });
          }
          const formatKeys = ['align', 'styleId', 'fontFamily', 'fontSizePt', 'bold', 'italic', 'underline', 'color'];
          if (!formatKeys.some((key) => value[key] !== undefined)) {
            violations.push({ path: '(root)', message: '바꿀 서식 필드가 하나 필요하다' });
          }
          return { ok: violations.length === 0, violations };
        },
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyParagraphFormat(request as ParagraphFormatRequest),
      },
      {
        functionId: 'docx.pageBreak.insert',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_PAGE_BREAK_INSERT_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyPageBreakInsert((request ?? {}) as PageBreakInsertRequest),
      },
      {
        functionId: 'docx.table.insertColumn',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_TABLE_INSERT_COLUMN_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyInsertTableColumn(request as TableInsertColumnRequest),
      },
      {
        functionId: 'docx.table.deleteColumn',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_TABLE_DELETE_COLUMN_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyDeleteTableColumn(request as TableDeleteColumnRequest),
      },
    ];
    // A504 — 카탈로그의 입력 스키마 id를 등록된 연산에 붙인다(실행 스키마 = export 스키마).
    const schemaIds = new Map(DOCX_FUNCTIONS.map((entry) => [entry.identity.functionId, entry.inputSchemaId]));
    for (const entry of operations) {
      const schemaId = schemaIds.get(entry.functionId);
      if (schemaId === undefined) throw new Error(`카탈로그에 없는 연산: ${entry.functionId}`);
      entry.schemaId = schemaId;
    }
    return new Map(operations.map((operation) => [operation.functionId, operation]));
  }

  /**
   * 함수 인벤토리 (A502) — 이 엔진이 받아들이는 함수와 실제 입력 스키마.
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
        run.runIndex === (request.runIndex ?? -1),
    );
  } else {
    const cellRuns = runs.filter(
      (run) =>
        run.cell !== null &&
        run.cell.table === (request.table ?? -1) &&
        run.cell.row === (request.row ?? -1) &&
        run.cell.col === (request.col ?? -1),
    );
    candidates = cellRuns.filter((_, index) => index === (request.runIndex ?? -1));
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

/* ── R1.1 /input@2 checkRequest — 정적 규칙(2차 방어 + 의미 검증) ──────── */

interface DocxRefRule {
  readonly allowedKinds: readonly string[];
  readonly locatorKeys: Readonly<Record<string, readonly string[]>>;
  readonly addressFields: readonly string[];
  readonly requiredWithoutRef: readonly string[];
}

const DOCX_REF_RULE_TEXT_SET: DocxRefRule = {
  allowedKinds: ['run', 'tableCell'],
  locatorKeys: {
    run: ['paragraphIndex', 'runIndex'],
    tableCell: ['table', 'row', 'col', 'runIndex'],
  },
  addressFields: ['kind', 'runIndex', 'paragraphIndex', 'table', 'row', 'col', 'partName'],
  requiredWithoutRef: ['kind', 'runIndex'],
};

const DOCX_REF_RULE_PARAGRAPH_INDEX: DocxRefRule = {
  allowedKinds: ['paragraph'],
  locatorKeys: { paragraph: ['paragraphIndex'] },
  addressFields: ['index'],
  requiredWithoutRef: ['index'],
};

const DOCX_REF_RULE_TABLE: DocxRefRule = {
  allowedKinds: ['table'],
  locatorKeys: { table: ['table'] },
  addressFields: ['table', 'partName'],
  requiredWithoutRef: ['table'],
};

function checkDocxRefRequest(
  request: Record<string, unknown>,
  rule: DocxRefRule,
): { ok: boolean; violations: Array<{ path: string; message: string }> } {
  const violations: Array<{ path: string; message: string }> = [];
  const ref = request['ref'];
  if (ref !== undefined) {
    for (const field of rule.addressFields) {
      if (request[field] !== undefined) {
        violations.push({ path: 'ref', message: `ref와 주소 필드(${field})를 함께 지정할 수 없다` });
      }
    }
    const parsed = typeof ref === 'string' ? parseObjectRef(ref) : null;
    if (!parsed) {
      violations.push({ path: 'ref', message: 'ref를 해석할 수 없다' });
      return { ok: false, violations };
    }
    if (parsed.format !== 'docx') {
      violations.push({ path: 'ref', message: 'docx 포맷 참조가 아니다' });
      return { ok: false, violations };
    }
    if (!rule.allowedKinds.includes(parsed.kind)) {
      violations.push({ path: 'ref', message: `허용되지 않는 참조 kind다: ${parsed.kind}` });
      return { ok: false, violations };
    }
    for (const key of rule.locatorKeys[parsed.kind] ?? []) {
      const value = parsed.locator[key];
      if (typeof value !== 'number' || !Number.isInteger(value) || value < 0) {
        violations.push({ path: `ref.locator.${key}`, message: `locator.${key}가 0 이상의 정수가 아니다` });
      }
    }
    const locatorPart = parsed.locator['partName'];
    if (locatorPart !== undefined && locatorPart !== parsed.partName) {
      violations.push({ path: 'ref.locator.partName', message: 'locator.partName이 참조 파트 이름과 다르다' });
    }
    return { ok: violations.length === 0, violations };
  }
  for (const field of rule.requiredWithoutRef) {
    if (request[field] === undefined) {
      violations.push({ path: field, message: `ref가 없으면 ${field}가 필요하다` });
    }
  }
  return { ok: violations.length === 0, violations };
}

/** `docx.text.edit` 정적 검증 — ref형이면 docx paragraph ref만·주소 필드 부재, 주소형이면 필수 주소. */
function checkDocxTextEditRequest(request: Record<string, unknown>): {
  ok: boolean;
  violations: Array<{ path: string; message: string }>;
} {
  const violations: Array<{ path: string; message: string }> = [];
  const ref = request['ref'];
  if (ref !== undefined) {
    for (const field of ['kind', 'paragraphIndex', 'table', 'row', 'col', 'cellParagraphIndex', 'partName']) {
      if (request[field] !== undefined) {
        violations.push({ path: 'ref', message: `ref와 주소 필드(${field})를 함께 지정할 수 없다` });
      }
    }
    const parsed = typeof ref === 'string' ? parseObjectRef(ref) : null;
    if (!parsed) {
      violations.push({ path: 'ref', message: 'ref를 해석할 수 없다' });
      return { ok: false, violations };
    }
    if (parsed.format !== 'docx') {
      violations.push({ path: 'ref', message: 'docx 포맷 참조가 아니다' });
      return { ok: false, violations };
    }
    if (parsed.kind !== 'paragraph') {
      violations.push({ path: 'ref', message: `허용되지 않는 참조 kind다: ${parsed.kind}` });
      return { ok: false, violations };
    }
    const indexValue = parsed.locator['paragraphIndex'];
    if (typeof indexValue !== 'number' || !Number.isInteger(indexValue) || indexValue < 0) {
      violations.push({ path: 'ref.locator.paragraphIndex', message: 'locator.paragraphIndex가 0 이상의 정수가 아니다' });
    }
    return { ok: violations.length === 0, violations };
  }
  const kind = request['kind'];
  if (kind === 'paragraph') {
    if (request['paragraphIndex'] === undefined) {
      violations.push({ path: 'paragraphIndex', message: 'kind:paragraph에는 paragraphIndex가 필요하다' });
    }
  } else if (kind === 'tableCell') {
    for (const field of ['table', 'row', 'col']) {
      if (request[field] === undefined) {
        violations.push({ path: field, message: `kind:tableCell에는 ${field}가 필요하다` });
      }
    }
  } else {
    violations.push({ path: 'kind', message: 'kind는 paragraph 또는 tableCell이어야 한다(ref 또는 kind 필요)' });
  }
  return { ok: violations.length === 0, violations };
}

/** 본문 표의 행·셀 범위 — 셀 텍스트를 읽을 때 쓴다. */
function docxRowRanges(xml: string, table: ElementRange): ElementRange[] {
  return directChildren(xml, table, new Set(['w:tr']));
}

function docxCellRanges(xml: string, row: ElementRange): ElementRange[] {
  return directChildren(xml, row, new Set(['w:tc']));
}

/**
 * 표 지문 요약 — 구조(행·열 수)와 첫 셀 텍스트로 표를 구분한다(m-1).
 * 문서 XML만으로 결정적으로 계산되며, 같은 구조·첫 셀 텍스트인 표가 둘이면 지문도 같아
 * reference-lifecycle이 moved 대신 invalidated(ambiguous)로 보수적으로 판정한다.
 */
function docxTableStructure(
  xml: string,
  table: TableRecord,
): { rows: number; cols: number; firstCellText: string; summary: string } {
  const rows = docxRowRanges(xml, table.range);
  const firstRow = rows[0];
  const cells = firstRow ? docxCellRanges(xml, firstRow) : [];
  const firstCell = cells[0];
  const firstCellText = firstCell
    ? scanDocxRuns(xml.slice(firstCell.start, firstCell.end), 'cell')
        .map((run) => run.text)
        .join('')
    : '';
  const cols = cells.length;
  return { rows: table.rows, cols, firstCellText, summary: `${table.rows}x${cols}:${firstCellText}` };
}

/** 리비전을 바이트에서 다시 계산한다(어댑터·테스트 편의). */
export function revisionOfBytes(bytes: Uint8Array): DocumentRevision {
  return revisionOf(bytes);
}


/** `word/headerN.xml`·`word/footerN.xml` 중 비어 있는 가장 작은 번호. */
function nextWordPart(pkg: OoxmlPackage, prefix: 'header' | 'footer'): string {
  let max = 0;
  const pattern = new RegExp(`^word/${prefix}(\\d+)\\.xml$`);
  for (const name of pkg.parts.keys()) {
    const match = pattern.exec(name);
    if (match) max = Math.max(max, Number(match[1]));
  }
  return `word/${prefix}${max + 1}.xml`;
}
