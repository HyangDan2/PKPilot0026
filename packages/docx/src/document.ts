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
  type HistoryState,
  type ObjectReferenceCheck,
  type ObjectSummary,
  type OfficeCommand,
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
  identityFor,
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
  applyTextEdits,
  assertImageMatchesContentType,
  buildHeaderFooterXml,
  decodeBase64,
  docxDeleteTableRow,
  docxInsertTableRow,
  docxSetTableCellText,
  directChildren,
  fillTemplate,
  removeSectionReference,
  resolveTarget,
  replaceAcrossRuns,
  scanTemplateTokens,
  setSectionColumns,
  setSectionPageNumbering,
  textBytes,
  scanDocxRuns,
  listParagraphs as listBodyParagraphs,
  listSections,
  listTables,
  setParagraphText as setParagraphTextXml,
  setSectionPage as setSectionPageXml,
  insertParagraph as insertParagraphXml,
  findParagraph as findParagraphXml,
  removeParagraph as removeParagraphXml,
  type ElementRange,
  type PackageValidation,
  type ParagraphRecord,
  type TableCellRef,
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
  DOCX_PARAGRAPH_DELETE_INPUT_SCHEMA,
  DOCX_PARAGRAPH_INSERT_INPUT_SCHEMA,
  DOCX_PARAGRAPH_LIST_INPUT_SCHEMA,
  DOCX_PARAGRAPH_SET_TEXT_INPUT_SCHEMA,
  DOCX_SECTION_INSPECT_INPUT_SCHEMA,
  DOCX_SECTION_SET_PAGE_INPUT_SCHEMA,
  DOCX_SET_TEXT_INPUT_SCHEMA,
  DOCX_TABLE_DELETE_ROW_INPUT_SCHEMA,
  DOCX_TABLE_INSERT_ROW_INPUT_SCHEMA,
  DOCX_TABLE_SET_CELL_TEXT_INPUT_SCHEMA,
} from './schemas.js';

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
  index: number;
}

export interface SetParagraphTextRequest {
  index: number;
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
      const table = listTables(this.pkg.xml(parsed.partName))[Number(parsed.locator['table'])];
      return { ...base, found: table !== undefined, text: null };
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

  setTableCellText(request: {
    table: number;
    row: number;
    col: number;
    text: string;
  }): ExecutionResult<{ table: number; row: number; col: number; before: string; after: string }> {
    return this.run('docx.table.setCellText', request);
  }

  insertTableRow(request: { table: number; at?: number; templateRow?: number }): ExecutionResult<{ table: number; rows: number }> {
    return this.run('docx.table.insertRow', request);
  }

  deleteTableRow(request: { table: number; row: number }): ExecutionResult<{ table: number; rows: number; deleted: number }> {
    return this.run('docx.table.deleteRow', request);
  }

  setHeaderFooterText(request: HeaderFooterTextRequest): ExecutionResult<{ partName: string; before: string; after: string }> {
    return this.run('docx.headerFooter.setText', request);
  }

  replaceImage(request: ReplaceImageRequest): ExecutionResult<{ partName: string; bytesBefore: number; bytesAfter: number }> {
    return this.run('docx.image.replace', request);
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
    return this.kernel.execute(operation as KernelOperation<Req, Res>, request, {
      recordHistory: !NO_SELF_HISTORY.has(functionId),
    });
  }

  /* ---------------------------------------------------------------- */
  /* 도메인 실행 (커널이 감싼다)                                          */
  /* ---------------------------------------------------------------- */

  private applySetText(request: SetDocxTextRequest): SetDocxTextValue {
    const partName = request.partName ?? this.bodyPartName;
    if (!this.pkg.has(partName)) throw new PackageError('PART_NOT_FOUND', `${partName} 파트가 이 패키지에 없다`, { partName });
    const runs = scanDocxRuns(this.pkg.xml(partName), partName);
    const target = resolveDocxTarget(runs, request);
    if (target.kind === 'none') throw new PackageError('TARGET_NOT_FOUND', target.message, { partName });
    if (target.kind === 'many') {
      throw new PackageError('AMBIGUOUS_TARGET', `${target.count}개 런이 같은 주소를 가리킨다`, { partName });
    }
    const run = target.run;
    if (request.expectedText !== undefined && run.text !== request.expectedText) {
      throw new PackageError('STALE_REVISION', `현재 텍스트는 "${run.text}"이고 기대값은 "${request.expectedText}"다`, {
        partName,
      });
    }
    const edited = applyTextEdits(this.pkg.xml(partName), [{ run, text: request.text }]);
    if (edited.results.some((result) => result.changedRange !== null)) {
      this.pkg.setXml(partName, edited.xml);
    }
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
    return { partName, before: run.text, after: request.text, target: address };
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
    const xml = this.pkg.xml(this.bodyPartName);
    const paragraph = findParagraphXml(xml, request.index);
    if (!paragraph) throw new PackageError('TARGET_NOT_FOUND', `문단 ${request.index}번이 없다`, { partName: this.bodyPartName });
    if (paragraph.hasSectionBreak) {
      throw new PackageError('UNSUPPORTED_FEATURE', '섹션 나누기가 있는 문단은 삭제할 수 없다', {
        partName: this.bodyPartName,
      });
    }
    if (paragraph.hasRichContent) {
      throw new PackageError('UNSUPPORTED_FEATURE', '그림·하이퍼링크·필드가 있는 문단은 삭제할 수 없다', {
        partName: this.bodyPartName,
      });
    }
    if (listBodyParagraphs(xml).length <= 1) {
      throw new PackageError('INVALID_REQUEST', '문서의 마지막 문단은 삭제할 수 없다', { partName: this.bodyPartName });
    }
    const result = removeParagraphXml(xml, request.index);
    if (!result.removed) throw new PackageError('INTERNAL', '문단을 삭제하지 못했다');
    this.pkg.setXml(this.bodyPartName, result.xml);
    return { index: request.index, partName: this.bodyPartName };
  }

  private applySetParagraphText(request: SetParagraphTextRequest): { index: number; before: string; after: string } {
    const xml = this.pkg.xml(this.bodyPartName);
    const paragraph: ParagraphRecord | null = findParagraphXml(xml, request.index);
    if (!paragraph) throw new PackageError('TARGET_NOT_FOUND', `문단 ${request.index}번이 없다`, { partName: this.bodyPartName });
    if (paragraph.hasRichContent) {
      throw new PackageError('UNSUPPORTED_FEATURE', '그림·하이퍼링크·필드가 있는 문단은 통째로 바꿀 수 없다', {
        partName: this.bodyPartName,
      });
    }
    const next = setParagraphTextXml(xml, paragraph, request.text);
    if (next !== xml) this.pkg.setXml(this.bodyPartName, next);
    return { index: request.index, before: paragraph.text, after: request.text };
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

  private applySetTableCellText(request: { table: number; row: number; col: number; text: string }): {
    table: number;
    row: number;
    col: number;
    before: string;
    after: string;
  } {
    const xml = this.pkg.xml(this.bodyPartName);
    const table = listTables(xml)[request.table];
    if (!table) throw new PackageError('TARGET_NOT_FOUND', `표 ${request.table}번이 없다`, { partName: this.bodyPartName });
    const before = this.cellText(xml, request.table, request.row, request.col);
    if (before === null) {
      throw new PackageError('TARGET_NOT_FOUND', `표 ${request.table} row=${request.row} col=${request.col} 셀이 없다`, {
        partName: this.bodyPartName,
      });
    }
    const result = docxSetTableCellText(xml, request.table, request.row, request.col, request.text);
    if (result.changed) this.pkg.setXml(this.bodyPartName, result.xml);
    return { table: request.table, row: request.row, col: request.col, before, after: request.text };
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

  private applyInsertTableRow(request: { table: number; at?: number; templateRow?: number }): { table: number; rows: number } {
    const xml = this.pkg.xml(this.bodyPartName);
    const table = listTables(xml)[request.table];
    if (!table) throw new PackageError('TARGET_NOT_FOUND', `표 ${request.table}번이 없다`, { partName: this.bodyPartName });
    const result = docxInsertTableRow(xml, request.table, {
      ...(request.at !== undefined ? { at: request.at } : {}),
      ...(request.templateRow !== undefined ? { templateRow: request.templateRow } : {}),
    });
    if (result.xml === xml) throw new PackageError('TARGET_NOT_FOUND', '행을 넣을 수 없는 표다', { partName: this.bodyPartName });
    this.pkg.setXml(this.bodyPartName, result.xml);
    return { table: request.table, rows: result.rows };
  }

  private applyDeleteTableRow(request: { table: number; row: number }): { table: number; rows: number; deleted: number } {
    const xml = this.pkg.xml(this.bodyPartName);
    const table = listTables(xml)[request.table];
    if (!table) throw new PackageError('TARGET_NOT_FOUND', `표 ${request.table}번이 없다`, { partName: this.bodyPartName });
    if (table.rows <= 1) throw new PackageError('INVALID_REQUEST', '표의 마지막 행은 삭제할 수 없다', { partName: this.bodyPartName });
    if (request.row < 0 || request.row >= table.rows) {
      throw new PackageError('TARGET_NOT_FOUND', `row=${request.row} 행이 없다`, { partName: this.bodyPartName });
    }
    const result = docxDeleteTableRow(xml, request.table, request.row);
    if (result.xml === xml) throw new PackageError('INTERNAL', '행을 삭제하지 못했다');
    this.pkg.setXml(this.bodyPartName, result.xml);
    return { table: request.table, rows: result.rows, deleted: request.row };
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
    const partsBefore = digestParts(this.pkg.parts);
    for (const partName of this.templateParts(request.partName)) {
      const xml = this.pkg.xml(partName);
      const runs = scanDocxRuns(xml, partName);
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
    return this.transactions.commit(request.transactionId);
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

  /* ---------------------------------------------------------------- */
  /* A307 — 참조 수명주기                                               */
  /* ---------------------------------------------------------------- */

  private canonicalReference(resolved: ResolvedObjectReference): string | null {
    return resolved.found ? resolved.ref : null;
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
        ref: objectRef('docx', {
          partName: this.bodyPartName,
          kind: 'table',
          locator: { table: table.index },
        }),
        attributes: { rows: table.rows },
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

  private tablesForInventory(): Array<{ index: number; rows: number }> {
    return listTables(this.pkg.xml(this.bodyPartName)).map((table) => ({ index: table.index, rows: table.rows }));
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
    return this.kernel.execute(operation as KernelOperation<unknown, Res>, command.request, {
      ...(command.expectedRevision ? { expectedRevision: command.expectedRevision } : {}),
      recordHistory: !NO_SELF_HISTORY.has(command.functionId),
    });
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
        inputSchema: DOCX_SET_TEXT_INPUT_SCHEMA,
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
        inputSchema: DOCX_PARAGRAPH_DELETE_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyDeleteParagraph(request as DeleteParagraphRequest),
      },
      {
        functionId: 'docx.paragraph.setText',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_PARAGRAPH_SET_TEXT_INPUT_SCHEMA,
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
        inputSchema: DOCX_TABLE_SET_CELL_TEXT_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) =>
          this.applySetTableCellText(request as { table: number; row: number; col: number; text: string }),
      },
      {
        functionId: 'docx.table.insertRow',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_TABLE_INSERT_ROW_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyInsertTableRow(request as { table: number; at?: number; templateRow?: number }),
      },
      {
        functionId: 'docx.table.deleteRow',
        functionVersion: FUNCTION_VERSION,
        inputSchema: DOCX_TABLE_DELETE_ROW_INPUT_SCHEMA,
        unsupported: () => this.unsupportedFeatures(),
        run: (request) => this.applyDeleteTableRow(request as { table: number; row: number }),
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

/** 본문 표의 행·셀 범위 — 셀 텍스트를 읽을 때 쓴다. */
function docxRowRanges(xml: string, table: ElementRange): ElementRange[] {
  return directChildren(xml, table, new Set(['w:tr']));
}

function docxCellRanges(xml: string, row: ElementRange): ElementRange[] {
  return directChildren(xml, row, new Set(['w:tc']));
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
