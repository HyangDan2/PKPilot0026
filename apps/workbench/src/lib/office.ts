/**
 * PPTX·DOCX 문서 세션 어댑터 — Pickle A의 엔진을 워크벤치 화면 모델로 감싼다.
 *
 * 생성 엔트리(`/create`, pptxgenjs·docx 의존)는 **지연 로딩**한다(HANDOFF_TO_B 2.1).
 * 엔진 본체도 포맷별로 `import()`해서, XLSX만 쓰는 사용자의 초기 번들에 싣지 않는다.
 */
import type { DocumentIdentity, DocumentInventory, ExecutionResult } from '@pkpilot0026/contracts';

export type OfficeKind = 'pptx' | 'docx';

export interface OfficeRunView {
  /** 화면 키 — `${groupIndex}:${partName}:${paragraphIndex}:${runIndex}` */
  readonly key: string;
  readonly partName: string;
  readonly groupIndex: number;
  readonly paragraphIndex: number;
  readonly runIndex: number;
  readonly text: string;
  readonly shapeId?: string;
  readonly cell?: { readonly table: number; readonly row: number; readonly col: number } | null;
}

export interface OfficeGroupView {
  readonly index: number;
  readonly label: string;
  readonly partName: string;
  readonly runCount: number;
}

export interface OfficeDocument {
  readonly kind: OfficeKind;
  readonly fileName: string;
  readonly identity: DocumentIdentity;
  readonly inventory: DocumentInventory;
  revision(): string;
  groups(): OfficeGroupView[];
  runs(groupIndex: number): OfficeRunView[];
  /** 지정한 런의 텍스트만 바꾼다(엔진의 외과적 치환). */
  setText(run: OfficeRunView, text: string): Promise<ExecutionResult<unknown>>;
  /** 변경이 없으면 원본 바이트를 그대로 돌려준다. */
  export(): Promise<Uint8Array>;
}

function runKey(groupIndex: number, partName: string, paragraphIndex: number, runIndex: number): string {
  return `${groupIndex}:${partName}:${paragraphIndex}:${runIndex}`;
}

class PptxAdapter implements OfficeDocument {
  readonly kind = 'pptx' as const;
  readonly identity: DocumentIdentity;
  readonly inventory: DocumentInventory;
  readonly #doc: import('@pkpilot0026/pptx').PptxDocument;

  constructor(doc: import('@pkpilot0026/pptx').PptxDocument, fileName: string) {
    this.#doc = doc;
    this.fileName = fileName;
    this.identity = doc.identity;
    this.inventory = doc.inspect();
  }

  readonly fileName: string;

  revision(): string {
    return this.#doc.revision.revision;
  }

  groups(): OfficeGroupView[] {
    return this.#doc.slides().map((slide) => ({
      index: slide.position,
      label: `슬라이드 ${slide.position}`,
      partName: slide.partName,
      runCount: this.#doc.runs(slide.position).length,
    }));
  }

  runs(groupIndex: number): OfficeRunView[] {
    return this.#doc.runs(groupIndex).map((run) => ({
      key: runKey(groupIndex, run.partName, run.paragraphIndex, run.runIndex),
      partName: run.partName,
      groupIndex,
      paragraphIndex: run.paragraphIndex,
      runIndex: run.runIndex,
      text: run.text,
      ...(run.shapeId === null ? {} : { shapeId: run.shapeId }),
      cell: run.cell === null ? null : { table: run.cell.table, row: run.cell.row, col: run.cell.col },
    }));
  }

  async setText(run: OfficeRunView, text: string): Promise<ExecutionResult<unknown>> {
    return this.#doc.setText({
      slideIndex: run.groupIndex,
      ...(run.shapeId === undefined ? {} : { shapeId: run.shapeId }),
      paragraphIndex: run.paragraphIndex,
      runIndex: run.runIndex,
      text,
      expectedText: run.text,
    }) as ExecutionResult<unknown>;
  }

  async export(): Promise<Uint8Array> {
    return this.#doc.export();
  }
}

class DocxAdapter implements OfficeDocument {
  readonly kind = 'docx' as const;
  readonly identity: DocumentIdentity;
  readonly inventory: DocumentInventory;
  readonly #doc: import('@pkpilot0026/docx').DocxDocument;

  constructor(doc: import('@pkpilot0026/docx').DocxDocument, fileName: string) {
    this.#doc = doc;
    this.fileName = fileName;
    this.identity = doc.identity;
    this.inventory = doc.inspect();
  }

  readonly fileName: string;

  revision(): string {
    return this.#doc.revision.revision;
  }

  groups(): OfficeGroupView[] {
    const parts = [this.#doc.bodyPartName, ...this.#doc.headerFooterParts()];
    return parts.map((partName, index) => ({
      index,
      label: index === 0 ? '본문' : partName.split('/').pop() ?? partName,
      partName,
      runCount: this.#doc.runs(partName).length,
    }));
  }

  runs(groupIndex: number): OfficeRunView[] {
    const group = this.groups()[groupIndex];
    if (group === undefined) return [];
    return this.#doc.runs(group.partName).map((run) =>
      ({
        key: runKey(groupIndex, run.partName, run.paragraphIndex, run.runIndex),
        partName: run.partName,
        groupIndex,
        paragraphIndex: run.paragraphIndex,
        runIndex: run.runIndex,
        text: run.text,
        cell: run.cell === null ? null : { table: run.cell.table, row: run.cell.row, col: run.cell.col },
      }) satisfies OfficeRunView,
    );
  }

  async setText(run: OfficeRunView, text: string): Promise<ExecutionResult<unknown>> {
    if (run.cell !== null && run.cell !== undefined) {
      return this.#doc.setText({
        kind: 'tableCell',
        partName: run.partName,
        table: run.cell.table,
        row: run.cell.row,
        col: run.cell.col,
        runIndex: run.runIndex,
        text,
        expectedText: run.text,
      }) as ExecutionResult<unknown>;
    }
    return this.#doc.setText({
      kind: 'paragraph',
      partName: run.partName,
      paragraphIndex: run.paragraphIndex,
      runIndex: run.runIndex,
      text,
      expectedText: run.text,
    }) as ExecutionResult<unknown>;
  }

  async export(): Promise<Uint8Array> {
    return this.#doc.export();
  }
}

/** 형식별 엔진을 지연 로딩해 문서를 연다. */
export async function openOfficeDocument(
  bytes: Uint8Array,
  fileName: string,
  kind: OfficeKind,
  documentId?: string,
): Promise<OfficeDocument> {
  const options = documentId === undefined ? {} : { documentId };
  if (kind === 'pptx') {
    const { PptxDocument } = await import('@pkpilot0026/pptx');
    return new PptxAdapter(PptxDocument.open(bytes, options), fileName);
  }
  const { DocxDocument } = await import('@pkpilot0026/docx');
  return new DocxAdapter(DocxDocument.open(bytes, options), fileName);
}

/** 새 PPTX를 만든다 — `pptxgenjs`는 이 호출 시점에만 로드된다. */
export async function createPresentation(title: string): Promise<Uint8Array> {
  const { createPptx } = await import('@pkpilot0026/pptx/create');
  return createPptx({
    title,
    author: 'HD2Lab',
    slides: [
      { title },
      { title: '내용', bullets: ['첫 번째 항목', '두 번째 항목'] },
    ],
  });
}

/** 새 DOCX를 만든다 — `docx`는 이 호출 시점에만 로드된다. */
export async function createDocument(title: string): Promise<Uint8Array> {
  const { createDocx } = await import('@pkpilot0026/docx/create');
  return createDocx({
    title,
    paragraphs: [
      { text: title, heading: true },
      { text: 'HD2Lab Office Standalone에서 만든 문서입니다.' },
    ],
  });
}
