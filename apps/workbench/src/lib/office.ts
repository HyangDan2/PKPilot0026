/**
 * PPTX·DOCX 문서 세션 어댑터 — Pickle A의 엔진을 워크벤치 화면 모델로 감싼다.
 *
 * 생성 엔트리(`/create`, pptxgenjs·docx 의존)는 **지연 로딩**한다(HANDOFF_TO_B 2.1).
 * 엔진 본체도 포맷별로 `import()`해서, XLSX만 쓰는 사용자의 초기 번들에 싣지 않는다.
 */
import type {
  DocumentIdentity,
  DocumentInventory,
  ExecutionResult,
  ObjectSummary,
  ResolvedObjectReference,
} from '@pkpilot0026/contracts';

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

/** 슬라이드/구역의 요약 — 공통 탐색기 트리가 쓴다. */
export interface OfficeSlideView {
  readonly index: number;
  readonly label: string;
  readonly partName: string;
  readonly shapeCount: number;
  readonly runCount: number;
}

/** 도형·표·그림의 요약 — 공통 탐색기·검사기가 쓴다. */
export interface OfficeShapeView {
  readonly slideIndex: number;
  readonly shapeId: string;
  readonly name: string | null;
  readonly elementKind: 'shape' | 'picture' | 'graphicFrame' | 'connector' | 'group';
  readonly text: string;
  readonly geometry: { readonly x: number; readonly y: number; readonly width: number; readonly height: number } | null;
  readonly table: { readonly rows: number; readonly cols: number } | null;
}

export interface OfficeCommandResult {
  readonly summary: string;
  readonly data: Record<string, unknown>;
  readonly warnings?: readonly string[];
}

export interface OfficeDocument {
  readonly kind: OfficeKind;
  readonly fileName: string;
  readonly identity: DocumentIdentity;
  inventory: DocumentInventory;
  revision(): string;
  /** 편집 후 인벤토리(참조·파트 목록)를 다시 읽는다. */
  refresh(): void;
  groups(): OfficeGroupView[];
  runs(groupIndex: number): OfficeRunView[];
  /** 슬라이드(PPTX) 또는 구역(DOCX) 요약. */
  slides(): OfficeSlideView[];
  /** 슬라이드의 도형·표 목록(PPTX만; DOCX는 빈 배열). */
  shapes(slideIndex: number): OfficeShapeView[];
  /** 지정한 런의 텍스트만 바꾼다(엔진의 외과적 치환). */
  setText(run: OfficeRunView, text: string): Promise<ExecutionResult<unknown>>;
  /** 런 텍스트 편집의 계약 함수 요청 — 트랜잭션 apply에 그대로 넘긴다(B312). */
  textRequest(run: OfficeRunView, text: string): { readonly functionId: string; readonly request: unknown };
  /** 계약 함수 실행 — PPTX 15종·DOCX 13종 표면을 그대로 호출한다(B208). */
  execute(functionId: string, request: unknown): Promise<ExecutionResult<unknown>>;
  /** `pkref1:` 참조 해석 — 저장·재개방 후에도 같은 객체인지 확인한다. */
  resolveReference(ref: string): ResolvedObjectReference;
  /** 객체 인벤토리(참조 포함) — 탐색기·검사기가 쓴다. */
  objects(): readonly ObjectSummary[];
  /** 텍스트 찾기·바꾸기(엔진 표면). */
  findText(text: string): OfficeRunView[];
  replaceText(find: string, replace: string): Promise<{ readonly replacements: number; readonly skipped: number; readonly partsChanged: readonly string[] }>;
  /** 변경이 없으면 원본 바이트를 그대로 돌려준다. */
  export(): Promise<Uint8Array>;
}

function runKey(groupIndex: number, partName: string, paragraphIndex: number, runIndex: number): string {
  return `${groupIndex}:${partName}:${paragraphIndex}:${runIndex}`;
}

class PptxAdapter implements OfficeDocument {
  readonly kind = 'pptx' as const;
  readonly identity: DocumentIdentity;
  inventory: DocumentInventory;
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

  refresh(): void {
    this.inventory = this.#doc.inspect();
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

  slides(): OfficeSlideView[] {
    return this.groups().map((group) => ({
      index: group.index,
      label: group.label,
      partName: group.partName,
      shapeCount: this.#doc.shapes(group.index).length,
      runCount: group.runCount,
    }));
  }

  shapes(slideIndex: number): OfficeShapeView[] {
    return this.#doc.shapes(slideIndex).map((shape) => ({
      slideIndex,
      shapeId: shape.shapeId,
      name: shape.name,
      elementKind: shape.elementKind,
      text: shape.text,
      geometry:
        shape.geometry === null
          ? null
          : {
              x: shape.geometry.x,
              y: shape.geometry.y,
              width: shape.geometry.cx,
              height: shape.geometry.cy,
            },
      table: shape.table,
    }));
  }

  async execute(functionId: string, request: unknown): Promise<ExecutionResult<unknown>> {
    return (await this.#doc.execute({ functionId, request })) as ExecutionResult<unknown>;
  }

  resolveReference(ref: string): ResolvedObjectReference {
    return this.#doc.resolveReference(ref);
  }

  objects(): readonly ObjectSummary[] {
    return this.inventory.objects;
  }

  findText(text: string): OfficeRunView[] {
    const groupOf = new Map(this.#doc.slides().map((slide) => [slide.partName, slide.position]));
    return this.#doc.findRuns(text, { exact: false }).map((run) => {
      const groupIndex = groupOf.get(run.partName) ?? 0;
      return {
        key: runKey(groupIndex, run.partName, run.paragraphIndex, run.runIndex),
        partName: run.partName,
        groupIndex,
        paragraphIndex: run.paragraphIndex,
        runIndex: run.runIndex,
        text: run.text,
        ...(run.shapeId === '' ? {} : { shapeId: run.shapeId }),
        cell: null,
      };
    });
  }

  async replaceText(find: string, replace: string): Promise<{ replacements: number; skipped: number; partsChanged: readonly string[] }> {
    const result = this.#doc.replaceText({ find, replace });
    if (!result.ok) return { replacements: 0, skipped: 0, partsChanged: [] };
    return {
      replacements: result.value.replacements.length,
      skipped: result.value.skipped.reduce((sum, entry) => sum + entry.count, 0),
      partsChanged: result.value.partsChanged,
    };
  }

  textRequest(run: OfficeRunView, text: string): { readonly functionId: string; readonly request: unknown } {
    return {
      functionId: 'pptx.text.set',
      request: {
        slideIndex: run.groupIndex,
        ...(run.shapeId === undefined ? {} : { shapeId: run.shapeId }),
        paragraphIndex: run.paragraphIndex,
        runIndex: run.runIndex,
        text,
        expectedText: run.text,
      },
    };
  }

  async setText(run: OfficeRunView, text: string): Promise<ExecutionResult<unknown>> {
    return this.#doc.setText(this.textRequest(run, text).request as never) as ExecutionResult<unknown>;
  }

  async export(): Promise<Uint8Array> {
    return this.#doc.export();
  }
}

class DocxAdapter implements OfficeDocument {
  readonly kind = 'docx' as const;
  readonly identity: DocumentIdentity;
  inventory: DocumentInventory;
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

  refresh(): void {
    this.inventory = this.#doc.inspect();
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

  slides(): OfficeSlideView[] {
    return this.groups().map((group) => ({
      index: group.index,
      label: group.label,
      partName: group.partName,
      shapeCount: 0,
      runCount: group.runCount,
    }));
  }

  shapes(_slideIndex: number): OfficeShapeView[] {
    return [];
  }

  async execute(functionId: string, request: unknown): Promise<ExecutionResult<unknown>> {
    return (await this.#doc.execute({ functionId, request })) as ExecutionResult<unknown>;
  }

  resolveReference(ref: string): ResolvedObjectReference {
    return this.#doc.resolveReference(ref);
  }

  objects(): readonly ObjectSummary[] {
    return this.inventory.objects;
  }

  findText(text: string): OfficeRunView[] {
    const groups = this.groups();
    return this.#doc.findRuns(text, { exact: false }).flatMap((run) => {
      const group = groups.find((candidate) => candidate.partName === run.partName);
      if (group === undefined) return [];
      return [
        {
          key: runKey(group.index, run.partName, run.paragraphIndex, run.runIndex),
          partName: run.partName,
          groupIndex: group.index,
          paragraphIndex: run.paragraphIndex,
          runIndex: run.runIndex,
          text: run.text,
          cell: run.cell === null ? null : { table: run.cell.table, row: run.cell.row, col: run.cell.col },
        } satisfies OfficeRunView,
      ];
    });
  }

  async replaceText(
    find: string,
    replace: string,
  ): Promise<{ replacements: number; skipped: number; partsChanged: readonly string[] }> {
    const matches = this.findText(find);
    const changed = new Set<string>();
    let replacements = 0;
    for (const match of matches) {
      const next = match.text.split(find).join(replace);
      if (next === match.text) continue;
      const result = await this.setText(match, next);
      if (!result.ok) continue;
      replacements += match.text.split(find).length - 1;
      changed.add(match.partName);
    }
    return { replacements, skipped: 0, partsChanged: [...changed] };
  }

  textRequest(run: OfficeRunView, text: string): { readonly functionId: string; readonly request: unknown } {
    if (run.cell !== null && run.cell !== undefined) {
      return {
        functionId: 'docx.text.set',
        request: {
          kind: 'tableCell',
          partName: run.partName,
          table: run.cell.table,
          row: run.cell.row,
          col: run.cell.col,
          runIndex: run.runIndex,
          text,
          expectedText: run.text,
        },
      };
    }
    return {
      functionId: 'docx.text.set',
      request: {
        kind: 'paragraph',
        partName: run.partName,
        paragraphIndex: run.paragraphIndex,
        runIndex: run.runIndex,
        text,
        expectedText: run.text,
      },
    };
  }

  async setText(run: OfficeRunView, text: string): Promise<ExecutionResult<unknown>> {
    const spec = this.textRequest(run, text);
    return this.#doc.setText(spec.request as never) as ExecutionResult<unknown>;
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
