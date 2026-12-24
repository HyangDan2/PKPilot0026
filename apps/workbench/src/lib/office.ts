/**
 * PPTX·DOCX 문서 세션 어댑터 — Pickle A의 엔진을 워크벤치 화면 모델로 감싼다.
 *
 * 생성 엔트리(`/create`, pptxgenjs·docx 의존)는 **지연 로딩**한다(HANDOFF_TO_B 2.1).
 * 엔진 본체도 포맷별로 `import()`해서, XLSX만 쓰는 사용자의 초기 번들에 싣지 않는다.
 */
import type {
  DocumentFormat,
  DocumentIdentity,
  DocumentInventory,
  ExecutionResult,
  FormatFunctionManifest,
  HistoryOptions,
  ObjectSummary,
  RasterMediaPartView,
  ResolvedObjectReference,
} from '@pkpilot0026/contracts';

export type OfficeKind = 'pptx' | 'docx';

export interface OfficeRunView {
  /** 화면 키 — 구역·파트·도형·셀·문단·런을 모두 포함한다(F1). */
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
  /** 화면·배열 주소 — 0부터. `groups()[index]`가 곧 이 구역이다(F4). */
  readonly index: number;
  /** 엔진 주소·화면 표시 번호 — PPTX 슬라이드는 1부터(position), DOCX 구역은 1부터. */
  readonly position: number;
  readonly label: string;
  readonly partName: string;
  readonly runCount: number;
}

/** 슬라이드/구역의 요약 — 공통 탐색기 트리가 쓴다. */
export interface OfficeSlideView {
  /** 화면·배열 주소 — 0부터. */
  readonly index: number;
  /** 엔진 주소·화면 표시 번호 — PPTX 슬라이드는 1부터. */
  readonly position: number;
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
  readonly geometry: {
    readonly x: number;
    readonly y: number;
    readonly width: number;
    readonly height: number;
    /** 도 단위 회전(엔진 `geometry.rotation`). */
    readonly rotation: number;
  } | null;
  readonly paragraphCount: number;
  readonly table: { readonly rows: number; readonly cols: number } | null;
}

/** DOCX 본문 직계 문단 뷰 — 엔진 `paragraphs()`의 인덱스가 `docx.text.edit`·`split`·`merge` 주소와 같다. */
export interface OfficeParagraphView {
  readonly index: number;
  readonly text: string;
  /** 엔진 `docx.paragraph.list`의 `w:pStyle` styleId(없으면 null). 화면은 제목·콜아웃 등 스타일 힌트로 쓴다. */
  readonly style: string | null;
  readonly hasSectionBreak: boolean;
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
  /**
   * 내용 지문 — 모든 파트의 이름·SHA-256 목록. 저장 배지 판정(R1.1 Q11)이 쓰는
   * "마지막 저장본과 같은가"의 기준이다. 엔진 리비전은 ZIP 컨테이너 바이트 해시라서
   * abort/undo 직후(파트 내용은 저장본과 같은데 재직렬화 바이트만 다른 경우) 리비전이
   * 달라질 수 있다. 파트 다이제스트 비교는 그 경우에도 내용이 같음을 정확히 잡는다.
   */
  contentDigest(): string;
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
  /** 계약 함수 실행 — PPTX 15종·DOCX 13종 표면을 그대로 호출한다(B208). R1.1 히스토리 힌트(선택). */
  execute(functionId: string, request: unknown, history?: HistoryOptions): Promise<ExecutionResult<unknown>>;
  /**
   * 커널 저장 경계(R1.1 m-3·D-7) — 열린 병합 체인을 닫는다.
   * PPTX·DOCX 저장 성공 시 호출해 저장 뒤 첫 편집이 저장 전 Undo 단위와 합쳐지지 않게 한다.
   */
  markSaved(): void;
  /** DOCX 본문 직계 문단 목록(PPTX는 빈 배열) — 인라인 편집 주소의 정본. */
  bodyParagraphs(): readonly OfficeParagraphView[];
  /** `pkref1:` 참조 해석 — 저장·재개방 후에도 같은 객체인지 확인한다. */
  resolveReference(ref: string): ResolvedObjectReference;
  /** 객체 인벤토리(참조 포함) — 탐색기·검사기가 쓴다. */
  objects(): readonly ObjectSummary[];
  /** 텍스트 찾기·바꾸기(엔진 표면). */
  findText(text: string): OfficeRunView[];
  replaceText(find: string, replace: string): Promise<{ readonly replacements: number; readonly skipped: number; readonly partsChanged: readonly string[] }>;
  /** 변경이 없으면 원본 바이트를 그대로 돌려준다. */
  export(): Promise<Uint8Array>;
  /**
   * R1.3 FINAL additive — 렌더 전용 래스터 미디어 파트 읽기(`DocumentSession.readMediaPart`).
   * 읽기 전용: 패키지·리비전·저장 결과를 바꾸지 않는다.
   */
  readMediaPart?(partName: string): Promise<ExecutionResult<RasterMediaPartView>>;
}

export interface OfficeCellRef {
  readonly table: number;
  readonly row: number;
  readonly col: number;
}

/**
 * 런 키 — 화면의 초안·flush가 **실제 객체 하나**를 가리키게 한다(F1).
 *
 * 구역·파트만으로는 같은 슬라이드의 두 도형이 문단 0·런 0에서 같은 키를 가졌다. 도형 ID와
 * 표 셀(표·행·열)까지 넣어, 같은 위치 번호를 쓰는 다른 객체가 서로의 초안을 덮어쓰지 않게 한다.
 * 도형 ID가 없는 런은 `-`, 표 셀이 아닌 런은 `-`로 적어 키 길이를 일정하게 둔다.
 */
export function officeRunKey(
  groupIndex: number,
  partName: string,
  shapeId: string | null | undefined,
  cell: OfficeCellRef | null | undefined,
  paragraphIndex: number,
  runIndex: number,
): string {
  const shape = shapeId === undefined || shapeId === null || shapeId === '' ? '-' : shapeId;
  const cellRef = cell === undefined || cell === null ? '-' : `t${cell.table}r${cell.row}c${cell.col}`;
  return `${groupIndex}:${partName}:${shape}:${cellRef}:${paragraphIndex}:${runIndex}`;
}

/** 파트 목록(이름·SHA-256)을 정렬한 내용 지문 — 순서·CI 환경에 무관하게 같다. */
function partManifestDigest(parts: readonly { readonly partName: string; readonly sha256: string }[]): string {
  return parts
    .map((part) => `${part.partName}:${part.sha256}`)
    .sort()
    .join('|');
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

  private digestCache: { readonly revision: string; readonly digest: string } | null = null;

  revision(): string {
    return this.#doc.revision.revision;
  }

  contentDigest(): string {
    const revision = this.#doc.revision.revision;
    if (this.digestCache?.revision === revision) return this.digestCache.digest;
    const digest = partManifestDigest(this.#doc.inspect().parts);
    this.digestCache = { revision, digest };
    return digest;
  }

  refresh(): void {
    this.inventory = this.#doc.inspect();
  }

  groups(): OfficeGroupView[] {
    return this.#doc.slides().map((slide, index) => ({
      index,
      position: slide.position,
      label: `슬라이드 ${slide.position}`,
      partName: slide.partName,
      runCount: this.#doc.runs(slide.position).length,
    }));
  }

  /** 화면·배열 주소(0부터)를 엔진의 슬라이드로 푼다 — 엔진 주소는 `position`(1부터)이다. */
  #slideAt(groupIndex: number): { readonly position: number; readonly partName: string } | null {
    const slide = this.#doc.slides()[groupIndex];
    return slide === undefined ? null : { position: slide.position, partName: slide.partName };
  }

  runs(groupIndex: number): OfficeRunView[] {
    const slide = this.#slideAt(groupIndex);
    if (slide === null) return [];
    return this.#doc.runs(slide.position).map((run) => ({
      key: officeRunKey(groupIndex, run.partName, run.shapeId, run.cell, run.paragraphIndex, run.runIndex),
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
      position: group.position,
      label: group.label,
      partName: group.partName,
      shapeCount: this.#doc.shapes(group.position).length,
      runCount: group.runCount,
    }));
  }

  shapes(slideIndex: number): OfficeShapeView[] {
    const slide = this.#slideAt(slideIndex);
    if (slide === null) return [];
    return this.#doc.shapes(slide.position).map((shape) => ({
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
              rotation: shape.geometry.rotation,
            },
      paragraphCount: shape.paragraphCount,
      table: shape.table,
    }));
  }

  async execute(functionId: string, request: unknown, history?: HistoryOptions): Promise<ExecutionResult<unknown>> {
    return (await this.#doc.execute({
      functionId,
      request,
      ...(history === undefined ? {} : { history }),
    })) as ExecutionResult<unknown>;
  }

  markSaved(): void {
    this.#doc.markSaved(this.#doc.revision.revision);
  }

  bodyParagraphs(): readonly OfficeParagraphView[] {
    return [];
  }

  resolveReference(ref: string): ResolvedObjectReference {
    return this.#doc.resolveReference(ref);
  }

  objects(): readonly ObjectSummary[] {
    return this.inventory.objects;
  }

  findText(text: string): OfficeRunView[] {
    const groupOf = new Map(this.#doc.slides().map((slide, index) => [slide.partName, index]));
    return this.#doc.findRuns(text, { exact: false }).map((run) => {
      const groupIndex = groupOf.get(run.partName) ?? 0;
      return {
        key: officeRunKey(groupIndex, run.partName, run.shapeId, run.cell, run.paragraphIndex, run.runIndex),
        partName: run.partName,
        groupIndex,
        paragraphIndex: run.paragraphIndex,
        runIndex: run.runIndex,
        text: run.text,
        ...(run.shapeId === '' ? {} : { shapeId: run.shapeId }),
        cell: run.cell === null ? null : { table: run.cell.table, row: run.cell.row, col: run.cell.col },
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
    const slide = this.#slideAt(run.groupIndex);
    return {
      functionId: 'pptx.text.set',
      request: {
        slideIndex: slide?.position ?? run.groupIndex + 1,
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

  async readMediaPart(partName: string): Promise<ExecutionResult<RasterMediaPartView>> {
    return this.#doc.readMediaPart(partName);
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

  private digestCache: { readonly revision: string; readonly digest: string } | null = null;

  revision(): string {
    return this.#doc.revision.revision;
  }

  contentDigest(): string {
    const revision = this.#doc.revision.revision;
    if (this.digestCache?.revision === revision) return this.digestCache.digest;
    const digest = partManifestDigest(this.#doc.inspect().parts);
    this.digestCache = { revision, digest };
    return digest;
  }

  refresh(): void {
    this.inventory = this.#doc.inspect();
  }

  groups(): OfficeGroupView[] {
    const parts = [this.#doc.bodyPartName, ...this.#doc.headerFooterParts()];
    return parts.map((partName, index) => ({
      index,
      position: index + 1,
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
        key: officeRunKey(groupIndex, run.partName, null, run.cell, run.paragraphIndex, run.runIndex),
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
      position: group.position,
      label: group.label,
      partName: group.partName,
      shapeCount: 0,
      runCount: group.runCount,
    }));
  }

  shapes(_slideIndex: number): OfficeShapeView[] {
    return [];
  }

  async execute(functionId: string, request: unknown, history?: HistoryOptions): Promise<ExecutionResult<unknown>> {
    return (await this.#doc.execute({
      functionId,
      request,
      ...(history === undefined ? {} : { history }),
    })) as ExecutionResult<unknown>;
  }

  markSaved(): void {
    this.#doc.markSaved(this.#doc.revision.revision);
  }

  bodyParagraphs(): readonly OfficeParagraphView[] {
    return this.#doc.paragraphs().map((paragraph) => ({
      index: paragraph.index,
      text: paragraph.text,
      style: paragraph.style,
      hasSectionBreak: paragraph.hasSectionBreak,
    }));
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
          key: officeRunKey(group.index, run.partName, null, run.cell, run.paragraphIndex, run.runIndex),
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
          // 엔진의 표 셀 주소는 **셀 안의 런 순번**이다(문단별 runIndex가 아니다).
          // 한 셀에 문단이 둘 이상이면 문단마다 첫 런이 runIndex 0이라 그대로 보내면 다른 문단을
          // 가리키거나 STALE_REVISION으로 거줈된다 — 여기서 셀 순번으로 환산한다(F1).
          runIndex: this.cellRunOrdinal(run),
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

  /** 표 셀 안에서의 런 순번(0부터) — 엔진 `docx.text.set`의 `tableCell` 주소와 같은 뜻. */
  private cellRunOrdinal(run: OfficeRunView): number {
    const cell = run.cell;
    if (cell === null || cell === undefined) return run.runIndex;
    const runs = this.#doc
      .runs(run.partName)
      .filter(
        (candidate) =>
          candidate.cell !== null &&
          candidate.cell.table === cell.table &&
          candidate.cell.row === cell.row &&
          candidate.cell.col === cell.col,
      );
    const ordinal = runs.findIndex(
      (candidate) => candidate.paragraphIndex === run.paragraphIndex && candidate.runIndex === run.runIndex,
    );
    return ordinal >= 0 ? ordinal : run.runIndex;
  }

  async setText(run: OfficeRunView, text: string): Promise<ExecutionResult<unknown>> {
    const spec = this.textRequest(run, text);
    return this.#doc.setText(spec.request as never) as ExecutionResult<unknown>;
  }

  async export(): Promise<Uint8Array> {
    return this.#doc.export();
  }

  async readMediaPart(partName: string): Promise<ExecutionResult<RasterMediaPartView>> {
    return this.#doc.readMediaPart(partName);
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

/** R2.0 선택 모듈 — 포맷별 계약 함수 manifest 한 쌍. */
export interface OfficeFunctionManifestSource {
  readonly format: DocumentFormat;
  readonly manifest: FormatFunctionManifest;
}

/**
 * R1.3 계약(118함수)의 세 포맷 함수 manifest — `adapters/mcp` 도구 기술자의 원천이다.
 *
 * 엔진 패키지 직접 import의 유일한 경계는 이 파일이다(D-1 경계 검사 허용 목록). 마찬가지로
 * 동적 import라 패널을 열기 전에는 로드되지 않는다. manifest는 카탈로그에서 자동 생성되므로
 * 함수를 추가하면 이 요약도 같이 바뀐다(손으로 쓰는 도구 정의 없음).
 */
export async function loadOfficeFunctionManifests(): Promise<OfficeFunctionManifestSource[]> {
  const [{ PPTX_MANIFEST }, { DOCX_MANIFEST }, { XLSX_MANIFEST }] = await Promise.all([
    import('@pkpilot0026/pptx'),
    import('@pkpilot0026/docx'),
    import('@pkpilot0026/core'),
  ]);
  return [
    { format: 'xlsx', manifest: XLSX_MANIFEST },
    { format: 'pptx', manifest: PPTX_MANIFEST },
    { format: 'docx', manifest: DOCX_MANIFEST },
  ];
}
