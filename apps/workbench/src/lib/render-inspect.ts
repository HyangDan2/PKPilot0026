/**
 * R1.2 Contract v1.2.0 — 렌더 속성 읽기 표면(`pptx.render.inspect`·`docx.render.inspect`) 어댑터.
 *
 * Workbench는 ZIP/XML을 직접 읽거나 쓰지 않는다(직접 수정 0줄). 미리보기가 필요로 하는
 * 런 서식(굵게·기울임·밑줄·색·글꼴 크기·하이퍼링크)과 그룹 좌표 변환 결과는 **전부**
 * 공용 엔진의 읽기 전용 inspect 함수가 돌려주는 값이며, 이 모듈은 그 응답을 화면 모델로
 * 옮기기만 한다.
 *
 * 여기 타입은 `@pkpilot0026/pptx`·`@pkpilot0026/docx`의 `render-inspect.ts`가 실제로
 * 돌려주는 필드 가운데 화면이 쓰는 것만 옮긴 것이다(패키지 index가 타입을 내보내지 않으므로
 * 계약 응답 모양을 로컬에 선언한다 — 추측 필드를 만들지 않는다).
 */
import type { OfficeDocument } from './office';

/* ── PPTX `pptx.render.inspect` 응답 ─────────────────────────────────── */

export interface PptxColorSpec {
  readonly mode: string;
  readonly value?: string;
  readonly scheme?: string;
  readonly resolvedHex: string | null;
  readonly resolution: string;
  readonly unresolvedReason?: string;
}

export interface PptxRunFormat {
  readonly fontSizePt: number | null;
  readonly fontFamily: { readonly latin: string | null; readonly ea: string | null; readonly cs: string | null };
  readonly bold: boolean | null;
  readonly italic: boolean | null;
  readonly underline: string | null;
  readonly strike: string | null;
  readonly color: PptxColorSpec | null;
  readonly highlight: string | null;
  readonly spacing: number | null;
  readonly baseline: number | null;
  readonly caps: string | null;
}

export interface PptxTextRun {
  readonly index: number;
  readonly text: string;
  readonly kind: 'run' | 'field';
  readonly fieldType?: string;
  readonly format: PptxRunFormat;
  readonly hyperlink?: { readonly relId: string; readonly targetPartName: string | null } | null;
}

export interface PptxTextParagraph {
  readonly index: number;
  readonly text: string;
  readonly alignment: string | null;
  readonly level: number;
  readonly runs: readonly PptxTextRun[];
}

export interface PptxFillSpec {
  readonly type: 'none' | 'solid' | 'gradient' | 'pattern' | 'picture' | 'group' | 'unmodeled';
  readonly color?: PptxColorSpec;
  readonly stops?: readonly { readonly position: number; readonly color: PptxColorSpec }[];
}

export interface PptxLineSpec {
  readonly width?: number;
  readonly cap?: string;
  readonly dash?: string;
  readonly join?: string;
  readonly fill?: PptxFillSpec | null;
}

export interface PptxRenderShape {
  readonly slideIndex: number;
  readonly partName: string;
  readonly shapeId: string;
  readonly index: number;
  readonly name: string | null;
  readonly elementKind: string;
  readonly depth: number;
  readonly parentShapeId: string | null;
  readonly groupPath: readonly string[];
  readonly transform: {
    readonly raw: {
      readonly x: number;
      readonly y: number;
      readonly cx: number;
      readonly cy: number;
      readonly rotation: number;
      readonly flipH: boolean;
      readonly flipV: boolean;
    } | null;
    readonly resolved: {
      readonly x: number;
      readonly y: number;
      readonly cx: number;
      readonly cy: number;
      readonly rotation: number;
      readonly flipH: boolean;
      readonly flipV: boolean;
      readonly scaleX: number;
      readonly scaleY: number;
    } | null;
    readonly unresolvedReason?: string;
  } | null;
  readonly fill?: PptxFillSpec | null;
  readonly line?: PptxLineSpec | null;
  readonly text: { readonly paragraphs: readonly PptxTextParagraph[] } | null;
  readonly table: unknown | null;
  /** R1.3 Final B + A additive — 그림 도형의 배치·크롭·렌더 가능 여부 메타(byte 없음). */
  readonly picture?: {
    readonly relId: string;
    readonly targetPartName: string | null;
    readonly contentType: string | null;
    readonly srcRect?: { readonly l: number; readonly t: number; readonly r: number; readonly b: number };
    readonly renderable?: boolean;
    readonly rasterMimeType?: 'image/png' | 'image/jpeg' | 'image/gif' | 'image/bmp' | 'image/webp' | null;
    readonly byteLength?: number | null;
    readonly unsupportedReason?: 'missingPart' | 'nonRaster' | 'tooLarge';
  } | null;
  readonly unsupported: readonly { readonly feature: string; readonly detail?: string }[];
}

export interface PptxRenderSlide {
  readonly slideIndex: number;
  readonly partName: string;
  readonly shapes: readonly PptxRenderShape[];
}

export interface PptxRenderInspectValue {
  readonly format: 'pptx';
  readonly units: 'emu';
  readonly presentation: { readonly slideSize: { readonly cx: number; readonly cy: number; readonly type?: string } };
  readonly slides: readonly PptxRenderSlide[];
  readonly truncated: boolean;
}

/* ── DOCX `docx.render.inspect` 응답 ─────────────────────────────────── */

export interface DocxRunFormat {
  readonly fontFamily: {
    readonly ascii: string | null;
    readonly hAnsi: string | null;
    readonly eastAsia: string | null;
    readonly cs: string | null;
  };
  readonly fontSizeHalfPoints: number | null;
  readonly bold: boolean | null;
  readonly italic: boolean | null;
  readonly underline: string | null;
  readonly strike: boolean | null;
  readonly color: {
    readonly val: string | null;
    readonly themeColor?: string;
    readonly resolvedHex: string | null;
    readonly unresolvedReason?: string;
  } | null;
  readonly highlight: string | null;
  readonly vertAlign: string | null;
  readonly caps: string | null;
  readonly smallCaps: boolean | null;
}

export interface DocxTextRun {
  readonly index: number;
  readonly kind: string;
  readonly text?: string;
  readonly format: DocxRunFormat;
  readonly hyperlink: { readonly relId: string; readonly target: string | null } | null;
  /** A 엔진 additive — 이 drawing런이 가리키는 images[] 항목의 0-기반 순번(`images[].ordinal`). */
  readonly imageOrdinal?: number;
  readonly imageIndex?: number;
  readonly ordinal?: number;
}

/** `docx.render.inspect` images[] 항목 — 그림 메타데이터(바이트 아님). */
export interface DocxImageInfo {
  /** A 엔진 additive — `images[]` 안 0-기반 순번(drawing 런 `imageOrdinal`과 같은 값). */
  readonly ordinal?: number;
  readonly partName: string;
  readonly relId: string;
  readonly targetPartName: string | null;
  readonly contentType: string | null;
  readonly bytes: number;
  readonly byteLength?: number;
  readonly rasterMimeType?: 'image/png' | 'image/jpeg' | 'image/gif' | 'image/bmp' | 'image/webp' | null;
  readonly renderable?: boolean;
  /** R1.3 FINAL delta A — 텍스트 상자·그룹 등 그림 프레임이 아닌 도형은 `unsupportedShape`로 명시된다. */
  readonly unsupportedReason?: 'missingPart' | 'nonRaster' | 'tooLarge' | 'unsupportedShape';
  readonly widthEmu: number | null;
  readonly heightEmu: number | null;
  readonly docPr?: { readonly id?: number; readonly name?: string; readonly descr?: string };
  readonly anchor?: {
    readonly type?: string;
    readonly behindDoc?: boolean;
    readonly wrap?: string;
  } | null;
  /** A 엔진 additive — 문단·런 연결(런.imageOrdinal 우선). */
  readonly paragraphIndex?: number;
  readonly runIndex?: number;
}

export interface DocxParagraph {
  readonly index: number;
  readonly text: string;
  readonly styleId: string | null;
  /** 엔진이 병합해 돌려준 문단 서식(정렬 `alignment` · `pageBreakBefore` 등). 없으면 생략. */
  readonly resolved?: {
    readonly alignment?: string | null;
    readonly pageBreakBefore?: boolean | null;
  } | null;
  readonly runs: readonly DocxTextRun[];
}

export interface DocxRenderInspectValue {
  readonly format: 'docx';
  readonly partName: string;
  readonly isBody: boolean;
  readonly paragraphs: readonly DocxParagraph[];
  /** `include: ['images']`일 때 문서 순서의 그림 메타 목록. */
  readonly images?: readonly DocxImageInfo[];
  readonly warnings: readonly { readonly code: string; readonly detail: string }[];
  readonly truncated: boolean;
}

/* ── 엔진 호출 ────────────────────────────────────────────────────────── */

/**
 * 현재 슬라이드의 도형 변환·문단·런 서식을 읽는다.
 * 실패하면 null — 미리보기는 기존 평문 표시로 폴백한다(문서는 건드리지 않는다: `mutates:false`).
 */
export async function inspectPptxRender(
  doc: OfficeDocument,
  slidePosition: number,
): Promise<PptxRenderInspectValue | null> {
  if (doc.kind !== 'pptx') return null;
  try {
    const result = await doc.execute('pptx.render.inspect', {
      slideIndex: slidePosition,
      include: ['transform', 'text', 'picture', 'fill', 'line', 'table', 'theme'],
    });
    if (!result.ok) return null;
    return result.value as PptxRenderInspectValue;
  } catch {
    return null;
  }
}

/**
 * 지정한 파트(생략 시 본문)의 문단·런 서식을 읽는다.
 * `include: ['paragraphs']`만 요청해 응답을 문단으로 좁힌다.
 */
export async function inspectDocxRender(
  doc: OfficeDocument,
  partName?: string,
): Promise<DocxRenderInspectValue | null> {
  if (doc.kind !== 'docx') return null;
  try {
    const result = await doc.execute('docx.render.inspect', {
      include: ['paragraphs', 'images'],
      ...(partName === undefined ? {} : { partName }),
    });
    if (!result.ok) return null;
    return result.value as DocxRenderInspectValue;
  } catch {
    return null;
  }
}

/** 요소 종류 + shapeId 복합 키 — pptxgenjs 등 생성기가 <p:sp id="2">와 <p:graphicFrame id="2">에 같은 ID를 부여할 때 충돌을 방지한다. */
export function pptxElementKey(elementKind: string, shapeId: string): string {
  return `${elementKind}::${shapeId}`;
}

export function inferPptxElementKind(item: { readonly elementKind?: string; readonly kind?: string }): string {
  if (item.elementKind !== undefined && item.elementKind !== '') return item.elementKind;
  if (item.kind === 'table' || item.kind === 'chart') return 'graphicFrame';
  if (item.kind === 'picture') return 'picture';
  if (item.kind === 'connector') return 'connector';
  if (item.kind === 'group') return 'group';
  return 'shape';
}

/** 응답에서 슬라이드의 도형을 `(elementKind, shapeId)` 복합 키로 찾는 맵 — 동일 shapeId 충돌을 방지한다. */
export function pptxShapesByKey(
  value: PptxRenderInspectValue | null | undefined,
  slidePosition?: number,
): ReadonlyMap<string, PptxRenderShape> {
  const map = new Map<string, PptxRenderShape>();
  if (value === null || value === undefined) return map;
  const slide =
    value.slides.find((candidate) => slidePosition === undefined || candidate.slideIndex === slidePosition) ??
    value.slides[0];
  if (slide === undefined) return map;
  for (const shape of slide.shapes) {
    if (shape.shapeId === '') continue;
    const baseKey = pptxElementKey(shape.elementKind, shape.shapeId);
    if (!map.has(baseKey)) {
      map.set(baseKey, shape);
    } else {
      map.set(`${baseKey}::${shape.index}`, shape);
    }
  }
  return map;
}

/** 복합 키 맵(또는 구 shapeId 맵)에서 SlideItem에 대응하는 PptxRenderShape를 안전하게 조회한다. */
export function findPptxRenderShape(
  map: ReadonlyMap<string, PptxRenderShape>,
  item: { readonly shapeId: string; readonly elementKind?: string; readonly kind?: string; readonly name?: string | null },
): PptxRenderShape | undefined {
  const elementKind = inferPptxElementKind(item);
  const exact = map.get(pptxElementKey(elementKind, item.shapeId));
  if (exact !== undefined) {
    if (item.name == null || exact.name == null || exact.name === item.name) return exact;
    for (const candidate of map.values()) {
      if (candidate.elementKind === elementKind && candidate.shapeId === item.shapeId && candidate.name === item.name) {
        return candidate;
      }
    }
    return exact;
  }
  return map.get(item.shapeId);
}

/** 응답에서 슬라이드의 도형을 shapeId로 찾는 맵 — 그룹 자식도 포함한다. */
export function pptxShapesById(
  value: PptxRenderInspectValue | null | undefined,
  slidePosition?: number,
): ReadonlyMap<string, PptxRenderShape> {
  const map = new Map<string, PptxRenderShape>();
  if (value === null || value === undefined) return map;
  const slide =
    value.slides.find((candidate) => slidePosition === undefined || candidate.slideIndex === slidePosition) ??
    value.slides[0];
  if (slide === undefined) return map;
  for (const shape of slide.shapes) {
    if (shape.shapeId !== '' && !map.has(shape.shapeId)) map.set(shape.shapeId, shape);
  }
  return map;
}

/** 응답의 문단을 index로 찾는 맵. */
export function docxParagraphsByIndex(
  value: DocxRenderInspectValue | null | undefined,
): ReadonlyMap<number, DocxParagraph> {
  const map = new Map<number, DocxParagraph>();
  if (value === null || value === undefined) return map;
  for (const paragraph of value.paragraphs) map.set(paragraph.index, paragraph);
  return map;
}

/* ── DOCX drawing 런 ↔ images[] 연결 ──────────────────────────────────── */

/**
 * `docx.render.inspect`의 drawing 런과 images[] 항목을 잇는다.
 *
 * 우선순위: ① A 엔진 additive 필드(런.imageIndex · images.paragraphIndex/runIndex) →
 * ② 문서 순서 그대로 1:1(drawing 런 수 === images 수) → ③ 런.ordinal.
 * 개수가 어긋나고 명시 대응도 없으면 **억지로 붙이지 않는다**(엉뚱한 위치에 그림을 그리지 않는다).
 */
export interface DocxDrawingImageMatch {
  readonly paragraphIndex: number;
  readonly runIndex: number;
  readonly imageIndex: number;
  readonly image: DocxImageInfo;
}

export function docxDrawingImageMatches(
  value: DocxRenderInspectValue | null | undefined,
): ReadonlyMap<string, DocxDrawingImageMatch> {
  const map = new Map<string, DocxDrawingImageMatch>();
  if (value === null || value === undefined) return map;
  const images = value.images ?? [];
  if (images.length === 0) return map;
  const drawingRuns: Array<{ readonly paragraphIndex: number; readonly runIndex: number; readonly run: DocxTextRun }> = [];
  for (const paragraph of value.paragraphs) {
    paragraph.runs.forEach((run, runIndex) => {
      if (run.kind === 'drawing') drawingRuns.push({ paragraphIndex: paragraph.index, runIndex, run });
    });
  }
  if (drawingRuns.length === 0) return map;
  const hasExplicitParagraph = images.some((image) => image.paragraphIndex !== undefined);
  drawingRuns.forEach((drawing, ordinal) => {
    let imageIndex = -1;
    if (typeof drawing.run.imageOrdinal === 'number') {
      // A 엔진 additive 정본 — `images[].ordinal`과 1:1이다(순번이 배열 위치와 다를 수 있어 ordinal로 찾는다).
      const byOrdinal = images.findIndex((image) => image.ordinal === drawing.run.imageOrdinal);
      if (byOrdinal >= 0) imageIndex = byOrdinal;
    }
    if (imageIndex < 0 && typeof drawing.run.imageIndex === 'number' && images[drawing.run.imageIndex] !== undefined) {
      imageIndex = drawing.run.imageIndex;
    } else if (imageIndex < 0 && hasExplicitParagraph) {
      const match = images.findIndex(
        (image) =>
          image.paragraphIndex === drawing.paragraphIndex &&
          (image.runIndex === undefined || image.runIndex === drawing.runIndex),
      );
      if (match >= 0) imageIndex = match;
    } else if (imageIndex < 0 && drawingRuns.length === images.length) {
      imageIndex = ordinal;
    } else if (imageIndex < 0 && typeof drawing.run.ordinal === 'number' && images[drawing.run.ordinal] !== undefined) {
      imageIndex = drawing.run.ordinal;
    }
    if (imageIndex >= 0) {
      const image = images[imageIndex];
      if (image !== undefined) {
        map.set(`${drawing.paragraphIndex}:${drawing.runIndex}`, {
          paragraphIndex: drawing.paragraphIndex,
          runIndex: drawing.runIndex,
          imageIndex,
          image,
        });
      }
    }
  });
  return map;
}

/* ── 런 서식 → 화면 시각 속성 ─────────────────────────────────────────── */

/** 화면이 적용할 런 시각 속성 — PPTX·DOCX 공통 표현. */
export interface RunVisual {
  readonly bold: boolean;
  readonly italic: boolean;
  readonly underline: boolean;
  readonly strike: boolean;
  readonly color: string | null;
  readonly fontSizePt: number | null;
  readonly fontFamily: string | null;
  readonly highlight: string | null;
  readonly superscript: boolean;
  readonly subscript: boolean;
  readonly link: boolean;
  readonly uppercase: boolean;
}

const EMPTY_VISUAL: RunVisual = {
  bold: false,
  italic: false,
  underline: false,
  strike: false,
  color: null,
  fontSizePt: null,
  fontFamily: null,
  highlight: null,
  superscript: false,
  subscript: false,
  link: false,
  uppercase: false,
};

function isOn(value: string | null | undefined): boolean {
  return value !== null && value !== undefined && value !== '' && value !== 'none' && value !== 'noStrike';
}

/** `pptx.render.inspect` 런 형식 → 시각 속성. */
export function pptxRunVisual(
  format: PptxRunFormat | null | undefined,
  hyperlink?: { readonly relId: string; readonly targetPartName: string | null } | null,
): RunVisual {
  if (format === null || format === undefined) {
    return { ...EMPTY_VISUAL, link: hyperlink !== null && hyperlink !== undefined };
  }
  return {
    bold: format.bold === true,
    italic: format.italic === true,
    underline: isOn(format.underline),
    strike: isOn(format.strike),
    color: format.color?.resolvedHex ?? null,
    fontSizePt: format.fontSizePt,
    fontFamily: format.fontFamily.ea ?? format.fontFamily.latin ?? format.fontFamily.cs ?? null,
    highlight: format.highlight,
    superscript: false,
    subscript: false,
    link: hyperlink !== null && hyperlink !== undefined,
    uppercase: format.caps === 'all',
  };
}

/** `docx.render.inspect` 런 형식 → 시각 속성. */
export function docxRunVisual(
  format: DocxRunFormat | null | undefined,
  run?: { readonly kind?: string; readonly hyperlink?: { readonly relId: string; readonly target: string | null } | null },
): RunVisual {
  const link = run !== undefined && (run.kind === 'hyperlink' || (run.hyperlink !== null && run.hyperlink !== undefined));
  if (format === null || format === undefined) return { ...EMPTY_VISUAL, link };
  const halfPoints = format.fontSizeHalfPoints;
  return {
    bold: format.bold === true,
    italic: format.italic === true,
    underline: isOn(format.underline),
    strike: format.strike === true,
    color: format.color?.resolvedHex ?? null,
    fontSizePt: halfPoints === null || halfPoints === undefined ? null : halfPoints / 2,
    fontFamily: format.fontFamily.eastAsia ?? format.fontFamily.ascii ?? format.fontFamily.hAnsi ?? format.fontFamily.cs ?? null,
    highlight: format.highlight,
    superscript: format.vertAlign === 'superscript',
    subscript: format.vertAlign === 'subscript',
    link,
    uppercase: format.caps === 'all',
  };
}

const HIGHLIGHT_COLORS: Readonly<Record<string, string>> = {
  yellow: '#FFFF00',
  green: '#00FF00',
  cyan: '#00FFFF',
  magenta: '#FF00FF',
  blue: '#0000FF',
  red: '#FF0000',
  darkblue: '#000080',
  darkcyan: '#008080',
  darkgreen: '#008000',
  darkmagenta: '#800080',
  darkred: '#800000',
  darkyellow: '#808000',
  darkgray: '#808080',
  lightgray: '#C0C0C0',
  black: '#000000',
  white: '#FFFFFF',
};

/** 형광펜 표시 값을 CSS 색으로 푼다(모르면 null — 추측하지 않는다). */
export function highlightCss(value: string | null | undefined): string | null {
  if (value === null || value === undefined || value === '') return null;
  if (/^#[0-9a-fA-F]{6}$/.test(value)) return value;
  return HIGHLIGHT_COLORS[value.toLowerCase()] ?? null;
}

/** CSS 인라인 스타일로 옮길 수 있는 항목(React 비의존). */
export interface RunCss {
  readonly fontWeight?: number;
  readonly fontStyle?: 'italic';
  readonly textDecoration?: string;
  readonly color?: string;
  readonly fontSize?: number;
  readonly fontFamily?: string;
  readonly backgroundColor?: string;
  readonly verticalAlign?: string;
  readonly textTransform?: 'uppercase';
}

/**
 * 런 시각 속성 → CSS. `fontSizePx`는 호출자가 슬라이드/페이지 배율을 반영해 계산한다
 * (PPTX는 슬라이드 폭·인치 기준, DOCX는 100%=1pt→4/3px 기준).
 */
export function runVisualCss(visual: RunVisual | null | undefined, fontSizePx: number | null): RunCss {
  if (visual === null || visual === undefined) return {};
  const decorations: string[] = [];
  if (visual.underline) decorations.push('underline');
  if (visual.strike) decorations.push('line-through');
  const highlight = highlightCss(visual.highlight);
  return {
    ...(visual.bold ? { fontWeight: 700 } : {}),
    ...(visual.italic ? { fontStyle: 'italic' as const } : {}),
    ...(decorations.length > 0 ? { textDecoration: decorations.join(' ') } : {}),
    ...(visual.color !== null ? { color: visual.color } : {}),
    ...(fontSizePx !== null && visual.fontSizePt !== null ? { fontSize: fontSizePx } : {}),
    ...(visual.fontFamily !== null ? { fontFamily: visual.fontFamily } : {}),
    ...(highlight !== null ? { backgroundColor: highlight } : {}),
    ...(visual.superscript ? { verticalAlign: 'super' } : visual.subscript ? { verticalAlign: 'sub' } : {}),
    ...(visual.uppercase ? { textTransform: 'uppercase' as const } : {}),
  };
}

/** 런 시각 속성 → 테스트·디버그용 `data-*` 속성(문자열 값만). */
export function runVisualDataAttrs(visual: RunVisual | null | undefined): Record<string, string> {
  if (visual === null || visual === undefined) return {};
  return {
    'data-bold': visual.bold ? 'true' : 'false',
    'data-italic': visual.italic ? 'true' : 'false',
    'data-underline': visual.underline ? 'true' : 'false',
    'data-strike': visual.strike ? 'true' : 'false',
    ...(visual.color !== null ? { 'data-color': visual.color } : {}),
    ...(visual.fontSizePt !== null ? { 'data-font-size': String(visual.fontSizePt) } : {}),
    ...(visual.fontFamily !== null ? { 'data-font-family': visual.fontFamily } : {}),
    ...(visual.highlight !== null ? { 'data-highlight': visual.highlight } : {}),
    ...(visual.link ? { 'data-hyperlink': 'true' } : {}),
  };
}

/** PPTX 문단 정렬 토큰(`a:pPr@algn`) → CSS `text-align`. */
export function pptxAlignmentCss(alignment: string | null | undefined): 'left' | 'center' | 'right' | 'justify' | null {
  switch (alignment) {
    case 'ctr':
      return 'center';
    case 'r':
      return 'right';
    case 'just':
    case 'justLow':
    case 'dist':
      return 'justify';
    case 'l':
      return 'left';
    default:
      return null;
  }
}
