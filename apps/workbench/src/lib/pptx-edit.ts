/**
 * PPTX 캔버스 직접 편집 순수 계산 — R1.1 M-1 / B1.
 *
 * 화면(인치·도)과 엔진(EMU·도) 사이를 옮기고, 드래그 리사이즈·회전, 선택 도형 조작
 * (복제·z-order·삭제), 인라인 텍스트 편집을 계약 함수 요청(`pptx.*`)으로 만든다.
 * DOM·React에 의존하지 않아 Vitest에서 그대로 검증한다(실제 실행은 엔진 커널 경유).
 */
import { computeMinimalTextEdit } from './text-diff';

export const EMU_PER_INCH = 914_400;
/** 리사이즈 최소 크기(인치) — 0 크기 도형이 사라지지 않게 한다. */
export const MIN_SHAPE_INCH = 0.1;
/** 복제 기본 오프셋(인치) — 원본과 겹쳐 보이지 않게 살짝 옮긴다. */
export const DEFAULT_DUPLICATE_OFFSET_INCH = 0.2;

export interface PptxGeometry {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  /** 도 단위 회전(−180 ~ 180). */
  readonly rotation: number;
}

export type PptxHandle = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';
export type PptxZOrder = 'front' | 'back' | 'forward' | 'backward';

export const PPTX_HANDLES: readonly PptxHandle[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];

/** 워크벤치가 실행하는 엔진 op 하나 — App의 `runOfficeOps`가 히스토리 힌트와 함께 실행한다. */
export interface PptxOp {
  readonly functionId: string;
  readonly request: Record<string, unknown>;
  readonly label: string;
  readonly targetRef?: string;
  readonly mergeKey?: string;
}

export function toEmu(inches: number): number {
  return Math.round(inches * EMU_PER_INCH);
}

export function fromEmu(emu: number): number {
  return emu / EMU_PER_INCH;
}

/** 회전을 계약 범위(−360..360) 안의 −180..180 도로 정규화한다. */
export function normalizeRotation(degrees: number): number {
  let value = degrees % 360;
  if (value > 180) value -= 360;
  if (value <= -180) value += 360;
  return Math.round(value * 100) / 100;
}

/** 8방향 핸들 드래그 — 반대쪽 변을 고정하고 최소 크기 아래로 줄이지 않는다. */
export function resizeGeometry(start: PptxGeometry, handle: PptxHandle, dxIn: number, dyIn: number): PptxGeometry {
  const west = handle === 'nw' || handle === 'w' || handle === 'sw';
  const east = handle === 'ne' || handle === 'e' || handle === 'se';
  const north = handle === 'nw' || handle === 'n' || handle === 'ne';
  const south = handle === 'sw' || handle === 's' || handle === 'se';
  let { x, y, width, height } = start;
  if (east) width = Math.max(MIN_SHAPE_INCH, start.width + dxIn);
  if (west) {
    const right = start.x + start.width;
    width = Math.max(MIN_SHAPE_INCH, start.width - dxIn);
    x = right - width;
  }
  if (south) height = Math.max(MIN_SHAPE_INCH, start.height + dyIn);
  if (north) {
    const bottom = start.y + start.height;
    height = Math.max(MIN_SHAPE_INCH, start.height - dyIn);
    y = bottom - height;
  }
  return { x, y, width, height, rotation: start.rotation };
}

/** 화면 좌표 기준 각도(도). `atan2` 결과를 그대로 쓴다. */
export function pointerAngleDeg(centerX: number, centerY: number, pointerX: number, pointerY: number): number {
  return (Math.atan2(pointerY - centerY, pointerX - centerX) * 180) / Math.PI;
}

/** 회전 핸들 드래그 — 시작 각도 차이만큼 시작 회전에 더한다. */
export function rotationFromDrag(
  startRotation: number,
  startPointerAngle: number,
  currentPointerAngle: number,
): number {
  return normalizeRotation(startRotation + (currentPointerAngle - startPointerAngle));
}

/** 이동 드래그 결과 — 슬라이드 밖으로 완전히 나가지 않게 x·y만 경계 안으로 묶는다. */
export function moveGeometry(
  start: PptxGeometry,
  dxIn: number,
  dyIn: number,
  slide: { readonly widthIn: number; readonly heightIn: number },
): PptxGeometry {
  const maxX = Math.max(0, slide.widthIn - start.width);
  const maxY = Math.max(0, slide.heightIn - start.height);
  const clamp = (value: number, max: number): number => Math.min(Math.max(value, 0), max);
  return {
    x: clamp(start.x + dxIn, maxX),
    y: clamp(start.y + dyIn, maxY),
    width: start.width,
    height: start.height,
    rotation: start.rotation,
  };
}

export function geometryOp(
  slideIndex: number,
  shapeId: string,
  geometry: PptxGeometry,
  label = '도형 조정',
): PptxOp {
  return {
    functionId: 'pptx.shape.setGeometry',
    request: {
      slideIndex,
      shapeId,
      x: toEmu(geometry.x),
      y: toEmu(geometry.y),
      cx: Math.max(1, toEmu(geometry.width)),
      cy: Math.max(1, toEmu(geometry.height)),
      rotation: normalizeRotation(geometry.rotation),
    },
    label,
    targetRef: `pptx:${slideIndex}:${shapeId}`,
  };
}

export function deleteOp(slideIndex: number, shapeId: string): PptxOp {
  return {
    functionId: 'pptx.shape.delete',
    request: { slideIndex, shapeId },
    label: '도형 삭제',
    targetRef: `pptx:${slideIndex}:${shapeId}`,
  };
}

export function duplicateOp(
  slideIndex: number,
  shapeId: string,
  dxIn = DEFAULT_DUPLICATE_OFFSET_INCH,
  dyIn = DEFAULT_DUPLICATE_OFFSET_INCH,
): PptxOp {
  return {
    functionId: 'pptx.shape.duplicate',
    request: { slideIndex, shapeId, dx: toEmu(dxIn), dy: toEmu(dyIn) },
    label: '도형 복제',
    targetRef: `pptx:${slideIndex}:${shapeId}`,
  };
}

const ZORDER_LABEL: Readonly<Record<PptxZOrder, string>> = {
  front: '맨 앞으로',
  forward: '앞으로 한 단계',
  backward: '뒤로 한 단계',
  back: '맨 뒤로',
};

export function zOrderOp(slideIndex: number, shapeId: string, order: PptxZOrder): PptxOp {
  return {
    functionId: 'pptx.shape.setZOrder',
    request: { slideIndex, shapeId, order },
    label: `Z 순서 · ${ZORDER_LABEL[order]}`,
    targetRef: `pptx:${slideIndex}:${shapeId}`,
  };
}

/** 도형의 평문(문단 `\n` 연결)을 문단 배열로 맞춘다 — 문단 수는 엔진의 `paragraphCount`. */
export function paragraphsOf(text: string, paragraphCount: number): string[] {
  const split = text.replace(/\r\n?/g, '\n').split('\n');
  const count = Math.max(0, paragraphCount);
  return Array.from({ length: count }, (_, index) => split[index] ?? '');
}

/** 공급자 문단 대상 — 슬라이드 위치(1부터)·도형 id·문단 순번(0부터). */
export interface PptxParagraphTarget {
  readonly slideIndex: number;
  readonly shapeId: string;
  readonly paragraphIndex: number;
}

/** `pptx.paragraph.split` 결과 — 엔진 `PptxParagraphSplitValue` 가운데 화면이 쓰는 부분. */
export interface PptxSplitResult {
  readonly ok: boolean;
  readonly left?: string;
  readonly right?: string;
  readonly insertedIndex?: number;
}

/** `pptx.paragraph.merge` 결과 — 엔진 `PptxParagraphMergeValue` 가운데 화면이 쓰는 부분. */
export interface PptxMergeResult {
  readonly ok: boolean;
  readonly mergedText?: string;
  readonly mergedIndex?: number;
}

/**
 * 문단 하나의 평문 편집 → `pptx.text.edit` op 1개(바뀐 점이 없으면 null).
 *
 * 범위 밖 런은 엔진이 원문 그대로 두므로 문단 전체가 아닌 **최소 변경 구간**만 보낸다 —
 * 혼합 서식(굵게·색상·기울임 등)이 있는 문단에서 미편집 런의 서식 손실을 막는다.
 * 같은 문단의 연속 편집은 `mergeKey`로 한 Undo 단위에 묶는다.
 */
export function pptxTextCommitOp(target: PptxParagraphTarget, before: string, after: string): PptxOp | null {
  if (before === after) return null;
  const edit = computeMinimalTextEdit(before, after) ?? { start: 0, end: before.length, text: after };
  const targetRefBase = `pptx:${target.slideIndex}:${target.shapeId}`;
  return {
    functionId: 'pptx.text.edit',
    request: {
      slideIndex: target.slideIndex,
      shapeId: target.shapeId,
      paragraphIndex: target.paragraphIndex,
      start: edit.start,
      end: edit.end,
      text: edit.text,
      expectedText: before,
    },
    label: '텍스트 편집',
    targetRef: `${targetRefBase}:p:${target.paragraphIndex}`,
    mergeKey: `pptx:text:${target.slideIndex}:${target.shapeId}:${target.paragraphIndex}`,
  };
}

/**
 * Enter — 캐럿 위치(`offset`)에서 문단을 둘로 나눈다(`pptx.paragraph.split` 1회).
 *
 * `expectedText`는 분할 직전 문단 평문(낙관적 잠금)이다 — 문단이 바뀌었으면 먼저
 * `pptx.text.edit`로 반영한 뒤 그 결과 평문을 넘겨야 한다. 엔진이 분할한 새 문단은
 * 왼쪽 문단의 `a:pPr`(글머리 수준·정렬 등)와 경계 런의 `a:rPr`를 그대로 물려받는다.
 */
export function pptxSplitOp(
  slideIndex: number,
  shapeId: string,
  paragraphIndex: number,
  offset: number,
  expectedText: string,
): PptxOp {
  return {
    functionId: 'pptx.paragraph.split',
    request: { slideIndex, shapeId, paragraphIndex, offset, expectedText },
    label: '문단 나누기',
    targetRef: `pptx:${slideIndex}:${shapeId}:p:${paragraphIndex}`,
  };
}

/**
 * 문단 선두 Backspace — `paragraphIndex` 문단과 `paragraphIndex+1` 문단을 합친다
 * (`pptx.paragraph.merge` 1회). 엔진은 왼쪽 문단의 `a:pPr`를 유지하고, 뒤 문단의 런은
 * 런 속성 그대로 이어 붙인다.
 */
export function pptxMergeOp(slideIndex: number, shapeId: string, paragraphIndex: number): PptxOp {
  return {
    functionId: 'pptx.paragraph.merge',
    request: { slideIndex, shapeId, paragraphIndex },
    label: '문단 합치기',
    targetRef: `pptx:${slideIndex}:${shapeId}:p:${paragraphIndex}`,
  };
}

/** 본문이 아예 없는 도형(`paragraphCount === 0`)의 첫 텍스트 — `pptx.shape.setText` 1회. */
export function pptxSetShapeTextOp(
  slideIndex: number,
  shapeId: string,
  paragraphs: readonly string[],
): PptxOp | null {
  if (paragraphs.length === 0) return null;
  return {
    functionId: 'pptx.shape.setText',
    request: { slideIndex, shapeId, paragraphs: [...paragraphs] },
    label: '텍스트 입력',
    targetRef: `pptx:${slideIndex}:${shapeId}`,
  };
}

/** 여러 줄 붙여넣기 실행 결과 — 화면이 편집기를 옮길 위치와 값. */
export interface PptxPasteResult {
  readonly ok: boolean;
  readonly paragraphIndex?: number;
  readonly value?: string;
  readonly caret?: number;
}

/** 여러 줄 붙여넣기의 실행 계획 — 복수 op(텍스트 편집 + 분할×N)와 편집기 최종 상태. */
export interface PptxPastePlan {
  readonly ops: PptxOp[];
  /** 붙여넣기 뒤 편집기가 옮겨 가는 문단 index(마지막 줄). */
  readonly paragraphIndex: number;
  /** 그 문단의 최종 텍스트. */
  readonly value: string;
  /** 그 문단 안 캐럿 위치 — 붙여넣은 마지막 줄 끝. */
  readonly caret: number;
}

/**
 * 문단 편집기의 **여러 줄 붙여넣기** → 엔진 op 열(텍스트 편집 1회 + `pptx.paragraph.split`×N).
 *
 * 한 줄 이하이면 null(기본 붙여넣기 동작 — onChange의 보통 텍스트 편집으로 처리된다).
 * 여러 줄이면 선택 구간을 줄 단위로 나눠 문단으로 만든다: 엔진 상태 `original`에서 현재
 * 편집기 값 `currentValue`의 선택 구간 `[start,end)`을 줄바꿈 없는 합친 텍스트로 바꾼 뒤
 * (`pptx.text.edit`), 줄 경계에서 차례로 분할한다. 복수 op이므로 실행기는 엔진 트랜잭션으로
 * 묶어 한 동작 = Undo 1단계로 처리한다(lib/office-edit).
 */
export function pptxMultilinePasteOps(
  target: PptxParagraphTarget,
  original: string,
  currentValue: string,
  selection: { readonly start: number; readonly end: number },
  pastedText: string,
): PptxPastePlan | null {
  const clip = pastedText.replace(/\r\n?/g, '\n');
  const lines = clip.split('\n');
  if (lines.length <= 1) return null;
  const start = Math.min(Math.max(selection.start, 0), currentValue.length);
  const end = Math.min(Math.max(selection.end, start), currentValue.length);
  const prefix = currentValue.slice(0, start);
  const suffix = currentValue.slice(end);
  const joined = prefix + lines.join('') + suffix;

  const ops: PptxOp[] = [];
  const edit = pptxTextCommitOp(target, original, joined);
  if (edit !== null) ops.push(edit);

  let expected = joined;
  for (let line = 0; line < lines.length - 1; line += 1) {
    const offset = line === 0 ? prefix.length + (lines[0] as string).length : (lines[line] as string).length;
    ops.push(pptxSplitOp(target.slideIndex, target.shapeId, target.paragraphIndex + line, offset, expected));
    expected = lines.slice(line + 1).join('') + suffix;
  }

  const lastIndex = lines.length - 1;
  return {
    ops,
    paragraphIndex: target.paragraphIndex + lastIndex,
    value: (lines[lastIndex] as string) + suffix,
    caret: (lines[lastIndex] as string).length,
  };
}

/**
 * 문단 수가 **같은** 인라인 텍스트 편집 커밋 → 엔진 op 목록(바뀐 문단만 `pptx.text.edit`).
 *
 * R1.1 M-2 교정: 문단 수가 바뀌는 편집(Enter 분할·선두 Backspace 병합)은 위치 인덱스로
 * 뒤 문단을 다시 쓰지 않고 캐럿 기반 `pptxSplitOp`/`pptxMergeOp` 1회로 보낸다 — 이 함수는
 * 문단 수가 같은 일반 인라인 편집 전용이며, 문단 수가 다르면 호출부 버그로 간주해 거부한다.
 * 텍스트 본문이 아예 없는 도형(`paragraphCount === 0`)은 `pptx.shape.setText`로 첫 본문을 만든다.
 */
export function textCommitOps(
  target: { readonly slideIndex: number; readonly shapeId: string; readonly paragraphCount: number },
  oldText: string,
  newText: string,
): PptxOp[] {
  const normalizedNew = newText.replace(/\r\n?/g, '\n');
  const newParagraphs = normalizedNew.split('\n');

  if (target.paragraphCount <= 0) {
    if (oldText === normalizedNew) return [];
    const op = pptxSetShapeTextOp(target.slideIndex, target.shapeId, newParagraphs);
    return op === null ? [] : [op];
  }

  const oldParagraphs = paragraphsOf(oldText, target.paragraphCount);
  if (newParagraphs.length !== oldParagraphs.length) {
    throw new Error(
      `문단 수가 바뀌는 PPTX 편집(${oldParagraphs.length}→${newParagraphs.length})은 캐럿 기반 split/merge로 처리한다`,
    );
  }
  const ops: PptxOp[] = [];
  for (let index = 0; index < oldParagraphs.length; index += 1) {
    const op = pptxTextCommitOp(
      { slideIndex: target.slideIndex, shapeId: target.shapeId, paragraphIndex: index },
      oldParagraphs[index] as string,
      newParagraphs[index] as string,
    );
    if (op !== null) ops.push(op);
  }
  return ops;
}
