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

/**
 * 인라인 텍스트 편집 커밋 → 엔진 op 목록.
 *
 * - 문단 수가 같으면 바뀐 문단만 `pptx.text.edit`(문단별 `mergeKey`로 연속 커밋을 한 Undo 단위로 묶는다).
 * - 문단이 늘면 초과 문단을 `pptx.paragraph.insert`로 넣는다.
 * - 문단이 줄면 초과 문단을 비운 뒤 `pptx.paragraph.merge`로 뒤에서 합친다.
 * - 텍스트 본문이 아예 없는 도형(`paragraphCount === 0`)은 `pptx.shape.setText`로 첫 본문을 만든다.
 */
export function textCommitOps(
  target: { readonly slideIndex: number; readonly shapeId: string; readonly paragraphCount: number },
  oldText: string,
  newText: string,
): PptxOp[] {
  const normalizedNew = newText.replace(/\r\n?/g, '\n');
  const newParagraphs = normalizedNew.split('\n');
  const base = { slideIndex: target.slideIndex, shapeId: target.shapeId };
  const targetRefBase = `pptx:${target.slideIndex}:${target.shapeId}`;

  if (target.paragraphCount <= 0) {
    if (oldText === normalizedNew) return [];
    return [
      {
        functionId: 'pptx.shape.setText',
        request: { ...base, paragraphs: newParagraphs },
        label: '텍스트 입력',
        targetRef: targetRefBase,
      },
    ];
  }

  const oldParagraphs = paragraphsOf(oldText, target.paragraphCount);
  const oldCount = oldParagraphs.length;
  const newCount = newParagraphs.length;
  // 범위 밖 런은 엔진이 원문 그대로 두므로 문단 전체가 아닌 최소 변경 구간만 보낸다 —
  // 혼합 서식(굵게·색상·기울임 등)이 있는 문단에서 미편집 런의 서식 손실을 막는다.
  const editOp = (index: number, before: string, after: string): PptxOp => {
    const edit = computeMinimalTextEdit(before, after) ?? { start: 0, end: before.length, text: after };
    return {
      functionId: 'pptx.text.edit',
      request: {
        ...base,
        paragraphIndex: index,
        start: edit.start,
        end: edit.end,
        text: edit.text,
        expectedText: before,
      },
      label: '텍스트 편집',
      targetRef: `${targetRefBase}:p:${index}`,
      mergeKey: `pptx:text:${target.slideIndex}:${target.shapeId}:${index}`,
    };
  };

  const ops: PptxOp[] = [];
  if (newCount === oldCount) {
    for (let index = 0; index < oldCount; index += 1) {
      if (oldParagraphs[index] !== newParagraphs[index]) {
        ops.push(editOp(index, oldParagraphs[index] as string, newParagraphs[index] as string));
      }
    }
    return ops;
  }

  if (newCount > oldCount) {
    for (let index = 0; index < oldCount; index += 1) {
      if (oldParagraphs[index] !== newParagraphs[index]) {
        ops.push(editOp(index, oldParagraphs[index] as string, newParagraphs[index] as string));
      }
    }
    for (let index = oldCount; index < newCount; index += 1) {
      ops.push({
        functionId: 'pptx.paragraph.insert',
        request: {
          ...base,
          paragraphIndex: index,
          text: newParagraphs[index] ?? '',
          templateParagraphIndex: Math.max(0, oldCount - 1),
        },
        label: '문단 추가',
        targetRef: `${targetRefBase}:p:${index}`,
      });
    }
    return ops;
  }

  // 문단 감소 — 초과 문단을 비우고 뒤에서 합친 뒤 남은 문단 텍스트를 고친다.
  for (let index = newCount; index < oldCount; index += 1) {
    const before = oldParagraphs[index] as string;
    ops.push(editOp(index, before, ''));
  }
  for (let remaining = oldCount; remaining > newCount; remaining -= 1) {
    ops.push({
      functionId: 'pptx.paragraph.merge',
      request: { ...base, paragraphIndex: newCount - 1 },
      label: '문단 합치기',
      targetRef: `${targetRefBase}:p:${newCount - 1}`,
    });
  }
  for (let index = 0; index < newCount; index += 1) {
    if (oldParagraphs[index] !== newParagraphs[index]) {
      ops.push(editOp(index, oldParagraphs[index] as string, newParagraphs[index] as string));
    }
  }
  return ops;
}
