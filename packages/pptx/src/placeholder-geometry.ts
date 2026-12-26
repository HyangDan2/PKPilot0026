/**
 * PPTX placeholder 도형의 누락된 `<a:xfrm>` 좌표를 `slideLayout` → `slideMaster` → 기본 박스 순으로 해석한다.
 */
import type { ShapeGeometry, ShapeRecord } from '@pkpilot0026/opc';

export interface SlideSizeEmu {
  readonly cx: number;
  readonly cy: number;
}

export type PlaceholderGeometrySource =
  | 'shape'
  | 'layout-placeholder'
  | 'master-placeholder'
  | 'default-placeholder';

const DEFAULT_SLIDE_CX = 12_192_000;
const DEFAULT_SLIDE_CY = 6_858_000;

/**
 * 슬라이드 레이아웃/마스터의 placeholder 목록에서 `idx` → `type` → 대안 타입 순으로 일치 도형을 찾는다.
 */
export function findPlaceholderMatch(
  shapes: readonly ShapeRecord[],
  type: string,
  idx: number | null,
): ShapeRecord | null {
  if (idx !== null) {
    const byIdx = shapes.find(
      (shape) => shape.placeholderIndex !== null && Number(shape.placeholderIndex) === idx,
    );
    if (byIdx) return byIdx;
  }
  const byType = shapes.find((shape) => shape.placeholderType === type);
  if (byType) return byType;
  if (type === 'ctrTitle') return shapes.find((shape) => shape.placeholderType === 'title') ?? null;
  if (type === 'title') return shapes.find((shape) => shape.placeholderType === 'ctrTitle') ?? null;
  if (type === 'subTitle' || type === 'obj' || type === 'tbl' || type === 'chart' || type === 'pic') {
    return shapes.find((shape) => shape.placeholderType === 'body') ?? null;
  }
  return null;
}

/**
 * 레이아웃/마스터 어느 쪽에도 `<a:xfrm>`이 없을 때 쓰는 합리적인 기본 placeholder 박스(EMU).
 */
export function defaultPlaceholderGeometry(type: string, slideSize: SlideSizeEmu): ShapeGeometry {
  const cx = slideSize.cx > 0 ? slideSize.cx : DEFAULT_SLIDE_CX;
  const cy = slideSize.cy > 0 ? slideSize.cy : DEFAULT_SLIDE_CY;
  switch (type) {
    case 'title':
    case 'ctrTitle':
      return {
        x: Math.round(cx * 0.05),
        y: Math.round(cy * 0.04),
        cx: Math.round(cx * 0.9),
        cy: Math.round(cy * 0.14),
        rotation: 0,
        flipH: false,
        flipV: false,
      };
    case 'subTitle':
      return {
        x: Math.round(cx * 0.1),
        y: Math.round(cy * 0.22),
        cx: Math.round(cx * 0.8),
        cy: Math.round(cy * 0.12),
        rotation: 0,
        flipH: false,
        flipV: false,
      };
    case 'dt':
      return {
        x: Math.round(cx * 0.05),
        y: Math.round(cy * 0.91),
        cx: Math.round(cx * 0.25),
        cy: Math.round(cy * 0.06),
        rotation: 0,
        flipH: false,
        flipV: false,
      };
    case 'ftr':
      return {
        x: Math.round(cx * 0.34),
        y: Math.round(cy * 0.91),
        cx: Math.round(cx * 0.32),
        cy: Math.round(cy * 0.06),
        rotation: 0,
        flipH: false,
        flipV: false,
      };
    case 'sldNum':
      return {
        x: Math.round(cx * 0.72),
        y: Math.round(cy * 0.91),
        cx: Math.round(cx * 0.23),
        cy: Math.round(cy * 0.06),
        rotation: 0,
        flipH: false,
        flipV: false,
      };
    default:
      return {
        x: Math.round(cx * 0.05),
        y: Math.round(cy * 0.2),
        cx: Math.round(cx * 0.9),
        cy: Math.round(cy * 0.72),
        rotation: 0,
        flipH: false,
        flipV: false,
      };
  }
}

/**
 * 도형 자체 좌표가 없으면 placeholder 상속 체인(`layout` → `master` → 기본 박스)에서 좌표를 해석한다.
 */
export function resolvePlaceholderGeometryForRecord(
  record: ShapeRecord,
  layoutPlaceholders: readonly ShapeRecord[],
  masterPlaceholders: readonly ShapeRecord[],
  slideSize: SlideSizeEmu,
): { geometry: ShapeGeometry; source: PlaceholderGeometrySource } | null {
  if (record.geometry !== null) {
    return { geometry: record.geometry, source: 'shape' };
  }
  if (record.placeholderType === null) return null;
  const idx = record.placeholderIndex === null ? null : Number(record.placeholderIndex);
  const normalizedIdx = idx !== null && Number.isFinite(idx) ? idx : null;
  const layoutMatch = findPlaceholderMatch(layoutPlaceholders, record.placeholderType, normalizedIdx);
  if (layoutMatch?.geometry != null) {
    return { geometry: layoutMatch.geometry, source: 'layout-placeholder' };
  }
  const masterMatch = findPlaceholderMatch(masterPlaceholders, record.placeholderType, normalizedIdx);
  if (masterMatch?.geometry != null) {
    return { geometry: masterMatch.geometry, source: 'master-placeholder' };
  }
  return {
    geometry: defaultPlaceholderGeometry(record.placeholderType, slideSize),
    source: 'default-placeholder',
  };
}
