/**
 * PPTX 인벤토리 뷰 — OPC 스캐너의 원시 기록을 계약·Workbench가 쓰는 모양으로 옮긴다.
 *
 * 좌표는 OOXML 원단위(EMU, 1/914400 inch)를 그대로 싣고, 표시용 인치 값을 함께 준다.
 * 반올림한 인치만 주면 왕복 변환에서 오차가 생기므로 원값이 정본이다.
 */

import type { ObjectLocator } from '@pkpilot0026/contracts';
import type { ShapeElementKind, ShapeRecord } from '@pkpilot0026/opc';

export interface PptxGeometryView {
  x: number;
  y: number;
  cx: number;
  cy: number;
  rotation: number;
  flipH: boolean;
  flipV: boolean;
  inches: { x: number; y: number; width: number; height: number };
}

export interface PptxShapeView {
  slideIndex: number;
  partName: string;
  /** 슬라이드 파트 안 등장 순서(0부터). */
  index: number;
  shapeId: string;
  name: string | null;
  description: string | null;
  elementKind: ShapeElementKind;
  placeholderType: string | null;
  placeholderIndex: string | null;
  geometry: PptxGeometryView | null;
  text: string;
  paragraphCount: number;
  runCount: number;
  table: { rows: number; cols: number } | null;
  graphicUri: string | null;
  embedId: string | null;
  depth: number;
  parentShapeId: string | null;
  /** 이 도형을 가리키는 계약 로케이터. */
  locator: ObjectLocator;
}

const EMU_PER_INCH = 914_400;

function round(value: number): number {
  return Math.round((value / EMU_PER_INCH) * 10_000) / 10_000;
}

export function toShapeView(slideIndex: number, record: ShapeRecord): PptxShapeView {
  const shapeId = record.shapeId ?? '';
  return {
    slideIndex,
    partName: record.partName,
    index: record.index,
    shapeId,
    name: record.name,
    description: record.description,
    elementKind: record.elementKind,
    placeholderType: record.placeholderType,
    placeholderIndex: record.placeholderIndex,
    geometry: record.geometry
      ? {
          ...record.geometry,
          inches: {
            x: round(record.geometry.x),
            y: round(record.geometry.y),
            width: round(record.geometry.cx),
            height: round(record.geometry.cy),
          },
        }
      : null,
    text: record.text,
    paragraphCount: record.paragraphCount,
    runCount: record.runCount,
    table: record.table,
    graphicUri: record.graphicUri,
    embedId: record.embedId,
    depth: record.depth,
    parentShapeId: record.parentShapeId,
    locator: {
      slideIndex,
      shapeId,
    },
  };
}
