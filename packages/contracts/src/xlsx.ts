/**
 * `XlsxEngineSurface` — Pickle B의 XLSX 엔진이 구현하는 공용 경계.
 *
 * B는 자기 모델(`packages/xlsx/src/model.ts`)을 그대로 쓰되, 실행 봉투·오류 코드·
 * 리비전·PartStore는 이 계약을 따른다. 함수 카탈로그만 다르다.
 */

import type { ExecutionContext } from './identity.js';
import type { ExecutionResult } from './result.js';

export interface CellRef {
  sheet: string;
  /** A1 표기 (예: `B7`). */
  address: string;
}

export type CellValue =
  | { kind: 'empty' }
  | { kind: 'string'; value: string }
  | { kind: 'number'; value: number }
  | { kind: 'boolean'; value: boolean }
  | { kind: 'error'; value: string }
  | { kind: 'formula'; formula: string; result?: CellValue };

/** `xlsx.sheet.read` 그리기 앵커 좌표 — 0-기반 행·열과 오프셋(EMU). */
export interface SheetDrawingPointView {
  readonly col: number;
  readonly colOff: number;
  readonly row: number;
  readonly rowOff: number;
}

/** 앵커 안 도형 하나. `picture`이고 `renderable:true`면 `targetPartName`을 `readMediaPart`로 읽어 그린다. */
export interface SheetDrawingShapeView {
  readonly kind: 'picture' | 'chart' | 'table' | 'diagram' | 'shape' | 'connector' | 'group' | 'other';
  readonly name: string | null;
  readonly description: string | null;
  readonly relId: string | null;
  readonly targetPartName: string | null;
  readonly contentType: string | null;
  readonly rasterMimeType: 'image/png' | 'image/jpeg' | 'image/gif' | 'image/bmp' | 'image/webp' | null;
  readonly byteLength: number | null;
  readonly renderable: boolean;
  readonly unsupportedReason?: string;
  readonly grouped?: boolean;
}

/** `xl/drawings/drawingN.xml` 앵커 하나 — 기본 셀 앵커 배치(그림)와 위치 메타. */
export interface SheetDrawingAnchorView {
  readonly kind: 'twoCellAnchor' | 'oneCellAnchor' | 'absoluteAnchor';
  readonly partName: string;
  readonly editAs?: string;
  readonly from?: SheetDrawingPointView;
  readonly to?: SheetDrawingPointView;
  readonly ext?: { readonly cx: number; readonly cy: number };
  readonly pos?: { readonly x: number; readonly y: number };
  readonly shapes: SheetDrawingShapeView[];
}

export interface RangeView {
  sheet: string;
  /** 범위 주소 (예: `A1:F20`). */
  address: string;
  rows: CellValue[][];
  /** R1.3 FINAL additive — 시트에 그리기 앵커가 있을 때만 있다(읽기 전용). */
  drawings?: SheetDrawingAnchorView[];
}

export interface XlsxEngineSurface {
  readUsedRange(ctx: ExecutionContext, sheet: string): Promise<ExecutionResult<RangeView>>;
  setCellValue(ctx: ExecutionContext, ref: CellRef, value: CellValue): Promise<ExecutionResult<CellRef>>;
  /** 쓰기 때마다 보고해야 하는 "건드리지 않은 파트" 목록. */
  preservedParts(ctx: ExecutionContext): Promise<string[]>;
}
