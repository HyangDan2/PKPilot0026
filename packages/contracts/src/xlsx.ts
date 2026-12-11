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

export interface RangeView {
  sheet: string;
  /** 범위 주소 (예: `A1:F20`). */
  address: string;
  rows: CellValue[][];
}

export interface XlsxEngineSurface {
  readUsedRange(ctx: ExecutionContext, sheet: string): Promise<ExecutionResult<RangeView>>;
  setCellValue(ctx: ExecutionContext, ref: CellRef, value: CellValue): Promise<ExecutionResult<CellRef>>;
  /** 쓰기 때마다 보고해야 하는 "건드리지 않은 파트" 목록. */
  preservedParts(ctx: ExecutionContext): Promise<string[]>;
}
