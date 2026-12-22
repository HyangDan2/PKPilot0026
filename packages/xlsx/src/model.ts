/**
 * XLSX 문서 모델 — 순수 TypeScript.
 *
 * 이 파일은 DOM·Node.js API를 참조하지 않는다. 브라우저·Node·Tauri WebView 어디서든
 * 같은 모델을 쓰고, 실제 파일 입출력(`Uint8Array`)은 드라이버 계층(`./exceljs`)이 맡는다.
 */

/** 셀에 담기는 원시 값. */
export type CellScalar = string | number | boolean | null;

/** 수식 셀. `formula`는 선행 `=` 없이 정규화해 보관한다. */
export interface CellFormula {
  readonly formula: string;
  /** 파일에 캐시된 계산 결과(있으면). 재계산 엔진은 Gate B1 범위. */
  readonly result?: CellScalar;
}

export type CellValue = CellScalar | CellFormula;

export type HAlign = 'left' | 'center' | 'right';

/** 기본 테두리 선 스타일(§0 기본 테두리 — OOXML ST_BorderStyle 부분집합). */
export type BorderLineStyle = 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double';

/**
 * 셀 기본 테두리 — 네 면(위·오른쪽·아래·왼쪽)의 선 스타일과 공통 색.
 * 면별로 다른 색·대각선·기타 세부 스타일은 모델에 담지 않는다(R1.3 제한).
 */
export interface CellBorder {
  readonly top?: BorderLineStyle;
  readonly right?: BorderLineStyle;
  readonly bottom?: BorderLineStyle;
  readonly left?: BorderLineStyle;
  /** 테두리 색 `#RRGGBB`(생략하면 OOXML 자동/기본 색). */
  readonly color?: string;
}

/** 셀 서식 — OOXML의 styleId를 그대로 노출하지 않는 정규화된 표현. */
export interface CellStyle {
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  /** 글자색 `#RRGGBB`. */
  readonly color?: string;
  /** 채움색 `#RRGGBB` (solid pattern). */
  readonly fill?: string;
  /** OOXML 표시 형식 코드(예: `#,##0`, `0.0%`). */
  readonly numFmt?: string;
  readonly align?: HAlign;
  /** 글꼴명(예: `Calibri`, `맑은 고딕`). 워크북 기본 글꼴과 같으면 생략한다. */
  readonly fontFamily?: string;
  /** 글꼴 크기(pt, 1–409). 워크북 기본 크기와 같으면 생략한다. */
  readonly fontSizePt?: number;
  /** 기본 테두리(네 면 공통 스타일·색). */
  readonly border?: CellBorder;
}

export interface Cell {
  readonly value: CellValue;
  readonly style?: CellStyle;
  /** 셀 메모/코멘트 텍스트. */
  readonly note?: string;
}

export interface ColumnDefinition {
  readonly width?: number;
  readonly hidden?: boolean;
}

/** 틀 고정(동결 창) — 행/열 개수. */
export interface FrozenPane {
  readonly rows: number;
  readonly columns: number;
}

export interface Sheet {
  readonly name: string;
  readonly rows: readonly (readonly Cell[])[];
  readonly columns?: readonly ColumnDefinition[];
  /** 병합 범위 `A1:B2` 목록. */
  readonly merges?: readonly string[];
  readonly frozen?: FrozenPane;
  /** 탭 색 `#RRGGBB`. */
  readonly tabColor?: string;
}

export interface WorkbookMeta {
  readonly title?: string;
  readonly creator?: string;
  /** ISO-8601 문자열. */
  readonly createdAt?: string;
  readonly generator?: string;
}

export interface Workbook {
  readonly meta: WorkbookMeta;
  readonly sheets: readonly Sheet[];
}

/** 수식 셀 판별. */
export function isFormula(value: CellValue): value is CellFormula {
  return typeof value === 'object' && value !== null && 'formula' in value;
}

/** 셀 값을 사람이 읽는 문자열로 만든다(원시 값 그대로, 서식 없음). */
export function cellText(value: CellValue): string {
  if (isFormula(value)) {
    return value.result === undefined || value.result === null ? '' : String(value.result);
  }
  if (value === null) return '';
  return String(value);
}

/** 수식 문자열(`=` 제거·공백 정리). */
export function normalizeFormula(input: string): string {
  return input.trim().replace(/^=+/, '').trim();
}

export function emptyCell(): Cell {
  return { value: null };
}

/** 빈 워크북 생성기. */
export function createWorkbook(init: Partial<Workbook> = {}): Workbook {
  return {
    meta: { generator: '@pkpilot0026/xlsx', ...init.meta },
    sheets: init.sheets ?? [],
  };
}

/** 표 형태(2차원 문자열/숫자)로부터 시트를 만든다. */
export function sheetFromTable(
  name: string,
  table: readonly (readonly CellScalar[])[],
  options: { header?: boolean } = {},
): Sheet {
  const rows = table.map((row, rowIndex) =>
    row.map((value) => {
      const cell: Cell = { value };
      if (options.header === true && rowIndex === 0) {
        return { ...cell, style: { bold: true, fill: '#F1ECFE' } } satisfies Cell;
      }
      return cell;
    }),
  );
  return { name, rows };
}
