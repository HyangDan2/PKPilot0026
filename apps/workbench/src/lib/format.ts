import { createSheetContext, evaluateFormula, isFormula } from '@pkpilot0026/xlsx';
import type { Cell, Sheet } from '@pkpilot0026/xlsx';

export type CellKind = 'empty' | 'number' | 'percent' | 'currency' | 'text' | 'boolean' | 'formula';

function isDateLike(numFmt: string | undefined): boolean {
  if (numFmt === undefined) return false;
  return /(?:^|[^\\])(?:yy|yyyy|mm|dd|hh|ss|am\/pm)/i.test(numFmt);
}

/** 엑셀 시리얼(1900 체계) → `YYYY-MM-DD`. */
export function serialToDate(serial: number): string {
  const epoch = Date.UTC(1899, 11, 30);
  const millis = epoch + Math.round(serial * 86_400_000);
  const date = new Date(millis);
  return date.toISOString().slice(0, 10);
}

/** 표시 형식(numFmt)에 맞춰 값을 문자열로 만든다. */
export function formatValue(value: string | number | boolean | null, numFmt: string | undefined): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'number') {
    if (numFmt !== undefined && numFmt.includes('%')) {
      const digits = /0\.(0+)%/.exec(numFmt)?.[1]?.length ?? 0;
      return `${(value * 100).toFixed(digits)}%`;
    }
    if (isDateLike(numFmt) && value > 0) return serialToDate(value);
    if (numFmt !== undefined && numFmt.includes('#,##0')) {
      const digits = /\.[0]+/.exec(numFmt)?.[0].length ?? 0;
      return value.toLocaleString('ko-KR', {
        minimumFractionDigits: digits > 1 ? digits - 1 : 0,
        maximumFractionDigits: digits > 1 ? digits - 1 : 0,
      });
    }
    if (numFmt === '0.00') return value.toFixed(2);
    return String(value);
  }
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return value;
}

/**
 * 시트 하나에 대한 셀 포매터 — 수식 셀은 계산 결과를 보여주고,
 * 계산할 수 없으면 파일에 저장된 캐시 결과를 쓴다(한 번 만든 컨텍스트를 공유).
 */
export function createCellFormatter(sheet: Sheet | undefined): (cell: Cell | undefined) => string {
  const context = sheet === undefined ? undefined : createSheetContext(sheet);
  const cache = new Map<string, string>();

  return (cell: Cell | undefined): string => {
    if (cell === undefined) return '';
    const value = cell.value;
    if (!isFormula(value)) return formatValue(value, cell.style?.numFmt);
    const key = `${value.formula}|${String(value.result)}|${cell.style?.numFmt ?? ''}`;
    const cached = cache.get(key);
    if (cached !== undefined) return cached;
    let text = '';
    if (context !== undefined) {
      const result = evaluateFormula(value.formula, context);
      if (result.ok) text = formatValue(result.value, cell.style?.numFmt);
    }
    if (text === '') text = formatValue(value.result ?? null, cell.style?.numFmt);
    cache.set(key, text);
    return text;
  };
}

/** 수식 셀의 계산 결과(실패 시 캐시) — 검사기 표시용. */
export function formulaDisplay(cell: Cell, sheet: Sheet | undefined): { text: string; computed: boolean } {
  const value = cell.value;
  if (!isFormula(value)) return { text: formatValue(value, cell.style?.numFmt), computed: false };
  if (sheet === undefined) return { text: formatValue(value.result ?? null, cell.style?.numFmt), computed: false };
  const result = evaluateFormula(value.formula, createSheetContext(sheet));
  if (!result.ok) return { text: formatValue(value.result ?? null, cell.style?.numFmt), computed: false };
  return { text: formatValue(result.value, cell.style?.numFmt), computed: true };
}

export function cellKind(cell: Cell): CellKind {
  if (isFormula(cell.value)) return 'formula';
  const value = cell.value;
  if (value === null) return 'empty';
  if (typeof value === 'boolean') return 'boolean';
  if (typeof value === 'number') {
    const numFmt = cell.style?.numFmt ?? '';
    if (numFmt.includes('%')) return 'percent';
    if (isDateLike(numFmt)) return 'text';
    return 'currency';
  }
  return 'text';
}

export function cellKindLabel(kind: CellKind): string {
  switch (kind) {
    case 'formula':
      return '수식';
    case 'number':
      return '숫자';
    case 'percent':
      return '백분율';
    case 'currency':
      return '통화/숫자';
    case 'boolean':
      return '논리';
    case 'empty':
      return '빈 셀';
    case 'text':
      return '텍스트';
  }
}

export function alignmentFor(cell: Cell): 'left' | 'center' | 'right' {
  if (cell.style?.align !== undefined) return cell.style.align;
  const kind = cellKind(cell);
  return kind === 'currency' || kind === 'percent' ? 'right' : 'left';
}

/** 사람이 읽는 셀 입력 표시(`=` 수식 포함). */
export function cellInputText(cell: Cell | undefined): string {
  if (cell === undefined) return '';
  const value = cell.value;
  if (isFormula(value)) return `=${value.formula}`;
  if (value === null) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

export function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}
