import { isFormula } from '@pkpilot0026/xlsx';
import type { Cell } from '@pkpilot0026/xlsx';

export type CellKind = 'empty' | 'number' | 'percent' | 'currency' | 'text' | 'boolean' | 'formula';

/** 표시 형식(numFmt)에 맞춰 셀 값을 문자열로 만든다. */
export function formatCellValue(cell: Cell): string {
  const raw = cell.value;
  const value = isFormula(raw) ? raw.result : raw;
  if (value === null || value === undefined) return '';
  const numFmt = cell.style?.numFmt ?? '';

  if (typeof value === 'number') {
    if (numFmt.includes('%')) {
      return `${(value * 100).toFixed(numFmt.includes('0.0') ? 1 : 0)}%`;
    }
    if (numFmt.includes('#,##0')) {
      return value.toLocaleString('ko-KR');
    }
    return String(value);
  }
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

export function cellKind(cell: Cell): CellKind {
  if (isFormula(cell.value)) return 'formula';
  const value = cell.value;
  if (value === null) return 'empty';
  if (typeof value === 'boolean') return 'boolean';
  if (typeof value === 'number') {
    return (cell.style?.numFmt ?? '').includes('%') ? 'percent' : 'currency';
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
