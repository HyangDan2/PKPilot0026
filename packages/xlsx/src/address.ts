/**
 * A1 주소 계산 — 순수 함수.
 * 0-기반 (row, column) ↔ `A1` 표기 변환.
 */

/** 열 인덱스(0-기반) → 열 문자(`A`, `Z`, `AA`). */
export function columnLabel(index: number): string {
  if (!Number.isInteger(index) || index < 0) {
    throw new RangeError(`invalid column index: ${index}`);
  }
  let n = index;
  let label = '';
  do {
    label = String.fromCharCode(65 + (n % 26)) + label;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return label;
}

/** 열 문자 → 열 인덱스(0-기반). */
export function columnIndex(label: string): number {
  const upper = label.toUpperCase();
  if (!/^[A-Z]+$/.test(upper)) {
    throw new RangeError(`invalid column label: ${label}`);
  }
  let index = 0;
  for (const ch of upper) {
    index = index * 26 + (ch.charCodeAt(0) - 64);
  }
  return index - 1;
}

/** (row, column) 0-기반 → `B3` 표기. */
export function cellAddress(row: number, column: number): string {
  return `${columnLabel(column)}${row + 1}`;
}

/** `B3` 표기 → 0-기반 (row, column). */
export function parseCellAddress(ref: string): { row: number; column: number } {
  const match = /^([A-Za-z]+)([1-9]\d*)$/.exec(ref.trim());
  if (match?.[1] === undefined || match[2] === undefined) {
    throw new RangeError(`invalid cell address: ${ref}`);
  }
  return { row: Number(match[2]) - 1, column: columnIndex(match[1]) };
}
