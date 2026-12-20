/**
 * 표(table) 머리글 동기화 — Acting PO 판정 2번 / Duet L-5.
 *
 * `xl/tables/tableN.xml`의 `tableColumn@name`은 시트 모델 밖의 보존 파트다. `xlsx.range.set`·
 * `xlsx.range.clear`·`xlsx.cell.set`이 표의 머리글 행(`headerRowCount >= 1`일 때 `ref` 첫 행)을
 * 바꾸면 머리글 셀 값과 열 이름이 어긋나 Excel 복구 대상이 된다. 그래서 **거부하지 않고**
 * 같은 호출 안에서 표 파트의 열 이름을 새 머리글 텍스트로 동기화한다(기존 UI 파리티).
 *
 * 결정적 보정 규칙(빈 값·중복):
 *  - 머리글 텍스트는 모델 셀 값의 문자열(앞뒤 공백 제거). 빈 값이면 `Column<열번호>`(1-based,
 *    시트 절대 열 번호 — Excel 규칙과 같다).
 *  - 이미 쓴 이름과 대소문자 무시 중복이면 `Column<열번호>`로 보정하고, 그것도 중복이면
 *    `Column<열번호>_2`, `_3`, … 로 유일해질 때까지 번호를 붙인다.
 *  - 변경 범위가 머리글 행과 교차하지 않으면 표 파트는 **바이트 불변**이다.
 *  - 열 이름이 실제로 달라진 표만 다시 쓴다(변경 없으면 patched에 넣지 않는다).
 */
import { strFromU8, strToU8 } from 'fflate';

import { isFormula } from '../model.js';
import type { CellScalar, CellValue, Sheet } from '../model.js';

export interface ChangedRange {
  readonly fromRow: number;
  readonly fromColumn: number;
  readonly toRow: number;
  readonly toColumn: number;
}

export interface TableHeaderSyncResult {
  /** 다시 쓴 표 파트(파트 이름 → 새 바이트). 변경 없는 표는 들어가지 않는다. */
  readonly patched: ReadonlyMap<string, Uint8Array>;
  readonly updatedTables: readonly string[];
  readonly warnings: readonly string[];
}

function dirOf(part: string): string {
  const index = part.lastIndexOf('/');
  return index < 0 ? '' : part.slice(0, index + 1);
}

function relsPartOf(part: string): string {
  const dir = dirOf(part);
  return `${dir}_rels/${part.slice(dir.length)}.rels`;
}

function resolvePart(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const stack: string[] = [];
  for (const segment of `${baseDir}${target}`.split('/')) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') stack.pop();
    else stack.push(segment);
  }
  return stack.join('/');
}

function decodeXmlEntities(input: string): string {
  return input
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function escapeXmlAttr(input: string): string {
  return input
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;')
    .replace(/\r/g, '&#13;')
    .replace(/\n/g, '&#10;');
}

function columnIndexOf(letters: string): number {
  let index = 0;
  for (const ch of letters.toUpperCase()) index = index * 26 + (ch.charCodeAt(0) - 64);
  return index - 1;
}

interface TableRef {
  readonly startRow: number; // 0-based
  readonly startColumn: number;
  readonly endColumn: number;
}

function parseTableRef(ref: string | undefined): TableRef | null {
  if (ref === undefined) return null;
  const match = /^([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?$/.exec(ref.trim());
  if (match === null) return null;
  const startColumn = columnIndexOf(match[1] as string);
  const startRow = Number(match[2]) - 1;
  const endColumn = match[3] === undefined ? startColumn : columnIndexOf(match[3] as string);
  if (!Number.isFinite(startRow) || startRow < 0 || startColumn < 0 || endColumn < startColumn) return null;
  return { startRow, startColumn, endColumn };
}

function scalarText(value: CellScalar): string {
  if (value === null) return '';
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

function headerTextOf(value: CellValue): string {
  if (isFormula(value)) {
    return value.result === undefined || value.result === null ? '' : scalarText(value.result);
  }
  return scalarText(value);
}

/** 표에 붙은 시트 관계 파트에서 표 XML 파트 이름을 찾는다. */
function tablePartsOfSheet(
  parts: ReadonlyMap<string, Uint8Array>,
  sheetPartName: string,
): string[] {
  const relsName = relsPartOf(sheetPartName);
  const relsBytes = parts.get(relsName);
  if (relsBytes === undefined) return [];
  const xml = strFromU8(relsBytes);
  const dir = dirOf(sheetPartName);
  const out: string[] = [];
  for (const match of xml.matchAll(/<Relationship\b[^>]*\/?>/g)) {
    const tag = match[0];
    const type = /\bType="([^"]*)"/.exec(tag)?.[1] ?? '';
    const target = /\bTarget="([^"]*)"/.exec(tag)?.[1];
    if (target === undefined) continue;
    if (!type.endsWith('/table')) continue;
    const part = resolvePart(dir, target);
    if (parts.has(part)) out.push(part);
  }
  return [...new Set(out)].sort();
}

interface TableColumnTag {
  readonly index: number;
  readonly length: number;
  readonly name: string | undefined;
}

function readTableColumns(xml: string): TableColumnTag[] {
  const out: TableColumnTag[] = [];
  for (const match of xml.matchAll(/<tableColumn\b[^>]*?(?:\/>|>[\s\S]*?<\/tableColumn>)/g)) {
    const tag = match[0];
    const openTag = /^<tableColumn\b[^>]*>/.exec(tag)?.[0] ?? tag;
    const rawName = /\bname="([^"]*)"/.exec(openTag)?.[1];
    out.push({
      index: match.index ?? 0,
      length: tag.length,
      name: rawName === undefined ? undefined : decodeXmlEntities(rawName),
    });
  }
  return out;
}

/** 결정적 열 이름 목록(빈 값·중복은 `ColumnN` 보정). */
export function computeTableColumnNames(
  existing: readonly (string | undefined)[],
  headerTexts: readonly string[],
  columnNumbers: readonly number[],
): string[] {
  const used = new Set<string>();
  return headerTexts.map((text, index) => {
    const columnNumber = columnNumbers[index] ?? index + 1;
    const trimmed = text.trim();
    let candidate = trimmed === '' ? `Column${columnNumber}` : trimmed;
    if (used.has(candidate.toLowerCase())) {
      candidate = `Column${columnNumber}`;
      let suffix = 2;
      while (used.has(candidate.toLowerCase())) {
        candidate = `Column${columnNumber}_${suffix}`;
        suffix += 1;
      }
    }
    used.add(candidate.toLowerCase());
    void existing;
    return candidate;
  });
}

function rewriteColumnNames(xml: string, columns: readonly TableColumnTag[], names: readonly string[]): string {
  let out = '';
  let cursor = 0;
  columns.forEach((column, index) => {
    const name = names[index] ?? '';
    const original = xml.slice(column.index, column.index + column.length);
    const openEnd = original.indexOf('>') + 1;
    const openTag = original.slice(0, openEnd);
    const rest = original.slice(openEnd);
    let patchedOpen: string;
    if (/\bname="[^"]*"/.test(openTag)) {
      patchedOpen = openTag.replace(/\bname="[^"]*"/, `name="${escapeXmlAttr(name)}"`);
    } else {
      patchedOpen = openTag.replace(/\s*(\/?)>$/, (_m, self: string) => ` name="${escapeXmlAttr(name)}"${self === '/' ? '/' : ''}>`);
    }
    out += xml.slice(cursor, column.index) + patchedOpen + rest;
    cursor = column.index + column.length;
  });
  out += xml.slice(cursor);
  return out;
}

/**
 * 바뀐 셀 범위가 걸친 표의 머리글 행을 새 모델 값으로 동기화한다.
 *
 * `sheet`는 이 편집이 반영된 **다음** 모델 시트다. `changedRange`는 0-based 포함 범위다.
 */
export function syncSheetTableHeaders(input: {
  readonly parts: ReadonlyMap<string, Uint8Array>;
  readonly sheetPartName: string;
  readonly sheet: Sheet;
  readonly changedRange: ChangedRange;
}): TableHeaderSyncResult {
  const patched = new Map<string, Uint8Array>();
  const updatedTables: string[] = [];
  const warnings: string[] = [];
  const range = input.changedRange;

  for (const tablePart of tablePartsOfSheet(input.parts, input.sheetPartName)) {
    const bytes = input.parts.get(tablePart);
    if (bytes === undefined) continue;
    const xml = strFromU8(bytes);
    const rootMatch = /<table\b[^>]*>/.exec(xml);
    if (rootMatch === null) {
      warnings.push(`${tablePart}: <table> 루트를 해석하지 못해 머리글 이름을 동기화하지 못했습니다.`);
      continue;
    }
    const rootTag = rootMatch[0];
    const ref = /\bref="([^"]*)"/.exec(rootTag)?.[1];
    const headerRowCountRaw = /\bheaderRowCount="([^"]*)"/.exec(rootTag)?.[1];
    const headerRowCount = headerRowCountRaw === undefined ? 1 : Number(headerRowCountRaw);
    if (!Number.isFinite(headerRowCount) || headerRowCount < 1) continue;
    const tableRef = parseTableRef(ref);
    if (tableRef === null) {
      warnings.push(`${tablePart}: 표 범위(ref)를 해석하지 못해 머리글 이름을 동기화하지 못했습니다.`);
      continue;
    }
    const headerRow = tableRef.startRow;
    const intersects =
      range.fromRow <= headerRow &&
      headerRow <= range.toRow &&
      range.fromColumn <= tableRef.endColumn &&
      range.toColumn >= tableRef.startColumn;
    if (!intersects) continue;

    const columns = readTableColumns(xml);
    if (columns.length === 0) continue;

    const headerTexts: string[] = [];
    const columnNumbers: number[] = [];
    for (let index = 0; index < columns.length; index += 1) {
      const column = tableRef.startColumn + index;
      const cell = input.sheet.rows[headerRow]?.[column];
      headerTexts.push(headerTextOf(cell?.value ?? null));
      columnNumbers.push(column + 1);
    }
    const existingNames = columns.map((column) => column.name);
    const names = computeTableColumnNames(existingNames, headerTexts, columnNumbers);
    const changed = names.some((name, index) => name !== existingNames[index]);
    if (!changed) continue;
    const nextXml = rewriteColumnNames(xml, columns, names);
    if (nextXml !== xml) {
      patched.set(tablePart, strToU8(nextXml));
      updatedTables.push(tablePart);
    }
  }

  return { patched, updatedTables, warnings };
}
