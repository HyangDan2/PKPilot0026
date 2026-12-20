/**
 * 브라우저 XLSX 리더 — `Uint8Array` → `Workbook` (B101~B103).
 *
 * ExcelJS(4.4.0)가 만든 파일과 Excel이 만든 파일을 같은 규약으로 읽는다:
 * - 병합 슬레이브 셀은 비운다(앵커만 값 보유)
 * - 날짜는 시리얼 숫자 그대로 둔다(표시 형식은 `numFmt`로 보존) — 재계산·표시는 상위 계층
 * - 공유 수식(shared formula)은 마스터 기준 상대 참조를 이동해 셀별 수식으로 푼다
 */
import { strFromU8 } from 'fflate';

import { parseCellAddress } from '../address.js';
import { isFormula } from '../model.js';
import type { Cell, CellScalar, CellStyle, ColumnDefinition, Sheet, Workbook } from '../model.js';

import { assertXlsx } from './detect.js';
import type { AssertXlsxOptions } from './detect.js';
import { readStylesheet } from './styles.js';
import type { Stylesheet } from './styles.js';
import { attr, child, childText, children, parseXml } from './xml.js';
import type { XmlNode } from './xml.js';
import { entryText, hasEntry, readZip } from './zip.js';

export interface ReadOptions {
  /** 확장자 검증에 쓸 파일명(선택). */
  readonly fileName?: string;
  /** ZIP 전개 한도(기본 `DEFAULT_ZIP_LIMITS`). */
  readonly limits?: import('./zip.js').ZipLimits;
  /** 구조 게이트를 다시 돌릴지(호출자가 이미 `assertXlsx`를 통과했으면 false). */
  readonly structure?: boolean;
}

/* ── 관계(rels) ────────────────────────────────────────────────────── */

interface Relationship {
  readonly id: string;
  readonly type: string;
  readonly target: string;
}

function readRelationships(xml: string | undefined): Relationship[] {
  if (xml === undefined) return [];
  const root = child(parseXml(xml), 'Relationships');
  const out: Relationship[] = [];
  for (const rel of children(root, 'Relationship')) {
    const id = attr(rel, 'Id');
    const type = attr(rel, 'Type');
    const target = attr(rel, 'Target');
    if (id === undefined || type === undefined || target === undefined) continue;
    out.push({ id, type, target });
  }
  return out;
}

/** 관계 Target을 패키지 루트 기준 파트 이름으로 바꾼다. */
function resolvePartName(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const segments = `${baseDir}${target}`.split('/');
  const stack: string[] = [];
  for (const segment of segments) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') stack.pop();
    else stack.push(segment);
  }
  return stack.join('/');
}

function dirOf(part: string): string {
  const index = part.lastIndexOf('/');
  return index < 0 ? '' : part.slice(0, index + 1);
}

function relsPartOf(part: string): string {
  const dir = dirOf(part);
  const file = part.slice(dir.length);
  return `${dir}_rels/${file}.rels`;
}

/* ── 공유 문자열 ───────────────────────────────────────────────────── */

function stringItemText(node: XmlNode): string {
  const direct = childText(node, 't');
  if (direct !== undefined) return direct;
  let out = '';
  for (const run of children(node, 'r')) {
    out += childText(run, 't') ?? '';
  }
  return out;
}

function readSharedStrings(xml: string | undefined): string[] {
  if (xml === undefined) return [];
  const root = child(parseXml(xml), 'sst');
  return children(root, 'si').map(stringItemText);
}

/* ── 공유 수식 이동 ────────────────────────────────────────────────── */

/**
 * 상대 참조만 (행/열) 오프셋만큼 민다. `$`가 붙은 절대 참조와 문자열 리터럴은 건드리지 않는다.
 */
export function translateFormula(formula: string, rowDelta: number, columnDelta: number): string {
  if (rowDelta === 0 && columnDelta === 0) return formula;
  const shiftColumn = (letters: string): string => {
    let index = 0;
    for (const ch of letters.toUpperCase()) index = index * 26 + (ch.charCodeAt(0) - 64);
    return columnLettersFromIndex(index - 1 + columnDelta);
  };
  const shiftRow = (digits: string): string => String(Number(digits) + rowDelta);

  return formula.replace(/(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/g, (_match, colAbs: string, col: string, rowAbs: string, row: string) => {
    const letters = colAbs === '$' ? col : shiftColumn(col);
    const digits = rowAbs === '$' ? row : shiftRow(row);
    return `${colAbs}${letters}${rowAbs}${digits}`;
  });
}

function columnLettersFromIndex(index: number): string {
  let n = index;
  let label = '';
  do {
    label = String.fromCharCode(65 + (n % 26)) + label;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return label;
}

/* ── 셀 값 ─────────────────────────────────────────────────────────── */

interface SharedFormulaMaster {
  readonly formula: string;
  readonly row: number;
  readonly column: number;
}

function readCell(
  node: XmlNode,
  reference: { row: number; column: number },
  sharedStrings: readonly string[],
  styles: Stylesheet,
  sharedFormulas: Map<string, SharedFormulaMaster>,
): Cell {
  const type = attr(node, 't');
  const styleIndex = attr(node, 's');
  const style = styles.styleAt(styleIndex === undefined ? undefined : Number(styleIndex));

  const formulaNode = child(node, 'f');
  const formulaSource = childText(node, 'f');
  const rawValue = childText(node, 'v');
  const inlineNode = child(node, 'is');

  let formula: string | undefined;
  if (formulaNode !== undefined || formulaSource !== undefined) {
    const kind = attr(formulaNode, 't');
    const formulaText = (formulaSource ?? '').trim();
    if (kind === 'shared') {
      const sharedIndex = attr(formulaNode, 'si') ?? '0';
      if (formulaText !== '') {
        sharedFormulas.set(sharedIndex, { formula: formulaText, row: reference.row, column: reference.column });
        formula = formulaText;
      } else {
        const master = sharedFormulas.get(sharedIndex);
        formula =
          master === undefined
            ? undefined
            : translateFormula(master.formula, reference.row - master.row, reference.column - master.column);
      }
    } else {
      formula = formulaText;
    }
  }

  let scalar: CellScalar | undefined;
  if (inlineNode !== undefined) {
    scalar = stringItemText(inlineNode);
  } else if (rawValue !== undefined) {
    if (type === 's') {
      const index = Number(rawValue);
      scalar = sharedStrings[index] ?? '';
    } else if (type === 'b') {
      scalar = rawValue === '1' || rawValue.toLowerCase() === 'true';
    } else if (type === 'str' || type === 'e' || type === 'd') {
      scalar = rawValue;
    } else {
      const numeric = Number(rawValue);
      scalar = rawValue.trim() !== '' && Number.isFinite(numeric) ? numeric : rawValue;
    }
  }

  const building: { value: Cell['value']; style?: CellStyle } = {
    value:
      formula !== undefined
        ? scalar === undefined
          ? { formula }
          : { formula, result: scalar }
        : (scalar ?? null),
  };
  if (style !== undefined) building.style = style;
  return building;
}

/* ── 시트 ──────────────────────────────────────────────────────────── */

function readColumnDefinitions(root: XmlNode, minimumColumns: number): ColumnDefinition[] | undefined {
  const cols = children(child(root, 'cols'), 'col');
  if (cols.length === 0) return undefined;
  let maxColumn = minimumColumns;
  for (const col of cols) {
    const max = Number(attr(col, 'max') ?? '0');
    if (Number.isFinite(max)) maxColumn = Math.max(maxColumn, max);
  }
  const columns: ColumnDefinition[] = Array.from({ length: maxColumn }, () => ({}));
  for (const col of cols) {
    const min = Number(attr(col, 'min') ?? '0');
    const max = Number(attr(col, 'max') ?? '0');
    const width = Number(attr(col, 'width') ?? 'NaN');
    const hidden = attr(col, 'hidden') === '1' || attr(col, 'hidden') === 'true';
    for (let index = min; index <= max; index += 1) {
      if (index < 1 || index > maxColumn) continue;
      const def: { width?: number; hidden?: boolean } = {};
      if (Number.isFinite(width) && width > 0) def.width = width;
      if (hidden) def.hidden = true;
      columns[index - 1] = def;
    }
  }
  return columns;
}

function readFrozen(root: XmlNode): { rows: number; columns: number } | undefined {
  const sheetView = child(child(root, 'sheetViews'), 'sheetView');
  const pane = child(sheetView, 'pane');
  const state = attr(pane, 'state');
  if (pane === undefined || (state !== 'frozen' && state !== 'frozenSplit')) return undefined;
  const rows = Number(attr(pane, 'ySplit') ?? '0');
  const columns = Number(attr(pane, 'xSplit') ?? '0');
  if (!Number.isFinite(rows) || !Number.isFinite(columns)) return undefined;
  return { rows, columns };
}

function readSheet(
  name: string,
  root: XmlNode,
  sharedStrings: readonly string[],
  styles: Stylesheet,
): Sheet {
  const sheetData = child(root, 'sheetData');
  const sharedFormulas = new Map<string, SharedFormulaMaster>();
  const rowMap = new Map<number, Map<number, Cell>>();
  let maxColumn = 0;

  let sequentialRow = 0;
  for (const rowNode of children(sheetData, 'row')) {
    const rowAttribute = Number(attr(rowNode, 'r') ?? 'NaN');
    const rowIndex = Number.isFinite(rowAttribute) && rowAttribute > 0 ? rowAttribute - 1 : sequentialRow;
    sequentialRow = rowIndex + 1;
    const cells = new Map<number, Cell>();
    let sequentialColumn = 0;
    for (const cellNode of children(rowNode, 'c')) {
      const reference = attr(cellNode, 'r');
      let position: { row: number; column: number };
      if (reference !== undefined) {
        try {
          position = parseCellAddress(reference);
        } catch {
          position = { row: rowIndex, column: sequentialColumn };
        }
      } else {
        position = { row: rowIndex, column: sequentialColumn };
      }
      sequentialColumn = position.column + 1;
      cells.set(position.column, readCell(cellNode, position, sharedStrings, styles, sharedFormulas));
      maxColumn = Math.max(maxColumn, position.column + 1);
    }
    if (cells.size > 0) rowMap.set(rowIndex, cells);
  }

  const merges: string[] = [];
  for (const merge of children(child(root, 'mergeCells'), 'mergeCell')) {
    const ref = attr(merge, 'ref');
    if (ref !== undefined) merges.push(ref);
  }

  // `<dimension>`은 빈 셀로 끝나는 행의 폭도 알려 준다(ExcelJS와 같은 규약).
  const dimensionRef = attr(child(root, 'dimension'), 'ref');
  const dimensionEnd = dimensionRef?.split(':').pop();
  if (dimensionEnd !== undefined) {
    try {
      maxColumn = Math.max(maxColumn, parseCellAddress(dimensionEnd).column + 1);
    } catch {
      /* 잘못된 dimension은 무시 */
    }
  }

  let rowCount = 0;
  for (const index of rowMap.keys()) rowCount = Math.max(rowCount, index + 1);
  const rows: Cell[][] = [];
  for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
    const cells = rowMap.get(rowIndex);
    const row: Cell[] = [];
    for (let column = 0; column < maxColumn; column += 1) {
      row.push(cells?.get(column) ?? { value: null });
    }
    rows.push(row);
  }

  // 병합 슬레이브 셀 비우기(앵커만 값 보유) — ExcelJS 드라이버와 같은 규약.
  for (const merge of merges) {
    const [from, to] = merge.split(':');
    if (from === undefined || to === undefined) continue;
    let start: { row: number; column: number };
    let end: { row: number; column: number };
    try {
      start = parseCellAddress(from);
      end = parseCellAddress(to);
    } catch {
      continue;
    }
    for (let r = start.row; r <= end.row; r += 1) {
      for (let c = start.column; c <= end.column; c += 1) {
        if (r === start.row && c === start.column) continue;
        const row = rows[r];
        if (row !== undefined && row[c] !== undefined) row[c] = { value: null };
      }
    }
  }

  const columns = readColumnDefinitions(root, maxColumn);
  const frozen = readFrozen(root);
  const tabColor = argbOf(attr(child(child(root, 'sheetPr'), 'tabColor'), 'rgb'));

  return {
    name,
    rows,
    ...(columns === undefined ? {} : { columns }),
    ...(merges.length === 0 ? {} : { merges }),
    ...(frozen === undefined ? {} : { frozen }),
    ...(tabColor === undefined ? {} : { tabColor }),
  };
}

function argbOf(value: string | undefined): string | undefined {
  if (value === undefined) return undefined;
  const hex = value.replace(/^#/, '').toUpperCase();
  if (!/^[0-9A-F]{6,8}$/.test(hex)) return undefined;
  return `#${hex.length === 8 ? hex.slice(2) : hex}`;
}

/* ── 문서 메타 ─────────────────────────────────────────────────────── */

function readCoreProperties(xml: string | undefined): { title?: string; creator?: string; createdAt?: string } {
  if (xml === undefined) return {};
  const parsed = parseXml(xml);
  const root = child(parsed, 'cp:coreProperties') ?? parsed;
  const meta: { title?: string; creator?: string; createdAt?: string } = {};
  const title = (childText(root, 'dc:title') ?? '').trim();
  const creator = (childText(root, 'dc:creator') ?? '').trim();
  const created = (childText(root, 'dcterms:created') ?? '').trim();
  if (title !== '') meta.title = title;
  if (creator !== '') meta.creator = creator;
  if (created !== '') meta.createdAt = created;
  return meta;
}

function readAppProperties(xml: string | undefined): string | undefined {
  if (xml === undefined) return undefined;
  const root = child(parseXml(xml), 'Properties');
  const application = (childText(root, 'Application') ?? '').trim();
  return application === '' ? undefined : application;
}

/* ── 진입점 ────────────────────────────────────────────────────────── */

/** 실제 `.xlsx` 바이트를 연다. XLSX가 아니면 `XlsxFormatError`. */
export async function readXlsxBrowser(bytes: Uint8Array, options: ReadOptions = {}): Promise<Workbook> {
  return readXlsxSync(bytes, options);
}

/** 동기 리더 — 세션(XlsxDocument)이 생성자에서 바로 모델을 만들 때 쓴다. 파서는 실제로 동기다. */
export function readXlsxSync(bytes: Uint8Array, options: ReadOptions = {}): Workbook {
  const assertOptions: AssertXlsxOptions = {
    ...(options.limits === undefined ? {} : { limits: options.limits }),
    ...(options.structure === undefined ? {} : { structure: options.structure }),
  };
  const probe = assertXlsx(bytes, options.fileName, assertOptions);
  const archive = readZip(bytes, options.limits);
  const mainPart = probe.mainPart ?? 'xl/workbook.xml';
  const readText = (name: string): string | undefined => (hasEntry(archive, name) ? entryText(archive, name) : undefined);
  return readWorkbookFromSource(readText, mainPart);
}

/**
 * 파트 맵에서 직접 모델을 읽는다 — ZIP 재압축/전개 없음(D-6 `afterRestore` 재파싱).
 *
 * 세션은 `DocumentKernel.restore()`가 파트 맵을 되돌린 직후 이 경로로 모델을 다시 만든다.
 * 파싱 결과는 지역 변수로 먼저 만들어 성공했을 때만 호출자가 교체한다.
 */
export function readWorkbookFromParts(
  parts: ReadonlyMap<string, Uint8Array>,
  mainPart = 'xl/workbook.xml',
): Workbook {
  const readText = (name: string): string | undefined => {
    const data = parts.get(name);
    return data === undefined ? undefined : strFromU8(data);
  };
  if (!parts.has(mainPart)) throw new Error(`주 파트가 파트 맵에 없습니다: ${mainPart}`);
  return readWorkbookFromSource(readText, mainPart);
}

function readWorkbookFromSource(readText: (name: string) => string | undefined, mainPart: string): Workbook {
  const workbookXml = readText(mainPart);
  if (workbookXml === undefined) {
    throw new Error(`주 파트가 없습니다: ${mainPart}`);
  }
  const workbookNode = child(parseXml(workbookXml), 'workbook');
  if (workbookNode === undefined) {
    throw new Error('xl/workbook.xml 구조를 해석할 수 없습니다.');
  }

  const rels = readRelationships(readText(relsPartOf(mainPart)));
  const relById = new Map(rels.map((rel) => [rel.id, rel]));

  const styleRel = rels.find((rel) => rel.type.endsWith('/styles'));
  const sharedStringRel = rels.find((rel) => rel.type.endsWith('/sharedStrings'));
  const styles = readStylesheet(
    styleRel === undefined ? undefined : readText(resolvePartName(dirOf(mainPart), styleRel.target)),
  );
  const sharedStrings = readSharedStrings(
    sharedStringRel === undefined ? undefined : readText(resolvePartName(dirOf(mainPart), sharedStringRel.target)),
  );

  const sheets: Sheet[] = [];
  for (const sheetNode of children(child(workbookNode, 'sheets'), 'sheet')) {
    const name = attr(sheetNode, 'name');
    const relId = attr(sheetNode, 'r:id');
    if (name === undefined) continue;
    const rel = relId === undefined ? undefined : relById.get(relId);
    const partName = rel === undefined ? undefined : resolvePartName(dirOf(mainPart), rel.target);
    const sheetXml = partName === undefined ? undefined : readText(partName);
    if (partName === undefined || sheetXml === undefined) {
      // 시트 관계를 찾지 못하면 빈 시트로 둔다(파일 전체를 버리지 않는다).
      sheets.push({ name, rows: [] });
      continue;
    }
    const sheetRoot = child(parseXml(sheetXml), 'worksheet');
    sheets.push(readSheet(name, sheetRoot ?? {}, sharedStrings, styles));
  }

  const coreProperties = readCoreProperties(readText('docProps/core.xml'));
  const application = readAppProperties(readText('docProps/app.xml'));

  return {
    meta: {
      ...coreProperties,
      generator: application ?? 'pkpilot0026-browser-xlsx',
    },
    sheets,
  };
}

/** 모델이 수식 셀을 포함하는지(참고용). */
export function countFormulaCells(workbook: Workbook): number {
  let count = 0;
  for (const sheet of workbook.sheets) {
    for (const row of sheet.rows) {
      for (const cell of row) {
        if (isFormula(cell.value)) count += 1;
      }
    }
  }
  return count;
}
