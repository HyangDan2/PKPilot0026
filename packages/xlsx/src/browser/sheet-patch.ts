/**
 * 시트 파트 외과적 갱신 — B302·B303.
 *
 * WO-0002B까지는 내용이 바뀐 시트를 **모델에서 통째로 다시 그렸다**. 그러면 모델이
 * 표현하지 않는 것 — 조건부 서식, 데이터 유효성 검사, 확장 목록(`extLst`), 그림/차트
 * (`drawing`), OLE 개체, 컨트롤, 표(`tableParts`), 자동 필터, 인쇄 설정, 행 높이 —
 * 이 조용히 사라졌다. 이 모듈은 원본 시트 XML의 **나머지를 그대로 두고** 우리가 소유한
 * 블록만 교체한다.
 *
 * 소유 블록(다시 씀): `sheetPr/tabColor`, `dimension`, `sheetViews`, `cols`, `sheetData`, `mergeCells`
 * 보존 블록(바이트 그대로): 그 밖의 모든 최상위 요소 — 특히 `conditionalFormatting`,
 * `dataValidations`, `extLst`, `drawing`, `oleObjects`, `controls`, `tableParts`.
 *
 * 원칙:
 * - 원본 XML을 해석할 수 없으면 통째로 다시 그리지 않고 **원본을 유지**하며 경고를 남긴다
 *   (조용한 데이터 손실보다 명시적 미저장이 낫다).
 * - 블록 순서는 ECMA-376 `CT_Worksheet` 시퀀스를 따른다(새 블록 삽입 위치 결정).
 */
import type { Cell, Sheet } from '../model.js';

import { renderSheetData } from './writer.js';
import type { PreservedSheetData, WorksheetRenderDeps } from './writer.js';
import { escapeXmlAttr } from './xml.js';
import { findTagEnd, localNameOf, splitWorksheet, type TopBlock } from './worksheet-blocks.js';
import { mapShiftAddress, shiftColumnSpecIndex, shiftRowAttributeIndex, type StructureShiftSpec } from './structure-shift-xml.js';

/** `CT_Worksheet` 자식 요소 순서(스키마 시퀀스). */
const WORKSHEET_ORDER = [
  'sheetPr',
  'dimension',
  'sheetViews',
  'sheetFormatPr',
  'cols',
  'sheetData',
  'sheetCalcPr',
  'sheetProtection',
  'protectedRanges',
  'scenarios',
  'autoFilter',
  'sortState',
  'dataConsolidate',
  'customSheetViews',
  'mergeCells',
  'phoneticPr',
  'conditionalFormatting',
  'dataValidations',
  'hyperlinks',
  'printOptions',
  'pageMargins',
  'pageSetup',
  'headerFooter',
  'rowBreaks',
  'colBreaks',
  'customProperties',
  'cellWatches',
  'ignoredErrors',
  'smartTags',
  'drawing',
  'legacyDrawing',
  'legacyDrawingHF',
  'picture',
  'oleObjects',
  'controls',
  'webPublishItems',
  'tableParts',
  'extLst',
] as const;

/** 이 모듈이 다시 쓰는 블록. */
const OWNED = new Set(['sheetPr', 'dimension', 'sheetViews', 'cols', 'sheetData', 'mergeCells']);

/** 보존해야 하는(다시 쓰지 않는) 최상위 요소 — B302·B303 검증 목록. */
export const PRESERVED_SHEET_FEATURES = [
  'conditionalFormatting',
  'dataValidations',
  'extLst',
  'drawing',
  'legacyDrawing',
  'legacyDrawingHF',
  'oleObjects',
  'controls',
  'tableParts',
  'hyperlinks',
  'autoFilter',
  'sortState',
  'sheetProtection',
  'protectedRanges',
  'scenarios',
  'pageSetup',
  'printOptions',
  'headerFooter',
  'rowBreaks',
  'colBreaks',
  'ignoredErrors',
  'sheetFormatPr',
  'phoneticPr',
  'picture',
  'smartTags',
] as const;

export interface SheetFeatureCount {
  readonly feature: string;
  /** 같은 이름의 요소 수(조건부 서식은 규칙이 아니라 블록 수). */
  readonly count: number;
}

export interface SheetPatchResult {
  readonly xml: string;
  /** 원본에 있던 보존 대상 요소. */
  readonly preserved: readonly SheetFeatureCount[];
  readonly warnings: readonly string[];
}

function attributesOf(tag: string): string {
  const openEnd = findTagEnd(tag, 0);
  const text = openEnd < 0 ? tag : tag.slice(0, openEnd + 1);
  const body = /^<[^\s/>]+/.exec(text);
  if (body === null) return '';
  const rest = text.slice(body[0].length, text.length - 1);
  return rest.replace(/\/\s*$/, '');
}

/** 속성 문자열에서 특정 이름을 뺀 나머지(그대로 다시 붙일 수 있는 형태). */
function attributesExcept(attributes: string, excluded: ReadonlySet<string>): string {
  const out: string[] = [];
  for (const match of attributes.matchAll(/([A-Za-z_:][\w.:-]*)\s*=\s*("[^"]*"|'[^']*')/g)) {
    const name = match[1] as string;
    if (excluded.has(localNameOf(name))) continue;
    out.push(`${name}=${match[2]}`);
  }
  return out.length === 0 ? '' : ` ${out.join(' ')}`;
}

const ROW_EXCLUDED = new Set(['r', 'spans']);
const CELL_EXCLUDED = new Set(['r', 's', 't']);

function preservedRowAttributes(sheetDataXml: string): Map<number, string> {
  const out = new Map<number, string>();
  for (const match of sheetDataXml.matchAll(/<row\b([^>]*?)\/?>/g)) {
    const attributes = match[1] ?? '';
    const r = /\br\s*=\s*"(\d+)"/.exec(attributes);
    if (r === null) continue;
    const kept = attributesExcept(attributes, ROW_EXCLUDED);
    if (kept !== '') out.set(Number(r[1]) - 1, kept);
  }
  return out;
}

function preservedCellAttributes(sheetDataXml: string): Map<string, string> {
  const out = new Map<string, string>();
  for (const match of sheetDataXml.matchAll(/<c\b([^>]*?)\/?>/g)) {
    const attributes = match[1] ?? '';
    const r = /\br\s*=\s*"([A-Z]+[0-9]+)"/.exec(attributes);
    if (r === null) continue;
    const kept = attributesExcept(attributes, CELL_EXCLUDED);
    if (kept !== '') out.set(r[1] as string, kept);
  }
  return out;
}

/** `A1` → 원본 `<c s="N">` 속성 문자열. */
function preservedStyleAttributes(sheetDataXml: string): Map<string, string> {
  const out = new Map<string, string>();
  for (const match of sheetDataXml.matchAll(/<c\b([^>]*?)\/?>/g)) {
    const attributes = match[1] ?? '';
    const r = /\br\s*=\s*"([A-Z]+[0-9]+)"/.exec(attributes);
    const style = /\bs\s*=\s*"([^"]*)"/.exec(attributes);
    if (r === null || style === null) continue;
    out.set(r[1] as string, `s="${style[1] ?? ''}"`);
  }
  return out;
}

/** 셀 주소 → 원본 `s` 서식 인덱스(정수만). 서식이 바뀐 셀의 비대상 원본 서식 보존 파생에 쓴다. */
function preservedStyleIndexes(sheetDataXml: string): Map<string, number> {
  const out = new Map<string, number>();
  for (const match of sheetDataXml.matchAll(/<c\b([^>]*?)\/?>/g)) {
    const attributes = match[1] ?? '';
    const r = /\br\s*=\s*"([A-Z]+[0-9]+)"/.exec(attributes);
    const style = /\bs\s*=\s*"([^"]*)"/.exec(attributes);
    if (r === null || style === null) continue;
    const index = Number(style[1]);
    if (Number.isInteger(index) && index >= 0) out.set(r[1] as string, index);
  }
  return out;
}

function dimensionOf(sheet: Sheet): string {
  const columnCount = sheet.rows.reduce((max, row) => Math.max(max, row.length), 0);
  const rowCount = sheet.rows.length;
  if (columnCount === 0 || rowCount === 0) return 'A1';
  let lastRow = 0;
  let lastColumn = 0;
  sheet.rows.forEach((row, rowIndex) => {
    for (let column = 0; column < row.length; column += 1) {
      const cell = row[column];
      if (cell === undefined || (cell.value === null && cell.style === undefined)) continue;
      lastRow = Math.max(lastRow, rowIndex);
      lastColumn = Math.max(lastColumn, column);
    }
  });
  return `A1:${columnLetters(lastColumn)}${lastRow + 1}`;
}

function columnLetters(index: number): string {
  let n = index;
  let label = '';
  do {
    label = String.fromCharCode(65 + (n % 26)) + label;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return label;
}

/* ── sheetViews ───────────────────────────────────────────────────── */

function firstSheetView(sheetViewsXml: string): { attributes: string; selfClosing: boolean; inner: string } | null {
  const open = /<([A-Za-z_][\w.-]*:)?sheetView\b/.exec(sheetViewsXml);
  if (open === null) return null;
  const start = open.index;
  const end = findTagEnd(sheetViewsXml, start);
  if (end < 0) return null;
  const openTag = sheetViewsXml.slice(start, end + 1);
  if (openTag.endsWith('/>')) {
    return { attributes: attributesOf(openTag), selfClosing: true, inner: '' };
  }
  const nameMatch = /^<([A-Za-z_][\w.:-]*)/.exec(openTag);
  const name = nameMatch?.[1] ?? 'sheetView';
  const close = sheetViewsXml.indexOf(`</${name}>`, end);
  if (close < 0) return { attributes: attributesOf(openTag), selfClosing: true, inner: '' };
  return { attributes: attributesOf(openTag), selfClosing: false, inner: sheetViewsXml.slice(end + 1, close) };
}

function hasFrozenPane(sheetViewsXml: string): boolean {
  return /<pane\b[^>]*state="frozen(?:Split)?"/.test(sheetViewsXml);
}

function buildPane(sheet: Sheet): string {
  const frozen = sheet.frozen;
  if (frozen === undefined || (frozen.rows === 0 && frozen.columns === 0)) return '';
  const topLeft = `${columnLetters(frozen.columns)}${frozen.rows + 1}`;
  const xSplit = frozen.columns > 0 ? ` xSplit="${frozen.columns}"` : '';
  const ySplit = frozen.rows > 0 ? ` ySplit="${frozen.rows}"` : '';
  const activePane = frozen.columns > 0 && frozen.rows > 0 ? 'bottomRight' : frozen.columns > 0 ? 'topRight' : 'bottomLeft';
  return (
    `<pane${xSplit}${ySplit} topLeftCell="${topLeft}" activePane="${activePane}" state="frozen"/>` +
    `<selection pane="${activePane}" activeCell="${topLeft}" sqref="${topLeft}"/>`
  );
}

function patchSheetViews(original: string | undefined, sheet: Sheet): string | null {
  const pane = buildPane(sheet);
  if (original === undefined) {
    if (pane === '') return null;
    return `<sheetViews><sheetView workbookViewId="0">${pane}</sheetView></sheetViews>`;
  }
  const view = firstSheetView(original);
  if (view === null) return null;
  const frozen = pane !== '';
  if (!frozen && !hasFrozenPane(original)) return null; // 건드릴 이유 없음
  if (!frozen) {
    // 틀 고정 해제 — pane과 pane 소속 selection만 지운다(나머지 속성·선택은 보존).
    const cleaned = view.inner
      .replace(/<pane\b[^>]*\/>/g, '')
      .replace(/<selection\b[^>]*\bpane="[^"]*"[^>]*\/>/g, '');
    return `<sheetViews><sheetView${view.attributes}>${cleaned}</sheetView></sheetViews>`;
  }
  return `<sheetViews><sheetView${view.attributes}>${pane}</sheetView></sheetViews>`;
}

/* ── cols ─────────────────────────────────────────────────────────── */

interface ColumnSpec {
  readonly attributes: Array<[string, string]>;
}

function parseColumns(colsXml: string): { specs: Map<number, ColumnSpec>; max: number; hasAttrs: boolean } {
  const specs = new Map<number, ColumnSpec>();
  let max = 0;
  for (const match of colsXml.matchAll(/<col\b([^>]*?)\/?>/g)) {
    const attributes = match[1] ?? '';
    const pairs: Array<[string, string]> = [];
    for (const pair of attributes.matchAll(/([A-Za-z_:][\w.:-]*)\s*=\s*("[^"]*"|'[^']*')/g)) {
      pairs.push([pair[1] as string, (pair[2] as string).slice(1, -1)]);
    }
    const min = Number(pairs.find(([name]) => name === 'min')?.[1] ?? '0');
    const maxValue = Number(pairs.find(([name]) => name === 'max')?.[1] ?? '0');
    if (!Number.isFinite(min) || !Number.isFinite(maxValue) || min < 1 || maxValue < min) continue;
    const kept = pairs.filter(([name]) => name !== 'min' && name !== 'max');
    for (let index = min; index <= maxValue; index += 1) {
      specs.set(index, { attributes: kept.map(([name, value]) => [name, value] as [string, string]) });
      max = Math.max(max, index);
    }
  }
  return { specs, max, hasAttrs: specs.size > 0 };
}

function renderColumns(specs: ReadonlyMap<number, ColumnSpec>): string | null {
  const indexes = [...specs.keys()].sort((a, b) => a - b);
  if (indexes.length === 0) return null;
  const groups: string[] = [];
  let start = indexes[0] as number;
  let previous = start;
  let currentAttrs = JSON.stringify(specs.get(start)?.attributes ?? []);
  const flush = (from: number, to: number, attrs: string): void => {
    const pairs = JSON.parse(attrs) as Array<[string, string]>;
    const body = pairs.map(([name, value]) => ` ${name}="${escapeXmlAttr(value)}"`).join('');
    groups.push(`<col min="${from}" max="${to}"${body}/>`);
  };
  for (let index = 1; index < indexes.length; index += 1) {
    const column = indexes[index] as number;
    const attrs = JSON.stringify(specs.get(column)?.attributes ?? []);
    if (column === previous + 1 && attrs === currentAttrs) {
      previous = column;
      continue;
    }
    flush(start, previous, currentAttrs);
    start = column;
    previous = column;
    currentAttrs = attrs;
  }
  flush(start, previous, currentAttrs);
  return `<cols>${groups.join('')}</cols>`;
}

function mergeColumns(originalColsXml: string | undefined, sheet: Sheet, shift?: StructureShiftSpec): string | null {
  if (sheet.columns === undefined) return null; // 모델에 열 정보가 없으면 원본 유지
  const parsed = originalColsXml === undefined ? { specs: new Map<number, ColumnSpec>(), max: 0, hasAttrs: false } : parseColumns(originalColsXml);
  const specs = new Map<number, ColumnSpec>();
  if (shift !== undefined && shift.axis === 'cols') {
    // 열 이동이면 원본 열 속성(너비·숨김 외 style·outlineLevel 등)을 새 열 인덱스로 옮긴다.
    for (const [oneBased, spec] of parsed.specs) {
      const mapped = shiftColumnSpecIndex(oneBased, shift);
      if (mapped === null) continue;
      specs.set(mapped, { attributes: [...spec.attributes] });
    }
  } else {
    for (const [index, spec] of parsed.specs) specs.set(index, { attributes: [...spec.attributes] });
  }
  sheet.columns.forEach((column, zeroBased) => {
    const index = zeroBased + 1;
    const existing = specs.get(index);
    const attributes = existing === undefined ? [] : existing.attributes.filter(([name]) => name !== 'width' && name !== 'customWidth' && name !== 'hidden');
    if (column.width !== undefined) {
      attributes.unshift(['width', String(column.width)], ['customWidth', '1']);
    }
    if (column.hidden === true) attributes.push(['hidden', '1']);
    if (attributes.length === 0) {
      specs.delete(index);
      return;
    }
    specs.set(index, { attributes });
  });
  return renderColumns(specs);
}

/* ── merges ───────────────────────────────────────────────────────── */

function renderMerges(sheet: Sheet): string | null {
  const merges = sheet.merges ?? [];
  if (merges.length === 0) return null;
  return `<mergeCells count="${merges.length}">${merges
    .map((ref) => `<mergeCell ref="${escapeXmlAttr(ref)}"/>`)
    .join('')}</mergeCells>`;
}

/* ── sheetPr/tabColor ─────────────────────────────────────────────── */

function renderSheetPr(original: string | undefined, sheet: Sheet): string | null {
  if (sheet.tabColor === undefined) return null; // 원본 sheetPr(개요·페이지 설정)는 그대로 둔다
  const rgb = `FF${sheet.tabColor.replace(/^#/, '').toUpperCase()}`;
  const tabColor = `<tabColor rgb="${escapeXmlAttr(rgb)}"/>`;
  if (original === undefined) return `<sheetPr>${tabColor}</sheetPr>`;
  const openEnd = findTagEnd(original, 0);
  if (openEnd < 0) return null;
  const openTag = original.slice(0, openEnd + 1);
  if (openTag.endsWith('/>')) {
    return `${openTag.slice(0, -2).replace(/\s*$/, '')}>${tabColor}</sheetPr>`;
  }
  const nameMatch = /^<([A-Za-z_][\w.:-]*)/.exec(openTag);
  const name = nameMatch?.[1] ?? 'sheetPr';
  const closeStart = original.lastIndexOf(`</${name}>`);
  if (closeStart < 0) return null;
  const inner = original.slice(openEnd + 1, closeStart);
  const cleaned = inner.replace(/<tabColor\b[^>]*\/>/g, '');
  return `${openTag}${tabColor}${cleaned}</${name}>`;
}

/* ── 기능 집계 ────────────────────────────────────────────────────── */

/** 시트 XML에서 보존 대상 기능을 센다(검증·보고용). */
export function collectSheetFeatures(xml: string): SheetFeatureCount[] {
  const out: SheetFeatureCount[] = [];
  for (const feature of PRESERVED_SHEET_FEATURES) {
    const pattern = new RegExp(`<${feature}\\b`, 'g');
    const count = (xml.match(pattern) ?? []).length;
    if (count > 0) out.push({ feature, count });
  }
  return out;
}

/** `<extLst>` 안의 x14 조건부 서식처럼 다른 이름으로 들어간 확장 기능도 센다. */
export function collectExtensionFeatures(xml: string): SheetFeatureCount[] {
  const out: SheetFeatureCount[] = [];
  for (const name of ['x14:conditionalFormattings', 'x14:dataValidations', 'x14:sparklineGroups']) {
    const count = (xml.match(new RegExp(`<${name}\\b`, 'g')) ?? []).length;
    if (count > 0) out.push({ feature: name, count });
  }
  return out;
}

/* ── 진입점 ───────────────────────────────────────────────────────── */

/**
 * 원본 시트 XML을 유지한 채 소유 블록만 갱신한다.
 * 원본을 해석할 수 없으면 `null`을 돌려준다(호출자가 통째 재작성 여부를 결정).
 */
export function patchWorksheetXml(
  original: string,
  sheet: Sheet,
  deps: WorksheetRenderDeps,
  options: {
    readonly keepOriginalStyle?: ReadonlySet<string>;
    /** `A1` → 패치 전 모델 서식 JSON(원본 xf 파생의 일치 확인용). */
    readonly baseStyleJsons?: ReadonlyMap<string, string>;
    /** 행·열 삽입/삭제 — 원본 행·셀 속성·원본 `s`·열 속성을 새 주소로 옮긴다. */
    readonly shift?: StructureShiftSpec;
    /** 비소유(보존) 블록 변환 — `null`이면 블록을 뺀다(삭제 구간이 통째로 삼킨 경우). */
    readonly transformBlock?: (blockIndex: number, localName: string, xml: string) => string | null;
    /** 변환을 의도적으로 수행한 기능 이름 — 블록 수 감소 경고를 면제한다. */
    readonly transformedLocalNames?: ReadonlySet<string>;
  } = {},
): SheetPatchResult | null {
  const split = splitWorksheet(original);
  if (split === null) return null;

  const warnings: string[] = [];
  const preserved = [
    ...collectSheetFeatures(original),
    ...collectExtensionFeatures(original),
  ];

  const firstOf = (name: string): TopBlock | undefined => split.blocks.find((block) => block.localName === name);

  const shift = options.shift;
  const sheetDataBlock = firstOf('sheetData');
  const originalStyles = preservedStyleAttributes(sheetDataBlock?.xml ?? '');
  const sourceStyleIndexes = preservedStyleIndexes(sheetDataBlock?.xml ?? '');

  // 행 속성·셀 속성(높이·숨김·개요·cm/vm/ph 등)을 새 주소로 옮긴다.
  const rowAttributes = shift === undefined
    ? preservedRowAttributes(sheetDataBlock?.xml ?? '')
    : remapRowAttributeMap(preservedRowAttributes(sheetDataBlock?.xml ?? ''), shift);
  const cellAttributes = shift === undefined
    ? preservedCellAttributes(sheetDataBlock?.xml ?? '')
    : remapCellAttributeMap(preservedCellAttributes(sheetDataBlock?.xml ?? ''), shift);

  const keptStyles = new Map<string, string>();
  if (shift !== undefined) {
    // 이동한 셀은 자기 원본 `s`(xf 인덱스)를 새 주소로 그대로 들고 간다 — 모델 밖 서식
    // (wrapText·세로 정렬·회전·축소·gradientFill·개별 테두리·theme/tint 글꼴색·보호)을 잃지 않는다.
    for (const [address, style] of originalStyles) {
      const moved = mapShiftAddress(address, shift);
      if (moved !== null) keptStyles.set(moved, style);
    }
  } else {
    for (const address of options.keepOriginalStyle ?? []) {
      const style = originalStyles.get(address);
      if (style !== undefined) keptStyles.set(address, style);
    }
  }
  const preservedData: PreservedSheetData = {
    rowAttributes,
    cellAttributes,
    ...(keptStyles.size === 0 ? {} : { cellStyleAttributes: keptStyles }),
    ...(shift !== undefined || sourceStyleIndexes.size === 0 ? {} : { cellSourceStyleIndexes: sourceStyleIndexes }),
    ...(shift !== undefined || options.baseStyleJsons === undefined ? {} : { cellBaseStyleJsons: options.baseStyleJsons }),
  };

  const replacements = new Map<string, string>();
  replacements.set('dimension', `<dimension ref="${dimensionOf(sheet)}"/>`);
  replacements.set('sheetData', renderSheetData(sheet, deps, preservedData));

  const sheetViews = patchSheetViews(firstOf('sheetViews')?.xml, sheet);
  if (sheetViews !== null) replacements.set('sheetViews', sheetViews);

  const cols = mergeColumns(firstOf('cols')?.xml, sheet, shift);
  if (cols !== null) replacements.set('cols', cols);

  const sheetPr = renderSheetPr(firstOf('sheetPr')?.xml, sheet);
  if (sheetPr !== null) replacements.set('sheetPr', sheetPr);

  const merges = renderMerges(sheet);
  if (merges !== null) replacements.set('mergeCells', merges);

  const emitted = new Set<string>();
  const output: string[] = [];
  for (let blockIndex = 0; blockIndex < split.blocks.length; blockIndex += 1) {
    const block = split.blocks[blockIndex]!;
    if (!OWNED.has(block.localName)) {
      let blockXml = block.xml;
      if (options.transformBlock !== undefined) {
        const transformed = options.transformBlock(blockIndex, block.localName, block.xml);
        if (transformed === null) continue; // 삭제 구간이 블록을 통째로 삼켰다
        blockXml = transformed;
      }
      output.push(blockXml);
      continue;
    }
    if (emitted.has(block.localName)) continue; // 중복 소유 블록은 하나만 남긴다
    emitted.add(block.localName);
    const replacement = replacements.get(block.localName);
    if (replacement !== undefined) {
      output.push(replacement);
      continue;
    }
    // 대체물이 없으면: mergeCells는 비었으므로 제거, 나머지는 원본 유지.
    if (block.localName === 'mergeCells') continue;
    output.push(block.xml);
  }

  // 원본에 없던 소유 블록을 스키마 순서에 맞게 삽입한다.
  for (const [name, xml] of replacements) {
    if (emitted.has(name) || name === 'dimension' || name === 'sheetData') continue;
    insertOrdered(output, name, xml);
  }
  if (!emitted.has('dimension')) insertOrdered(output, 'dimension', replacements.get('dimension') as string);
  if (!emitted.has('sheetData')) insertOrdered(output, 'sheetData', replacements.get('sheetData') as string);

  const xml = `${split.prolog}${split.openTag}${output.join('')}${split.closeTag}`;

  // 보존 확인 — 원본에 있던 기능이 결과에서 줄었으면 경고한다(의도적으로 변환한 블록은 제외).
  const after = new Map(collectSheetFeatures(xml).map((entry) => [entry.feature, entry.count]));
  const exempt = options.transformedLocalNames ?? new Set<string>();
  for (const entry of preserved) {
    if (exempt.has(entry.feature)) continue;
    if ((after.get(entry.feature) ?? 0) < entry.count) {
      warnings.push(`시트 갱신 중 ${entry.feature} ${entry.count}개 중 ${after.get(entry.feature) ?? 0}개만 남았습니다.`);
    }
  }

  return { xml, preserved, warnings };
}

function remapRowAttributeMap(original: ReadonlyMap<number, string>, shift: StructureShiftSpec): Map<number, string> {
  const out = new Map<number, string>();
  for (const [rowIndex, attributes] of original) {
    const mapped = shiftRowAttributeIndex(rowIndex, shift);
    if (mapped === null) continue;
    out.set(mapped, attributes);
  }
  return out;
}

function remapCellAttributeMap(original: ReadonlyMap<string, string>, shift: StructureShiftSpec): Map<string, string> {
  const out = new Map<string, string>();
  for (const [address, attributes] of original) {
    const moved = mapShiftAddress(address, shift);
    if (moved === null) continue;
    out.set(moved, attributes);
  }
  return out;
}

function orderIndex(name: string): number {
  const index = (WORKSHEET_ORDER as readonly string[]).indexOf(localNameOf(name));
  return index < 0 ? WORKSHEET_ORDER.length : index;
}

function insertOrdered(blocks: string[], name: string, xml: string): void {
  const target = orderIndex(name);
  for (let index = 0; index < blocks.length; index += 1) {
    const match = /^<([A-Za-z_][\w.:-]*)/.exec(blocks[index] as string);
    const existing = match?.[1] ?? '';
    if (orderIndex(existing) > target) {
      blocks.splice(index, 0, xml);
      return;
    }
  }
  blocks.push(xml);
}

export type { Cell };
