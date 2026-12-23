/**
 * 브라우저 XLSX 라이터 — `Workbook` → 실제 `.xlsx` 바이트 (B101·B104).
 *
 * OPC 파트를 직접 조립한다(ExcelJS 미포함). 출력은 Excel·LibreOffice가 여는
 * 표준 SpreadsheetML이며, `calcPr fullCalcOnLoad="1"`로 열 때 재계산을 유도한다.
 */
import { cellAddress } from '../address.js';
import { isFormula } from '../model.js';
import type { Cell, Sheet, Workbook } from '../model.js';

import { StyleWriter } from './styles.js';
import { stylePatchOriginOf } from './style-provenance.js';
import {
  XML_DECLARATION,
  escapeOoxmlString,
  escapeXmlAttr,
  escapeXmlText,
  textNode,
} from './xml.js';
import { textEntry, writeZip } from './zip.js';
import type { ZipEntry } from './zip.js';

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_PACKAGE_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

const CONTENT_TYPE = {
  workbook: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  worksheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
  styles: 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
  sharedStrings: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
  core: 'application/vnd.openxmlformats-package.core-properties+xml',
  app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
} as const;

export interface WriteOptions {
  /** ZIP 타임스탬프 고정값(기본: 문서 생성 시각 또는 2026-01-01). */
  readonly timestamp?: Date;
  /** 공유 문자열 대신 인라인 문자열을 쓴다(디버깅용, 기본 false). */
  readonly inlineStrings?: boolean;
}

interface StringTable {
  readonly index: (value: string) => number;
  readonly count: number;
  readonly unique: number;
  readonly xml: string;
}

class SharedStrings {
  readonly #index = new Map<string, number>();
  readonly #values: string[] = [];
  #references = 0;

  add(value: string): number {
    this.#references += 1;
    const existing = this.#index.get(value);
    if (existing !== undefined) return existing;
    const next = this.#values.length;
    this.#values.push(value);
    this.#index.set(value, next);
    return next;
  }

  get size(): number {
    return this.#values.length;
  }

  toTable(): StringTable {
    const items = this.#values.map(
      (value) => `<si>${textNode('t', escapeOoxmlString(value))}</si>`,
    );
    const xml =
      XML_DECLARATION +
      `<sst xmlns="${NS_MAIN}" count="${this.#references}" uniqueCount="${items.length}">${items.join('')}</sst>`;
    return {
      index: (value: string) => this.#index.get(value) ?? -1,
      count: this.#references,
      unique: items.length,
      xml,
    };
  }
}

function sheetNameAttribute(name: string): string {
  return escapeXmlAttr(escapeOoxmlString(name));
}

function numericText(value: number): string {
  return Number.isFinite(value) ? String(value) : '0';
}

export interface StringTableSink {
  add(value: string): number;
}

/** 시트 파트 렌더링에 필요한 최소 의존성 — 전체 재작성(StyleWriter)과 증분(StylesPatcher)이 같은 코드를 쓴다. */
export interface WorksheetRenderDeps {
  /**
   * `sourceXfIndex`·`baseStyleJson`은 원본 셀의 `s` 인덱스와 패치 전 모델 서식 — 주면
   * 원본 서식의 비대상 속성을 보존한 파생 xf를 만든다.
   */
  readonly styleIndex: (style: Cell['style'], sourceXfIndex?: number, baseStyleJson?: string) => number | undefined;
  /** 없으면 인라인 문자열(`inlineStr`)로 쓴다 — 다른 시트의 공유 문자열 인덱스를 건드리지 않는다. */
  readonly strings?: StringTableSink | undefined;
}

function cellXml(
  cell: Cell,
  row: number,
  column: number,
  deps: WorksheetRenderDeps,
  extraAttributes = '',
  /** 원본 `s="N"` 속성 — 모델 서식이 원본과 같을 때 그대로 다시 쓴다(테두리 등 모델 밖 서식 보존). */
  styleOverride?: string,
  /** 원본 셀의 `s` 인덱스(서식 패치로 바뀐 같은 셀의 원문 보존 파생용). */
  sourceStyleIndex?: number,
  /** 패치 전 모델 서식 JSON(원본 xf 모델 서식과의 일치 확인용). */
  baseStyleJson?: string,
): string {
  const reference = cellAddress(row, column);
  const styleIndex =
    styleOverride === undefined ? deps.styleIndex(cell.style, sourceStyleIndex, baseStyleJson) : undefined;
  const styleAttr = `${styleOverride !== undefined ? ` ${styleOverride}` : styleIndex === undefined ? '' : ` s="${styleIndex}"`}${extraAttributes}`;
  const value = cell.value;
  const strings = deps.strings;

  if (isFormula(value)) {
    const formula = escapeXmlText(value.formula);
    const result = value.result;
    if (result === undefined || result === null) {
      return `<c r="${reference}"${styleAttr}><f>${formula}</f></c>`;
    }
    if (typeof result === 'number') {
      return `<c r="${reference}"${styleAttr}><f>${formula}</f><v>${numericText(result)}</v></c>`;
    }
    if (typeof result === 'boolean') {
      return `<c r="${reference}"${styleAttr} t="b"><f>${formula}</f><v>${result ? 1 : 0}</v></c>`;
    }
    return `<c r="${reference}"${styleAttr} t="str"><f>${formula}</f><v>${escapeXmlText(result)}</v></c>`;
  }

  if (value === null) {
    // 서식만 있는 빈 셀 — 원본 `s` 보존(styleOverride)이나 모델 서식이 있으면 셀 자체를 남긴다.
    return styleOverride === undefined && styleIndex === undefined ? '' : `<c r="${reference}"${styleAttr}/>`;
  }
  if (typeof value === 'number') {
    return `<c r="${reference}"${styleAttr}><v>${numericText(value)}</v></c>`;
  }
  if (typeof value === 'boolean') {
    return `<c r="${reference}"${styleAttr} t="b"><v>${value ? 1 : 0}</v></c>`;
  }

  const text = escapeOoxmlString(value);
  if (strings === undefined) {
    return `<c r="${reference}"${styleAttr} t="inlineStr"><is>${textNode('t', text)}</is></c>`;
  }
  const index = strings.add(value);
  return `<c r="${reference}"${styleAttr} t="s"><v>${index}</v></c>`;
}

/** 원래 시트 XML에서 보존한 행·셀 속성(높이·숨김·개요 수준 등 모델에 없는 값). */
export interface PreservedSheetData {
  /** 0부터 시작하는 행 번호 → `<row>`에 그대로 다시 붙일 속성 문자열(`r` 제외). */
  readonly rowAttributes?: ReadonlyMap<number, string>;
  /** `A1` 셀 주소 → `<c>`에 그대로 다시 붙일 속성 문자열(`r`·`s`·`t` 제외). */
  readonly cellAttributes?: ReadonlyMap<string, string>;
  /**
   * `A1` 셀 주소 → 원본 `s="N"` 속성. 값이 있으면 모델 서식으로 계산하지 않고 원본 인덱스를 쓴다
   * (테두리·보호처럼 모델이 표현하지 않는 서식이 사라지지 않는다).
   */
  readonly cellStyleAttributes?: ReadonlyMap<string, string>;
  /** `A1` 셀 주소 → 원본 `s` 인덱스(서식이 바뀐 셀의 비대상 원본 서식 보존 파생용). */
  readonly cellSourceStyleIndexes?: ReadonlyMap<string, number>;
  /** `A1` 셀 주소 → 패치 전 모델 서식 JSON(서식 패치 전 원본 셀 확인용). */
  readonly cellBaseStyleJsons?: ReadonlyMap<string, string>;
}

/**
 * `<sheetData>` 블록 — 모델 행/셀을 렌더링한다.
 *
 * `preserved`를 주면 원본 행 높이(`ht`)·숨김·개요 수준 같은 모델 밖 속성을 잃지 않는다.
 * 패키지 증분 저장(시트 외과적 갱신)이 이 경로를 쓴다.
 */
export function renderSheetData(
  sheet: Sheet,
  deps: WorksheetRenderDeps,
  preserved: PreservedSheetData = {},
): string {
  const rowCount = sheet.rows.length;
  // 모델 행 밖에 속성만 있는 행(높이·숨김·개행 속성만 있고 셀이 없는 원본 `<row>`)도 남긴다.
  let maxAttrRow = rowCount - 1;
  if (preserved.rowAttributes !== undefined) {
    for (const key of preserved.rowAttributes.keys()) maxAttrRow = Math.max(maxAttrRow, key);
  }
  const rows: string[] = [];
  for (let rowIndex = 0; rowIndex <= maxAttrRow; rowIndex += 1) {
    const row = sheet.rows[rowIndex];
    const attributes = preserved.rowAttributes?.get(rowIndex) ?? '';
    if (row === undefined) {
      if (attributes !== '') rows.push(`<row r="${rowIndex + 1}"${attributes}/>`);
      continue;
    }
    const cells: string[] = [];
    for (let column = 0; column < row.length; column += 1) {
      const cell = row[column];
      if (cell === undefined) continue;
      const reference = cellAddress(rowIndex, column);
      const extra = preserved.cellAttributes?.get(reference) ?? '';
      // 원본 xf 파생은 이 주소에서 서식 패치만 맞은 셀(출처 표식 일치)에만 적용한다 —
      // 행·열 이동으로 다른 셀이 들어온 주소의 원본 `s`를 잘못 복제하지 않기 위함이다.
      const origin = stylePatchOriginOf(cell.style);
      const patchHere = origin !== undefined && origin.sheet === sheet.name && origin.address === reference;
      const xml = cellXml(
        cell,
        rowIndex,
        column,
        deps,
        extra,
        preserved.cellStyleAttributes?.get(reference),
        patchHere ? preserved.cellSourceStyleIndexes?.get(reference) : undefined,
        patchHere ? preserved.cellBaseStyleJsons?.get(reference) : undefined,
      );
      if (xml !== '') cells.push(xml);
    }
    if (cells.length === 0) {
      if (attributes !== '') rows.push(`<row r="${rowIndex + 1}"${attributes}/>`);
      continue;
    }
    rows.push(`<row r="${rowIndex + 1}"${attributes}>${cells.join('')}</row>`);
  }
  return `<sheetData>${rows.join('')}</sheetData>`;
}

/** 워크시트 파트 XML — 모델 시트 → SpreadsheetML (공개: 패키지 증분 저장이 쓴다). */
export function renderWorksheet(sheet: Sheet, deps: WorksheetRenderDeps): string {
  const columnCount = sheet.rows.reduce((max, row) => Math.max(max, row.length), 0);
  const rowCount = sheet.rows.length;
  const dimension =
    columnCount === 0 || rowCount === 0 ? 'A1' : `A1:${cellAddress(rowCount - 1, columnCount - 1)}`;

  const cols: string[] = [];
  sheet.columns?.forEach((column, index) => {
    if (column.width === undefined && column.hidden !== true) return;
    const width = column.width ?? 8.43;
    cols.push(
      `<col min="${index + 1}" max="${index + 1}" width="${width}" customWidth="1"${column.hidden === true ? ' hidden="1"' : ''}/>`,
    );
  });

  const views: string[] = [];
  if (sheet.frozen !== undefined && (sheet.frozen.rows > 0 || sheet.frozen.columns > 0)) {
    const topLeft = cellAddress(sheet.frozen.rows, sheet.frozen.columns);
    views.push(
      `<sheetView workbookViewId="0"><pane${sheet.frozen.columns > 0 ? ` xSplit="${sheet.frozen.columns}"` : ''}${
        sheet.frozen.rows > 0 ? ` ySplit="${sheet.frozen.rows}"` : ''
      } topLeftCell="${topLeft}" activePane="bottomRight" state="frozen"/><selection pane="bottomRight" activeCell="${topLeft}" sqref="${topLeft}"/></sheetView>`,
    );
  } else {
    views.push('<sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView>');
  }

  const merges = sheet.merges ?? [];

  return [
    XML_DECLARATION,
    `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">`,
    sheet.tabColor === undefined
      ? ''
      : `<sheetPr><tabColor rgb="FF${sheet.tabColor.replace(/^#/, '').toUpperCase()}"/></sheetPr>`,
    `<dimension ref="${dimension}"/>`,
    `<sheetViews>${views.join('')}</sheetViews>`,
    '<sheetFormatPr defaultRowHeight="15"/>',
    cols.length === 0 ? '' : `<cols>${cols.join('')}</cols>`,
    renderSheetData(sheet, deps),
    merges.length === 0
      ? ''
      : `<mergeCells count="${merges.length}">${merges.map((ref) => `<mergeCell ref="${escapeXmlAttr(ref)}"/>`).join('')}</mergeCells>`,
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>',
    '</worksheet>',
  ]
    .filter((part) => part !== '')
    .join('');
}

function workbookXml(workbook: Workbook): string {
  return (
    XML_DECLARATION +
    `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">` +
    '<workbookPr/>' +
    '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="16000" windowHeight="9000"/></bookViews>' +
    renderSheetsBlock(
      workbook.sheets.map((sheet, index) => ({
        name: sheet.name,
        sheetId: index + 1,
        rId: `rId${index + 1}`,
      })),
    ) +
    '<calcPr calcId="202612" fullCalcOnLoad="1"/>' +
    '</workbook>'
  );
}

/** `<sheets>` 블록 — 시트 이름·sheetId·r:id(·state)만 다시 쓴다. */
export function renderSheetsBlock(
  sheets: ReadonlyArray<{ readonly name: string; readonly sheetId: number; readonly rId: string; readonly state?: string }>,
): string {
  const items = sheets
    .map(
      (sheet) =>
        `<sheet name="${sheetNameAttribute(sheet.name)}" sheetId="${sheet.sheetId}" r:id="${escapeXmlAttr(sheet.rId)}"${
          sheet.state === undefined || sheet.state === '' ? '' : ` state="${escapeXmlAttr(sheet.state)}"`
        }/>`,
    )
    .join('');
  return `<sheets>${items}</sheets>`;
}

/** 빈 워크시트 파트(시트 추가 시) — 스키마 필수 요소를 모두 갖춘 최소 문서. */
export const WORKSHEET_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';

export function emptyWorksheetXml(): string {
  return [
    XML_DECLARATION,
    `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}">`,
    '<dimension ref="A1"/>',
    '<sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>',
    '<sheetFormatPr defaultRowHeight="15"/>',
    '<sheetData/>',
    '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>',
    '</worksheet>',
  ].join('');
}

function workbookRels(workbook: Workbook, hasSharedStrings: boolean): string {
  const relations = workbook.sheets.map(
    (_sheet, index) =>
      `<Relationship Id="rId${index + 1}" Type="${NS_REL}/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`,
  );
  relations.push(`<Relationship Id="rId${workbook.sheets.length + 1}" Type="${NS_REL}/styles" Target="styles.xml"/>`);
  if (hasSharedStrings) {
    relations.push(
      `<Relationship Id="rId${workbook.sheets.length + 2}" Type="${NS_REL}/sharedStrings" Target="sharedStrings.xml"/>`,
    );
  }
  return XML_DECLARATION + `<Relationships xmlns="${NS_PACKAGE_REL}">${relations.join('')}</Relationships>`;
}

function packageRels(): string {
  return (
    XML_DECLARATION +
    `<Relationships xmlns="${NS_PACKAGE_REL}">` +
    `<Relationship Id="rId1" Type="${NS_REL}/officeDocument" Target="xl/workbook.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
    `<Relationship Id="rId3" Type="${NS_REL}/extended-properties" Target="docProps/app.xml"/>` +
    '</Relationships>'
  );
}

function contentTypes(workbook: Workbook, hasSharedStrings: boolean): string {
  const overrides = [
    `<Override PartName="/xl/workbook.xml" ContentType="${CONTENT_TYPE.workbook}"/>`,
    ...workbook.sheets.map(
      (_sheet, index) =>
        `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="${CONTENT_TYPE.worksheet}"/>`,
    ),
    `<Override PartName="/xl/styles.xml" ContentType="${CONTENT_TYPE.styles}"/>`,
    ...(hasSharedStrings
      ? [`<Override PartName="/xl/sharedStrings.xml" ContentType="${CONTENT_TYPE.sharedStrings}"/>`]
      : []),
    `<Override PartName="/docProps/core.xml" ContentType="${CONTENT_TYPE.core}"/>`,
    `<Override PartName="/docProps/app.xml" ContentType="${CONTENT_TYPE.app}"/>`,
  ];
  return (
    XML_DECLARATION +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    overrides.join('') +
    '</Types>'
  );
}

function coreProperties(workbook: Workbook, timestamp: Date): string {
  const meta = workbook.meta;
  const created = meta.createdAt === undefined ? timestamp : new Date(meta.createdAt);
  const createdIso = Number.isNaN(created.getTime()) ? timestamp.toISOString() : created.toISOString();
  const parts = [
    meta.title === undefined ? '' : `<dc:title>${escapeXmlText(meta.title)}</dc:title>`,
    meta.creator === undefined ? '' : `<dc:creator>${escapeXmlText(meta.creator)}</dc:creator>`,
    `<cp:lastModifiedBy>${escapeXmlText(meta.generator ?? 'pkpilot0026')}</cp:lastModifiedBy>`,
    `<dcterms:created xsi:type="dcterms:W3CDTF">${createdIso}</dcterms:created>`,
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${createdIso}</dcterms:modified>`,
  ];
  return (
    XML_DECLARATION +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"' +
    ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"' +
    ' xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    parts.join('') +
    '</cp:coreProperties>'
  );
}

function appProperties(workbook: Workbook): string {
  const titles = workbook.sheets.map((sheet) => `<vt:lpstr>${escapeXmlText(sheet.name)}</vt:lpstr>`).join('');
  return (
    XML_DECLARATION +
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"' +
    ' xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    `<Application>${escapeXmlText(workbook.meta.generator ?? 'pkpilot0026')}</Application>` +
    '<DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>' +
    `<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>워크시트</vt:lpstr></vt:variant><vt:variant><vt:i4>${workbook.sheets.length}</vt:i4></vt:variant></vt:vector></HeadingPairs>` +
    `<TitlesOfParts><vt:vector size="${workbook.sheets.length}" baseType="lpstr">${titles}</vt:vector></TitlesOfParts>` +
    '<Company></Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>' +
    '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>1.0</AppVersion>' +
    '</Properties>'
  );
}

export interface WrittenWorkbook {
  readonly bytes: Uint8Array;
  /** 파트 이름(ZIP 엔트리 순서). 계약 v0.2 표기를 따라 `partNames`. */
  readonly partNames: readonly string[];
  /** 파트별 바이트 — `PartStore` 동기화(세션 계층)에 쓴다. */
  readonly entries: readonly ZipEntry[];
  readonly sharedStrings: number;
  readonly styles: number;
}

/** 워크북을 `.xlsx` 파트 집합으로 직렬화한다. */
export function writeXlsxParts(workbook: Workbook, options: WriteOptions = {}): WrittenWorkbook {
  if (workbook.sheets.length === 0) {
    throw new Error('워크북에 시트가 없습니다 — XLSX는 시트 1개 이상이 필요합니다.');
  }
  const styles = new StyleWriter();
  const strings = options.inlineStrings === true ? undefined : new SharedStrings();

  const sheetParts = workbook.sheets.map((sheet, index) => ({
    name: `xl/worksheets/sheet${index + 1}.xml`,
    xml: renderWorksheet(sheet, { styleIndex: (style) => styles.styleIndex(style), strings }),
  }));
  const hasSharedStrings = strings !== undefined && strings.size > 0;
  const stringTable = hasSharedStrings ? strings.toTable() : undefined;

  const createdAt = workbook.meta.createdAt === undefined ? undefined : new Date(workbook.meta.createdAt);
  const timestamp =
    options.timestamp ??
    (createdAt !== undefined && !Number.isNaN(createdAt.getTime()) ? createdAt : new Date('2026-01-01T00:00:00.000Z'));

  const entries: ZipEntry[] = [];
  entries.push(textEntry('[Content_Types].xml', contentTypes(workbook, hasSharedStrings)));
  entries.push(textEntry('_rels/.rels', packageRels()));
  entries.push(textEntry('docProps/core.xml', coreProperties(workbook, timestamp)));
  entries.push(textEntry('docProps/app.xml', appProperties(workbook)));
  entries.push(textEntry('xl/workbook.xml', workbookXml(workbook)));
  entries.push(textEntry('xl/_rels/workbook.xml.rels', workbookRels(workbook, hasSharedStrings)));
  entries.push(textEntry('xl/styles.xml', styles.toXml()));
  if (stringTable !== undefined) entries.push(textEntry('xl/sharedStrings.xml', stringTable.xml));
  for (const part of sheetParts) entries.push(textEntry(part.name, part.xml));

  const bytes = writeZip(entries, { level: 6, mtime: timestamp });

  return {
    bytes,
    partNames: entries.map((entry) => entry.name),
    entries,
    sharedStrings: stringTable?.unique ?? 0,
    styles: styles.xfCount,
  };
}

/** 워크북을 `.xlsx` 바이트로 만든다. */
export function writeXlsxBrowser(workbook: Workbook, options: WriteOptions = {}): Uint8Array {
  return writeXlsxParts(workbook, options).bytes;
}
