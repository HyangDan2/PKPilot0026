/**
 * XLSX 객체 인벤토리와 제한 편집 — B301.
 *
 * WO-0002B의 탐색기는 "보존 파트" 목록만 보여 줬다. 이 모듈은 시트에 붙은
 * **표(table)·차트(chart)·그림·OLE·컨트롤**을 실제로 해석해 이름·범위·시리즈를 읽고,
 * 지원 범위 안에서 편집한다.
 *
 * 편집 원칙:
 * - 시트 모델이 아니라 **원본 파트 바이트**를 고친다(`pkg.patched`). 그래야 시트 파트와
 *   관계·다른 개체가 그대로 남는다.
 * - 지원 범위 밖(차트 종류·축·데이터 레이블·표 열 구조 변경)은 **명시적으로 거부**하고
 *   이유를 돌려준다. 조용히 무시하지 않는다.
 */
import { strFromU8, strToU8 } from 'fflate';

import type { WorkbookPackage } from './package.js';
import { replacePartInPackage } from './package.js';
import { attr, child, children, escapeXmlAttr, parseXml } from './xml.js';

export interface XlsxTableInfo {
  readonly partName: string;
  readonly sheetPart: string | null;
  readonly sheetRelId: string | null;
  readonly id: string | null;
  readonly name: string;
  readonly displayName: string;
  readonly ref: string;
  readonly headerRowCount: number;
  readonly totalsRowCount: number;
  readonly columns: readonly string[];
  readonly styleName: string | null;
  readonly showRowStripes: boolean;
}

export interface XlsxChartInfo {
  readonly partName: string;
  readonly sheetPart: string | null;
  readonly sheetRelId: string | null;
  readonly title: string | null;
  readonly chartTypes: readonly string[];
  readonly series: readonly {
    readonly index: number;
    readonly name: string | null;
    readonly categoriesRef: string | null;
    readonly valuesRef: string | null;
  }[];
  readonly hasLegend: boolean;
  readonly editable: readonly string[];
  readonly unsupported: readonly string[];
}

export interface XlsxObjectEntry {
  readonly kind: 'table' | 'chart' | 'drawing' | 'image' | 'oleObject' | 'control' | 'pivot' | 'comment' | 'conditionalFormatting' | 'dataValidation';
  readonly partName: string;
  readonly sheetPart: string | null;
  readonly label: string;
  readonly summary: string;
  readonly editable: boolean;
}

export interface XlsxObjectInventory {
  readonly tables: readonly XlsxTableInfo[];
  readonly charts: readonly XlsxChartInfo[];
  readonly objects: readonly XlsxObjectEntry[];
  readonly counts: Readonly<Record<string, number>>;
  readonly supportedEdits: readonly string[];
  readonly unsupported: readonly string[];
}

const CHART_TYPE_TAGS = [
  'barChart',
  'bar3DChart',
  'lineChart',
  'line3DChart',
  'pieChart',
  'pie3DChart',
  'doughnutChart',
  'areaChart',
  'area3DChart',
  'scatterChart',
  'radarChart',
  'bubbleChart',
  'stockChart',
  'surfaceChart',
  'surface3DChart',
  'ofPieChart',
] as const;

const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

interface RelationshipEntry {
  readonly id: string;
  readonly type: string;
  readonly target: string;
}

function dirOf(part: string): string {
  const index = part.lastIndexOf('/');
  return index < 0 ? '' : part.slice(0, index + 1);
}

function fileOf(part: string): string {
  return part.slice(dirOf(part).length);
}

function relsPartOf(part: string): string {
  return `${dirOf(part)}_rels/${fileOf(part)}.rels`;
}

function resolveTarget(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const stack: string[] = [];
  for (const segment of `${baseDir}${target}`.split('/')) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') stack.pop();
    else stack.push(segment);
  }
  return stack.join('/');
}

function readRels(pkg: WorkbookPackage, partName: string): RelationshipEntry[] {
  const entry = pkg.entries.find((candidate) => candidate.name === relsPartOf(partName));
  const data = pkg.patched.get(relsPartOf(partName)) ?? entry?.data;
  if (data === undefined) return [];
  const xml = strFromU8(data);
  const out: RelationshipEntry[] = [];
  for (const match of xml.matchAll(/<Relationship\b[^>]*\/?>/g)) {
    const tag = match[0];
    const id = /Id="([^"]*)"/.exec(tag)?.[1];
    const type = /Type="([^"]*)"/.exec(tag)?.[1];
    const target = /Target="([^"]*)"/.exec(tag)?.[1];
    if (id === undefined || type === undefined || target === undefined) continue;
    out.push({ id, type, target });
  }
  return out;
}

function partData(pkg: WorkbookPackage, partName: string): Uint8Array | undefined {
  return pkg.patched.get(partName) ?? pkg.created.get(partName) ?? pkg.entries.find((entry) => entry.name === partName)?.data;
}

function partNames(pkg: WorkbookPackage): string[] {
  const names = new Set<string>([
    ...pkg.entries.map((entry) => entry.name),
    ...pkg.created.keys(),
    ...pkg.patched.keys(),
  ]);
  for (const name of pkg.removed) names.delete(name);
  return [...names].sort();
}

/** 파트를 참조하는 시트(파트 이름·관계 id)를 찾는다. */
function ownerOf(pkg: WorkbookPackage, targetPart: string): { sheetPart: string; relId: string } | null {
  for (const sheet of pkg.sheetParts) {
    for (const rel of readRels(pkg, sheet.partName)) {
      if (resolveTarget(dirOf(sheet.partName), rel.target) === targetPart) {
        return { sheetPart: sheet.partName, relId: rel.id };
      }
    }
  }
  return null;
}

/* ── 표 ───────────────────────────────────────────────────────────── */

function toTableInfo(pkg: WorkbookPackage, partName: string): XlsxTableInfo | null {
  const data = partData(pkg, partName);
  if (data === undefined) return null;
  const root = child(parseXml(strFromU8(data)), 'table');
  if (root === undefined) return null;
  const columns = children(child(root, 'tableColumns'), 'tableColumn').map(
    (column) => attr(column, 'name') ?? attr(column, 'id') ?? '—',
  );
  const style = child(root, 'tableStyleInfo');
  const owner = ownerOf(pkg, partName);
  const headerRowCount = Number(attr(root, 'headerRowCount') ?? '1');
  const totalsRowCount = Number(attr(root, 'totalsRowCount') ?? '0');
  return {
    partName,
    sheetPart: owner?.sheetPart ?? null,
    sheetRelId: owner?.relId ?? null,
    id: attr(root, 'id') ?? null,
    name: attr(root, 'name') ?? attr(root, 'displayName') ?? partName,
    displayName: attr(root, 'displayName') ?? attr(root, 'name') ?? partName,
    ref: attr(root, 'ref') ?? 'A1',
    headerRowCount: Number.isFinite(headerRowCount) ? headerRowCount : 1,
    totalsRowCount: Number.isFinite(totalsRowCount) ? totalsRowCount : 0,
    columns,
    styleName: style === undefined ? null : (attr(style, 'name') ?? null),
    showRowStripes: attr(style, 'showRowStripes') === '1',
  };
}

export function listTables(pkg: WorkbookPackage): XlsxTableInfo[] {
  return partNames(pkg)
    .filter((name) => /^xl\/tables\/[^/]+\.xml$/.test(name))
    .map((name) => toTableInfo(pkg, name))
    .filter((info): info is XlsxTableInfo => info !== null);
}

/* ── 차트 ─────────────────────────────────────────────────────────── */

function chartTitleOf(xml: string): string | null {
  const titleBlock = /<c:title\b[\s\S]*?<\/c:title>/.exec(xml);
  const scoped = titleBlock === null ? xml : titleBlock[0];
  const texts = [...scoped.matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)].map((match) => match[1] ?? '');
  const joined = texts.join('').trim();
  return joined === '' ? null : decodeEntities(joined);
}

function decodeEntities(input: string): string {
  return input
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function seriesOf(xml: string): XlsxChartInfo['series'] {
  const out: Array<XlsxChartInfo['series'][number]> = [];
  const seriesBlocks = [...xml.matchAll(/<c:ser\b[\s\S]*?<\/c:ser>/g)].map((match) => match[0]);
  seriesBlocks.forEach((block, index) => {
    const nameBlock = /<c:tx\b[\s\S]*?<\/c:tx>/.exec(block)?.[0] ?? '';
    const nameValue = /<c:v>([\s\S]*?)<\/c:v>/.exec(nameBlock)?.[1];
    const nameRef = /<c:f>([\s\S]*?)<\/c:f>/.exec(nameBlock)?.[1];
    const categories = /<c:cat\b[\s\S]*?<\/c:cat>/.exec(block)?.[0] ?? '';
    const values = /<c:val\b[\s\S]*?<\/c:val>/.exec(block)?.[0] ?? '';
    out.push({
      index,
      name: nameValue === undefined ? (nameRef === undefined ? null : decodeEntities(nameRef)) : decodeEntities(nameValue),
      categoriesRef: /<c:f>([\s\S]*?)<\/c:f>/.exec(categories)?.[1] ?? null,
      valuesRef: /<c:f>([\s\S]*?)<\/c:f>/.exec(values)?.[1] ?? null,
    });
  });
  return out;
}

function toChartInfo(pkg: WorkbookPackage, partName: string): XlsxChartInfo | null {
  const data = partData(pkg, partName);
  if (data === undefined) return null;
  const xml = strFromU8(data);
  if (!/<c:chartSpace\b/.test(xml)) return null;
  const chartTypes = CHART_TYPE_TAGS.filter((tag) => new RegExp(`<c:${tag}\\b`).test(xml));
  const owner = ownerOf(pkg, partName);
  return {
    partName,
    sheetPart: owner?.sheetPart ?? null,
    sheetRelId: owner?.relId ?? null,
    title: chartTitleOf(xml),
    chartTypes,
    series: seriesOf(xml),
    hasLegend: /<c:legend\b/.test(xml),
    editable: ['title'],
    unsupported: ['차트 종류 변경', '시리즈 값 편집(임베디드 워크북 동기화 필요)', '축·데이터 레이블', '차트 추가/삭제'],
  };
}

export function listCharts(pkg: WorkbookPackage): XlsxChartInfo[] {
  return partNames(pkg)
    .filter((name) => /^xl\/charts\/[^/]+\.xml$/.test(name))
    .map((name) => toChartInfo(pkg, name))
    .filter((info): info is XlsxChartInfo => info !== null);
}

/* ── 인벤토리 ─────────────────────────────────────────────────────── */

function sheetFeatureCounts(pkg: WorkbookPackage): { cf: number; dv: number; bySheet: Map<string, { cf: number; dv: number }> } {
  const bySheet = new Map<string, { cf: number; dv: number }>();
  let cf = 0;
  let dv = 0;
  for (const sheet of pkg.sheetParts) {
    const data = partData(pkg, sheet.partName);
    if (data === undefined) continue;
    const xml = strFromU8(data);
    const cfCount = (xml.match(/<conditionalFormatting\b/g) ?? []).length;
    const dvCount = (xml.match(/<dataValidation\b/g) ?? []).length;
    if (cfCount > 0 || dvCount > 0) bySheet.set(sheet.partName, { cf: cfCount, dv: dvCount });
    cf += cfCount;
    dv += dvCount;
  }
  return { cf, dv, bySheet };
}

export function inspectXlsxObjects(pkg: WorkbookPackage): XlsxObjectInventory {
  const tables = listTables(pkg);
  const charts = listCharts(pkg);
  const counts: Record<string, number> = {};
  const bump = (key: string, by = 1): void => {
    counts[key] = (counts[key] ?? 0) + by;
  };
  const objects: XlsxObjectEntry[] = [];

  for (const table of tables) {
    bump('table');
    objects.push({
      kind: 'table',
      partName: table.partName,
      sheetPart: table.sheetPart,
      label: table.displayName,
      summary: `${table.ref} · ${table.columns.length}열${table.totalsRowCount > 0 ? ' · 합계 행' : ''}`,
      editable: true,
    });
  }

  for (const chart of charts) {
    bump('chart');
    objects.push({
      kind: 'chart',
      partName: chart.partName,
      sheetPart: chart.sheetPart,
      label: chart.title ?? (chart.chartTypes[0] ?? 'chart'),
      summary: `${chart.chartTypes.join('+') || '알 수 없음'} · 시리즈 ${chart.series.length}개`,
      editable: true,
    });
  }

  const features = sheetFeatureCounts(pkg);
  for (const [sheetPart, entry] of features.bySheet) {
    if (entry.cf > 0) {
      bump('conditionalFormatting', entry.cf);
      objects.push({
        kind: 'conditionalFormatting',
        partName: sheetPart,
        sheetPart,
        label: '조건부 서식',
        summary: `${entry.cf}개 규칙 블록 · 저장 시 원본 유지`,
        editable: false,
      });
    }
    if (entry.dv > 0) {
      bump('dataValidation', entry.dv);
      objects.push({
        kind: 'dataValidation',
        partName: sheetPart,
        sheetPart,
        label: '데이터 유효성',
        summary: `${entry.dv}개 검사 · 저장 시 원본 유지`,
        editable: false,
      });
    }
  }

  for (const name of partNames(pkg)) {
    if (name.startsWith('xl/drawings/') && name.endsWith('.xml') && !name.includes('_rels')) {
      bump('drawing');
      objects.push({ kind: 'drawing', partName: name, sheetPart: ownerOf(pkg, name)?.sheetPart ?? null, label: name.split('/').pop() ?? name, summary: '도형·그림 앵커', editable: false });
    } else if (name.startsWith('xl/media/')) {
      bump('image');
      objects.push({ kind: 'image', partName: name, sheetPart: null, label: name.split('/').pop() ?? name, summary: '이미지 바이트 보존', editable: false });
    } else if (name.startsWith('xl/embeddings/')) {
      bump('oleObject');
      objects.push({ kind: 'oleObject', partName: name, sheetPart: ownerOf(pkg, name)?.sheetPart ?? null, label: name.split('/').pop() ?? name, summary: '임베디드 개체(OLE)', editable: false });
    } else if (name.startsWith('xl/ctrlProps/')) {
      bump('control');
      objects.push({ kind: 'control', partName: name, sheetPart: ownerOf(pkg, name)?.sheetPart ?? null, label: name.split('/').pop() ?? name, summary: '컨트롤 속성', editable: false });
    } else if (name.startsWith('xl/pivot')) {
      bump('pivot');
      objects.push({ kind: 'pivot', partName: name, sheetPart: ownerOf(pkg, name)?.sheetPart ?? null, label: name.split('/').pop() ?? name, summary: '피벗 보존', editable: false });
    } else if (/^xl\/(threadedC|c)omments/.test(name)) {
      bump('comment');
      objects.push({ kind: 'comment', partName: name, sheetPart: ownerOf(pkg, name)?.sheetPart ?? null, label: name.split('/').pop() ?? name, summary: '메모 보존', editable: false });
    }
  }

  return {
    tables,
    charts,
    objects,
    counts,
    supportedEdits: ['표 이름·표시 이름', '표 머리글/합계 행 사용', '표 스타일 이름', '차트 제목'],
    unsupported: [
      '차트 종류·축·데이터 레이블 편집',
      '차트 시리즈 값 편집(임베디드 워크북 동기화 없음)',
      '차트 추가/삭제',
      '표 열 구조(추가·삭제) 변경',
      '조건부 서식·데이터 유효성 편집(원본 보존만)',
    ],
  };
}

/* ── 편집 ─────────────────────────────────────────────────────────── */

export interface TableUpdatePatch {
  readonly name?: string;
  readonly displayName?: string;
  readonly headerRowCount?: number;
  readonly totalsRowCount?: number;
  readonly styleName?: string;
  readonly showRowStripes?: boolean;
}

export class XlsxObjectError extends Error {
  readonly code: string;
  constructor(code: string, message: string) {
    super(message);
    this.name = 'XlsxObjectError';
    this.code = code;
  }
}

function setAttributesOnTag(tag: string, entries: ReadonlyArray<readonly [string, string | number | undefined]>): string {
  let next = tag;
  for (const [name, value] of entries) {
    if (value === undefined) continue;
    const pattern = new RegExp(`\\s+${name}="[^"]*"`);
    const attribute = ` ${name}="${escapeXmlAttr(String(value))}"`;
    next = pattern.test(next)
      ? next.replace(pattern, attribute)
      : next.replace(/\s*\/?>$/, (end) => `${attribute}${end.trim().startsWith('/') ? '/>' : '>'}`);
  }
  return next;
}

function refOfCells(ref: string): { from: string; to: string; startColumn: string; startRow: number; endColumn: string; endRow: number } | null {
  const match = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(ref.trim().toUpperCase());
  if (match === null) return null;
  const from = `${match[1]}${match[2]}`;
  const to = match[3] === undefined ? from : `${match[3]}${match[4]}`;
  return {
    from,
    to,
    startColumn: match[1] as string,
    startRow: Number(match[2]),
    endColumn: match[3] ?? (match[1] as string),
    endRow: Number(match[4] ?? match[2]),
  };
}

export function updateTable(
  pkg: WorkbookPackage,
  partName: string,
  patch: TableUpdatePatch,
): { readonly pkg: WorkbookPackage; readonly before: XlsxTableInfo; readonly after: XlsxTableInfo } {
  const before = toTableInfo(pkg, partName);
  if (before === null) throw new XlsxObjectError('no-table', `표 파트를 찾을 수 없습니다: ${partName}`);
  const data = partData(pkg, partName);
  if (data === undefined) throw new XlsxObjectError('no-part', `파트가 없습니다: ${partName}`);
  let xml = strFromU8(data);

  const name = patch.name ?? patch.displayName;
  if (name !== undefined) {
    if (!/^[A-Za-z_\\][A-Za-z0-9_.\\]*$/.test(name)) {
      throw new XlsxObjectError('bad-name', `표 이름은 문자·숫자·밑줄만 쓸 수 있습니다(공백 불가): ${name}`);
    }
    if (listTables(pkg).some((table) => table.partName !== partName && (table.name === name || table.displayName === name))) {
      throw new XlsxObjectError('duplicate-name', `이미 있는 표 이름입니다: ${name}`);
    }
  }

  if (patch.headerRowCount !== undefined && patch.headerRowCount !== 0 && patch.headerRowCount !== 1) {
    throw new XlsxObjectError('bad-flag', '머리글 행은 0 또는 1만 가능합니다.');
  }
  if (patch.totalsRowCount !== undefined && patch.totalsRowCount !== 0 && patch.totalsRowCount !== 1) {
    throw new XlsxObjectError('bad-flag', '합계 행은 0 또는 1만 가능합니다.');
  }
  const headerRowCount = patch.headerRowCount ?? before.headerRowCount;
  const totalsRowCount = patch.totalsRowCount ?? before.totalsRowCount;
  const range = refOfCells(before.ref);
  if (range !== null) {
    const available = range.endRow - range.startRow + 1;
    if (headerRowCount + totalsRowCount > available) {
      throw new XlsxObjectError(
        'range-too-small',
        `표 범위 ${before.ref}(${available}행)에 머리글 ${headerRowCount} + 합계 ${totalsRowCount}행을 넣을 수 없습니다.`,
      );
    }
  }

  const rootMatch = /<table\b[^>]*>/.exec(xml);
  if (rootMatch === null) throw new XlsxObjectError('bad-xml', '표 XML의 <table> 요소를 찾을 수 없습니다.');
  xml = xml.replace(
    rootMatch[0],
    setAttributesOnTag(rootMatch[0], [
      ['name', name],
      ['displayName', name],
      ['headerRowCount', patch.headerRowCount],
      ['totalsRowCount', patch.totalsRowCount],
    ]),
  );

  const styleMatch = /<tableStyleInfo\b[^>]*\/?>/.exec(xml);
  if (patch.styleName !== undefined || patch.showRowStripes !== undefined) {
    if (styleMatch === null) {
      xml = xml.replace(
        /<\/table>/,
        `<tableStyleInfo${patch.styleName === undefined ? '' : ` name="${escapeXmlAttr(patch.styleName)}"`}${
          patch.showRowStripes === undefined ? '' : ` showRowStripes="${patch.showRowStripes ? 1 : 0}"`
        }/></table>`,
      );
    } else {
      xml = xml.replace(
        styleMatch[0],
        setAttributesOnTag(styleMatch[0], [
          ['name', patch.styleName],
          ['showRowStripes', patch.showRowStripes === undefined ? undefined : patch.showRowStripes ? 1 : 0],
        ]),
      );
    }
  }

  // 합계 행 유무에 맞춰 자동 필터 범위를 다시 계산한다(Excel 규칙).
  if (range !== null) {
    const autoFilter = /<autoFilter\b[^>]*\/?>/.exec(xml);
    const filterEndRow = range.endRow - totalsRowCount;
    if (autoFilter !== null && filterEndRow >= range.startRow) {
      xml = xml.replace(
        autoFilter[0],
        setAttributesOnTag(autoFilter[0], [['ref', `${range.startColumn}${range.startRow}:${range.endColumn}${filterEndRow}`]]),
      );
    }
  }

  const next = replacePartInPackage(pkg, partName, strToU8(xml));
  const after = toTableInfo(next, partName);
  return { pkg: next, before, after: after as XlsxTableInfo };
}

/** 차트 제목을 바꾼다 — 나머지 차트 XML(종류·시리즈·축)은 그대로 둔다. */
export function setChartTitle(
  pkg: WorkbookPackage,
  partName: string,
  title: string,
): { readonly pkg: WorkbookPackage; readonly before: string | null; readonly after: string } {
  const info = toChartInfo(pkg, partName);
  if (info === null) throw new XlsxObjectError('no-chart', `차트 파트를 찾을 수 없습니다: ${partName}`);
  const data = partData(pkg, partName);
  if (data === undefined) throw new XlsxObjectError('no-part', `파트가 없습니다: ${partName}`);
  const clean = title.trim();
  if (clean === '') throw new XlsxObjectError('empty-title', '차트 제목을 입력하세요.');
  let xml = strFromU8(data);

  const rich =
    `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${escapeXmlText(clean)}</a:t></a:r></a:p></c:rich></c:tx>` +
    '<c:overlay val="0"/></c:title>';
  const existing = /<c:title\b[\s\S]*?<\/c:title>/.exec(xml);
  if (existing !== null) {
    xml = xml.replace(existing[0], rich);
  } else {
    const chartOpen = /<c:chart\b[^>]*>/.exec(xml);
    if (chartOpen === null) throw new XlsxObjectError('bad-xml', '차트 XML의 <c:chart> 요소를 찾을 수 없습니다.');
    xml = xml.replace(chartOpen[0], `${chartOpen[0]}${rich}`);
  }
  // 자동 제목 숨김을 끈다(제목이 보이도록).
  xml = xml.replace(/<c:autoTitleDeleted\b[^>]*\/>/, '<c:autoTitleDeleted val="0"/>');
  if (!/<c:autoTitleDeleted\b/.test(xml)) {
    const chartOpen = /<c:chart\b[^>]*>/.exec(xml);
    if (chartOpen !== null) xml = xml.replace(chartOpen[0], `${chartOpen[0]}<c:autoTitleDeleted val="0"/>`);
  }

  const next = replacePartInPackage(pkg, partName, strToU8(xml));
  return { pkg: next, before: info.title, after: clean };
}

function escapeXmlText(input: string): string {
  return input.replace(/[&<>]/g, (ch) => (ch === '&' ? '&amp;' : ch === '<' ? '&lt;' : '&gt;'));
}

/** 관계 파트가 참조하는 대상이 모두 있는지 확인한다(B303 검증 보조). */
export function missingRelationshipTargets(pkg: WorkbookPackage, partName: string): string[] {
  const missing: string[] = [];
  for (const rel of readRels(pkg, partName)) {
    if (rel.id === '') continue;
    const target = resolveTarget(dirOf(partName), rel.target);
    if (!partNames(pkg).includes(target)) missing.push(`${rel.id} → ${target}`);
  }
  return missing;
}

export { REL_NS };
