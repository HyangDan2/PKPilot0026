/**
 * 패키지(OPC) 수준 시트 편집 — B202.
 *
 * WO-0001B의 저장 경로는 모델 전체를 다시 써서 `.xlsx`를 만들었다. 그러면 시트 하나를
 * 추가/삭제/복제해도 모든 시트 파트의 바이트가 바뀐다. 이 모듈은 원본 ZIP 엔트리를 들고
 * 있다가 **바뀐 파트만** 다시 써서 나머지 시트 파트를 바이트 그대로 보존한다.
 *
 * 원칙:
 * - 구조 변경(추가·삭제·복제·이름변경)은 `workbook.xml`·관계·ContentTypes·app.xml과
 *   대상 시트 파트만 갱신한다.
 * - 내용이 바뀐 시트만 다시 렌더링하고, 새 서식은 `StylesPatcher`로 기존 styles.xml 뒤에
 *   덧붙여 다른 시트의 `s="N"` 인덱스를 깨지 않는다.
 * - 저장은 항상 `쓰기 → 형식 검증 → 재개방 → 모델 비교`까지 통과해야 성공이다.
 */
import { strFromU8, strToU8 } from 'fflate';

import { cellAddress } from '../address.js';
import { isFormula } from '../model.js';
import type { Sheet, Workbook } from '../model.js';
import { diffWorkbooks, workbookSummary } from '../verify.js';
import type { WorkbookDiff, WorkbookSummary } from '../verify.js';

import { findMainPart, assertXlsx, probeFormat } from './detect.js';
import type { FormatProbe } from './detect.js';
import { recalculateWorkbook } from './formula.js';
import { readXlsxBrowser } from './reader.js';
import { patchWorksheetXml } from './sheet-patch.js';
import type { SheetFeatureCount } from './sheet-patch.js';
import type { StructureShiftSpec } from './structure-shift-xml.js';
import { StylesPatcher } from './styles-patch.js';
import { applyWorkbookStructureFixes } from './workbook-structure.js';
import { emptyWorksheetXml, WORKSHEET_CONTENT_TYPE, renderSheetsBlock, renderWorksheet } from './writer.js';
import { readZip, writeZip } from './zip.js';
import type { ZipEntry } from './zip.js';
import { attr, child, children, escapeXmlAttr, escapeXmlText, parseXml } from './xml.js';

const REL_TYPE_WORKSHEET = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const REL_TYPE_STYLES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';
const REL_TYPE_CALC_CHAIN = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const STYLES_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml';
const CALC_CHAIN_PART = 'xl/calcChain.xml';

export interface SheetPartRef {
  readonly name: string;
  readonly partName: string;
  readonly sheetId: number;
  readonly rId: string;
  /** `hidden`/`veryHidden` 등 원본 상태(모델에는 없다). */
  readonly state?: string;
}

export interface WorkbookPackage {
  /** 열 때의 입력 바이트(불변). */
  readonly bytes: Uint8Array;
  readonly fileName: string;
  readonly mainPart: string;
  /** 원본 ZIP 엔트리(순서·바이트 불변). */
  readonly entries: readonly ZipEntry[];
  /** 현재 모델 시트와 같은 순서의 시트 파트 참조. */
  readonly sheetParts: readonly SheetPartRef[];
  /** 이 패키지가 만든 파트(빈 시트·복제본). */
  readonly created: ReadonlyMap<string, Uint8Array>;
  /**
   * 원본 파트를 **같은 이름으로 교체**한 바이트(B301 표·차트 편집 등).
   * `created`는 새 파트만 담으므로 기존 파트 수정은 이 맵으로 넘긴다.
   */
  readonly patched: ReadonlyMap<string, Uint8Array>;
  /** 이 패키지가 지운 파트. */
  readonly removed: readonly string[];
  /** partName → 열 때의 시트 지문(내용이 바뀐 시트만 다시 쓰기 위한 기준). */
  readonly baseFingerprints: ReadonlyMap<string, string>;
  readonly warnings: readonly string[];
}

export class PackageStructureError extends Error {
  readonly code: string;
  constructor(code: string, message: string) {
    super(message);
    this.name = 'PackageStructureError';
    this.code = code;
  }
}

function decodeXmlEntities(input: string): string {
  return input
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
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

/** 상대 Target(`worksheets/sheet1.xml`) — `xl/workbook.xml` 기준. */
function relativeFromXl(partName: string): string {
  return partName.startsWith('xl/') ? partName.slice(3) : partName;
}

/** 시트 내용 지문 — 이름은 파일 안에 없으므로 제외한다(이름변경만으로 재작성하지 않는다). */
export function sheetFingerprint(sheet: Sheet): string {
  return JSON.stringify({
    rows: sheet.rows.map((row) =>
      row.map((cell) => [
        isFormula(cell.value) ? `=${cell.value.formula}` : cell.value,
        isFormula(cell.value) ? (cell.value.result ?? null) : undefined,
        cell.style ?? null,
        cell.note ?? null,
      ]),
    ),
    merges: sheet.merges ?? [],
    frozen: sheet.frozen ?? null,
    columns: sheet.columns ?? null,
    tabColor: sheet.tabColor ?? null,
  });
}

interface RelationshipEntry {
  readonly id: string;
  readonly type: string;
  readonly target: string;
  readonly raw: string;
}

function readRelationships(xml: string | undefined): RelationshipEntry[] {
  if (xml === undefined) return [];
  const out: RelationshipEntry[] = [];
  for (const match of xml.matchAll(/<Relationship\b[^>]*\/?>/g)) {
    const tag = match[0];
    const id = /Id="([^"]*)"/.exec(tag)?.[1];
    const type = /Type="([^"]*)"/.exec(tag)?.[1];
    const target = /Target="([^"]*)"/.exec(tag)?.[1];
    if (id === undefined || type === undefined || target === undefined) continue;
    out.push({ id, type, target, raw: tag });
  }
  return out;
}

function readSheetParts(workbookXml: string, rels: readonly RelationshipEntry[]): SheetPartRef[] {
  const root = child(parseXml(workbookXml), 'workbook');
  const out: SheetPartRef[] = [];
  for (const node of children(child(root, 'sheets'), 'sheet')) {
    const name = attr(node, 'name');
    const rId = attr(node, 'r:id');
    if (name === undefined || rId === undefined) continue;
    const sheetIdValue = Number(attr(node, 'sheetId') ?? 'NaN');
    const rel = rels.find((candidate) => candidate.id === rId);
    const partName = rel === undefined ? `xl/worksheets/sheet${out.length + 1}.xml` : resolveTarget('xl/', rel.target);
    const state = attr(node, 'state');
    out.push({
      name: decodeXmlEntities(name),
      partName,
      sheetId: Number.isFinite(sheetIdValue) ? sheetIdValue : out.length + 1,
      rId,
      ...(state === undefined ? {} : { state }),
    });
  }
  return out;
}

/** 파트 맵에서 직접 패키지 상태를 만든다(ZIP 전개 없음) — 세션의 외과 경로가 쓴다. */
export function workbookPackageFromParts(
  parts: ReadonlyMap<string, Uint8Array>,
  options: { readonly mainPart?: string; readonly fileName?: string } = {},
): WorkbookPackage {
  const mainPart = options.mainPart ?? 'xl/workbook.xml';
  const workbookBytes = parts.get(mainPart);
  if (workbookBytes === undefined) {
    throw new PackageStructureError('no-workbook', `주 파트가 파트 맵에 없습니다: ${mainPart}`);
  }
  const entries: ZipEntry[] = [...parts.entries()].map(([name, data]) => ({ name, data }));
  const workbookXml = strFromU8(workbookBytes);
  const relsBytes = parts.get(relsPartOf(mainPart));
  const rels = readRelationships(relsBytes === undefined ? undefined : strFromU8(relsBytes));
  return {
    bytes: new Uint8Array(),
    fileName: options.fileName ?? 'workbook.xlsx',
    mainPart,
    entries,
    sheetParts: readSheetParts(workbookXml, rels),
    created: new Map(),
    patched: new Map(),
    removed: [],
    baseFingerprints: new Map(),
    warnings: [],
  };
}

/** 실제 `.xlsx`에서 패키지 상태를 만든다(원본 엔트리는 그대로 보관). */
export function openWorkbookPackage(
  bytes: Uint8Array,
  fileName = 'workbook.xlsx',
  options: { readonly limits?: import('./zip.js').ZipLimits; readonly structure?: boolean } = {},
): WorkbookPackage {
  if (options.structure !== false) {
    try {
      assertXlsx(bytes, fileName, options);
    } catch (cause) {
      throw new PackageStructureError(
        typeof cause === 'object' && cause !== null && 'code' in cause ? String(cause.code) : 'INVALID_PACKAGE',
        cause instanceof Error ? cause.message : String(cause),
      );
    }
  }
  const archive = readZip(bytes, options.limits);
  const main = findMainPart(archive).part ?? 'xl/workbook.xml';
  const workbookEntry = archive.entries.find((entry) => entry.name === main);
  if (workbookEntry === undefined) {
    throw new PackageStructureError('no-workbook', `주 파트가 없습니다: ${main}`);
  }
  const workbookXml = strFromU8(workbookEntry.data);
  const relsEntry = archive.entries.find((entry) => entry.name === relsPartOf(main));
  const rels = readRelationships(relsEntry === undefined ? undefined : strFromU8(relsEntry.data));
  const sheetParts = readSheetParts(workbookXml, rels);
  return {
    bytes,
    fileName,
    mainPart: main,
    entries: archive.entries,
    sheetParts,
    created: new Map(),
    patched: new Map(),
    removed: [],
    baseFingerprints: new Map(),
    warnings: [],
  };
}

/** 모델과 패키지의 시트 순서가 맞는지 확인한다(어긋난 채 저장하면 시트를 잃는다). */
export function assertSheetAlignment(pkg: WorkbookPackage, workbook: Workbook): void {
  if (pkg.sheetParts.length !== workbook.sheets.length) {
    throw new PackageStructureError(
      'sheet-count-mismatch',
      `패키지 시트 ${pkg.sheetParts.length}개 ≠ 모델 시트 ${workbook.sheets.length}개`,
    );
  }
  for (let index = 0; index < pkg.sheetParts.length; index += 1) {
    const ref = pkg.sheetParts[index];
    const sheet = workbook.sheets[index];
    if (ref !== undefined && sheet !== undefined && ref.name !== sheet.name) {
      throw new PackageStructureError(
        'sheet-name-mismatch',
        `${index + 1}번째 시트 이름이 다릅니다: 패키지 "${ref.name}" ≠ 모델 "${sheet.name}"`,
      );
    }
  }
}

/** 열 때 시트 내용 지문을 기록한다(이후 저장에서 "바뀐 시트만" 판정). */
export function withBaseFingerprints(pkg: WorkbookPackage, workbook: Workbook): WorkbookPackage {
  assertSheetAlignment(pkg, workbook);
  const base = new Map(pkg.baseFingerprints);
  for (let index = 0; index < pkg.sheetParts.length; index += 1) {
    const ref = pkg.sheetParts[index];
    const sheet = workbook.sheets[index];
    if (ref === undefined || sheet === undefined) continue;
    if (!base.has(ref.partName)) base.set(ref.partName, sheetFingerprint(sheet));
  }
  return { ...pkg, baseFingerprints: base };
}

function nextSheetPartName(pkg: WorkbookPackage): string {
  const used = new Set<string>([
    ...pkg.entries.map((entry) => entry.name),
    ...pkg.created.keys(),
  ]);
  let index = 1;
  while (used.has(`xl/worksheets/sheet${index}.xml`)) index += 1;
  return `xl/worksheets/sheet${index}.xml`;
}

function nextRelationshipId(pkg: WorkbookPackage): string {
  const relEntry = pkg.entries.find((entry) => entry.name === relsPartOf(pkg.mainPart));
  const rels = readRelationships(relEntry === undefined ? undefined : strFromU8(relEntry.data));
  let max = 0;
  for (const rel of rels) {
    const match = /^rId(\d+)$/.exec(rel.id);
    if (match?.[1] !== undefined) max = Math.max(max, Number(match[1]));
  }
  return `rId${max + 1}`;
}

function nextSheetId(pkg: WorkbookPackage): number {
  return pkg.sheetParts.reduce((max, ref) => Math.max(max, ref.sheetId), 0) + 1;
}

/** 시트 지문 JSON에서 `A1` → 서식 JSON 문자열 표를 만든다(서식 변경 판정용). */
function baseStyleMap(fingerprint: string | undefined): Map<string, string> {
  const out = new Map<string, string>();
  if (fingerprint === undefined) return out;
  try {
    const parsed = JSON.parse(fingerprint) as { rows?: unknown[][][] };
    const rows = parsed.rows ?? [];
    for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
      const row = rows[rowIndex] ?? [];
      for (let column = 0; column < row.length; column += 1) {
        const cell = row[column];
        const style = Array.isArray(cell) ? cell[2] : null;
        out.set(cellAddress(rowIndex, column), JSON.stringify(style ?? null));
      }
    }
  } catch {
    /* 지문이 깨졌으면 보존 판정을 하지 않는다 — 새 서식으로 계산한다. */
  }
  return out;
}

/** 모델 서식이 원본과 같은 셀 — 원본 `s` 속성을 그대로 다시 쓴다. */
function unchangedStyleCells(base: Map<string, string>, sheet: Sheet): Set<string> {
  const keep = new Set<string>();
  for (let rowIndex = 0; rowIndex < sheet.rows.length; rowIndex += 1) {
    const row = sheet.rows[rowIndex] ?? [];
    for (let column = 0; column < row.length; column += 1) {
      const cell = row[column];
      if (cell === undefined) continue;
      const address = cellAddress(rowIndex, column);
      const before = base.get(address);
      if (before === undefined) continue;
      if (before === JSON.stringify(cell.style ?? null)) keep.add(address);
    }
  }
  return keep;
}

function dataOf(pkg: WorkbookPackage, partName: string): Uint8Array | undefined {
  const patched = pkg.patched.get(partName);
  if (patched !== undefined) return patched;
  const created = pkg.created.get(partName);
  if (created !== undefined) return created;
  return pkg.entries.find((entry) => entry.name === partName)?.data;
}

/** 기존 파트를 같은 이름으로 교체한다(B301 — 표·차트 파트 직접 편집). */
export function replacePartInPackage(
  pkg: WorkbookPackage,
  partName: string,
  bytes: Uint8Array,
): WorkbookPackage {
  const patched = new Map(pkg.patched);
  patched.set(partName, bytes);
  return { ...pkg, patched };
}

/** 빈 시트를 실제 시트 파트로 추가한다. `index`가 있으면 그 위치에 삽입한다(D-6·L-1). */
export function addSheetToPackage(
  pkg: WorkbookPackage,
  name: string,
  index?: number,
): { pkg: WorkbookPackage; ref: SheetPartRef } {
  const partName = nextSheetPartName(pkg);
  const ref: SheetPartRef = {
    name,
    partName,
    sheetId: nextSheetId(pkg),
    rId: nextRelationshipId(pkg),
  };
  const created = new Map(pkg.created);
  created.set(partName, strToU8(emptyWorksheetXml()));
  const baseFingerprints = new Map(pkg.baseFingerprints);
  baseFingerprints.set(partName, sheetFingerprint({ name, rows: [] }));
  const sheetParts = [...pkg.sheetParts];
  if (index === undefined || index < 0 || index >= sheetParts.length) {
    sheetParts.push(ref);
  } else {
    sheetParts.splice(index, 0, ref);
  }
  return {
    pkg: {
      ...pkg,
      sheetParts,
      created,
      baseFingerprints,
    },
    ref,
  };
}

/** 시트를 복제한다 — 복제본은 원본 시트 파트 바이트를 그대로 복사한다. */
export function duplicateSheetInPackage(
  pkg: WorkbookPackage,
  sourceName: string,
  name: string,
): { pkg: WorkbookPackage; ref: SheetPartRef; warnings: readonly string[] } {
  const source = pkg.sheetParts.find((ref) => ref.name === sourceName);
  if (source === undefined) {
    throw new PackageStructureError('no-sheet', `복제할 시트가 없습니다: ${sourceName}`);
  }
  const sourceData = dataOf(pkg, source.partName);
  if (sourceData === undefined) {
    throw new PackageStructureError('no-part', `시트 파트가 없습니다: ${source.partName}`);
  }
  const partName = nextSheetPartName(pkg);
  const ref: SheetPartRef = { name, partName, sheetId: nextSheetId(pkg), rId: nextRelationshipId(pkg) };
  const created = new Map(pkg.created);
  created.set(partName, sourceData);

  const warnings: string[] = [];
  const sourceRels = relsPartOf(source.partName);
  const sourceRelsData = dataOf(pkg, sourceRels);
  if (sourceRelsData !== undefined) {
    // 시트 고유 관계(그림·표·차트)는 대상 파트를 복제하지 않고 **공유**한다.
    created.set(relsPartOf(partName), sourceRelsData);
    warnings.push(
      `복제본이 원본의 관계 파트(${sourceRels})를 공유합니다 — 그림·표·차트는 두 시트가 같은 파트를 가리킵니다.`,
    );
  }
  const baseFingerprints = new Map(pkg.baseFingerprints);
  const sourceBase = pkg.baseFingerprints.get(source.partName);
  if (sourceBase !== undefined) baseFingerprints.set(partName, sourceBase);
  return {
    pkg: { ...pkg, sheetParts: [...pkg.sheetParts, ref], created, baseFingerprints, warnings: [...pkg.warnings, ...warnings] },
    ref,
    warnings,
  };
}

/** 시트(와 그 관계 파트)를 패키지에서 제거한다. 마지막 시트는 지울 수 없다. */
export function deleteSheetFromPackage(pkg: WorkbookPackage, name: string): WorkbookPackage {
  if (pkg.sheetParts.length <= 1) {
    throw new PackageStructureError('last-sheet', '마지막 시트는 지울 수 없습니다.');
  }
  const target = pkg.sheetParts.find((ref) => ref.name === name);
  if (target === undefined) throw new PackageStructureError('no-sheet', `시트가 없습니다: ${name}`);
  const removed = new Set(pkg.removed);
  removed.add(target.partName);
  removed.add(relsPartOf(target.partName));
  const created = new Map(pkg.created);
  created.delete(target.partName);
  created.delete(relsPartOf(target.partName));
  const baseFingerprints = new Map(pkg.baseFingerprints);
  baseFingerprints.delete(target.partName);
  return {
    ...pkg,
    sheetParts: pkg.sheetParts.filter((ref) => ref !== target),
    created,
    removed: [...removed],
    baseFingerprints,
  };
}

/** 시트 이름 변경 — 파트는 그대로 두고 `workbook.xml`만 갱신한다. */
export function renameSheetInPackage(pkg: WorkbookPackage, from: string, to: string): WorkbookPackage {
  const target = pkg.sheetParts.find((ref) => ref.name === from);
  if (target === undefined) throw new PackageStructureError('no-sheet', `시트가 없습니다: ${from}`);
  if (pkg.sheetParts.some((ref) => ref.name === to && ref !== target)) {
    throw new PackageStructureError('duplicate-name', `이미 있는 시트 이름입니다: ${to}`);
  }
  return {
    ...pkg,
    sheetParts: pkg.sheetParts.map((ref) => (ref === target ? { ...ref, name: to } : ref)),
  };
}

/* ── XML 갱신 ──────────────────────────────────────────────────────── */

function replaceBlockOrInsert(xml: string, tag: string, block: string): string {
  const pattern = new RegExp(`<${tag}\\b(?:[^>]*/>|[^>]*>[\\s\\S]*?</${tag}>)`);
  if (pattern.test(xml)) return xml.replace(pattern, block);
  const rootClose = /<\/[A-Za-z:]+>\s*$/.exec(xml);
  if (rootClose === null) return `${xml}${block}`;
  const at = rootClose.index;
  return `${xml.slice(0, at)}${block}${xml.slice(at)}`;
}

function updateAppTitles(xml: string, names: readonly string[]): string {
  let next = xml;
  const titles = `<TitlesOfParts><vt:vector size="${names.length}" baseType="lpstr">${names
    .map((name) => `<vt:lpstr>${escapeXmlText(name)}</vt:lpstr>`)
    .join('')}</vt:vector></TitlesOfParts>`;
  next = replaceBlockOrInsert(next, 'TitlesOfParts', titles);
  const pairs = `<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>워크시트</vt:lpstr></vt:variant><vt:variant><vt:i4>${names.length}</vt:i4></vt:variant></vt:vector></HeadingPairs>`;
  next = replaceBlockOrInsert(next, 'HeadingPairs', pairs);
  return next;
}

function upsertOverride(xml: string, partName: string, contentType: string): string {
  const escaped = escapeXmlAttr(`/${partName}`);
  const pattern = new RegExp(`<Override\\b[^>]*PartName="/${partName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*/>`);
  const element = `<Override PartName="${escaped}" ContentType="${escapeXmlAttr(contentType)}"/>`;
  if (pattern.test(xml)) return xml.replace(pattern, element);
  const close = xml.lastIndexOf('</Types>');
  if (close < 0) return xml;
  return `${xml.slice(0, close)}${element}${xml.slice(close)}`;
}

function removeOverride(xml: string, partName: string): string {
  const pattern = new RegExp(`<Override\\b[^>]*PartName="/${partName.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}"[^>]*/>`);
  return xml.replace(pattern, '');
}

function updateWorkbookRels(
  xml: string | undefined,
  refs: readonly SheetPartRef[],
  options: { readonly keep: readonly RelationshipEntry[]; readonly addStyles: boolean; readonly dropCalcChain: boolean },
): string {
  const kept = options.keep.filter(
    (rel) =>
      !rel.type.endsWith('/worksheet') &&
      !(options.dropCalcChain && (rel.type === REL_TYPE_CALC_CHAIN || rel.target.endsWith('calcChain.xml'))),
  );
  const worksheetRels = refs.map(
    (ref) =>
      `<Relationship Id="${escapeXmlAttr(ref.rId)}" Type="${REL_TYPE_WORKSHEET}" Target="${escapeXmlAttr(relativeFromXl(ref.partName))}"/>`,
  );
  const stylesRel = options.addStyles
    ? [`<Relationship Id="rIdStyles" Type="${REL_TYPE_STYLES}" Target="styles.xml"/>`]
    : [];
  const body = [...kept.map((rel) => rel.raw), ...worksheetRels, ...stylesRel].join('');
  if (xml === undefined) {
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${REL_NS}">${body}</Relationships>`;
  }
  const open = /<Relationships\b[^>]*>/.exec(xml);
  if (open === null) return xml;
  const declaration = xml.slice(0, open.index);
  return `${declaration}${open[0]}${body}</Relationships>`;
}

function ensureFullCalcOnLoad(xml: string): string {
  if (/<calcPr\b[^>]*fullCalcOnLoad="1"/.test(xml)) return xml;
  const calcPr = /<calcPr\b[^>]*\/>/.exec(xml);
  if (calcPr !== null) {
    const tag = calcPr[0].includes('fullCalcOnLoad=')
      ? calcPr[0].replace(/fullCalcOnLoad="[^"]*"/, 'fullCalcOnLoad="1"')
      : calcPr[0].replace(/\s*\/>$/, ' fullCalcOnLoad="1"/>');
    return xml.replace(calcPr[0], tag);
  }
  const close = xml.lastIndexOf('</workbook>');
  if (close < 0) return xml;
  return `${xml.slice(0, close)}<calcPr calcId="202612" fullCalcOnLoad="1"/>${xml.slice(close)}`;
}

/* ── 내보내기 ──────────────────────────────────────────────────────── */

export interface PackageExportOptions {
  readonly fileName?: string;
  /** 저장 후 재개방 검증(기본 true). */
  readonly verify?: boolean;
  readonly timestamp?: Date;
}

export interface PackageExportReport {
  readonly fileName: string;
  readonly bytes: Uint8Array;
  readonly byteLength: number;
  readonly durationMs: number;
  readonly probe: FormatProbe;
  readonly verified: boolean;
  readonly diffs: readonly WorkbookDiff[];
  readonly summary: WorkbookSummary;
  readonly partNames: readonly string[];
  readonly rewrittenParts: readonly string[];
  readonly createdParts: readonly string[];
  readonly removedParts: readonly string[];
  readonly preservedSheetParts: readonly string[];
  readonly stylesPatched: boolean;
  readonly styleAddedXfs: number;
  /** B302·B303 — 다시 쓴 시트에서 원본 그대로 남긴 기능(조건부 서식·유효성·개체·확장). */
  readonly preservedFeatures: readonly (SheetFeatureCount & { readonly partName: string })[];
  readonly patchedParts: readonly string[];
  readonly warnings: readonly string[];
  readonly verification: {
    readonly reopenedSheets: number;
    readonly preservedBytesChecked: number;
    readonly preservedFeaturesChecked: number;
    readonly preservedRelationshipTargets: number;
  };
}

/** 시트 XML에서 `r:id`가 가리키는 관계 대상을 해석해 실제 파트 존재를 확인한다. */
function checkFeatureRelationships(
  entries: ReadonlyMap<string, Uint8Array>,
  partName: string,
  sheetXml: string,
): { readonly checked: number; readonly missing: readonly string[] } {
  const featureIds = new Set<string>();
  for (const feature of [
    'drawing',
    'legacyDrawing',
    'legacyDrawingHF',
    'picture',
    'oleObject',
    'oleObjects',
    'control',
    'controls',
    'tablePart',
    'tableParts',
  ]) {
    const pattern = new RegExp(`<${feature}\\b[^>]*>`, 'g');
    for (const match of sheetXml.matchAll(pattern)) {
      for (const id of match[0].matchAll(/r:id="([^"]+)"/g)) featureIds.add(id[1] as string);
    }
  }
  if (featureIds.size === 0) return { checked: 0, missing: [] };
  const relsName = relsPartOf(partName);
  const relsBytes = entries.get(relsName);
  const rels = readRelationships(relsBytes === undefined ? undefined : strFromU8(relsBytes));
  const missing: string[] = [];
  let checked = 0;
  for (const id of featureIds) {
    const rel = rels.find((candidate) => candidate.id === id);
    if (rel === undefined) {
      missing.push(`${id} 관계를 ${relsName}에서 찾을 수 없음`);
      continue;
    }
    const target = resolveTarget(dirOf(partName), rel.target);
    checked += 1;
    if (!entries.has(target)) missing.push(`${id} → ${target} 파트 없음`);
  }
  return { checked, missing };
}

function arraysEqual(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let index = 0; index < a.length; index += 1) if (a[index] !== b[index]) return false;
  return true;
}

/**
 * 패키지 + 모델 → 갱신된 파트 집합(외과 경로 핵심).
 *
 * 내용이 바뀐 시트만 다시 쓰고, 나머지 시트·표·테마 파트는 원본 바이트를 그대로 둔다.
 * ZIP 압축과 재개방 자기검증은 하지 않는다 — 세션(`XlsxDocument`)이 커널 실행 안에서 이 결과를
 * `OoxmlPackage.parts`에 반영하고, 파일 저장(`exportWorkbookPackage`)만 여기에 ZIP을 씌운다.
 */
export interface WorkbookPackagePartsResult {
  readonly entries: Map<string, Uint8Array>;
  readonly order: readonly string[];
  readonly warnings: string[];
  readonly rewrittenParts: readonly string[];
  readonly preservedSheetParts: readonly string[];
  readonly expectedSheets: readonly Sheet[];
  readonly preservedFeatures: readonly (SheetFeatureCount & { readonly partName: string })[];
  readonly structureChanged: boolean;
  readonly formulaSheetsRewritten: boolean;
  readonly stylesPatched: boolean;
  readonly styleAddedXfs: number;
  readonly calcChainRemoved: boolean;
  readonly definedNamesRemoved: number;
  readonly definedNamesRemapped: number;
  readonly workbookViewAdjusted: number;
  readonly createdParts: readonly string[];
  readonly removedParts: readonly string[];
  readonly patchedParts: readonly string[];
}

export interface WorkbookPackageBuildOptions {
  /** 행·열 삽입/삭제가 일어난 시트 파트 → 이동 정보와 보존 블록 변환기. */
  readonly sheetShifts?: ReadonlyMap<
    string,
    {
      readonly shift: StructureShiftSpec;
      readonly transformBlock?: (blockIndex: number, localName: string, xml: string) => string | null;
      readonly transformedLocalNames?: ReadonlySet<string>;
    }
  >;
}

export function buildWorkbookPackageParts(
  pkg: WorkbookPackage,
  workbook: Workbook,
  options: WorkbookPackageBuildOptions = {},
): WorkbookPackagePartsResult {
  assertSheetAlignment(pkg, workbook);
  const warnings: string[] = [...pkg.warnings];

  const entries = new Map<string, Uint8Array>();
  for (const entry of pkg.entries) entries.set(entry.name, entry.data);
  for (const [name, data] of pkg.created) if (!entries.has(name)) entries.set(name, data);
  for (const [name, data] of pkg.patched) entries.set(name, data);
  for (const name of pkg.removed) entries.delete(name);

  const stylesBefore = entries.get('xl/styles.xml');
  const patcher = StylesPatcher.from(stylesBefore === undefined ? undefined : strFromU8(stylesBefore));
  const rewrittenParts: string[] = [];
  const preservedSheetParts: string[] = [];
  const preservedFeatures: Array<SheetFeatureCount & { partName: string }> = [];
  const expectedSheets: Sheet[] = [];
  let formulaSheetsRewritten = false;
  // 수식 캐시는 저장 시점에 부분집합 계산기로 채운다 — 계산할 수 없는 수식은 기존 캐시를 유지한다.
  const recalculated = recalculateWorkbook(workbook);

  for (let index = 0; index < workbook.sheets.length; index += 1) {
    const sheet = workbook.sheets[index];
    const ref = pkg.sheetParts[index];
    if (sheet === undefined || ref === undefined) continue;
    const base = pkg.baseFingerprints.get(ref.partName);
    const current = sheetFingerprint(sheet);
    const existing = entries.get(ref.partName);
    const needsRender = base !== current || existing === undefined;
    if (!needsRender) {
      if (!pkg.created.has(ref.partName)) preservedSheetParts.push(ref.partName);
      expectedSheets.push(sheet);
      continue;
    }
    const effective = recalculated.sheets[index] ?? sheet;
    const renderDeps = {
      styleIndex: (style: Parameters<StylesPatcher['styleIndex']>[0], sourceXfIndex?: number, baseStyleJson?: string) =>
        patcher.styleIndex(style, sourceXfIndex, baseStyleJson),
    };
    const originalXml = existing === undefined ? undefined : strFromU8(existing);
    let xml: string;
    if (originalXml === undefined) {
      xml = renderWorksheet(effective, renderDeps);
    } else {
      const baseStyles = baseStyleMap(base);
      const shift = options.sheetShifts?.get(ref.partName);
      const patchedXml = patchWorksheetXml(originalXml, effective, renderDeps, {
        ...(shift !== undefined
          ? {
              shift: shift.shift,
              ...(shift.transformBlock === undefined ? {} : { transformBlock: shift.transformBlock }),
              ...(shift.transformedLocalNames === undefined ? {} : { transformedLocalNames: shift.transformedLocalNames }),
            }
          : { keepOriginalStyle: unchangedStyleCells(baseStyles, effective), baseStyleJsons: baseStyles }),
      });
      if (patchedXml === null) {
        warnings.push(`${ref.partName}: 원본 시트 XML을 해석하지 못해 통째로 다시 썼습니다 — 조건부 서식·개체가 사라질 수 있습니다.`);
        xml = renderWorksheet(effective, renderDeps);
      } else {
        xml = patchedXml.xml;
        for (const warning of patchedXml.warnings) warnings.push(`${ref.partName}: ${warning}`);
        for (const entry of patchedXml.preserved) preservedFeatures.push({ partName: ref.partName, ...entry });
      }
    }
    entries.set(ref.partName, strToU8(xml));
    rewrittenParts.push(ref.partName);
    expectedSheets.push(effective);
    if (effective.rows.some((row) => row.some((cell) => isFormula(cell.value)))) formulaSheetsRewritten = true;
  }

  if (patcher.changed) {
    entries.set('xl/styles.xml', strToU8(patcher.toXml()));
  }

  const originalXmlEntry = pkg.entries.find((entry) => entry.name === pkg.mainPart);
  const workbookXml = originalXmlEntry === undefined ? '' : strFromU8(originalXmlEntry.data);
  const originalRelEntry = pkg.entries.find((entry) => entry.name === relsPartOf(pkg.mainPart));
  const originalRefs = readSheetParts(
    workbookXml,
    readRelationships(originalRelEntry === undefined ? undefined : strFromU8(originalRelEntry.data)),
  );
  const structureChanged =
    pkg.sheetParts.length !== originalRefs.length ||
    pkg.sheetParts.some((ref, index) => {
      const before = originalRefs[index];
      return (
        before === undefined ||
        before.name !== ref.name ||
        before.partName !== ref.partName ||
        before.rId !== ref.rId ||
        before.sheetId !== ref.sheetId ||
        (before.state ?? '') !== (ref.state ?? '')
      );
    });

  let definedNamesRemoved = 0;
  let definedNamesRemapped = 0;
  let workbookViewAdjusted = 0;
  if (structureChanged) {
    // D-6 / L-1 — `<sheets>` 밖의 인덱스 기반 참조(definedNames@localSheetId·workbookView@activeTab)를
    // 시트 순서 변경에 맞춰 교정한다. 매핑이 항등이면(이름 변경) 원본을 건드리지 않는다.
    const fixed = applyWorkbookStructureFixes(workbookXml, originalRefs, pkg.sheetParts);
    definedNamesRemoved = fixed.removedDefinedNames;
    definedNamesRemapped = fixed.remappedDefinedNames;
    workbookViewAdjusted = fixed.adjustedViewAttributes;
    const sheetsBlock = renderSheetsBlock(
      pkg.sheetParts.map((ref) => ({
        name: ref.name,
        sheetId: ref.sheetId,
        rId: ref.rId,
        ...(ref.state === undefined ? {} : { state: ref.state }),
      })),
    );
    const replaced = fixed.xml.replace(/<sheets\b[^>]*>[\s\S]*?<\/sheets>/, sheetsBlock);
    entries.set(pkg.mainPart, strToU8(replaced));
    if (replaced === fixed.xml) {
      warnings.push('workbook.xml에서 <sheets> 블록을 찾지 못해 시트 구조를 갱신하지 못했습니다.');
    }
  }

  // 스타일 파트가 새로 생겼으면 ContentTypes·관계도 맞춘다.
  const relBytes = entries.get(relsPartOf(pkg.mainPart));
  const hadStylesRel = readRelationships(relBytes === undefined ? undefined : strFromU8(relBytes)).some(
    (rel) => rel.type === REL_TYPE_STYLES || rel.target.endsWith('styles.xml'),
  );
  const stylesPartExists = entries.has('xl/styles.xml');

  const relEntryName = relsPartOf(pkg.mainPart);
  const relEntry = entries.get(relEntryName);
  const keptRels = readRelationships(relEntry === undefined ? undefined : strFromU8(relEntry));
  // 수식 시트를 다시 쓰거나 시트 구조가 바뀌면 calcChain은 무효다 — 제거하고 열 때 재계산을 보장한다.
  const dropCalcChain = (formulaSheetsRewritten || structureChanged) && entries.has(CALC_CHAIN_PART);
  if (dropCalcChain) {
    entries.delete(CALC_CHAIN_PART);
    warnings.push('수식이 있는 시트를 다시 썼거나 시트 구조가 바뀌어 calcChain.xml을 제거했습니다 — Excel이 열 때 다시 만듭니다.');
  }
  const existingWorksheetRels = keptRels.filter((rel) => rel.type.endsWith('/worksheet'));
  const relsChanged =
    dropCalcChain ||
    (stylesPartExists && !hadStylesRel) ||
    pkg.created.size > 0 ||
    pkg.removed.length > 0 ||
    existingWorksheetRels.length !== pkg.sheetParts.length ||
    pkg.sheetParts.some((ref) => {
      const current = existingWorksheetRels.find((rel) => rel.id === ref.rId);
      return current === undefined || resolveTarget('xl/', current.target) !== ref.partName;
    });
  if (relsChanged) {
    const nextRels = updateWorkbookRels(relEntry === undefined ? undefined : strFromU8(relEntry), pkg.sheetParts, {
      keep: keptRels,
      addStyles: stylesPartExists && !hadStylesRel,
      dropCalcChain,
    });
    entries.set(relEntryName, strToU8(nextRels));
  }

  const contentTypesEntry = entries.get('[Content_Types].xml');
  if (contentTypesEntry !== undefined) {
    let types = strFromU8(contentTypesEntry);
    for (const [name] of pkg.created) {
      if (name.endsWith('.rels')) continue;
      const contentType = name.startsWith('xl/worksheets/') ? WORKSHEET_CONTENT_TYPE : name === 'xl/styles.xml' ? STYLES_CONTENT_TYPE : undefined;
      if (contentType !== undefined) types = upsertOverride(types, name, contentType);
    }
    for (const name of pkg.removed) {
      if (name.endsWith('.rels')) continue;
      types = removeOverride(types, name);
    }
    if (dropCalcChain) types = removeOverride(types, CALC_CHAIN_PART);
    if (stylesPartExists && !hadStylesRel) types = upsertOverride(types, 'xl/styles.xml', STYLES_CONTENT_TYPE);
    entries.set('[Content_Types].xml', strToU8(types));
  }

  // docProps/app.xml의 시트 제목 목록(있으면).
  const appEntry = entries.get('docProps/app.xml');
  if (appEntry !== undefined && structureChanged) {
    entries.set('docProps/app.xml', strToU8(updateAppTitles(strFromU8(appEntry), pkg.sheetParts.map((ref) => ref.name))));
  }

  if (formulaSheetsRewritten || structureChanged) {
    const current = entries.get(pkg.mainPart);
    if (current !== undefined) entries.set(pkg.mainPart, strToU8(ensureFullCalcOnLoad(strFromU8(current))));
  }

  const originalNames = new Set(pkg.entries.map((entry) => entry.name));
  const order: string[] = pkg.entries.map((entry) => entry.name).filter((name) => entries.has(name));
  for (const name of pkg.created.keys()) if (!originalNames.has(name) && entries.has(name)) order.push(name);
  for (const name of entries.keys()) if (!order.includes(name)) order.push(name);

  return {
    entries,
    order,
    warnings,
    rewrittenParts,
    preservedSheetParts,
    expectedSheets,
    preservedFeatures,
    structureChanged,
    formulaSheetsRewritten,
    stylesPatched: patcher.changed,
    styleAddedXfs: patcher.addedXfCount,
    calcChainRemoved: dropCalcChain,
    definedNamesRemoved,
    definedNamesRemapped,
    workbookViewAdjusted,
    createdParts: [...pkg.created.keys()],
    removedParts: [...pkg.removed],
    patchedParts: [...pkg.patched.keys()],
  };
}

/**
 * 패키지 + 모델 → `.xlsx` 바이트. 내용이 바뀐 시트만 다시 쓰고,
 * 나머지 시트 파트는 원본 ZIP 엔트리 바이트를 그대로 쓴다.
 */
export async function exportWorkbookPackage(
  pkg: WorkbookPackage,
  workbook: Workbook,
  options: PackageExportOptions = {},
): Promise<PackageExportReport> {
  const startedAt = Date.now();
  const fileName = options.fileName ?? pkg.fileName;
  const built = buildWorkbookPackageParts(pkg, workbook);
  const {
    entries,
    order,
    warnings,
    rewrittenParts,
    preservedSheetParts,
    preservedFeatures,
    expectedSheets,
  } = built;

  const zipEntries: ZipEntry[] = order.map((name) => {
    const data = entries.get(name);
    if (data === undefined) throw new PackageStructureError('missing-part', `파트 바이트가 없습니다: ${name}`);
    return { name, data };
  });
  const timestamp =
    options.timestamp ??
    (workbook.meta.createdAt !== undefined && !Number.isNaN(new Date(workbook.meta.createdAt).getTime())
      ? new Date(workbook.meta.createdAt)
      : new Date('2026-01-01T00:00:00.000Z'));
  const bytes = writeZip(zipEntries, { level: 6, mtime: timestamp });

  const probe = probeFormat(bytes, fileName);
  if (probe.format !== 'xlsx') {
    warnings.push(`형식 검증에서 xlsx가 아닌 ${probe.format}로 판정됐습니다: ${probe.reason}`);
  }

  let diffs: readonly WorkbookDiff[] = [];
  let reopenedSheets = 0;
  let preservedBytesChecked = 0;
  let preservedFeaturesChecked = 0;
  let preservedRelationshipTargets = 0;
  if (options.verify !== false) {
    const parsed = await readXlsxBrowser(bytes);
    reopenedSheets = parsed.sheets.length;
    diffs = diffWorkbooks({ meta: workbook.meta, sheets: [...expectedSheets] }, parsed, { compareFormulaResults: true });
    if (diffs.length > 0) warnings.push(`재개방 검증에서 ${diffs.length}건 차이가 있습니다.`);
    // 보존했다고 보고한 시트 파트가 실제로 바이트 동일인지 확인한다.
    const reopenedEntries = new Map(readZip(bytes).entries.map((entry) => [entry.name, entry.data]));
    for (const partName of preservedSheetParts) {
      const before = entries.get(partName);
      const after = reopenedEntries.get(partName);
      if (before !== undefined && after !== undefined) {
        preservedBytesChecked += 1;
        if (!arraysEqual(before, after)) {
          diffs = [
            ...diffs,
            { path: `${partName}#bytes`, expected: `${before.byteLength} bytes`, actual: `${after.byteLength} bytes` },
          ];
        }
      }
    }

    // B302·B303 — 다시 쓴 시트에서 보존했다고 보고한 기능이 실제 출력에도 있는지 확인한다.
    const reopenedXml = new Map<string, string>();
    for (const entry of preservedFeatures) {
      if (!reopenedXml.has(entry.partName)) {
        const data = reopenedEntries.get(entry.partName);
        if (data !== undefined) reopenedXml.set(entry.partName, strFromU8(data));
      }
      const xml = reopenedXml.get(entry.partName);
      if (xml === undefined) {
        diffs = [...diffs, { path: `${entry.partName}#missing`, expected: entry.feature, actual: '파트 없음' }];
        continue;
      }
      const count = (xml.match(new RegExp(`<${entry.feature}\\b`, 'g')) ?? []).length;
      preservedFeaturesChecked += 1;
      if (count < entry.count) {
        diffs = [
          ...diffs,
          { path: `${entry.partName}#${entry.feature}`, expected: `${entry.count}개`, actual: `${count}개` },
        ];
      }
    }
    for (const partName of new Set(rewrittenParts)) {
      const xml = reopenedXml.get(partName) ?? (entries.get(partName) === undefined ? '' : strFromU8(entries.get(partName) as Uint8Array));
      const check = checkFeatureRelationships(entries, partName, xml);
      preservedRelationshipTargets += check.checked;
      for (const message of check.missing) {
        diffs = [...diffs, { path: `${partName}#relationship`, expected: '관계 대상 존재', actual: message }];
      }
    }
  }

  const verified = options.verify !== false && diffs.length === 0 && probe.format === 'xlsx';
  return {
    fileName,
    bytes,
    byteLength: bytes.byteLength,
    durationMs: Date.now() - startedAt,
    probe,
    verified,
    diffs,
    summary: workbookSummary(workbook),
    partNames: order,
    rewrittenParts,
    createdParts: built.createdParts,
    removedParts: built.removedParts,
    preservedSheetParts,
    stylesPatched: built.stylesPatched,
    styleAddedXfs: built.styleAddedXfs,
    preservedFeatures,
    patchedParts: built.patchedParts,
    warnings,
    verification: { reopenedSheets, preservedBytesChecked, preservedFeaturesChecked, preservedRelationshipTargets },
  };
}

/** 패키지에서 차트·그림·표·피벗·메모 파트를 분류한다(탐색기 "보존 파트" 노드용). */
export interface PreservedPartGroup {
  readonly kind: 'chart' | 'image' | 'table' | 'pivot' | 'comment' | 'customXml' | 'macro' | 'other';
  readonly partNames: readonly string[];
}

export function classifyPreservedParts(pkg: WorkbookPackage): PreservedPartGroup[] {
  const names = [
    ...pkg.entries.map((entry) => entry.name),
    ...pkg.created.keys(),
  ].filter((name) => !pkg.removed.includes(name));
  const groups: Record<Exclude<PreservedPartGroup['kind'], 'other'>, string[]> = {
    chart: [],
    image: [],
    table: [],
    pivot: [],
    comment: [],
    customXml: [],
    macro: [],
  };
  for (const name of names) {
    if (name.startsWith('xl/charts/')) groups.chart.push(name);
    else if (name.startsWith('xl/media/')) groups.image.push(name);
    else if (name.startsWith('xl/tables/')) groups.table.push(name);
    else if (name.startsWith('xl/pivot')) groups.pivot.push(name);
    else if (/^xl\/(threadedC|c)omments/.test(name)) groups.comment.push(name);
    else if (name.startsWith('customXml/')) groups.customXml.push(name);
    else if (name.endsWith('vbaProject.bin')) groups.macro.push(name);
  }
  return (Object.keys(groups) as Array<Exclude<PreservedPartGroup['kind'], 'other'>>)
    .filter((kind) => groups[kind].length > 0)
    .map((kind) => ({ kind, partNames: groups[kind] }));
}

export { renderWorksheet };
