/**
 * DOCX 구조 편집 — `w:body` 문단 · 표 · `w:sectPr`의 외과적 XML 쓰기.
 *
 * 문단 인덱스는 **본문(body) 직계 `w:p`만** 센다(표 셀 안 문단은 `table/row/col` 주소를 쓴다).
 * 요소 범위만 바꾸므로 스타일·번호매기기·이미지·머리글 파트는 손대지 않는다.
 */

import { applyTextEdits, escapeXmlText, scanDocxRuns } from './xml.js';
import {
  directChildren,
  findElement,
  removeElement,
  replaceElementInner,
  rewriteTagAttributes,
  withAttributes,
  type ElementRange,
} from './element.js';

export interface ParagraphRecord {
  /** 본문 문단 인덱스(0부터). */
  index: number;
  range: ElementRange;
  text: string;
  style: string | null;
  /** 이 문단이 섹션 나누기(`w:sectPr` in `w:pPr`)를 품고 있는가. */
  hasSectionBreak: boolean;
  /** 텍스트 외 객체(그림·하이퍼링크·필드)가 있는가 — 통째 교체 시 유실 위험. */
  hasRichContent: boolean;
}

export interface SectionRecord {
  /** 1부터. 문서 순서(섹션 나누기 → 마지막 본문 sectPr). */
  index: number;
  range: ElementRange;
  pageSize: { width: number; height: number; orientation: string | null } | null;
  margins: Record<string, number> | null;
  headerReferences: Array<{ type: string; relId: string }>;
  footerReferences: Array<{ type: string; relId: string }>;
}

export interface TableRecord {
  index: number;
  range: ElementRange;
  rows: number;
}

export function bodyRange(documentXml: string): ElementRange | null {
  return findElement(documentXml, 'w:body');
}

function textOfElement(xml: string, range: ElementRange): string {
  let text = '';
  for (const match of xml.slice(range.start, range.end).matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)) {
    text += decodeInline(match[1] ?? '');
  }
  return text;
}

function decodeInline(value: string): string {
  return value
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec: string) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&amp;/g, '&');
}

/** 본문 직계 문단들. */
export function listParagraphs(documentXml: string): ParagraphRecord[] {
  const body = bodyRange(documentXml);
  if (!body) return [];
  const out: ParagraphRecord[] = [];
  for (const child of directChildren(documentXml, body, new Set(['w:p']))) {
    out.push(toParagraph(documentXml, child, out.length));
  }
  return out;
}

function toParagraph(xml: string, range: ElementRange, index: number): ParagraphRecord {
  const raw = xml.slice(range.start, range.end);
  return {
    index,
    range,
    text: textOfElement(xml, range),
    style: /<w:pStyle\b[^>]*w:val="([^"]+)"/.exec(raw)?.[1] ?? null,
    hasSectionBreak: /<w:sectPr\b/.test(raw),
    // 각주·미주·주석 참조와 기호도 "통째 교체하면 사라지는 객체"다. 참조를 모르는 상태에서
    // 문단을 다시 쓰면 각주 연결이 끊기므로 필드·그림과 같은 위험으로 분류한다(A406/A402).
    hasRichContent: /<w:drawing\b|<w:hyperlink\b|<w:fldChar\b|<w:fldSimple\b|<w:instrText\b|<w:sdt\b|<w:object\b|<w:bookmarkStart\b|<w:footnoteReference\b|<w:endnoteReference\b|<w:commentReference\b|<w:sym\b/.test(raw),
  };
}

export function findParagraph(documentXml: string, index: number): ParagraphRecord | null {
  return listParagraphs(documentXml).find((paragraph) => paragraph.index === index) ?? null;
}

/** 본문 직계 표들(중첩 표는 세지 않는다). */
export function listTables(documentXml: string): TableRecord[] {
  const body = bodyRange(documentXml);
  if (!body) return [];
  const out: TableRecord[] = [];
  for (const child of directChildren(documentXml, body, new Set(['w:tbl']))) {
    out.push({ index: out.length, range: child, rows: directChildren(documentXml, child, new Set(['w:tr'])).length });
  }
  return out;
}

export function docxTableRowRanges(documentXml: string, table: TableRecord): ElementRange[] {
  return directChildren(documentXml, table.range, new Set(['w:tr']));
}

const STYLE_ID = /^[A-Za-z_][\w.-]*$/;

/** 문단 XML 하나. 스타일 id는 안전한 이름만 받는다. */
export function buildParagraphXml(text: string, style?: string | null): string {
  if (style !== undefined && style !== null && !STYLE_ID.test(style)) {
    throw new Error(`문단 스타일 id가 올바르지 않다: ${style}`);
  }
  const pPr = style ? `<w:pPr><w:pStyle w:val="${escapeXmlAttrValue(style)}"/></w:pPr>` : '';
  const run = text.length === 0 ? '' : `<w:r><w:t xml:space="preserve">${escapeXmlText(text)}</w:t></w:r>`;
  return `<w:p>${pPr}${run}</w:p>`;
}

/** 문단을 본문에 넣는다. `index`가 없으면 마지막 문단 뒤(본문 `w:sectPr` 앞). */
export function insertParagraph(documentXml: string, text: string, options: { index?: number | null; style?: string | null } = {}): string {
  const snippet = buildParagraphXml(text, options.style);
  const paragraphs = listParagraphs(documentXml);
  const body = bodyRange(documentXml);
  if (!body) return documentXml;
  if (options.index !== undefined && options.index !== null) {
    const target = paragraphs[options.index];
    if (!target) return documentXml;
    return documentXml.slice(0, target.range.start) + snippet + documentXml.slice(target.range.start);
  }
  const last = paragraphs[paragraphs.length - 1];
  const bodySectPr = directChildren(documentXml, body, new Set(['w:sectPr']))[0];
  if (bodySectPr) return documentXml.slice(0, bodySectPr.start) + snippet + documentXml.slice(bodySectPr.start);
  if (last) return documentXml.slice(0, last.range.end) + snippet + documentXml.slice(last.range.end);
  return documentXml.slice(0, body.innerEnd) + snippet + documentXml.slice(body.innerEnd);
}

/** 문단을 지운다. 섹션 나누기·마지막 문단은 거부한다(호출자가 오류로 바꾼다). */
export function removeParagraph(documentXml: string, index: number): { xml: string; removed: boolean } {
  const paragraphs = listParagraphs(documentXml);
  const target = paragraphs[index];
  if (!target || paragraphs.length <= 1) return { xml: documentXml, removed: false };
  if (target.hasSectionBreak) return { xml: documentXml, removed: false };
  if (target.hasRichContent) return { xml: documentXml, removed: false };
  return { xml: removeElement(documentXml, target.range), removed: true };
}

/**
 * 문단 전체 텍스트를 바꾼다. 첫 런의 `w:rPr`(굵기·색·글꼴)을 유지하고 나머지 런은 지운다.
 * 그림·하이퍼링크·필드가 있는 문단은 호출자가 거부해야 한다(`hasRichContent`).
 */
export function setParagraphText(documentXml: string, paragraph: ParagraphRecord, text: string): string {
  const pPr = directChildren(documentXml, paragraph.range, new Set(['w:pPr']))[0];
  const firstRun = directChildren(documentXml, paragraph.range, new Set(['w:r']))[0];
  const rPr = firstRun ? directChildren(documentXml, firstRun, new Set(['w:rPr']))[0] : null;
  const rPrXml = rPr ? documentXml.slice(rPr.start, rPr.end) : '';
  const runXml =
    text.length === 0
      ? `<w:r>${rPrXml}</w:r>`
      : `<w:r>${rPrXml}<w:t xml:space="preserve">${escapeXmlText(text)}</w:t></w:r>`;
  const inner = `${pPr ? documentXml.slice(pPr.start, pPr.end) : ''}${runXml}`;
  return replaceElementInner(documentXml, paragraph.range, inner);
}

/** 표 셀의 첫 문단 텍스트를 바꾼다(셀 서식·다른 문단 보존). */
export function docxSetTableCellText(documentXml: string, tableIndex: number, row: number, col: number, text: string): { xml: string; changed: boolean } {
  const table = listTables(documentXml)[tableIndex];
  if (!table) return { xml: documentXml, changed: false };
  const rows = docxTableRowRanges(documentXml, table);
  const targetRow = rows[row];
  if (!targetRow) return { xml: documentXml, changed: false };
  const cells = directChildren(documentXml, targetRow, new Set(['w:tc']));
  const cell = cells[col];
  if (!cell) return { xml: documentXml, changed: false };
  const runs = scanDocxRuns(documentXml.slice(cell.start, cell.end), 'cell');
  if (runs.length === 0) {
    const paragraph = directChildren(documentXml, cell, new Set(['w:p']))[0];
    const snippet = `<w:p><w:r><w:t xml:space="preserve">${escapeXmlText(text)}</w:t></w:r></w:p>`;
    if (!paragraph) {
      return { xml: documentXml.slice(0, cell.innerEnd) + snippet + documentXml.slice(cell.innerEnd), changed: true };
    }
    return {
      xml: documentXml.slice(0, paragraph.start) + snippet + documentXml.slice(paragraph.end),
      changed: true,
    };
  }
  const edits = runs.map((run, index) => ({ run, text: index === 0 ? text : '' }));
  const applied = applyTextEdits(documentXml.slice(cell.start, cell.end), edits);
  const next = documentXml.slice(0, cell.start) + applied.xml + documentXml.slice(cell.end);
  return { xml: next, changed: next !== documentXml };
}

/** 표에 행을 넣는다. 템플릿 행 구조를 복제하고 텍스트만 비운다. */
export function docxInsertTableRow(documentXml: string, tableIndex: number, options: { at?: number; templateRow?: number } = {}): { xml: string; rows: number } {
  const table = listTables(documentXml)[tableIndex];
  if (!table) return { xml: documentXml, rows: 0 };
  const rows = docxTableRowRanges(documentXml, table);
  if (rows.length === 0) return { xml: documentXml, rows: 0 };
  const templateIndex = Math.min(Math.max(options.templateRow ?? rows.length - 1, 0), rows.length - 1);
  const template = rows[templateIndex]!;
  const clone = documentXml
    .slice(template.start, template.end)
    .replace(/<w:t\b[^>]*>[^<]*<\/w:t>/g, '<w:t xml:space="preserve"></w:t>')
    .replace(/<w:tblHeader\s*\/>/g, '')
    .replace(/<w:cantSplit\s*\/>/g, '');
  const insertAfter = Math.min(Math.max(options.at ?? rows.length - 1, 0), rows.length - 1);
  const anchor = rows[insertAfter]!;
  return { xml: documentXml.slice(0, anchor.end) + clone + documentXml.slice(anchor.end), rows: rows.length + 1 };
}

export function docxDeleteTableRow(documentXml: string, tableIndex: number, row: number): { xml: string; rows: number } {
  const table = listTables(documentXml)[tableIndex];
  if (!table) return { xml: documentXml, rows: 0 };
  const rows = docxTableRowRanges(documentXml, table);
  if (rows.length <= 1 || row < 0 || row >= rows.length) return { xml: documentXml, rows: rows.length };
  return { xml: removeElement(documentXml, rows[row]!), rows: rows.length - 1 };
}

/* ------------------------------------------------------------------------- */
/* 섹션                                                                       */
/* ------------------------------------------------------------------------- */

export function listSections(documentXml: string): SectionRecord[] {
  const ranges: ElementRange[] = [];
  for (let occurrence = 0; ; occurrence += 1) {
    const found = findElement(documentXml, 'w:sectPr', 0, occurrence);
    if (!found) break;
    ranges.push(found);
  }
  return ranges.map((range, index) => {
    const raw = documentXml.slice(range.start, range.end);
    const pgSz = /<w:pgSz\b([^>]*)\/?>/.exec(raw)?.[1];
    const pgMar = /<w:pgMar\b([^>]*)\/?>/.exec(raw)?.[1];
    const attr = (source: string | undefined, name: string): number | null => {
      if (!source) return null;
      const value = new RegExp(`w:${name}="(-?\\d+)"`).exec(source)?.[1];
      return value === undefined ? null : Number(value);
    };
    return {
      index: index + 1,
      range,
      pageSize: pgSz
        ? { width: attr(pgSz, 'w') ?? 0, height: attr(pgSz, 'h') ?? 0, orientation: /w:orient="([^"]+)"/.exec(pgSz)?.[1] ?? null }
        : null,
      margins: pgMar
        ? {
            top: attr(pgMar, 'top') ?? 0,
            right: attr(pgMar, 'right') ?? 0,
            bottom: attr(pgMar, 'bottom') ?? 0,
            left: attr(pgMar, 'left') ?? 0,
            header: attr(pgMar, 'header') ?? 0,
            footer: attr(pgMar, 'footer') ?? 0,
            gutter: attr(pgMar, 'gutter') ?? 0,
          }
        : null,
      headerReferences: [...raw.matchAll(/<w:headerReference\b[^>]*>/g)].map((match) => ({
        type: /w:type="([^"]+)"/.exec(match[0])?.[1] ?? 'default',
        relId: /r:id="([^"]+)"/.exec(match[0])?.[1] ?? '',
      })),
      footerReferences: [...raw.matchAll(/<w:footerReference\b[^>]*>/g)].map((match) => ({
        type: /w:type="([^"]+)"/.exec(match[0])?.[1] ?? 'default',
        relId: /r:id="([^"]+)"/.exec(match[0])?.[1] ?? '',
      })),
    };
  });
}

export interface PageLayoutUpdate {
  width?: number;
  height?: number;
  orientation?: 'portrait' | 'landscape';
  margins?: Partial<Record<'top' | 'right' | 'bottom' | 'left' | 'header' | 'footer' | 'gutter', number>>;
}

/**
 * 섹션 페이지 레이아웃을 바꾼다. 값은 twips(1/20 pt)이며 `w:pgSz`·`w:pgMar` 속성만 갱신한다.
 * 요소가 없으면 `w:sectPr` 안의 스키마 순서에 맞는 자리에 만든다.
 */
export function setSectionPage(documentXml: string, sectionIndex: number, update: PageLayoutUpdate): string {
  const section = listSections(documentXml).find((candidate) => candidate.index === sectionIndex);
  if (!section) return documentXml;
  const pgSz = directChildren(documentXml, section.range, new Set(['w:pgSz']))[0];
  let next = documentXml;

  if (update.width !== undefined || update.height !== undefined || update.orientation !== undefined) {
    const orientation = update.orientation ?? section.pageSize?.orientation ?? null;
    const width = update.width ?? section.pageSize?.width ?? 11906;
    const height = update.height ?? section.pageSize?.height ?? 16838;
    if (pgSz) {
      next = withAttributes(next, pgSz, {
        ...(update.width !== undefined ? { 'w:w': String(update.width) } : {}),
        ...(update.height !== undefined ? { 'w:h': String(update.height) } : {}),
        ...(update.orientation !== undefined ? { 'w:orient': update.orientation } : {}),
      });
    } else {
      const snippet = `<w:pgSz w:w="${width}" w:h="${height}"${orientation ? ` w:orient="${orientation}"` : ''}/>`;
      next = insertSectionChild(next, section.range, snippet, ['w:pgMar']);
    }
  }

  if (update.margins) {
    const refreshed = listSections(next).find((candidate) => candidate.index === sectionIndex);
    const mar = directChildren(next, refreshed?.range ?? section.range, new Set(['w:pgMar']))[0];
    const base = section.margins ?? { top: 1000, right: 900, bottom: 1000, left: 900, header: 708, footer: 708, gutter: 0 };
    if (mar) {
      const updates: Record<string, string> = {};
      for (const [key, value] of Object.entries(update.margins)) updates[`w:${key}`] = String(value);
      next = withAttributes(next, mar, updates);
    } else {
      const merged = { ...base, ...update.margins };
      const snippet =
        `<w:pgMar w:top="${merged.top}" w:right="${merged.right}" w:bottom="${merged.bottom}" w:left="${merged.left}" ` +
        `w:header="${merged.header}" w:footer="${merged.footer}" w:gutter="${merged.gutter}"/>`;
      const target = listSections(next).find((candidate) => candidate.index === sectionIndex)?.range ?? section.range;
      next = insertSectionChild(next, target, snippet, ['w:paperSrc', 'w:pgBorders', 'w:lnNumType', 'w:pgNumType', 'w:cols', 'w:docGrid']);
    }
  }

  return next;
}

/** `w:sectPr`에 자식을 스키마 순서상 알맞은 자리에 넣는다(주어진 후속 요소 앞). */
function insertSectionChild(xml: string, sectPr: ElementRange, snippet: string, after: readonly string[]): string {
  for (const name of after) {
    const found = directChildren(xml, sectPr, new Set([name]))[0];
    if (found) return xml.slice(0, found.start) + snippet + xml.slice(found.start);
  }
  return xml.slice(0, sectPr.innerEnd) + snippet + xml.slice(sectPr.innerEnd);
}

/** `w:sectPr` 안의 머리글/바닥글 참조 타입을 바꾼다(역할 재배치). */
export function setSectionReferenceType(xml: string, reference: ElementRange, type: string): string {
  return withAttributes(xml, reference, { 'w:type': type });
}

/** 문단 XML에서 `w:r` 하나의 `w:t` 텍스트를 바꾼다(런 인덱스는 문단 안 순서). */
export function setRunText(xml: string, runStart: number, runEnd: number, text: string): string {
  const runs = scanDocxRuns(xml.slice(runStart, runEnd), 'run');
  if (runs.length !== 1) return xml;
  const edited = applyTextEdits(xml.slice(runStart, runEnd), [{ run: runs[0]!, text }]);
  return xml.slice(0, runStart) + edited.xml + xml.slice(runEnd);
}

export { rewriteTagAttributes };
function escapeXmlAttrValue(value: string): string {
  return escapeXmlText(value).replace(/"/g, '&quot;');
}

/* ------------------------------------------------------------------------- */
/* WO-0003A A303 — 머리글/바닥글 파트 생성 · 섹션 참조 · 페이지 레이아웃 확장  */
/* ------------------------------------------------------------------------- */

export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** 새 머리글/바닥글 파트 XML. 기존 파트가 없을 때만 만든다. */
export function buildHeaderFooterXml(role: 'header' | 'footer', paragraphs: readonly string[] = ['']): string {
  const tag = role === 'header' ? 'w:hdr' : 'w:ftr';
  const body = paragraphs
    .map((text) =>
      text.length === 0
        ? '<w:p/>'
        : `<w:p><w:r><w:t xml:space="preserve">${escapeXmlText(text)}</w:t></w:r></w:p>`,
    )
    .join('');
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
    `<${tag} xmlns:w="${W_NS}" xmlns:r="${R_NS}">${body}</${tag}>`
  );
}

export interface SectionReferenceInput {
  role: 'header' | 'footer';
  /** `default`·`first`·`even`. */
  type?: string;
  relId: string;
}

/** `w:sectPr` 안에서 참조 요소의 스키마 자리를 지키며 넣는다. */
export function addSectionReference(
  documentXml: string,
  sectionIndex: number,
  input: SectionReferenceInput,
): { xml: string; added: boolean; relId: string } {
  const section = listSections(documentXml).find((candidate) => candidate.index === sectionIndex);
  if (!section) return { xml: documentXml, added: false, relId: input.relId };
  const type = input.type ?? 'default';
  const tag = input.role === 'header' ? 'w:headerReference' : 'w:footerReference';
  const existing = directChildren(
    documentXml,
    section.range,
    new Set([input.role === 'header' ? 'w:headerReference' : 'w:footerReference']),
  ).find((candidate) => new RegExp(`w:type="${type}"`).test(candidate.openTag));
  const snippet = `<${tag} w:type="${escapeXmlAttrValue(type)}" r:id="${escapeXmlAttrValue(input.relId)}"/>`;
  if (existing) {
    return {
      xml: documentXml.slice(0, existing.start) + snippet + documentXml.slice(existing.end),
      added: false,
      relId: input.relId,
    };
  }
  const after =
    input.role === 'header'
      ? ['w:footerReference', 'w:footnotePr', 'w:endnotePr', 'w:type', 'w:pgSz']
      : ['w:footnotePr', 'w:endnotePr', 'w:type', 'w:pgSz'];
  return {
    xml: insertSectionChild(documentXml, section.range, snippet, after),
    added: true,
    relId: input.relId,
  };
}

/** 섹션의 머리글/바닥글 참조 하나를 제거한다(파트는 보존). */
export function removeSectionReference(
  documentXml: string,
  sectionIndex: number,
  input: { role: 'header' | 'footer'; type?: string; relId?: string },
): { xml: string; removed: boolean } {
  const section = listSections(documentXml).find((candidate) => candidate.index === sectionIndex);
  if (!section) return { xml: documentXml, removed: false };
  const tag = input.role === 'header' ? 'w:headerReference' : 'w:footerReference';
  const type = input.type ?? 'default';
  const target = directChildren(documentXml, section.range, new Set([tag])).find((candidate) => {
    const candidateType = /w:type="([^"]+)"/.exec(candidate.openTag)?.[1] ?? 'default';
    const candidateRel = /r:id="([^"]+)"/.exec(candidate.openTag)?.[1] ?? '';
    return candidateType === type && (input.relId === undefined || input.relId === candidateRel);
  });
  if (!target) return { xml: documentXml, removed: false };
  return {
    xml: documentXml.slice(0, target.start) + documentXml.slice(target.end),
    removed: true,
  };
}

export interface ColumnsUpdate {
  /** 균등 분할 열 수. 1이면 단일 열. */
  count?: number;
  /** 열 간격(twips). */
  space?: number;
  /** 세로 구분선. */
  separator?: boolean;
  /** 개별 열 폭(twips) — 주면 count보다 우선한다. */
  widths?: readonly number[];
}

/** `w:cols`(다단)를 바꾼다. 없으면 만든다. */
export function setSectionColumns(
  documentXml: string,
  sectionIndex: number,
  update: ColumnsUpdate,
): { xml: string; changed: boolean } {
  const section = listSections(documentXml).find((candidate) => candidate.index === sectionIndex);
  if (!section) return { xml: documentXml, changed: false };
  const existing = directChildren(documentXml, section.range, new Set(['w:cols']))[0];
  const attrs: string[] = [];
  if (update.widths && update.widths.length > 0) {
    const widths = update.widths.map((width) => `<w:col w:w="${Math.max(1, Math.round(width))}"/>`).join('');
    const space = update.space !== undefined ? ` w:space="${Math.max(0, Math.round(update.space))}"` : '';
    const sep = update.separator === true ? ' w:sep="1"' : '';
    const snippet = `<w:cols${space}${sep} w:num="${update.widths.length}">${widths}</w:cols>`;
    if (existing) return { xml: documentXml.slice(0, existing.start) + snippet + documentXml.slice(existing.end), changed: true };
    return { xml: insertSectionChild(documentXml, section.range, snippet, ['w:formProt', 'w:vAlign', 'w:docGrid']), changed: true };
  }
  const values: Record<string, string> = {};
  if (update.count !== undefined) values['w:num'] = String(Math.max(1, Math.round(update.count)));
  if (update.space !== undefined) values['w:space'] = String(Math.max(0, Math.round(update.space)));
  if (update.separator !== undefined) values['w:sep'] = update.separator ? '1' : '0';
  attrs.push(...Object.entries(values).map(([key, value]) => `${key}="${escapeXmlAttrValue(value)}"`));
  if (attrs.length === 0) return { xml: documentXml, changed: false };
  if (existing) return { xml: withAttributes(documentXml, existing, values), changed: true };
  const snippet = `<w:cols ${attrs.join(' ')}/>`;
  return { xml: insertSectionChild(documentXml, section.range, snippet, ['w:formProt', 'w:vAlign', 'w:docGrid']), changed: true };
}

export interface PageNumberingUpdate {
  /** 시작 번호. */
  start?: number;
  /** `decimal`·`lowerRoman`·`upperRoman`·`lowerLetter`·`upperLetter` 등. */
  format?: string;
}

/** `w:pgNumType`(페이지 번호 형식·시작)를 바꾼다. 없으면 만든다. */
export function setSectionPageNumbering(
  documentXml: string,
  sectionIndex: number,
  update: PageNumberingUpdate,
): { xml: string; changed: boolean } {
  const section = listSections(documentXml).find((candidate) => candidate.index === sectionIndex);
  if (!section) return { xml: documentXml, changed: false };
  const existing = directChildren(documentXml, section.range, new Set(['w:pgNumType']))[0];
  const attrs: Record<string, string> = {};
  if (update.start !== undefined) attrs['w:start'] = String(Math.max(0, Math.round(update.start)));
  if (update.format !== undefined) attrs['w:fmt'] = update.format;
  if (Object.keys(attrs).length === 0) return { xml: documentXml, changed: false };
  if (existing) return { xml: withAttributes(documentXml, existing, attrs), changed: true };
  const snippet = `<w:pgNumType ${Object.entries(attrs).map(([key, value]) => `${key}="${escapeXmlAttrValue(value)}"`).join(' ')}/>`;
  return { xml: insertSectionChild(documentXml, section.range, snippet, ['w:cols', 'w:formProt', 'w:vAlign', 'w:docGrid']), changed: true };
}
