/**
 * PPTX 구조 편집 — `p:sldIdLst` · 도형 · 표 · 노트의 **외과적** XML 쓰기.
 *
 * 모든 함수는 파트 XML 문자열 하나를 받아 문자열 하나를 돌려준다(패키지·ZIP을 모른다).
 * 대상 요소의 바이트 구간만 바꾸므로, 같은 슬라이드의 다른 도형·다른 파트는 그대로 남는다.
 */

import { applyTextEdits, decodeEntities, escapeXmlText, scanPptxRuns } from './xml.js';
import { directChildren, findElement, insertBefore, removeElement, replaceElementInner, withAttributes, type ElementRange } from './element.js';
import { scanPptxShapes, type ShapeGeometry, type ShapeRecord } from './shapes.js';

export interface SlideIdEntry {
  /** `p:sldId@id` (프레젠테이션 안에서 유일한 정수). */
  id: number;
  /** `p:sldId@r:id` — `presentation.xml.rels`의 관계 id. */
  relId: string;
  /** 요소 원문(재정렬 시 바이트 그대로 재사용). */
  raw: string;
  start: number;
  end: number;
}

export interface SlideIdList {
  /** `<p:sldIdLst>` 요소. 비어 있으면 `null`. */
  range: ElementRange | null;
  entries: SlideIdEntry[];
}

/** `p:sldIdLst`와 그 항목들을 문서 순서로 읽는다. */
export function readSlideIdList(presentationXml: string): SlideIdList {
  const range = findElement(presentationXml, 'p:sldIdLst');
  if (!range) return { range: null, entries: [] };
  const entries: SlideIdEntry[] = [];
  for (const child of directChildren(presentationXml, range, new Set(['p:sldId']))) {
    const raw = presentationXml.slice(child.start, child.end);
    const id = /\bid="(\d+)"/.exec(child.openTag)?.[1];
    const relId = /\br:id="([^"]+)"/.exec(child.openTag)?.[1];
    if (id === undefined || relId === undefined) continue;
    entries.push({ id: Number(id), relId, raw, start: child.start, end: child.end });
  }
  return { range, entries };
}

/** 다음 `p:sldId@id` — 기존 최대값 + 1. */
export function nextSlideIdNumber(presentationXml: string): number {
  const max = readSlideIdList(presentationXml).entries.reduce((acc, entry) => Math.max(acc, entry.id), 255);
  return max + 1;
}

/**
 * `p:sldIdLst`에 항목을 넣는다. `position`은 1부터 시작하는 슬라이드 위치이며,
 * 범위를 벗어나면 끝에 붙인다.
 */
export function insertSlideId(
  presentationXml: string,
  entry: { id: number; relId: string },
  position: number,
): string {
  const snippet = `<p:sldId id="${entry.id}" r:id="${escapeXmlAttrValue(entry.relId)}"/>`;
  const list = readSlideIdList(presentationXml);
  if (!list.range) {
    // `p:sldIdLst`가 없는 프레젠테이션은 첫 슬라이드에서 만든다(스키마상 필수 위치는 아님).
    const anchor = findElement(presentationXml, 'p:sldMasterIdLst') ?? findElement(presentationXml, 'p:sldSz');
    if (!anchor) return presentationXml;
    const block = `<p:sldIdLst>${snippet}</p:sldIdLst>`;
    return presentationXml.slice(0, anchor.end) + block + presentationXml.slice(anchor.end);
  }
  if (list.range.selfClosing) {
    return replaceElementInner(presentationXml, list.range, snippet);
  }
  const entries = list.entries;
  const index = Math.min(Math.max(position - 1, 0), entries.length);
  if (index === entries.length) {
    const last = entries[entries.length - 1];
    const at = last ? last.end : list.range.innerStart;
    return presentationXml.slice(0, at) + snippet + presentationXml.slice(at);
  }
  const target = entries[index]!;
  return presentationXml.slice(0, target.start) + snippet + presentationXml.slice(target.start);
}

/** 관계 id로 `p:sldId` 항목을 제거한다. */
export function removeSlideIdByRelationship(presentationXml: string, relId: string): string {
  const entry = readSlideIdList(presentationXml).entries.find((candidate) => candidate.relId === relId);
  if (!entry) return presentationXml;
  const range: ElementRange = {
    name: 'p:sldId',
    start: entry.start,
    end: entry.end,
    innerStart: entry.end,
    innerEnd: entry.end,
    selfClosing: true,
    openTag: entry.raw,
    attrs: {},
  };
  return removeElement(presentationXml, range);
}

/** 슬라이드 순서를 바꾼다(1부터). 요소 원문은 그대로 재사용한다. */
export function moveSlideId(presentationXml: string, from: number, to: number): string {
  const list = readSlideIdList(presentationXml);
  if (!list.range || list.entries.length < 2) return presentationXml;
  const entries = [...list.entries];
  const fromIndex = from - 1;
  const toIndex = to - 1;
  if (fromIndex < 0 || fromIndex >= entries.length) return presentationXml;
  if (toIndex < 0 || toIndex >= entries.length || fromIndex === toIndex) return presentationXml;
  const [moved] = entries.splice(fromIndex, 1);
  entries.splice(toIndex, 0, moved!);
  return replaceElementInner(presentationXml, list.range, entries.map((entry) => entry.raw).join(''));
}

function escapeXmlAttrValue(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;');
}

/* ------------------------------------------------------------------------- */
/* 도형                                                                       */
/* ------------------------------------------------------------------------- */

/** 슬라이드 XML에서 쓰이지 않는 다음 `p:cNvPr@id`. */
export function nextShapeId(xml: string): string {
  let max = 1;
  for (const match of xml.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)) {
    max = Math.max(max, Number(match[1]));
  }
  return String(max + 1);
}

/** `p:spTree` 요소. */
export function spTreeOf(slideXml: string): ElementRange | null {
  return findElement(slideXml, 'p:spTree');
}

/** `p:spTree` 끝에 도형 스니펫을 붙인다. self-close면 펼친다. */
export function appendToSpTree(slideXml: string, snippet: string): string {
  const tree = spTreeOf(slideXml);
  if (!tree) return slideXml;
  if (tree.selfClosing) {
    const expanded = `${tree.openTag.replace(/\s*\/>\s*$/, '>')}${snippet}</p:spTree>`;
    return slideXml.slice(0, tree.start) + expanded + slideXml.slice(tree.end);
  }
  return slideXml.slice(0, tree.innerEnd) + snippet + slideXml.slice(tree.innerEnd);
}

function within(range: ElementRange, parent: ShapeRecord | ElementRange): boolean {
  return range.start >= parent.start && range.end <= parent.end;
}

function xfrmOf(xml: string, record: ShapeRecord): ElementRange | null {
  for (const name of ['a:xfrm', 'p:xfrm']) {
    const found = findElement(xml, name, record.start);
    if (found && within(found, record)) return found;
  }
  return null;
}

function geometrySnippet(geometry: Partial<ShapeGeometry>, base: ShapeGeometry): string {
  const x = geometry.x ?? base.x;
  const y = geometry.y ?? base.y;
  const cx = geometry.cx ?? base.cx;
  const cy = geometry.cy ?? base.cy;
  const rotation = geometry.rotation ?? base.rotation;
  const rot = rotation === 0 ? '' : ` rot="${Math.round(rotation * 60000)}"`;
  return `<a:xfrm${rot}><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
}

/**
 * 도형의 위치·크기·회전을 바꾼다. `a:xfrm`이 없으면 `p:spPr`(graphicFrame은 `p:graphic` 앞)에
 * 새로 만든다. 그룹(`p:grpSp`)은 `p:grpSpPr/a:xfrm`의 `a:off`/`a:ext`/`@rot`만 바꾸며
 * `a:chOff`·`a:chExt`와 자식 xfrm은 건드리지 않는다(R1.2).
 */
export function setShapeGeometry(xml: string, record: ShapeRecord, geometry: Partial<ShapeGeometry>): string {
  const base: ShapeGeometry = record.geometry ?? { x: 0, y: 0, cx: 0, cy: 0, rotation: 0, flipH: false, flipV: false };
  const xfrm = xfrmOf(xml, record);
  if (!xfrm) {
    const snippet = geometrySnippet(geometry, base);
    if (record.elementKind === 'graphicFrame') {
      const graphic = findElement(xml, 'p:graphic', record.start);
      if (!graphic || !within(graphic, record)) return xml;
      return insertBefore(xml, graphic, snippet);
    }
    const spPr = findElement(xml, 'p:spPr', record.start);
    if (!spPr || !within(spPr, record)) return xml;
    if (spPr.selfClosing) {
      const expanded = `${spPr.openTag.replace(/\s*\/>\s*$/, '>')}${snippet}</p:spPr>`;
      return xml.slice(0, spPr.start) + expanded + xml.slice(spPr.end);
    }
    return xml.slice(0, spPr.innerStart) + snippet + xml.slice(spPr.innerStart);
  }

  const wantsOff = geometry.x !== undefined || geometry.y !== undefined;
  const wantsExt = geometry.cx !== undefined || geometry.cy !== undefined;
  let next = xml;

  if (wantsOff) {
    const current = xfrmOf(next, record)!;
    const off = findElement(next, 'a:off', current.start);
    if (off && off.end <= current.end) {
      next = withAttributes(next, off, {
        ...(geometry.x !== undefined ? { x: String(geometry.x) } : {}),
        ...(geometry.y !== undefined ? { y: String(geometry.y) } : {}),
      });
    } else {
      const snippet = `<a:off x="${geometry.x ?? base.x}" y="${geometry.y ?? base.y}"/>`;
      next = next.slice(0, current.innerStart) + snippet + next.slice(current.innerStart);
    }
  }
  if (wantsExt) {
    const current = xfrmOf(next, record)!;
    const ext = findElement(next, 'a:ext', current.start);
    if (ext && ext.end <= current.end) {
      next = withAttributes(next, ext, {
        ...(geometry.cx !== undefined ? { cx: String(geometry.cx) } : {}),
        ...(geometry.cy !== undefined ? { cy: String(geometry.cy) } : {}),
      });
    } else {
      const snippet = `<a:ext cx="${geometry.cx ?? base.cx}" cy="${geometry.cy ?? base.cy}"/>`;
      next = next.slice(0, current.innerStart) + snippet + next.slice(current.innerStart);
    }
  }
  if (geometry.rotation !== undefined) {
    const current = xfrmOf(next, record);
    if (current) {
      next = withAttributes(next, current, {
        rot: geometry.rotation === 0 ? null : String(Math.round(geometry.rotation * 60000)),
      });
    }
  }
  return next;
}

function paragraphsXml(paragraphs: readonly string[]): string {
  return paragraphs
    .map((text) =>
      text.length === 0 ? '<a:p/>' : `<a:p><a:r><a:t>${escapeXmlText(text)}</a:t></a:r></a:p>`,
    )
    .join('');
}

/**
 * 도형의 텍스트 본문을 바꾼다. `a:bodyPr`(자동 맞춤·여백)은 원문 그대로 두고
 * 문단만 교체한다. `p:txBody`가 없으면 `p:spPr` 뒤에 만든다.
 */
export function setShapeText(xml: string, record: ShapeRecord, paragraphs: readonly string[]): string {
  const body = findElement(xml, 'p:txBody', record.start);
  if (body && within(body, record)) {
    const bodyPr = directChildren(xml, body, new Set(['a:bodyPr']))[0];
    const inner = `${bodyPr ? xml.slice(bodyPr.start, bodyPr.end) : '<a:bodyPr/>'}<a:lstStyle/>${paragraphsXml(paragraphs)}`;
    return replaceElementInner(xml, body, inner);
  }
  if (record.elementKind !== 'shape' && record.elementKind !== 'connector') {
    // 그림·표·차트 프레임에는 텍스트 본문을 만들지 않는다.
    return xml;
  }
  const spPr = findElement(xml, 'p:spPr', record.start);
  if (!spPr || !within(spPr, record)) return xml;
  const snippet = `<p:txBody><a:bodyPr/><a:lstStyle/>${paragraphsXml(paragraphs)}</p:txBody>`;
  return xml.slice(0, spPr.end) + snippet + xml.slice(spPr.end);
}

/** 도형의 대체 텍스트(`descr`)를 바꾼다. 그림 데이터는 건드리지 않는다. */
export function setShapeAltText(xml: string, record: ShapeRecord, description: string | null): string {
  const cNvPr = findElement(xml, 'p:cNvPr', record.start);
  if (!cNvPr || !within(cNvPr, record)) return xml;
  return withAttributes(xml, cNvPr, { descr: description === null || description.length === 0 ? null : description });
}

/* ------------------------------------------------------------------------- */
/* 표                                                                         */
/* ------------------------------------------------------------------------- */

function tableRange(xml: string, record: ShapeRecord): ElementRange | null {
  const table = findElement(xml, 'a:tbl', record.start);
  return table && within(table, record) ? table : null;
}

export function tableRowRanges(xml: string, record: ShapeRecord): ElementRange[] {
  const table = tableRange(xml, record);
  if (!table) return [];
  return directChildren(xml, table, new Set(['a:tr']));
}

export function tableCellRange(xml: string, row: ElementRange, col: number): ElementRange | null {
  const cells = directChildren(xml, row, new Set(['a:tc']));
  return cells[col] ?? null;
}

/** 표 전체 텍스트(행 × 열) — 인벤토리·검증용. */
export function tableText(xml: string, record: ShapeRecord): string[][] {
  return tableRowRanges(xml, record).map((row) =>
    directChildren(xml, row, new Set(['a:tc'])).map((cell) => {
      let text = '';
      for (const match of xml.slice(cell.start, cell.end).matchAll(/<a:t\b[^>]*>([^<]*)<\/a:t>/g)) {
        text += decodeEntities(match[1] ?? '');
      }
      return text;
    }),
  );
}

/**
 * 표 셀의 텍스트를 바꾼다. 첫 런의 서식(`a:rPr`)을 남기고 나머지 런은 비운다.
 * 런이 없는 셀에는 첫 문단에 런을 만든다.
 */

export function setTableCellTextInShape(
  xml: string,
  partName: string,
  record: ShapeRecord,
  row: number,
  col: number,
  text: string,
): string {
  const runs = scanPptxRuns(xml, partName)
    .filter((run) => run.cell !== null && run.cell.table === 0 && run.cell.row === row && run.cell.col === col)
    .sort((a, b) => a.elementStart - b.elementStart);
  if (runs.length > 0) {
    const edits = runs.map((run, index) => ({ run, text: index === 0 ? text : '' }));
    return applyTextEdits(xml, edits).xml;
  }
  const rows = tableRowRanges(xml, record);
  const targetRow = rows[row];
  if (!targetRow) return xml;
  const cell = tableCellRange(xml, targetRow, col);
  if (!cell) return xml;
  const body = directChildren(xml, cell, new Set(['a:txBody']))[0];
  const run = `<a:r><a:t>${escapeXmlText(text)}</a:t></a:r>`;
  if (body) {
    const paragraph = directChildren(xml, body, new Set(['a:p']))[0];
    if (paragraph) {
      if (paragraph.selfClosing) {
        const expanded = `${paragraph.openTag.replace(/\s*\/>\s*$/, '>')}${run}</a:p>`;
        return xml.slice(0, paragraph.start) + expanded + xml.slice(paragraph.end);
      }
      return xml.slice(0, paragraph.innerEnd) + run + xml.slice(paragraph.innerEnd);
    }
    return xml.slice(0, body.innerEnd) + `<a:p>${run}</a:p>` + xml.slice(body.innerEnd);
  }
  const snippet = `<a:txBody><a:bodyPr/><a:lstStyle/><a:p>${run}</a:p></a:txBody>`;
  return xml.slice(0, cell.end) + snippet + xml.slice(cell.end);
}

/** 표에 행을 하나 넣는다. 행 구조·셀 서식은 템플릿 행을 복제하고 텍스트만 비운다. */
export function insertTableRow(
  xml: string,
  record: ShapeRecord,
  options: { at?: number; templateRow?: number } = {},
): { xml: string; rowCount: number } {
  const rows = tableRowRanges(xml, record);
  if (rows.length === 0) return { xml, rowCount: 0 };
  const templateIndex = Math.min(Math.max(options.templateRow ?? rows.length - 1, 0), rows.length - 1);
  const template = rows[templateIndex]!;
  const clone = xml
    .slice(template.start, template.end)
    .replace(/<a:t\b[^>]*>[^<]*<\/a:t>/g, '<a:t></a:t>')
    .replace(/<a:tblHeader\s*\/>/g, '');
  const insertAfter = Math.min(Math.max(options.at ?? rows.length - 1, 0), rows.length - 1);
  const anchor = rows[insertAfter]!;
  return { xml: xml.slice(0, anchor.end) + clone + xml.slice(anchor.end), rowCount: rows.length + 1 };
}

/** 표에서 행 하나를 지운다. 최소 1행은 남긴다. */
export function deleteTableRow(xml: string, record: ShapeRecord, row: number): { xml: string; rowCount: number } {
  const rows = tableRowRanges(xml, record);
  if (rows.length <= 1 || row < 0 || row >= rows.length) return { xml, rowCount: rows.length };
  return { xml: removeElement(xml, rows[row]!), rowCount: rows.length - 1 };
}

/* ------------------------------------------------------------------------- */
/* 노트                                                                       */
/* ------------------------------------------------------------------------- */

/** 노트 슬라이드에서 발표자 노트 본문 도형(`p:ph type="body"`)을 찾는다. */
export function notesBodyShape(notesXml: string, partName: string): ShapeRecord | null {
  const shapes = scanPptxShapes(notesXml, partName);
  return shapes.find((shape) => shape.placeholderType === 'body') ?? null;
}

/** 최소 노트 슬라이드 XML — 본문 placeholder 하나와 텍스트. */
export function buildNotesSlideXml(paragraphs: readonly string[]): string {
  const body = paragraphsXml(paragraphs);
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n` +
    `<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
    `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ` +
    `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
    `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder 1"/>` +
    `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>` +
    `<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${body}</p:txBody></p:sp></p:spTree></p:cSld>` +
    `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`
  );
}
