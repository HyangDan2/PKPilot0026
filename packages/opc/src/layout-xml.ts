/**
 * PPTX 레이아웃 · 마스터 · placeholder — WO-0003A A301.
 *
 * 슬라이드는 레이아웃을 관계로 참조하고, 레이아웃의 placeholder(`p:ph`)는 마스터 좌표를
 * 상속한다. 새 슬라이드를 “빈 spTree”로 만들면 PowerPoint가 레이아웃 배경만 보여 주고
 * 제목/본문 상자는 사용자가 다시 넣어야 한다(WO-0002A 한계 #3).
 *
 * 여기서는 레이아웃의 placeholder 도형을 **원문 그대로 복제**해 슬라이드에 materialize한다.
 * 좌표·크기·`p:ph` 상속이 유지되고, 텍스트만 비운다(제목은 옵션으로 채운다).
 * 마스터·테마·레이아웃 파트 자체는 절대 쓰지 않는다(바이트 보존).
 */

import { findElement } from './element.js';
import { scanPptxShapes, type ShapeGeometry, type ShapeRecord } from './shapes.js';
import { appendToSpTree, nextShapeId } from './ppt-xml.js';
import { decodeEntities, escapeXmlAttr, escapeXmlText } from './xml.js';

export interface LayoutPlaceholderView {
  /** `p:ph@type` (없으면 `body`). */
  type: string;
  /** `p:ph@idx` (없으면 null). */
  idx: number | null;
  name: string | null;
  shapeId: string;
  geometry: ShapeGeometry | null;
  text: string;
}

export interface LayoutView {
  partName: string;
  /** `p:cSld@name`. */
  name: string | null;
  /** `p:sldLayout@type` (title·obj·blank…). */
  type: string | null;
  matchingName: string | null;
  placeholders: LayoutPlaceholderView[];
}

/** 레이아웃/마스터 파트 XML에서 placeholder 목록을 읽는다. 읽기 전용. */
export function readLayout(xml: string, partName: string): LayoutView {
  const root = findElement(xml, 'p:sldLayout') ?? findElement(xml, 'p:sldMaster');
  const cSld = findElement(xml, 'p:cSld');
  const shapes = scanPptxShapes(xml, partName).filter((shape) => shape.placeholderType !== null);
  return {
    partName,
    name: cSld ? attr(cSld.openTag, 'name') : null,
    type: root ? attr(root.openTag, 'type') : null,
    matchingName: root ? attr(root.openTag, 'matchingName') : null,
    placeholders: shapes.map((shape) => ({
      type: shape.placeholderType ?? 'body',
      idx: shape.placeholderIndex === null ? null : Number(shape.placeholderIndex),
      name: shape.name,
      shapeId: shape.shapeId ?? '',
      geometry: shape.geometry,
      text: shape.text,
    })),
  };
}

function attr(raw: string, name: string): string | null {
  const match = new RegExp(`\\b${name}="([^"]*)"`).exec(raw);
  return match ? decodeEntities(match[1]!) : null;
}

/** 문서 전체 placeholder가 아닌 utility placeholder(날짜·바닥글·슬라이드 번호). */
const UTILITY_PLACEHOLDERS = new Set(['dt', 'ftr', 'sldNum', 'hdr']);

export interface MaterializeOptions {
  /** 제목 placeholder(`title`/`ctrTitle`)에 넣을 텍스트. */
  titleText?: string;
  /** 날짜·바닥글·슬라이드 번호 placeholder도 복제할지(기본 false). */
  includeUtility?: boolean;
  /** 복제할 placeholder 타입 제한. */
  types?: readonly string[];
}

export interface MaterializedPlaceholder {
  type: string;
  shapeId: string;
  name: string | null;
  hasTitleText: boolean;
}

export interface MaterializeResult {
  xml: string;
  placeholders: MaterializedPlaceholder[];
  skipped: string[];
}

function emptyText(raw: string): string {
  // 필드(날짜·슬라이드 번호)는 값이 자동 갱신되므로 텍스트만 비운다.
  return raw.replace(/(<a:t\b[^>]*>)[\s\S]*?(<\/a:t>)/g, '$1$2');
}

function setFirstText(raw: string, text: string): string {
  if (/<a:t\b[^>]*>/.test(raw)) {
    return raw.replace(/(<a:t\b[^>]*>)[\s\S]*?(<\/a:t>)/, (_match, open: string) => `${open}${escapeXmlText(text)}</a:t>`);
  }
  const run = `<a:r><a:t>${escapeXmlText(text)}</a:t></a:r>`;
  const paragraph = findElement(raw, 'a:p');
  if (paragraph) {
    return raw.slice(0, paragraph.innerEnd) + run + raw.slice(paragraph.innerEnd);
  }
  return raw.replace('</p:txBody>', `<a:p>${run}</a:p></p:txBody>`);
}

function rewriteShapeId(raw: string, shapeId: string): string {
  return raw.replace(/<p:cNvPr\b([^>]*?)\bid="\d+"/, `<p:cNvPr$1id="${escapeXmlAttr(shapeId)}"`);
}

/**
 * 레이아웃의 placeholder 도형을 슬라이드 `p:spTree`에 복제한다.
 * 원본 레이아웃 XML은 읽기만 하며, 복제본은 새 `p:cNvPr@id`를 받는다.
 */
export function materializeLayoutPlaceholders(
  slideXml: string,
  layoutXml: string,
  options: MaterializeOptions = {},
): MaterializeResult {
  const layout = readLayout(layoutXml, 'layout');
  const records = scanPptxShapes(layoutXml, 'layout').filter(
    (shape) =>
      shape.placeholderType !== null &&
      shape.depth === 0 &&
      shape.elementKind === 'shape' &&
      (options.includeUtility === true || !UTILITY_PLACEHOLDERS.has(shape.placeholderType)) &&
      (options.types === undefined || options.types.includes(shape.placeholderType)),
  );

  let xml = slideXml;
  const placeholders: MaterializedPlaceholder[] = [];
  const skipped: string[] = [];
  for (const record of records) {
    const type = record.placeholderType ?? 'body';
    const isTitle = type === 'title' || type === 'ctrTitle';
    let clone = emptyText(slideRaw(layoutXml, record));
    if (isTitle && options.titleText !== undefined) clone = setFirstText(clone, options.titleText);
    const shapeId = nextShapeId(xml);
    clone = rewriteShapeId(clone, shapeId);
    const next = appendToSpTree(xml, clone);
    if (next === xml) {
      skipped.push(type);
      continue;
    }
    xml = next;
    placeholders.push({
      type,
      shapeId,
      name: record.name,
      hasTitleText: isTitle && options.titleText !== undefined,
    });
  }
  void layout;
  return { xml, placeholders, skipped };
}

function slideRaw(xml: string, record: ShapeRecord): string {
  return xml.slice(record.start, record.end);
}

/** 마스터 XML에서 placeholder 목록(레이아웃 상속 검증용). */
export function readMasterPlaceholders(xml: string, partName: string): LayoutPlaceholderView[] {
  return readLayout(xml, partName).placeholders;
}

/** `p:sldLayout`의 `p:cSld@name`을 안전하게 읽는다(오프셋 기반). */
export function layoutNameOf(xml: string): string | null {
  const cSld = findElement(xml, 'p:cSld');
  if (!cSld) return null;
  return attr(cSld.openTag, 'name');
}
