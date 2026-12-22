/**
 * PPTX 도형 z-order·복제 — R1.1 Contract v1.1.0 (`pptx.shape.setZOrder`, `pptx.shape.duplicate`).
 *
 * 외과적 원칙: 도형 요소의 원문 바이트 구간만 옮기거나 복제한다. 같은 슬라이드의 다른 도형·
 * 관계·타이밍(`p:timing`)·노트는 건드리지 않는다.
 */

import { sha256Hex, utf8Bytes } from '@pkpilot0026/core';

import { PackageError } from './errors.js';
import { directChildren, findElement, rewriteTagAttributes, withAttributes, type ElementRange } from './element.js';
import { nextShapeId } from './ppt-xml.js';
import type { ShapeGeometry, ShapeRecord } from './shapes.js';
import { scanPptxShapes } from './shapes.js';
import { iterTags } from './xml.js';

export type PptxZOrder = 'front' | 'back' | 'forward' | 'backward';

/** 형제 목록 Z에 포함되는 `p:spTree` 직계 자식 이름(순서: 뒤 → 앞). */
export const PPTX_Z_ORDER_SIBLING_NAMES: ReadonlySet<string> = new Set([
  'p:sp',
  'p:pic',
  'p:graphicFrame',
  'p:cxnSp',
  'p:grpSp',
]);

export function pptxSpTreeRange(xml: string): ElementRange | null {
  return findElement(xml, 'p:spTree');
}

/** 형제 목록 Z — `p:spTree` 직계 자식 중 도형 요소만, 문서 순서(0 = 맨 뒤). */
export function pptxZOrderSiblings(xml: string): ElementRange[] {
  const tree = pptxSpTreeRange(xml);
  if (!tree) return [];
  return directChildren(xml, tree, PPTX_Z_ORDER_SIBLING_NAMES);
}

export interface PptxZOrderOutcome {
  xml: string;
  changed: boolean;
  zIndexBefore: number;
  zIndexAfter: number;
  siblingCount: number;
}

/**
 * z-order 조정 — XML은 두 요소의 문자열 슬롯만 교환한다.
 * `front` = Z의 마지막, `back` = Z의 처음, `forward` = 다음 Z 요소와 맞바꿈,
 * `backward` = 이전 Z 요소와 맞바꿈. 이미 그 자리면 No-op(원문 그대로).
 */
export function setShapeZOrderInXml(xml: string, record: ShapeRecord, order: PptxZOrder): PptxZOrderOutcome {
  const siblings = pptxZOrderSiblings(xml);
  const index = siblings.findIndex((range) => range.start === record.start);
  if (index < 0) {
    throw new PackageError('UNSUPPORTED_FEATURE', '형제 목록(Z) 밖의 요소는 z-order를 바꿀 수 없다', {
      details: { shapeId: record.shapeId ?? '' },
    });
  }
  let target: number;
  switch (order) {
    case 'front':
      target = siblings.length - 1;
      break;
    case 'back':
      target = 0;
      break;
    case 'forward':
      target = Math.min(index + 1, siblings.length - 1);
      break;
    case 'backward':
      target = Math.max(index - 1, 0);
      break;
  }
  const siblingCount = siblings.length;
  if (target === index) {
    return { xml, changed: false, zIndexBefore: index, zIndexAfter: index, siblingCount };
  }
  const low = Math.min(index, target);
  const high = Math.max(index, target);
  const lowRange = siblings[low]!;
  const highRange = siblings[high]!;
  const lowRaw = xml.slice(lowRange.start, lowRange.end);
  const highRaw = xml.slice(highRange.start, highRange.end);
  const next =
    xml.slice(0, lowRange.start) +
    highRaw +
    xml.slice(lowRange.end, highRange.start) +
    lowRaw +
    xml.slice(highRange.end);
  return { xml: next, changed: true, zIndexBefore: index, zIndexAfter: target, siblingCount };
}

function deterministicGuid(seed: string): string {
  const hex = sha256Hex(utf8Bytes(seed)).toUpperCase();
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20, 32)}}`;
}

function shapeNames(xml: string): Set<string> {
  const names = new Set<string>();
  for (const tag of iterTags(xml)) {
    if (tag.isClose || tag.name !== 'p:cNvPr') continue;
    const name = tag.attrs['name'];
    if (name !== undefined) names.add(name);
  }
  return names;
}

function nextCopyName(xml: string, original: string | null, newId: string): string {
  if (original === null || original.length === 0) return `Shape ${newId}`;
  const names = shapeNames(xml);
  const first = `${original} copy`;
  if (!names.has(first)) return first;
  let suffix = 2;
  while (names.has(`${original} copy ${suffix}`)) suffix += 1;
  return `${original} copy ${suffix}`;
}

function firstTagRange(xml: string, names: ReadonlySet<string>, from = 0): { start: number; end: number; raw: string } | null {
  for (const tag of iterTags(xml)) {
    if (tag.start < from) continue;
    if (tag.isClose || !names.has(tag.name)) continue;
    return { start: tag.start, end: tag.end, raw: tag.raw };
  }
  return null;
}

export interface PptxDuplicateOutcome {
  xml: string;
  shapeId: string;
  name: string;
  geometry: ShapeGeometry | null;
}

/**
 * 도형 복제 — 깊은 복제를 원본 바로 뒤에 삽입하고 새 `p:cNvPr@id`·충돌 없는 이름을 부여한다.
 * `a:off`만 `dx`/`dy`만큼 옮긴다(음수·슬라이드 밖 좌표 허용). 관계 id(`r:id`/`r:embed`)는
 * 같은 관계를 공유하므로 관계·미디어 파트는 복제하지 않는다. `p:timing`은 건드리지 않는다.
 * `a16:creationId`/`p14:creationId`는 새 shapeId 기반 결정론적 GUID로 재작성한다(D-5).
 */
export function duplicateShapeInXml(
  xml: string,
  partName: string,
  record: ShapeRecord,
  dx: number,
  dy: number,
): PptxDuplicateOutcome {
  if (record.elementKind === 'group') return duplicateGroupInXml(xml, partName, record, dx, dy);
  const newId = nextShapeId(xml);
  const newName = nextCopyName(xml, record.name, newId);
  let clone = xml.slice(record.start, record.end);

  const cNvPr = firstTagRange(clone, new Set(['p:cNvPr']));
  if (!cNvPr) {
    throw new PackageError('UNSUPPORTED_FEATURE', 'p:cNvPr@id가 없는 도형은 복제할 수 없다', {
      details: { shapeId: record.shapeId ?? '' },
    });
  }
  const rewrittenCnv = rewriteTagAttributes(cNvPr.raw, { id: newId, name: newName });
  clone = clone.slice(0, cNvPr.start) + rewrittenCnv + clone.slice(cNvPr.end);

  let geometry: ShapeGeometry | null = null;
  if (record.geometry !== null) {
    const newX = record.geometry.x + dx;
    const newY = record.geometry.y + dy;
    const off = firstTagRange(clone, new Set(['a:off']));
    if (off) {
      const range: ElementRange = {
        name: 'a:off',
        start: off.start,
        end: off.end,
        innerStart: off.end,
        innerEnd: off.end,
        selfClosing: true,
        openTag: off.raw,
        attrs: {},
      };
      clone = withAttributes(clone, range, { x: String(newX), y: String(newY) });
    } else {
      const xfrm = firstTagRange(clone, new Set(['a:xfrm', 'p:xfrm']));
      if (!xfrm) {
        throw new PackageError('UNSUPPORTED_FEATURE', '위치(xfrm)가 없는 도형에 오프셋을 더할 수 없다', {
          details: { shapeId: record.shapeId ?? '' },
        });
      }
      const snippet = `<a:off x="${newX}" y="${newY}"/>`;
      if (/\/\s*>$/.test(xfrm.raw)) {
        const expanded = `${xfrm.raw.replace(/\s*\/>\s*$/, '>')}${snippet}</${xfrm.raw.match(/^<\s*([A-Za-z_][\w.:-]*)/)?.[1] ?? 'a:xfrm'}>`;
        clone = clone.slice(0, xfrm.start) + expanded + clone.slice(xfrm.end);
      } else {
        clone = clone.slice(0, xfrm.end) + snippet + clone.slice(xfrm.end);
      }
    }
    geometry = { ...record.geometry, x: newX, y: newY };
  }

  // D-5: creationId는 원본 값 복제 대신 새 shapeId 기반 결정론적 GUID로.
  const guid = deterministicGuid(`${partName}#${newId}`);
  clone = clone.replace(
    /(<(?:a16|p14):creationId\b[^>]*?\bval=")([^"]*)(")/g,
    (_match, prefix: string, _old: string, suffix: string) => `${prefix}${guid}${suffix}`,
  );

  const next = xml.slice(0, record.end) + clone + xml.slice(record.end);
  return { xml: next, shapeId: newId, name: newName, geometry };
}

/**
 * 그룹(`p:grpSp`) 깊은 복제 — R1.2 계약 §5.3.
 *
 * - 서브트리의 모든 `p:cNvPr@id`를 문서 순서대로 새 유일 id로 재발급(루트는 이름도 유일화).
 * - `a16:creationId`/`p14:creationId`는 가장 가까운 새 id 기반 결정론 GUID로 재작성(D-5 확장).
 * - `dx/dy`는 루트 그룹 `a:off`에만 적용한다(자식 좌표계 불변).
 * - 거부: 비표 `p:graphicFrame`(차트·SmartArt·OLE)·`p:ph` placeholder·`mc:AlternateContent` 포함.
 */
function duplicateGroupInXml(
  xml: string,
  partName: string,
  record: ShapeRecord,
  dx: number,
  dy: number,
): PptxDuplicateOutcome {
  const clone = xml.slice(record.start, record.end);
  if (/<mc:AlternateContent\b/.test(clone)) {
    throw new PackageError('UNSUPPORTED_FEATURE', '그룹 서브트리에 mc:AlternateContent가 있어 복제할 수 없다', {
      details: { shapeId: record.shapeId ?? '' },
    });
  }
  const subtree = scanPptxShapes(clone, partName);
  if (subtree.some((shape) => shape.placeholderType !== null)) {
    throw new PackageError('UNSUPPORTED_FEATURE', '그룹 서브트리에 placeholder(p:ph)가 있어 복제할 수 없다', {
      details: { shapeId: record.shapeId ?? '' },
    });
  }
  if (subtree.some((shape) => shape.elementKind === 'graphicFrame' && shape.table === null)) {
    throw new PackageError('UNSUPPORTED_FEATURE', '그룹 서브트리에 차트·SmartArt·OLE(graphicFrame)가 있어 복제할 수 없다', {
      details: { shapeId: record.shapeId ?? '' },
    });
  }

  let nextId = Number(nextShapeId(xml));
  if (!Number.isFinite(nextId)) nextId = 1;
  const replacements: Array<{ start: number; end: number; text: string }> = [];
  let rootId = String(nextId);
  let rootName = record.name ?? 'Group';
  let lastId = rootId;
  let firstCnv = true;
  for (const tag of iterTags(clone)) {
    if (tag.isClose) continue;
    if (tag.name === 'p:cNvPr') {
      const id = String(nextId);
      nextId += 1;
      lastId = id;
      const updates: Record<string, string> = { id };
      if (firstCnv) {
        updates['name'] = nextCopyName(xml, record.name, id);
        rootId = id;
        rootName = updates['name']!;
        firstCnv = false;
      }
      const rewritten = rewriteTagAttributes(tag.raw, updates);
      if (rewritten !== tag.raw) replacements.push({ start: tag.start, end: tag.end, text: rewritten });
      continue;
    }
    if ((tag.name === 'a16:creationId' || tag.name === 'p14:creationId') && tag.attrs['val'] !== undefined) {
      const guid = deterministicGuid(`${partName}#${lastId}`);
      const rewritten = rewriteTagAttributes(tag.raw, { val: guid });
      if (rewritten !== tag.raw) replacements.push({ start: tag.start, end: tag.end, text: rewritten });
    }
  }
  let nextClone = clone;
  for (let index = replacements.length - 1; index >= 0; index -= 1) {
    const replacement = replacements[index]!;
    nextClone = nextClone.slice(0, replacement.start) + replacement.text + nextClone.slice(replacement.end);
  }

  let geometry: ShapeGeometry | null = null;
  if (record.geometry !== null) {
    const newX = record.geometry.x + dx;
    const newY = record.geometry.y + dy;
    const offMatch = /<a:off\b[^>]*\/?>/.exec(nextClone);
    if (!offMatch) {
      throw new PackageError('UNSUPPORTED_FEATURE', '그룹에 a:off가 없어 오프셋을 더할 수 없다', {
        details: { shapeId: record.shapeId ?? '' },
      });
    }
    const tag = offMatch[0];
    const rewrittenOff = rewriteTagAttributes(tag, { x: String(newX), y: String(newY) });
    const at = offMatch.index;
    nextClone = nextClone.slice(0, at) + rewrittenOff + nextClone.slice(at + tag.length);
    geometry = { ...record.geometry, x: newX, y: newY };
  }

  const next = xml.slice(0, record.end) + nextClone + xml.slice(record.end);
  return { xml: next, shapeId: rootId, name: rootName, geometry };
}

