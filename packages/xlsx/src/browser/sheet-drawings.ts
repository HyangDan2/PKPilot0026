/**
 * XLSX 시트 그림·개체 앵커 읽기 — R1.3 FINAL additive 읽기 표면(`xlsx.sheet.read`의 `drawings[]`).
 *
 * 시트 관계 → `xl/drawings/drawingN.xml`의 `twoCellAnchor`/`oneCellAnchor`/`absoluteAnchor`와
 * 도형(`pic`/`graphicFrame`/`sp`/…) → 그리기 관계 → `xl/media/*` 미디어 파트를 읽는다.
 * 읽기 전용 — 파트·관계·바이트를 바꾸지 않는다. 바이트는 세션 `readMediaPart(targetPartName)`로
 * 읽는다(래스터 MIME 허용 + 크기 상한).
 */
import { strFromU8 } from 'fflate';

import { MAX_RASTER_MEDIA_PART_BYTES, rasterMimeTypeOf } from '@pkpilot0026/opc';

import type {
  SheetDrawingAnchorView,
  SheetDrawingPointView,
  SheetDrawingShapeView,
} from '@pkpilot0026/contracts';

import { splitRootChildren, type TopBlock } from './worksheet-blocks.js';

interface DrawingRel {
  readonly id: string;
  readonly type: string;
  readonly target: string;
}

function decodeEntities(input: string): string {
  return input
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec: string) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function readAttr(tag: string, name: string): string | undefined {
  const pattern = new RegExp(`(?:^|[\\s<])(?:[\\w.-]+:)?${name.replace(/^r:/, '')}\\s*=\\s*"([^"]*)"`);
  const doubleQuoted = pattern.exec(tag);
  if (doubleQuoted !== null) return decodeEntities(doubleQuoted[1] ?? '');
  const singlePattern = new RegExp(`(?:^|[\\s<])(?:[\\w.-]+:)?${name.replace(/^r:/, '')}\\s*=\\s*'([^']*)'`);
  const singleQuoted = singlePattern.exec(tag);
  if (singleQuoted !== null) return decodeEntities(singleQuoted[1] ?? '');
  return undefined;
}

function relsPathOf(partName: string): string {
  const slash = partName.lastIndexOf('/');
  const dir = slash < 0 ? '' : partName.slice(0, slash + 1);
  const file = partName.slice(dir.length);
  return `${dir}_rels/${file}.rels`;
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

function readRels(parts: ReadonlyMap<string, Uint8Array>, partName: string): DrawingRel[] {
  const bytes = parts.get(relsPathOf(partName));
  if (bytes === undefined) return [];
  const xml = strFromU8(bytes);
  const out: DrawingRel[] = [];
  for (const match of xml.matchAll(/<Relationship\b[^>]*\/?>/g)) {
    const tag = match[0];
    if (/TargetMode\s*=\s*"External"/.test(tag)) continue;
    const id = readAttr(tag, 'Id');
    const type = readAttr(tag, 'Type');
    const target = readAttr(tag, 'Target');
    if (id === undefined || type === undefined || target === undefined) continue;
    out.push({ id, type, target });
  }
  return out;
}

function readPoint(blockXml: string, localName: 'from' | 'to'): SheetDrawingPointView | undefined {
  const pattern = new RegExp(`<((?:[A-Za-z_][\\w.-]*:)?)${localName}\\b[^>]*>([\\s\\S]*?)<\\/\\1${localName}>`);
  const match = pattern.exec(blockXml);
  if (match === null) return undefined;
  const inner = match[2] ?? '';
  const value = (name: string): number => {
    const found = new RegExp(`<(?:[A-Za-z_][\\w.-]*:)?${name}\\b[^>]*>([\\s\\S]*?)<\\/(?:[A-Za-z_][\\w.-]*:)?${name}>`).exec(inner);
    if (found === null) return 0;
    const parsed = Number((found[1] ?? '').trim());
    return Number.isFinite(parsed) ? parsed : 0;
  };
  return { col: value('col'), colOff: value('colOff'), row: value('row'), rowOff: value('rowOff') };
}

function readExt(blockXml: string): { cx: number; cy: number } | undefined {
  const found = /<(?:[A-Za-z_][\w.-]*:)?ext\b[^>]*\/?>/.exec(blockXml);
  if (found === null) return undefined;
  const cx = Number(readAttr(found[0], 'cx') ?? NaN);
  const cy = Number(readAttr(found[0], 'cy') ?? NaN);
  if (!Number.isFinite(cx) || !Number.isFinite(cy)) return undefined;
  return { cx, cy };
}

function readPos(blockXml: string): { x: number; y: number } | undefined {
  const found = /<(?:[A-Za-z_][\w.-]*:)?pos\b[^>]*\/?>/.exec(blockXml);
  if (found === null) return undefined;
  const x = Number(readAttr(found[0], 'x') ?? NaN);
  const y = Number(readAttr(found[0], 'y') ?? NaN);
  if (!Number.isFinite(x) || !Number.isFinite(y)) return undefined;
  return { x, y };
}

function readShapeMeta(block: TopBlock): { name: string | null; description: string | null } {
  const cNvPr = /<(?:[A-Za-z_][\w.-]*:)?cNvPr\b[^>]*\/?>/.exec(block.xml);
  if (cNvPr === null) return { name: null, description: null };
  return {
    name: readAttr(cNvPr[0], 'name') ?? null,
    description: readAttr(cNvPr[0], 'descr') ?? null,
  };
}

interface MediaResolution {
  readonly relId: string | null;
  readonly targetPartName: string | null;
  readonly contentType: string | null;
  readonly rasterMimeType: SheetDrawingShapeView['rasterMimeType'];
  readonly byteLength: number | null;
  readonly renderable: boolean;
  readonly unsupportedReason?: string;
}

function resolveRel(
  relId: string | null,
  drawingPart: string,
  drawingRels: readonly DrawingRel[],
  parts: ReadonlyMap<string, Uint8Array>,
  contentTypeOf: (partName: string) => string | null,
): MediaResolution {
  if (relId === null || relId === '') {
    return { relId: null, targetPartName: null, contentType: null, rasterMimeType: null, byteLength: null, renderable: false, unsupportedReason: 'noRelation' };
  }
  const rel = drawingRels.find((entry) => entry.id === relId);
  if (rel === undefined) {
    return { relId, targetPartName: null, contentType: null, rasterMimeType: null, byteLength: null, renderable: false, unsupportedReason: 'missingRelation' };
  }
  const baseDir = drawingPart.slice(0, drawingPart.lastIndexOf('/') + 1);
  const target = resolveTarget(baseDir, rel.target);
  const bytes = parts.get(target);
  if (bytes === undefined) {
    return { relId, targetPartName: target, contentType: null, rasterMimeType: null, byteLength: null, renderable: false, unsupportedReason: 'missingPart' };
  }
  const contentType = contentTypeOf(target);
  const rasterMimeType = rasterMimeTypeOf(contentType);
  if (rasterMimeType === null) {
    return { relId, targetPartName: target, contentType, rasterMimeType: null, byteLength: bytes.length, renderable: false, unsupportedReason: 'nonRaster' };
  }
  if (bytes.length > MAX_RASTER_MEDIA_PART_BYTES) {
    return { relId, targetPartName: target, contentType, rasterMimeType, byteLength: bytes.length, renderable: false, unsupportedReason: 'tooLarge' };
  }
  return { relId, targetPartName: target, contentType, rasterMimeType, byteLength: bytes.length, renderable: true };
}

function readShapesInAnchor(
  anchorBlock: TopBlock,
  drawingPart: string,
  drawingRels: readonly DrawingRel[],
  parts: ReadonlyMap<string, Uint8Array>,
  contentTypeOf: (partName: string) => string | null,
): SheetDrawingShapeView[] {
  const inner = splitRootChildren(anchorBlock.xml, anchorBlock.localName)?.blocks ?? [];
  const shapes: SheetDrawingShapeView[] = [];
  for (const child of inner) {
    switch (child.localName) {
      case 'pic': {
        const meta = readShapeMeta(child);
        const blip = /<(?:[A-Za-z_][\w.-]*:)?blip\b[^>]*\/?>/.exec(child.xml);
        const relId = blip === null ? null : readAttr(blip[0], 'embed') ?? readAttr(blip[0], 'r:embed') ?? null;
        const media = resolveRel(relId, drawingPart, drawingRels, parts, contentTypeOf);
        shapes.push({ kind: 'picture', ...meta, ...media });
        break;
      }
      case 'graphicFrame': {
        const meta = readShapeMeta(child);
        const chart = /<(?:[A-Za-z_][\w.-]*:)?chart\b[^>]*\/?>/.exec(child.xml);
        if (chart !== null) {
          const relId = readAttr(chart[0], 'id') ?? readAttr(chart[0], 'r:id') ?? null;
          const media = resolveRel(relId, drawingPart, drawingRels, parts, contentTypeOf);
          shapes.push({ kind: 'chart', ...meta, ...media, renderable: false, unsupportedReason: 'chartNotRendered' });
        } else if (/<(?:[A-Za-z_][\w.-]*:)?tbl\b/.test(child.xml)) {
          shapes.push({ kind: 'table', ...meta, relId: null, targetPartName: null, contentType: null, rasterMimeType: null, byteLength: null, renderable: false, unsupportedReason: 'tableNotRendered' });
        } else if (/<dgm:|diagram/.test(child.xml)) {
          shapes.push({ kind: 'diagram', ...meta, relId: null, targetPartName: null, contentType: null, rasterMimeType: null, byteLength: null, renderable: false, unsupportedReason: 'diagramNotRendered' });
        } else {
          shapes.push({ kind: 'other', ...meta, relId: null, targetPartName: null, contentType: null, rasterMimeType: null, byteLength: null, renderable: false, unsupportedReason: 'graphicFrameUnmodeled' });
        }
        break;
      }
      case 'sp': {
        const meta = readShapeMeta(child);
        shapes.push({ kind: 'shape', ...meta, relId: null, targetPartName: null, contentType: null, rasterMimeType: null, byteLength: null, renderable: false, unsupportedReason: 'vectorShapeNotRendered' });
        break;
      }
      case 'cxnSp': {
        const meta = readShapeMeta(child);
        shapes.push({ kind: 'connector', ...meta, relId: null, targetPartName: null, contentType: null, rasterMimeType: null, byteLength: null, renderable: false, unsupportedReason: 'vectorShapeNotRendered' });
        break;
      }
      case 'grpSp': {
        const meta = readShapeMeta(child);
        // 그룹 안 그림은 그룹 변환(off/ext/chOff/chExt)을 풀지 않으면 위치가 틀린다 — 명시 미지원.
        for (const match of child.xml.matchAll(/<(?:[A-Za-z_][\w.-]*:)?blip\b[^>]*\/?>/g)) {
          const relId = readAttr(match[0], 'embed') ?? readAttr(match[0], 'r:embed') ?? null;
          const media = resolveRel(relId, drawingPart, drawingRels, parts, contentTypeOf);
          shapes.push({ kind: 'picture', ...meta, ...media, renderable: false, unsupportedReason: 'groupedShape', grouped: true });
        }
        if (!/blip\b/.test(child.xml)) {
          shapes.push({ kind: 'group', ...meta, relId: null, targetPartName: null, contentType: null, rasterMimeType: null, byteLength: null, renderable: false, unsupportedReason: 'groupedShape', grouped: true });
        }
        break;
      }
      default:
        break;
    }
  }
  return shapes;
}

export interface ReadSheetDrawingsInput {
  readonly parts: ReadonlyMap<string, Uint8Array>;
  readonly contentTypeOf: (partName: string) => string | null;
  readonly sheetPartName: string;
}

/** 시트의 그리기 앵커 목록을 읽는다(그리기 파트가 없으면 빈 배열). */
export function readSheetDrawings(input: ReadSheetDrawingsInput): SheetDrawingAnchorView[] {
  const { parts, contentTypeOf, sheetPartName } = input;
  const sheetRels = readRels(parts, sheetPartName);
  const drawingRelsList = sheetRels.filter((rel) => rel.type.endsWith('/drawing'));
  const out: SheetDrawingAnchorView[] = [];
  const sheetDir = sheetPartName.slice(0, sheetPartName.lastIndexOf('/') + 1);
  for (const drawingRel of drawingRelsList) {
    const drawingPart = resolveTarget(sheetDir, drawingRel.target);
    const bytes = parts.get(drawingPart);
    if (bytes === undefined) continue;
    const drawingXml = strFromU8(bytes);
    const root = splitRootChildren(drawingXml, 'wsDr');
    if (root === null) continue;
    const drawingRels = readRels(parts, drawingPart);
    for (const block of root.blocks) {
      if (block.localName !== 'twoCellAnchor' && block.localName !== 'oneCellAnchor' && block.localName !== 'absoluteAnchor') continue;
      const openMatch = /^<[^>]*>/.exec(block.xml);
      const openTag = openMatch?.[0] ?? '';
      const editAs = readAttr(openTag, 'editAs');
      const from = readPoint(block.xml, 'from');
      const to = block.localName === 'twoCellAnchor' ? readPoint(block.xml, 'to') : undefined;
      const ext = block.localName === 'oneCellAnchor' ? readExt(block.xml) : undefined;
      const pos = block.localName === 'absoluteAnchor' ? readPos(block.xml) : undefined;
      const shapes = readShapesInAnchor(block, drawingPart, drawingRels, parts, contentTypeOf);
      out.push({
        kind: block.localName,
        partName: drawingPart,
        ...(editAs === undefined ? {} : { editAs }),
        ...(from === undefined ? {} : { from }),
        ...(to === undefined ? {} : { to }),
        ...(ext === undefined ? {} : { ext }),
        ...(pos === undefined ? {} : { pos }),
        shapes,
      });
    }
  }
  return out;
}
