/**
 * XLSX 시트 이미지 교체(`xlsx.image.replace`) 및 삽입(`xlsx.image.insert`) — 패키지 외과 편집.
 *
 * `OoxmlPackage`의 파트·관계·`[Content_Types].xml`을 직접 갱신하므로:
 *  - 기존 시트 데이터·수식·서식·차트·다른 미디어 파트는 바이트 그대로 보존된다.
 *  - `DocumentKernel` 스냅샷으로 Undo/Redo·리비전·`changedParts`가 자동 정합된다.
 */
import { strFromU8, strToU8 } from 'fflate';

import { MAX_RASTER_MEDIA_PART_BYTES, OoxmlPackage, PackageError, decodeBase64, relsPartFor } from '@pkpilot0026/opc';

const DRAWING_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const DRAWING_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
const IMAGE_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export interface XlsxImageReplaceRequest {
  readonly partName: string;
  readonly dataBase64: string;
  readonly mimeType?: 'image/png' | 'image/jpeg';
}

export interface XlsxImageReplaceValue {
  readonly partName: string;
  readonly bytesBefore: number;
  readonly bytesAfter: number;
  readonly mimeType: 'image/png' | 'image/jpeg';
}

export interface XlsxImageInsertRequest {
  readonly sheet: string;
  readonly dataBase64: string;
  readonly mimeType?: 'image/png' | 'image/jpeg';
  readonly fromCol?: number;
  readonly fromRow?: number;
  readonly toCol?: number;
  readonly toRow?: number;
  readonly name?: string;
}

export interface XlsxImageInsertValue {
  readonly sheet: string;
  readonly partName: string;
  readonly drawingPartName: string;
  readonly mimeType: 'image/png' | 'image/jpeg';
  readonly bytesAfter: number;
}

function escapeXmlAttr(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function detectRasterMime(bytes: Uint8Array): { mimeType: 'image/png' | 'image/jpeg'; ext: 'png' | 'jpeg' } {
  if (
    bytes.length >= 8 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47 &&
    bytes[4] === 0x0d &&
    bytes[5] === 0x0a &&
    bytes[6] === 0x1a &&
    bytes[7] === 0x0a
  ) {
    return { mimeType: 'image/png', ext: 'png' };
  }
  if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return { mimeType: 'image/jpeg', ext: 'jpeg' };
  }
  throw new PackageError('UNSUPPORTED_VALUE', 'PNG 또는 JPEG 래스터 이미지만 지원한다');
}

function decodeAndValidateImage(
  dataBase64: string,
  expectedMime?: 'image/png' | 'image/jpeg',
): { bytes: Uint8Array; mimeType: 'image/png' | 'image/jpeg'; ext: 'png' | 'jpeg' } {
  const bytes = decodeBase64(dataBase64);
  if (bytes.length === 0) {
    throw new PackageError('INVALID_REQUEST', '이미지 바이트가 비어 있다');
  }
  if (bytes.length > MAX_RASTER_MEDIA_PART_BYTES) {
    throw new PackageError('LIMIT_EXCEEDED', `이미지 크기(${bytes.length}B)가 한도(${MAX_RASTER_MEDIA_PART_BYTES}B)를 넘는다`);
  }
  const detected = detectRasterMime(bytes);
  if (expectedMime !== undefined && expectedMime !== detected.mimeType) {
    throw new PackageError('INVALID_REQUEST', `mimeType(${expectedMime})이 실제 이미지 바이트(${detected.mimeType})와 다르다`);
  }
  return { bytes, ...detected };
}

function normalizeMime(mime: string | null | undefined): string | null {
  if (!mime) return null;
  const lower = mime.toLowerCase();
  return lower === 'image/jpg' ? 'image/jpeg' : lower;
}

function resolveRelativeTarget(baseDir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const stack: string[] = [];
  for (const segment of `${baseDir}${target}`.split('/')) {
    if (segment === '' || segment === '.') continue;
    if (segment === '..') stack.pop();
    else stack.push(segment);
  }
  return stack.join('/');
}

function nextNumberedPart(pkg: OoxmlPackage, prefix: string, suffix: string): string {
  let index = 1;
  while (pkg.has(`${prefix}${index}${suffix}`)) index += 1;
  return `${prefix}${index}${suffix}`;
}

function nextShapeIdInXml(xml: string): number {
  let max = 1;
  for (const match of xml.matchAll(/\bid="(\d+)"/g)) {
    const num = Number(match[1]);
    if (Number.isFinite(num) && num > max) max = num;
  }
  return max + 1;
}

function ensureWorksheetDrawingRef(sheetXml: string, relId: string): string {
  let xml = sheetXml;
  // `<worksheet ...>`에 `xmlns:r` 선언이 없으면 추가한다.
  if (!/<worksheet\b[^>]*\bxmlns:r=/.test(xml)) {
    xml = xml.replace(/<worksheet\b/, `<worksheet xmlns:r="${REL_NS}"`);
  }
  const drawingTag = `<drawing r:id="${escapeXmlAttr(relId)}"/>`;
  // SpreadsheetML 스키마 순서: drawing은 legacyDrawing, tableParts, extLst 앞에 와야 한다.
  const anchorOrder = /<(?:legacyDrawing|legacyDrawingHF|drawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b/;
  const match = anchorOrder.exec(xml);
  if (match !== null) {
    return `${xml.slice(0, match.index)}${drawingTag}${xml.slice(match.index)}`;
  }
  const closeIdx = xml.lastIndexOf('</worksheet>');
  if (closeIdx < 0) {
    throw new PackageError('INVALID_PACKAGE', '시트 XML에 </worksheet> 닫힘 태그가 없다');
  }
  return `${xml.slice(0, closeIdx)}${drawingTag}${xml.slice(closeIdx)}`;
}

/** 기존 `xl/media/*` 이미지 파트 바이트를 교체한다. MIME이 PNG⇄JPEG로 바뀌면 확장자·관계·ContentTypes도 갱신한다. */
export function replaceXlsxImage(pkg: OoxmlPackage, request: XlsxImageReplaceRequest): XlsxImageReplaceValue {
  const partName = request.partName.trim();
  if (!pkg.has(partName)) {
    throw new PackageError('PART_NOT_FOUND', `${partName} 파트가 없다`, { partName });
  }
  if (!partName.startsWith('xl/media/')) {
    throw new PackageError('UNSUPPORTED_FEATURE', `${partName}는 xl/media/* 이미지 파트가 아니다`, { partName });
  }
  const { bytes, mimeType, ext } = decodeAndValidateImage(request.dataBase64, request.mimeType);
  const bytesBefore = pkg.parts.get(partName)!.length;
  const currentMime = normalizeMime(pkg.contentTypeOf(partName));

  if (currentMime === mimeType) {
    pkg.setPart(partName, bytes);
    pkg.reindex();
    return { partName, bytesBefore, bytesAfter: bytes.length, mimeType };
  }

  // MIME이 PNG ⇄ JPEG로 바뀐 경우 새 확장자 파트를 만들고 drawing rels를 갱신한다.
  const baseNoExt = partName.replace(/\.[^/.]+$/, '');
  const candidate = `${baseNoExt}.${ext}`;
  const newPartName = candidate !== partName && !pkg.has(candidate)
    ? candidate
    : nextNumberedPart(pkg, 'xl/media/image', `.${ext}`);
  const newFileName = newPartName.slice('xl/media/'.length);

  pkg.registerDefault(ext, mimeType);
  pkg.setPart(newPartName, bytes);

  // 모든 drawing rels에서 이전 partName을 가리키는 Target을 새 파일로 바꾼다.
  for (const [entryName, entryBytes] of [...pkg.parts.entries()]) {
    if (!/^xl\/drawings\/_rels\/[^/]+\.rels$/.test(entryName)) continue;
    const relsXml = strFromU8(entryBytes);
    let changed = false;
    const updatedXml = relsXml.replace(/<Relationship\b[^>]*\/?>/g, (tag) => {
      if (/TargetMode="External"/.test(tag)) return tag;
      const targetMatch = /\bTarget="([^"]*)"/.exec(tag);
      if (targetMatch === null) return tag;
      const resolved = resolveRelativeTarget('xl/drawings/', targetMatch[1]!);
      if (resolved !== partName) return tag;
      changed = true;
      return tag.replace(/\bTarget="[^"]*"/, `Target="../media/${escapeXmlAttr(newFileName)}"`);
    });
    if (changed) {
      pkg.setXml(entryName, updatedXml);
    }
  }

  pkg.parts.delete(partName);
  pkg.reindex();
  return { partName: newPartName, bytesBefore, bytesAfter: bytes.length, mimeType };
}

/** 지정 시트에 새 래스터 이미지(PNG/JPEG)를 twoCellAnchor 그림으로 삽입한다. */
export function insertXlsxImage(
  pkg: OoxmlPackage,
  input: {
    readonly sheetName: string;
    readonly sheetPartName: string;
    readonly usedCols: number;
    readonly request: XlsxImageInsertRequest;
  },
): XlsxImageInsertValue {
  const { sheetName, sheetPartName, usedCols, request } = input;
  const { bytes, mimeType, ext } = decodeAndValidateImage(request.dataBase64, request.mimeType);

  const mediaPartName = nextNumberedPart(pkg, 'xl/media/image', `.${ext}`);
  const mediaFileName = mediaPartName.slice('xl/media/'.length);
  pkg.registerDefault(ext, mimeType);
  pkg.setPart(mediaPartName, bytes);

  const sheetDir = sheetPartName.slice(0, sheetPartName.lastIndexOf('/') + 1);
  const existingDrawingRel = pkg.relationshipsOf(sheetPartName).find((rel) => rel.type.endsWith('/drawing'));
  let drawingPartName: string | null = null;
  if (existingDrawingRel !== undefined) {
    const resolved = resolveRelativeTarget(sheetDir, existingDrawingRel.target);
    if (pkg.has(resolved)) drawingPartName = resolved;
  }

  if (drawingPartName === null) {
    drawingPartName = nextNumberedPart(pkg, 'xl/drawings/drawing', '.xml');
    const drawingFileName = drawingPartName.slice('xl/drawings/'.length);
    const emptyDrawingXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      `xmlns:r="${REL_NS}"></xdr:wsDr>`;
    pkg.setPart(drawingPartName, strToU8(emptyDrawingXml), DRAWING_CONTENT_TYPE);
    const drawingRel = pkg.addRelationship(sheetPartName, {
      type: DRAWING_REL_TYPE,
      target: `../drawings/${drawingFileName}`,
    });
    const sheetXml = pkg.xml(sheetPartName);
    const nextSheetXml = ensureWorksheetDrawingRef(sheetXml, drawingRel.id);
    pkg.setXml(sheetPartName, nextSheetXml);
  }

  const imgRel = pkg.addRelationship(drawingPartName, {
    type: IMAGE_REL_TYPE,
    target: `../media/${mediaFileName}`,
  });

  const drawingXml = pkg.xml(drawingPartName);
  const picId = nextShapeIdInXml(drawingXml);
  const picName = (request.name?.trim() || `Picture ${picId}`).slice(0, 128);
  const fromCol = request.fromCol ?? Math.min(Math.max(usedCols, 0), 12);
  const fromRow = request.fromRow ?? 0;
  const toCol = request.toCol !== undefined ? Math.max(request.toCol, fromCol + 1) : fromCol + 6;
  const toRow = request.toRow !== undefined ? Math.max(request.toRow, fromRow + 1) : fromRow + 14;
  // 기본 EMU 크기(표시 크기 힌트; Excel·Preview는 twoCellAnchor from/to로 배치)
  const cx = (toCol - fromCol) * 609_600;
  const cy = (toRow - fromRow) * 190_500;

  const anchorXml =
    '<xdr:twoCellAnchor>' +
    `<xdr:from><xdr:col>${fromCol}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${fromRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
    `<xdr:to><xdr:col>${toCol}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${toRow}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
    '<xdr:pic>' +
    `<xdr:nvPicPr><xdr:cNvPr id="${picId}" name="${escapeXmlAttr(picName)}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
    `<xdr:blipFill><a:blip r:embed="${escapeXmlAttr(imgRel.id)}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
    `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>` +
    '</xdr:pic>' +
    '<xdr:clientData/>' +
    '</xdr:twoCellAnchor>';

  let nextDrawingXml: string;
  const closeWsDr = drawingXml.lastIndexOf('</xdr:wsDr>');
  if (closeWsDr >= 0) {
    nextDrawingXml = `${drawingXml.slice(0, closeWsDr)}${anchorXml}${drawingXml.slice(closeWsDr)}`;
  } else if (/<xdr:wsDr\b[^>]*\/>/.test(drawingXml)) {
    nextDrawingXml = drawingXml.replace(/<xdr:wsDr\b([^>]*)\/>/, `<xdr:wsDr$1>${anchorXml}</xdr:wsDr>`);
  } else {
    throw new PackageError('INVALID_PACKAGE', `${drawingPartName}에 xdr:wsDr 루트가 없다`, { partName: drawingPartName });
  }

  // relsPart가 확실히 Content_Types에 등록되었는지 확인(addRelationship이 처리)
  void relsPartFor(drawingPartName);
  pkg.setXml(drawingPartName, nextDrawingXml);
  pkg.reindex();

  return {
    sheet: sheetName,
    partName: mediaPartName,
    drawingPartName,
    mimeType,
    bytesAfter: bytes.length,
  };
}
