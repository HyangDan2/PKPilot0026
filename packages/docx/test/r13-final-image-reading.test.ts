/**
 * R1.3 FINAL additive 읽기 계약 — DOCX drawing 런 ↔ images[] 연결(imageOrdinal/ordinal) + readMediaPart.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { unzipMap } from '@pkpilot0026/opc';

import { DocxDocument } from '../src/document.js';

const fixture = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../fixtures/docx/${name}`, import.meta.url))));

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let index = 0; index < a.length; index += 1) if (a[index] !== b[index]) return false;
  return true;
}

/** Futaba D1 재현: 텍스트 상자(wps) 안에 그림 1개(중첩 w:drawing, rId10=JPEG) + 본문 그림 2개(04-image). */
const TEXTBOX_NESTED_PARAGRAPH =
  '<w:p><w:r><w:drawing>' +
  '<wp:anchor xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
  '<wp:extent cx="1828800" cy="914400"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="10" name="TextBox 1"/><wp:cNvGraphicFramePr/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingShape">' +
  '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>' +
  '<wps:txbx><w:txbxContent><w:p><w:r><w:drawing>' +
  '<wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="11" name="Nested Pic"/><wp:cNvGraphicFramePr/>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="nested-photo.jpg"/><pic:cNvPicPr/></pic:nvPicPr>' +
  '<pic:blipFill><a:blip r:embed="rId10"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic>' +
  '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>' +
  '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>';

function d1Docx(): Uint8Array {
  const zipped = unzipSync(fixture('golden/04-image.docx'));
  const xml = new TextDecoder().decode(zipped['word/document.xml']!);
  const anchor = xml.indexOf('<w:p><w:r><w:t>아래 두 그림은');
  if (anchor < 0) throw new Error('04-image 기준 문단을 찾지 못했다');
  const inserted = xml.slice(0, anchor) + TEXTBOX_NESTED_PARAGRAPH + xml.slice(anchor);
  zipped['word/document.xml'] = new TextEncoder().encode(inserted);
  return zipSync(zipped);
}

describe('R1.3 FINAL DOCX 이미지 읽기 계약', () => {
  it('04-image: drawing 런의 imageOrdinal이 images[].ordinal과 1:1로 연결되고 inline 크기·래스터 판정이 있다', async () => {
    const doc = DocxDocument.open(fixture('golden/04-image.docx'), { documentId: 'r13f-img-docx' });
    const result = await doc.execute<{
      paragraphs: Array<{ index: number; runs: Array<{ kind: string; imageOrdinal?: number }> }>;
      images: Array<{
        ordinal: number;
        relId: string;
        targetPartName: string | null;
        contentType: string | null;
        byteLength: number;
        rasterMimeType: string | null;
        renderable: boolean;
        widthEmu: number | null;
        heightEmu: number | null;
        anchor: { type: string };
      }>;
    }>({ functionId: 'docx.render.inspect', request: { include: ['paragraphs', 'images'] } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.images.length).toBeGreaterThanOrEqual(2);
    const drawingRuns = result.value.paragraphs.flatMap((paragraph) =>
      paragraph.runs.filter((run) => run.kind === 'drawing').map((run) => ({ paragraph: paragraph.index, ordinal: run.imageOrdinal })),
    );
    expect(drawingRuns.length).toBe(result.value.images.length);
    for (const run of drawingRuns) {
      expect(run.ordinal).toBeTypeOf('number');
      const image = result.value.images.find((entry) => entry.ordinal === run.ordinal);
      expect(image).toBeDefined();
      expect(image?.anchor.type).toBe('inline');
      expect(image?.renderable).toBe(true);
      expect(image?.byteLength).toBeGreaterThan(0);
      expect(image?.widthEmu).toBeGreaterThan(0);
      expect(image?.heightEmu).toBeGreaterThan(0);
    }
    expect(result.value.images[0]).toMatchObject({
      ordinal: 0,
      targetPartName: 'word/media/image1.png',
      contentType: 'image/png',
      rasterMimeType: 'image/png',
      renderable: true,
    });
    expect(result.value.images[1]).toMatchObject({
      ordinal: 1,
      targetPartName: 'word/media/image2.jpg',
      rasterMimeType: 'image/jpeg',
      renderable: true,
    });
  });

  it('D1 중첩 drawing: 텍스트 상자는 renderable:false(unsupportedShape)로 명시되고 본문 그림 2개의 imageOrdinal·대상이 정확하다', async () => {
    const input = d1Docx();
    const doc = DocxDocument.open(input, { documentId: 'r13f-d1-textbox' });
    const result = await doc.execute<{
      paragraphs: Array<{ index: number; runs: Array<{ index: number; kind: string; imageOrdinal?: number }> }>;
      images: Array<{
        ordinal: number;
        relId: string;
        targetPartName: string | null;
        contentType: string | null;
        byteLength: number;
        rasterMimeType: string | null;
        renderable: boolean;
        unsupportedReason?: string;
        docPr: { id: number; name: string };
        anchor: { type: string };
      }>;
    }>({ functionId: 'docx.render.inspect', request: { include: ['paragraphs', 'images'] } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;

    // 최상위 w:drawing 3건: [0] 텍스트 상자(명시 미지원), [1] Picture 1(PNG), [2] Picture 2(JPEG).
    // 중첩 그림(Nested Pic, rId10)은 따로 목록에 들어오지 않고 바깥 텍스트 상자에 잘못 짝지어지지 않는다.
    expect(result.value.images).toHaveLength(3);
    expect(result.value.images[0]).toMatchObject({
      ordinal: 0,
      relId: '',
      targetPartName: null,
      contentType: null,
      byteLength: 0,
      rasterMimeType: null,
      renderable: false,
      unsupportedReason: 'unsupportedShape',
      docPr: { id: 10, name: 'TextBox 1' },
      anchor: { type: 'anchor' },
    });
    expect(result.value.images[1]).toMatchObject({
      ordinal: 1,
      relId: 'rId9',
      targetPartName: 'word/media/image1.png',
      contentType: 'image/png',
      rasterMimeType: 'image/png',
      renderable: true,
      docPr: { id: 1, name: 'Picture 1' },
      anchor: { type: 'inline' },
    });
    expect(result.value.images[2]).toMatchObject({
      ordinal: 2,
      relId: 'rId10',
      targetPartName: 'word/media/image2.jpg',
      contentType: 'image/jpeg',
      rasterMimeType: 'image/jpeg',
      renderable: true,
      docPr: { id: 2, name: 'Picture 2' },
      anchor: { type: 'inline' },
    });
    expect(result.value.images.some((image) => image.docPr.name === 'Nested Pic')).toBe(false);

    // 문단 런의 imageOrdinal은 같은 최상위 순회를 따른다: 텍스트 상자 런 → 0, 본문 그림 → 1·2.
    const drawingRuns = result.value.paragraphs.flatMap((paragraph) =>
      paragraph.runs
        .filter((run) => run.kind === 'drawing')
        .map((run) => ({ paragraph: paragraph.index, imageOrdinal: run.imageOrdinal, docPr: run.imageOrdinal === undefined ? undefined : result.value.images.find((image) => image.ordinal === run.imageOrdinal)?.docPr.name })),
    );
    expect(drawingRuns).toEqual([
      { paragraph: 1, imageOrdinal: 0, docPr: 'TextBox 1' },
      { paragraph: 3, imageOrdinal: 1, docPr: 'Picture 1' },
      { paragraph: 5, imageOrdinal: 2, docPr: 'Picture 2' },
    ]);

    // 실제 미디어 파트 바이트 매핑: ordinal 1 → image1.png, ordinal 2 → image2.jpg.
    const original = unzipMap(input);
    const img1 = await doc.readMediaPart(result.value.images[1]!.targetPartName!);
    const img2 = await doc.readMediaPart(result.value.images[2]!.targetPartName!);
    expect(img1.ok && img2.ok).toBe(true);
    if (!img1.ok || !img2.ok) return;
    expect(img1.value.mimeType).toBe('image/png');
    expect(img2.value.mimeType).toBe('image/jpeg');
    expect(new Uint8Array(Buffer.from(img1.value.dataBase64, 'base64'))).toEqual(original.get('word/media/image1.png'));
    expect(new Uint8Array(Buffer.from(img2.value.dataBase64, 'base64'))).toEqual(original.get('word/media/image2.jpg'));

    // no-op export 바이트 동일성.
    expect(sameBytes(await doc.export(), input)).toBe(true);
  });

  it('readMediaPart: images[].targetPartName 바이트를 읽고 no-op export 바이트는 원본과 같다', async () => {
    const input = fixture('golden/04-image.docx');
    const doc = DocxDocument.open(input, { documentId: 'r13f-img-docx-read' });
    const media = await doc.readMediaPart('word/media/image2.jpg');
    expect(media.ok).toBe(true);
    if (!media.ok) return;
    expect(media.value).toMatchObject({ partName: 'word/media/image2.jpg', mimeType: 'image/jpeg' });
    expect(media.value.byteLength).toBeGreaterThan(0);
    expect(sameBytes(await doc.export(), input)).toBe(true);
    const bad = await doc.readMediaPart('word/document.xml');
    expect(bad.ok).toBe(false);
    if (!bad.ok) expect(bad.error.details).toMatchObject({ reason: 'non-raster-media' });
  });
});
