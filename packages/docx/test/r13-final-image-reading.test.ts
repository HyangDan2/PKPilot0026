/**
 * R1.3 FINAL additive 읽기 계약 — DOCX drawing 런 ↔ images[] 연결(imageOrdinal/ordinal) + readMediaPart.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { DocxDocument } from '../src/document.js';

const fixture = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../fixtures/docx/${name}`, import.meta.url))));

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let index = 0; index < a.length; index += 1) if (a[index] !== b[index]) return false;
  return true;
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
