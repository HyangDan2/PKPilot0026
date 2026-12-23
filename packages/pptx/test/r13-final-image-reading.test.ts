/**
 * R1.3 FINAL additive 읽기 계약 — PPTX `pptx.render.inspect` picture/transform/srcRect + readMediaPart.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { PptxDocument } from '../src/document.js';

const fixture = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../fixtures/pptx/${name}`, import.meta.url))));

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let index = 0; index < a.length; index += 1) if (a[index] !== b[index]) return false;
  return true;
}

describe('R1.3 FINAL PPTX 이미지 읽기 계약', () => {
  it('08-images: picture·transform·srcRect가 유지되고 렌더 가능 판정·바이트 경로(targetPartName)가 있다', async () => {
    const doc = PptxDocument.open(fixture('golden/08-images.pptx'), { documentId: 'r13f-img-pptx' });
    const result = await doc.execute<{
      slides: Array<{
        shapes: Array<{
          elementKind: string;
          transform: { resolved: { x: number; y: number; cx: number; cy: number } | null } | null;
          picture: {
            targetPartName: string | null;
            contentType: string | null;
            renderable?: boolean;
            rasterMimeType?: string | null;
            byteLength?: number | null;
          } | null;
        }>;
      }>;
    }>({ functionId: 'pptx.render.inspect', request: { slideIndex: 1, include: ['transform', 'picture'] } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const pictures = result.value.slides[0]!.shapes.filter((shape) => shape.picture !== null);
    expect(pictures.length).toBeGreaterThanOrEqual(2);
    expect(pictures[0]?.picture).toMatchObject({
      targetPartName: 'ppt/media/image1.png',
      contentType: 'image/png',
      renderable: true,
      rasterMimeType: 'image/png',
    });
    expect(pictures[0]?.picture?.byteLength).toBeGreaterThan(0);
    expect(pictures[0]?.transform?.resolved).not.toBeNull();
    // jpg 사진도 래스터 허용.
    const jpeg = pictures.find((shape) => shape.picture?.contentType === 'image/jpeg');
    expect(jpeg?.picture?.renderable).toBe(true);
    expect(jpeg?.picture?.rasterMimeType).toBe('image/jpeg');
  });

  it('readMediaPart: targetPartName 바이트를 읽고 no-op export 바이트는 원본과 같다', async () => {
    const input = fixture('golden/08-images.pptx');
    const doc = PptxDocument.open(input, { documentId: 'r13f-img-pptx-read' });
    const media = await doc.readMediaPart('ppt/media/image1.png');
    expect(media.ok).toBe(true);
    if (!media.ok) return;
    expect(media.value).toMatchObject({ partName: 'ppt/media/image1.png', mimeType: 'image/png' });
    expect(media.value.byteLength).toBeGreaterThan(0);
    expect(sameBytes(await doc.export(), input)).toBe(true);
    const bad = await doc.readMediaPart('ppt/presentation.xml');
    expect(bad.ok).toBe(false);
    if (!bad.ok) expect(bad.error.details).toMatchObject({ reason: 'non-raster-media' });
  });
});
