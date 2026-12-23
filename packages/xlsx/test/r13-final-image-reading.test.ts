/**
 * R1.3 FINAL additive 읽기 계약 — XLSX 그림 앵커·래스터 미디어 읽기 회귀.
 *
 *  - `xlsx.sheet.read`의 optional `drawings[]`: anchor(from/to/ext)·그림 targetPartName·렌더 가능 판정.
 *  - 세션 `readMediaPart`: 래스터 MIME 허용 + 크기 상한 + 원본 무변경(no-op export 바이트 동일).
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import {
  MAX_RASTER_MEDIA_PART_BYTES,
  readRasterMediaPart,
  rasterMimeTypeOf,
  decodeBase64,
} from '@pkpilot0026/opc';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';
import { createWorkbook, writeXlsxBrowser } from '@pkpilot0026/xlsx';

const fixture = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../fixtures/xlsx/${name}`, import.meta.url))));

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let index = 0; index < a.length; index += 1) if (a[index] !== b[index]) return false;
  return true;
}

describe('R1.3 FINAL XLSX 이미지 읽기 계약', () => {
  it('09-images: sheet.read가 oneCellAnchor·from·ext와 렌더 가능 picture targetPartName을 돌려준다', async () => {
    const doc = XlsxDocument.open(fixture('golden/09-images.xlsx'), { documentId: 'r13f-img-xlsx' });
    const read = await doc.execute<{
      drawings?: Array<{
        kind: string;
        partName: string;
        from?: { col: number; row: number; colOff: number; rowOff: number };
        ext?: { cx: number; cy: number };
        shapes: Array<{ kind: string; targetPartName: string | null; rasterMimeType: string | null; renderable: boolean; name: string | null }>;
      }>;
    }>({ functionId: 'xlsx.sheet.read', request: { sheet: '그림' } });
    expect(read.ok).toBe(true);
    if (!read.ok) return;
    const drawings = read.value.drawings ?? [];
    expect(drawings).toHaveLength(3);
    expect(drawings[0]).toMatchObject({
      kind: 'oneCellAnchor',
      partName: 'xl/drawings/drawing1.xml',
      from: { col: 0, colOff: 0, row: 2, rowOff: 0 },
      ext: { cx: 609600, cy: 609600 },
    });
    expect(drawings[0]?.shapes[0]).toMatchObject({
      kind: 'picture',
      name: 'Image 1',
      targetPartName: 'xl/media/image1.png',
      rasterMimeType: 'image/png',
      renderable: true,
    });
    expect(drawings.map((entry) => entry.shapes[0]?.targetPartName)).toEqual([
      'xl/media/image1.png',
      'xl/media/image2.png',
      'xl/media/image3.png',
    ]);
  });

  it('그리기 없는 시트의 sheet.read에는 drawings가 없다', async () => {
    const doc = XlsxDocument.open(fixture('golden/01-minimal.xlsx'), { documentId: 'r13f-img-none' });
    const read = await doc.execute<{ drawings?: unknown[] }>({ functionId: 'xlsx.sheet.read', request: { sheet: 'Sheet1' } });
    expect(read.ok).toBe(true);
    if (read.ok) expect(read.value.drawings).toBeUndefined();
  });

  it('readMediaPart: 래스터 바이트를 base64로 돌려주고 원본·no-op export를 바꾸지 않는다', async () => {
    const input = fixture('golden/09-images.xlsx');
    const doc = XlsxDocument.open(input, { documentId: 'r13f-img-read' });
    const media = await doc.readMediaPart('xl/media/image1.png');
    expect(media.ok).toBe(true);
    if (!media.ok) return;
    expect(media.value).toMatchObject({ partName: 'xl/media/image1.png', contentType: 'image/png', mimeType: 'image/png' });
    expect(media.value.byteLength).toBeGreaterThan(0);
    const bytes = decodeBase64(media.value.dataBase64);
    expect(bytes.length).toBe(media.value.byteLength);
    // PNG 시그니처.
    expect(Array.from(bytes.slice(0, 4))).toEqual([0x89, 0x50, 0x4e, 0x47]);
    // 읽기는 리비전·export 바이트를 바꾸지 않는다(no-op).
    const exported = await doc.export();
    expect(sameBytes(exported, input)).toBe(true);
  });

  it('readMediaPart: 비래스터·누락·잘못된 이름은 명시 실패한다', async () => {
    const doc = XlsxDocument.open(fixture('golden/09-images.xlsx'), { documentId: 'r13f-img-fail' });
    const xml = await doc.readMediaPart('xl/workbook.xml');
    expect(xml.ok).toBe(false);
    if (!xml.ok) {
      expect(xml.error.code).toBe('UNSUPPORTED_FEATURE');
      expect(xml.error.details).toMatchObject({ reason: 'non-raster-media' });
    }
    const missing = await doc.readMediaPart('xl/media/nope.png');
    expect(missing.ok).toBe(false);
    if (!missing.ok) expect(missing.error.code).toBe('PART_NOT_FOUND');
    const traversal = await doc.readMediaPart('../xl/media/image1.png');
    expect(traversal.ok).toBe(false);
    if (!traversal.ok) expect(traversal.error.code).toBe('INVALID_REQUEST');
  });

  it('공용 래스터 규칙: MIME 별칭·허용 밖·크기 상한', () => {
    expect(rasterMimeTypeOf('image/jpeg')).toBe('image/jpeg');
    expect(rasterMimeTypeOf('image/jpg')).toBe('image/jpeg');
    expect(rasterMimeTypeOf('image/webp')).toBe('image/webp');
    expect(rasterMimeTypeOf('image/x-ms-bmp')).toBe('image/bmp');
    expect(rasterMimeTypeOf('image/svg+xml')).toBeNull();
    expect(rasterMimeTypeOf('image/x-emf')).toBeNull();
    expect(rasterMimeTypeOf(null)).toBeNull();

    const parts = new Map<string, Uint8Array>();
    parts.set('xl/media/big.png', new Uint8Array(MAX_RASTER_MEDIA_PART_BYTES + 1));
    parts.set('xl/media/ok.png', new Uint8Array([0x89, 0x50, 0x4e, 0x47]));
    const source = { parts, contentTypeOf: (name: string) => (name.endsWith('.png') ? 'image/png' : null) };
    const tooLarge = readRasterMediaPart(source, 'xl/media/big.png');
    expect(tooLarge.ok).toBe(false);
    if (!tooLarge.ok) {
      expect(tooLarge.code).toBe('LIMIT_EXCEEDED');
      expect(tooLarge.reason).toBe('media-part-too-large');
    }
    const ok = readRasterMediaPart(source, 'xl/media/ok.png');
    expect(ok.ok).toBe(true);
    if (ok.ok) expect(decodeBase64(ok.dataBase64).length).toBe(4);
  });

  it('기본 워크북 시트 읽기 응답 모양은 그대로다(drawings 없는 경우 기존 필드만)', async () => {
    const bytes = writeXlsxBrowser(createWorkbook({ sheets: [{ name: 'S', rows: [[{ value: 'a' }]] }] }));
    const doc = XlsxDocument.open(bytes, { documentId: 'r13f-img-shape' });
    const read = await doc.execute<Record<string, unknown>>({ functionId: 'xlsx.sheet.read', request: { sheet: 'S' } });
    expect(read.ok).toBe(true);
    if (read.ok) expect(Object.keys(read.value).sort()).toEqual(['address', 'rows', 'sheet']);
  });
});
