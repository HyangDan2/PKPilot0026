/**
 * 렌더 전용 래스터 미디어 읽기 — R1.3 FINAL additive 읽기 계약의 공용 규칙.
 *
 * 원본·저장 관계를 바꾸지 않고, 화면이 실제로 그릴 수 있는 래스터 이미지만 돌려준다.
 * SVG·EMF·WMF 등 비래스터나 파트 크기 상한(8 MiB) 밖은 명시 실패한다.
 */
import { encodeBase64 } from './base64.js';

export const RASTER_MIME_TYPES = ['image/png', 'image/jpeg', 'image/gif', 'image/bmp', 'image/webp'] as const;
export type RasterMimeType = (typeof RASTER_MIME_TYPES)[number];

/** 파트 하나의 상한. 화면 렌더용으로 8 MiB까지만 읽는다. */
export const MAX_RASTER_MEDIA_PART_BYTES = 8 * 1024 * 1024;
/** 한 문서에서 화면이 읽는 미디어 총량 상한(권고 — 호출자 누적 판정용). */
export const MAX_RASTER_MEDIA_TOTAL_BYTES = 32 * 1024 * 1024;

const MIME_ALIASES: Readonly<Record<string, RasterMimeType>> = {
  'image/jpg': 'image/jpeg',
  'image/pjpeg': 'image/jpeg',
  'image/x-png': 'image/png',
  'image/x-ms-bmp': 'image/bmp',
  'image/x-bmp': 'image/bmp',
};

/** 콘텐츠 타입 → 허용 래스터 MIME. 허용 밖이면 null. */
export function rasterMimeTypeOf(contentType: string | null | undefined): RasterMimeType | null {
  if (contentType === null || contentType === undefined) return null;
  const normalized = contentType.split(';')[0]?.trim().toLowerCase() ?? '';
  if (normalized === '') return null;
  const alias = MIME_ALIASES[normalized];
  if (alias !== undefined) return alias;
  return (RASTER_MIME_TYPES as readonly string[]).includes(normalized) ? (normalized as RasterMimeType) : null;
}

export type RasterMediaFailureCode = 'INVALID_REQUEST' | 'PART_NOT_FOUND' | 'UNSUPPORTED_FEATURE' | 'LIMIT_EXCEEDED';

export type RasterMediaReadOutcome =
  | {
      readonly ok: true;
      readonly partName: string;
      readonly contentType: string;
      readonly mimeType: RasterMimeType;
      readonly byteLength: number;
      readonly dataBase64: string;
    }
  | {
      readonly ok: false;
      readonly code: RasterMediaFailureCode;
      readonly reason: string;
      readonly message: string;
    };

export interface RasterMediaSource {
  readonly parts: ReadonlyMap<string, Uint8Array>;
  readonly contentTypeOf: (partName: string) => string | null;
}

/** 패키지의 래스터 미디어 파트 하나를 렌더용으로 읽는다(읽기 전용). */
export function readRasterMediaPart(source: RasterMediaSource, partName: string): RasterMediaReadOutcome {
  if (
    typeof partName !== 'string' ||
    partName.length === 0 ||
    partName.startsWith('/') ||
    partName.includes('..') ||
    partName.includes('\\') ||
    partName.includes('\u0000')
  ) {
    return { ok: false, code: 'INVALID_REQUEST', reason: 'invalid-part-name', message: `파트 이름이 올바르지 않다: ${String(partName).slice(0, 80)}` };
  }
  const bytes = source.parts.get(partName);
  if (bytes === undefined) {
    return { ok: false, code: 'PART_NOT_FOUND', reason: 'media-part-missing', message: `${partName} 파트가 패키지에 없다` };
  }
  const contentType = source.contentTypeOf(partName) ?? '';
  const mimeType = rasterMimeTypeOf(contentType);
  if (mimeType === null) {
    return {
      ok: false,
      code: 'UNSUPPORTED_FEATURE',
      reason: 'non-raster-media',
      message: `${partName}(${contentType || '콘텐츠 타입 없음'})는 화면에 그리지 않는 비래스터 미디어다`,
    };
  }
  if (bytes.length > MAX_RASTER_MEDIA_PART_BYTES) {
    return {
      ok: false,
      code: 'LIMIT_EXCEEDED',
      reason: 'media-part-too-large',
      message: `${partName} ${bytes.length}바이트가 렌더 상한 ${MAX_RASTER_MEDIA_PART_BYTES}바이트를 넘는다`,
    };
  }
  return {
    ok: true,
    partName,
    contentType,
    mimeType,
    byteLength: bytes.length,
    dataBase64: encodeBase64(bytes),
  };
}
