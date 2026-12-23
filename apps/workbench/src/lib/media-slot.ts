/**
 * R1.3 Final B — 이미지 실렌더링 슬롯의 미디어 로더(읽기 전용).
 *
 * A 엔진의 `render.inspect`가 알려 준 `targetPartName`·`contentType`만 신뢰하고, 바이트는
 * 현재 열린 문서의 불변 내보내기(`doc.export()`) ZIP에서 해당 미디어 파트만 꺼내 쓴다.
 * - 허용: 래스터(png/jpeg/gif/bmp/webp)만. SVG·EMF·WMF 등 벡터/레거시는 표시하지 않고 명시 폴백.
 * - 상한: 이미지당 8MiB · 합계 32MiB. 초과·누락은 사유 코드로 돌려준다.
 * - `<img src=blob:...>`만 사용한다(외부 fetch·업로드·HTML 렌더링 없음). 쓰기/저장 무영향.
 */
import { strFromU8 } from 'fflate';
import { readZip } from '@pkpilot0026/xlsx';

import type { OfficeDocument } from './office';

export const MAX_IMAGE_BYTES = 8 * 1024 * 1024;
export const MAX_TOTAL_IMAGE_BYTES = 32 * 1024 * 1024;

const RASTER_MIME: Readonly<Record<string, string>> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  webp: 'image/webp',
};

const ALLOWED_MIME = new Set(Object.values(RASTER_MIME));

export type MediaFailureReason = 'missing' | 'unsupported-type' | 'too-large' | 'total-limit' | 'read-error';

export interface LoadedMedia {
  readonly partName: string;
  readonly mime: string;
  readonly url: string;
  readonly bytes: number;
  readonly alt?: string;
}

export interface MediaSlotResult {
  readonly media: ReadonlyMap<string, LoadedMedia>;
  readonly failures: ReadonlyMap<string, MediaFailureReason>;
}

/** 파트 이름의 확장자로 래스터 MIME을 고른다(없으면 null). */
export function rasterMimeForPart(partName: string): string | null {
  const match = /\.([a-z0-9]+)$/i.exec(partName);
  if (match === null) return null;
  return RASTER_MIME[(match[1] ?? '').toLowerCase()] ?? null;
}

/** inspect가 알려 준 contentType을 우선 신뢰하되, 래스터 화이트리스트만 허용한다. */
export function resolveRasterMime(contentType: string | null | undefined, partName: string): string | null {
  if (contentType !== null && contentType !== undefined && contentType.trim() !== '') {
    const normalized = contentType.split(';')[0]?.trim().toLowerCase() ?? '';
    if (ALLOWED_MIME.has(normalized)) return normalized;
    // 매크로·미디어 형식이 다른 알림은 확장자로도 허용하지 않는다 — 명시 폴백.
    return null;
  }
  return rasterMimeForPart(partName);
}

/**
 * 문서 내보내기 바이트에서 지정한 미디어 파트만 꺼내 `blob:` URL을 만든다.
 * 호출자는 돌려받은 URL을 다 쓰면 `revokeMediaUrls`로 해제해야 한다.
 */
export async function loadMediaParts(
  doc: OfficeDocument,
  requests: ReadonlyArray<{ readonly partName: string; readonly contentType?: string | null; readonly alt?: string }>,
): Promise<MediaSlotResult> {
  const media = new Map<string, LoadedMedia>();
  const failures = new Map<string, MediaFailureReason>();
  const unique = new Map<string, { readonly contentType?: string | null; readonly alt?: string }>();
  for (const request of requests) {
    if (request.partName === '') continue;
    if (!unique.has(request.partName)) unique.set(request.partName, request);
  }
  if (unique.size === 0) return { media, failures };

  let entries: ReadonlyArray<{ readonly name: string; readonly data: Uint8Array }>;
  try {
    const bytes = await doc.export();
    entries = readZip(bytes).entries;
  } catch {
    for (const partName of unique.keys()) failures.set(partName, 'read-error');
    return { media, failures };
  }
  const byName = new Map(entries.map((entry) => [entry.name, entry.data]));
  let total = 0;
  for (const [partName, request] of unique) {
    const mime = resolveRasterMime(request.contentType, partName);
    if (mime === null) {
      failures.set(partName, 'unsupported-type');
      continue;
    }
    const data = byName.get(partName);
    if (data === undefined) {
      failures.set(partName, 'missing');
      continue;
    }
    if (data.byteLength > MAX_IMAGE_BYTES) {
      failures.set(partName, 'too-large');
      continue;
    }
    if (total + data.byteLength > MAX_TOTAL_IMAGE_BYTES) {
      failures.set(partName, 'total-limit');
      continue;
    }
    total += data.byteLength;
    try {
      const url = URL.createObjectURL(new Blob([data as BlobPart], { type: mime }));
      media.set(partName, {
        partName,
        mime,
        url,
        bytes: data.byteLength,
        ...(request.alt === undefined ? {} : { alt: request.alt }),
      });
    } catch {
      failures.set(partName, 'read-error');
    }
  }
  return { media, failures };
}

export function revokeMediaUrls(result: MediaSlotResult | null): void {
  if (result === null) return;
  for (const entry of result.media.values()) {
    try {
      URL.revokeObjectURL(entry.url);
    } catch {
      /* 이미 해제됐거나 지원하지 않는 환경 — 무시 */
    }
  }
}

/** 실패 사유를 사용자 문구로 옮긴다(미지원은 숨기지 않고 명시한다). */
export function mediaFailureLabel(reason: MediaFailureReason): string {
  switch (reason) {
    case 'missing':
      return '미디어 파트 없음';
    case 'unsupported-type':
      return '지원하지 않는 형식';
    case 'too-large':
      return '이미지 용량 초과';
    case 'total-limit':
      return '전체 이미지 용량 초과';
    default:
      return '읽기 실패';
  }
}

/** PNG/JPEG 시그니처 확인 — 확장자만 바꾼 비이미지 바이트를 표시하지 않기 위한 최소 검사. */
export function sniffRasterSignature(data: Uint8Array): 'png' | 'jpeg' | 'gif' | 'bmp' | 'webp' | null {
  if (data.length >= 8 && data[0] === 0x89 && data[1] === 0x50 && data[2] === 0x4e && data[3] === 0x47) return 'png';
  if (data.length >= 3 && data[0] === 0xff && data[1] === 0xd8 && data[2] === 0xff) return 'jpeg';
  if (data.length >= 6 && data[0] === 0x47 && data[1] === 0x49 && data[2] === 0x46) return 'gif';
  if (data.length >= 2 && data[0] === 0x42 && data[1] === 0x4d) return 'bmp';
  if (data.length >= 12) {
    const riff = strFromU8(data.slice(0, 4));
    const webp = strFromU8(data.slice(8, 12));
    if (riff === 'RIFF' && webp === 'WEBP') return 'webp';
  }
  return null;
}
