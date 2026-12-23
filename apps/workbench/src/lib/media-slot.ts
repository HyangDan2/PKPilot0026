/**
 * R1.3 FINAL B — 이미지 실렌더링 슬롯의 미디어 로더(읽기 전용).
 *
 * A 엔진의 additive 읽기 계약 `DocumentSession.readMediaPart(partName)`(R1.3 FINAL)만 사용한다.
 * - 허용: 래스터 5종(png/jpeg/gif/bmp/webp) · 파트당 8 MiB 상한은 엔진이 강제한다.
 * - 화면은 `data:${mimeType};base64,${dataBase64}`를 그대로 `<img src>`에 쓴다(외부 fetch·업로드 없음).
 * - 상한·비래스터·누락은 사유 코드로 돌려주고 UI가 명시 배지로 표시한다.
 * - 쓰기·저장·리비전에 영향 0(엔진 읽기 전용 경로).
 */
import type { RasterMediaPartView } from '@pkpilot0026/contracts';

export const MAX_TOTAL_IMAGE_BYTES = 32 * 1024 * 1024;

export type MediaFailureReason =
  | 'missing'
  | 'unsupported-type'
  | 'too-large'
  | 'total-limit'
  | 'read-error'
  | 'not-supported';

export interface LoadedMedia {
  readonly partName: string;
  readonly mime: string;
  /** `data:${mimeType};base64,${dataBase64}` — 그대로 `<img src>`에 쓴다. */
  readonly url: string;
  readonly bytes: number;
  readonly alt?: string;
}

export interface MediaSlotResult {
  readonly media: ReadonlyMap<string, LoadedMedia>;
  readonly failures: ReadonlyMap<string, MediaFailureReason>;
}

/** `DocumentSession.readMediaPart`를 가진 문서 어댑터(PPTX·DOCX·XLSX 공통). */
export interface MediaReader {
  readonly readMediaPart?: (partName: string) => Promise<
    | { readonly ok: true; readonly value: RasterMediaPartView }
    | {
        readonly ok: false;
        readonly error: { readonly code: string; readonly message: string; readonly details?: Record<string, unknown> | null };
      }
  >;
}

export interface MediaRequest {
  readonly partName: string;
  readonly contentType?: string | null;
  readonly alt?: string;
}

function failureFromError(error: { readonly code: string; readonly message: string; readonly details?: Record<string, unknown> | null }): MediaFailureReason {
  const reason = typeof error.details?.['reason'] === 'string' ? (error.details['reason'] as string) : '';
  if (reason === 'media-part-missing' || error.code === 'PART_NOT_FOUND') return 'missing';
  if (reason === 'non-raster-media' || error.code === 'UNSUPPORTED_FEATURE') return 'unsupported-type';
  if (reason === 'media-part-too-large' || error.code === 'LIMIT_EXCEEDED') return 'too-large';
  return 'read-error';
}

/**
 * 지정한 미디어 파트를 `readMediaPart`로 읽어 data URL 슬롯 맵으로 만든다.
 * 같은 파트를 여러 도형이 가리키면 한 번만 읽는다. 합계 32MiB 상한은 호출자(화면) 보호용.
 */
export async function loadMediaParts(reader: MediaReader, requests: ReadonlyArray<MediaRequest>): Promise<MediaSlotResult> {
  const media = new Map<string, LoadedMedia>();
  const failures = new Map<string, MediaFailureReason>();
  const unique = new Map<string, MediaRequest>();
  for (const request of requests) {
    if (request.partName === '') continue;
    if (!unique.has(request.partName)) unique.set(request.partName, request);
  }
  if (unique.size === 0) return { media, failures };
  if (reader.readMediaPart === undefined) {
    for (const partName of unique.keys()) failures.set(partName, 'not-supported');
    return { media, failures };
  }
  let total = 0;
  for (const [partName, request] of unique) {
    try {
      const result = await reader.readMediaPart(partName);
      if (!result.ok) {
        failures.set(partName, failureFromError(result.error));
        continue;
      }
      const value = result.value;
      if (total + value.byteLength > MAX_TOTAL_IMAGE_BYTES) {
        failures.set(partName, 'total-limit');
        continue;
      }
      total += value.byteLength;
      media.set(partName, {
        partName,
        mime: value.mimeType,
        url: `data:${value.mimeType};base64,${value.dataBase64}`,
        bytes: value.byteLength,
        ...(request.alt === undefined ? {} : { alt: request.alt }),
      });
    } catch {
      failures.set(partName, 'read-error');
    }
  }
  return { media, failures };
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
    case 'not-supported':
      return '미디어 읽기 미지원';
    default:
      return '읽기 실패';
  }
}

/** A 엔진 additive `unsupportedReason`(inspect) → 사용자 문구. */
export function inspectUnsupportedLabel(reason: string | null | undefined): string {
  switch (reason) {
    case 'missingPart':
      return '미디어 파트 없음';
    case 'nonRaster':
      return '지원하지 않는 형식';
    case 'tooLarge':
      return '이미지 용량 초과';
    // R1.3 FINAL delta A — 텍스트 상자·그룹 등 그림 프레임이 아닌 도형(중첩 그림의 blip을 대신 쓰지 않는다).
    case 'unsupportedShape':
      return '지원하지 않는 도형(텍스트 상자 등)';
    default:
      return '미리보기 미지원';
  }
}
