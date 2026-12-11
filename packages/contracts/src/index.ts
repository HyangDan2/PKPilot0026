/**
 * `@pkpilot0026/contracts` — 문서 모델 계약 (PLACEHOLDER)
 *
 * WO-0000B 기준선에서는 Pickle A 소유 계약의 **자리만** 잡아 둔다.
 * 실제 계약 타입·검증기는 Gate A0에서 Pickle A가 올린다.
 * 이 파일에 계약을 확장하지 말고, Gate A0 산출물로 교체한다.
 *
 * 제약: DOM·Node.js `fs` 비의존 순수 TypeScript (Browser · Node · Tauri WebView 공용).
 */

/** R1.0이 다루는 오피스 포맷 식별자. */
export type DocumentFormat = 'xlsx' | 'pptx' | 'docx';

/** 포맷별 기본 컨테이너·미디어 타입 메타데이터. */
export interface FormatDescriptor {
  readonly format: DocumentFormat;
  /** OPC 컨테이너 확장자 (예: `.xlsx`). */
  readonly extension: `.${DocumentFormat}`;
  /** IANA 미디어 타입. */
  readonly mediaType: string;
}

export const FORMAT_DESCRIPTORS: Readonly<Record<DocumentFormat, FormatDescriptor>> = {
  xlsx: {
    format: 'xlsx',
    extension: '.xlsx',
    mediaType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  },
  pptx: {
    format: 'pptx',
    extension: '.pptx',
    mediaType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  },
  docx: {
    format: 'docx',
    extension: '.docx',
    mediaType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  },
};

/** WO-0000B 스캐폴드 식별자 — Gate A0에서 실제 계약 버전으로 대체된다. */
export const CONTRACTS_SCAFFOLD_VERSION = '0.0.0-scaffold' as const;
