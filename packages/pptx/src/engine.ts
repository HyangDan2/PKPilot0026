/**
 * PPTX 엔진 표면 — 계약 `OfficeEngine` 바인딩.
 *
 * 생성(`create`)은 이 엔트리에 없다. 생성 라이브러리(pptxgenjs)를 순수 엔진 번들에
 * 끌어들이지 않기 위해 `@pkpilot0026/pptx/create`로 분리했다(WO-0000A A007 판정).
 */

import { CONTRACT_VERSION, type DocumentOpenOptions, type OfficeEngine } from '@pkpilot0026/contracts';

import { PptxDocument, type PptxOpenOptions } from './document.js';

export { PPTX_FUNCTION_IDS } from './schemas.js';

export { PPTX_CAPABILITY, PPTX_UNSUPPORTED } from './capability.js';

function toOpenOptions(options: DocumentOpenOptions | undefined): PptxOpenOptions {
  return {
    ...(options?.documentId ? { documentId: options.documentId } : {}),
    ...(options?.source ? { source: options.source } : {}),
    ...(options && options.validatePackage !== undefined ? { validatePackage: options.validatePackage } : {}),
  };
}

export const pptxEngine: OfficeEngine = {
  format: 'pptx',
  contractVersion: CONTRACT_VERSION,
  async open(input: Uint8Array, options?: DocumentOpenOptions) {
    return PptxDocument.open(input, toOpenOptions(options));
  },
};
