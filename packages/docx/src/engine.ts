/**
 * DOCX 엔진 표면 — 계약 `OfficeEngine` 바인딩.
 * 생성은 `@pkpilot0026/docx/create`(생성 라이브러리 분리, WO-0000A A007).
 */

import { CONTRACT_VERSION, type DocumentOpenOptions, type OfficeEngine } from '@pkpilot0026/contracts';

import { DocxDocument, type DocxOpenOptions } from './document.js';

export { DOCX_CAPABILITY, DOCX_UNSUPPORTED } from './capability.js';

function toOpenOptions(options: DocumentOpenOptions | undefined): DocxOpenOptions {
  return {
    ...(options?.documentId ? { documentId: options.documentId } : {}),
    ...(options?.source ? { source: options.source } : {}),
    ...(options && options.validatePackage !== undefined ? { validatePackage: options.validatePackage } : {}),
  };
}

export const docxEngine: OfficeEngine = {
  format: 'docx',
  contractVersion: CONTRACT_VERSION,
  async open(input: Uint8Array, options?: DocumentOpenOptions) {
    return DocxDocument.open(input, toOpenOptions(options));
  },
};
