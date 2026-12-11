/**
 * DOCX 엔진 표면 — 계약 `OfficeEngine` 바인딩.
 * 생성은 `@pkpilot0026/docx/create`(생성 라이브러리 분리, WO-0000A A007).
 */

import {
  CONTRACT_VERSION,
  type Capability,
  type DocumentOpenOptions,
  type OfficeEngine,
  type UnsupportedHandling,
} from '@pkpilot0026/contracts';

import { DocxDocument, type DocxOpenOptions } from './document.js';

export const DOCX_FUNCTION_IDS = ['docx.text.set'] as const;

export const DOCX_CAPABILITY: Capability = {
  documentFormats: ['docx'],
  supports: [
    { feature: 'text.run', status: 'supported', note: '문단·표 셀 런 텍스트 치환' },
    { feature: 'headerFooter.text', status: 'supported', note: '파트 이름으로 머리글/바닥글 런 지정' },
  ],
  preserves: [
    { feature: 'style.definition', status: 'preserved-untouched' },
    { feature: 'numbering.definition', status: 'preserved-untouched' },
    { feature: 'media.image', status: 'preserved-untouched' },
    { feature: 'footnote.text', status: 'preserved-untouched' },
    { feature: 'customXml.item', status: 'preserved-untouched' },
    { feature: 'macro.vbaProject', status: 'preserved-untouched', note: '실행하지 않고 식별만 한다' },
  ],
  preservation: 'byte-preserving',
  idempotent: true,
  requiresFullParse: false,
  creates: true,
};

export const DOCX_UNSUPPORTED: UnsupportedHandling = {
  policy: 'preserve-and-report',
  known: [
    'style.edit',
    'numbering.edit',
    'image.replace',
    'table.structure',
    'section.pageLayout',
    'comment.text',
  ],
  reportIn: 'meta.unsupported',
};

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
