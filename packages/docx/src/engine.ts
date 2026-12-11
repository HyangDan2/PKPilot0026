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

export const DOCX_CAPABILITY: Capability = {
  documentFormats: ['docx'],
  supports: [
    { feature: 'text.run', status: 'supported', note: '문단·표 셀 런 텍스트 치환' },
    { feature: 'paragraph.insert', status: 'supported', note: '본문 직계 문단 삽입(스타일 id 선택)' },
    { feature: 'paragraph.delete', status: 'supported', note: '본문 문단 삭제(섹션 나누기·rich content 제외)' },
    { feature: 'paragraph.setText', status: 'supported', note: '문단 전체 텍스트 교체(첫 런 rPr 유지)' },
    { feature: 'section.pageLayout', status: 'supported', note: 'w:pgSz·w:pgMar 수정(크기·방향·여백)' },
    { feature: 'table.cell.text', status: 'supported', note: '표 셀 텍스트 설정' },
    { feature: 'table.row', status: 'supported', note: '행 삽입·삭제(템플릿 행 복제)' },
    { feature: 'headerFooter.text', status: 'supported', note: '섹션 참조(role/type)로 머리글/바닥글 런 지정' },
    { feature: 'image.replace', status: 'supported', note: 'word/media 파트 바이트 교체(같은 포맷)' },
    { feature: 'object.reference', status: 'supported', note: '객체별 pkref1 참조 발급·해석' },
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
    'table.column',
    'footnote.edit',
    'comment.text',
    'formField.edit',
    'chart.embeddedWorkbook',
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
