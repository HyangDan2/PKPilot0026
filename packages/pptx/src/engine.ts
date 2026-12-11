/**
 * PPTX 엔진 표면 — 계약 `OfficeEngine` 바인딩.
 *
 * 생성(`create`)은 이 엔트리에 없다. 생성 라이브러리(pptxgenjs)를 순수 엔진 번들에
 * 끌어들이지 않기 위해 `@pkpilot0026/pptx/create`로 분리했다(WO-0000A A007 판정).
 */

import {
  CONTRACT_VERSION,
  type Capability,
  type DocumentOpenOptions,
  type OfficeEngine,
  type UnsupportedHandling,
} from '@pkpilot0026/contracts';

import { PptxDocument, type PptxOpenOptions } from './document.js';

export const PPTX_FUNCTION_IDS = ['pptx.text.set', 'pptx.text.setBatch'] as const;

/** 엔진 수준 Capability — Workbench의 기능 안내·비활성화 판단에 쓴다. */
export const PPTX_CAPABILITY: Capability = {
  documentFormats: ['pptx'],
  supports: [
    { feature: 'text.run', status: 'supported', note: '런 단위 텍스트 치환(파트 내부 구간만)' },
    { feature: 'table.cell.text', status: 'supported', note: '표 셀 런은 table/row/col 주소로 지정' },
  ],
  preserves: [
    { feature: 'chart.part', status: 'preserved-untouched' },
    { feature: 'chart.embeddedWorkbook', status: 'preserved-untouched' },
    { feature: 'notes.text', status: 'preserved-untouched' },
    { feature: 'media.image', status: 'preserved-untouched' },
    { feature: 'theme.master.layout', status: 'preserved-untouched' },
    { feature: 'customXml.item', status: 'preserved-untouched' },
    { feature: 'macro.vbaProject', status: 'preserved-untouched', note: '실행하지 않고 식별만 한다' },
  ],
  preservation: 'byte-preserving',
  idempotent: true,
  requiresFullParse: false,
  creates: true,
};

export const PPTX_UNSUPPORTED: UnsupportedHandling = {
  policy: 'preserve-and-report',
  known: [
    'chart.seriesData',
    'shape.fill',
    'shape.transform',
    'animation.timeline',
    'smartArt',
    'embedded.ole',
    'notes.edit',
  ],
  reportIn: 'meta.unsupported',
};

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
