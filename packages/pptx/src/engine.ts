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

export { PPTX_FUNCTION_IDS } from './schemas.js';

/** 엔진 수준 Capability — Workbench의 기능 안내·비활성화 판단에 쓴다. */
export const PPTX_CAPABILITY: Capability = {
  documentFormats: ['pptx'],
  supports: [
    { feature: 'slide.inspect', status: 'supported', note: '슬라이드 순서·도형 위치/크기/텍스트 조회' },
    { feature: 'shape.inventory', status: 'supported', note: '도형·그림·표·차트 프레임·그룹·placeholder' },
    { feature: 'text.read', status: 'supported', note: '런 단위 텍스트와 주소(문단/런/표 셀)' },
    { feature: 'text.run', status: 'supported', note: '런 단위 텍스트 치환(파트 내부 구간만)' },
    { feature: 'text.replace', status: 'supported', note: '런 하나 안의 모든 일치 치환. 런 경계 매치는 건너뛰고 보고' },
    { feature: 'table.cell.text', status: 'supported', note: '표 셀 텍스트를 table/row/col로 지정' },
    { feature: 'slide.add', status: 'supported', note: '레이아웃 기반 빈 슬라이드 추가(p:sldIdLst·관계·콘텐츠 타입)' },
    { feature: 'slide.duplicate', status: 'supported', note: '슬라이드·관계·노트 파트 복제(미디어·차트는 공유)' },
    { feature: 'slide.delete', status: 'supported', note: '슬라이드·노트 제거. 미디어/차트 파트는 보존' },
    { feature: 'slide.reorder', status: 'supported', note: 'p:sldIdLst 순서 변경(파트 이름 불변)' },
    { feature: 'shape.add', status: 'supported', note: '텍스트 상자 추가' },
    { feature: 'shape.delete', status: 'supported', note: '도형 요소 제거(같은 슬라이드의 다른 도형 보존)' },
    { feature: 'shape.transform', status: 'supported', note: 'a:off/a:ext/rot 수정(그룹 제외)' },
    { feature: 'shape.text', status: 'supported', note: '도형 텍스트 본문 교체(a:bodyPr 유지)' },
    { feature: 'table.row', status: 'supported', note: '행 삽입·삭제(템플릿 행 구조 복제)' },
    { feature: 'notes.text', status: 'supported', note: '발표자 노트 본문 편집(없으면 생성)' },
    { feature: 'image.altText', status: 'supported', note: 'p:cNvPr@descr 수정' },
    { feature: 'image.replace', status: 'supported', note: '그림 관계 대상 파트 바이트 교체(같은 포맷)' },
    { feature: 'object.reference', status: 'supported', note: '객체별 pkref1 참조 발급·해석' },
  ],
  preserves: [
    { feature: 'chart.part', status: 'preserved-untouched' },
    { feature: 'chart.embeddedWorkbook', status: 'preserved-untouched' },

    { feature: 'media.image', status: 'preserved-untouched' },
    { feature: 'theme.master.layout', status: 'preserved-untouched', note: '슬라이드 마스터·테마·레이아웃 파트 바이트 보존' },
    { feature: 'customXml.item', status: 'preserved-untouched' },
    { feature: 'macro.vbaProject', status: 'preserved-untouched', note: '실행하지 않고 식별만 한다' },
    { feature: 'signature.part', status: 'preserved-untouched', note: '_xmlsignatures는 건드리지 않는다' },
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
    'group.geometry',
    'animation.timeline',
    'smartArt',
    'embedded.ole',
    'text.replace.crossRun',
    'slide.layoutPlaceholderMaterialization',
    'encrypted.package',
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
