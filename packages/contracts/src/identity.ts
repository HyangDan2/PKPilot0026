/**
 * 함수 정체성 · 문서 정체성 · 객체 정체성 · 리비전.
 *
 * v0.2 정리(WO-0000A 승격 시 반영):
 *  - PoC의 `part` 필드를 전부 `partName`으로 통일했다(계약서·구현·테스트 동일 표기).
 *  - `documentId`는 **호출자(Workbench/CLI)가 발급·영속**하고 엔진은 `contentHash`로
 *    검증만 한다. 엔진이 id를 새로 만들면 저장 후 재열기에서 정체성이 흔들린다.
 *  - 모든 리비전은 콘텐츠 주소(`sha256:<12hex>:<byteLength>`)다. 런타임이 달라도 같다.
 */

import type { DocumentFormat, DocumentType } from './format.js';
import type { PartStore } from './part-store.js';

export interface FunctionIdentity {
  /** 전역 고유 id: `<format>.<object>.<verb>` (예: `pptx.text.set`). */
  functionId: string;
  /** 구현이 아니라 *계약*의 의미 버전. */
  version: string;
  /** 엔진 네임스페이스 (예: `pkpilot.core.pptx`). */
  namespace: string;
  displayName: { en: string; ko: string };
}

export interface FunctionExample {
  title: string;
  request: unknown;
  response: unknown;
}

export interface FunctionDescription {
  summary: string;
  /** 무엇을 하고, 무엇을 하지 않으며, 왜 그런가. */
  description: string;
  limitations: string[];
  examples: FunctionExample[];
}

/** 문서 정체성 — 가져온 문서의 신원. */
export interface DocumentIdentity {
  /** 호출자가 발급·영속하는 안정 식별자. */
  documentId: string;
  documentType: DocumentType;
  /** 받은 그대로의 패키지 해시. `sha256:<64hex>`. */
  contentHash: string;
  byteLength: number;
  /** 감사용 출처. 로컬 경로는 절대 넣지 않는다. */
  source?: { kind: 'upload' | 'url' | 'generated' | 'clipboard'; ref?: string };
}

/**
 * 객체 종류 — 로케이터 키 집합을 결정한다.
 *
 * WO-0002A에서 `section`·`headerFooter`·`notes`를 추가했다(전부 추가 전용).
 * WO-0003A에서 `layout`·`master`·`theme`·`chartSeries`를 추가했다(전부 추가 전용).
 *  - section      : `{ sectionIndex }` (docx)
 *  - headerFooter : `{ partName, role, type }` (docx)
 *  - notes        : `{ slideIndex }` (pptx notes 슬라이드 본문)
 *  - layout       : `{ layoutIndex }` (pptx, 1부터. partName이 정본)
 *  - master       : `{ masterIndex }` (pptx, 1부터)
 *  - theme        : `{}` (pptx/docx — partName이 정본)
 *  - chartSeries  : `{ slideIndex, shapeId, seriesIndex }` (pptx, seriesIndex는 0부터)
 */
export type ObjectKind =
  | 'run'
  | 'paragraph'
  | 'tableCell'
  | 'shape'
  | 'slide'
  | 'chart'
  | 'chartSeries'
  | 'image'
  | 'sheet'
  | 'table'
  | 'section'
  | 'headerFooter'
  | 'notes'
  | 'layout'
  | 'master'
  | 'theme';

/**
 * 객체 로케이터. 키는 종류별로 계약이 정한다.
 *  - run       : `{ slideIndex, shapeId?, paragraphIndex, runIndex }` (pptx)
 *                `{ partName?, paragraphIndex, runIndex }` (docx)
 *  - tableCell : `{ table, row, col, runIndex? }`
 *  - shape     : `{ slideIndex, shapeId }`
 *  - slide     : `{ slideIndex }`
 *  - section   : `{ sectionIndex }` (docx, 1부터)
 *  - headerFooter : `{ partName, role, type }` (docx)
 *  - notes     : `{ slideIndex, paragraphIndex? }` (pptx)
 */
export type ObjectLocator = Readonly<Record<string, string | number | boolean>>;

export interface ObjectIdentity {
  /** OPC 파트 이름 (예: `ppt/slides/slide3.xml`). */
  partName: string;
  kind: ObjectKind;
  locator: ObjectLocator;
  /** 포맷이 안정 id를 제공할 때의 저자 부여 id (예: `p:cNvPr@id`). */
  objectId?: string;
}

/** 문서 리비전 — 콘텐츠 주소. */
export interface DocumentRevision {
  /** `sha256:<12 hex>:<byteLength>` */
  revision: string;
  algorithm: 'sha256';
  byteLength: number;
  parentRevision?: string;
  /** ISO-8601. 감사 로그용이며 결정론 판정에는 쓰지 않는다. */
  at: string;
}

/**
 * 취소 신호의 최소 모양.
 *
 * `lib: ["ES2022"]`(DOM 없음) 환경에서도 컴파일되도록 `AbortSignal`을 직접 쓰지 않는다.
 * 실제 `AbortSignal`은 구조적으로 이 타입에 그대로 대입된다.
 */
export interface CancellationSignal {
  readonly aborted: boolean;
  readonly reason?: unknown;
}

/** 실행 한도의 기본값 — WO-0004A A407(자원 한도)의 계약측 자리. */
export interface ExecutionLimits {
  maxPartBytes: number;
  maxParts: number;
  maxTotalBytes: number;
  timeoutMs: number;
}

export const DEFAULT_EXECUTION_LIMITS: ExecutionLimits = {
  maxPartBytes: 64 * 1024 * 1024,
  maxParts: 4096,
  maxTotalBytes: 512 * 1024 * 1024,
  timeoutMs: 30_000,
};

/** 한 번의 실행에 넘기는 문맥. 모든 엔진이 같은 모양을 받는다. */
export interface ExecutionContext {
  document: DocumentIdentity;
  revision: DocumentRevision;
  /** OPC 계층. XLSX 엔진도 같은 저장소를 쓴다. */
  parts: PartStore;
  signal?: CancellationSignal;
  limits: ExecutionLimits;
  /** 엔진이 포맷 판별에 쓰는 값. `document.documentType`과 일치해야 한다. */
  format: DocumentFormat;
}
