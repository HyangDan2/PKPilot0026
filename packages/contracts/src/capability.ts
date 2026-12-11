/**
 * Capability — "이 함수가 무엇을 다루고, 무엇을 절대 건드리지 않는가".
 *
 * 보존 등급(`preservation`)은 성공 응답의 보증 범위를 말한다:
 *  - `byte-preserving`  : `meta.changedParts` 밖의 파트는 바이트 동일.
 *  - `part-preserving`  : 지목하지 않은 *객체*는 살아남지만 파트 바이트는 달라질 수 있다.
 *  - `semantic`         : 모델링한 의미만 보존을 보증한다.
 */

import type { DocumentFormat } from './format.js';

export type CapabilityStatus = 'supported' | 'preserved-untouched' | 'unsupported';

export interface FeatureCapability {
  /** OOXML 기능 키 (예: `text.run`, `table.cell.text`, `chart.embeddedWorkbook`). */
  feature: string;
  status: CapabilityStatus;
  note?: string;
}

export type PreservationGrade = 'byte-preserving' | 'part-preserving' | 'semantic';

export interface Capability {
  documentFormats: DocumentFormat[];
  /** 이 함수가 주소 지정할 수 있는 것. */
  supports: FeatureCapability[];
  /** 절대 건드리지 않으므로 항상 보존되는 것. */
  preserves: FeatureCapability[];
  preservation: PreservationGrade;
  /** 같은 값으로 다시 호출하면 파트가 바뀌지 않는가. */
  idempotent: boolean;
  /** 변경 파트만이 아니라 문서 전체 구조 해석이 필요한가. */
  requiresFullParse: boolean;
  /** 문서를 새로 만들 수 있는가(생성 경로). 편집과 분리해 평가한다. */
  creates: boolean;
}

/** 미지원 기능 처리 정책. 기본값은 `preserve-and-report`다. */
export type UnsupportedPolicy = 'preserve-and-report' | 'reject' | 'fail-if-touched';

export interface UnsupportedHandling {
  policy: UnsupportedPolicy;
  /** 실물 문서에 존재하지만 이 엔진이 모델링하지 않는 기능 목록. */
  known: string[];
  /** 성공해도 항상 보고된다. */
  reportIn: 'meta.unsupported';
}

/** 성공 응답에 실리는 미지원 기능 보고. */
export interface UnsupportedFeatureReport {
  feature: string;
  partName?: string;
  /** `preserved` = 바이트 그대로 유지, `ignored` = 읽지 않음, `blocked` = 작업 거부. */
  action: 'preserved' | 'ignored' | 'blocked';
  detail?: string;
}
