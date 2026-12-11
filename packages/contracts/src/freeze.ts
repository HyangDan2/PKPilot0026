/**
 * 계약 동결 기록 — WO-0006A A604 (Common Contract Freeze).
 *
 * 동결 대상은 워크오더 §7 `Contract Freeze`가 나열한 아홉 영역이다. 이 파일은 그 영역을
 * **타입과 상수로 고정**해, 동결 이후의 변경이 코드 리뷰에서 즉시 드러나게 한다.
 * 동작은 없다 — 계약 패키지는 여전히 타입·상수만 갖는다.
 *
 * 동결 이후 변경 규칙(워크오더 §7):
 *  - 결함 교정과 PO 승인 범위의 추가만 허용한다.
 *  - 비호환 변경은 PO 판단 대상이며, 이 파일의 `version`을 바꾸는 커밋은 그 판단 없이
 *    머지하지 않는다.
 */

import { CONTRACT_VERSION } from './format.js';

/** 동결된 계약 영역 — 워크오더 §7 목록과 1:1이다. */
export const CONTRACT_FROZEN_AREAS = [
  'function-identity',
  'input-schema',
  'output-schema',
  'error-contract',
  'document-identity',
  'object-identity',
  'revision-contract',
  'capability-inventory',
  'transaction-semantics',
  'runtime-adapter-interface',
] as const;

export type ContractFrozenArea = (typeof CONTRACT_FROZEN_AREAS)[number];

/** 영역별로 어느 파일이 정본인지 — 동결 감사(audit)의 좌표. */
export const CONTRACT_FROZEN_SOURCES: Readonly<Record<ContractFrozenArea, string[]>> = {
  'function-identity': ['src/identity.ts (FunctionIdentity)', 'packages/*/src/schemas.ts (PPTX_FUNCTION_IDS·DOCX_FUNCTION_IDS·XLSX_FUNCTION_IDS)'],
  'input-schema': ['src/schema.ts', 'packages/{pptx,docx}/src/schemas.ts', 'packages/xlsx/src/schemas.ts'],
  'output-schema': ['src/schema.ts', 'packages/core/src/function-manifest.ts'],
  'error-contract': ['src/errors.ts (ErrorCode 11종·COMMON_ERROR_CODES)', 'src/runtime.ts (RUNTIME_ERROR_CODES)'],
  'document-identity': ['src/identity.ts (DocumentIdentity)'],
  'object-identity': ['src/identity.ts (ObjectIdentity·ObjectKind)', 'src/reference.ts (pkref1)'],
  'revision-contract': ['src/identity.ts (DocumentRevision)', 'src/result.ts (ExecutionMeta)'],
  'capability-inventory': ['src/capability.ts', 'src/registry.ts (CONFORMANCE_CHECKS)'],
  'transaction-semantics': ['src/transaction.ts', 'src/result.ts (BatchResult·Transaction)'],
  'runtime-adapter-interface': ['src/runtime.ts (RuntimeAdapter·RuntimeCapabilities)', 'src/headless.ts'],
};

/** 동결 이후 변경의 허용 범위 — 문장으로 고정한다(리뷰 기준). */
export const POST_FREEZE_CHANGE_POLICY = {
  allowed: [
    '결함 교정(동결된 의미를 바꾸지 않는 수정)',
    'PO가 승인한 추가(기존 타입을 깨지 않는 선택 멤버·새 포맷 어댑터)',
    '문서·주석·증거 갱신',
  ],
  requiresPoApproval: [
    '공개 함수 시그니처 변경',
    '입력·출력 스키마의 필수 필드 변경 또는 삭제',
    '오류 코드의 의미 변경·삭제',
    '리비전 형식 변경',
    'RuntimeAdapter 계약의 비호환 변경',
  ],
} as const;

/**
 * R1.0 RC 계약 동결 상태.
 *
 * `version`은 `CONTRACT_VERSION`과 같아야 한다 — `tests/core/gate-a6.test.ts`가 확인한다.
 * 동결 시점은 워크오더 발행일(2026-12-11)이며, RC 이후 변경은 PO 승인 범위다.
 */
export interface ContractFreezeRecord {
  readonly version: string;
  readonly status: 'rc-frozen';
  readonly releaseCandidate: 'R1.0-RC1';
  readonly frozenAt: string;
  readonly areas: readonly ContractFrozenArea[];
  readonly changePolicy: typeof POST_FREEZE_CHANGE_POLICY;
}

export const CONTRACT_FREEZE: ContractFreezeRecord = {
  version: CONTRACT_VERSION,
  status: 'rc-frozen',
  releaseCandidate: 'R1.0-RC1',
  frozenAt: '2026-12-11',
  areas: CONTRACT_FROZEN_AREAS,
  changePolicy: POST_FREEZE_CHANGE_POLICY,
};
