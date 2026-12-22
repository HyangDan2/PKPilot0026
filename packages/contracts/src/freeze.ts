/**
 * 계약 동결 기록 — WO-0006A A604 (Common Contract Freeze) · R1.1 개정 기록.
 *
 * 동결 대상은 워크오더 §7 `Contract Freeze`가 나열한 아홉 영역(10개 항목)이다. 이 파일은 그 영역을
 * **타입과 상수로 고정**해, 동결 이후의 변경이 코드 리뷰에서 즉시 드러나게 한다.
 * 동작은 없다 — 계약 패키지는 여전히 타입·상수만 갖는다.
 *
 * 동결 이후 변경 규칙(워크오더 §7):
 *  - 결함 교정과 PO 승인 범위의 추가만 허용한다.
 *  - 비호환 변경은 PO 판단 대상이며, 이 파일의 `version`을 바꾸는 커밋은 그 판단 없이
 *    머지하지 않는다.
 *
 * R1.1(Contract v1.1.0) — 승인 `#issuecomment-7887858525`(Acting PO Muse, 2026-12-20):
 *  - 구현 기간에는 `CONTRACT_FREEZE.status = 'amending'`, `frozenAt: null`이었다.
 *  - R1.1-RC1 후보 게이트(2026-12-21)에서 `status: 'rc-frozen'`, `frozenAt: '2026-12-21'`으로 동결했다.
 *  - R1.0 동결 레코드는 `CONTRACT_FREEZE_HISTORY`에 그대로 보존하고, R1.1 레코드를 뒤에 더한다.
 *  - v1.1.0 개정 사실은 `CONTRACT_AMENDMENTS`에 남긴다.
 *
 * R1.2(Contract v1.2.0) — 승인 `#issuecomment-7933052514`(Acting PO FINAL ORDER, 2026-12-22):
 *  - 구현 기간에는 `CONTRACT_FREEZE.status = 'amending'`, `frozenAt: null`이었다(후보 고정 전).
 *  - R1.2-RC1 후보 게이트(2026-12-22)에서 `status: 'rc-frozen'`, `frozenAt: '2026-12-22'`으로 동결했다.
 *  - R1.0·R1.1 동결 레코드는 `CONTRACT_FREEZE_HISTORY`에 그대로 보존하고 R1.2 레코드를 뒤에 더한다.
 *
 * 제품 후보 SHA(`source.commit`)는 `docs/engineering-a/wo-0006/evidence/release-candidate.json`과
 * `docs/release/RELEASE_MANIFEST.json`이 단일 출처다 — 커밋은 자기 SHA를 담을 수 없으므로
 * `candidateSha`는 여기에 적지 않는다(R1.0-RC1 레코드와 같은 관례).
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
  'input-schema': ['src/schema.ts', 'packages/{pptx,docx}/src/schemas.ts', 'packages/xlsx/src/schemas.ts', 'src/xlsx-functions.ts (R1.1 XLSX 17함수 카탈로그 틀)'],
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
 * 동결 상태.
 *  - `amending`: R1.1 개정 구현 중 — 후보 고정 전. `frozenAt`은 `null`이다.
 *  - `rc-frozen`: 후보 게이트에서 후보 SHA와 함께 동결됐다.
 */
export type ContractFreezeStatus = 'amending' | 'rc-frozen';

/**
 * 계약 동결 레코드 — R1.0 RC와 R1.1 RC가 같은 모양을 쓴다.
 *
 * `version`은 그 시점의 계약 버전과 같아야 한다 — `tests/core/gate-a6.test.ts`가 확인한다.
 */
export interface ContractFreezeRecord {
  readonly version: string;
  readonly status: ContractFreezeStatus;
  readonly releaseCandidate: 'R1.0-RC1' | 'R1.1-RC1' | 'R1.2-RC1' | 'R1.3-RC1';
  /** `amending` 동안 `null`. 후보 게이트 고정 시 후보 고정일(`YYYY-MM-DD`). */
  readonly frozenAt: string | null;
  /** 후보 게이트 고정 시 제품 SHA(40hex). 구현 기간에는 없다. */
  readonly candidateSha?: string;
  readonly areas: readonly ContractFrozenArea[];
  readonly changePolicy: typeof POST_FREEZE_CHANGE_POLICY;
}

/**
 * R1.1 동결 레코드 — R1.1-RC1 후보 게이트(2026-12-21)에서 확정했다.
 * 구현 기간(`amending`)을 거쳐 후보 게이트에서 `rc-frozen`으로 승격한 레코드다.
 */
const R11_FREEZE_RECORD: ContractFreezeRecord = {
  version: '1.1.0',
  status: 'rc-frozen',
  releaseCandidate: 'R1.1-RC1',
  frozenAt: '2026-12-21',
  areas: CONTRACT_FROZEN_AREAS,
  changePolicy: POST_FREEZE_CHANGE_POLICY,
};

/**
 * R1.2 동결 레코드 — 구현 기간(`amending`)을 거쳐 R1.2-RC1 후보 게이트(2026-12-22)에서
 * `rc-frozen`으로 승격한 레코드다. `frozenAt: '2026-12-22'`.
 */
const R12_FREEZE_RECORD: ContractFreezeRecord = {
  version: '1.2.0',
  status: 'rc-frozen',
  releaseCandidate: 'R1.2-RC1',
  frozenAt: '2026-12-22',
  areas: CONTRACT_FROZEN_AREAS,
  changePolicy: POST_FREEZE_CHANGE_POLICY,
};

/**
 * R1.3 동결 레코드 — 구현 기간(`amending`)이다. 후보 게이트에서 `rc-frozen`으로 승격한다.
 * `frozenAt: null`.
 */
const R13_FREEZE_RECORD: ContractFreezeRecord = {
  version: CONTRACT_VERSION,
  status: 'amending',
  releaseCandidate: 'R1.3-RC1',
  frozenAt: null,
  areas: CONTRACT_FROZEN_AREAS,
  changePolicy: POST_FREEZE_CHANGE_POLICY,
};

/**
 * 동결 이력 — R1.0·R1.1 동결 레코드는 삭제·수정하지 않고 그대로 보존한다.
 * R1.2 레코드를 뒤에 더했다(3건: R1.0, R1.1, R1.2).
 */
export const CONTRACT_FREEZE_HISTORY: readonly ContractFreezeRecord[] = [
  {
    version: '1.0.0',
    status: 'rc-frozen',
    releaseCandidate: 'R1.0-RC1',
    frozenAt: '2026-12-11',
    areas: CONTRACT_FROZEN_AREAS,
    changePolicy: POST_FREEZE_CHANGE_POLICY,
  },
  R11_FREEZE_RECORD,
  R12_FREEZE_RECORD,
  R13_FREEZE_RECORD,
];

/**
 * 현재(최신) 계약 동결 상태 — R1.3-RC1 구현 기간(`amending`), 후보 고정 전이다.
 */
export const CONTRACT_FREEZE: ContractFreezeRecord = R13_FREEZE_RECORD;

/** 계약 개정 기록 — 승인 사실과 범위를 남긴다(additive). */
export interface ContractAmendment {
  readonly version: string;
  readonly fromVersion: string;
  readonly kind: 'additive';
  /** 승인 후 `approved`, 후보 고정 후 `frozen`. */
  readonly status: 'proposed' | 'approved' | 'frozen';
  readonly approvedBy: string;
  readonly approvalRef: string;
  readonly approvedAt: string;
  readonly summary: string;
}

export const CONTRACT_AMENDMENTS: readonly ContractAmendment[] = [
  {
    version: '1.1.0',
    fromVersion: '1.0.0',
    kind: 'additive',
    status: 'frozen',
    approvedBy: 'Acting PO Muse',
    approvalRef: '#issuecomment-7887858525',
    approvedAt: '2026-12-20T13:49:20Z',
    summary:
      'Contract v1.1.0 additive 개정 — 기존 77개 함수 불변, 신규 26개(PPTX +6 · DOCX +3 · XLSX +17, 합계 103), ' +
      'DOCX 편집 6함수 /input@2(oneOf 주소형·ref형, @1 바이트 보존), ' +
      'OfficeCommand.history?·HistoryOptions·히스토리 선택 메타데이터, R1.0 동결 기록 보존.',
  },
  {
    version: '1.2.0',
    fromVersion: '1.1.0',
    kind: 'additive',
    status: 'approved',
    approvedBy: 'Acting PO Muse',
    approvalRef: '#issuecomment-7933052514',
    approvedAt: '2026-12-22T01:28:00Z',
    summary:
      'Contract v1.2.0 additive 개정 — 기존 103개 함수 불변, 신규 3개(pptx.render.inspect · docx.render.inspect · xlsx.styles.compact, 합계 106 = PPTX 47 · DOCX 38 · XLSX 21), ' +
      'pptx 그룹 3함수(setGeometry·setZOrder·duplicate) 지원 확장(스키마 무변경), xlsx.sheet.rename 시트 참조 재작성·선택 출력 rewritten, ' +
      'R1.0·R1.1 동결 기록 보존, R1.2-RC1 후보 고정 전까지 amending.',
  },
  {
    version: '1.3.0',
    fromVersion: '1.2.0',
    kind: 'additive',
    status: 'approved',
    approvedBy: 'Acting PO Hatsuyuki (WO-PK0026-R13-0001)',
    approvalRef: '#76',
    approvedAt: '2026-12-22T16:20:35Z',
    summary:
      'Contract v1.3.0 additive 개정 — 기존 106개 함수 불변, 신규 12개(PPTX +4 · DOCX +4 · XLSX +4, 합계 118 = PPTX 51 · DOCX 42 · XLSX 25): ' +
      'XLSX 행·열 삽입/삭제(수식·참조·병합 정합), PPTX 기본 도형 추가·채우기·선·텍스트 서식, DOCX 문단 서식·페이지 나누기·표 열 삽입/삭제. ' +
      '같은 1.3.0 amending 범위의 핀셋(Gate 2 #issuecomment-7959738536): xlsx.range.style 입력에 선택 필드 fontFamily·fontSizePt·border를 additive로 추가(기존 7필드·필수 필드 불변), ' +
      'structure-shift 참조 변환은 함수명·한글/따옴표 시트 참조를 보존하고 미지원 참조는 UNSUPPORTED_FEATURE로 명시 거절. ' +
      'R1.0·R1.1·R1.2 동결 기록 보존, R1.3-RC1 후보 고정 전까지 amending.',
  },
];
