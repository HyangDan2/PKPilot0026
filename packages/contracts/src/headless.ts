/**
 * Headless 실행 · 함수 스키마 manifest · 런타임 패리티 계약 — WO-0005A (A502~A504).
 *
 * 이 파일은 **타입과 상수만** 갖는다(계약 패키지 규칙). 실행 코드는
 * `@pkpilot0026/core`(`headless.ts`·`function-manifest.ts`·`parity.ts`)에 있다.
 *
 * 불변식:
 *  1. Headless 호출 결과는 런타임 중립이다 — 파일 경로·DOM·타이머를 쓰지 않는다.
 *  2. 비교 가능한 값은 **다이제스트**로 고정하고, 시간·런타임 이름 같은 비결정 값은
 *     `nonDeterministic`으로 분리한다(ZIP 타임스탬프 포함).
 *  3. manifest는 카탈로그에서 **자동 생성**되며, 손으로 고친 스키마를 섞지 않는다.
 */

import type { DocumentFormat } from './format.js';
import type { ErrorCode, ErrorDefinition, OperationError } from './errors.js';
import type { Capability, PreservationGrade } from './capability.js';
import type { FunctionIdentity } from './identity.js';
import type { JsonSchema } from './schema.js';

/* ------------------------------------------------------------------------- */
/* A502 — Headless Function Invocation                                        */
/* ------------------------------------------------------------------------- */

/** 문서 없이도 알 수 있는 함수 인벤토리 항목 — 엔진이 등록한 실제 입력 스키마. */
export interface FunctionInventoryEntry {
  functionId: string;
  /** 카탈로그가 선언한 입력 스키마 id. */
  schemaId: string;
  inputSchema: JsonSchema;
}

/** headless 호출 하나. `request`가 없으면 `{}`로 본다. */
export interface HeadlessInvocation {
  functionId: string;
  request?: unknown;
  expectedRevision?: string;
}

/** 호출 하나의 결과 — 엔진 봉투에서 런타임 의존 값을 제거한 형태. */
export interface HeadlessInvocationResult<Res = unknown> {
  ok: boolean;
  functionId: string;
  value?: Res;
  error?: OperationError;
  changedParts: string[];
  revisionBefore: string;
  revisionAfter: string;
  /** 요청 JSON의 sha256 — 같은 입력인지 비교하는 기준. */
  requestDigest: string;
  /** 성공 값의 sha256. 실패면 `null`. */
  valueDigest: string | null;
  /** 엔진이 보고한 미지원 기능(정렬된 feature 목록). */
  unsupported: string[];
  /** 비교 대상이 아닌 계측값. */
  nonDeterministic: { durationMs: number };
}

/** 순차 실행 계획 — 호출 사이에 문서 상태가 이어진다. */
export interface HeadlessPlan {
  planId: string;
  steps: Array<HeadlessInvocation & { stepId: string }>;
}

/** 계획 실행 결과. `bytes`는 호출자가 필요할 때만 꺼낸다(내보내기 비용). */
export interface HeadlessPlanResult {
  planId: string;
  format: DocumentFormat;
  documentId: string;
  inputDigest: string;
  steps: Array<Omit<HeadlessInvocationResult, 'value' | 'error'>>;
  finalRevision: string;
  exported: boolean;
  exportDigest: string;
  byteLength: number;
  bytes?: Uint8Array;
  /** 비교 대상이 아닌 계측값. */
  nonDeterministic: { durationMs: number; zipTimestamp: 'fixed' | 'variable' };
}

/* ------------------------------------------------------------------------- */
/* A503 — Runtime Parity                                                      */
/* ------------------------------------------------------------------------- */

/** 문서·객체·함수·오류 계약의 상태를 한 번에 고정한 관측값. */
export interface ParityDocumentDigest {
  format: DocumentFormat;
  documentId: string;
  revision: string;
  byteLength: number;
  parts: number;
  objects: number;
  /** `DocumentInventory` 정규화 JSON의 sha256. */
  inventoryDigest: string;
  /** 객체 목록(정렬된 ref/kind/partName)의 sha256. */
  objectsDigest: string;
  /** 파트 이름·크기·sha256 목록의 sha256. */
  partsDigest: string;
  validation: { ok: boolean; errors: number; warnings: number };
}

export interface ParityStepObservation {
  stepId: string;
  functionId: string;
  ok: boolean;
  errorCode: ErrorCode | null;
  changedParts: string[];
  revisionAfter: string;
  requestDigest: string;
  valueDigest: string | null;
  /** 실패 상세(코드·파트·details)의 다이제스트. 문구는 계약이 아니므로 뺀다. */
  errorDigest: string | null;
}

/** 한 런타임에서 시나리오 하나를 실행한 결과 — 비교 가능한 값만 담는다. */
export interface ParityObservation {
  scenarioId: string;
  /** 관측을 만든 런타임(비교 대상 아님). */
  runner: string;
  runtimeCapabilities: string[];
  before: ParityDocumentDigest;
  after: ParityDocumentDigest;
  capabilityDigest: string;
  errorContractDigest: string;
  steps: ParityStepObservation[];
  /** 최종 내보내기 바이트의 sha256 — ZIP 타임스탬프 고정이라 런타임 간 동일해야 한다. */
  exportDigest: string;
  /** 비결정 값 분리. 비교에서 제외한다. */
  nonDeterministic: { durationMs: number; zipTimestamp: 'fixed' | 'variable' };
}

export interface ParityDifference {
  path: string;
  expected: string;
  actual: string;
}

export interface ParityComparison {
  pass: boolean;
  scenarios: string[];
  comparedFields: string[];
  differences: ParityDifference[];
  /** 비교에서 뺀 값(시간 등) — 보고서에 남긴다. */
  excludedFields: string[];
}

/* ------------------------------------------------------------------------- */
/* A504 — Function Schema Export                                              */
/* ------------------------------------------------------------------------- */

/** manifest에 실리는 스키마 참조. `materialized:false`면 봉투 스키마만 있다. */
export interface ManifestSchemaRef {
  schemaId: string;
  schema: JsonSchema;
  materialized: boolean;
}

export interface ManifestFunctionEntry {
  functionId: string;
  version: string;
  namespace: string;
  displayName: FunctionIdentity['displayName'];
  documentFormats: DocumentFormat[];
  input: ManifestSchemaRef;
  output: ManifestSchemaRef;
  /** `execution-result` = `ExecutionResult` 봉투, `document-bytes` = 생성 바이트. */
  outputKind: 'execution-result' | 'document-bytes';
  errorCodes: ErrorCode[];
  errorDefinitions: ErrorDefinition[];
  preservation: PreservationGrade;
  creates: boolean;
  idempotent: boolean | null;
  evidence: string[];
}

export interface FormatFunctionManifest {
  $schema: string;
  manifestVersion: '1.0';
  contractVersion: string;
  format: DocumentFormat;
  /** 생성기 식별자 — manifest가 코드에서 나왔다는 증거. */
  generatedBy: string;
  functions: ManifestFunctionEntry[];
  functionIds: string[];
  digest: string;
}

export interface ManifestViolation {
  path: string;
  message: string;
}

export interface ManifestValidation {
  ok: boolean;
  violations: ManifestViolation[];
}

/** manifest 생성 입력 — 포맷 엔진이 자기 카탈로그와 스키마로 만든다. */
export interface FormatManifestSource {
  format: DocumentFormat;
  contractVersion: string;
  catalog: FunctionRegistryLike[];
  inputSchemas: Readonly<Record<string, JsonSchema>>;
  outputSchemas?: Readonly<Record<string, JsonSchema>>;
  capabilities?: Capability;
}

/** 카탈로그 항목의 최소 모양(`FunctionRegistryEntry`와 호환). */
export interface FunctionRegistryLike {
  identity: FunctionIdentity;
  documentFormats: DocumentFormat[];
  inputSchemaId: string;
  outputSchemaId: string;
  errorCodes: ErrorCode[];
  preservation: PreservationGrade;
  creates: boolean;
  evidence: string[];
}
