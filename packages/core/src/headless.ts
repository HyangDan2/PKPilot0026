/**
 * Headless Function Invocation — WO-0005A A502.
 *
 * 문서 하나(`DocumentSession`)를 받아 계약 함수를 **순서대로** 실행하고, 결과를 런타임
 * 중립 보고로 돌려준다. 파일 경로도 프로세스도 모른다 — Node 어댑터·브라우저 어댑터·
 * Agent(MCP) 어댑터가 모두 이 함수 하나를 통과한다. 그래서 런타임별 실행 경로가
 * 갈라질 수 없다.
 *
 * 제공하는 것:
 *  - `invokeFunction`  : 호출 하나(엔진 위임 + 다이제스트 + 오류 정규화)
 *  - `runHeadlessPlan` : 호출 연쇄 + 최종 내보내기
 *  - `summarizeDocument`/`functionInventory`/`capabilityInventory`
 *  - `describeEngineError`, `errorContractDigest`
 *
 * 하지 않는 것: 문서 연산. 전부 `session.execute()`로 위임한다.
 */

import {
  COMMON_ERROR_CODES,
  type DocumentSession,
  type ErrorCode,
  type ExecutionResult,
  type FunctionInventoryEntry,
  type HeadlessInvocation,
  type HeadlessInvocationResult,
  type HeadlessPlan,
  type HeadlessPlanResult,
  type JsonSchema,
  type OperationError,
  type UnsupportedFeatureReport,
} from '@pkpilot0026/contracts';

import { canonicalJson, digestBytes, digestJson, digestStable, sortedStrings } from './canonical.js';
import { monotonicMs } from './runtime.js';

/**
 * 엔진이 등록한 함수 인벤토리를 읽는다. `functionInventory()`를 구현하지 않은 세션
 * (계약 필수가 아니다)은 `null` — 없는 정보를 만들어내지 않는다.
 */
export function functionInventory(session: DocumentSession): FunctionInventoryEntry[] | null {
  const candidate = session as unknown as { functionInventory?: () => FunctionInventoryEntry[] };
  if (typeof candidate.functionInventory !== 'function') return null;
  return candidate.functionInventory();
}

/** 입력 스키마 하나 조회 — CLI/Agent가 요청을 미리 검증할 때 쓴다. */
export function inputSchemaFor(session: DocumentSession, functionId: string): JsonSchema | null {
  const inventory = functionInventory(session);
  if (!inventory) return null;
  return inventory.find((entry) => entry.functionId === functionId)?.inputSchema ?? null;
}

function unsupportedFeatures(meta: { unsupported?: UnsupportedFeatureReport[] }): string[] {
  return sortedStrings((meta.unsupported ?? []).map((entry) => entry.feature));
}

function toResult<Res>(
  functionId: string,
  requestDigest: string,
  result: ExecutionResult<Res>,
  durationMs: number,
): HeadlessInvocationResult<Res> {
  const base = {
    functionId,
    changedParts: [...result.meta.changedParts].sort(),
    revisionBefore: result.meta.revisionBefore,
    revisionAfter: result.meta.revisionAfter,
    requestDigest,
    unsupported: unsupportedFeatures(result.meta),
    nonDeterministic: { durationMs },
  };
  if (result.ok) {
    return {
      ok: true,
      ...base,
      value: result.value,
      valueDigest: digestStable(result.value),
    };
  }
  return {
    ok: false,
    ...base,
    error: describeEngineError(result.error),
    valueDigest: null,
  };
}

/**
 * 엔진 오류를 비교 가능한 형태로 고정한다.
 *
 * `message`는 사람용이므로 그대로 두되, 패키지 경로가 섞이지 않도록 다이제스트에는
 * `code`·`partName`·`details`만 쓴다(런타임 간 메시지 문구 차이 방지).
 */
export function describeEngineError(error: OperationError): OperationError {
  return {
    code: error.code,
    message: error.message,
    ...(error.partName ? { partName: error.partName } : {}),
    ...(error.object ? { object: error.object } : {}),
    recoverable: error.recoverable,
    ...(error.details ? { details: error.details } : {}),
  };
}

/** 오류 비교용 다이제스트 — `message` 제외(문구는 계약이 아니다). */
export function errorDigest(error: unknown): string {
  const value = error as Partial<OperationError> | undefined;
  return digestJson({
    code: value?.code ?? 'UNKNOWN',
    partName: value?.partName ?? null,
    details: value?.details ?? null,
    recoverable: value?.recoverable ?? null,
  });
}

/** `ExecutionResult.meta.unsupported`의 정렬된 요약 — 개수·feature만. */
export function unsupportedDigest(entries: readonly UnsupportedFeatureReport[]): string {
  return digestJson(
    entries
      .map((entry) => ({ feature: entry.feature, action: entry.action, partName: entry.partName ?? null }))
      .sort((a, b) => (canonicalJson(a) < canonicalJson(b) ? -1 : 1)),
  );
}

/** 오류 계약(코드·복구 가능성·문서 무변경)의 다이제스트 — 런타임 간 동일해야 한다. */
export function errorContractDigest(): string {
  return digestJson(COMMON_ERROR_CODES.map(({ code, recoverable, documentUnchanged }) => ({ code, recoverable, documentUnchanged })));
}

/** 호출 하나 실행. 실패해도 던지지 않는다 — 엔진 계약과 같은 규칙. */
export async function invokeFunction<Res = unknown>(
  session: DocumentSession,
  invocation: HeadlessInvocation,
): Promise<HeadlessInvocationResult<Res>> {
  const started = monotonicMs();
  const request = invocation.request ?? {};
  const requestDigest = digestJson(request);
  const result = (await session.execute<Res>({
    functionId: invocation.functionId,
    request,
    ...(invocation.expectedRevision ? { expectedRevision: invocation.expectedRevision } : {}),
  })) as ExecutionResult<Res>;
  return toResult(invocation.functionId, requestDigest, result, Math.max(0, Math.round(monotonicMs() - started)));
}

/** 문서 요약 — 조회만 한다(리비전 불변). */
export function summarizeDocument(session: DocumentSession): {
  format: string;
  documentId: string;
  revision: string;
  byteLength: number;
  parts: number;
  objects: number;
  validationOk: boolean;
  validationErrors: number;
  validationWarnings: number;
  inventoryDigest: string;
  objectsDigest: string;
} {
  const inventory = session.inspect();
  return {
    format: inventory.format,
    documentId: inventory.identity.documentId,
    revision: inventory.revision.revision,
    byteLength: inventory.identity.byteLength,
    parts: inventory.parts.length,
    objects: inventory.objects.length,
    validationOk: inventory.validation.ok,
    validationErrors: inventory.validation.errors.length,
    validationWarnings: (inventory.validation.warnings ?? []).length,
    inventoryDigest: digestJson(inventory),
    objectsDigest: digestJson(
      inventory.objects.map((entry) => ({
        kind: entry.object.kind,
        partName: entry.object.partName,
        locator: entry.object.locator,
        text: entry.text ?? null,
        ref: entry.ref ?? null,
      })),
    ),
  };
}

/**
 * 계획 실행 — 호출 연쇄의 끝에서 문서를 한 번 내보낸다.
 *
 * `stopOnFailure`(기본 `true`)면 실패한 호출 뒤의 단계는 실행하지 않고 `skipped`로 남긴다.
 * 실패 자체는 `ok:false`로 보고하며, 엔진이 실패 시 문서를 바꾸지 않는다는 계약(CC-06)이
 * 그대로 유지된다.
 */
export async function runHeadlessPlan(
  session: DocumentSession,
  plan: HeadlessPlan,
  options: { stopOnFailure?: boolean; export?: boolean } = {},
): Promise<HeadlessPlanResult> {
  const started = monotonicMs();
  const before = summarizeDocument(session);
  const stopOnFailure = options.stopOnFailure ?? true;
  const steps: Array<Omit<HeadlessInvocationResult, 'value' | 'error'>> = [];
  let failed = false;

  for (const step of plan.steps) {
    if (failed && stopOnFailure) {
      steps.push({
        ok: false,
        functionId: step.functionId,
        changedParts: [],
        revisionBefore: session.revision.revision,
        revisionAfter: session.revision.revision,
        requestDigest: digestJson(step.request ?? {}),
        valueDigest: null,
        unsupported: [],
        nonDeterministic: { durationMs: 0 },
      });
      continue;
    }
    const result = await invokeFunction(session, step);
    const { value: _value, error, ...rest } = result;
    void _value;
    void error;
    steps.push(rest);
    if (!result.ok) failed = true;
  }

  const shouldExport = options.export ?? true;
  const bytes = shouldExport ? await session.export() : new Uint8Array();
  const after = summarizeDocument(session);
  return {
    planId: plan.planId,
    format: session.format,
    documentId: session.identity.documentId,
    inputDigest: before.inventoryDigest,
    steps,
    finalRevision: after.revision,
    exported: shouldExport,
    exportDigest: shouldExport ? digestBytes(bytes) : '',
    byteLength: shouldExport ? bytes.length : 0,
    ...(shouldExport ? { bytes } : {}),
    nonDeterministic: { durationMs: Math.max(0, Math.round(monotonicMs() - started)), zipTimestamp: 'fixed' },
  };
}

/**
 * 함수 인벤토리 JSON — CLI `functions`·MCP `tools/list` 공용 표현.
 * 스키마 id와 실제 스키마를 함께 싣는다(스키마 없는 함수는 `null` — 숨기지 않는다).
 */
export function inventoryJson(session: DocumentSession): Array<{
  functionId: string;
  schemaId: string;
  inputSchema: JsonSchema;
}> {
  return functionInventory(session) ?? [];
}

/** 엔진 오류 코드 중 하나인지 좁힌다 — CLI 종료 코드·Agent 응답 분류에 쓴다. */
export function isEngineErrorCode(value: string): value is ErrorCode {
  return COMMON_ERROR_CODES.some((definition) => definition.code === value);
}
