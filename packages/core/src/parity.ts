/**
 * Browser / Web Worker / Node 실행 패리티 — WO-0005A A503.
 *
 * 같은 문서·같은 명령이면 어느 런타임에서 돌려도 **같은 결과**여야 한다(워크오더 §Part 6
 * Runtime Parity Contract). 비교는 사람이 읽는 값이 아니라 다이제스트로 한다:
 *
 *  - Document Inventory       → `inventoryDigest`
 *  - Object Inventory         → `objectsDigest`
 *  - Command Execution Result → `steps[i].valueDigest` / `errorCode` / `errorDigest`
 *  - Capability               → `capabilityDigest`
 *  - Error Contract           → `errorContractDigest`
 *  - 변경 대상 문서 내용       → `after.partsDigest` + `exportDigest`
 *  - Transaction 결과          → `steps[i].changedParts`·`revisionAfter`(트랜잭션 시나리오)
 *
 * ZIP 타임스탬프·실행 시간은 `nonDeterministic`으로 분리해 비교하지 않는다. 엔진의 ZIP
 * 기록은 고정 mtime(1980-01-01)이라 export 바이트도 런타임 간 동일하지만, 그 사실에
 * 의존하지 않도록 `zipTimestamp` 플래그로 구분한다.
 */

import type {
  DocumentSession,
  ErrorCode,
  HeadlessInvocation,
  ParityComparison,
  ParityDifference,
  ParityDocumentDigest,
  ParityObservation,
  ParityStepObservation,
} from '@pkpilot0026/contracts';

import { digestBytes, digestJson } from './canonical.js';
import { errorContractDigest, errorDigest, invokeFunction, summarizeDocument } from './headless.js';
import { monotonicMs } from './runtime.js';

/** 패리티 시나리오 — 모든 런타임이 **같은 파일**을 읽는다. */
export interface ParityScenarioStep extends HeadlessInvocation {
  stepId: string;
}

export interface ParityScenario {
  scenarioId: string;
  format: 'pptx' | 'docx';
  /** 문서 id 발급에 쓰는 고정 값 — 런타임마다 새 id가 생기지 않게. */
  documentId: string;
  steps: ParityScenarioStep[];
}

function partsDigest(session: DocumentSession): string {
  return digestJson(
    session
      .inspect()
      .parts.map((part) => ({ name: part.partName, bytes: part.bytes, sha256: part.sha256 }))
      .sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0)),
  );
}

function documentDigest(session: DocumentSession): ParityDocumentDigest {
  const summary = summarizeDocument(session);
  return {
    format: summary.format as ParityDocumentDigest['format'],
    documentId: summary.documentId,
    revision: summary.revision,
    byteLength: summary.byteLength,
    parts: summary.parts,
    objects: summary.objects,
    inventoryDigest: summary.inventoryDigest,
    objectsDigest: summary.objectsDigest,
    partsDigest: partsDigest(session),
    validation: {
      ok: summary.validationOk,
      errors: summary.validationErrors,
      warnings: summary.validationWarnings,
    },
  };
}

/** `capability.inventory`를 계약 함수로 실행해 다이제스트만 남긴다. */
async function capabilityDigestOf(session: DocumentSession): Promise<string> {
  const result = await session.execute({
    functionId: `${session.format}.capability.inventory`,
    request: {},
  });
  return result.ok ? digestJson(result.value) : digestJson({ error: result.error.code });
}

/**
 * 이전 단계 값 참조 해석 — `{"$fromStep":"s5","path":"value.transactionId"}`.
 *
 * 트랜잭션처럼 id를 돌려주는 함수는 정적 JSON만으로는 연쇄할 수 없다. 참조는 **해석된
 * 요청**으로 실행되고 다이제스트도 해석 후 값으로 계산되므로, 런타임 간 비교가 유지된다.
 */
export function resolveStepRefs(request: unknown, values: ReadonlyMap<string, unknown>): unknown {
  if (Array.isArray(request)) return request.map((entry) => resolveStepRefs(entry, values));
  if (request === null || typeof request !== 'object') return request;
  const record = request as Record<string, unknown>;
  if (typeof record['$fromStep'] === 'string' && typeof record['path'] === 'string') {
    const source = values.get(record['$fromStep']);
    let current: unknown = source;
    for (const key of record['path'].split('.')) {
      if (current === null || typeof current !== 'object') {
        throw new Error(`단계 참조 해석 실패: ${record['$fromStep']}.${record['path']} (${key})`);
      }
      current = (current as Record<string, unknown>)[key];
    }
    if (current === undefined) throw new Error(`단계 참조가 undefined: ${record['$fromStep']}.${record['path']}`);
    return current;
  }
  const out: Record<string, unknown> = {};
  for (const [key, entry] of Object.entries(record)) out[key] = resolveStepRefs(entry, values);
  return out;
}

/** 시나리오 하나를 실행하고 비교 가능한 관측값을 만든다. */
export async function observeParity(
  session: DocumentSession,
  scenario: ParityScenario,
  runner: string,
  runtimeCapabilities: readonly string[] = [],
): Promise<ParityObservation> {
  const started = monotonicMs();
  const before = documentDigest(session);
  const steps: ParityStepObservation[] = [];
  const values = new Map<string, unknown>();

  for (const step of scenario.steps) {
    const request = resolveStepRefs(step.request ?? {}, values);
    const result = await invokeFunction(session, {
      functionId: step.functionId,
      request,
      ...(step.expectedRevision ? { expectedRevision: step.expectedRevision } : {}),
    });
    if (result.ok) values.set(step.stepId, result.value);
    steps.push({
      stepId: step.stepId,
      functionId: result.functionId,
      ok: result.ok,
      errorCode: result.ok ? null : ((result.error?.code as ErrorCode | undefined) ?? null),
      changedParts: result.changedParts,
      revisionAfter: result.revisionAfter,
      requestDigest: result.requestDigest,
      valueDigest: result.valueDigest,
      errorDigest: result.ok ? null : errorDigest(result.error),
    });
  }

  const capabilityDigest = await capabilityDigestOf(session);
  const exported = await session.export();
  const after = documentDigest(session);

  return {
    scenarioId: scenario.scenarioId,
    runner,
    runtimeCapabilities: [...runtimeCapabilities].sort(),
    before,
    after,
    capabilityDigest,
    errorContractDigest: errorContractDigest(),
    steps,
    exportDigest: digestBytes(exported),
    nonDeterministic: {
      durationMs: Math.max(0, Math.round(monotonicMs() - started)),
      zipTimestamp: 'fixed',
    },
  };
}

/** 비교에서 빼는 경로(비결정 값). */
export const PARITY_EXCLUDED_FIELDS: readonly string[] = ['runner', 'runtimeCapabilities', 'nonDeterministic'];

/** 비교하는 경로 — 문서에 그대로 적는 계약. */
export const PARITY_COMPARED_FIELDS: readonly string[] = [
  'before.inventoryDigest',
  'before.objectsDigest',
  'before.partsDigest',
  'before.revision',
  'after.inventoryDigest',
  'after.objectsDigest',
  'after.partsDigest',
  'after.revision',
  'steps[].ok',
  'steps[].errorCode',
  'steps[].errorDigest',
  'steps[].changedParts',
  'steps[].revisionAfter',
  'steps[].requestDigest',
  'steps[].valueDigest',
  'capabilityDigest',
  'errorContractDigest',
  'exportDigest',
];

function scalar(value: unknown): string {
  if (value === null || value === undefined) return 'null';
  return typeof value === 'string' ? value : digestJson(value);
}

function diffObject(
  path: string,
  expected: Record<string, unknown>,
  actual: Record<string, unknown>,
  out: ParityDifference[],
): void {
  const keys = [...new Set([...Object.keys(expected), ...Object.keys(actual)])].sort();
  for (const key of keys) {
    const left = expected[key];
    const right = actual[key];
    const child = `${path}.${key}`;
    if (
      left !== null &&
      right !== null &&
      typeof left === 'object' &&
      typeof right === 'object' &&
      !Array.isArray(left) &&
      !Array.isArray(right)
    ) {
      diffObject(child, left as Record<string, unknown>, right as Record<string, unknown>, out);
      continue;
    }
    const a = scalar(left);
    const b = scalar(right);
    if (a !== b) out.push({ path: child, expected: a, actual: b });
  }
}

/**
 * 관측값 여러 개를 첫 번째(기준)와 비교한다. 시나리오·단계 순서까지 맞춰야 한다 —
 * 순서가 다르면 같은 결과라도 다른 실행이다.
 */
export function compareParity(observations: readonly ParityObservation[]): ParityComparison {
  const differences: ParityDifference[] = [];
  if (observations.length < 2) {
    return {
      pass: false,
      scenarios: observations.map((entry) => entry.scenarioId),
      comparedFields: [...PARITY_COMPARED_FIELDS],
      differences: [{ path: '(root)', expected: '2개 이상 런타임', actual: `${observations.length}개` }],
      excludedFields: [...PARITY_EXCLUDED_FIELDS],
    };
  }
  const [reference, ...others] = observations as [ParityObservation, ...ParityObservation[]];
  for (const other of others) {
    if (other.scenarioId !== reference.scenarioId) {
      differences.push({
        path: '(root).scenarioId',
        expected: reference.scenarioId,
        actual: other.scenarioId,
      });
      continue;
    }
    diffObject(
      `[${other.runner}]`,
      {
        before: reference.before,
        after: reference.after,
        capabilityDigest: reference.capabilityDigest,
        errorContractDigest: reference.errorContractDigest,
        exportDigest: reference.exportDigest,
      },
      {
        before: other.before,
        after: other.after,
        capabilityDigest: other.capabilityDigest,
        errorContractDigest: other.errorContractDigest,
        exportDigest: other.exportDigest,
      },
      differences,
    );
    if (reference.steps.length !== other.steps.length) {
      differences.push({
        path: `[${other.runner}].steps.length`,
        expected: String(reference.steps.length),
        actual: String(other.steps.length),
      });
      continue;
    }
    for (const [index, step] of other.steps.entries()) {
      const expected = reference.steps[index]!;
      diffObject(
        `[${other.runner}].steps[${index}](${step.stepId})`,
        {
          ok: expected.ok,
          errorCode: expected.errorCode,
          errorDigest: expected.errorDigest,
          changedParts: expected.changedParts,
          revisionAfter: expected.revisionAfter,
          requestDigest: expected.requestDigest,
          valueDigest: expected.valueDigest,
        },
        {
          ok: step.ok,
          errorCode: step.errorCode,
          errorDigest: step.errorDigest,
          changedParts: step.changedParts,
          revisionAfter: step.revisionAfter,
          requestDigest: step.requestDigest,
          valueDigest: step.valueDigest,
        },
        differences,
      );
    }
  }
  return {
    pass: differences.length === 0,
    scenarios: [reference.scenarioId],
    comparedFields: [...PARITY_COMPARED_FIELDS],
    differences,
    excludedFields: [...PARITY_EXCLUDED_FIELDS],
  };
}
