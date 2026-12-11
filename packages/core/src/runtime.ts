/**
 * 런타임 감지 — A006 교차 런타임 증거의 기반.
 *
 * `lib: ES2022`(DOM 없음)에서 컴파일되므로 전역을 직접 참조하지 않고
 * `globalThis` 레코드로 조회한다. 실행 환경을 바꾸지 않는다(분기용 정보만 제공).
 */

export interface RuntimeInfo {
  kind: 'node' | 'worker' | 'browser' | 'unknown';
  hasWindow: boolean;
  hasDocument: boolean;
  hasWorkerGlobalScope: boolean;
  hasProcess: boolean;
  hasPerformance: boolean;
}

export function detectRuntime(): RuntimeInfo {
  const g = globalThis as unknown as Record<string, unknown>;
  const hasWindow = typeof g['window'] !== 'undefined';
  const hasDocument = typeof g['document'] !== 'undefined';
  const hasWorkerGlobalScope =
    typeof g['WorkerGlobalScope'] !== 'undefined' && typeof g['importScripts'] === 'function';
  const hasProcess = typeof g['process'] !== 'undefined';
  const kind: RuntimeInfo['kind'] = hasWorkerGlobalScope
    ? 'worker'
    : hasWindow
      ? 'browser'
      : hasProcess
        ? 'node'
        : 'unknown';
  return {
    kind,
    hasWindow,
    hasDocument,
    hasWorkerGlobalScope,
    hasProcess,
    hasPerformance: typeof g['performance'] !== 'undefined',
  };
}

/** 단조 증가 시계 대체 — `performance`가 없어도 동작한다(메타 계측 전용). */
export function monotonicMs(): number {
  const g = globalThis as unknown as Record<string, { now?: () => number } | undefined>;
  const perf = g['performance'];
  if (perf && typeof perf.now === 'function') return perf.now();
  return Date.now();
}
