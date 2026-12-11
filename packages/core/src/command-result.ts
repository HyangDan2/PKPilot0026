/**
 * `CommandResult` 생성기 — WO-0003A A308의 명령 결과 계약.
 *
 * 엔진의 `ExecutionResult`를 워크벤치·CLI가 그대로 쓰는 공용 봉투로 옮긴다.
 * 시각·id는 호출자가 주입할 수 있게 해 테스트에서 결정론적으로 검증한다.
 */

import type {
  CommandResult,
  ExecutionResult,
  UnsupportedFeatureReport,
} from '@pkpilot0026/contracts';

import { monotonicMs } from './runtime.js';

export interface CommandResultInput<Res> {
  /** 감사 상관키. 없으면 `command@revision`로 만든다. */
  id?: string;
  command: string;
  label: string;
  result: ExecutionResult<Res>;
  /** 사람이 읽는 한 줄 요약. 없으면 성공/실패 문장을 만든다. */
  summary?: string;
  /** 결과 값을 그대로 넣을 때. 없으면 `{ value }` 또는 `{ error }`. */
  data?: Record<string, unknown>;
  warnings?: readonly string[];
  /** 테스트·재현용 고정 시계(ms). */
  now?: () => number;
}

function isoAt(ms: number): string {
  return new Date(ms).toISOString();
}

/** 실행 결과 하나를 `CommandResult`로 옮긴다. 실패를 성공으로 바꾸지 않는다. */
export function toCommandResult<Res>(input: CommandResultInput<Res>): CommandResult {
  const now = input.now ?? monotonicMs;
  const finished = now();
  const started = finished - input.result.meta.durationMs;
  const warnings = new Set<string>(input.warnings ?? []);
  if (!input.result.ok) warnings.add(input.result.error.code);
  const unsupported: UnsupportedFeatureReport[] = input.result.meta.unsupported;
  for (const report of unsupported) warnings.add(`${report.feature}:${report.action}`);

  const data =
    input.data ??
    (input.result.ok
      ? { value: input.result.value }
      : { error: input.result.error, changedParts: input.result.meta.changedParts });

  return {
    id: input.id ?? `${input.command}@${input.result.meta.revisionAfter}`,
    command: input.command,
    label: input.label,
    status: input.result.ok ? 'ok' : 'error',
    startedAt: isoAt(started),
    finishedAt: isoAt(finished),
    durationMs: Math.max(0, Math.round(input.result.meta.durationMs)),
    summary:
      input.summary ??
      (input.result.ok
        ? `${input.label} 완료 (변경 파트 ${input.result.meta.changedParts.length})`
        : `${input.label} 실패 — ${input.result.error.code}: ${input.result.error.message}`),
    data,
    warnings: [...warnings].sort(),
    ...(input.result.ok
      ? {}
      : { error: { code: input.result.error.code, message: input.result.error.message } }),
  };
}
