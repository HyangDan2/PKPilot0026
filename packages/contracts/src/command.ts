/**
 * `CommandResult` — 워크벤치 명령 실행 결과의 공용 계약 (WO-0003A).
 *
 * Pickle B의 `packages/xlsx/src/browser/command.ts`가 정의한 구조를 계약으로 승격한 것이다
 * (`docs/engineering-b/wo-0001/HANDOFF_TO_A.md` §5-2). 필드 이름·의미를 그대로 유지하므로
 * B 워크벤치는 타입 import만 바꿀 수 있다(값 변환 없음).
 *
 * 불변식:
 *  1. `status: 'error'`면 `error`가 있고 `data`는 비어 있거나 진단 정보만 담는다.
 *  2. `durationMs`는 실행 시간이며 결정론 판정에 쓰지 않는다(시계 값).
 *  3. `warnings`는 성공을 막지 않는 사실(미지원 기능 보존, 부분 치환 등)만 담는다.
 *  4. 실패를 `status: 'ok'`로 바꾸지 않는다.
 */

export type CommandStatus = 'ok' | 'error';

export interface CommandError {
  /** 계약 오류 코드(`ErrorCode`) 또는 런타임 고유 코드. */
  readonly code: string;
  readonly message: string;
}

export interface CommandResult<TData = Record<string, unknown>> {
  /** 호출자가 발급한 실행 id(감사 로그 상관키). */
  readonly id: string;
  /** 실행한 함수·명령 id (예: `pptx.shape.setText`, `xlsx.cell.set`). */
  readonly command: string;
  /** 사람이 읽는 이름(카탈로그 `displayName`). */
  readonly label: string;
  readonly status: CommandStatus;
  /** ISO-8601 — 감사용이며 결정론 판정에는 쓰지 않는다. */
  readonly startedAt: string;
  readonly finishedAt: string;
  readonly durationMs: number;
  readonly summary: string;
  readonly data: TData;
  readonly warnings: readonly string[];
  readonly error?: CommandError;
}

/** `CommandResult`가 반드시 갖는 키 — 적합성 테스트가 이 목록으로 검사한다. */
export const COMMAND_RESULT_FIELDS: readonly string[] = [
  'id',
  'command',
  'label',
  'status',
  'startedAt',
  'finishedAt',
  'durationMs',
  'summary',
  'data',
  'warnings',
];

/** 값이 `CommandResult` 모양인지 좁힌다(구조 검사 — 클래스 인스턴스 요구 없음). */
export function isCommandResult(value: unknown): value is CommandResult {
  if (typeof value !== 'object' || value === null) return false;
  const record = value as Record<string, unknown>;
  if (record['status'] !== 'ok' && record['status'] !== 'error') return false;
  return COMMAND_RESULT_FIELDS.every((field) => field in record);
}
