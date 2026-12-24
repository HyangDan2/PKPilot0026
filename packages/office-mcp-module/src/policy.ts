/**
 * R2.0 Office MCP Module — 효과 분류 · 권한 정책 단일 정본.
 *
 * 기본 정책(WO-PK0026-R20-0001 / #86):
 *  - 조회 · 검증(`read` / `validate`) → `allow`
 *  - 상태 변경(`mutation` / `create`) → `ask` (host 승인 훅)
 *  - 삭제(`delete`) → `deny`
 *  - 외부 전송 · 미등록 capability → `deny` (표에 노출하지 않음)
 *  - 세션 제어(`session`: close) → `allow`
 *
 * 효과 분류는 함수 이름의 **동사**로만 정한다(목록은 여기 한 곳). 서버·모듈·소비자 쪽에
 * 별도 규칙을 두지 않는다. 배치/트랜잭션 하위 명령도 같은 표로 검사해 상위 도구가
 * `deny`를 우회하지 못하게 한다.
 */

import type { FormatFunctionManifest, ManifestFunctionEntry } from '@pkpilot0026/contracts';

import type { OfficeEffect, OfficePermission } from './types.js';

/** 조회·검증 동사 — 상태를 바꾸지 않는 함수. */
export const OFFICE_READ_VERBS: readonly string[] = [
  'inspect',
  'inventory',
  'list',
  'read',
  'find',
  'check',
  'refresh', // ref.refresh 는 갱신된 ref 를 계산해 돌려줄 뿐 문서를 바꾸지 않는다.
  'state',
  'status',
];

/** 삭제 동사 — 기본 정책 `deny`. */
export const OFFICE_DELETE_VERBS: readonly string[] = [
  'delete',
  'deleteRow',
  'deleteColumn',
  'remove',
  'clear',
];

/** `external-send`·`unregistered` 는 도구로 노출하지 않으며 항상 `deny`다. */
export const OFFICE_DENIED_RESERVED_EFFECTS: readonly string[] = ['external-send', 'unregistered'];

/** 함수 id의 마지막 동사를 꺼낸다. */
export function functionVerb(functionId: string): string {
  const parts = functionId.split('.');
  return parts[parts.length - 1] ?? '';
}

/** 엔진 함수 하나의 효과 분류. `creates:true`(새 문서 바이트)만 `create`다. */
export function classifyEngineEffect(entry: Pick<ManifestFunctionEntry, 'functionId' | 'creates'>): OfficeEffect {
  if (entry.creates) return 'create';
  const verb = functionVerb(entry.functionId);
  if (OFFICE_DELETE_VERBS.includes(verb)) return 'delete';
  if (OFFICE_READ_VERBS.includes(verb)) return 'read';
  return 'mutation';
}

/** 효과 → 기본 권한. */
export function defaultPermissionFor(effect: OfficeEffect): OfficePermission {
  switch (effect) {
    case 'read':
    case 'validate':
    case 'session':
      return 'allow';
    case 'mutation':
    case 'create':
      return 'ask';
    case 'delete':
      return 'deny';
    default: {
      const exhaustive: never = effect;
      throw new Error(`Unknown effect: ${String(exhaustive)}`);
    }
  }
}

export function isOfficeEffect(value: string): value is OfficeEffect {
  return ['read', 'validate', 'mutation', 'create', 'delete', 'session'].includes(value);
}

export function isOfficePermission(value: string): value is OfficePermission {
  return value === 'allow' || value === 'ask' || value === 'deny';
}

/**
 * 엔진 함수 id → 효과 조회기. 레지스트리가 만든 `functionId → entry` 맵을 받아
 * 배치 하위 명령 검사에도 같은 분류를 쓴다.
 */
export interface EffectLookup {
  effectOf(functionId: string): OfficeEffect | null;
}

export function effectLookupFromManifests(manifests: readonly FormatFunctionManifest[]): EffectLookup {
  const effects = new Map<string, OfficeEffect>();
  for (const manifest of manifests) {
    for (const entry of manifest.functions) effects.set(entry.functionId, classifyEngineEffect(entry));
  }
  return {
    effectOf(functionId: string): OfficeEffect | null {
      return effects.get(functionId) ?? null;
    },
  };
}

/** 하위 명령을 품는 상위 도구 — 배치/트랜잭션 적용. */
const BATCH_TOOLS = new Set([
  'pptx.batch.execute',
  'docx.batch.execute',
  'xlsx.batch.execute',
  'pptx.transaction.apply',
  'docx.transaction.apply',
  'xlsx.transaction.apply',
]);

const MAX_SUBCOMMAND_DEPTH = 8;

export interface SubcommandViolation {
  readonly functionId: string;
  readonly reason: 'unregistered-subcommand' | 'subcommand-denied';
  readonly effect: OfficeEffect | null;
}

/**
 * 배치·트랜잭션 하위 `functionId`를 재귀적으로 모아 정책을 검사한다.
 *
 * - 등록되지 않은 functionId → 위반(`unregistered-subcommand`)
 * - 하위 효과의 해석 권한이 `deny` → 위반(`subcommand-denied`)
 * 반환값이 있으면 상위 도구는 실행 전에 `PERMISSION_DENIED`로 거부한다.
 */
export function inspectBatchSubcommands(
  functionId: string,
  request: unknown,
  lookup: EffectLookup,
  resolvePermission: (functionId: string) => OfficePermission,
): SubcommandViolation[] {
  if (!BATCH_TOOLS.has(functionId)) return [];
  const violations: SubcommandViolation[] = [];
  const seen = new Set<string>();

  const visit = (id: string, body: unknown, depth: number): void => {
    if (depth > MAX_SUBCOMMAND_DEPTH) {
      violations.push({ functionId: id, reason: 'unregistered-subcommand', effect: null });
      return;
    }
    const effect = lookup.effectOf(id);
    if (effect === null) {
      violations.push({ functionId: id, reason: 'unregistered-subcommand', effect: null });
      return;
    }
    if (resolvePermission(id) === 'deny') {
      violations.push({ functionId: id, reason: 'subcommand-denied', effect });
    }
    if (!BATCH_TOOLS.has(id)) return;
    // 중첩 배치 — 하위 요청의 operations 까지 같은 규칙으로 본다.
    const nested = body as { operations?: unknown } | null | undefined;
    if (nested && Array.isArray(nested.operations)) {
      for (const operation of nested.operations) {
        const child = operation as { functionId?: unknown; request?: unknown } | null;
        if (child && typeof child.functionId === 'string') visit(child.functionId, child.request, depth + 1);
      }
    }
  };

  const requestObject = (request ?? {}) as {
    functionId?: unknown;
    operations?: unknown;
  };
  if (Array.isArray(requestObject.operations)) {
    for (const operation of requestObject.operations) {
      const child = operation as { functionId?: unknown; request?: unknown } | null;
      if (child && typeof child.functionId === 'string') visit(child.functionId, child.request, 1);
    }
  } else if (typeof requestObject.functionId === 'string') {
    visit(requestObject.functionId, requestObject, 1);
  }
  // 같은 위반이 반복 보고되지 않게 정렬·중복 제거.
  return violations
    .filter((violation) => {
      const key = `${violation.functionId}:${violation.reason}`;
      if (seen.has(key)) return false;
      seen.add(key);
      return true;
    })
    .sort((a, b) => (a.functionId < b.functionId ? -1 : a.functionId > b.functionId ? 1 : 0));
}
