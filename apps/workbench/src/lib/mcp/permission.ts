/**
 * MCP 도구 권한 정책 요약 — WO-PK0026-R20-0001-REV00 "조회/검증 allow, mutation ask,
 * 삭제·외부 전송·미등록 capability 기본 deny"의 **B 후보 구현**이다.
 *
 * 구체 권한 정책의 최종 확정은 Pickle A의 몫이다. 이 파일은 다음 원칙만 고정한다:
 *  1. 쓰기/조회 분류의 1차 근거는 `adapters/mcp` 기술자의 `annotations.destructive`다(재사용).
 *  2. 삭제 계열 동사(`delete*`·`remove*`)는 기본 **deny** — 호스트가 명시적으로 재정의해야 열린다.
 *  3. 호스트가 정책 재정의(도구/함수별)를 주면 그 값이 기본 판정을 이긴다.
 *  4. 모든 판정에는 근거 문구를 붙인다(패널이 그대로 보여 준다 — 숨은 정책 없음).
 */

import type { McpPermission } from './contract';

export interface McpPermissionInput {
  readonly functionId: string;
  /** `adapters/mcp` 기술자 `annotations.destructive` 그대로. */
  readonly destructive: boolean;
  readonly creates: boolean;
}

export interface McpPermissionDecision {
  readonly permission: McpPermission;
  readonly reason: string;
}

/** 호스트/계약이 넘길 수 있는 함수 id별 재정의 표. */
export type McpPermissionOverrides = Readonly<Record<string, McpPermission>>;

const DELETE_VERB = /^(delete|remove)/i;
/** `adapters/mcp`의 읽기 동사 목록 + `read`(시트 읽기) · `inventory`(capability 목록) — A 예상 계약의 allow 목록과 정렬. */
const READ_VERB = /^(inspect|list|find|capability|status|state|check|read|inventory)$/i;

/** 함수 id의 마지막 동사 조각 — `pptx.table.deleteRow` → `deleteRow`. */
export function functionVerb(functionId: string): string {
  const parts = functionId.split('.').filter((part) => part.length > 0);
  return parts.length === 0 ? functionId : (parts[parts.length - 1] ?? functionId);
}

/** 도구 하나의 기본 권한 판정. */
export function evaluateToolPermission(
  input: McpPermissionInput,
  overrides?: McpPermissionOverrides,
): McpPermissionDecision {
  const override = overrides?.[input.functionId];
  if (override !== undefined) {
    return { permission: override, reason: `호스트 정책 재정의(${input.functionId} → ${override})` };
  }
  const verb = functionVerb(input.functionId);
  if (DELETE_VERB.test(verb)) {
    return { permission: 'deny', reason: `삭제 계열 동사 '${verb}' — 기본 정책 deny` };
  }
  if (!input.destructive) {
    return { permission: 'allow', reason: '조회·검증(어댑터 비파괴 분류) — allow' };
  }
  if (READ_VERB.test(verb)) {
    return { permission: 'allow', reason: `읽기 동사 '${verb}' — allow` };
  }
  return { permission: 'ask', reason: '문서 변경(destructive) — 호스트 승인 ask' };
}

/** 권한별 개수 요약. */
export function summarizePermissions(permissions: readonly McpPermission[]): Record<McpPermission, number> {
  const counts: Record<McpPermission, number> = { allow: 0, ask: 0, deny: 0 };
  for (const permission of permissions) counts[permission] += 1;
  return counts;
}
