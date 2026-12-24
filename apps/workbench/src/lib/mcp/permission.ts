/**
 * MCP 도구 권한 요약 — **분류 규칙의 정본은 Pickle A `packages/office-mcp-module/src/policy.ts`다**
 * (read/validate/session → allow · mutation/create → ask · delete → deny · external-send/미등록 → deny).
 *
 * B는 여기서 새 분류를 만들지 않는다. A 레지스트리(`registry.ts`)가 각 도구에 붙여 준
 * `effect` · `defaultPermission`을 그대로 쓰고, 호스트가 명시적으로 넘긴 `permissions` 재정의
 * (A `OfficeModuleOptions.permissions`, 키는 도구 이름)만 그 위에 적용한다.
 */

import type { OfficeEffect, OfficePermission } from '@pkpilot0026/office-mcp-module/types';

import type { McpPermission } from './contract';

/** 호스트/계약이 넘길 수 있는 도구 이름별 재정의 표 — A `OfficeModuleOptions.permissions`와 같은 모양. */
export type McpPermissionOverrides = Readonly<Record<string, McpPermission>>;

export interface McpToolPermissionInput {
  readonly name: string;
  readonly effect: OfficeEffect;
  readonly defaultPermission: OfficePermission;
}

export interface McpPermissionDecision {
  readonly permission: McpPermission;
  readonly reason: string;
}

/** 도구 하나의 표시 권한 — 호스트 재정의가 기본 판정을 이긴다. */
export function resolveToolPermission(
  tool: McpToolPermissionInput,
  overrides?: McpPermissionOverrides,
): McpPermissionDecision {
  const override = overrides?.[tool.name];
  if (override !== undefined) {
    return {
      permission: override,
      reason: `호스트 재정의(${tool.name} → ${override}) · 기본 ${tool.effect}/${tool.defaultPermission}`,
    };
  }
  return { permission: tool.defaultPermission, reason: `효과 ${tool.effect} → 기본 ${tool.defaultPermission}` };
}

/** 권한별 개수 요약. */
export function summarizePermissions(permissions: readonly McpPermission[]): Record<McpPermission, number> {
  const counts: Record<McpPermission, number> = { allow: 0, ask: 0, deny: 0 };
  for (const permission of permissions) counts[permission] += 1;
  return counts;
}

/** 효과별 개수 요약. */
export function summarizeEffects(effects: readonly OfficeEffect[]): Record<OfficeEffect, number> {
  const counts: Record<OfficeEffect, number> = {
    read: 0,
    validate: 0,
    mutation: 0,
    create: 0,
    delete: 0,
    session: 0,
  };
  for (const effect of effects) counts[effect] += 1;
  return counts;
}
