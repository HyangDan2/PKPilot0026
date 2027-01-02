/**
 * Office MCP 도구 manifest 요약 — **Pickle A `@pkpilot0026/office-mcp-module` 레지스트리 정본을 그대로 쓴다**.
 *
 * - 도구 목록·이름 투영(`functionId.replaceAll('.', '_')`)·효과/권한·digest는 A `registry.ts`의
 *   `officeToolListJson()` 결과다(124도구 = 엔진 118 + 생명주기 6, digest `3e1a1373…`).
 *   B는 여기서 도구를 새로 정의하거나 분류하지 않고 UI가 그릴 요약으로 옮기기만 한다.
 * - 브라우저 번들에는 **브라우저 안전한 `registry.ts`만** 동적 import한다(A 모듈 `index.ts`는
 *   `node:fs`·`node:crypto`를 쓰는 documents/module을 함께 export하므로 쓰지 않는다).
 *   패널을 열 때만 로드되므로 꺼진 Workbench의 초기 번들·오프라인 실행에는 영향이 없다.
 */

import { CONTRACT_VERSION, type DocumentFormat } from '@pkpilot0026/contracts';
import type { OfficeEffect, OfficePermission } from '@pkpilot0026/office-mcp-module/types';

import type { McpManifestSummary, McpToolSummary } from './contract';
import { resolveToolPermission, summarizeEffects, summarizePermissions } from './permission';
import type { McpPermissionOverrides } from './permission';

/** A `registry.ts` `OfficeToolManifestEntry`의 최소 모양 — 실제 타입은 그 패키지가 소유한다. */
interface OfficeToolEntryLike {
  readonly name: string;
  readonly functionId: string | null;
  readonly kind: 'engine' | 'lifecycle';
  readonly format: DocumentFormat | 'all';
  readonly title: { readonly ko: string; readonly en: string };
  readonly description: string;
  readonly effect: OfficeEffect;
  readonly defaultPermission: OfficePermission;
  readonly destructive: boolean;
  readonly readOnly: boolean;
  readonly idempotent: boolean | null;
  readonly creates: boolean;
  readonly preservation: string | null;
}

/** `@pkpilot0026/office-mcp-module/registry`에서 쓰는 표면만 좁힌 것. */
export interface OfficeRegistrySurface {
  readonly OFFICE_MCP_MODULE_ID: string;
  readonly OFFICE_MCP_MODULE_NAME: string;
  readonly OFFICE_MCP_MODULE_VERSION: string;
  readonly OFFICE_MCP_TOOL_MANIFEST_VERSION: string;
  officeToolListJson(): {
    readonly tools: readonly OfficeToolEntryLike[];
    readonly count: number;
    readonly engineCount: number;
    readonly lifecycleCount: number;
    readonly digest: string;
  };
}

/** A 레지스트리 결과 → UI 도구 요약 + 권한/효과 요약(순수 함수 — Vitest에서 직접 검증한다). */
export function buildManifestSummary(
  registry: OfficeRegistrySurface,
  overrides?: McpPermissionOverrides,
): McpManifestSummary {
  const list = registry.officeToolListJson();
  const formatCounts: Record<DocumentFormat | 'all', number> = { xlsx: 0, pptx: 0, docx: 0, all: 0 };
  const tools: McpToolSummary[] = list.tools.map((entry) => {
    formatCounts[entry.format] += 1;
    const decision = resolveToolPermission(
      { name: entry.name, effect: entry.effect, defaultPermission: entry.defaultPermission },
      overrides,
    );
    return {
      name: entry.name,
      functionId: entry.functionId,
      kind: entry.kind,
      format: entry.format,
      titleKo: entry.title.ko,
      titleEn: entry.title.en,
      description: entry.description,
      effect: entry.effect,
      permission: decision.permission,
      permissionReason: decision.reason,
      destructive: entry.destructive,
      readOnly: entry.readOnly,
      idempotent: entry.idempotent,
      creates: entry.creates,
      preservation: entry.preservation,
    };
  });
  tools.sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
  return {
    moduleId: registry.OFFICE_MCP_MODULE_ID,
    moduleName: registry.OFFICE_MCP_MODULE_NAME,
    moduleVersion: registry.OFFICE_MCP_MODULE_VERSION,
    toolManifestVersion: registry.OFFICE_MCP_TOOL_MANIFEST_VERSION,
    contractVersion: CONTRACT_VERSION,
    toolCount: list.count,
    engineCount: list.engineCount,
    lifecycleCount: list.lifecycleCount,
    formatCounts,
    effectCounts: summarizeEffects(tools.map((tool) => tool.effect)),
    permissionCounts: summarizePermissions(tools.map((tool) => tool.permission)),
    tools,
    digest: list.digest,
    source: 'office-mcp-module/registry',
    candidate: true,
  };
}

/** A Office MCP 모듈 레지스트리(정본)를 읽어 UI 요약을 만든다. */
export async function loadOfficeMcpManifest(overrides?: McpPermissionOverrides): Promise<McpManifestSummary> {
  const registry = await import('@pkpilot0026/office-mcp-module/registry');
  return buildManifestSummary(registry, overrides);
}
