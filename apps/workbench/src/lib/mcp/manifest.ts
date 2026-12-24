/**
 * Office MCP 도구 manifest 요약 — `adapters/mcp`(Pickle A)의 기술자 생성기를 **그대로 재사용**해
 * 도구 목록·효과 분류를 얻고, 그 위에 UI 표시용 권한 요약만 얹는다(중복 도구 정의 없음).
 *
 * 포맷 manifest는 **엔진 경계 파일 `office.ts`**를 통해서만 읽는다(D-1 경계 검사 허용 목록).
 * `@pkpilot0026/mcp-adapter`와 manifest 로딩은 모두 동적 import — 패널을 열 때만 지연 로딩되므로
 * 꺼진 Workbench의 초기 번들·오프라인 실행에는 영향이 없다.
 */

import type { DocumentFormat, FormatFunctionManifest } from '@pkpilot0026/contracts';

import { loadOfficeFunctionManifests } from '../office';
import type { OfficeFunctionManifestSource } from '../office';
import {
  MCP_CANDIDATE_MODULE_ID,
  MCP_CANDIDATE_MODULE_NAME,
  MCP_CANDIDATE_MODULE_VERSION,
  type McpManifestSummary,
  type McpToolSummary,
} from './contract';
import { evaluateToolPermission, summarizePermissions } from './permission';
import type { McpPermissionOverrides } from './permission';

/** `adapters/mcp` `AgentToolDescriptor`의 최소 모양 — 실제 타입은 그 패키지가 소유한다. */
interface AgentToolDescriptorLike {
  readonly name: string;
  readonly description: string;
  readonly title: { readonly ko: string; readonly en: string };
  readonly annotations: {
    readonly destructive: boolean;
    readonly idempotent: boolean | null;
    readonly creates: boolean;
    readonly preservation: string;
  };
}

export type OfficeManifestSource = OfficeFunctionManifestSource;

/** `@pkpilot0026/mcp-adapter`에서 쓰는 표면만 좁힌 것. */
export interface McpAdapterSurface {
  readonly MCP_ADAPTER_VERSION: string;
  createAgentTools(manifests: readonly FormatFunctionManifest[]): AgentToolDescriptorLike[];
  toolListJson(manifests: readonly FormatFunctionManifest[]): { readonly digest: string; readonly count: number };
}

/**
 * 도구 이름 후보 규칙 — A가 `#86` 코멘트(8027850871)로 밝힌 **단일 기계적 투영**:
 * `functionId`의 `.`을 `_`로 바꾼다(`pptx.text.set` → `pptx_text_set`). 동결 MCPilot0001의 도구 이름
 * 제약 `^[a-zA-Z0-9_-]{1,64}$`(점 거부)을 Core·SDK 무수정으로 통과하며, 원본 `functionId`는
 * 요약 데이터에 그대로 남아 1:1 역매핑이 된다. A 확정 시 이 함수만 교체한다.
 */
export function projectOfficeToolName(functionId: string): string {
  return functionId.replaceAll('.', '_');
}

/** manifest들 → 도구 요약 + 권한 요약(순수 함수 — Vitest에서 직접 검증한다). */
export function buildManifestSummary(
  adapter: McpAdapterSurface,
  sources: readonly OfficeManifestSource[],
  overrides?: McpPermissionOverrides,
): McpManifestSummary {
  const tools: McpToolSummary[] = [];
  const formatCounts: Record<DocumentFormat, number> = { xlsx: 0, pptx: 0, docx: 0 };
  for (const source of sources) {
    const descriptors = adapter.createAgentTools([source.manifest]);
    formatCounts[source.format] = descriptors.length;
    for (const descriptor of descriptors) {
      const functionId = descriptor.name;
      const decision = evaluateToolPermission(
        {
          functionId,
          destructive: descriptor.annotations.destructive,
          creates: descriptor.annotations.creates,
        },
        overrides,
      );
      tools.push({
        name: projectOfficeToolName(functionId),
        functionId,
        format: source.format,
        titleKo: descriptor.title.ko,
        titleEn: descriptor.title.en,
        description: descriptor.description,
        destructive: descriptor.annotations.destructive,
        idempotent: descriptor.annotations.idempotent,
        creates: descriptor.annotations.creates,
        preservation: descriptor.annotations.preservation,
        permission: decision.permission,
        permissionReason: decision.reason,
      });
    }
  }
  tools.sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
  return {
    moduleId: MCP_CANDIDATE_MODULE_ID,
    moduleName: MCP_CANDIDATE_MODULE_NAME,
    moduleVersion: MCP_CANDIDATE_MODULE_VERSION,
    adapterVersion: adapter.MCP_ADAPTER_VERSION,
    contractVersion: sources[0]?.manifest.contractVersion ?? 'unknown',
    toolCount: tools.length,
    formatCounts,
    permissionCounts: summarizePermissions(tools.map((tool) => tool.permission)),
    tools,
    digest: adapter.toolListJson(sources.map((source) => source.manifest)).digest,
    source: 'adapters/mcp',
    candidate: true,
  };
}

/** R1.3 계약(118함수)의 세 포맷 manifest를 `adapters/mcp` 기술자로 요약한다. */
export async function loadOfficeMcpManifest(overrides?: McpPermissionOverrides): Promise<McpManifestSummary> {
  const [adapter, sources] = await Promise.all([import('@pkpilot0026/mcp-adapter'), loadOfficeFunctionManifests()]);
  return buildManifestSummary(adapter, sources, overrides);
}
