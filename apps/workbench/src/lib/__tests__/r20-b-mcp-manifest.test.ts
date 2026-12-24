import { describe, expect, it } from 'vitest';

import { MCP_ADAPTER_VERSION, createAgentTools, toolListJson } from '@pkpilot0026/mcp-adapter';

import { buildManifestSummary, loadOfficeMcpManifest, projectOfficeToolName } from '../mcp/manifest';
import { loadOfficeFunctionManifests } from '../office';

describe('R2.0 B — MCP manifest 요약 (adapters/mcp 재사용)', () => {
  it('R1.3 계약 118함수(25/51/42)를 도구 요약으로 만든다', async () => {
    const summary = await loadOfficeMcpManifest();
    expect(summary.toolCount).toBe(118);
    expect(summary.formatCounts).toEqual({ xlsx: 25, pptx: 51, docx: 42 });
    expect(summary.contractVersion).toBe('1.3.0');
    expect(summary.adapterVersion).toBe(MCP_ADAPTER_VERSION);
    expect(summary.source).toBe('adapters/mcp');
    expect(summary.candidate).toBe(true);
    expect(summary.moduleId).toBe('office-standalone');
  });

  it('digest는 어댑터의 toolListJson digest와 같고 이름은 정렬돼 있다', async () => {
    const summary = await loadOfficeMcpManifest();
    const sources = await loadOfficeFunctionManifests();
    expect(summary.digest).toBe(toolListJson(sources.map((source) => source.manifest)).digest);
    const names = summary.tools.map((tool) => tool.name);
    expect([...names].sort()).toEqual(names);
  });

  it("도구 이름은 functionId의 '.' → '_' 단일 기계적 투영이다 — 1:1 · 충돌 0 · SDK 이름 규칙 통과", async () => {
    const summary = await loadOfficeMcpManifest();
    expect(projectOfficeToolName('pptx.text.set')).toBe('pptx_text_set');
    expect(summary.tools.every((tool) => tool.name === tool.functionId.replaceAll('.', '_'))).toBe(true);
    const names = summary.tools.map((tool) => tool.name);
    expect(new Set(names).size).toBe(names.length);
    expect(names.every((name) => /^[a-zA-Z0-9_-]{1,64}$/.test(name))).toBe(true);
    // 원본 functionId 보존(역매핑).
    const replaced = summary.tools.find((tool) => tool.name === 'pptx_text_replace');
    expect(replaced?.functionId).toBe('pptx.text.replace');
  });

  it('권한 요약은 조회 allow · 변경 ask · 삭제 deny로 갈린다', async () => {
    const summary = await loadOfficeMcpManifest();
    const count = summary.permissionCounts;
    expect(count.allow + count.ask + count.deny).toBe(118);
    expect(count).toEqual({ allow: 25, ask: 83, deny: 10 });

    const byFunction = new Map(summary.tools.map((tool) => [tool.functionId, tool]));
    expect(byFunction.get('pptx.slide.inspect')?.permission).toBe('allow');
    expect(byFunction.get('pptx.text.find')?.permission).toBe('allow');
    expect(byFunction.get('pptx.capability.inventory')?.permission).toBe('allow');
    expect(byFunction.get('docx.capability.inventory')?.permission).toBe('allow');
    expect(byFunction.get('xlsx.sheet.read')?.permission).toBe('allow');
    expect(byFunction.get('pptx.text.replace')?.permission).toBe('ask');
    expect(byFunction.get('docx.text.set')?.permission).toBe('ask');
    expect(byFunction.get('pptx.slide.delete')?.permission).toBe('deny');
    expect(byFunction.get('docx.paragraph.delete')?.permission).toBe('deny');
    expect(byFunction.get('xlsx.rows.delete')?.permission).toBe('deny');
    expect(byFunction.get('docx.headerFooter.remove')?.permission).toBe('deny');
  });

  it('기술자 효과 분류(destructive)를 그대로 싣는다 — 중복 도구 정의 없음', async () => {
    const summary = await loadOfficeMcpManifest();
    const byFunction = new Map(summary.tools.map((tool) => [tool.functionId, tool]));
    expect(byFunction.get('pptx.text.replace')?.destructive).toBe(true);
    expect(byFunction.get('pptx.slide.inspect')?.destructive).toBe(false);
    expect(byFunction.get('pptx.text.replace')?.format).toBe('pptx');
    expect(byFunction.get('xlsx.cell.set')?.format).toBe('xlsx');
    expect(byFunction.get('docx.text.set')?.format).toBe('docx');
  });

  it('권한 재정의(functionId 키)를 넘기면 요약에 반영된다', async () => {
    const sources = await loadOfficeFunctionManifests();
    const overridden = buildManifestSummary(
      { MCP_ADAPTER_VERSION, createAgentTools, toolListJson },
      sources,
      { 'pptx.slide.delete': 'ask', 'pptx.text.replace': 'deny' },
    );
    const byFunction = new Map(overridden.tools.map((tool) => [tool.functionId, tool]));
    expect(byFunction.get('pptx.slide.delete')?.permission).toBe('ask');
    expect(byFunction.get('pptx.text.replace')?.permission).toBe('deny');
    expect(overridden.permissionCounts).toEqual({ allow: 25, ask: 83, deny: 10 });
  });
});
