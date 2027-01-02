import { describe, expect, it } from 'vitest';

import {
  OFFICE_MCP_MODULE_ID,
  OFFICE_MCP_MODULE_NAME,
  OFFICE_MCP_MODULE_VERSION,
  OFFICE_MCP_TOOL_MANIFEST_VERSION,
  officeToolListJson,
} from '@pkpilot0026/office-mcp-module/registry';

import {
  MCP_OFFICE_MODULE_ID,
  MCP_OFFICE_MODULE_NAME,
  MCP_OFFICE_MODULE_VERSION,
  MCP_OFFICE_TOOL_MANIFEST_VERSION,
} from '../mcp/contract';
import { buildManifestSummary, loadOfficeMcpManifest } from '../mcp/manifest';

/** A 레지스트리 정본 — B 요약이 그것을 그대로 쓰는지 대조한다. */
const REGISTRY_DIGEST = 'e0bdba1db1afe549522f526fca64d7b55ceb6df959491c4a4eb38af345fdc153';

describe('R2.0 B — MCP manifest 요약 (A office-mcp-module 레지스트리 정본 재사용)', () => {
  it('A 모듈 버전 상수가 레지스트리 상수와 같다', () => {
    expect(MCP_OFFICE_MODULE_ID).toBe(OFFICE_MCP_MODULE_ID);
    expect(MCP_OFFICE_MODULE_NAME).toBe(OFFICE_MCP_MODULE_NAME);
    expect(MCP_OFFICE_MODULE_VERSION).toBe(OFFICE_MCP_MODULE_VERSION);
    expect(MCP_OFFICE_TOOL_MANIFEST_VERSION).toBe(OFFICE_MCP_TOOL_MANIFEST_VERSION);
    expect(OFFICE_MCP_MODULE_ID).toBe('office');
    expect(OFFICE_MCP_MODULE_VERSION).toBe('2.0.0');
    expect(OFFICE_MCP_TOOL_MANIFEST_VERSION).toBe('1.0.0');
  });

  it('128도구(엔진 122 + 생명주기 6)와 A 레지스트리 digest를 그대로 싣는다', async () => {
    const summary = await loadOfficeMcpManifest();
    const registry = officeToolListJson();
    expect(summary.toolCount).toBe(128);
    expect(summary.engineCount).toBe(122);
    expect(summary.lifecycleCount).toBe(6);
    expect(summary.toolCount).toBe(registry.count);
    expect(summary.digest).toBe(registry.digest);
    expect(summary.digest).toBe(REGISTRY_DIGEST);
    expect(summary.moduleId).toBe('office');
    expect(summary.moduleName).toBe('Office Standalone');
    expect(summary.moduleVersion).toBe('2.0.0');
    expect(summary.toolManifestVersion).toBe('1.0.0');
    expect(summary.contractVersion).toBe('1.3.0');
    expect(summary.source).toBe('office-mcp-module/registry');
    expect(summary.candidate).toBe(true);
    expect(summary.tools).toHaveLength(128);
  });

  it('형식·효과·권한 분포가 A capability matrix와 일치한다', async () => {
    const summary = await loadOfficeMcpManifest();
    expect(summary.formatCounts).toEqual({ xlsx: 27, pptx: 52, docx: 43, all: 6 });
    expect(summary.effectCounts).toEqual({
      read: 29,
      validate: 1,
      mutation: 83,
      create: 3,
      delete: 11,
      session: 1,
    });
    expect(summary.permissionCounts).toEqual({ allow: 31, ask: 86, deny: 11 });
  });

  it("도구 이름은 functionId의 '.' → '_' 단일 기계적 투영 — 1:1 · 충돌 0 · SDK 이름 규칙 통과", async () => {
    const summary = await loadOfficeMcpManifest();
    const names = summary.tools.map((tool) => tool.name);
    expect(new Set(names).size).toBe(128);
    expect(names.every((name) => /^[a-zA-Z0-9_-]{1,64}$/.test(name))).toBe(true);
    for (const tool of summary.tools) {
      if (tool.kind === 'engine') {
        expect(tool.functionId).not.toBeNull();
        expect(tool.name).toBe((tool.functionId ?? '').replaceAll('.', '_'));
      } else {
        expect(tool.functionId).toBeNull();
        expect(tool.name.startsWith('office_document_')).toBe(true);
      }
    }
    const replaced = summary.tools.find((tool) => tool.name === 'pptx_text_replace');
    expect(replaced?.functionId).toBe('pptx.text.replace');
    expect(replaced?.format).toBe('pptx');
  });

  it('생명주기 도구 6개가 effect와 함께 포함된다', async () => {
    const summary = await loadOfficeMcpManifest();
    const lifecycle = new Map(
      summary.tools.filter((tool) => tool.kind === 'lifecycle').map((tool) => [tool.name, tool]),
    );
    expect([...lifecycle.keys()].sort()).toEqual([
      'office_document_close',
      'office_document_create',
      'office_document_list',
      'office_document_open',
      'office_document_save',
      'office_document_validate',
    ]);
    expect(lifecycle.get('office_document_open')).toMatchObject({ effect: 'read', permission: 'allow' });
    expect(lifecycle.get('office_document_list')).toMatchObject({ effect: 'read', permission: 'allow' });
    expect(lifecycle.get('office_document_validate')).toMatchObject({
      effect: 'validate',
      permission: 'allow',
    });
    expect(lifecycle.get('office_document_close')).toMatchObject({ effect: 'session', permission: 'allow' });
    expect(lifecycle.get('office_document_save')).toMatchObject({ effect: 'mutation', permission: 'ask' });
    expect(lifecycle.get('office_document_create')).toMatchObject({ effect: 'create', permission: 'ask' });
  });

  it('엔진 도구 권한은 A 정책(조회 allow · 변경 ask · 삭제 deny)을 그대로 따른다', async () => {
    const summary = await loadOfficeMcpManifest();
    const byName = new Map(summary.tools.map((tool) => [tool.name, tool]));
    for (const name of [
      'pptx_slide_inspect',
      'pptx_text_find',
      'pptx_ref_refresh',
      'pptx_capability_inventory',
      'docx_capability_inventory',
      'xlsx_sheet_read',
    ]) {
      expect(byName.get(name)?.permission, name).toBe('allow');
    }
    for (const name of ['pptx_text_replace', 'docx_text_set', 'pptx_presentation_create', 'docx_document_create']) {
      expect(byName.get(name)?.permission, name).toBe('ask');
    }
    for (const name of [
      'pptx_slide_delete',
      'pptx_shape_delete',
      'docx_paragraph_delete',
      'docx_headerFooter_remove',
      'xlsx_rows_delete',
      'xlsx_sheet_remove',
    ]) {
      expect(byName.get(name)?.permission, name).toBe('deny');
      expect(byName.get(name)?.effect, name).toBe('delete');
    }
  });

  it('호스트 재정의(도구 이름 키)를 넘기면 요약에 반영된다', async () => {
    const registry = await import('@pkpilot0026/office-mcp-module/registry');
    const overridden = buildManifestSummary(registry, {
      pptx_slide_delete: 'ask',
      pptx_text_replace: 'deny',
    });
    const byName = new Map(overridden.tools.map((tool) => [tool.name, tool]));
    expect(byName.get('pptx_slide_delete')?.permission).toBe('ask');
    expect(byName.get('pptx_text_replace')?.permission).toBe('deny');
    // delete 1개 deny→ask, replace 1개 ask→deny — 총계는 그대로(allow 31 · ask 86 · deny 11).
    expect(overridden.permissionCounts).toEqual({ allow: 31, ask: 86, deny: 11 });
    expect(overridden.effectCounts).toEqual({
      read: 29,
      validate: 1,
      mutation: 83,
      create: 3,
      delete: 11,
      session: 1,
    });
  });
});
