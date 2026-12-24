import { describe, expect, it } from 'vitest';

import {
  resolveToolPermission,
  summarizeEffects,
  summarizePermissions,
} from '../mcp/permission';

describe('R2.0 B — MCP 권한 요약 (A office-mcp-module 정책 정렬)', () => {
  it('기본 판정은 A 레지스트리의 effect · defaultPermission을 그대로 쓴다', () => {
    expect(
      resolveToolPermission({ name: 'pptx_slide_inspect', effect: 'read', defaultPermission: 'allow' }),
    ).toEqual({ permission: 'allow', reason: expect.stringContaining('read') });
    expect(
      resolveToolPermission({ name: 'pptx_text_replace', effect: 'mutation', defaultPermission: 'ask' })
        .permission,
    ).toBe('ask');
    expect(
      resolveToolPermission({ name: 'pptx_slide_delete', effect: 'delete', defaultPermission: 'deny' })
        .permission,
    ).toBe('deny');
    expect(
      resolveToolPermission({ name: 'office_document_validate', effect: 'validate', defaultPermission: 'allow' })
        .permission,
    ).toBe('allow');
    expect(
      resolveToolPermission({ name: 'office_document_close', effect: 'session', defaultPermission: 'allow' })
        .permission,
    ).toBe('allow');
    expect(
      resolveToolPermission({ name: 'office_document_save', effect: 'mutation', defaultPermission: 'ask' })
        .permission,
    ).toBe('ask');
  });

  it('호스트 재정의(도구 이름 키)가 기본 판정을 이긴다 — A permissions와 같은 모양', () => {
    const overrides = { pptx_slide_delete: 'ask', pptx_text_replace: 'deny' } as const;
    expect(
      resolveToolPermission(
        { name: 'pptx_slide_delete', effect: 'delete', defaultPermission: 'deny' },
        overrides,
      ),
    ).toEqual({ permission: 'ask', reason: expect.stringContaining('재정의') });
    expect(
      resolveToolPermission(
        { name: 'pptx_text_replace', effect: 'mutation', defaultPermission: 'ask' },
        overrides,
      ).permission,
    ).toBe('deny');
    expect(
      resolveToolPermission(
        { name: 'docx_text_set', effect: 'mutation', defaultPermission: 'ask' },
        overrides,
      ).permission,
    ).toBe('ask');
  });

  it('권한·효과 개수 요약', () => {
    expect(summarizePermissions(['allow', 'ask', 'ask', 'deny'])).toEqual({ allow: 1, ask: 2, deny: 1 });
    expect(
      summarizeEffects(['read', 'read', 'validate', 'mutation', 'create', 'delete', 'session']),
    ).toEqual({ read: 2, validate: 1, mutation: 1, create: 1, delete: 1, session: 1 });
  });
});
