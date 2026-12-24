import { describe, expect, it } from 'vitest';

import {
  evaluateToolPermission,
  functionVerb,
  summarizePermissions,
} from '../mcp/permission';

describe('R2.0 B — MCP 권한 후보 정책 (app-permission)', () => {
  it('함수 id의 마지막 동사를 뽑는다', () => {
    expect(functionVerb('pptx.table.deleteRow')).toBe('deleteRow');
    expect(functionVerb('pptx.slide.inspect')).toBe('inspect');
    expect(functionVerb('nodots')).toBe('nodots');
  });

  it('조회·검증(비파괴) 함수는 allow', () => {
    expect(
      evaluateToolPermission({ functionId: 'pptx.slide.inspect', destructive: false, creates: false }),
    ).toEqual({ permission: 'allow', reason: expect.stringContaining('allow') });
    expect(
      evaluateToolPermission({ functionId: 'docx.paragraph.list', destructive: false, creates: false }).permission,
    ).toBe('allow');
  });

  it('어댑터가 쓰기로 본 읽기 동사(read·inventory)는 allow로 바로잡는다', () => {
    expect(
      evaluateToolPermission({ functionId: 'xlsx.sheet.read', destructive: true, creates: false }).permission,
    ).toBe('allow');
    expect(
      evaluateToolPermission({ functionId: 'pptx.capability.inventory', destructive: true, creates: false })
        .permission,
    ).toBe('allow');
    expect(
      evaluateToolPermission({ functionId: 'docx.capability.inventory', destructive: true, creates: false })
        .permission,
    ).toBe('allow');
  });

  it('문서 변경(destructive)은 ask', () => {
    expect(
      evaluateToolPermission({ functionId: 'pptx.text.replace', destructive: true, creates: false }),
    ).toEqual({ permission: 'ask', reason: expect.stringContaining('ask') });
    expect(
      evaluateToolPermission({ functionId: 'docx.document.create', destructive: true, creates: true }).permission,
    ).toBe('ask');
  });

  it('삭제 계열 동사(delete/remove)는 기본 deny — 어댑터 분류와 무관하다', () => {
    for (const functionId of [
      'pptx.slide.delete',
      'pptx.table.deleteRow',
      'docx.paragraph.delete',
      'docx.headerFooter.remove',
      'xlsx.rows.delete',
      'xlsx.sheet.remove',
    ]) {
      const decision = evaluateToolPermission({ functionId, destructive: true, creates: false });
      expect(decision.permission, functionId).toBe('deny');
      expect(decision.reason, functionId).toContain('deny');
    }
    // 비파괴로 잘못 분류돼도 삭제 동사는 deny가 우선한다.
    expect(
      evaluateToolPermission({ functionId: 'pptx.shape.delete', destructive: false, creates: false }).permission,
    ).toBe('deny');
  });

  it('호스트 정책 재정의가 기본 판정을 이긴다', () => {
    const overrides = { 'pptx.slide.delete': 'ask', 'pptx.text.replace': 'deny' } as const;
    expect(
      evaluateToolPermission({ functionId: 'pptx.slide.delete', destructive: true, creates: false }, overrides),
    ).toEqual({ permission: 'ask', reason: expect.stringContaining('재정의') });
    expect(
      evaluateToolPermission({ functionId: 'pptx.text.replace', destructive: true, creates: false }, overrides)
        .permission,
    ).toBe('deny');
    expect(
      evaluateToolPermission({ functionId: 'docx.text.set', destructive: true, creates: false }, overrides)
        .permission,
    ).toBe('ask');
  });

  it('권한 개수 요약', () => {
    expect(summarizePermissions(['allow', 'ask', 'ask', 'deny'])).toEqual({ allow: 1, ask: 2, deny: 1 });
    expect(summarizePermissions([])).toEqual({ allow: 0, ask: 0, deny: 0 });
  });
});
