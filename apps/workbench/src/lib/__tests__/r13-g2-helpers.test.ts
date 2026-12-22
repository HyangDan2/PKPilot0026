import { describe, expect, it } from 'vitest';

import { describeStructureShiftFailure, suggestSaveAsName } from '../r13-g2';

describe('R1.3 Gate 2 — 헬퍼(r13-g2)', () => {
  it('다른 이름으로 저장 제안 이름은 확장자 앞에 " (사본)"을 끼운다', () => {
    expect(suggestSaveAsName('report.xlsx')).toBe('report (사본).xlsx');
    expect(suggestSaveAsName('a.b.pptx')).toBe('a.b (사본).pptx');
    expect(suggestSaveAsName('noext')).toBe('noext (사본)');
  });

  it('행·열 이동 거절 사유(details.reason)를 그대로 드러낸다', () => {
    const formula = describeStructureShiftFailure(
      { code: 'UNSUPPORTED_FEATURE', message: 'x', details: { reason: 'unsupported-formula-reference' } },
      '행 삽입',
    );
    expect(formula).toContain('unsupported-formula-reference');
    expect(formula).toContain('수식 참조');
    expect(formula).toContain('문서는 바뀌지 않았습니다');
    expect(formula).toContain('행 삽입');

    const cross = describeStructureShiftFailure(
      { code: 'UNSUPPORTED_FEATURE', message: 'x', details: { reason: 'unsupported-cross-sheet-reference' } },
      '열 삭제',
    );
    expect(cross).toContain('unsupported-cross-sheet-reference');
    expect(cross).toContain('다른 시트');

    const sheet = describeStructureShiftFailure(
      { code: 'UNSUPPORTED_FEATURE', message: 'x', details: { reason: 'unsupported-sheet-feature' } },
      '행 삭제',
    );
    expect(sheet).toContain('unsupported-sheet-feature');
    expect(sheet).toContain('보존 객체');
  });

  it('그 밖의 오류는 코드·메시지를 그대로 보여 준다', () => {
    expect(
      describeStructureShiftFailure({ code: 'INVALID_REQUEST', message: 'at은 1 이상의 정수여야 한다' }, '행 삽입'),
    ).toBe('행 삽입 실패: INVALID_REQUEST — at은 1 이상의 정수여야 한다');
    expect(
      describeStructureShiftFailure({ code: 'UNSUPPORTED_FEATURE', message: '일반 거절', details: {} }, '행 삽입'),
    ).toContain('일반 거절');
  });
});
