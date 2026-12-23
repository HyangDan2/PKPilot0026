import { describe, expect, it } from 'vitest';

import { describeRangeStyleFailure, describeStructureShiftFailure, suggestSaveAsName } from '../r13-g2';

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

  it('R1.3 FINAL delta — 삭제 겹침(delete-overlap)·oneCell 내부 삽입·그리기 앵커 거절 사유를 분명히 알린다(m-3)', () => {
    const hyperlink = describeStructureShiftFailure(
      {
        code: 'UNSUPPORTED_FEATURE',
        message: '하이퍼링크(A2)가 삭제 구간에 걸쳐 안전하게 다시 쓸 수 없다 — 문서는 바뀌지 않았다',
        details: { reason: 'delete-overlap', feature: 'hyperlinks' },
      },
      '행 삭제',
    );
    expect(hyperlink).toContain('하이퍼링크');
    expect(hyperlink).toContain('delete-overlap');
    expect(hyperlink).toContain('hyperlinks');
    expect(hyperlink).toContain('하이퍼링크(A2)');
    expect(hyperlink).toContain('문서는 바뀌지 않았습니다');
    expect(hyperlink).toContain('행 삭제');
    // 말줄임 전에 이유와 reason 코드가 먼저 보인다.
    expect(hyperlink.indexOf('delete-overlap')).toBeLessThan(hyperlink.indexOf('하이퍼링크(A2)'));

    const drawing = describeStructureShiftFailure(
      {
        code: 'UNSUPPORTED_FEATURE',
        message: '그림/개체 앵커(행·열 1..8)가 삭제 구간에 걸쳐 안전하게 다시 쓸 수 없다 — 문서는 바뀌지 않았다',
        details: { reason: 'delete-overlap', feature: 'drawing' },
      },
      '행 삭제',
    );
    expect(drawing).toContain('그림·개체');
    expect(drawing).toContain('delete-overlap');

    const oneCell = describeStructureShiftFailure(
      {
        code: 'UNSUPPORTED_FEATURE',
        message: 'oneCell 앵커 내부 삽입은 크기를 보존할 수 없어 다시 쓰지 않는다',
        details: { reason: 'oneCell-anchor-interior-insert', feature: 'drawing' },
      },
      '행 삽입',
    );
    expect(oneCell).toContain('oneCell');
    expect(oneCell).toContain('oneCell-anchor-interior-insert');
    expect(oneCell).toContain('문서는 바뀌지 않았습니다');
    expect(oneCell).toContain('행 삽입');

    const anchor = describeStructureShiftFailure(
      {
        code: 'UNSUPPORTED_FEATURE',
        message: '앵커 editAs=unknown을 해석할 수 없다',
        details: { reason: 'unsupported-drawing-anchor', feature: 'drawing' },
      },
      '열 삽입',
    );
    expect(anchor).toContain('unsupported-drawing-anchor');
    expect(anchor).toContain('앵커');
    expect(anchor).toContain('열 삽입');
  });

  it('그 밖의 오류는 코드·메시지를 그대로 보여 준다', () => {
    expect(
      describeStructureShiftFailure({ code: 'INVALID_REQUEST', message: 'at은 1 이상의 정수여야 한다' }, '행 삽입'),
    ).toBe('행 삽입 실패: INVALID_REQUEST — at은 1 이상의 정수여야 한다');
    expect(
      describeStructureShiftFailure({ code: 'UNSUPPORTED_FEATURE', message: '일반 거절', details: {} }, '행 삽입'),
    ).toContain('일반 거절');
  });

  it('서식 적용 거절(gradient-fill-patch)을 사유·문서 무변경과 함께 드러낸다', () => {
    const notice = describeRangeStyleFailure(
      {
        code: 'UNSUPPORTED_FEATURE',
        message: '기울기 채움(gradientFill) 등 모델이 지원하지 않는 채움 위에 채움색 패치를 적용하면 원본 채움이 사라져 거절합니다.',
        details: { reason: 'gradient-fill-patch' },
      },
      'Data!A2',
    );
    expect(notice).toContain('gradient-fill-patch');
    expect(notice).toContain('기울기 채움(gradientFill)');
    expect(notice).toContain('문서는 바뀌지 않았습니다');
    expect(notice).toContain('Data!A2');
    expect(notice).toContain('서식 적용을 거절했습니다');
  });

  it('그 밖의 서식 적용 거절 사유(details.reason)도 reason 코드와 함께 알린다', () => {
    const notice = describeRangeStyleFailure(
      { code: 'UNSUPPORTED_FEATURE', message: '원본 셀 서식(xf) XML을 해석할 수 없습니다.', details: { reason: 'malformed-xf' } },
      'S!B2',
    );
    expect(notice).toContain('malformed-xf');
    expect(notice).toContain('문서는 바뀌지 않았습니다');
    expect(notice).toContain('원본 셀 서식(xf) XML을 해석할 수 없습니다.');
  });

  it('일반 서식 적용 오류는 코드·메시지를 그대로 보여 준다', () => {
    expect(
      describeRangeStyleFailure({ code: 'INVALID_REQUEST', message: '범위 표기가 잘못되었습니다: x' }, 'S!x'),
    ).toBe('서식 적용 실패(S!x): INVALID_REQUEST — 범위 표기가 잘못되었습니다: x');
  });
});
