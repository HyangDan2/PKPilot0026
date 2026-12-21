/**
 * R1.1 서식 보존 교정 — 문단 인라인 편집 최소 변경 구간 diff 단위 테스트.
 *
 * 엔진은 `[start, end)` 밖 런을 원문 그대로 두므로, 한 글자 편집이 문단 전체 치환으로
 * 번지지 않도록 최소 구간을 계산한다. 오프셋은 엔진과 같은 UTF-16 코드 유닛이며
 * 서로게이트 쌍 중간을 가르지 않는다.
 */
import { describe, expect, it } from 'vitest';

import { computeMinimalTextEdit, type MinimalTextEdit } from '../text-diff';

function isHighSurrogate(code: number): boolean {
  return code >= 0xd800 && code <= 0xdbff;
}

function isLowSurrogate(code: number): boolean {
  return code >= 0xdc00 && code <= 0xdfff;
}

function splitsSurrogatePair(text: string, offset: number): boolean {
  return (
    offset > 0 &&
    offset < text.length &&
    isHighSurrogate(text.charCodeAt(offset - 1)) &&
    isLowSurrogate(text.charCodeAt(offset))
  );
}

/** 모든 케이스 공통 불변식 — 재구성 일치·접두사/접미사 비겹침·서로게이트 경계 안전. */
function expectValidEdit(before: string, after: string, edit: MinimalTextEdit | null): void {
  if (before === after) {
    expect(edit).toBeNull();
    return;
  }
  expect(edit).not.toBeNull();
  const value = edit as MinimalTextEdit;
  expect(Number.isInteger(value.start)).toBe(true);
  expect(Number.isInteger(value.end)).toBe(true);
  expect(value.start).toBeGreaterThanOrEqual(0);
  expect(value.end).toBeGreaterThanOrEqual(value.start);
  expect(value.end).toBeLessThanOrEqual(before.length);
  // 재구성: before[0,start) + text + before[end,) === after
  expect(before.slice(0, value.start) + value.text + before.slice(value.end)).toBe(after);
  // text는 after의 [start, start+text.length) 구간과 정확히 같다.
  expect(after.slice(value.start, value.start + value.text.length)).toBe(value.text);
  // 접두사 + 접미사 비겹침(접두사 우선).
  const suffix = before.length - value.end;
  expect(value.start + suffix).toBeLessThanOrEqual(Math.min(before.length, after.length));
  // 서로게이트 쌍 중간을 가르지 않는다 — before 경계(start·end), after 경계(start·치환 끝).
  expect(splitsSurrogatePair(before, value.start)).toBe(false);
  expect(splitsSurrogatePair(before, value.end)).toBe(false);
  expect(splitsSurrogatePair(after, value.start)).toBe(false);
  expect(splitsSurrogatePair(after, value.start + value.text.length)).toBe(false);
}

describe('computeMinimalTextEdit — 최소 변경 구간', () => {
  const cases: Array<{ name: string; before: string; after: string; expected: MinimalTextEdit | null }> = [
    { name: '동일 문자열(no-op)', before: '같은 글', after: '같은 글', expected: null },
    { name: '빈 문자열끼리(no-op)', before: '', after: '', expected: null },
    { name: '빈 문자열 → 한 글자(삽입)', before: '', after: '가', expected: { start: 0, end: 0, text: '가' } },
    { name: '한 글자 → 빈 문자열(삭제)', before: '가', after: '', expected: { start: 0, end: 1, text: '' } },
    { name: '끝에 삽입', before: '한글', after: '한글!', expected: { start: 2, end: 2, text: '!' } },
    { name: '앞에 삽입', before: '한글', after: '!한글', expected: { start: 0, end: 0, text: '!' } },
    { name: '중간에 삽입', before: '가나다', after: '가나X다', expected: { start: 2, end: 2, text: 'X' } },
    { name: '앞 한 글자 삭제', before: '가나다', after: '나다', expected: { start: 0, end: 1, text: '' } },
    { name: '중간 한 글자 삭제', before: '가나다', after: '가다', expected: { start: 1, end: 2, text: '' } },
    { name: '끝 한 글자 삭제', before: '가나다', after: '가나', expected: { start: 2, end: 3, text: '' } },
    { name: '앞 한 글자 치환', before: '가나다', after: '냐나다', expected: { start: 0, end: 1, text: '냐' } },
    { name: '중간 한 글자 치환', before: '가나다라', after: '가냐다라', expected: { start: 1, end: 2, text: '냐' } },
    { name: '끝 한 글자 치환', before: '가나다', after: '가나랴', expected: { start: 2, end: 3, text: '랴' } },
    { name: '한글 문장 중간 단어 삽입', before: '한글 테스트', after: '한글 긴 테스트', expected: { start: 3, end: 3, text: '긴 ' } },
    { name: '영문 한 단어 치환', before: 'Hello world', after: 'Hello brave world', expected: { start: 6, end: 6, text: 'brave ' } },
    // 연속 동일 문자 — 접두사 우선, 접두사+접미사 비겹침.
    { name: 'aaa → aaaa (접두사 우선 삽입)', before: 'aaa', after: 'aaaa', expected: { start: 3, end: 3, text: 'a' } },
    { name: 'aaa → aa (접두사 우선 삭제)', before: 'aaa', after: 'aa', expected: { start: 2, end: 3, text: '' } },
    { name: 'aaaa → aaa', before: 'aaaa', after: 'aaa', expected: { start: 3, end: 4, text: '' } },
    { name: 'aaab → aab', before: 'aaab', after: 'aab', expected: { start: 2, end: 3, text: '' } },
    { name: 'abab → ababab', before: 'abab', after: 'ababab', expected: { start: 4, end: 4, text: 'ab' } },
    // 서로게이트 쌍(UTF-16 2코드 유닛) — 경계 밀기.
    { name: '이모지 치환', before: '😀', after: '😁', expected: { start: 0, end: 2, text: '😁' } },
    { name: '이모지 사이 문자 치환', before: 'a😀b', after: 'a😁b', expected: { start: 1, end: 3, text: '😁' } },
    { name: '이모지 삭제', before: 'a😀b', after: 'ab', expected: { start: 1, end: 3, text: '' } },
    { name: '이모지 앞에 삽입', before: '😀ab', after: 'X😀ab', expected: { start: 0, end: 0, text: 'X' } },
    { name: '이모지 뒤에 삽입', before: 'ab😀', after: 'ab😀X', expected: { start: 4, end: 4, text: 'X' } },
    { name: '이모지 연속', before: '😀😀', after: '😀😀😀', expected: { start: 4, end: 4, text: '😀' } },
    { name: '같은 하위 서로게이트·다른 상위 서로게이트', before: '\uD83D\uDE00', after: '\uD83E\uDE00', expected: { start: 0, end: 2, text: '\uD83E\uDE00' } },
    { name: '서로게이트 사이에 다른 문자', before: 'x\uD83D\uDE00y', after: 'x\uD83D\uDE00Zy', expected: { start: 3, end: 3, text: 'Z' } },
  ];

  for (const entry of cases) {
    it(entry.name, () => {
      const edit = computeMinimalTextEdit(entry.before, entry.after);
      expect(edit).toEqual(entry.expected);
      expectValidEdit(entry.before, entry.after, edit);
    });
  }

  it('결정적 무작위 문자열에서도 재구성·경계 불변식을 만족한다', () => {
    // 한글·영문·공백·이모지(서로게이트 쌍)를 섞은 고정 시드 문자열 쌍 300개.
    const alphabet = ['a', 'b', ' ', '가', '나', '😀', '😁', '\uDE00'];
    let seed = 0x5eed1234;
    const next = (): number => {
      seed = (seed * 1664525 + 1013904223) >>> 0;
      return seed;
    };
    const randomText = (): string => {
      const length = next() % 9;
      let out = '';
      for (let index = 0; index < length; index += 1) out += alphabet[next() % alphabet.length];
      return out;
    };
    for (let round = 0; round < 300; round += 1) {
      const before = randomText();
      // after = before의 일부를 지우고 다른 조각을 끼워 넣거나 그대로 둔다.
      const cut = next() % (before.length + 1);
      const end = cut + (next() % (before.length - cut + 1));
      const after = before.slice(0, cut) + randomText() + before.slice(end);
      const edit = computeMinimalTextEdit(before, after);
      expectValidEdit(before, after, edit);
      if (edit !== null) {
        // 치환 구간 길이는 문단 전체 길이보다 커질 수 없고, 양 끝의 추가 일치가 남지 않는다.
        expect(edit.end - edit.start).toBeLessThanOrEqual(before.length);
      }
    }
  });
});
