/**
 * 문단 인라인 편집의 최소 변경 구간 계산 — R1.1 서식 보존 교정.
 *
 * 엔진의 `docx.text.edit`·`pptx.text.edit`는 `[start, end)` 범위 **밖의 런을 원문 그대로**
 * 다시 쓰고, 범위에 걸친 경계만 시작 쪽 런의 `rPr`를 복제해 나눈다. 따라서 한 글자만 고칠 때
 * 문단 전체(`[0, length)`)를 치환으로 보내면 모든 런이 시작 런의 서식 하나로 합쳐져
 * 굵기·기울임·색상 같은 혼합 서식이 사라진다. 여기서는 바뀐 최소 구간만 골라 그 손실을 막는다.
 *
 * 오프셋은 엔진과 같은 **UTF-16 코드 유닛(JS 문자열 인덱스)** 이며, 서로게이트 쌍을 가르는
 * 경계는 두 코드 유닛을 함께 선택/치환하도록 밀어 둔다(엔진은 쌍 중간 오프셋을 INVALID_REQUEST로
 * 거부한다).
 */

export interface MinimalTextEdit {
  /** 치환 시작(포함) — UTF-16 코드 유닛 인덱스. */
  readonly start: number;
  /** 치환 끝(제외) — UTF-16 코드 유닛 인덱스. */
  readonly end: number;
  /** `[start, end)` 자리에 들어갈 새 텍스트. */
  readonly text: string;
}

function isHighSurrogate(code: number): boolean {
  return code >= 0xd800 && code <= 0xdbff;
}

function isLowSurrogate(code: number): boolean {
  return code >= 0xdc00 && code <= 0xdfff;
}

/** 오프셋이 서로게이트 쌍 사이에 있는가(앞이 상위, 뒤가 하위). */
function splitsSurrogatePair(text: string, offset: number): boolean {
  return (
    offset > 0 &&
    offset < text.length &&
    isHighSurrogate(text.charCodeAt(offset - 1)) &&
    isLowSurrogate(text.charCodeAt(offset))
  );
}

/**
 * `before` → `after` 로 바꾸는 최소 변경 구간을 돌려준다. 같으면 `null`.
 *
 * 공통 접두사를 먼저 최대한 취하고(접두사 우선), 남은 구간에서 공통 접미사를 겹치지 않게
 * 취한다(`start + suffix <= min(before.length, after.length)`). 접두사 경계가 서로게이트 쌍의
 * 상위 유닛만 포함하게 되면 그 1유닛을 빼서 쌍 전체를 치환 범위에 넣고, 접미사 경계가 하위
 * 유닛만 포함하게 되면 그 1유닛을 빼서 쌍 전체를 치환 범위 밖으로 남긴다.
 */
export function computeMinimalTextEdit(before: string, after: string): MinimalTextEdit | null {
  if (before === after) return null;

  const minLength = Math.min(before.length, after.length);

  // 공통 접두사 — 접두사 우선(반복 문자에서 앞쪽에 삽입 지점을 둔다).
  let start = 0;
  while (start < minLength && before.charCodeAt(start) === after.charCodeAt(start)) start += 1;

  // 공통 접미사 — 접두사와 겹치지 않도록 start까지로 제한한다.
  let suffix = 0;
  const maxSuffix = minLength - start;
  while (
    suffix < maxSuffix &&
    before.charCodeAt(before.length - 1 - suffix) === after.charCodeAt(after.length - 1 - suffix)
  ) {
    suffix += 1;
  }

  // 접두사 경계가 서로게이트 쌍을 가르면(상위 유닛만 일치) 상위 유닛을 치환 범위에 포함한다.
  while (start > 0 && (splitsSurrogatePair(before, start) || splitsSurrogatePair(after, start))) {
    start -= 1;
  }

  // 접미사 시작이 서로게이트 쌍을 가르면(하위 유닛만 일치) 그 하위 유닛을 접미사에서 뺀다.
  while (
    suffix > 0 &&
    (splitsSurrogatePair(before, before.length - suffix) || splitsSurrogatePair(after, after.length - suffix))
  ) {
    suffix -= 1;
  }

  const endBefore = before.length - suffix;
  const endAfter = after.length - suffix;

  return {
    start,
    end: endBefore,
    text: after.slice(start, endAfter),
  };
}
