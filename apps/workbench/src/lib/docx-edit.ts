/**
 * DOCX 본문 인라인 편집 순수 계산 — R1.1 M-1 / B2.
 *
 * 문단 인라인 편집 커밋(`docx.text.edit`), Enter 분할(`docx.paragraph.split`),
 * 선두 Backspace 병합(`docx.paragraph.merge`)의 계약 요청을 만든다. 캐럿 위치 계산과
 * 문단 텍스트 결합은 DOM 없이 검증 가능한 순수 함수다.
 */
import { computeMinimalTextEdit } from './text-diff';

export interface DocxOp {
  readonly functionId: string;
  readonly request: Record<string, unknown>;
  readonly label: string;
  readonly targetRef?: string;
  readonly mergeKey?: string;
}

/**
 * 바뀐 최소 구간만 `docx.text.edit`로 바꾼다(바뀐 점이 없으면 null).
 *
 * 범위 밖 런은 엔진이 원문 그대로 다시 쓰므로, 문단 전체가 아니라 최소 구간을 보내야
 * 미편집 런의 혼합 서식(굵게·기울임·색상 등)이 보존된다(R1.1 초설이 감사 Major 교정).
 */
export function docxTextCommitOp(
  partName: string,
  paragraphIndex: number,
  before: string,
  after: string,
): DocxOp | null {
  const edit = computeMinimalTextEdit(before, after);
  if (edit === null) return null;
  return {
    functionId: 'docx.text.edit',
    request: {
      kind: 'paragraph',
      partName,
      paragraphIndex,
      start: edit.start,
      end: edit.end,
      text: edit.text,
      expectedText: before,
    },
    label: '문단 편집',
    targetRef: `docx:${partName}:p:${paragraphIndex}`,
    mergeKey: `docx:text:${partName}:${paragraphIndex}`,
  };
}

/** Enter — 캐럿 위치에서 문단을 둘로 나눈다. `expectedText`는 분할 직전 문단 평문이어야 한다. */
export function docxSplitOp(index: number, offset: number, expectedText: string): DocxOp {
  return {
    functionId: 'docx.paragraph.split',
    request: { index, offset, expectedText },
    label: '문단 나누기',
    targetRef: `docx:p:${index}`,
  };
}

/** 문단 선두 Backspace — `leftIndex` 문단과 `leftIndex+1` 문단을 합친다. */
export function docxMergeOp(leftIndex: number): DocxOp {
  return {
    functionId: 'docx.paragraph.merge',
    request: { index: leftIndex },
    label: '문단 합치기',
    targetRef: `docx:p:${leftIndex}`,
  };
}

export interface SplitText {
  readonly left: string;
  readonly right: string;
  readonly offset: number;
}

/** 캐럿 위치를 문단 길이 안으로 묶어 왼쪽·오른쪽 조각으로 나눈다. */
export function splitParagraphText(text: string, caret: number | null | undefined): SplitText {
  const offset = Math.min(Math.max(caret ?? text.length, 0), text.length);
  return { left: text.slice(0, offset), right: text.slice(offset), offset };
}

/** 병합 결과 텍스트 — 엔진 `docx.paragraph.merge`는 왼쪽 끝에 오른쪽을 이어 붙인다. */
export function mergeParagraphText(left: string, right: string): string {
  return left + right;
}
