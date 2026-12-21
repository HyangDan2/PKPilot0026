/**
 * R1.1 M-1 / B2 — DOCX 본문 인라인 편집 순수 계산·엔진 연동 테스트.
 *
 * 문단 인라인 편집(`docx.text.edit`), Enter 분할(`docx.paragraph.split`),
 * 선두 Backspace 병합(`docx.paragraph.merge`)과 표 경계 거부, 본문 문단 주소 정합
 * (`buildDocxPreview`가 엔진 `paragraphs()` 주소를 쓰는지)을 실제 엔진으로 확인한다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { docxMergeOp, docxSplitOp, docxTextCommitOp, mergeParagraphText, splitParagraphText } from '../docx-edit';
import { openOfficeDocument } from '../office';
import type { OfficeDocument } from '../office';
import { applyOfficeEdit } from '../office-edit';
import { buildDocxPreview } from '../preview';

const fixture = (path: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../../../fixtures/${path}`, import.meta.url))));

const DOCX = fixture('docx/complex-report.docx');

async function openReport(): Promise<OfficeDocument> {
  return openOfficeDocument(DOCX, 'complex-report.docx', 'docx');
}

describe('docx-edit — 순수 요청·캐럿 계산', () => {
  it('문단 텍스트 커밋 — 바뀐 점이 없으면 null, 있으면 최소 변경 구간만 docx.text.edit + mergeKey', () => {
    expect(docxTextCommitOp('word/document.xml', 2, '같음', '같음')).toBeNull();
    // 문단 전체([0,5))가 아니라 실제로 바뀐 첫 글자 [0,1)만 치환한다.
    expect(docxTextCommitOp('word/document.xml', 2, '옛 텍스트', '새 텍스트')).toEqual({
      functionId: 'docx.text.edit',
      request: {
        kind: 'paragraph',
        partName: 'word/document.xml',
        paragraphIndex: 2,
        start: 0,
        end: 1,
        text: '새',
        expectedText: '옛 텍스트',
      },
      label: '문단 편집',
      targetRef: 'docx:word/document.xml:p:2',
      mergeKey: 'docx:text:word/document.xml:2',
    });
  });

  it('문단 텍스트 커밋 — 한 글자 삽입·삭제·중간 치환은 그 최소 구간만 보낸다', () => {
    const requestOf = (before: string, after: string): Record<string, unknown> =>
      docxTextCommitOp('word/document.xml', 1, before, after)?.request as Record<string, unknown>;
    expect(requestOf('혼합 서식 문단', '혼합 서식 문단!')).toEqual({
      kind: 'paragraph',
      partName: 'word/document.xml',
      paragraphIndex: 1,
      start: 8,
      end: 8,
      text: '!',
      expectedText: '혼합 서식 문단',
    });
    expect(requestOf('혼합 서식 문단', '혼합 서식 단')).toMatchObject({ start: 6, end: 7, text: '' });
    expect(requestOf('혼합 서식 문단', '혼합 형식 문단')).toMatchObject({ start: 3, end: 4, text: '형' });
    // 이모지(서로게이트 쌍) 치환은 두 코드 유닛을 함께 덮는다.
    expect(requestOf('가😀나', '가😁나')).toMatchObject({ start: 1, end: 3, text: '😁' });
  });

  it('분할·병합 요청', () => {
    expect(docxSplitOp(2, 10, 'Independent paragraph')).toEqual({
      functionId: 'docx.paragraph.split',
      request: { index: 2, offset: 10, expectedText: 'Independent paragraph' },
      label: '문단 나누기',
      targetRef: 'docx:p:2',
    });
    expect(docxMergeOp(1)).toEqual({
      functionId: 'docx.paragraph.merge',
      request: { index: 1 },
      label: '문단 합치기',
      targetRef: 'docx:p:1',
    });
  });

  it('캐럿 위치 분할과 병합 텍스트', () => {
    expect(splitParagraphText('가나다라', 2)).toEqual({ left: '가나', right: '다라', offset: 2 });
    expect(splitParagraphText('가나', 99)).toEqual({ left: '가나', right: '', offset: 2 });
    expect(splitParagraphText('가나', -3)).toEqual({ left: '', right: '가나', offset: 0 });
    expect(splitParagraphText('가나', null)).toEqual({ left: '가나', right: '', offset: 2 });
    expect(mergeParagraphText('왼쪽', '오른쪽')).toBe('왼쪽오른쪽');
  });
});

describe('DOCX 엔진 연동 — 커널 경유 인라인 편집', () => {
  it('본문 문단 주소는 엔진 paragraphs() 기준 — 표 뒤 문단도 같은 인덱스로 편집된다', async () => {
    const doc = await openReport();
    const paragraphs = doc.bodyParagraphs();
    expect(paragraphs.length).toBe(11);
    expect(paragraphs[9]?.text).toBe('Second section below (section break).');

    const preview = buildDocxPreview(doc, 0);
    const paragraphBlocks = preview.blocks.filter(
      (block): block is Extract<(typeof preview.blocks)[number], { kind: 'paragraph' }> => block.kind === 'paragraph',
    );
    // 빈 문단(8)도 본문 직계 문단으로 표시되고, 표 뒤 문단은 엔진 인덱스(9)와 같다.
    expect(paragraphBlocks.map((block) => block.index)).toEqual([0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
    expect(paragraphBlocks[9]?.text).toBe('Second section below (section break).');
    expect(preview.blocks.some((block) => block.kind === 'table' && block.index === 0)).toBe(true);

    const before = paragraphs[2]?.text as string;
    const op = docxTextCommitOp('word/document.xml', 2, before, '직접 편집한 문단');
    expect(op).not.toBeNull();
    const result = await applyOfficeEdit(doc, null, op!.functionId, op!.request, {
      label: op!.label,
      ...(op!.targetRef === undefined ? {} : { targetRef: op!.targetRef }),
      ...(op!.mergeKey === undefined ? {} : { mergeKey: op!.mergeKey, coalesce: true }),
    });
    expect(result.ok).toBe(true);
    expect(doc.bodyParagraphs()[2]?.text).toBe('직접 편집한 문단');
  });

  it('Enter 분할 → 문단이 하나 늘고 오른쪽 조각이 새 문단이 된다', async () => {
    const doc = await openReport();
    const before = doc.bodyParagraphs()[2]?.text as string;
    const result = await applyOfficeEdit(doc, null, 'docx.paragraph.split', docxSplitOp(2, 10, before).request);
    expect(result.ok).toBe(true);
    const value = result.ok ? (result.value as { insertedIndex: number; left: string; right: string }) : null;
    expect(value?.insertedIndex).toBe(3);
    expect(value?.left).toBe(before.slice(0, 10));
    expect(value?.right).toBe(before.slice(10));

    const paragraphs = doc.bodyParagraphs();
    expect(paragraphs).toHaveLength(12);
    expect(paragraphs[2]?.text).toBe(before.slice(0, 10));
    expect(paragraphs[3]?.text).toBe(before.slice(10));
  });

  it('선두 Backspace 병합 → 앞 문단 끝에 이어 붙는다', async () => {
    const doc = await openReport();
    const merged = await applyOfficeEdit(doc, null, 'docx.paragraph.merge', docxMergeOp(1).request);
    expect(merged.ok).toBe(true);
    const paragraphs = doc.bodyParagraphs();
    expect(paragraphs).toHaveLength(10);
    expect(paragraphs[1]?.text).toContain('target run.');
    expect(paragraphs[1]?.text).toContain('Independent paragraph');
  });

  it('표를 사이에 둔 문단 병합은 엔진이 거부한다(기존 안내 토스트 경로)', async () => {
    const doc = await openReport();
    const result = await applyOfficeEdit(doc, null, 'docx.paragraph.merge', docxMergeOp(8).request);
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.error.code).toBe('UNSUPPORTED_FEATURE');
      expect(result.error.message).toContain('인접한 w:p 형제');
    }
    // 문서는 그대로다.
    expect(doc.bodyParagraphs()).toHaveLength(11);
  });
});
