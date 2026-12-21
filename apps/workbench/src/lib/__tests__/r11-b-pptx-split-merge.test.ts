/**
 * R1.1 M-2·M-3 — PPTX 문단 수 변경 경로(Enter 분할 · 문단 선두 Backspace 병합)와
 * 원자적 실행(한 동작 = Undo 1단계 · 중간 실패 시 문서 무변경) 유닛 검증.
 *
 * 픽스처: `fixtures/pptx/complex-deck.pptx` slide3 도형 4를 **2문단**으로 패치한다.
 *  - 문단 0: `제목` — 단락 서식 `a:pPr algn="ctr"`, 굵게 파랑 24pt 런 1개
 *  - 문단 1: `굵게`(굵게+초록 14pt) + ` 일반`(일반 회색 14pt) 혼합 2런,
 *            단락 서식 `a:pPr marL lvl="1" algn="r"` + `a:buChar`
 * 문단 0 가운데 Enter / 문단 1 선두 Backspace 뒤에도 **손대지 않은 문단 1의 런 서식(a:rPr)과
 * 단락 서식(a:pPr)** 이 그대로인지, 저장(export) XML을 직접 파싱해 단언한다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { openOfficeDocument } from '../office';
import type { OfficeDocument } from '../office';
import { runOfficeOpsWithDocument } from '../office-edit';
import type { OfficeOp } from '../office-edit';
import { pptxMergeOp, pptxMultilinePasteOps, pptxSplitOp, pptxTextCommitOp, textCommitOps } from '../pptx-edit';

const fixture = (path: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../../../fixtures/${path}`, import.meta.url))));

const COMPLEX_DECK = fixture('pptx/complex-deck.pptx');

const MIXED_PARAGRAPH_TXBODY =
  '<p:txBody><a:bodyPr wrap="square"><a:spAutoFit/></a:bodyPr><a:lstStyle/>' +
  '<a:p><a:pPr algn="ctr"/>' +
  '<a:r><a:rPr sz="2400" b="1" i="0" u="none"><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill></a:rPr><a:t>제목</a:t></a:r>' +
  '</a:p>' +
  '<a:p><a:pPr marL="457200" lvl="1" algn="r"><a:buChar char="•"/></a:pPr>' +
  '<a:r><a:rPr sz="1400" b="1" i="0" u="none"><a:solidFill><a:srgbClr val="2E7D32"/></a:solidFill></a:rPr><a:t>굵게</a:t></a:r>' +
  '<a:r><a:rPr sz="1400" b="0" i="0" u="none"><a:solidFill><a:srgbClr val="666666"/></a:solidFill></a:rPr><a:t> 일반</a:t></a:r>' +
  '</a:p>' +
  '</p:txBody>';

/** slide3 도형 4를 2문단(앞: 제목 / 뒤: 혼합 서식 + 단락 서식)으로 패치한 테스트용 픽스처. */
function mixedParagraphDeck(): Uint8Array {
  const files = unzipSync(COMPLEX_DECK);
  const slide3 = strFromU8(files['ppt/slides/slide3.xml']!);
  const shapeStart = slide3.indexOf('<p:cNvPr id="4"');
  if (shapeStart < 0) throw new Error('slide3 도형 4를 찾지 못했다');
  const txStart = slide3.indexOf('<p:txBody>', shapeStart);
  const txEnd = slide3.indexOf('</p:txBody>', txStart) + '</p:txBody>'.length;
  const patched = slide3.slice(0, txStart) + MIXED_PARAGRAPH_TXBODY + slide3.slice(txEnd);
  files['ppt/slides/slide3.xml'] = strToU8(patched);
  return zipSync(files);
}

const MIXED_DECK = mixedParagraphDeck();

function slide3Xml(bytes: Uint8Array): string {
  return strFromU8(unzipSync(bytes)['ppt/slides/slide3.xml']!);
}

/** 슬라이드 XML에서 도형(`p:cNvPr id`)의 `a:p` 문단 XML 목록을 문서 순서로 꺼낸다. */
function shapeParagraphXmls(slideXml: string, shapeId: string): string[] {
  const shapeStart = slideXml.indexOf(`<p:cNvPr id="${shapeId}"`);
  if (shapeStart < 0) throw new Error(`도형 ${shapeId}를 찾지 못했다`);
  const txStart = slideXml.indexOf('<p:txBody>', shapeStart);
  const txEnd = slideXml.indexOf('</p:txBody>', txStart);
  const txBody = slideXml.slice(txStart, txEnd);
  return [...txBody.matchAll(/<a:p\b[^>]*>[\s\S]*?<\/a:p>/g)].map((match) => match[0]);
}

/** 문단 XML에서 런(텍스트, rPr 원문) 목록. */
function paragraphRuns(paragraphXml: string): Array<{ text: string; rPr: string }> {
  return [...paragraphXml.matchAll(/<a:r\b[^>]*>[\s\S]*?<\/a:r>/g)].map((match) => {
    const raw = match[0];
    const rPr = /<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>|<a:rPr\b[^>]*\/>/.exec(raw)?.[0] ?? '';
    const text = (/<a:t\b[^>]*>([\s\S]*?)<\/a:t>/.exec(raw)?.[1] ?? '')
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&amp;/g, '&');
    return { text, rPr };
  });
}

function paragraphPPr(paragraphXml: string): string {
  return /<a:pPr\b[^>]*>[\s\S]*?<\/a:pPr>|<a:pPr\b[^>]*\/>/.exec(paragraphXml)?.[0] ?? '';
}

async function historyState(
  doc: OfficeDocument,
): Promise<{ undoDepth: number; redoDepth: number; undoLabel?: string; canUndo: boolean }> {
  const state = await doc.execute('pptx.history.state', {});
  if (!state.ok) throw new Error('pptx.history.state 실패');
  return state.value as { undoDepth: number; redoDepth: number; undoLabel?: string; canUndo: boolean };
}

function bytesEqual(a: Uint8Array, b: Uint8Array): boolean {
  return Buffer.from(a).equals(Buffer.from(b));
}

const SHAPE = { slideIndex: 3, shapeId: '4' } as const;

describe('MIXED_DECK 기준 픽스처 — 2문단(앞: 제목 / 뒤: 혼합 서식+단락 서식)', () => {
  it('도형 4는 문단 2개, 두 번째 문단은 런 2개(굵게+초록·일반 회색)와 lvl·algn·buChar 단락 서식을 가진다', async () => {
    const doc = await openOfficeDocument(MIXED_DECK, 'mixed-paragraph.pptx', 'pptx');
    const shape = doc.shapes(2).find((entry) => entry.shapeId === '4');
    expect(shape?.text).toBe('제목\n굵게 일반');
    expect(shape?.paragraphCount).toBe(2);

    const original = shapeParagraphXmls(slide3Xml(MIXED_DECK), '4');
    expect(original).toHaveLength(2);
    expect(paragraphPPr(original[0] as string)).toBe('<a:pPr algn="ctr"/>');
    const mixedRuns = paragraphRuns(original[1] as string);
    expect(mixedRuns.map((run) => run.text)).toEqual(['굵게', ' 일반']);
    expect(mixedRuns[0]?.rPr).toContain('b="1"');
    expect(mixedRuns[0]?.rPr).toContain('2E7D32');
    expect(mixedRuns[1]?.rPr).toContain('666666');
    expect(paragraphPPr(original[1] as string)).toBe('<a:pPr marL="457200" lvl="1" algn="r"><a:buChar char="•"/></a:pPr>');
  });
});

describe('M-2 — Enter 문단 분할(pptx.paragraph.split 1회) 뒤 미편집 문단 서식 보존', () => {
  it('앞 문단 가운데 split 1회 = Undo 1단계 · 뒤 문단의 a:rPr·a:pPr이 원문 그대로다', async () => {
    const doc = await openOfficeDocument(MIXED_DECK, 'mixed-paragraph.pptx', 'pptx');
    const originalXml = slide3Xml(MIXED_DECK);
    const originalParagraphs = shapeParagraphXmls(originalXml, '4');

    // "제" | "목" — 문단 0 가운데(offset 1)에서 분할한다. 위치 인덱스로 뒤 문단을 다시 쓰지 않는다.
    const outcome = await runOfficeOpsWithDocument(doc, [pptxSplitOp(SHAPE.slideIndex, SHAPE.shapeId, 0, 1, '제목')], {
      breakChain: true,
    });
    expect(outcome.ok).toBe(true);
    expect(outcome.results.map((result) => result.ok)).toEqual([true]);
    const history = await historyState(doc);
    expect(history.undoDepth).toBe(1);
    expect(history.undoLabel).toBe('문단 나누기');

    const exported = await doc.export();
    const paragraphs = shapeParagraphXmls(slide3Xml(exported), '4');
    expect(paragraphs).toHaveLength(3);
    // 분할된 문단 0·1 — 왼쪽은 "제", 새 오른쪽 문단은 "목"이고 두 문단 모두 pPr algn=ctr·rPr을 물려받는다.
    expect(paragraphRuns(paragraphs[0] as string).map((run) => run.text)).toEqual(['제']);
    expect(paragraphRuns(paragraphs[1] as string).map((run) => run.text)).toEqual(['목']);
    expect(paragraphPPr(paragraphs[0] as string)).toBe('<a:pPr algn="ctr"/>');
    expect(paragraphPPr(paragraphs[1] as string)).toBe('<a:pPr algn="ctr"/>');
    expect(paragraphRuns(paragraphs[1] as string)[0]?.rPr).toBe(paragraphRuns(paragraphs[0] as string)[0]?.rPr);
    // 손대지 않은 뒤 문단(원래 1번 → 이제 2번)은 XML 원문 그대로다 — 혼합 런 rPr·단락 pPr(buChar·lvl·algn) 보존.
    expect(paragraphs[2]).toBe(originalParagraphs[1]);
    expect(paragraphRuns(paragraphs[2] as string).map((run) => run.text)).toEqual(['굵게', ' 일반']);
    expect(paragraphPPr(paragraphs[2] as string)).toBe(paragraphPPr(originalParagraphs[1] as string));

    // 재개방 — 저장 바이트를 새로 열어 문단 3개·텍스트 확인.
    const reopened = await openOfficeDocument(exported, 'mixed-paragraph.pptx', 'pptx');
    const shape = reopened.shapes(2).find((entry) => entry.shapeId === '4');
    expect(shape?.text).toBe('제\n목\n굵게 일반');
    expect(shape?.paragraphCount).toBe(3);

    // Undo 1회 — 문단 수·텍스트·서식이 원문으로 복구된다.
    const undone = await doc.execute('pptx.history.undo', {});
    expect(undone.ok).toBe(true);
    expect(shapeParagraphXmls(slide3Xml(await doc.export()), '4')).toEqual(originalParagraphs);
    const restored = doc.shapes(2).find((entry) => entry.shapeId === '4');
    expect(restored?.text).toBe('제목\n굵게 일반');
    expect(restored?.paragraphCount).toBe(2);
    expect((await historyState(doc)).undoDepth).toBe(0);
  });
});

describe('M-2 — 문단 선두 Backspace 병합(pptx.paragraph.merge 1회) 뒤 유지 문단·병합 문단 서식 보존', () => {
  it('뒤 문단 선두 merge 1회 = Undo 1단계 · 뒤 문단 런 rPr·앞 문단 pPr이 그대로다', async () => {
    const doc = await openOfficeDocument(MIXED_DECK, 'mixed-paragraph.pptx', 'pptx');
    const originalParagraphs = shapeParagraphXmls(slide3Xml(MIXED_DECK), '4');
    const originalRuns0 = paragraphRuns(originalParagraphs[0] as string);
    const originalRuns1 = paragraphRuns(originalParagraphs[1] as string);

    // 문단 0과 1을 합친다(문단 1 선두에서 Backspace).
    const outcome = await runOfficeOpsWithDocument(doc, [pptxMergeOp(SHAPE.slideIndex, SHAPE.shapeId, 0)], {
      breakChain: true,
    });
    expect(outcome.ok).toBe(true);

    const history = await historyState(doc);
    expect(history.undoDepth).toBe(1);
    expect(history.undoLabel).toBe('문단 합치기');

    const exported = await doc.export();
    const paragraphs = shapeParagraphXmls(slide3Xml(exported), '4');
    expect(paragraphs).toHaveLength(1);
    const merged = paragraphs[0] as string;
    // 왼쪽(유지) 문단의 단락 서식이 남고, 두 문단의 런은 rPr 원문 그대로 이어 붙는다.
    expect(paragraphPPr(merged)).toBe(paragraphPPr(originalParagraphs[0] as string));
    const mergedRuns = paragraphRuns(merged);
    expect(mergedRuns.map((run) => run.text)).toEqual(['제목', '굵게', ' 일반']);
    expect(mergedRuns.map((run) => run.rPr)).toEqual([originalRuns0[0]?.rPr, originalRuns1[0]?.rPr, originalRuns1[1]?.rPr]);
    expect(mergedRuns[1]?.rPr).toContain('b="1"');
    expect(mergedRuns[1]?.rPr).toContain('2E7D32');
    expect(mergedRuns[2]?.rPr).toContain('666666');

    const reopened = await openOfficeDocument(exported, 'mixed-paragraph.pptx', 'pptx');
    const shape = reopened.shapes(2).find((entry) => entry.shapeId === '4');
    expect(shape?.text).toBe('제목굵게 일반');
    expect(shape?.paragraphCount).toBe(1);

    // Undo 1회 — 문단 2개·텍스트·서식이 원문 그대로 돌아온다.
    const undone = await doc.execute('pptx.history.undo', {});
    expect(undone.ok).toBe(true);
    expect(shapeParagraphXmls(slide3Xml(await doc.export()), '4')).toEqual(originalParagraphs);
    const restored = doc.shapes(2).find((entry) => entry.shapeId === '4');
    expect(restored?.paragraphCount).toBe(2);
    expect((await historyState(doc)).undoDepth).toBe(0);
  });
});

describe('M-3 — 복수 op 커밋은 엔진 트랜잭션으로 원자 실행(한 동작 = Undo 1단계 · 실패 시 무변경)', () => {
  it('텍스트 수정 직후 Enter([text.edit, split]) → Undo 1단계, undo 1회로 원문 문단 2개 복귀', async () => {
    const doc = await openOfficeDocument(MIXED_DECK, 'mixed-paragraph.pptx', 'pptx');
    const originalParagraphs = shapeParagraphXmls(slide3Xml(MIXED_DECK), '4');

    const edit = pptxTextCommitOp({ slideIndex: SHAPE.slideIndex, shapeId: SHAPE.shapeId, paragraphIndex: 0 }, '제목', '제목!');
    expect(edit).not.toBeNull();
    const ops: OfficeOp[] = [edit as OfficeOp, pptxSplitOp(SHAPE.slideIndex, SHAPE.shapeId, 0, 2, '제목!')];
    const outcome = await runOfficeOpsWithDocument(doc, ops, { breakChain: true });
    expect(outcome.ok).toBe(true);
    expect(outcome.results.map((result) => result.ok)).toEqual([true, true]);

    // text.edit + split 두 op가 한 트랜잭션 → Undo 1단계, 라벨은 마지막 동작(분할).
    const history = await historyState(doc);
    expect(history.undoDepth).toBe(1);
    expect(history.undoLabel).toBe('문단 나누기');

    const paragraphs = shapeParagraphXmls(slide3Xml(await doc.export()), '4');
    expect(paragraphs).toHaveLength(3);
    expect(paragraphRuns(paragraphs[0] as string).map((run) => run.text)).toEqual(['제목']);
    expect(paragraphRuns(paragraphs[1] as string).map((run) => run.text)).toEqual(['!']);
    expect(paragraphs[2]).toBe(originalParagraphs[1]);

    // Undo 1회로 텍스트 수정과 분할이 함께 되돌아간다.
    await doc.execute('pptx.history.undo', {});
    expect(shapeParagraphXmls(slide3Xml(await doc.export()), '4')).toEqual(originalParagraphs);
    expect(doc.shapes(2).find((entry) => entry.shapeId === '4')?.text).toBe('제목\n굵게 일반');
  });

  it('텍스트 수정 직후 선두 Backspace([text.edit, merge]) → Undo 1단계, undo 1회로 원문 복귀', async () => {
    const doc = await openOfficeDocument(MIXED_DECK, 'mixed-paragraph.pptx', 'pptx');
    const originalParagraphs = shapeParagraphXmls(slide3Xml(MIXED_DECK), '4');

    const edit = pptxTextCommitOp({ slideIndex: SHAPE.slideIndex, shapeId: SHAPE.shapeId, paragraphIndex: 1 }, '굵게 일반', '굵게! 일반');
    expect(edit).not.toBeNull();
    const outcome = await runOfficeOpsWithDocument(
      doc,
      [edit as OfficeOp, pptxMergeOp(SHAPE.slideIndex, SHAPE.shapeId, 0)],
      { breakChain: true },
    );
    expect(outcome.ok).toBe(true);
    expect((await historyState(doc)).undoDepth).toBe(1);
    expect((await historyState(doc)).undoLabel).toBe('문단 합치기');

    const shape = doc.shapes(2).find((entry) => entry.shapeId === '4');
    expect(shape?.paragraphCount).toBe(1);
    expect(shape?.text).toBe('제목굵게! 일반');

    await doc.execute('pptx.history.undo', {});
    expect(shapeParagraphXmls(slide3Xml(await doc.export()), '4')).toEqual(originalParagraphs);
  });

  it('중간 op 실패 주입 — [text.edit(정상), split(offset 범위 밖 실패)]는 abort되어 문서 전체 무변경', async () => {
    const doc = await openOfficeDocument(MIXED_DECK, 'mixed-paragraph.pptx', 'pptx');
    const beforeBytes = await doc.export();
    const beforeHistory = await historyState(doc);

    const edit = pptxTextCommitOp({ slideIndex: SHAPE.slideIndex, shapeId: SHAPE.shapeId, paragraphIndex: 0 }, '제목', '제목!');
    expect(edit).not.toBeNull();
    const ops: OfficeOp[] = [
      edit as OfficeOp,
      // 실패 주입 — offset이 문단 길이("제목!")를 넘어 엔진이 INVALID_REQUEST로 거부한다.
      pptxSplitOp(SHAPE.slideIndex, SHAPE.shapeId, 0, 999, '제목!'),
    ];
    const outcome = await runOfficeOpsWithDocument(doc, ops, { breakChain: true });
    expect(outcome.ok).toBe(false);
    expect(outcome.results.map((result) => result.ok)).toEqual([true, false]);
    expect(outcome.error?.code).toBe('INVALID_REQUEST');
    expect(outcome.error?.label).toBe('문단 나누기');

    // 앞 op(text.edit)까지 되돌려져 문서 전체가 시작 상태와 바이트 동일하고 Undo도 쌓이지 않는다.
    expect(bytesEqual(await doc.export(), beforeBytes)).toBe(true);
    expect(slide3Xml(await doc.export())).toBe(slide3Xml(MIXED_DECK));
    const shape = doc.shapes(2).find((entry) => entry.shapeId === '4');
    expect(shape?.text).toBe('제목\n굵게 일반');
    expect(shape?.paragraphCount).toBe(2);
    // 내용·Undo 스택은 시작 상태 그대로다. (엔진의 abort 반환이 실패 전에 다시 저장한 바이트를 거쳤므로
    // 리비전 문자열 id는 재계산될 수 있지만, 파트 다이제스트·export 바이트·히스토리는 무변경이다.)
    const afterHistory = await historyState(doc);
    expect(afterHistory.undoDepth).toBe(beforeHistory.undoDepth);
    expect(afterHistory.canUndo).toBe(beforeHistory.canUndo);
    expect(afterHistory.redoDepth).toBe(0);
    expect(afterHistory.undoLabel).toBeUndefined();
    expect(beforeHistory.canUndo).toBe(false);

    // 실패 뒤 이어서 정상 편집이 가능하다(트랜잭션이 열린 채 남지 않는다).
    const followUp = await runOfficeOpsWithDocument(doc, [pptxSplitOp(SHAPE.slideIndex, SHAPE.shapeId, 0, 1, '제목')]);
    expect(followUp.ok).toBe(true);
    expect(doc.shapes(2).find((entry) => entry.shapeId === '4')?.paragraphCount).toBe(3);
  });

  it('회귀 고정 — 엔진 pptx.batch.execute는 같은 슬라이드/도형 복수 op를 BATCH_CONFLICT로 거부한다(트랜잭션 채택 근거)', async () => {
    const doc = await openOfficeDocument(MIXED_DECK, 'mixed-paragraph.pptx', 'pptx');
    const beforeBytes = await doc.export();
    const editRequest = {
      slideIndex: SHAPE.slideIndex,
      shapeId: SHAPE.shapeId,
      paragraphIndex: 0,
      start: 2,
      end: 2,
      text: '!',
      expectedText: '제목',
    };
    const splitRequest = {
      slideIndex: SHAPE.slideIndex,
      shapeId: SHAPE.shapeId,
      paragraphIndex: 0,
      offset: 2,
      expectedText: '제목!',
    };
    for (const conflictScope of ['object', 'part'] as const) {
      const result = await doc.execute('pptx.batch.execute', {
        atomicity: 'all-or-nothing',
        conflictScope,
        operations: [
          { operationId: 'a', functionId: 'pptx.text.edit', request: editRequest },
          { operationId: 'b', functionId: 'pptx.paragraph.split', request: splitRequest },
        ],
      });
      expect(result.ok).toBe(true);
      if (result.ok) {
        const batch = result.value as {
          committed: boolean;
          results: Array<{ ok: boolean; error?: { code: string; message: string } }>;
        };
        expect(batch.committed).toBe(false);
        expect(batch.results[0]?.ok).toBe(false);
        expect(batch.results[0]?.error?.code).toBe('BATCH_CONFLICT');
        expect(batch.results[1]?.ok).toBe(false);
        expect(batch.results[1]?.error?.code).toBe('BATCH_CONFLICT');
      }
    }
    expect(bytesEqual(await doc.export(), beforeBytes)).toBe(true);
    expect(doc.shapes(2).find((entry) => entry.shapeId === '4')?.text).toBe('제목\n굵게 일반');
  });
});

describe('M-3 — 여러 줄 붙여넣기(pptxMultilinePasteOps) — text.edit + split×N을 한 트랜잭션으로', () => {
  it('줄바꿈을 문단 경계로 나눈다 — 선택 구간 치환 + 줄 경계 분할 순서', () => {
    // 한 줄 붙여넣기는 기본 텍스트 편집(보통 onChange) 경로다.
    expect(pptxMultilinePasteOps({ slideIndex: 3, shapeId: '4', paragraphIndex: 0 }, '제목', '제목', { start: 1, end: 1 }, '한줄')).toBeNull();

    // "제|목" 에서 "가\n나" 줄바꿈 포함 붙여넣기.
    const plan = pptxMultilinePasteOps(
      { slideIndex: 3, shapeId: '4', paragraphIndex: 0 },
      '제목',
      '제목',
      { start: 1, end: 1 },
      '가\n나',
    );
    expect(plan).not.toBeNull();
    expect(plan?.ops.map((op) => op.functionId)).toEqual(['pptx.text.edit', 'pptx.paragraph.split']);
    expect(plan?.ops[0]?.request).toMatchObject({ paragraphIndex: 0, start: 1, end: 1, text: '가나', expectedText: '제목' });
    expect(plan?.ops[1]?.request).toMatchObject({ paragraphIndex: 0, offset: 2, expectedText: '제가나목' });
    expect(plan).toMatchObject({ paragraphIndex: 1, value: '나목', caret: 1 });

    // 3줄 — 분할 2회가 이어진다(문단 index가 0, 1).
    const three = pptxMultilinePasteOps(
      { slideIndex: 3, shapeId: '4', paragraphIndex: 1 },
      ' 굵게 일반',
      ' 굵게 일반',
      { start: 0, end: 0 },
      'A\nB\nC',
    );
    expect(three?.ops.map((op) => op.functionId)).toEqual(['pptx.text.edit', 'pptx.paragraph.split', 'pptx.paragraph.split']);
    expect(three?.ops[1]?.request).toMatchObject({ paragraphIndex: 1, offset: 1, expectedText: 'ABC 굵게 일반' });
    expect(three?.ops[2]?.request).toMatchObject({ paragraphIndex: 2, offset: 1, expectedText: 'BC 굵게 일반' });
    expect(three).toMatchObject({ paragraphIndex: 3, value: 'C 굵게 일반', caret: 1 });
  });

  it('실제 엔진 — 여러 줄 붙여넣기(edit+split)는 한 트랜잭션 = Undo 1단계, undo 1회로 원문 복귀', async () => {
    const doc = await openOfficeDocument(MIXED_DECK, 'mixed-paragraph.pptx', 'pptx');
    const originalParagraphs = shapeParagraphXmls(slide3Xml(MIXED_DECK), '4');
    const plan = pptxMultilinePasteOps(
      { slideIndex: SHAPE.slideIndex, shapeId: SHAPE.shapeId, paragraphIndex: 0 },
      '제목',
      '제목',
      { start: 1, end: 1 },
      '가\n나',
    );
    expect(plan).not.toBeNull();
    expect(plan?.ops.length).toBeGreaterThan(1);
    const outcome = await runOfficeOpsWithDocument(doc, plan!.ops, { breakChain: true });
    expect(outcome.ok).toBe(true);
    const history = await historyState(doc);
    expect(history.undoDepth).toBe(1);
    expect(history.undoLabel).toBe('문단 나누기');

    const paragraphs = shapeParagraphXmls(slide3Xml(await doc.export()), '4');
    expect(paragraphs).toHaveLength(3);
    expect(doc.shapes(2).find((entry) => entry.shapeId === '4')?.text).toBe('제가\n나목\n굵게 일반');
    expect(paragraphs[2]).toBe(originalParagraphs[1]);

    await doc.execute('pptx.history.undo', {});
    expect(shapeParagraphXmls(slide3Xml(await doc.export()), '4')).toEqual(originalParagraphs);
  });
});

describe('M-3 — 단일 op 실행기의 히스토리 힌트(mergeKey·breakChain) 유지', () => {
  it('같은 문단 연속 text.edit 2회는 mergeKey로 Undo 1단위, breakChain(새 편집 세션)은 분리한다', async () => {
    const doc = await openOfficeDocument(MIXED_DECK, 'mixed-paragraph.pptx', 'pptx');
    const target = { slideIndex: SHAPE.slideIndex, shapeId: SHAPE.shapeId, paragraphIndex: 0 };
    const first = pptxTextCommitOp(target, '제목', '제목1');
    const second = pptxTextCommitOp(target, '제목1', '제목12');
    const third = pptxTextCommitOp(target, '제목12', '제목123');
    expect(first).not.toBeNull();
    expect(second).not.toBeNull();
    expect(third).not.toBeNull();

    expect((await runOfficeOpsWithDocument(doc, [first as OfficeOp], { breakChain: true })).ok).toBe(true);
    expect((await runOfficeOpsWithDocument(doc, [second as OfficeOp], { breakChain: false })).ok).toBe(true);
    let history = await historyState(doc);
    expect(history.undoDepth).toBe(1);
    expect(history.undoLabel).toBe('텍스트 편집');
    expect(doc.shapes(2).find((entry) => entry.shapeId === '4')?.text).toBe('제목12\n굵게 일반');

    // 새 편집 세션의 breakChain — 같은 mergeKey라도 별도 Undo 단위로 분리된다(D-7).
    expect((await runOfficeOpsWithDocument(doc, [third as OfficeOp], { breakChain: true })).ok).toBe(true);
    history = await historyState(doc);
    expect(history.undoDepth).toBe(2);

    await doc.execute('pptx.history.undo', {});
    expect(doc.shapes(2).find((entry) => entry.shapeId === '4')?.text).toBe('제목12\n굵게 일반');
    await doc.execute('pptx.history.undo', {});
    expect(doc.shapes(2).find((entry) => entry.shapeId === '4')?.text).toBe('제목\n굵게 일반');
  });
});

describe('M-2 — 위치 인덱스 대조 경로 제거 · 문단 수가 같은 인라인 편집은 최소 구간만', () => {
  it('pptxTextCommitOp는 바뀐 최소 구간만 보내고, 같은 텍스트면 null이다', () => {
    expect(pptxTextCommitOp({ slideIndex: 3, shapeId: '4', paragraphIndex: 1 }, '굵게 일반', '굵게 일반')).toBeNull();
    expect(pptxTextCommitOp({ slideIndex: 3, shapeId: '4', paragraphIndex: 1 }, '굵게 일반', '굵게! 일반')).toEqual({
      functionId: 'pptx.text.edit',
      request: {
        slideIndex: 3,
        shapeId: '4',
        paragraphIndex: 1,
        start: 2,
        end: 2,
        text: '!',
        expectedText: '굵게 일반',
      },
      label: '텍스트 편집',
      targetRef: 'pptx:3:4:p:1',
      mergeKey: 'pptx:text:3:4:1',
    });
    expect(pptxSplitOp(3, '4', 0, 1, '제목')).toMatchObject({
      functionId: 'pptx.paragraph.split',
      request: { slideIndex: 3, shapeId: '4', paragraphIndex: 0, offset: 1, expectedText: '제목' },
      label: '문단 나누기',
      targetRef: 'pptx:3:4:p:0',
    });
    expect(pptxMergeOp(3, '4', 0)).toMatchObject({
      functionId: 'pptx.paragraph.merge',
      request: { slideIndex: 3, shapeId: '4', paragraphIndex: 0 },
      label: '문단 합치기',
      targetRef: 'pptx:3:4:p:0',
    });
  });

  it('textCommitOps는 문단 수가 같은 편집에서만 최소 구간 치환을 만들고, 문단 수가 바뀌면 거부한다', () => {
    const target = { slideIndex: 1, shapeId: '2', paragraphCount: 2 };
    expect(textCommitOps(target, '제목\n굵게 일반', '제목\n굵게! 일반')).toEqual([
      {
        functionId: 'pptx.text.edit',
        request: { slideIndex: 1, shapeId: '2', paragraphIndex: 1, start: 2, end: 2, text: '!', expectedText: '굵게 일반' },
        label: '텍스트 편집',
        targetRef: 'pptx:1:2:p:1',
        mergeKey: 'pptx:text:1:2:1',
      },
    ]);
    expect(textCommitOps(target, '제목\n굵게 일반', '제목\n굵게 일반')).toEqual([]);
    // M-2 — 문단이 늘거나 줄어드는 입력은 위치 인덱스 대조로 다시 쓰지 않고 거부한다(캐럿 기반 split/merge 전용).
    expect(() => textCommitOps(target, '제목\n굵게 일반', '제목\n굵게 일반\n셋')).toThrow(/문단 수가 바뀌/);
    expect(() => textCommitOps(target, '제목\n굵게 일반', '합쳐진 제목')).toThrow(/문단 수가 바뀌/);
  });
});
