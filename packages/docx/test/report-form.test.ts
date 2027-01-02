/**
 * 1페이지 양식 채우기 — 템플릿 토큰 일괄 치환과, 변경 전체를 트랜잭션 하나로 적용하는 경로.
 * (MicroAgent 직결: 변경 목록을 한 번에 보여주고 한 번만 승인받는다.)
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { invokeFunction } from '@pkpilot0026/core';
import { DocxDocument } from '@pkpilot0026/docx';
import { unzipMap } from '@pkpilot0026/opc';

const TABLE = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/docx/golden/03-table.docx', import.meta.url))),
);

/** 토큰이 가나다·알파벳 순과 다르게 놓이고, 값의 길이가 모두 토큰과 다른 문서. */
function form(...paragraphs: string[]): DocxDocument {
  const doc = DocxDocument.open(TABLE);
  paragraphs.forEach((text, index) => {
    const inserted = doc.insertParagraph({ index, text });
    expect(inserted.ok).toBe(true);
  });
  return DocxDocument.open(doc.save());
}
const texts = (doc: DocxDocument): string[] => doc.paragraphs().map((paragraph) => paragraph.text);

describe('템플릿 토큰 일괄 치환', () => {
  it('길이가 다른 값 여러 개를 문서 순서와 관계없이 한 번에 채운다', () => {
    const doc = form('{{title}}', '작성일: {{date}} / {{title}}', '{{summary}}', '{{action}}');
    const filled = doc.templateFill({
      values: { action: '조치', date: '2026-12-25', summary: '아주 긴 요약 <문장> & 기호까지 그대로 들어간다', title: '실적 보고서' },
      missing: 'fail',
    });
    expect(filled.ok).toBe(true);
    if (!filled.ok) return;
    expect(filled.value.filled.map((entry) => [entry.key, entry.count])).toEqual([
      ['action', 1], ['date', 1], ['summary', 1], ['title', 2],
    ]);
    const reopened = DocxDocument.open(doc.save());
    expect(texts(reopened).slice(0, 4)).toEqual([
      '실적 보고서', '작성일: 2026-12-25 / 실적 보고서', '아주 긴 요약 <문장> & 기호까지 그대로 들어간다', '조치',
    ]);
    expect(reopened.validate().ok).toBe(true);
  });

  it('한글 토큰을 인식하고, 값이 없으면 fail로 거부한다', () => {
    const doc = form('{{제목}}', '{{ 작성일 }}');
    expect(doc.templateInspect().tokens.map((token) => token.key)).toEqual(['작성일', '제목']);
    const refused = doc.templateFill({ values: { 제목: '보고' }, missing: 'fail' });
    expect(refused.ok).toBe(false);
    if (!refused.ok) expect(refused.error.code).toBe('TARGET_NOT_FOUND');
    expect(texts(doc).slice(0, 2)).toEqual(['{{제목}}', '{{ 작성일 }}']);
  });

  it('missing: keep/empty와 null 값의 뜻을 지키고, 쓰지 않은 키를 알린다', () => {
    const keep = form('{{a}}|{{b}}|{{c}}');
    const kept = keep.templateFill({ values: { a: 'A', b: null, 없는칸: 'x' } });
    expect(kept.ok && [kept.value.missing, kept.value.unused]).toEqual([['c'], ['없는칸']]);
    expect(texts(keep)[0]).toBe('A|{{b}}|{{c}}');
    const empty = form('{{a}}|{{b}}|{{c}}');
    expect(empty.templateFill({ values: { a: 'A', b: null }, missing: 'empty' }).ok).toBe(true);
    expect(texts(empty)[0]).toBe('A||');
  });

  it('넣은 값 안의 {{…}}와 객체 내장 이름은 토큰으로 다시 풀지 않는다', () => {
    const doc = form('{{a}}/{{b}}/{{constructor}}');
    expect(doc.templateFill({ values: { a: '{{b}}', b: '값' } }).ok).toBe(true);
    expect(texts(doc)[0]).toBe('{{b}}/값/{{constructor}}');
  });
});

describe('보고서 작성을 트랜잭션 하나로', () => {
  const rows = [['서울', '112.5%'], ['부산', '90.0%'], ['대구', '105.0%']];
  const changes: Array<{ functionId: string; request: unknown }> = [
    { functionId: 'docx.template.fill', request: { values: { 제목: '11월 실적 보고', 요약: '달성률 100.3%' }, missing: 'fail' } },
    ...rows.map(() => ({ functionId: 'docx.table.insertRow', request: { table: 0, templateRow: 1 } })),
    ...rows.flatMap((row, r) => row.map((text, col) => ({ functionId: 'docx.table.setCellText', request: { table: 0, row: r + 1, col, text } }))),
  ];

  it('배치는 같은 표를 두 번 바꾸면 충돌로 거부한다 — 순서가 있는 변경은 트랜잭션을 쓴다', () => {
    const doc = form('{{제목}}', '{{요약}}');
    const before = doc.save();
    const result = doc.batchExecute({ operations: changes.map((change, index) => ({ operationId: `op-${index}`, ...change })) });
    expect(JSON.stringify(result)).toContain('BATCH_CONFLICT');
    expect(doc.save()).toEqual(before);
  });

  const apply = (doc: DocxDocument, transactionId: string, change: { functionId: string; request: unknown }) =>
    invokeFunction(doc, { functionId: 'docx.transaction.apply', request: { transactionId, ...change } });

  it('칸 채우기·행 추가·셀 쓰기를 순서대로 적용하고 한 번에 되돌린다', async () => {
    const doc = form('{{제목}}', '{{요약}}');
    const before = doc.save();
    const { transactionId } = doc.transactionBegin();
    for (const change of changes) {
      const applied = await apply(doc, transactionId, change);
      expect(applied.ok, JSON.stringify(applied.error)).toBe(true);
    }
    doc.transactionCommit({ transactionId });
    const saved = DocxDocument.open(doc.save());
    expect(texts(saved).slice(0, 2)).toEqual(['11월 실적 보고', '달성률 100.3%']);
    for (const cell of rows.flat()) expect(new TextDecoder().decode(unzipMap(doc.save()).get('word/document.xml')!)).toContain(cell);
    expect(saved.validate().ok).toBe(true);
    doc.undo();
    expect(doc.save()).toEqual(before);
  });

  it('중간에 실패하면 취소해 아무것도 남기지 않는다', async () => {
    const doc = form('{{제목}}', '{{요약}}');
    const before = doc.save();
    const { transactionId } = doc.transactionBegin();
    expect((await apply(doc, transactionId, changes[0]!)).ok).toBe(true);
    const bad = await apply(doc, transactionId, { functionId: 'docx.table.setCellText', request: { table: 0, row: 999, col: 0, text: 'x' } });
    expect(bad.ok).toBe(false);
    doc.transactionAbort({ transactionId });
    expect(doc.save()).toEqual(before);
  });
});
