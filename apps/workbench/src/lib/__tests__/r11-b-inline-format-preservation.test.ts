/**
 * R1.1 서식 보존 교정 — 혼합 서식 문단의 인라인 편집(최소 변경 구간) → 저장 → 재개방 XML 검증.
 *
 * 초설이 독립 감사 Major: UI가 문단 전체(`start:0, end:before.length`)를 치환하면 엔진이
 * 시작 런 서식 하나로 문단을 합쳐 미편집 런의 굵게·기울임·색상·하이퍼링크 서식이 사라졌다.
 * 최소 구간만 보내면 엔진이 범위 밖 런을 원문 그대로 두어 서식이 보존되는지, 실제 엔진
 * export 결과의 XML로 확인한다. (UI 실제 경로 E2E는 `wo-r11-b-inline-format-preservation.spec.ts`)
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { docxTextCommitOp } from '../docx-edit';
import { openOfficeDocument } from '../office';
import type { OfficeDocument } from '../office';
import { applyOfficeEdit } from '../office-edit';
import { textCommitOps } from '../pptx-edit';

const fixture = (path: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../../../fixtures/${path}`, import.meta.url))));

const DOCX = fixture('docx/complex-report.docx');
const PPTX = fixture('pptx/complex-deck.pptx');

function decodeXmlText(raw: string): string {
  return raw
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');
}

function zipText(bytes: Uint8Array, path: string): string {
  const files = unzipSync(bytes);
  const data = files[path];
  if (data === undefined) throw new Error(`${path} missing`);
  return strFromU8(data);
}

/** 본문 직계 문단(index 0-based, 표 안 문단 제외) XML. */
function docxParagraphXml(documentXml: string, targetIndex: number): string {
  const bodyStart = documentXml.indexOf('<w:body>');
  const body = documentXml.slice(bodyStart + '<w:body>'.length);
  let cursor = 0;
  let index = 0;
  while (cursor < body.length) {
    const match = /<w:(p|tbl)\b[^>]*?(\/?)>/g;
    match.lastIndex = cursor;
    const next = match.exec(body);
    if (next === null) break;
    if (next[1] === 'tbl') {
      cursor = body.indexOf('</w:tbl>', next.index) + '</w:tbl>'.length;
      continue;
    }
    if (next[2] === '/') {
      if (index === targetIndex) return next[0];
      index += 1;
      cursor = next.index + next[0].length;
      continue;
    }
    const close = body.indexOf('</w:p>', next.index);
    const paragraph = body.slice(next.index, close + '</w:p>'.length);
    if (index === targetIndex) return paragraph;
    index += 1;
    cursor = close + '</w:p>'.length;
  }
  throw new Error(`paragraph ${targetIndex} missing`);
}

export interface DocxRun {
  readonly text: string;
  readonly rPr: string;
}

function docxRuns(paragraphXml: string): DocxRun[] {
  const runs: DocxRun[] = [];
  for (const match of paragraphXml.matchAll(/<w:r\b[^>]*>[\s\S]*?<\/w:r>/g)) {
    const raw = match[0];
    const rPr = /<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>|<w:rPr\b[^>]*\/>/.exec(raw)?.[0] ?? '';
    const text = decodeXmlText(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/.exec(raw)?.[1] ?? '');
    runs.push({ text, rPr });
  }
  return runs;
}

function slideShapeRuns(slideXml: string, shapeId: string): Array<DocxRun[]> {
  const start = slideXml.indexOf(`<p:cNvPr id="${shapeId}"`);
  if (start < 0) throw new Error(`shape ${shapeId} missing`);
  const txStart = slideXml.indexOf('<p:txBody>', start);
  const txEnd = slideXml.indexOf('</p:txBody>', txStart);
  const txBody = slideXml.slice(txStart, txEnd);
  const paragraphs: Array<DocxRun[]> = [];
  for (const paragraph of txBody.matchAll(/<a:p\b[^>]*>[\s\S]*?<\/a:p>/g)) {
    const runs: DocxRun[] = [];
    for (const match of paragraph[0].matchAll(/<a:r\b[^>]*>[\s\S]*?<\/a:r>/g)) {
      const raw = match[0];
      const rPr = /<a:rPr\b[^>]*>[\s\S]*?<\/a:rPr>|<a:rPr\b[^>]*\/>/.exec(raw)?.[0] ?? '';
      const text = decodeXmlText(/<a:t\b[^>]*>([\s\S]*?)<\/a:t>/.exec(raw)?.[1] ?? '');
      runs.push({ text, rPr });
    }
    paragraphs.push(runs);
  }
  return paragraphs;
}

async function applyDocxEdit(doc: OfficeDocument, paragraphIndex: number, before: string, after: string): Promise<Uint8Array> {
  const op = docxTextCommitOp('word/document.xml', paragraphIndex, before, after);
  expect(op).not.toBeNull();
  const result = await applyOfficeEdit(doc, null, op!.functionId, op!.request, { label: op!.label });
  expect(result.ok).toBe(true);
  return doc.export();
}

async function applyPptxEdit(
  doc: OfficeDocument,
  target: { slideIndex: number; shapeId: string; paragraphCount: number },
  before: string,
  after: string,
): Promise<Uint8Array> {
  const ops = textCommitOps(target, before, after);
  expect(ops).toHaveLength(1);
  const result = await applyOfficeEdit(doc, null, ops[0]!.functionId, ops[0]!.request, { label: ops[0]!.label });
  expect(result.ok).toBe(true);
  return doc.export();
}

const DOCX_MIXED_TEXT =
  'This paragraph mixes runs with different formats, an external link, and a REPLACE_ME_DOCX target run.';

describe('DOCX 혼합 서식 문단 — 최소 구간 인라인 편집 후 저장 XML 서식 보존', () => {
  it('기준 픽스처 1번 문단은 7개 런(굵게·기울임+색상·하이퍼링크·굵게+밑줄)이다', () => {
    const xml = zipText(DOCX, 'word/document.xml');
    const paragraph = docxParagraphXml(xml, 1);
    const runs = docxRuns(paragraph);
    expect(runs.map((run) => run.text)).toEqual([
      'This paragraph mixes ',
      'runs with different formats',
      ', an ',
      'external link',
      ', and a ',
      'REPLACE_ME_DOCX',
      ' target run.',
    ]);
    expect(runs[0]?.rPr).toContain('<w:b/>');
    expect(runs[1]?.rPr).toContain('<w:i/>');
    expect(runs[1]?.rPr).toContain('<w:color w:val="C00000"/>');
    expect(runs[3]?.rPr).toContain('<w:rStyle w:val="Hyperlink"/>');
    expect(runs[5]?.rPr).toContain('<w:u w:val="single"/>');
    expect(paragraph).toContain('<w:hyperlink');
  });

  it('기울임+색상 런의 한 글자 치환 — 모든 런의 rPr과 하이퍼링크 래퍼가 그대로 남는다', async () => {
    const doc = await openOfficeDocument(DOCX, 'complex-report.docx', 'docx');
    const before = doc.bodyParagraphs()[1]?.text as string;
    expect(before).toBe(DOCX_MIXED_TEXT);
    const after = before.replace('runs with different formats', 'Runs with different formats');
    const saved = await applyDocxEdit(doc, 1, before, after);

    const originalParagraph = docxParagraphXml(zipText(DOCX, 'word/document.xml'), 1);
    const savedParagraph = docxParagraphXml(zipText(saved, 'word/document.xml'), 1);
    const originalRuns = docxRuns(originalParagraph);
    const savedRuns = docxRuns(savedParagraph);

    expect(savedRuns.map((run) => run.rPr)).toEqual(originalRuns.map((run) => run.rPr));
    expect(savedRuns.map((run) => run.text)).toEqual([
      'This paragraph mixes ',
      'Runs with different formats',
      ', an ',
      'external link',
      ', and a ',
      'REPLACE_ME_DOCX',
      ' target run.',
    ]);
    expect(savedRuns.map((run) => run.text).join('')).toBe(after);
    // 하이퍼링크 래퍼(r:id)도 유지된다.
    expect(savedParagraph).toMatch(/<w:hyperlink\b[^>]*r:id="[^"]+"/);

    // 재개방 — 같은 파일을 다시 열어 문단 평문이 저장 결과와 같다.
    const reopened = await openOfficeDocument(saved, 'complex-report.docx', 'docx');
    expect(reopened.bodyParagraphs()[1]?.text).toBe(after);
  });

  it('굵게+밑줄 런 한 글자 삭제 · 일반 런 끝 글자 치환도 다른 런을 건드리지 않는다', async () => {
    const doc = await openOfficeDocument(DOCX, 'complex-report.docx', 'docx');
    const before = doc.bodyParagraphs()[1]?.text as string;

    // 굵게+밑줄 'REPLACE_ME_DOCX' 에서 'X' 하나 삭제.
    const afterDelete = before.replace('REPLACE_ME_DOCX', 'REPLACE_ME_DOC');
    let saved = await applyDocxEdit(doc, 1, before, afterDelete);
    let runs = docxRuns(docxParagraphXml(zipText(saved, 'word/document.xml'), 1));
    expect(runs.map((run) => run.text)).toEqual([
      'This paragraph mixes ',
      'runs with different formats',
      ', an ',
      'external link',
      ', and a ',
      'REPLACE_ME_DOC',
      ' target run.',
    ]);
    expect(runs[5]?.rPr).toBe('<w:rPr><w:b/><w:bCs/><w:u w:val="single"/></w:rPr>');

    // 이어서 일반 ' target run.' 의 마지막 '.' → '!' 치환.
    const afterTail = afterDelete.replace(' target run.', ' target run!');
    saved = await applyDocxEdit(doc, 1, afterDelete, afterTail);
    runs = docxRuns(docxParagraphXml(zipText(saved, 'word/document.xml'), 1));
    expect(runs.map((run) => run.rPr)).toEqual([
      '<w:rPr><w:b/><w:bCs/></w:rPr>',
      '<w:rPr><w:i/><w:iCs/><w:color w:val="C00000"/></w:rPr>',
      '',
      '<w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr>',
      '',
      '<w:rPr><w:b/><w:bCs/><w:u w:val="single"/></w:rPr>',
      '',
    ]);
    expect(runs[6]?.text).toBe(' target run!');
  });

  it('런 경계 삽입은 왼쪽 런 서식을 상속하고 나머지 런 서식은 그대로다', async () => {
    const doc = await openOfficeDocument(DOCX, 'complex-report.docx', 'docx');
    const before = doc.bodyParagraphs()[1]?.text as string;
    // 굵게 런("This paragraph mixes ") 바로 뒤, 기울임 런 앞에 '!' 삽입.
    const after = before.replace('This paragraph mixes runs', 'This paragraph mixes !runs');
    const saved = await applyDocxEdit(doc, 1, before, after);
    const runs = docxRuns(docxParagraphXml(zipText(saved, 'word/document.xml'), 1));
    expect(runs.map((run) => run.text)).toEqual([
      'This paragraph mixes !',
      'runs with different formats',
      ', an ',
      'external link',
      ', and a ',
      'REPLACE_ME_DOCX',
      ' target run.',
    ]);
    // 새 '!' 는 왼쪽(굵게) 런에 합쳐진다.
    expect(runs[0]?.rPr).toBe('<w:rPr><w:b/><w:bCs/></w:rPr>');
    expect(runs[1]?.rPr).toBe('<w:rPr><w:i/><w:iCs/><w:color w:val="C00000"/></w:rPr>');
  });

  it('하이퍼링크 안의 한 글자 치환도 래퍼(r:id)와 Hyperlink 스타일을 유지한다', async () => {
    const doc = await openOfficeDocument(DOCX, 'complex-report.docx', 'docx');
    const before = doc.bodyParagraphs()[1]?.text as string;
    const after = before.replace('external link', 'External link');
    const saved = await applyDocxEdit(doc, 1, before, after);
    const paragraph = docxParagraphXml(zipText(saved, 'word/document.xml'), 1);
    const runs = docxRuns(paragraph);
    expect(runs.map((run) => run.text)).toEqual([
      'This paragraph mixes ',
      'runs with different formats',
      ', an ',
      'External link',
      ', and a ',
      'REPLACE_ME_DOCX',
      ' target run.',
    ]);
    expect(runs[3]?.rPr).toBe('<w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr>');
    expect(paragraph).toMatch(/<w:hyperlink\b[^>]*r:id="[^"]+"[^>]*><w:r>[\s\S]*?External link<\/w:t><\/w:r><\/w:hyperlink>/);
  });

  it('이모지(서로게이트 쌍) 한 글자 치환도 서로게이트 경계를 가르지 않고 서식을 보존한다', async () => {
    const doc = await openOfficeDocument(DOCX, 'complex-report.docx', 'docx');
    const before = doc.bodyParagraphs()[1]?.text as string;
    const after = before.replace('runs with different formats', 'runs with 😀ifferent formats');
    const saved = await applyDocxEdit(doc, 1, before, after);
    const runs = docxRuns(docxParagraphXml(zipText(saved, 'word/document.xml'), 1));
    expect(runs[1]?.rPr).toBe('<w:rPr><w:i/><w:iCs/><w:color w:val="C00000"/></w:rPr>');
    expect(runs.map((run) => run.text).join('')).toBe(after);
    expect(runs.slice(2).map((run) => run.rPr)).toEqual([
      '',
      '<w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr>',
      '',
      '<w:rPr><w:b/><w:bCs/><w:u w:val="single"/></w:rPr>',
      '',
    ]);
  });
});

describe('PPTX 혼합 서식 문단 — 최소 구간 인라인 편집 후 저장 XML 서식 보존', () => {
  it('기준 픽스처 slide3 도형 4는 일반·굵게+초록·일반 3런, 도형 3은 5런 문단이다', () => {
    const slide = zipText(PPTX, 'ppt/slides/slide3.xml');
    const shape4 = slideShapeRuns(slide, '4')[0] as DocxRun[];
    expect(shape4.map((run) => run.text)).toEqual([
      'Target run: ',
      'REPLACE_ME_RUN',
      ' (paragraph 1, run 1)',
    ]);
    expect(shape4[1]?.rPr).toContain('b="1"');
    expect(shape4[1]?.rPr).toContain('2E7D32');

    const shape3Paragraphs = slideShapeRuns(slide, '3');
    expect(shape3Paragraphs).toHaveLength(1); // 도형 3 = TextBox 2 (혼합 서식 5런 한 문단)
    expect(shape3Paragraphs[0]).toHaveLength(5);
  });

  it('일반 런 한 글자 치환 — 굵게+초록 런과 나머지 런 서식이 그대로 남는다', async () => {
    const doc = await openOfficeDocument(PPTX, 'complex-deck.pptx', 'pptx');
    const shape = doc.shapes(2).find((entry) => entry.shapeId === '4');
    if (shape === undefined) throw new Error('shape 4 missing');
    const before = shape.text;
    expect(before).toBe('Target run: REPLACE_ME_RUN (paragraph 1, run 1)');
    const after = before.replace('Target run: ', 'Target run! ');
    const saved = await applyPptxEdit(doc, { slideIndex: 3, shapeId: '4', paragraphCount: shape.paragraphCount }, before, after);

    const originalRuns = slideShapeRuns(zipText(PPTX, 'ppt/slides/slide3.xml'), '4')[0] as DocxRun[];
    const savedRuns = slideShapeRuns(zipText(saved, 'ppt/slides/slide3.xml'), '4')[0] as DocxRun[];
    expect(savedRuns.map((run) => run.rPr)).toEqual(originalRuns.map((run) => run.rPr));
    expect(savedRuns.map((run) => run.text)).toEqual([
      'Target run! ',
      'REPLACE_ME_RUN',
      ' (paragraph 1, run 1)',
    ]);
    expect(savedRuns[1]?.rPr).toContain('2E7D32');

    const reopened = await openOfficeDocument(saved, 'complex-deck.pptx', 'pptx');
    expect(reopened.shapes(2).find((entry) => entry.shapeId === '4')?.text).toBe(after);
  });

  it('기울임+밑줄 런 한 글자 치환 — 5런(굵게 파랑·굵게 빨강·일반 회색·기울임 밑줄·일반) 서식이 전부 남는다', async () => {
    const doc = await openOfficeDocument(PPTX, 'complex-deck.pptx', 'pptx');
    const shape = doc.shapes(2).find((entry) => entry.shapeId === '3');
    if (shape === undefined) throw new Error('shape 3 missing');
    const before = shape.text;
    expect(before).toBe('Sprint 32 — OPC layer keeps every untouched part byte-identical.');
    const after = before.replace('every untouched part', 'Every untouched part');
    const saved = await applyPptxEdit(doc, { slideIndex: 3, shapeId: '3', paragraphCount: shape.paragraphCount }, before, after);

    const originalParagraphs = slideShapeRuns(zipText(PPTX, 'ppt/slides/slide3.xml'), '3');
    const savedParagraphs = slideShapeRuns(zipText(saved, 'ppt/slides/slide3.xml'), '3');
    expect(originalParagraphs[0]).toHaveLength(5);
    expect(savedParagraphs[0]?.map((run) => run.rPr)).toEqual(originalParagraphs[0]?.map((run) => run.rPr));
    expect(savedParagraphs[0]?.map((run) => run.text)).toEqual([
      'Sprint ',
      '32',
      ' — OPC layer keeps ',
      'Every untouched part',
      ' byte-identical.',
    ]);
    expect(savedParagraphs[0]?.[3]?.rPr).toContain('i="1"');
    expect(savedParagraphs[0]?.[3]?.rPr).toContain('u="sng"');
  });
});
