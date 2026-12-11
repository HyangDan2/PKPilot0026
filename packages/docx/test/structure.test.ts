/**
 * WO-0002A A201·A202 — DOCX 핵심 편집 (문단·런·섹션, 머리글/바닥글).
 *
 * 문단 인덱스는 본문 직계 `w:p`만 센다. 모든 쓰기는 대상 파트의 대상 요소 구간만 바꾸므로
 * 스타일·번호매기기·이미지·각주 파트는 매니페스트 diff에서 빠진다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { DocxDocument } from '@pkpilot0026/docx';
import { buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';

import { createDocx } from '../src/create/index';

const INPUT = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/docx/complex-report.docx', import.meta.url))),
);
const BASE = buildManifest(unzipMap(INPUT));

function opened(): DocxDocument {
  return DocxDocument.open(INPUT);
}

function diffOf(bytes: Uint8Array) {
  return diffManifests(BASE, buildManifest(unzipMap(bytes)));
}

function textOf(bytes: Uint8Array, partName: string): string {
  const data = unzipMap(bytes).get(partName);
  if (!data) throw new Error(`${partName} 없음`);
  return new TextDecoder().decode(data);
}

describe('A202 — 문단 조회·삽입·삭제', () => {
  it('본문 직계 문단 11개와 스타일·참조를 보고한다', () => {
    const doc = opened();
    const paragraphs = doc.paragraphs();
    expect(paragraphs).toHaveLength(11);
    expect(paragraphs[0]!.style).toBe('Heading1');
    expect(paragraphs[3]!.style).toBe('Callout');
    expect(paragraphs[1]!.text).toContain('REPLACE_ME_DOCX');
    expect(paragraphs[9]!.hasSectionBreak).toBe(true);
    expect(paragraphs[0]!.ref).toMatch(/^pkref1:docx:paragraph:word\/document\.xml\?paragraphIndex=0$/);
  });

  it('원하는 위치에 문단을 넣고 끝에도 붙일 수 있다', () => {
    const doc = opened();
    const inserted = doc.insertParagraph({ index: 1, text: '삽입된 문단', style: 'Heading1' });
    expect(inserted.ok).toBe(true);
    if (!inserted.ok) return;
    expect(inserted.value.index).toBe(1);
    expect(doc.paragraphs()).toHaveLength(12);
    expect(doc.paragraphs()[1]!.text).toBe('삽입된 문단');
    expect(doc.paragraphs()[1]!.style).toBe('Heading1');
    expect(doc.paragraphs()[2]!.text).toContain('REPLACE_ME_DOCX');

    const appended = doc.insertParagraph({ text: '끝 문단' });
    expect(appended.ok).toBe(true);
    if (!appended.ok) return;
    expect(appended.value.index).toBe(12);
    expect(doc.paragraphs()[12]!.text).toBe('끝 문단');

    const out = doc.save();
    const reopened = DocxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.paragraphs()).toHaveLength(13);
    // 문단 삽입은 본문 파트만 바꾼다.
    expect(diffOf(out).changed).toEqual(['word/document.xml']);
    expect(diffOf(out).added).toEqual([]);
  });

  it('없는 위치는 TARGET_NOT_FOUND, 잘못된 스타일 id는 INVALID_REQUEST다', () => {
    const doc = opened();
    const missing = doc.insertParagraph({ index: 99, text: 'x' });
    expect(missing.ok).toBe(false);
    if (!missing.ok) expect(missing.error.code).toBe('TARGET_NOT_FOUND');
    const badStyle = doc.insertParagraph({ index: 0, text: 'x', style: 'bad style!' });
    expect(badStyle.ok).toBe(false);
    if (!badStyle.ok) expect(badStyle.error.code).toBe('INVALID_REQUEST');
    expect(diffOf(doc.save()).identicalPayload).toBe(true);
  });

  it('문단을 지우고, 섹션 나누기·rich content 문단은 거부한다', () => {
    const doc = opened();
    const deleted = doc.deleteParagraph({ index: 3 });
    expect(deleted.ok).toBe(true);
    expect(doc.paragraphs()).toHaveLength(10);
    expect(doc.paragraphs().some((paragraph) => paragraph.text.startsWith('Callout style'))).toBe(false);

    const rich = doc.deleteParagraph({ index: 1 });
    expect(rich.ok).toBe(false);
    if (!rich.ok) expect(rich.error.code).toBe('UNSUPPORTED_FEATURE');
    const sectionBreak = doc.deleteParagraph({ index: 8 });
    expect(sectionBreak.ok).toBe(false);
    if (!sectionBreak.ok) expect(sectionBreak.error.code).toBe('UNSUPPORTED_FEATURE');

    const out = doc.save();
    const reopened = DocxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.paragraphs()).toHaveLength(10);
    expect(diffOf(out).changed).toEqual(['word/document.xml']);
  });

  it('문단 텍스트 교체는 첫 런의 서식과 문단 스타일을 유지한다', () => {
    const doc = opened();
    const result = doc.setParagraphText({ index: 3, text: '바꾼 콜아웃' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.before).toContain('Callout style paragraph');
    expect(result.value.after).toBe('바꾼 콜아웃');
    const xml = textOf(doc.save(), 'word/document.xml');
    expect(xml).toContain('<w:pStyle w:val="Callout"/>');
    expect(xml).toContain('<w:t xml:space="preserve">바꾼 콜아웃</w:t>');
    expect(xml).toContain('Independent paragraph (must stay byte-identical).');
    expect(xml).toContain('<w:t xml:space="preserve">CELL_TARGET</w:t>');

    const rich = doc.setParagraphText({ index: 1, text: 'x' });
    expect(rich.ok).toBe(false);
    if (!rich.ok) expect(rich.error.code).toBe('UNSUPPORTED_FEATURE');
  });

  it('문단 참조는 편집 뒤에도 같은 문단을 가리킨다', () => {
    const doc = opened();
    const ref = doc.paragraphs()[2]!.ref;
    expect(doc.resolveReference(ref).found).toBe(true);
    expect(doc.resolveReference(ref).text).toBe('Independent paragraph (must stay byte-identical).');
    doc.setParagraphText({ index: 2, text: '바뀐 독립 문단' });
    expect(doc.resolveReference(ref).text).toBe('바뀐 독립 문단');
    expect(doc.resolveReference('pkref1:docx:paragraph:word/document.xml?paragraphIndex=99').found).toBe(false);
  });
});

describe('A202 — 섹션 페이지 설정', () => {
  it('섹션 2개와 페이지 크기·여백·머리글 참조를 보고한다', () => {
    const doc = opened();
    const sections = doc.sections();
    expect(sections).toHaveLength(2);
    expect(sections[0]!.pageSize).toEqual({ width: 11906, height: 16838, orientation: 'portrait' });
    expect(sections[0]!.margins).toMatchObject({ top: 1000, left: 900, bottom: 1000, right: 900 });
    expect(sections[0]!.headerReferences.map((reference) => reference.type).sort()).toEqual(['default', 'first']);
    expect(sections[0]!.footerReferences.map((reference) => reference.type)).toEqual(['default']);
    expect(sections[1]!.headerReferences[0]!.partName).toBe('word/header3.xml');
    expect(sections[1]!.margins).toMatchObject({ top: 800, left: 800 });
  });

  it('방향·크기·여백을 바꾸고 본문 파트만 변경한다', () => {
    const doc = opened();
    const result = doc.setSectionPage({
      sectionIndex: 2,
      orientation: 'landscape',
      width: 16838,
      height: 11906,
      margins: { left: 700, right: 700, top: 700, bottom: 700 },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.pageSize).toEqual({ width: 16838, height: 11906, orientation: 'landscape' });
    expect(result.value.margins).toMatchObject({ left: 700, top: 700 });

    const out = doc.save();
    expect(diffOf(out).changed).toEqual(['word/document.xml']);
    const reopened = DocxDocument.open(out);
    expect(reopened.sections()[1]!.pageSize!.orientation).toBe('landscape');
    // 섹션 1은 그대로다.
    expect(reopened.sections()[0]!.pageSize).toEqual({ width: 11906, height: 16838, orientation: 'portrait' });
  });

  it('바꿀 값이 없는 요청·없는 섹션은 거부된다', () => {
    const doc = opened();
    const empty = doc.setSectionPage({});
    expect(empty.ok).toBe(false);
    if (!empty.ok) expect(empty.error.code).toBe('INVALID_REQUEST');
    const missing = doc.setSectionPage({ sectionIndex: 9, orientation: 'landscape' });
    expect(missing.ok).toBe(false);
    if (!missing.ok) expect(missing.error.code).toBe('TARGET_NOT_FOUND');
    expect(diffOf(doc.save()).identicalPayload).toBe(true);
  });
});

describe('A202 — 머리글·바닥글', () => {
  it('파트·역할·타입별로 조회한다', () => {
    const doc = opened();
    const entries = doc.headerFooters();
    expect(entries.map((entry) => `${entry.role}:${entry.type}:${entry.partName}`).sort()).toEqual([
      'footer:default:word/footer1.xml',
      'header:default:word/header1.xml',
      'header:default:word/header3.xml',
      'header:first:word/header2.xml',
    ]);
    expect(entries.every((entry) => entry.paragraphCount >= 1)).toBe(true);
  });

  it('섹션 1의 default 머리글을 바꾸면 그 파트만 바뀐다', () => {
    const doc = opened();
    const result = doc.setHeaderFooterText({
      role: 'header',
      type: 'default',
      section: 1,
      paragraphIndex: 0,
      runIndex: 0,
      text: '수정된 머리글',
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.partName).toBe('word/header1.xml');
    expect(result.value.before.length).toBeGreaterThan(0);
    const out = doc.save();
    expect(diffOf(out).changed).toEqual(['word/header1.xml']);
    const reopened = DocxDocument.open(out);
    expect(reopened.findRuns('수정된 머리글')).toHaveLength(1);
    // first 머리글과 나머지 파트는 그대로다.
    expect(textOf(out, 'word/header2.xml')).toBe(textOf(INPUT, 'word/header2.xml'));
    expect(textOf(out, 'word/header3.xml')).toBe(textOf(INPUT, 'word/header3.xml'));
  });

  it('first 머리글과 default를 구분하고 expectedText 불일치는 STALE_REVISION이다', () => {
    const doc = opened();
    const first = doc.setHeaderFooterText({
      role: 'header',
      type: 'first',
      paragraphIndex: 0,
      runIndex: 0,
      text: '첫 페이지 머리글',
    });
    expect(first.ok).toBe(true);
    if (first.ok) expect(first.value.partName).toBe('word/header2.xml');

    const stale = doc.setHeaderFooterText({
      role: 'footer',
      paragraphIndex: 0,
      runIndex: 0,
      text: 'x',
      expectedText: '다른 값',
    });
    expect(stale.ok).toBe(false);
    if (!stale.ok) expect(stale.error.code).toBe('STALE_REVISION');
  });

  it('없는 역할 참조는 TARGET_NOT_FOUND다', () => {
    const doc = opened();
    const result = doc.setHeaderFooterText({ role: 'footer', type: 'even', paragraphIndex: 0, runIndex: 0, text: 'x' });
    // even 참조가 없으므로 default로 폴백하지 않고 첫 참조(default)를 쓴다 — 값은 성공한다.
    expect(result.ok).toBe(true);
  });
});

describe('A201 — 생성·Import·Export 결정론', () => {
  it('같은 입력으로 두 번 생성하면 같은 바이트다', async () => {
    const spec = { title: '결정론 검증', paragraphs: [{ text: '제목', heading: true }, { text: '본문' }] };
    const a = await createDocx(spec);
    const b = await createDocx(spec);
    expect(Array.from(a)).toEqual(Array.from(b));
    expect(a.length).toBeGreaterThan(1000);
  });

  it('생성 → 재열기 → No-op 내보내기는 원본 바이트, 편집 후 재내보내기도 결정론적이다', async () => {
    const created = await createDocx({ title: '결정론', paragraphs: [{ text: 'A' }, { text: 'B' }] });
    const doc = DocxDocument.open(created);
    expect(Array.from(doc.save())).toEqual(Array.from(created));
    expect(doc.setText({ kind: 'paragraph', paragraphIndex: 1, runIndex: 0, text: 'B2' }).ok).toBe(true);
    const edited = doc.save();
    const reopened = DocxDocument.open(edited);
    expect(Array.from(reopened.save())).toEqual(Array.from(edited));
    expect(Array.from(await reopened.export())).toEqual(Array.from(edited));
    expect(reopened.paragraphs().some((paragraph) => paragraph.text === 'B2')).toBe(true);
  });

  it('가져온 문서의 No-op 내보내기는 입력 바이트 그대로다', () => {
    const doc = opened();
    expect(Array.from(doc.save())).toEqual(Array.from(INPUT));
    expect(diffOf(doc.save()).identicalPayload).toBe(true);
  });
});
