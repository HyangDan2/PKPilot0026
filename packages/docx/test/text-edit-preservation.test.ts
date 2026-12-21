/**
 * R1.1 Contract v1.1.0 — DOCX 문단 직접 편집 보존 테스트.
 *
 * REV.01 §2: 평문 오프셋(UTF-16)·gap 규칙(앞/뒤 경계)·런 분할/병합·문단 split/merge·
 * 필드/하이퍼링크 경계 거부·마커 불변(고아 마커 0)·D-2 변경 추적 거부·D-3 인접 형제·
 * D-4 w:sdt·w:sectPr 거부·실패 시 문서 무변경·재개방 일치.
 */
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { DocxDocument } from '@pkpilot0026/docx';
import { OoxmlPackage, buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';

const INPUT = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/docx/complex-report.docx', import.meta.url))),
);
const BASE = buildManifest(unzipMap(INPUT));
const sha256 = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

function textOf(bytes: Uint8Array, partName: string): string {
  const data = unzipMap(bytes).get(partName);
  if (!data) throw new Error(`${partName} 없음`);
  return new TextDecoder().decode(data);
}

/** 본문 2번 문단("Independent paragraph…")을 커스텀 문단 XML로 바꾼 패키지. */
function withCustomParagraphs(paragraphsXml: string): Uint8Array {
  const pkg = OoxmlPackage.open(INPUT, { validate: false });
  const xml = pkg.xml('word/document.xml');
  const anchor = xml.indexOf('Independent paragraph');
  const start = xml.lastIndexOf('<w:p>', anchor);
  const end = xml.indexOf('</w:p>', anchor) + '</w:p>'.length;
  if (anchor < 0 || start < 0 || end < 6) throw new Error('Independent paragraph 문단을 찾지 못했다');
  pkg.setXml('word/document.xml', xml.slice(0, start) + paragraphsXml + xml.slice(end));
  return pkg.save();
}

function withSettings(extraXml: string): Uint8Array {
  const pkg = OoxmlPackage.open(INPUT, { validate: false });
  const xml = pkg.xml('word/settings.xml');
  pkg.setXml('word/settings.xml', xml.replace('</w:settings>', `${extraXml}</w:settings>`));
  return pkg.save();
}

function docXmlAfter(bytes: Uint8Array): string {
  return textOf(bytes, 'word/document.xml');
}

/** 특정 문단(문자열 포함) 의 XML 조각. */
function paragraphXmlContaining(xml: string, needle: string): string {
  const anchor = xml.indexOf(needle);
  if (anchor < 0) throw new Error(`${needle} 없음`);
  const start = xml.lastIndexOf('<w:p>', anchor);
  const end = xml.indexOf('</w:p>', anchor) + '</w:p>'.length;
  return xml.slice(start, end);
}

describe('R1.1 docx.text.edit — gap 규칙(앞/뒤 경계)', () => {
  it('예1: 가로지른 bookmarkStart·비텍스트 런은 새 텍스트 바로 뒤·원래 순서로 남는다', () => {
    const bytes = withCustomParagraphs(
      '<w:p><w:r><w:t>AB</w:t></w:r><w:bookmarkStart w:id="1" w:name="bm1"/><w:r><w:t>CD</w:t></w:r><w:r><w:br/></w:r><w:r><w:t>EF</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>',
    );
    const doc = DocxDocument.open(bytes);
    const result = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 1, end: 5, text: 'XY' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.before).toBe('ABCDEF');
    expect(result.value.after).toBe('AXYF');
    const xml = docXmlAfter(doc.save());
    const target = paragraphXmlContaining(xml, 'AXY');
    // A XY <bookmarkStart/> <w:r><w:br/></w:r> F 순서.
    expect(target).toMatch(/<w:t>AXY<\/w:t>.*?<w:bookmarkStart w:id="1" w:name="bm1"\/>.*?<w:br\/>.*?<w:t>F<\/w:t>/);
    // 마커 개수·id 불변(고아 마커 없음).
    expect(target.match(/<w:bookmarkStart\b/g)).toHaveLength(1);
    expect(target.match(/<w:bookmarkEnd\b/g)).toHaveLength(1);
    expect(target.indexOf('<w:bookmarkStart')).toBeLessThan(target.indexOf('<w:bookmarkEnd'));

    const out = doc.save();
    const reopened = DocxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.paragraphs()[2]!.text).toBe('AXYF');
    const diff = diffManifests(BASE, buildManifest(unzipMap(out)));
    expect(diff.changed).toEqual(['word/document.xml']);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
  });

  it('예2: 삽입 [2,2)에서 g(e)=2인 비텍스트 런은 새 텍스트 앞에 남는다', () => {
    const bytes = withCustomParagraphs(
      '<w:p><w:r><w:t>AB</w:t></w:r><w:r><w:br/></w:r><w:r><w:t>CD</w:t></w:r></w:p>',
    );
    const doc = DocxDocument.open(bytes);
    const result = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 2, end: 2, text: 'X' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.after).toBe('ABXCD');
    const target = paragraphXmlContaining(docXmlAfter(doc.save()), 'XCD');
    expect(target).toMatch(/<w:t>AB<\/w:t><\/w:r><w:r><w:br\/><\/w:r>.*?<w:t>XCD<\/w:t>/);
  });

  it('삭제는 텍스트만 지우고 마커·비텍스트 요소를 원래 순서로 남긴다', () => {
    const bytes = withCustomParagraphs(
      '<w:p><w:r><w:t>A</w:t></w:r><w:bookmarkStart w:id="9" w:name="b"/><w:r><w:t>BCD</w:t></w:r><w:bookmarkEnd w:id="9"/></w:p>',
    );
    const doc = DocxDocument.open(bytes);
    const result = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 0, end: 4, text: '' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.after).toBe('');
    const target = paragraphXmlContaining(docXmlAfter(doc.save()), 'bookmarkStart');
    expect(target).toContain('<w:bookmarkStart w:id="9" w:name="b"/>');
    expect(target).toContain('<w:bookmarkEnd w:id="9"/>');
    expect(target).not.toMatch(/<w:t[ >]/);
  });
});

describe('R1.1 docx.text.edit — 런 분할/병합·혼합 서식 보존', () => {
  it('경계가 런 내부를 가르면 rPr을 복제하고 범위 밖 런은 그대로 둔다', () => {
    const bytes = withCustomParagraphs(
      '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Hello </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>World</w:t></w:r></w:p>',
    );
    const doc = DocxDocument.open(bytes);
    const result = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 3, end: 8, text: 'XY' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.after).toBe('HelXYrld');
    expect(result.value.target).toMatchObject({ kind: 'paragraph', paragraphIndex: 2, runIndex: 0 });
    const target = paragraphXmlContaining(docXmlAfter(doc.save()), 'HelXY');
    expect(target).toContain('<w:r><w:rPr><w:b/></w:rPr><w:t>HelXY</w:t></w:r>');
    expect(target).toContain('<w:r><w:rPr><w:i/></w:rPr><w:t>rld</w:t></w:r>');
    const reopened = DocxDocument.open(doc.save());
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.paragraphs()[2]!.text).toBe('HelXYrld');
  });

  it('앞뒤 공백이 있는 새 텍스트는 xml:space="preserve"로 보존한다', () => {
    const bytes = withCustomParagraphs('<w:p><w:r><w:t>Hello</w:t></w:r></w:p>');
    const doc = DocxDocument.open(bytes);
    const result = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 5, end: 5, text: ' world ' });
    expect(result.ok).toBe(true);
    if (result.ok) expect(result.value.after).toBe('Hello world ');
    expect(docXmlAfter(doc.save())).toContain('<w:t xml:space="preserve">Hello world </w:t>');
  });

  it('하이퍼링크 내부 편집은 래퍼(r:id)를 유지하고 내부 런만 바꾼다(빈 하이퍼링크도 유지)', () => {
    const doc = DocxDocument.open(INPUT);
    const paragraph = doc.paragraphs()[1]!;
    const linkStart = paragraph.text.indexOf('external link');
    expect(linkStart).toBeGreaterThan(0);
    const result = doc.editText({
      kind: 'paragraph',
      paragraphIndex: 1,
      start: linkStart,
      end: linkStart + 'external link'.length,
      text: 'new label',
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.after).toContain('new label');
    const xml = docXmlAfter(doc.save());
    expect(xml).toContain('<w:hyperlink w:history="1" r:id="rIdnaomisczn-2j9zsqkhhmo"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>new label</w:t></w:r></w:hyperlink>');
    expect(doc.paragraphs()[1]!.text).toBe(paragraph.text.replace('external link', 'new label'));
    // 하이퍼링크를 완전히 비워도 래퍼는 남는다.
    const emptied = doc.editText({ kind: 'paragraph', paragraphIndex: 1, start: linkStart, end: linkStart + 9, text: '' });
    expect(emptied.ok).toBe(true);
    expect(docXmlAfter(doc.save())).toContain('<w:hyperlink w:history="1" r:id="rIdnaomisczn-2j9zsqkhhmo"></w:hyperlink>');
    expect(DocxDocument.open(doc.save()).validate().ok).toBe(true);
  });

  it('같은 텍스트로 덮으면 No-op이다(파트·리비전 불변, Undo 단위 미생성)', () => {
    const doc = DocxDocument.open(INPUT);
    const before = doc.revision.revision;
    const text = doc.paragraphs()[2]!.text;
    const result = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 0, end: 4, text: text.slice(0, 4) });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.meta.changedParts).toEqual([]);
    expect(result.meta.revisionAfter).toBe(before);
    expect(doc.historyState().undoDepth).toBe(0);
  });
});

describe('R1.1 docx.text.edit — 거부와 무변경', () => {
  it('필드(w:fldSimple) 구간과 교차하거나 안의 경계는 UNSUPPORTED_FEATURE이고 문서는 그대로다', () => {
    const bytes = withCustomParagraphs(
      '<w:p><w:r><w:t>ab</w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>777</w:t></w:r></w:fldSimple><w:r><w:t>cd</w:t></w:r></w:p>',
    );
    const before = sha256(bytes);
    const doc = DocxDocument.open(bytes);
    const crossing = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 0, end: 4, text: 'X' });
    expect(crossing.ok).toBe(false);
    if (!crossing.ok) expect(crossing.error.code).toBe('UNSUPPORTED_FEATURE');
    const inside = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 3, end: 3, text: 'X' });
    expect(inside.ok).toBe(false);
    if (!inside.ok) expect(inside.error.code).toBe('UNSUPPORTED_FEATURE');
    expect(sha256(doc.save())).toBe(before);
    expect(doc.historyState().undoDepth).toBe(0);
  });

  it('복잡 필드(w:fldChar begin/separate/end)는 지시문을 평문에서 제외하고 교차를 거부한다', () => {
    const bytes = withCustomParagraphs(
      '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>12</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
    );
    const before = sha256(bytes);
    const doc = DocxDocument.open(bytes);
    expect(doc.paragraphs()[2]!.text).toBe('12');
    const crossing = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 0, end: 1, text: 'X' });
    expect(crossing.ok).toBe(false);
    if (!crossing.ok) expect(crossing.error.code).toBe('UNSUPPORTED_FEATURE');
    expect(sha256(doc.save())).toBe(before);
  });

  it('복합 런 내부를 가르면 UNSUPPORTED_FEATURE이고, 런 전체 텍스트를 덮으면 허용한다', () => {
    const bytes = withCustomParagraphs(
      '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>AB</w:t><w:br/></w:r><w:r><w:t>CD</w:t></w:r></w:p>',
    );
    const doc = DocxDocument.open(bytes);
    const partial = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 1, end: 3, text: 'X' });
    expect(partial.ok).toBe(false);
    if (!partial.ok) expect(partial.error.code).toBe('UNSUPPORTED_FEATURE');
    const whole = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 0, end: 2, text: 'XY' });
    expect(whole.ok).toBe(true);
    if (whole.ok) expect(whole.value.after).toBe('XYCD');
    expect(docXmlAfter(doc.save())).toContain('<w:br/>');
  });

  it('오프셋 초과·역전·서로수 절단은 INVALID_REQUEST, expectedText 불일치는 STALE_REVISION, 제어문자는 UNSUPPORTED_VALUE', () => {
    const bytes = withCustomParagraphs('<w:p><w:r><w:t>A😀B</w:t></w:r></w:p>');
    const before = sha256(bytes);
    const doc = DocxDocument.open(bytes);
    const beyond = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 0, end: 99, text: 'X' });
    expect(beyond.ok).toBe(false);
    if (!beyond.ok) expect(beyond.error.code).toBe('INVALID_REQUEST');
    const reversed = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 3, end: 1, text: 'X' });
    expect(reversed.ok).toBe(false);
    if (!reversed.ok) expect(reversed.error.code).toBe('INVALID_REQUEST');
    const surrogate = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 2, end: 2, text: 'X' });
    expect(surrogate.ok).toBe(false);
    if (!surrogate.ok) expect(surrogate.error.code).toBe('INVALID_REQUEST');
    const stale = doc.editText({
      kind: 'paragraph',
      paragraphIndex: 2,
      start: 0,
      end: 1,
      text: 'Z',
      expectedText: 'nope',
    });
    expect(stale.ok).toBe(false);
    if (!stale.ok) expect(stale.error.code).toBe('STALE_REVISION');
    const unsafe = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 0, end: 1, text: 'bad\u0001' });
    expect(unsafe.ok).toBe(false);
    if (!unsafe.ok) expect(unsafe.error.code).toBe('UNSUPPORTED_VALUE');
    expect(sha256(doc.save())).toBe(before);
  });

  it('표 셀 문단(cellParagraphIndex)을 주소형·ref형으로 편집할 수 있다', () => {
    const doc = DocxDocument.open(INPUT);
    const cellParagraphs = doc.paragraphs()[0]!; // 본문 문단
    void cellParagraphs;
    const result = doc.editText({
      kind: 'tableCell',
      table: 0,
      row: 0,
      col: 0,
      cellParagraphIndex: 0,
      start: 0,
      end: 4,
      text: 'EDITED',
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.before).toBe('Part');
    expect(result.value.after).toBe('EDITED');
    expect(result.value.target).toMatchObject({ kind: 'tableCell', table: 0, row: 0, col: 0 });
    const missing = doc.editText({ kind: 'tableCell', table: 0, row: 0, col: 0, cellParagraphIndex: 9, start: 0, end: 0, text: 'x' });
    expect(missing.ok).toBe(false);
    if (!missing.ok) expect(missing.error.code).toBe('TARGET_NOT_FOUND');
  });
});

describe('R1.1 docx.paragraph.split / merge', () => {
  it('split: 왼쪽 pPr 유지·오른쪽 pPr 복제(numPr 포함), 마커는 gap 규칙으로 갈린다', () => {
    const bytes = withCustomParagraphs(
      '<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr><w:r><w:t>A</w:t></w:r><w:bookmarkStart w:id="5" w:name="m"/><w:r><w:t>BCD</w:t></w:r><w:bookmarkEnd w:id="5"/></w:p>',
    );
    const beforeNumbering = textOf(bytes, 'word/numbering.xml');
    const doc = DocxDocument.open(bytes);
    const result = doc.splitParagraph({ index: 2, offset: 2 });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value).toMatchObject({ index: 2, before: 'ABCD', left: 'AB', right: 'CD', insertedIndex: 3 });
    expect(doc.paragraphs()[2]!.text).toBe('AB');
    expect(doc.paragraphs()[3]!.text).toBe('CD');
    const out = doc.save();
    const xml = docXmlAfter(out);
    // 두 문단 모두 같은 pPr(numId=9)을 갖는다.
    expect([...xml.matchAll(/<w:numId w:val="9"\/>/g)].length).toBeGreaterThanOrEqual(2);
    // 북마크: start(g=1≤2)→왼쪽, end(g=4>2)→오른쪽. 개수·id·순서 불변.
    expect(doc.paragraphs()[2]!.text).toBe('AB');
    expect(doc.paragraphs()[3]!.text).toBe('CD');
    const leftParagraph = paragraphXmlContaining(xml, '<w:bookmarkStart w:id="5"');
    expect(leftParagraph).toContain('<w:bookmarkStart w:id="5" w:name="m"/>');
    expect(leftParagraph).not.toContain('<w:bookmarkEnd');
    const rightParagraph = paragraphXmlContaining(xml, '<w:bookmarkEnd w:id="5"');
    expect(rightParagraph).toContain('<w:bookmarkEnd w:id="5"/>');
    expect(rightParagraph).toContain('<w:t>CD</w:t>');
    const startIdx = xml.indexOf('<w:bookmarkStart w:id="5"');
    const endIdx = xml.indexOf('<w:bookmarkEnd w:id="5"');
    expect(startIdx).toBeLessThan(endIdx);
    expect(xml.match(/<w:bookmarkStart w:id="5"/g)).toHaveLength(1);
    expect(xml.match(/<w:bookmarkEnd w:id="5"/g)).toHaveLength(1);
    // numbering.xml 변경 없음(새 numId 정의 없음).
    expect(textOf(out, 'word/numbering.xml')).toBe(beforeNumbering);
    expect(DocxDocument.open(out).validate().ok).toBe(true);
  });

  it('split: 런 내부는 rPr 복제로 나누고, offset=0/len은 빈 문단, 하이퍼링크 내부는 거부한다', () => {
    const bytes = withCustomParagraphs(
      '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>ABCD</w:t></w:r></w:p>',
    );
    const doc = DocxDocument.open(bytes);
    const mid = doc.splitParagraph({ index: 2, offset: 2 });
    expect(mid.ok).toBe(true);
    if (!mid.ok) return;
    expect(mid.value).toMatchObject({ before: 'ABCD', left: 'AB', right: 'CD' });
    const xml = docXmlAfter(doc.save());
    expect(xml).toContain('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>AB</w:t></w:r></w:p><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>CD</w:t></w:r></w:p>');
    const endSplit = doc.splitParagraph({ index: 2, offset: 2 });
    expect(endSplit.ok).toBe(true);
    if (endSplit.ok) expect(endSplit.value.right).toBe('');
    expect(doc.paragraphs()[3]!.text).toBe('');

    // 하이퍼링크 내부
    const docx = DocxDocument.open(INPUT);
    const paragraph = docx.paragraphs()[1]!;
    const insideLink = paragraph.text.indexOf('ernal');
    const rejected = docx.splitParagraph({ index: 1, offset: insideLink });
    expect(rejected.ok).toBe(false);
    if (!rejected.ok) expect(rejected.error.code).toBe('UNSUPPORTED_FEATURE');
    const before = sha256(INPUT);
    expect(sha256(docx.save())).toBe(before);
  });

  it('split: w:sectPr 문단은 UNSUPPORTED_FEATURE다', () => {
    const doc = DocxDocument.open(INPUT);
    const withSection = doc.paragraphs().find((paragraph) => paragraph.hasSectionBreak)!;
    const rejected = doc.splitParagraph({ index: withSection.index, offset: 1 });
    expect(rejected.ok).toBe(false);
    if (!rejected.ok) expect(rejected.error.code).toBe('UNSUPPORTED_FEATURE');
  });

  it('merge: 인접 문단 병합 — 앞 pPr 유지·뒤 pPr 폐기, 연결부 같은 rPr 런 병합, 요소 순서 보존', () => {
    const bytes = withCustomParagraphs(
      '<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:bookmarkStart w:id="1" w:name="keep"/><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Hello </w:t></w:r></w:p>' +
        '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>World</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>',
    );
    const doc = DocxDocument.open(bytes);
    const result = doc.mergeParagraph({ index: 2 });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value).toMatchObject({ index: 2, beforeLeft: 'Hello ', beforeRight: 'World', after: 'Hello World' });
    const xml = docXmlAfter(doc.save());
    const merged = paragraphXmlContaining(xml, 'Hello World');
    expect(merged).toContain('<w:jc w:val="left"/>');
    expect(merged).not.toContain('w:val="center"');
    // 연결부 같은 rPr(b) 런이 하나로 병합된다.
    expect(merged).toContain('<w:r><w:rPr><w:b/></w:rPr><w:t>Hello World</w:t></w:r>');
    expect(merged.match(/<w:rPr><w:b\/><\/w:rPr>/g)).toHaveLength(1);
    expect(merged).toContain('<w:bookmarkStart w:id="1" w:name="keep"/>');
    expect(merged).toContain('<w:bookmarkEnd w:id="1"/>');
    expect(merged.indexOf('<w:bookmarkStart')).toBeLessThan(merged.indexOf('<w:bookmarkEnd'));
    expect(DocxDocument.open(doc.save()).validate().ok).toBe(true);
    expect(doc.paragraphs()[2]!.text).toBe('Hello World');
  });

  it('merge: 다음 문단이 없으면 TARGET_NOT_FOUND, w:sectPr 문단은 UNSUPPORTED_FEATURE다', () => {
    const bytes = withCustomParagraphs('<w:p><w:r><w:t>only</w:t></w:r></w:p>');
    const single = DocxDocument.open(bytes);
    const lastIndex = single.paragraphs()[single.paragraphs().length - 1]!.index;
    const missing = single.mergeParagraph({ index: lastIndex });
    expect(missing.ok).toBe(false);
    if (!missing.ok) expect(missing.error.code).toBe('TARGET_NOT_FOUND');

    const doc = DocxDocument.open(INPUT);
    const withSection = doc.paragraphs().find((paragraph) => paragraph.hasSectionBreak)!;
    const rejected = doc.mergeParagraph({ index: withSection.index });
    expect(rejected.ok).toBe(false);
    if (!rejected.ok) expect(rejected.error.code).toBe('UNSUPPORTED_FEATURE');
  });

  it('D-3: w:body 직계에서 비인접(사이에 w:sdt)이면 UNSUPPORTED_FEATURE reason=non-adjacent-siblings', () => {
    const bytes = withCustomParagraphs(
      '<w:p><w:r><w:t>left</w:t></w:r></w:p>' +
        '<w:sdt><w:sdtContent><w:p><w:r><w:t>inside sdt</w:t></w:r></w:p></w:sdtContent></w:sdt>' +
        '<w:p><w:r><w:t>right</w:t></w:r></w:p>',
    );
    const doc = DocxDocument.open(bytes);
    const before = sha256(bytes);
    // D-4: sdt 내부 문단은 문단 목록(인덱스)에 없다.
    const texts = doc.paragraphs().map((paragraph) => paragraph.text);
    expect(texts).toContain('left');
    expect(texts).toContain('right');
    expect(texts).not.toContain('inside sdt');
    const leftIndex = doc.paragraphs().find((paragraph) => paragraph.text === 'left')!.index;
    const rejected = doc.mergeParagraph({ index: leftIndex });
    expect(rejected.ok).toBe(false);
    if (!rejected.ok) {
      expect(rejected.error.code).toBe('UNSUPPORTED_FEATURE');
      expect(rejected.error.details).toMatchObject({ reason: 'non-adjacent-siblings' });
    }
    expect(sha256(doc.save())).toBe(before);
  });

  it('L-2: w:body 직계에서 사이에 w:tbl이 있으면 병합은 UNSUPPORTED_FEATURE reason=non-adjacent-siblings이고 문서는 그대로다', () => {
    const bytes = withCustomParagraphs(
      '<w:p><w:r><w:t>left</w:t></w:r></w:p>' +
        '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
        '<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
        '<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>' +
        '<w:p><w:r><w:t>inside table</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
        '<w:p><w:r><w:t>right</w:t></w:r></w:p>',
    );
    const doc = DocxDocument.open(bytes);
    const before = sha256(bytes);
    // 표 셀 안 문단은 본문 문단 목록에 없다 — left와 right는 문단 인덱스상 이웃이지만 body 직계에선 표로 갈린다.
    const texts = doc.paragraphs().map((paragraph) => paragraph.text);
    expect(texts).toContain('left');
    expect(texts).toContain('right');
    expect(texts).not.toContain('inside table');
    const leftIndex = doc.paragraphs().find((paragraph) => paragraph.text === 'left')!.index;
    const rightIndex = doc.paragraphs().find((paragraph) => paragraph.text === 'right')!.index;
    expect(rightIndex).toBe(leftIndex + 1);
    const rejected = doc.mergeParagraph({ index: leftIndex });
    expect(rejected.ok).toBe(false);
    if (!rejected.ok) {
      expect(rejected.error.code).toBe('UNSUPPORTED_FEATURE');
      expect(rejected.error.details).toMatchObject({ reason: 'non-adjacent-siblings' });
    }
    expect(sha256(doc.save())).toBe(before);
  });

  it('D-2: 대상 문단에 변경 추적(w:ins/w:del)이 있으면 UNSUPPORTED_FEATURE이고 문서는 그대로다', () => {
    const bytes = withCustomParagraphs(
      '<w:p><w:r><w:t>kept </w:t></w:r><w:ins w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins></w:p>',
    );
    const before = sha256(bytes);
    const doc = DocxDocument.open(bytes);
    const edit = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 0, end: 1, text: 'K' });
    expect(edit.ok).toBe(false);
    if (!edit.ok) expect(edit.error.code).toBe('UNSUPPORTED_FEATURE');
    const split = doc.splitParagraph({ index: 2, offset: 1 });
    expect(split.ok).toBe(false);
    if (!split.ok) expect(split.error.code).toBe('UNSUPPORTED_FEATURE');
    const deleted = withCustomParagraphs(
      '<w:p><w:del w:id="2" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>gone</w:delText></w:r></w:del><w:r><w:t>stay</w:t></w:r></w:p>',
    );
    const doc2 = DocxDocument.open(deleted);
    const delEdit = doc2.editText({ kind: 'paragraph', paragraphIndex: 2, start: 0, end: 1, text: 'S' });
    expect(delEdit.ok).toBe(false);
    if (!delEdit.ok) expect(delEdit.error.code).toBe('UNSUPPORTED_FEATURE');
    expect(sha256(doc.save())).toBe(before);
  });

  it('D-2: word/settings.xml에 w:trackRevisions가 켜져 있으면 거부하고, w:val="0"이면 허용한다', () => {
    const on = DocxDocument.open(withSettings('<w:trackRevisions/>'));
    const rejected = on.editText({ kind: 'paragraph', paragraphIndex: 2, start: 0, end: 1, text: 'X' });
    expect(rejected.ok).toBe(false);
    if (!rejected.ok) expect(rejected.error.code).toBe('UNSUPPORTED_FEATURE');
    const rejectedSplit = on.splitParagraph({ index: 2, offset: 1 });
    expect(rejectedSplit.ok).toBe(false);
    if (!rejectedSplit.ok) expect(rejectedSplit.error.code).toBe('UNSUPPORTED_FEATURE');

    const off = DocxDocument.open(withSettings('<w:trackRevisions w:val="0"/>'));
    const allowed = off.editText({ kind: 'paragraph', paragraphIndex: 2, start: 0, end: 1, text: 'X' });
    expect(allowed.ok).toBe(true);
  });
});

describe('R1.1 감사 Major 교정 — 최소 변경 구간 편집의 혼합 서식 보존', () => {
  const MIXED =
    '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Hello </w:t></w:r>' +
    '<w:r><w:rPr><w:i/></w:rPr><w:t>World</w:t></w:r></w:p>';
  const BOLD_RAW = '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Hello </w:t></w:r>';

  it('혼합 서식 문단 1글자 최소 범위 편집 → 저장 → 재개방 후 미편집 런 서식 유지', () => {
    const doc = DocxDocument.open(withCustomParagraphs(MIXED));
    // 'World'의 'o'(7)만 'O'로 최소 범위 치환 — 런 전체 치환 [0, before.length)이 아니다.
    const result = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 7, end: 8, text: 'O' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.before).toBe('Hello World');
    expect(result.value.after).toBe('Hello WOrld');
    expect(result.value.target).toMatchObject({ kind: 'paragraph', paragraphIndex: 2, runIndex: 1 });

    const out = doc.save();
    const xml = docXmlAfter(out);
    // 미편집 굵은 런은 원문 바이트 그대로다(서식·공백 보존 속성 포함).
    expect(xml).toContain(BOLD_RAW);
    // 편집한 이탤릭 런은 자기 rPr을 유지한 채 새 텍스트만 바꾼다.
    expect(xml).toContain('<w:r><w:rPr><w:i/></w:rPr><w:t>WOrld</w:t></w:r>');

    // 저장 → 재개방: 텍스트·서식 모두 유지.
    const reopened = DocxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.paragraphs()[2]!.text).toBe('Hello WOrld');
    const reopenedXml = docXmlAfter(reopened.save());
    expect(reopenedXml).toContain(BOLD_RAW);
    expect(reopenedXml).toContain('<w:r><w:rPr><w:i/></w:rPr><w:t>WOrld</w:t></w:r>');
    const runs = reopened.runs().filter((run) => run.paragraphIndex === 2);
    expect(runs.map((run) => run.text)).toEqual(['Hello ', 'WOrld']);
    // 비대상 파트는 바이트 동일(본문 파트만 변경).
    const diff = diffManifests(BASE, buildManifest(unzipMap(out)));
    expect(diff.changed).toEqual(['word/document.xml']);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
  });

  it('한 글자 편집이 첫(굵은) 런 안에 있어도 뒤 미편집 이탤릭 런은 원문 그대로다', () => {
    const doc = DocxDocument.open(withCustomParagraphs(MIXED));
    const result = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 1, end: 2, text: 'a' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.after).toBe('Hallo World');
    const xml = docXmlAfter(doc.save());
    expect(xml).toContain('<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Hallo </w:t></w:r>');
    expect(xml).toContain('<w:r><w:rPr><w:i/></w:rPr><w:t>World</w:t></w:r>');
    const reopened = DocxDocument.open(doc.save());
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.paragraphs()[2]!.text).toBe('Hallo World');
  });

  it('경계를 가로지르는 최소 삭제와 경계 삽입은 양쪽 잔여 런의 서식을 유지한다', () => {
    const del = DocxDocument.open(withCustomParagraphs(MIXED));
    const deleted = del.editText({ kind: 'paragraph', paragraphIndex: 2, start: 4, end: 8, text: '' });
    expect(deleted.ok).toBe(true);
    if (!deleted.ok) return;
    expect(deleted.value.after).toBe('Hellrld');
    const delXml = docXmlAfter(del.save());
    expect(delXml).toContain('<w:r><w:rPr><w:b/></w:rPr><w:t>Hell</w:t></w:r>');
    expect(delXml).toContain('<w:r><w:rPr><w:i/></w:rPr><w:t>rld</w:t></w:r>');
    expect(DocxDocument.open(del.save()).paragraphs()[2]!.text).toBe('Hellrld');

    // 런 경계(6)에 정확히 놓인 삽입은 왼쪽(굵은) 런 서식을 상속하고 오른쪽 이탤릭 런은 원문 그대로다.
    const ins = DocxDocument.open(withCustomParagraphs(MIXED));
    const inserted = ins.editText({ kind: 'paragraph', paragraphIndex: 2, start: 6, end: 6, text: 'X' });
    expect(inserted.ok).toBe(true);
    if (!inserted.ok) return;
    expect(inserted.value.after).toBe('Hello XWorld');
    const insXml = docXmlAfter(ins.save());
    expect(insXml).toContain('<w:r><w:rPr><w:b/></w:rPr><w:t>Hello X</w:t></w:r>');
    expect(insXml).toContain('<w:r><w:rPr><w:i/></w:rPr><w:t>World</w:t></w:r>');
    expect(DocxDocument.open(ins.save()).paragraphs()[2]!.text).toBe('Hello XWorld');
  });

  it('편집 범위 밖의 복합 런은 조각내지 않고 원문 바이트(런 속성 포함)를 그대로 둔다', () => {
    const complexRun = '<w:r w:rsidR="00AB"><w:rPr><w:b/></w:rPr><w:t>A</w:t><w:br/><w:t>B</w:t></w:r>';
    const doc = DocxDocument.open(withCustomParagraphs(`<w:p><w:r><w:t>X</w:t></w:r>${complexRun}</w:p>`));
    const result = doc.editText({ kind: 'paragraph', paragraphIndex: 2, start: 0, end: 1, text: 'Y' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.after).toBe('YAB');
    const out = doc.save();
    expect(docXmlAfter(out)).toContain(complexRun);
    // 반대로 편집 뒤에 오는 경우에도 원문 그대로다.
    const tail = DocxDocument.open(withCustomParagraphs(`<w:p>${complexRun}<w:r><w:rPr><w:i/></w:rPr><w:t>X</w:t></w:r></w:p>`));
    const tailEdit = tail.editText({ kind: 'paragraph', paragraphIndex: 2, start: 2, end: 3, text: 'Y' });
    expect(tailEdit.ok).toBe(true);
    if (!tailEdit.ok) return;
    expect(tailEdit.value.after).toBe('ABY');
    expect(docXmlAfter(tail.save())).toContain(complexRun);
    const reopened = DocxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.paragraphs()[2]!.text).toBe('YAB');
  });
});
