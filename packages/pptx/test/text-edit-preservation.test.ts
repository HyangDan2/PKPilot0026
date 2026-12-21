/**
 * R1.1 Contract v1.1.0 — PPTX 문단 직접 편집 보존 테스트.
 *
 * REV.01 §2: 평문 오프셋(UTF-16)·gap 규칙(앞/뒤 경계)·런 분할/병합·문단 split/merge·
 * 필드 경계 거부·서로수 경계 거부·실패 시 문서 무변경·재개방 일치.
 */
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { OoxmlPackage, buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';

const INPUT = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);
const BASE = buildManifest(unzipMap(INPUT));

const sha256 = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

/** slide1의 첫 TextBox(shapeId 2)의 p:txBody 내부를 커스텀 문단으로 바꾼 패키지를 만든다. */
function withCustomParagraphs(paragraphsXml: string): Uint8Array {
  const pkg = OoxmlPackage.open(INPUT, { validate: false });
  const xml = pkg.xml('ppt/slides/slide1.xml');
  const anchor = xml.indexOf('name="TextBox 1"');
  const open = xml.indexOf('<p:txBody>', anchor);
  const close = xml.indexOf('</p:txBody>', open);
  if (anchor < 0 || open < 0 || close < 0) throw new Error('TextBox 1 p:txBody를 찾지 못했다');
  const next =
    xml.slice(0, open) +
    `<p:txBody><a:bodyPr/><a:lstStyle/>${paragraphsXml}</p:txBody>` +
    xml.slice(close + '</p:txBody>'.length);
  pkg.setXml('ppt/slides/slide1.xml', next);
  return pkg.save();
}

function slide1Xml(bytes: Uint8Array): string {
  const data = unzipMap(bytes).get('ppt/slides/slide1.xml');
  if (!data) throw new Error('slide1.xml 없음');
  return new TextDecoder().decode(data);
}

describe('R1.1 pptx.text.edit — gap 규칙(앞/뒤 경계)', () => {
  it('예1: 가로지른 비텍스트 요소는 삭제되지 않고 새 텍스트 바로 뒤·원래 순서로 남는다', () => {
    // 원문: AB<br1>CD<br2>EF (평문 ABCDEF), [1,5) → "XY"
    const bytes = withCustomParagraphs(
      '<a:p><a:r><a:rPr b="1"/><a:t>AB</a:t></a:r><a:br/><a:r><a:rPr i="1"/><a:t>CD</a:t></a:r><a:br/><a:r><a:rPr u="sng"/><a:t>EF</a:t></a:r></a:p>',
    );
    const doc = PptxDocument.open(bytes);
    const result = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 1, end: 5, text: 'XY' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.before).toBe('ABCDEF');
    expect(result.value.after).toBe('AXYF');

    const xml = slide1Xml(doc.save());
    const body = xml.slice(xml.indexOf('<p:txBody>'), xml.indexOf('</p:txBody>'));
    // 새 텍스트 XY 뒤에 두 a:br이 원래 순서대로, F 앞에 온다.
    expect(body).toMatch(/<a:t>AXY<\/a:t>.*?<a:br\/><a:br\/>.*?<a:t>F<\/a:t>/);
    // 범위 밖 런 F의 서식은 그대로다.
    expect(body).toContain('<a:rPr u="sng"/>');
    // 새 텍스트는 시작 런(왼쪽 경계)의 rPr(b=1)을 상속한다.
    expect(body).toMatch(/<a:rPr b="1"\/><a:t>AXY<\/a:t>/);

    const reopened = PptxDocument.open(doc.save());
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.shapes(1).find((shape) => shape.shapeId === '2')!.text).toBe('AXYF');

    const diff = diffManifests(BASE, buildManifest(unzipMap(doc.save())));
    expect(diff.changed).toEqual(['ppt/slides/slide1.xml']);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
  });

  it('예2: 삽입 [2,2)에서 g(e) ≤ 2인 요소(a:br)는 새 텍스트 앞에 남는다', () => {
    const bytes = withCustomParagraphs(
      '<a:p><a:r><a:t>AB</a:t></a:r><a:br/><a:r><a:t>CD</a:t></a:r></a:p>',
    );
    const doc = PptxDocument.open(bytes);
    const result = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 2, end: 2, text: 'X' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.after).toBe('ABXCD');
    const xml = slide1Xml(doc.save());
    expect(xml).toMatch(/<a:t>AB<\/a:t><\/a:r><a:br\/><a:r><a:t>XCD<\/a:t><\/a:r>/);
  });

  it('삭제는 텍스트를 지우고 가로지른 요소를 원래 자리 순서로 남긴다', () => {
    const bytes = withCustomParagraphs(
      '<a:p><a:r><a:t>AB</a:t></a:r><a:br/><a:r><a:t>CD</a:t></a:r></a:p>',
    );
    const doc = PptxDocument.open(bytes);
    const result = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 0, end: 4, text: '' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.after).toBe('');
    expect(slide1Xml(doc.save())).toContain('<a:br/>');
  });
});

describe('R1.1 pptx.text.edit — 런 분할/병합과 혼합 서식 보존', () => {
  it('경계가 런 내부를 가르면 rPr을 복제해 나누고, 범위 밖 런의 서식은 그대로다', () => {
    const bytes = withCustomParagraphs(
      '<a:p><a:r><a:rPr sz="1800" b="1"/><a:t>Hello </a:t></a:r><a:r><a:rPr i="1"/><a:t>World</a:t></a:r></a:p>',
    );
    const doc = PptxDocument.open(bytes);
    const result = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 3, end: 8, text: 'XY' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.before).toBe('Hello World');
    expect(result.value.after).toBe('HelXYrld');
    const xml = slide1Xml(doc.save());
    // 굵은 시작 런: "Hel" + 새 텍스트 "XY"가 같은 rPr로 병합된다.
    expect(xml).toContain('<a:r><a:rPr sz="1800" b="1"/><a:t>HelXY</a:t></a:r>');
    // 이탤릭 런: 남은 "rld"는 원래 rPr 그대로다.
    expect(xml).toContain('<a:r><a:rPr i="1"/><a:t>rld</a:t></a:r>');
    const reopened = PptxDocument.open(doc.save());
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.shapes(1).find((shape) => shape.shapeId === '2')!.text).toBe('HelXYrld');
  });

  it('런 경계에 정확히 놓인 삽입은 경계면 왼쪽 런의 rPr을 상속한다', () => {
    const bytes = withCustomParagraphs(
      '<a:p><a:r><a:rPr b="1"/><a:t>AB</a:t></a:r><a:r><a:rPr i="1"/><a:t>CD</a:t></a:r></a:p>',
    );
    const doc = PptxDocument.open(bytes);
    const result = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 2, end: 2, text: 'Z' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.after).toBe('ABZCD');
    expect(slide1Xml(doc.save())).toContain('<a:rPr b="1"/><a:t>ABZ</a:t>');
  });

  it('새 텍스트의 앞뒤 공백은 xml:space="preserve"로 보존한다', () => {
    const bytes = withCustomParagraphs('<a:p><a:r><a:t>Hello</a:t></a:r></a:p>');
    const doc = PptxDocument.open(bytes);
    const result = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 5, end: 5, text: ' world ' });
    expect(result.ok).toBe(true);
    if (result.ok) expect(result.value.after).toBe('Hello world ');
    expect(slide1Xml(doc.save())).toContain('<a:t xml:space="preserve">Hello world </a:t>');
  });

  it('같은 텍스트로 덮으면 No-op이다(파트·리비전 불변, Undo 단위 미생성)', () => {
    const bytes = withCustomParagraphs('<a:p><a:r><a:t>Hello</a:t></a:r></a:p>');
    const doc = PptxDocument.open(bytes);
    const before = doc.revision.revision;
    const result = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 1, end: 3, text: 'el' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.meta.changedParts).toEqual([]);
    expect(result.meta.revisionAfter).toBe(before);
    expect(doc.historyState().undoDepth).toBe(0);
  });
});

describe('R1.1 pptx.text.edit — 거부와 무변경', () => {
  it('필드(a:fld) 구간과 교차하거나 안의 경계는 UNSUPPORTED_FEATURE이고 문서는 그대로다', () => {
    const bytes = withCustomParagraphs(
      '<a:p><a:r><a:t>ab</a:t></a:r><a:fld id="{11111111-1111-1111-1111-111111111111}" type="slidenum"><a:t>777</a:t></a:fld><a:r><a:t>cd</a:t></a:r></a:p>',
    );
    const before = sha256(bytes);
    const doc = PptxDocument.open(bytes);
    const crossing = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 0, end: 4, text: 'X' });
    expect(crossing.ok).toBe(false);
    if (!crossing.ok) expect(crossing.error.code).toBe('UNSUPPORTED_FEATURE');
    const inside = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 3, end: 3, text: 'X' });
    expect(inside.ok).toBe(false);
    if (!inside.ok) expect(inside.error.code).toBe('UNSUPPORTED_FEATURE');
    expect(sha256(doc.save())).toBe(before);
    expect(doc.historyState().undoDepth).toBe(0);
  });

  it('복합 런(a:r에 a:t 외 자식이 있는 런) 내부를 가르면 UNSUPPORTED_FEATURE다', () => {
    // a:r 안에 a:t 두 개가 있는 복합 런(비정상이지만 손상 판정 대상)
    const bytes = withCustomParagraphs(
      '<a:p><a:r><a:t>AB</a:t><a:t>CD</a:t></a:r></a:p>',
    );
    const doc = PptxDocument.open(bytes);
    const partial = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 1, end: 3, text: 'X' });
    expect(partial.ok).toBe(false);
    if (!partial.ok) expect(partial.error.code).toBe('UNSUPPORTED_FEATURE');
    // 런 전체 텍스트를 덮으면 허용된다.
    const whole = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 0, end: 4, text: 'XY' });
    expect(whole.ok).toBe(true);
    if (whole.ok) expect(whole.value.after).toBe('XY');
  });

  it('오프셋 초과·역전·서로수 절단은 INVALID_REQUEST, expectedText 불일치는 STALE_REVISION', () => {
    const bytes = withCustomParagraphs('<a:p><a:r><a:t>A😀B</a:t></a:r></a:p>');
    const before = sha256(bytes);
    const doc = PptxDocument.open(bytes);
    const beyond = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 0, end: 99, text: 'X' });
    expect(beyond.ok).toBe(false);
    if (!beyond.ok) expect(beyond.error.code).toBe('INVALID_REQUEST');
    const reversed = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 3, end: 1, text: 'X' });
    expect(reversed.ok).toBe(false);
    if (!reversed.ok) expect(reversed.error.code).toBe('INVALID_REQUEST');
    // "A😀B": 😀는 [1,3) 서로수 쌍 — 2에서 가르면 거부.
    const surrogate = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 2, end: 2, text: 'X' });
    expect(surrogate.ok).toBe(false);
    if (!surrogate.ok) expect(surrogate.error.code).toBe('INVALID_REQUEST');
    const stale = doc.editText({
      slideIndex: 1,
      shapeId: '2',
      paragraphIndex: 0,
      start: 0,
      end: 1,
      text: 'Z',
      expectedText: 'nope',
    });
    expect(stale.ok).toBe(false);
    if (!stale.ok) expect(stale.error.code).toBe('STALE_REVISION');
    expect(sha256(doc.save())).toBe(before);
  });

  it('텍스트 본문이 없는 표·차트 프레임은 UNSUPPORTED_FEATURE, 없는 문단은 TARGET_NOT_FOUND', () => {
    const doc = PptxDocument.open(INPUT);
    const table = doc.editText({ slideIndex: 2, shapeId: '3', paragraphIndex: 0, start: 0, end: 0, text: 'x' });
    expect(table.ok).toBe(false);
    if (!table.ok) expect(table.error.code).toBe('UNSUPPORTED_FEATURE');
    const missing = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 9, start: 0, end: 0, text: 'x' });
    expect(missing.ok).toBe(false);
    if (!missing.ok) expect(missing.error.code).toBe('TARGET_NOT_FOUND');
  });
});

describe('R1.1 pptx.paragraph.{insert,split,merge}', () => {
  it('split: 왼쪽 원문 pPr 유지·오른쪽 pPr 복제·비텍스트 요소는 gap 규칙으로 이동한다', () => {
    const bytes = withCustomParagraphs(
      '<a:p><a:pPr algn="ctr"/><a:r><a:rPr b="1"/><a:t>AB</a:t></a:r><a:br/><a:r><a:rPr i="1"/><a:t>CD</a:t></a:r></a:p>',
    );
    const doc = PptxDocument.open(bytes);
    const result = doc.splitParagraph({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, offset: 2 });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.before).toBe('ABCD');
    expect(result.value.left).toBe('AB');
    expect(result.value.right).toBe('CD');
    const out = doc.save();
    const xml = slide1Xml(out);
    // 문단 두 개, 둘 다 pPr을 갖는다(a:br은 g=2 ≤ offset → 왼쪽 끝).
    expect(xml).toContain('<a:p><a:pPr algn="ctr"/><a:r><a:rPr b="1"/><a:t>AB</a:t></a:r><a:br/></a:p><a:p><a:pPr algn="ctr"/><a:r><a:rPr i="1"/><a:t>CD</a:t></a:r></a:p>');
    const reopened = PptxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.shapes(1).find((shape) => shape.shapeId === '2')!.text).toBe('AB\nCD');
  });

  it('split: 런 내부 오프셋은 rPr을 복제해 런을 나누고, offset=len이면 오른쪽이 빈 문단이다', () => {
    const bytes = withCustomParagraphs(
      '<a:p><a:r><a:rPr b="1"/><a:t>ABCD</a:t></a:r></a:p>',
    );
    const doc = PptxDocument.open(bytes);
    const mid = doc.splitParagraph({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, offset: 2 });
    expect(mid.ok).toBe(true);
    if (!mid.ok) return;
    expect(mid.value.left).toBe('AB');
    expect(mid.value.right).toBe('CD');
    const end = doc.splitParagraph({ slideIndex: 1, shapeId: '2', paragraphIndex: 1, offset: 2 });
    expect(end.ok).toBe(true);
    if (!end.ok) return;
    expect(end.value.left).toBe('CD');
    expect(end.value.right).toBe('');
    const shape = PptxDocument.open(doc.save()).shapes(1).find((entry) => entry.shapeId === '2')!;
    expect(shape.text).toBe('AB\nCD\n');
  });

  it('merge: 앞 pPr 유지·뒤 pPr 폐기, 같은 rPr 인접 런은 병합된다', () => {
    const bytes = withCustomParagraphs(
      '<a:p><a:pPr algn="l"/><a:r><a:rPr b="1"/><a:t>Hello </a:t></a:r></a:p><a:p><a:pPr algn="ctr"/><a:r><a:rPr b="1"/><a:t>World</a:t></a:r></a:p>',
    );
    const doc = PptxDocument.open(bytes);
    const result = doc.mergeParagraph({ slideIndex: 1, shapeId: '2', paragraphIndex: 0 });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.beforeLeft).toBe('Hello ');
    expect(result.value.beforeRight).toBe('World');
    expect(result.value.after).toBe('Hello World');
    const xml = slide1Xml(doc.save());
    expect(xml).toContain('<a:r><a:rPr b="1"/><a:t>Hello World</a:t></a:r>');
    expect(xml).toContain('<a:p><a:pPr algn="l"/><a:r><a:rPr b="1"/><a:t>Hello World</a:t></a:r></a:p>');
    // 다른 도형(4·5번)의 원래 algn="ctr"는 건드리지 않는다.
    expect([...xml.matchAll(/algn="ctr"/g)]).toHaveLength(2);
    expect(PptxDocument.open(doc.save()).validate().ok).toBe(true);
    expect(doc.shapes(1).find((shape) => shape.shapeId === '2')!.text).toBe('Hello World');
  });

  it('merge: 다음 문단이 없으면 TARGET_NOT_FOUND이고 문서는 그대로다', () => {
    const bytes = withCustomParagraphs('<a:p><a:r><a:t>only</a:t></a:r></a:p>');
    const before = sha256(bytes);
    const doc = PptxDocument.open(bytes);
    const result = doc.mergeParagraph({ slideIndex: 1, shapeId: '2', paragraphIndex: 0 });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('TARGET_NOT_FOUND');
    expect(sha256(doc.save())).toBe(before);
  });

  it('insert: template 문단의 pPr·rPr을 복제하고 지정 위치 앞에 넣는다', () => {
    const bytes = withCustomParagraphs(
      '<a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="2000" b="1"/><a:t>First</a:t></a:r></a:p>',
    );
    const doc = PptxDocument.open(bytes);
    const appended = doc.insertParagraph({ slideIndex: 1, shapeId: '2', text: 'Second' });
    expect(appended.ok).toBe(true);
    if (!appended.ok) return;
    expect(appended.value.paragraphIndex).toBe(1);
    expect(appended.value.paragraphCount).toBe(2);
    const before = doc.insertParagraph({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, text: 'Zero', templateParagraphIndex: 0 });
    expect(before.ok).toBe(true);
    if (!before.ok) return;
    expect(before.value.paragraphIndex).toBe(0);
    expect(before.value.paragraphCount).toBe(3);
    expect(doc.shapes(1).find((shape) => shape.shapeId === '2')!.text).toBe('Zero\nFirst\nSecond');
    const xml = slide1Xml(doc.save());
    expect(xml).toContain('<a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="2000" b="1"/><a:t>Zero</a:t></a:r></a:p>');
    expect(PptxDocument.open(doc.save()).validate().ok).toBe(true);
    const bad = doc.insertParagraph({ slideIndex: 1, shapeId: '2', paragraphIndex: 99, text: 'x' });
    expect(bad.ok).toBe(false);
    if (!bad.ok) expect(bad.error.code).toBe('TARGET_NOT_FOUND');
  });
});

describe('R1.1 감사 Major 교정 — 최소 변경 구간 편집의 혼합 서식 보존', () => {
  const MIXED =
    '<a:p><a:r><a:rPr sz="1800" b="1"/><a:t xml:space="preserve">Hello </a:t></a:r>' +
    '<a:r><a:rPr i="1"/><a:t>World</a:t></a:r></a:p>';
  const BOLD_RAW = '<a:r><a:rPr sz="1800" b="1"/><a:t xml:space="preserve">Hello </a:t></a:r>';

  it('혼합 서식 문단 1글자 최소 범위 편집 → 저장 → 재개방 후 미편집 런 서식 유지', () => {
    const doc = PptxDocument.open(withCustomParagraphs(MIXED));
    const result = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 7, end: 8, text: 'O' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.before).toBe('Hello World');
    expect(result.value.after).toBe('Hello WOrld');

    const out = doc.save();
    const xml = slide1Xml(out);
    // 미편집 굵은 런은 원문 바이트 그대로다(크기·굵기·공백 보존 속성 포함).
    expect(xml).toContain(BOLD_RAW);
    // 편집한 이탤릭 런은 자기 rPr을 유지한 채 새 텍스트만 바꾼다.
    expect(xml).toContain('<a:r><a:rPr i="1"/><a:t>WOrld</a:t></a:r>');

    const reopened = PptxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.shapes(1).find((shape) => shape.shapeId === '2')!.text).toBe('Hello WOrld');
    expect(slide1Xml(reopened.save())).toContain(BOLD_RAW);
    expect(slide1Xml(reopened.save())).toContain('<a:r><a:rPr i="1"/><a:t>WOrld</a:t></a:r>');
    const diff = diffManifests(BASE, buildManifest(unzipMap(out)));
    expect(diff.changed).toEqual(['ppt/slides/slide1.xml']);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
  });

  it('한 글자 편집이 첫(굵은) 런 안에 있어도 뒤 미편집 이탤릭 런은 원문 그대로다', () => {
    const doc = PptxDocument.open(withCustomParagraphs(MIXED));
    const result = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 1, end: 2, text: 'a' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.after).toBe('Hallo World');
    const xml = slide1Xml(doc.save());
    expect(xml).toContain('<a:r><a:rPr sz="1800" b="1"/><a:t xml:space="preserve">Hallo </a:t></a:r>');
    expect(xml).toContain('<a:r><a:rPr i="1"/><a:t>World</a:t></a:r>');
    const reopened = PptxDocument.open(doc.save());
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.shapes(1).find((shape) => shape.shapeId === '2')!.text).toBe('Hallo World');
  });

  it('경계를 가로지르는 최소 삭제와 경계 삽입은 양쪽 잔여 런의 서식을 유지한다', () => {
    const del = PptxDocument.open(withCustomParagraphs(MIXED));
    const deleted = del.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 4, end: 8, text: '' });
    expect(deleted.ok).toBe(true);
    if (!deleted.ok) return;
    expect(deleted.value.after).toBe('Hellrld');
    const delXml = slide1Xml(del.save());
    expect(delXml).toContain('<a:r><a:rPr sz="1800" b="1"/><a:t>Hell</a:t></a:r>');
    expect(delXml).toContain('<a:r><a:rPr i="1"/><a:t>rld</a:t></a:r>');
    expect(PptxDocument.open(del.save()).shapes(1).find((shape) => shape.shapeId === '2')!.text).toBe('Hellrld');

    const ins = PptxDocument.open(withCustomParagraphs(MIXED));
    const inserted = ins.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 6, end: 6, text: 'X' });
    expect(inserted.ok).toBe(true);
    if (!inserted.ok) return;
    expect(inserted.value.after).toBe('Hello XWorld');
    const insXml = slide1Xml(ins.save());
    expect(insXml).toContain('<a:r><a:rPr sz="1800" b="1"/><a:t>Hello X</a:t></a:r>');
    expect(insXml).toContain('<a:r><a:rPr i="1"/><a:t>World</a:t></a:r>');
    expect(PptxDocument.open(ins.save()).shapes(1).find((shape) => shape.shapeId === '2')!.text).toBe('Hello XWorld');
  });

  it('편집 범위 밖의 복합 런은 조각내지 않고 원문 바이트를 그대로 둔다', () => {
    const complexRun = '<a:r><a:rPr b="1"/><a:t>AB</a:t><a:t>CD</a:t></a:r>';
    const doc = PptxDocument.open(withCustomParagraphs(`<a:p><a:r><a:t>X</a:t></a:r>${complexRun}</a:p>`));
    const result = doc.editText({ slideIndex: 1, shapeId: '2', paragraphIndex: 0, start: 0, end: 1, text: 'Y' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.after).toBe('YABCD');
    expect(slide1Xml(doc.save())).toContain(complexRun);
    const reopened = PptxDocument.open(doc.save());
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.shapes(1).find((shape) => shape.shapeId === '2')!.text).toBe('YABCD');
  });
});
