/**
 * R1.2 Contract v1.2.0 — `docx.render.inspect` 회귀 테스트.
 *
 * 읽기 멱등·바이트 무변경, docDefaults→스타일 체인→직접 서식 병합, 번호 정의 해석(카운터 미계산),
 * 테마 색·글꼴 해석, 표 열폭·병합·음영, 그림 배치, 섹션·머리글 목록, 경고(missingStyle·missingNumbering),
 * 부분 조회(paragraphIndex·tableIndex·include·limit).
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { DocxDocument } from '@pkpilot0026/docx';
import { OoxmlPackage, unzipMap } from '@pkpilot0026/opc';

const read = (relative: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../${relative}`, import.meta.url))));

const DOCX = read('fixtures/docx/complex-report.docx');

function patched(partName: string, mutate: (xml: string) => string): Uint8Array {
  const pkg = OoxmlPackage.open(DOCX, { validate: false });
  pkg.setXml(partName, mutate(pkg.xml(partName)));
  return pkg.save();
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i += 1) if (a[i] !== b[i]) return false;
  return true;
}

describe('R1.2 docx.render.inspect — 읽기 멱등·바이트 무변경', () => {
  it('호출 전후 export 바이트·리비전·changedParts가 변하지 않고 2회 호출이 deep-equal이다', async () => {
    const doc = DocxDocument.open(DOCX);
    const before = doc.save();
    const first = await doc.execute({ functionId: 'docx.render.inspect', request: {} });
    expect(first.ok).toBe(true);
    if (!first.ok) return;
    expect(first.meta.changedParts).toEqual([]);
    expect(first.meta.revisionBefore).toBe(first.meta.revisionAfter);
    expect(first.meta.bytesBefore).toBe(first.meta.bytesAfter);
    const second = await doc.execute({ functionId: 'docx.render.inspect', request: {} });
    expect(second.ok).toBe(true);
    if (!second.ok) return;
    expect(second.value).toEqual(first.value);
    expect(sameBytes(before, doc.save())).toBe(true);
    expect(Object.keys(unzipMap(doc.save())).sort()).toEqual(Object.keys(unzipMap(before)).sort());
  });

  it('실패 응답에서도 문서는 그대로다(INVALID_REQUEST·TARGET_NOT_FOUND·PART_NOT_FOUND)', async () => {
    const doc = DocxDocument.open(DOCX);
    const before = doc.save();
    const both = await doc.execute({
      functionId: 'docx.render.inspect',
      request: { paragraphIndex: 0, tableIndex: 0 },
    });
    expect(both.ok).toBe(false);
    if (!both.ok) expect(both.error.code).toBe('INVALID_REQUEST');
    const missingParagraph = await doc.execute({ functionId: 'docx.render.inspect', request: { paragraphIndex: 9999 } });
    expect(missingParagraph.ok).toBe(false);
    if (!missingParagraph.ok) expect(missingParagraph.error.code).toBe('TARGET_NOT_FOUND');
    const missingTable = await doc.execute({ functionId: 'docx.render.inspect', request: { tableIndex: 99 } });
    expect(missingTable.ok).toBe(false);
    if (!missingTable.ok) expect(missingTable.error.code).toBe('TARGET_NOT_FOUND');
    const missingPart = await doc.execute({ functionId: 'docx.render.inspect', request: { partName: 'word/nope.xml' } });
    expect(missingPart.ok).toBe(false);
    if (!missingPart.ok) expect(missingPart.error.code).toBe('PART_NOT_FOUND');
    expect(sameBytes(before, doc.save())).toBe(true);
  });
});

describe('R1.2 docx.render.inspect — 원문 대조', () => {
  it('문단 스타일 체인·docDefaults 병합·런 서식을 반환한다', async () => {
    const doc = DocxDocument.open(DOCX);
    const result = await doc.execute({ functionId: 'docx.render.inspect', request: {} });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as any;
    expect(value.format).toBe('docx');
    expect(value.partName).toBe('word/document.xml');
    expect(value.isBody).toBe(true);
    expect(value.paragraphs).toHaveLength(11);
    expect(value.truncated).toBe(false);

    const first = value.paragraphs[0];
    expect(first).toMatchObject({
      index: 0,
      text: 'Document Engine Preservation Fixture',
      styleId: 'Heading1',
      styleChain: ['Normal', 'Heading1'],
      numPr: null,
    });
    expect(first.ref).toBe('pkref1:docx:paragraph:word/document.xml?paragraphIndex=0');
    const run = first.runs[0];
    expect(run).toMatchObject({ kind: 'text', text: 'Document Engine Preservation Fixture' });
    expect(run.format.fontFamily).toMatchObject({ ascii: 'Aptos', hAnsi: 'Aptos', eastAsia: 'Aptos', cs: 'Aptos' });
    expect(run.format.fontSizeHalfPoints).toBe(32);
    expect(run.format.color).toMatchObject({ val: '2E74B5', resolvedHex: '#2E74B5' });

    // 표·문단 직접 서식: bold run
    const mixed = value.paragraphs[1];
    const bold = mixed.runs.find((candidate: any) => candidate.format.bold === true);
    expect(bold).toBeDefined();
    expect(mixed.runs.map((candidate: any) => candidate.text).join('')).toContain('REPLACE_ME_DOCX');
  });

  it('번호 정의(numId→abstractNum→ilvl/startOverride)를 해석하고 카운터는 계산하지 않는다', async () => {
    const doc = DocxDocument.open(DOCX);
    const result = await doc.execute({ functionId: 'docx.render.inspect', request: {} });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as any;
    expect(value.numbering.nums['2']).toMatchObject({ abstractNumId: '2', overrides: [{ ilvl: 0, startOverride: 1 }] });
    expect(value.numbering.abstracts['2'].levels.length).toBeGreaterThan(0);
    const bullet = value.paragraphs[4];
    expect(bullet.numPr).toEqual({ numId: '2', ilvl: 0 });
    expect(bullet.numbering).toMatchObject({ numId: '2', ilvl: 0, numFmt: 'bullet', lvlText: '•', start: 1 });
    const decimal = value.paragraphs[6];
    expect(decimal.numbering).toMatchObject({ numFmt: 'decimal', lvlText: '%1)' });
  });

  it('스타일·테마·표·그림·섹션·머리글을 반환한다', async () => {
    const doc = DocxDocument.open(DOCX);
    const result = await doc.execute({ functionId: 'docx.render.inspect', request: {} });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as any;
    expect(Object.keys(value.styles).length).toBe(31);
    expect(value.styles.Heading1).toMatchObject({ styleId: 'Heading1', type: 'paragraph', basedOn: 'Normal' });
    expect(value.theme.partName).toBe('word/theme/theme1.xml');
    expect(value.theme.colorScheme.accent1).toMatchObject({ resolvedHex: '#4472C4' });
    expect(value.theme.fontScheme.major.latin).toBeTruthy();

    expect(value.tables).toHaveLength(1);
    const table = value.tables[0];
    expect(table).toMatchObject({ index: 0, rows: 5, cols: 3, gridColumns: [3369, 3369, 3369] });
    expect(table.cells).toHaveLength(15);
    expect(table.cells[0]).toMatchObject({ row: 0, col: 0, gridSpan: 1, vMerge: null, hMerge: false });
    expect(table.cells[0].shading).toMatchObject({ fill: 'E8EEF7', val: 'clear' });
    expect(table.ref).toBe('pkref1:docx:table:word/document.xml?tableIndex=0');

    expect(value.images).toHaveLength(1);
    expect(value.images[0]).toMatchObject({
      partName: 'word/document.xml',
      targetPartName: 'word/media/image1.png',
      contentType: 'image/png',
      bytes: 2436,
      widthEmu: 4000500,
      heightEmu: 2247900,
      anchor: { type: 'inline' },
    });
    expect(value.section.count).toBe(2);
    expect(value.section.sections[0].pageSize).toMatchObject({ width: 11906, height: 16838, orientation: 'portrait' });
    expect(value.section.sections[0].headerReferences[0]).toMatchObject({ type: 'default', partName: 'word/header1.xml' });
    expect(value.headersFooters.map((entry: any) => entry.partName)).toContain('word/header1.xml');
    expect(value.headersFooters.map((entry: any) => entry.partName)).toContain('word/footer1.xml');
    expect(value.warnings).toEqual([]);
  });

  it('paragraphIndex·tableIndex·include·limit로 부분 조회한다', async () => {
    const doc = DocxDocument.open(DOCX);
    const single = await doc.execute({ functionId: 'docx.render.inspect', request: { paragraphIndex: 4 } });
    expect(single.ok).toBe(true);
    if (!single.ok) return;
    expect((single.value as any).paragraphs).toHaveLength(1);
    expect((single.value as any).paragraphs[0].index).toBe(4);

    const singleTable = await doc.execute({ functionId: 'docx.render.inspect', request: { tableIndex: 0 } });
    expect(singleTable.ok).toBe(true);
    if (!singleTable.ok) return;
    expect((singleTable.value as any).tables).toHaveLength(1);
    expect((singleTable.value as any).paragraphs).toHaveLength(0);

    const onlyParagraphs = await doc.execute({
      functionId: 'docx.render.inspect',
      request: { include: ['paragraphs'] },
    });
    expect(onlyParagraphs.ok).toBe(true);
    if (!onlyParagraphs.ok) return;
    const filtered = onlyParagraphs.value as any;
    expect(filtered.paragraphs.length).toBeGreaterThan(0);
    expect(filtered.tables).toEqual([]);
    expect(filtered.images).toEqual([]);
    expect(filtered.styles).toBeUndefined();
    expect(filtered.numbering).toBeUndefined();
    expect(filtered.theme).toBeUndefined();
    expect(filtered.section).toBeUndefined();
    expect(filtered.headersFooters).toBeUndefined();

    const limited = await doc.execute({ functionId: 'docx.render.inspect', request: { limit: 3 } });
    expect(limited.ok).toBe(true);
    if (!limited.ok) return;
    const limitedValue = limited.value as any;
    expect(limitedValue.paragraphs).toHaveLength(3);
    expect(limitedValue.tables).toHaveLength(0);
    expect(limitedValue.truncated).toBe(true);

    const headerOnly = await doc.execute({
      functionId: 'docx.render.inspect',
      request: { partName: 'word/header1.xml', include: ['paragraphs'] },
    });
    expect(headerOnly.ok).toBe(true);
    if (!headerOnly.ok) return;
    expect((headerOnly.value as any).partName).toBe('word/header1.xml');
    expect((headerOnly.value as any).isBody).toBe(false);
    expect((headerOnly.value as any).paragraphs.length).toBeGreaterThan(0);
  });
});

describe('R1.2 docx.render.inspect — 미정의 값 폴백과 경고', () => {
  it('테마에 없는 themeColor는 resolvedHex null + themeColorMissing이다', async () => {
    const bytes = patched('word/styles.xml', (xml) =>
      xml.replace('w:val="2E74B5"', 'w:val="2E74B5" w:themeColor="accent99"'),
    );
    const doc = DocxDocument.open(bytes);
    const result = await doc.execute({ functionId: 'docx.render.inspect', request: { paragraphIndex: 0 } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const color = (result.value as any).paragraphs[0].runs[0].format.color;
    expect(color).toMatchObject({ themeColor: 'accent99', resolvedHex: null, unresolvedReason: 'themeColorMissing' });
  });

  it('정의 없는 스타일·번호는 warnings(missingStyle·missingNumbering)와 함께 null이다', async () => {
    const bytes = patched('word/document.xml', (xml) =>
      xml
        .replace('<w:pStyle w:val="Heading1"/>', '<w:pStyle w:val="NopeStyle"/>')
        .replace('<w:numId w:val="2"/>', '<w:numId w:val="99"/>'),
    );
    const doc = DocxDocument.open(bytes);
    const result = await doc.execute({ functionId: 'docx.render.inspect', request: {} });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as any;
    expect(value.warnings.some((warning: any) => warning.code === 'missingStyle')).toBe(true);
    expect(value.warnings.some((warning: any) => warning.code === 'missingNumbering')).toBe(true);
    expect(value.paragraphs[0].styleChain).toEqual([]);
    expect(value.paragraphs[0].numbering).toBeNull();
  });
});
