/**
 * R1.2 Contract v1.2.0 — `xlsx.sheet.rename` 시트 참조 재작성 회귀 테스트 (§6.1).
 *
 * in-scope(수식 셀·definedName·차트·조건부/유효성·하이퍼링크) 토큰 치환, 문자열 리터럴 보존,
 * 따옴표 규칙, 외부 참조 skippedExternal, out-of-scope 보고(meta.unsupported 유지), No-op,
 * 보수 실패(UNSUPPORTED_FEATURE 원자적 거부·문서 무변경).
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8 } from 'fflate';

import { OoxmlPackage, unzipMap } from '@pkpilot0026/opc';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';

const read = (relative: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../${relative}`, import.meta.url))));

const ADVANCED = read('fixtures/xlsx/advanced-workbook.xlsx');
const DEMO = read('fixtures/xlsx/demo-workbook.xlsx');

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i += 1) if (a[i] !== b[i]) return false;
  return true;
}

/** demo-workbook에 in-scope·외부·out-of-scope 참조를 심는다. */
function buildSynthetic(): { bytes: Uint8Array; pivotXml: string } {
  const pkg = OoxmlPackage.open(DEMO, { validate: false });
  const sheet2 = pkg.xml('xl/worksheets/sheet2.xml');
  const added = '<row r="20"><c r="A20"><f>\'매출 요약\'!B2*2</f><v>0</v></c><c r="B20"><f>SUM(\'매출 요약\'!B2:B3)+"매출 요약!keep"</f><v>0</v></c></row>';
  pkg.setXml('xl/worksheets/sheet2.xml', sheet2.replace('</sheetData>', `${added}</sheetData>`));

  const sheet1 = pkg.xml('xl/worksheets/sheet1.xml');
  const external = '<row r="20"><c r="A20"><f>[Book.xlsx]\'매출 요약\'!A1+[1]\'매출 요약\'!B2</f><v>0</v></c></row>';
  pkg.setXml('xl/worksheets/sheet1.xml', sheet1.replace('</sheetData>', `${external}</sheetData>`));

  const workbook = pkg.xml('xl/workbook.xml');
  const definedNames = '<definedNames><definedName name="TotalSales">\'매출 요약\'!$B$2</definedName></definedNames>';
  pkg.setXml('xl/workbook.xml', workbook.replace(/<calcPr\b/, `${definedNames}<calcPr`));

  const pivotXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<cacheFields count="1"><cacheField name="매출" formula="\'매출 요약\'!$B$2"/></cacheFields>' +
    '</pivotCacheDefinition>';
  pkg.setXml('xl/pivotCache/pivotCacheDefinition1.xml', pivotXml);
  return { bytes: pkg.save(), pivotXml };
}

describe('R1.2 xlsx.sheet.rename — in-scope 참조 재작성', () => {
  it('차트 c:f와 하이퍼링크 location을 새 이름(따옴표형)으로 재작성하고 rewritten을 보고한다', async () => {
    const doc = XlsxDocument.open(ADVANCED);
    const result = await doc.execute({ functionId: 'xlsx.sheet.rename', request: { sheet: '표', name: '표 2' } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as any;
    expect(value).toMatchObject({ from: '표', sheet: '표 2' });
    expect(value.rewritten).toEqual({
      formulaCells: 0,
      definedNames: 0,
      charts: 3,
      conditionalAndValidation: 0,
      hyperlinks: 1,
      total: 4,
      parts: ['xl/charts/chart1.xml', 'xl/worksheets/sheet1.xml'],
      skippedExternal: 0,
      outOfScope: { total: 0, parts: [], kinds: [] },
    });
    // 재작성 성공 시 meta.unsupported에 sheet.formulaReference가 없다.
    expect(result.meta.unsupported.some((entry) => entry.feature === 'sheet.formulaReference')).toBe(false);
    expect(result.meta.changedParts).toContain('xl/charts/chart1.xml');
    expect(result.meta.changedParts).toContain('xl/worksheets/sheet1.xml');
    expect(result.meta.changedParts).toContain('xl/workbook.xml');

    const out = await doc.export();
    const parts = unzipMap(out);
    const chart = strFromU8(parts.get('xl/charts/chart1.xml')!);
    expect(chart).toContain("<c:f>'표 2'!$B$1</c:f>");
    expect(chart).toContain("<c:f>'표 2'!$A$2:$A$3</c:f>");
    const sheet1 = strFromU8(parts.get('xl/worksheets/sheet1.xml')!);
    expect(sheet1).toContain('location="\'표 2\'!A1"');
    const reopened = XlsxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    const list = await reopened.execute({ functionId: 'xlsx.sheet.list', request: {} });
    expect(list.ok).toBe(true);
    if (list.ok) expect((list.value as any).sheets.map((entry: any) => entry.sheet)).toContain('표 2');
  });

  it('수식 셀·definedName을 재작성하고 문자열 리터럴은 건드리지 않으며 외부 참조는 skippedExternal로 센다', async () => {
    const { bytes, pivotXml } = buildSynthetic();
    const doc = XlsxDocument.open(bytes);
    const result = await doc.execute({ functionId: 'xlsx.sheet.rename', request: { sheet: '매출 요약', name: 'Sales_2026' } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const rewritten = (result.value as any).rewritten;
    expect(rewritten.formulaCells).toBe(2);
    expect(rewritten.definedNames).toBe(1);
    expect(rewritten.skippedExternal).toBe(2);
    expect(rewritten.outOfScope.total).toBeGreaterThanOrEqual(1);
    expect(rewritten.outOfScope.kinds).toEqual(['pivotCache']);
    expect(rewritten.outOfScope.parts).toEqual(['xl/pivotCache/pivotCacheDefinition1.xml']);
    expect(rewritten.parts).toContain('xl/worksheets/sheet2.xml');
    expect(rewritten.parts).toContain('xl/workbook.xml');

    // out-of-scope는 보고만 — meta.unsupported sheet.formulaReference(action ignored) 유지.
    const unsupported = result.meta.unsupported.find((entry) => entry.feature === 'sheet.formulaReference');
    expect(unsupported).toBeDefined();
    expect(unsupported?.action).toBe('ignored');

    const out = await doc.export();
    const parts = unzipMap(out);
    const sheet2 = strFromU8(parts.get('xl/worksheets/sheet2.xml')!);
    // 원문이 따옴표형이었으므로 새 이름도 따옴표형, 문자열 리터럴 안은 그대로.
    expect(sheet2).toContain('SUM(\'Sales_2026\'!B2:B3)+"매출 요약!keep"');
    expect(sheet2).toContain("<f>'Sales_2026'!B2*2</f>");
    const sheet1 = strFromU8(parts.get('xl/worksheets/sheet1.xml')!);
    // 외부 워크북 참조는 재작성하지 않는다.
    expect(sheet1).toContain("[Book.xlsx]'매출 요약'!A1+[1]'매출 요약'!B2");
    const workbook = strFromU8(parts.get('xl/workbook.xml')!);
    expect(workbook).toContain('<definedName name="TotalSales">\'Sales_2026\'!$B$2</definedName>');
    // out-of-scope 파트는 바이트 그대로다.
    expect(strFromU8(parts.get('xl/pivotCache/pivotCacheDefinition1.xml')!)).toBe(pivotXml);
    expect(XlsxDocument.open(out).validate().ok).toBe(true);
  });

  it('원문이 비따옴표형이고 새 이름이 안전한 식별자면 비따옴표형을 유지한다', async () => {
    const pkg = OoxmlPackage.open(DEMO, { validate: false });
    const sheet2 = pkg.xml('xl/worksheets/sheet2.xml');
    pkg.setXml(
      'xl/worksheets/sheet2.xml',
      sheet2.replace('</sheetData>', '<row r="21"><c r="A21"><f>일정!A1+1</f><v>0</v></c></row></sheetData>'),
    );
    const doc = XlsxDocument.open(pkg.save());
    const result = await doc.execute({ functionId: 'xlsx.sheet.rename', request: { sheet: '일정', name: 'Schedule' } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect((result.value as any).rewritten).toMatchObject({ formulaCells: 1, total: 1 });
    const out = await doc.export();
    const exported = strFromU8(unzipMap(out).get('xl/worksheets/sheet2.xml')!);
    expect(exported).toContain('<f>Schedule!A1+1</f>');
    expect(XlsxDocument.open(out).validate().ok).toBe(true);
  });

  it('같은 이름으로 rename하면 No-op이고 rewritten을 생략한다', async () => {
    const doc = XlsxDocument.open(ADVANCED);
    const before = await doc.export();
    const result = await doc.execute({ functionId: 'xlsx.sheet.rename', request: { sheet: '표', name: '표' } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect('rewritten' in (result.value as any)).toBe(false);
    expect(result.meta.changedParts).toEqual([]);
    expect(sameBytes(before, await doc.export())).toBe(true);
  });
});

describe('R1.2 xlsx.sheet.rename — 보수 실패(원자적 거부)', () => {
  it('닫히지 않은 따옴표 시트 토큰이 있으면 UNSUPPORTED_FEATURE로 거부하고 문서는 그대로다', async () => {
    const pkg = OoxmlPackage.open(DEMO, { validate: false });
    const sheet2 = pkg.xml('xl/worksheets/sheet2.xml');
    pkg.setXml(
      'xl/worksheets/sheet2.xml',
      sheet2.replace('</sheetData>', '<row r="30"><c r="A30"><f>\'매출 요약!A1</f></c></row></sheetData>'),
    );
    const bytes = pkg.save();
    const doc = XlsxDocument.open(bytes);
    const before = await doc.export();
    const result = await doc.execute({ functionId: 'xlsx.sheet.rename', request: { sheet: '매출 요약', name: 'Sales_2026' } });
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.error.code).toBe('UNSUPPORTED_FEATURE');
      expect(result.error.details).toMatchObject({
        partName: 'xl/worksheets/sheet2.xml',
        reason: 'unclosedQuotedSheetToken',
      });
    }
    expect(sameBytes(before, await doc.export())).toBe(true);
    const list = await doc.execute({ functionId: 'xlsx.sheet.list', request: {} });
    expect(list.ok).toBe(true);
    if (list.ok) expect((list.value as any).sheets.map((entry: any) => entry.sheet)).toContain('매출 요약');
  });

  it('3D 범위 참조가 바뀌는 시트를 포함하면 ambiguous3DRange로 거부한다', async () => {
    const pkg = OoxmlPackage.open(DEMO, { validate: false });
    const sheet2 = pkg.xml('xl/worksheets/sheet2.xml');
    pkg.setXml(
      'xl/worksheets/sheet2.xml',
      sheet2.replace('</sheetData>', '<row r="31"><c r="A31"><f>SUM(일정:체크리스트!A1)</f></c></row></sheetData>'),
    );
    const bytes = pkg.save();
    const doc = XlsxDocument.open(bytes);
    const before = await doc.export();
    const result = await doc.execute({ functionId: 'xlsx.sheet.rename', request: { sheet: '일정', name: 'Schedule' } });
    expect(result.ok).toBe(false);
    if (!result.ok) {
      expect(result.error.code).toBe('UNSUPPORTED_FEATURE');
      expect(result.error.details).toMatchObject({ reason: 'ambiguous3DRange' });
    }
    expect(sameBytes(before, await doc.export())).toBe(true);
    void strToU8;
  });
});
