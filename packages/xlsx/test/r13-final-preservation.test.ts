/**
 * R1.3 FINAL 핀셋 — XLSX 행·열 이동 원본 무결성(P1) + 일반적 복합 시트 최소 의미 보존.
 *
 *  - 이동 셀의 원본 `s`(xf)·비모델 서식(wrapText·세로 정렬·회전·축소·gradientFill·면별 테두리·
 *    theme/tint 글꼴색·대각선·보호), 행 속성(ht·customHeight·hidden·outlineLevel·s), 셀 속성
 *    (cm·vm), 열 속성(style·outlineLevel)을 새 주소로 보존한다. 비대상 파트는 바이트 동일.
 *  - CF·DV·ignoredErrors·sortState·hyperlinks·autoFilter·definedNames·drawing 앵커·table을
 *    결정적으로 다시 쓰고, 삭제 구간 침범/미지원 구조는 문서 무변경으로 명시 거절한다.
 *  - 수식·병합·정의된 이름·Undo/Redo·실제 save→reopen 비교.
 */
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { createWorkbook, writeXlsxBrowser } from '@pkpilot0026/xlsx';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';
import { unzipMap } from '@pkpilot0026/opc';

import { readZip, textEntry, writeZip } from '../src/browser/zip.js';

const text = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);
const sha256 = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');
const fixture = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../fixtures/xlsx/${name}`, import.meta.url))));

const FONT1 = '<font><b/><sz val="12"/><color theme="4" tint="-0.249977111117893"/><name val="Arial"/><family val="2"/></font>';
const BORDER1 =
  '<border diagonalUp="1">' +
  '<left style="thin"><color rgb="FF112233"/></left>' +
  '<right style="thin"><color rgb="FF445566"/></right>' +
  '<top style="thin"><color rgb="FF778899"/></top>' +
  '<bottom style="thin"><color rgb="FFAABBCC"/></bottom>' +
  '<diagonal style="dashed"><color rgb="FF00FF00"/></diagonal>' +
  '</border>';
const ALIGNMENT1 = '<alignment horizontal="center" vertical="center" wrapText="1" shrinkToFit="1" textRotation="45"/>';
const PROTECTION1 = '<protection locked="1" hidden="1"/>';
const XF1 =
  '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1" quotePrefix="1">' +
  ALIGNMENT1 +
  PROTECTION1 +
  '</xf>';
const XF2_GRADIENT = '<xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFill="1"/>';
const XF3_NEIGHBOR = '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0"/>';
const XF0 = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>';
const GRADIENT_FILL =
  '<fill><gradientFill degree="90"><stop position="0"><color rgb="FFFF0000"/></stop><stop position="1"><color rgb="FF0000FF"/></stop></gradientFill></fill>';

const STYLES_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<numFmts count="1"><numFmt numFmtId="164" formatCode="₩#,##0"/></numFmts>' +
  '<fonts count="3">' +
  '<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>' +
  FONT1 +
  '<font><sz val="11"/><name val="Calibri"/></font>' +
  '</fonts>' +
  '<fills count="4">' +
  '<fill><patternFill patternType="none"/></fill>' +
  '<fill><patternFill patternType="gray125"/></fill>' +
  '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>' +
  GRADIENT_FILL +
  '</fills>' +
  '<borders count="2">' +
  '<border><left/><right/><top/><bottom/><diagonal/></border>' +
  BORDER1 +
  '</borders>' +
  '<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  `<cellXfs count="4">${XF0}${XF1}${XF2_GRADIENT}${XF3_NEIGHBOR}</cellXfs>` +
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
  '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/></styleSheet>';

const SHEET_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:B3"/>' +
  '<sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>' +
  '<sheetFormatPr defaultRowHeight="15"/>' +
  '<cols><col min="1" max="1" width="18" customWidth="1" style="1" outlineLevel="2"/><col min="2" max="2" width="10" customWidth="1"/></cols>' +
  '<sheetData>' +
  '<row r="1" ht="20" customHeight="1" s="1" customFormat="1" outlineLevel="1"><c r="A1" s="1" cm="1" vm="2" t="inlineStr"><is><t>composite</t></is></c><c r="B1" s="3" t="inlineStr"><is><t>neighbor</t></is></c></row>' +
  '<row r="2" ht="30" customHeight="1" hidden="1" outlineLevel="2"><c r="A2" s="2" t="inlineStr"><is><t>gradient</t></is></c><c r="B2" s="3" t="inlineStr"><is><t>neighbor2</t></is></c></row>' +
  '<row r="3"><c r="A3" s="1" t="inlineStr"><is><t>other composite</t></is></c><c r="B3" s="0" t="inlineStr"><is><t>plain</t></is></c></row>' +
  '</sheetData>' +
  '<mergeCells count="1"><mergeCell ref="A3:B3"/></mergeCells>' +
  '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>';

/** 합성 OOXML — 복합 서식 시트 + 참조 시트 + 정의된 이름. */
function compositeWorkbookBytes(options: { sheetXml?: string; sheet2Xml?: string } = {}): Uint8Array {
  const seed = writeXlsxBrowser(
    createWorkbook({
      sheets: [
        { name: 'S', rows: [[{ value: 'seed' }]] },
        { name: 'Calc', rows: [[{ value: { formula: 'S!A1&B1' } }]] },
      ],
    }),
  );
  const archive = readZip(seed);
  const entries = archive.entries.map((entry) => {
    if (entry.name === 'xl/styles.xml') return textEntry(entry.name, STYLES_XML);
    if (entry.name === 'xl/worksheets/sheet1.xml') return textEntry(entry.name, options.sheetXml ?? SHEET_XML);
    if (entry.name === 'xl/worksheets/sheet2.xml' && options.sheet2Xml !== undefined) return textEntry(entry.name, options.sheet2Xml);
    if (entry.name === 'xl/workbook.xml') {
      const xml = text(entry.data).replace(
        '<calcPr',
        '<definedNames><definedName name="Total">S!$A$1:$B$3</definedName></definedNames><calcPr',
      );
      return textEntry(entry.name, xml);
    }
    return { name: entry.name, data: entry.data };
  });
  return writeZip(entries, { level: 6, mtime: new Date('2026-01-01T00:00:00.000Z') });
}

const EXPECTED_COMPOSITE_MODEL = {
  bold: true,
  fontSizePt: 12,
  fontFamily: 'Arial',
  fill: '#FFF2CC',
  align: 'center',
  border: { top: 'thin', right: 'thin', bottom: 'thin', left: 'thin', color: '#112233' },
};

function part(bytes: Uint8Array, name: string): string {
  return text(unzipMap(bytes).get(name)!);
}

describe('R1.3 FINAL P1 — 행·열 이동 원본 무결성 보존(save→reopen)', () => {
  it('행 삽입: 이동 셀의 원본 xf·비모델 서식·행 속성·cellAttributes·열 속성이 새 주소로 보존되고 비대상 파트는 바이트 동일', async () => {
    const input = compositeWorkbookBytes();
    const beforeParts = unzipMap(input);
    const doc = XlsxDocument.open(input, { documentId: 'r13f-rows-insert' });
    const inserted = await doc.execute<{ kind: string; op: string; at: number; count: number; formulaCells: number }>({
      functionId: 'xlsx.rows.insert',
      request: { sheet: 'S', at: 1, count: 1 },
    });
    expect(inserted.ok, inserted.ok ? '' : JSON.stringify(inserted.error)).toBe(true);
    if (!inserted.ok) return;
    expect(inserted.value).toMatchObject({ kind: 'rows', op: 'insert', at: 1, count: 1 });
    // 다른 시트의 수식 S!A1&B1 → S!A2&B2
    expect(inserted.value.formulaCells).toBeGreaterThanOrEqual(1);

    const exported = await doc.export();
    const afterParts = unzipMap(exported);
    // 영향 없는 파트(styles·theme·Calc 시트) 바이트 보존. 단 Calc는 수식 참조가 바뀌어 다시 쓰인다.
    expect(sha256(afterParts.get('xl/styles.xml')!)).toBe(sha256(beforeParts.get('xl/styles.xml')!));

    const sheet = part(exported, 'xl/worksheets/sheet1.xml');
    // 원본 1행(복합 서식·행 속성·cm/vm) → 2행으로 이동.
    expect(sheet).toContain(
      '<row r="2" ht="20" customHeight="1" s="1" customFormat="1" outlineLevel="1"><c r="A2" s="1" cm="1" vm="2" t="inlineStr"><is><t>composite</t></is></c><c r="B2" s="3" t="inlineStr"><is><t>neighbor</t></is></c></row>',
    );
    // 원본 2행(gradient 셀 s=2, ht/hidden/outline) → 3행.
    expect(sheet).toContain('<row r="3" ht="30" customHeight="1" hidden="1" outlineLevel="2"><c r="A3" s="2" t="inlineStr">');
    expect(sheet).toContain('<c r="A4" s="1" t="inlineStr"><is><t>other composite</t></is></c>');
    // 병합 A3:B3 → A4:B4.
    expect(sheet).toContain('<mergeCell ref="A4:B4"/>');
    // 새 1행은 빈 행(삽입된 행) — 서식 없는 빈 셀을 만들지 않는다.
    expect(sheet).not.toContain('<row r="1"');
    // style 원문과 gradientFill 정의는 원본 그대로.
    const styles = part(exported, 'xl/styles.xml');
    expect(styles).toContain(ALIGNMENT1);
    expect(styles).toContain(PROTECTION1);
    expect(styles).toContain(GRADIENT_FILL);
    expect(styles).toContain(BORDER1);
    // Calc 수식 이동, 정의된 이름 이동.
    expect(part(exported, 'xl/worksheets/sheet2.xml')).toContain('S!A2&amp;B1');
    expect(part(exported, 'xl/workbook.xml')).toContain('S!$A$2:$B$4');

    const reopened = XlsxDocument.open(exported, { documentId: 'r13f-rows-insert-reopen' });
    expect(reopened.validate().ok).toBe(true);
    const model = reopened.model().sheets[0]!;
    // 비모델 서식(wrapText 등)은 model에 없지만 원본 xf를 그대로 참조하므로 모델 표시도 보존된다.
    expect(model.rows[1]?.[0]?.style).toEqual(EXPECTED_COMPOSITE_MODEL);
    expect(model.rows[2]?.[0]?.value).toBe('gradient');
    expect(model.rows[1]?.[1]?.style).toBeUndefined();
    expect(model.rows[3]?.[0]?.style).toEqual(EXPECTED_COMPOSITE_MODEL);
    expect(reopened.model().sheets[1]?.rows[0]?.[0]?.value).toEqual({ formula: 'S!A2&B1' });

    // Undo → 원본 바이트, Redo → 삽입 후 바이트.
    const undo = await doc.execute<{ ok: boolean }>({ functionId: 'xlsx.history.undo', request: {} });
    expect(undo.ok && undo.value.ok).toBe(true);
    expect(sha256(await doc.export())).toBe(sha256(input));
    const redo = await doc.execute<{ ok: boolean }>({ functionId: 'xlsx.history.redo', request: {} });
    expect(redo.ok && redo.value.ok).toBe(true);
    expect(sha256(await doc.export())).toBe(sha256(exported));
  });

  it('행 삭제: 삭제 구간의 셀·행 속성이 사라지고 뒤 행이 원본 xf·속성을 들고 당겨진다', async () => {
    const input = compositeWorkbookBytes();
    // 3행(복합 서식)에 행 속성을 넣어 삭제 뒤 이동을 확인한다.
    const withAttrs = input; // 원본 SHEET_XML 3행은 속성 없음 — 2행 삭제로 확인
    const doc = XlsxDocument.open(withAttrs, { documentId: 'r13f-rows-delete' });
    const deleted = await doc.execute<{ removedCells: number; changedParts: string[] }>({
      functionId: 'xlsx.rows.delete',
      request: { sheet: 'S', at: 2, count: 1 },
    });
    expect(deleted.ok, deleted.ok ? '' : JSON.stringify(deleted.error)).toBe(true);
    if (!deleted.ok) return;
    expect(deleted.value.removedCells).toBeGreaterThanOrEqual(2);
    const exported = await doc.export();
    const sheet = part(exported, 'xl/worksheets/sheet1.xml');
    // 1행 복합 서식은 그대로(행 속성 포함).
    expect(sheet).toContain(
      '<row r="1" ht="20" customHeight="1" s="1" customFormat="1" outlineLevel="1"><c r="A1" s="1" cm="1" vm="2" t="inlineStr">',
    );
    // 원본 3행(복합 서식)이 2행으로: A2 s="1".
    expect(sheet).toContain('<c r="A2" s="1" t="inlineStr"><is><t>other composite</t></is></c>');
    // 삭제된 gradient 셀(원본 A2 s=2)은 사라지고 원본 2행 속성(ht=30 등)도 따라간다.
    expect(sheet).not.toContain('r="A2" s="2"');
    expect(sheet).not.toContain('ht="30"');
    expect(sheet).not.toContain('hidden="1"');
    // 병합 A3:B3 → A2:B2.
    expect(sheet).toContain('<mergeCell ref="A2:B2"/>');
    expect(part(exported, 'xl/workbook.xml')).toContain('S!$A$1:$B$2');

    const reopened = XlsxDocument.open(exported, { documentId: 'r13f-rows-delete-reopen' });
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.model().sheets[0]?.rows[1]?.[0]?.style).toEqual(EXPECTED_COMPOSITE_MODEL);
    expect(reopened.model().sheets[1]?.rows[0]?.[0]?.value).toEqual({ formula: 'S!A1&B1' });
  });

  it('열 삽입: 셀의 원본 s·cm/vm과 cols의 비모델 속성(style·outlineLevel)이 새 열로 이동한다', async () => {
    const input = compositeWorkbookBytes();
    const doc = XlsxDocument.open(input, { documentId: 'r13f-cols-insert' });
    // 병합 A3:B3은 열 1 삽입으로 B3:C3로 이동한다.
    const inserted = await doc.execute({ functionId: 'xlsx.cols.insert', request: { sheet: 'S', at: 1, count: 1 } });
    expect(inserted.ok, inserted.ok ? '' : JSON.stringify(inserted.error)).toBe(true);
    const exported = await doc.export();
    const sheet = part(exported, 'xl/worksheets/sheet1.xml');
    // A1 셀(복합·cm/vm·s=1) → B1. 행 속성은 그대로 1행.
    expect(sheet).toContain(
      '<row r="1" ht="20" customHeight="1" s="1" customFormat="1" outlineLevel="1"><c r="B1" s="1" cm="1" vm="2" t="inlineStr"><is><t>composite</t></is></c><c r="C1" s="3" t="inlineStr"><is><t>neighbor</t></is></c></row>',
    );
    expect(sheet).toContain('<c r="B2" s="2" t="inlineStr">');
    // cols: 원본 1열 속성(width 18·style 1·outlineLevel 2)이 2열로 이동.
    expect(sheet).toContain('<col min="2" max="2" width="18" customWidth="1" style="1" outlineLevel="2"/>');
    // 병합 B3:C3.
    expect(sheet).toContain('<mergeCell ref="B3:C3"/>');
    expect(part(exported, 'xl/styles.xml')).toBe(STYLES_XML);

    const reopened = XlsxDocument.open(exported, { documentId: 'r13f-cols-insert-reopen' });
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.model().sheets[0]?.rows[0]?.[1]?.style).toEqual(EXPECTED_COMPOSITE_MODEL);
  });

  it('열 삭제: 삭제 열 셀이 사라지고 오른쪽 열이 원본 s·속성을 유지한 채 당겨진다', async () => {
    const input = compositeWorkbookBytes();
    const doc = XlsxDocument.open(input, { documentId: 'r13f-cols-delete' });
    const deleted = await doc.execute({ functionId: 'xlsx.cols.delete', request: { sheet: 'S', at: 1, count: 1 } });
    expect(deleted.ok, deleted.ok ? '' : JSON.stringify(deleted.error)).toBe(true);
    const exported = await doc.export();
    const sheet = part(exported, 'xl/worksheets/sheet1.xml');
    // 원본 B열(neighbor, s=3)이 A열로.
    expect(sheet).toContain('<c r="A1" s="3" t="inlineStr"><is><t>neighbor</t></is></c>');
    expect(sheet).toContain('<c r="A2" s="3" t="inlineStr"><is><t>neighbor2</t></is></c>');
    // 원본 1열(col style 1/outlineLevel)은 삭제됐고 2열(width 10)이 1열로.
    expect(sheet).not.toContain('style="1" outlineLevel="2"');
    expect(sheet).toContain('<col min="1" max="1" width="10" customWidth="1"/>');
    // 병합 A3:B3에서 A열이 삭제 구간 → 남는 B열만 A3.
    expect(sheet).toContain('<mergeCell ref="A3"/>');
    const reopened = XlsxDocument.open(exported, { documentId: 'r13f-cols-delete-reopen' });
    expect(reopened.validate().ok).toBe(true);
  });

  it('이미 스타일 패치된 셀을 행 삽입으로 옮겨도 패치 결과와 비대상 원본 서식이 보존된다', async () => {
    const doc = XlsxDocument.open(compositeWorkbookBytes(), { documentId: 'r13f-patched-move' });
    const styled = await doc.execute({
      functionId: 'xlsx.range.style',
      request: { sheet: 'S', range: 'A1', style: { fontFamily: 'Georgia' } },
    });
    expect(styled.ok).toBe(true);
    const inserted = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: 'S', at: 1, count: 1 } });
    expect(inserted.ok).toBe(true);
    const exported = await doc.export();
    const reopened = XlsxDocument.open(exported, { documentId: 'r13f-patched-move-reopen' });
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.model().sheets[0]?.rows[1]?.[0]?.style).toEqual({ ...EXPECTED_COMPOSITE_MODEL, fontFamily: 'Georgia' });
    // 패치된 글꼴명 Georgia가 이동한 A2에 남고 비대상 정렬·보호도 유지된다.
    const xml = part(exported, 'xl/styles.xml');
    expect(xml).toContain('<name val="Georgia"/><family val="2"/></font>');
    expect(xml).toContain(ALIGNMENT1);
    expect(xml).toContain(PROTECTION1);
  });
});

/* ── 일반적 복합 시트 ─────────────────────────────────────────────── */

const COMPLEX_SHEET_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<dimension ref="A1:C10"/><sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>' +
  '<sheetFormatPr defaultRowHeight="15"/>' +
  '<sheetData>' +
  '<row r="1"><c r="A1" t="inlineStr"><is><t>h1</t></is></c><c r="B1" t="inlineStr"><is><t>h2</t></is></c><c r="C1" t="inlineStr"><is><t>h3</t></is></c></row>' +
  '<row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>10</v></c><c r="C2" t="inlineStr"><is><t>a</t></is></c></row>' +
  '<row r="3"><c r="A3"><v>2</v></c><c r="B3"><v>20</v></c><c r="C3" t="inlineStr"><is><t>b</t></is></c></row>' +
  '<row r="4"><c r="A4"><v>3</v></c><c r="B4"><v>30</v></c><c r="C4" t="inlineStr"><is><t>c</t></is></c></row>' +
  '<row r="10"><c r="A10"><v>9</v></c></row>' +
  '</sheetData>' +
  '<autoFilter ref="A1:C4"/>' +
  '<sortState ref="A1:C4"><sortCondition ref="B2:B4" descending="1"/></sortState>' +
  '<conditionalFormatting sqref="A2:A10 B2:B4"><cfRule type="expression" priority="1" dxfId="0"><formula>$A2&gt;1</formula></cfRule></conditionalFormatting>' +
  '<dataValidations count="1"><dataValidation type="list" sqref="C2:C4"><formula1>"a,b,c"</formula1></dataValidation></dataValidations>' +
  '<hyperlinks><hyperlink ref="A4" location="S!A10" display="jump"/></hyperlinks>' +
  '<ignoredErrors><ignoredError sqref="A2:A10" numberStoredAsText="1"/></ignoredErrors>' +
  '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>';

describe('R1.3 FINAL 복합 시트 — 최소 의미 보존과 명시 거절', () => {
  it('행 삽입: CF·DV·ignoredErrors·sortState·hyperlinks·autoFilter·정의된 이름이 함께 이동한다', async () => {
    const input = compositeWorkbookBytes({ sheetXml: COMPLEX_SHEET_XML });
    const doc = XlsxDocument.open(input, { documentId: 'r13f-complex-insert' });
    const inserted = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: 'S', at: 2, count: 1 } });
    expect(inserted.ok, inserted.ok ? '' : JSON.stringify(inserted.error)).toBe(true);
    const exported = await doc.export();
    const sheet = part(exported, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<autoFilter ref="A1:C5"/>');
    expect(sheet).toContain('<sortState ref="A1:C5"><sortCondition ref="B3:B5" descending="1"/></sortState>');
    expect(sheet).toContain('<conditionalFormatting sqref="A3:A11 B3:B5">');
    expect(sheet).toContain('<formula>$A3&gt;1</formula>');
    expect(sheet).toContain('<dataValidation type="list" sqref="C3:C5"><formula1>"a,b,c"</formula1></dataValidation>');
    expect(sheet).toContain('<hyperlink ref="A5" location="S!A11" display="jump"/>');
    expect(sheet).toContain('<ignoredError sqref="A3:A11" numberStoredAsText="1"/>');
    expect(part(exported, 'xl/workbook.xml')).toContain('S!$A$1:$B$4');

    const reopened = XlsxDocument.open(exported, { documentId: 'r13f-complex-insert-reopen' });
    expect(reopened.validate().ok).toBe(true);
  });

  it('행 삭제: 삭제 구간 안의 sqref 항목은 빠지고 남는 참조만 당겨진다', async () => {
    const input = compositeWorkbookBytes({ sheetXml: COMPLEX_SHEET_XML });
    const doc = XlsxDocument.open(input, { documentId: 'r13f-complex-delete' });
    // 2행 삭제 → A2:A10(B2:B4도)에서 첫 행이 사라져 A2:A9, B2:B4.
    const deleted = await doc.execute({ functionId: 'xlsx.rows.delete', request: { sheet: 'S', at: 2, count: 1 } });
    expect(deleted.ok, deleted.ok ? '' : JSON.stringify(deleted.error)).toBe(true);
    const exported = await doc.export();
    const sheet = part(exported, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<autoFilter ref="A1:C3"/>');
    expect(sheet).toContain('<sortState ref="A1:C3"><sortCondition ref="B2:B3" descending="1"/></sortState>');
    expect(sheet).toContain('<conditionalFormatting sqref="A2:A9 B2:B3">');
    expect(sheet).toContain('<formula>#REF!&gt;1</formula>');
    expect(sheet).toContain('<dataValidation type="list" sqref="C2:C3">');
    expect(sheet).toContain('<hyperlink ref="A3" location="S!A9" display="jump"/>');
    expect(sheet).toContain('<ignoredError sqref="A2:A9" numberStoredAsText="1"/>');
    const reopened = XlsxDocument.open(exported, { documentId: 'r13f-complex-delete-reopen' });
    expect(reopened.validate().ok).toBe(true);
  });

  it('자동 필터 헤더 행 삭제는 UNSUPPORTED_FEATURE(delete-overlap)로 거절하고 문서를 바꾸지 않는다', async () => {
    const input = compositeWorkbookBytes({ sheetXml: COMPLEX_SHEET_XML });
    const doc = XlsxDocument.open(input, { documentId: 'r13f-autofilter-header' });
    const revisionBefore = doc.revision.revision;
    const attempt = await doc.execute({ functionId: 'xlsx.rows.delete', request: { sheet: 'S', at: 1, count: 1 } });
    expect(attempt.ok).toBe(false);
    if (!attempt.ok) {
      expect(attempt.error.code).toBe('UNSUPPORTED_FEATURE');
      expect(attempt.error.details).toMatchObject({ reason: 'delete-overlap', feature: 'autoFilter' });
    }
    expect(doc.revision.revision).toBe(revisionBefore);
    expect(sha256(await doc.export())).toBe(sha256(input));
  });

  it('하이퍼링크가 삭제 구간에 걸치면 UNSUPPORTED_FEATURE(delete-overlap)로 거절하고 문서를 바꾸지 않는다', async () => {
    const input = compositeWorkbookBytes({ sheetXml: COMPLEX_SHEET_XML });
    const doc = XlsxDocument.open(input, { documentId: 'r13f-hyperlink-delete' });
    const revisionBefore = doc.revision.revision;
    const attempt = await doc.execute({ functionId: 'xlsx.rows.delete', request: { sheet: 'S', at: 4, count: 1 } });
    expect(attempt.ok).toBe(false);
    if (!attempt.ok) {
      expect(attempt.error.code).toBe('UNSUPPORTED_FEATURE');
      expect(attempt.error.details).toMatchObject({ reason: 'delete-overlap', feature: 'hyperlinks' });
    }
    expect(doc.revision.revision).toBe(revisionBefore);
    expect(sha256(await doc.export())).toBe(sha256(input));
  });

  it('시트명 substring 과잉 거절 제거 — 무관한 다른 시트의 DV·문자열이 대상 시트명을 품어도 성공한다', async () => {
    const base = writeXlsxBrowser(
      createWorkbook({
        sheets: [
          { name: 'Data', rows: [[{ value: 'Data head' }], [{ value: 1 }], [{ value: 2 }]] },
          { name: 'Other', rows: [[{ value: 'Data' }]] },
        ],
      }),
    );
    const archive = readZip(base);
    const entries = archive.entries.map((entry) => {
      if (entry.name === 'xl/worksheets/sheet2.xml') {
        const xml =
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
          '<row r="1"><c r="A1" t="inlineStr"><is><t>Data</t></is></c></row>' +
          '</sheetData>' +
          '<dataValidations count="1"><dataValidation type="list" sqref="A1"><formula1>"Data,Other"</formula1></dataValidation></dataValidations>' +
          '<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>Database!A1&gt;0</formula></cfRule></conditionalFormatting>' +
          '</worksheet>';
        return textEntry(entry.name, xml);
      }
      return { name: entry.name, data: entry.data };
    });
    const input = writeZip(entries, { level: 6, mtime: new Date('2026-01-01T00:00:00.000Z') });
    const doc = XlsxDocument.open(input, { documentId: 'r13f-no-false-positive' });
    const inserted = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: 'Data', at: 2, count: 1 } });
    expect(inserted.ok, inserted.ok ? '' : JSON.stringify(inserted.error)).toBe(true);
    const exported = await doc.export();
    // 다른 시트 파트는 통째로 바이트 동일(참조 없음).
    expect(sha256(unzipMap(exported).get('xl/worksheets/sheet2.xml')!)).toBe(sha256(unzipMap(input).get('xl/worksheets/sheet2.xml')!));
  });

  it('다른 시트의 보존 블록이 대상 시트를 실제로 참조하면 UNSUPPORTED_FEATURE(cross-sheet)로 거절한다', async () => {
    const base = writeXlsxBrowser(
      createWorkbook({
        sheets: [
          { name: 'Data', rows: [[{ value: 'h' }], [{ value: 1 }]] },
          { name: 'Other', rows: [[{ value: 'x' }]] },
        ],
      }),
    );
    const archive = readZip(base);
    const entries = archive.entries.map((entry) => {
      if (entry.name === 'xl/worksheets/sheet2.xml') {
        const xml =
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
          '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
          '<row r="1"><c r="A1" t="inlineStr"><is><t>x</t></is></c></row>' +
          '</sheetData>' +
          '<dataValidations count="1"><dataValidation type="list" sqref="A1"><formula1>Data!$A$1:$A$2</formula1></dataValidation></dataValidations>' +
          '</worksheet>';
        return textEntry(entry.name, xml);
      }
      return { name: entry.name, data: entry.data };
    });
    const input = writeZip(entries, { level: 6, mtime: new Date('2026-01-01T00:00:00.000Z') });
    const doc = XlsxDocument.open(input, { documentId: 'r13f-cross-real' });
    const revisionBefore = doc.revision.revision;
    const attempt = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: 'Data', at: 2, count: 1 } });
    expect(attempt.ok).toBe(false);
    if (!attempt.ok) {
      expect(attempt.error.code).toBe('UNSUPPORTED_FEATURE');
      expect(attempt.error.details).toMatchObject({ reason: 'unsupported-cross-sheet-reference', feature: 'cross-sheet-preserved-block' });
    }
    expect(doc.revision.revision).toBe(revisionBefore);
  });

  it('미지원 블록(legacyDrawing 등)은 기존처럼 전체 무변경으로 거절한다(실제 파일 15-mixed-complex)', async () => {
    const input = fixture('golden/15-mixed-complex.xlsx');
    const doc = XlsxDocument.open(input, { documentId: 'r13f-mixed' });
    const revisionBefore = doc.revision.revision;
    const attempt = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: '종합', at: 2, count: 1 } });
    expect(attempt.ok).toBe(false);
    if (!attempt.ok) {
      expect(attempt.error.code).toBe('UNSUPPORTED_FEATURE');
      expect(attempt.error.details).toMatchObject({ reason: 'unsupported-sheet-feature', feature: 'drawing' });
    }
    expect(doc.revision.revision).toBe(revisionBefore);
    expect(sha256(await doc.export())).toBe(sha256(input));
  });
});

describe('R1.3 FINAL 실제 파일 사례 — 골든 픽스처(save→reopen)', () => {
  it('05-conditional: CF·DV·autoFilter·definedName이 함께 이동하고 재개방에서 유효하다', async () => {
    const input = fixture('golden/05-conditional.xlsx');
    const doc = XlsxDocument.open(input, { documentId: 'r13f-05' });
    const inserted = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: '조건부', at: 2, count: 1 } });
    expect(inserted.ok, inserted.ok ? '' : JSON.stringify(inserted.error)).toBe(true);
    const exported = await doc.export();
    const sheet = part(exported, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<autoFilter ref="A1:B8"/>');
    expect(sheet).toContain('<conditionalFormatting sqref="A3:A8">');
    expect(sheet).toContain('<conditionalFormatting sqref="B3:B8">');
    expect(sheet).toContain('<formula>$A3=88</formula>');
    expect(sheet).toContain('<dataValidation sqref="B3:B8"');
    expect(part(exported, 'xl/workbook.xml')).toContain("'조건부'!$A$1:$B$8");
    const reopened = XlsxDocument.open(exported, { documentId: 'r13f-05-reopen' });
    expect(reopened.validate().ok).toBe(true);
    // Undo/Redo가 시트·정의된 이름 파트를 바이트 단위로 왕복한다.
    const undo = await doc.execute<{ ok: boolean }>({ functionId: 'xlsx.history.undo', request: {} });
    expect(undo.ok && undo.value.ok).toBe(true);
    expect(sha256(await doc.export())).toBe(sha256(input));
    const redo = await doc.execute<{ ok: boolean }>({ functionId: 'xlsx.history.redo', request: {} });
    expect(redo.ok && redo.value.ok).toBe(true);
    expect(sha256(await doc.export())).toBe(sha256(exported));
    // 헤더 행(1행) 삭제는 autoFilter 헤더 보호로 거절.
    const reject = await doc.execute({ functionId: 'xlsx.rows.delete', request: { sheet: '조건부', at: 1, count: 1 } });
    expect(reject.ok).toBe(false);
    if (!reject.ok) expect(reject.error.details).toMatchObject({ reason: 'delete-overlap', feature: 'autoFilter' });
  });

  it('06-table: 표 ref·autoFilter가 행 삽입과 데이터 행 삭제를 따라가고 헤더/합계 행 삭제·열 이동은 거절한다', async () => {
    const input = fixture('golden/06-table.xlsx');
    const beforeParts = unzipMap(input);
    const doc = XlsxDocument.open(input, { documentId: 'r13f-06' });
    const inserted = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: '표', at: 2, count: 1 } });
    expect(inserted.ok, inserted.ok ? '' : JSON.stringify(inserted.error)).toBe(true);
    const exported = await doc.export();
    const table = part(exported, 'xl/tables/table1.xml');
    expect(table).toContain('ref="A1:D7"');
    expect(table).toContain('<autoFilter ref="A1:D7"/>');
    // 비대상 파트(styles·theme) 바이트 보존.
    const afterParts = unzipMap(exported);
    expect(sha256(afterParts.get('xl/styles.xml')!)).toBe(sha256(beforeParts.get('xl/styles.xml')!));
    const reopened = XlsxDocument.open(exported, { documentId: 'r13f-06-reopen' });
    expect(reopened.validate().ok).toBe(true);

    // 데이터 행(3행) 삭제는 허용되고 표·자동 필터 범위가 함께 줄어든다(합계 행은 6행으로).
    const dataDelete = await doc.execute({ functionId: 'xlsx.rows.delete', request: { sheet: '표', at: 3, count: 1 } });
    expect(dataDelete.ok, dataDelete.ok ? '' : JSON.stringify(dataDelete.error)).toBe(true);
    const afterDataDelete = await doc.export();
    expect(part(afterDataDelete, 'xl/tables/table1.xml')).toContain('ref="A1:D6"');
    expect(part(afterDataDelete, 'xl/tables/table1.xml')).toContain('<autoFilter ref="A1:D6"/>');
    expect(XlsxDocument.open(afterDataDelete, { documentId: 'r13f-06-reopen2' }).validate().ok).toBe(true);

    // 헤더 행(1행) 삭제 → 거절(무변경).
    const revisionBefore = doc.revision.revision;
    const headerDelete = await doc.execute({ functionId: 'xlsx.rows.delete', request: { sheet: '표', at: 1, count: 1 } });
    expect(headerDelete.ok).toBe(false);
    if (!headerDelete.ok) expect(headerDelete.error.details).toMatchObject({ reason: 'delete-overlap', feature: 'tableParts' });
    expect(doc.revision.revision).toBe(revisionBefore);
    // 합계 행(데이터 행 삭제 후 6행) 삭제 → 거절.
    const totalsDelete = await doc.execute({ functionId: 'xlsx.rows.delete', request: { sheet: '표', at: 6, count: 1 } });
    expect(totalsDelete.ok).toBe(false);
    if (!totalsDelete.ok) expect(totalsDelete.error.details).toMatchObject({ reason: 'delete-overlap', feature: 'tableParts' });
    // 열 이동은 표 열 구조를 안전하게 다시 쓸 수 없어 거절.
    const colInsert = await doc.execute({ functionId: 'xlsx.cols.insert', request: { sheet: '표', at: 2, count: 1 } });
    expect(colInsert.ok).toBe(false);
    if (!colInsert.ok) expect(colInsert.error.details).toMatchObject({ reason: 'unsupported-table-column-shift', feature: 'tableParts' });
  });

  it('09-images: 그림 앵커가 행·열 삽입을 따라 이동하고 미디어 바이트는 그대로이며 삭제 구간 침범은 거절한다', async () => {
    const input = fixture('golden/09-images.xlsx');
    const beforeParts = unzipMap(input);
    const doc = XlsxDocument.open(input, { documentId: 'r13f-09' });
    const inserted = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: '그림', at: 2, count: 1 } });
    expect(inserted.ok, inserted.ok ? '' : JSON.stringify(inserted.error)).toBe(true);
    const exported = await doc.export();
    const afterParts = unzipMap(exported);
    const drawing = part(exported, 'xl/drawings/drawing1.xml');
    // 원본 앵커 from row 2 → 3.
    expect(drawing).toContain('<from><col>0</col><colOff>0</colOff><row>3</row><rowOff>0</rowOff></from>');
    expect(drawing).toContain('<from><col>2</col><colOff>0</colOff><row>3</row><rowOff>0</rowOff></from>');
    // 미디어·관계·비대상 파트 바이트 동일.
    for (const name of ['xl/media/image1.png', 'xl/media/image2.png', 'xl/media/image3.png', 'xl/drawings/_rels/drawing1.xml.rels', 'xl/styles.xml']) {
      expect(sha256(afterParts.get(name)!)).toBe(sha256(beforeParts.get(name)!));
    }
    const reopened = XlsxDocument.open(exported, { documentId: 'r13f-09-reopen' });
    expect(reopened.validate().ok).toBe(true);

    // 앵커가 걸친 행(3행, 0-기반 2행=원본 from row 2) 삭제 → 거절.
    const revisionBefore = doc.revision.revision;
    const del = await doc.execute({ functionId: 'xlsx.rows.delete', request: { sheet: '그림', at: 4, count: 1 } });
    expect(del.ok).toBe(false);
    if (!del.ok) expect(del.error.details).toMatchObject({ reason: 'delete-overlap', feature: 'drawing' });
    expect(doc.revision.revision).toBe(revisionBefore);

    // 열 삽입도 앵커 col을 옮긴다.
    const doc2 = XlsxDocument.open(input, { documentId: 'r13f-09-cols' });
    const cols = await doc2.execute({ functionId: 'xlsx.cols.insert', request: { sheet: '그림', at: 2, count: 1 } });
    expect(cols.ok, cols.ok ? '' : JSON.stringify(cols.error)).toBe(true);
    const drawing2 = part(await doc2.export(), 'xl/drawings/drawing1.xml');
    expect(drawing2).toContain('<from><col>3</col><colOff>0</colOff><row>2</row><rowOff>0</rowOff></from>');
  });

  it('twoCellAnchor·absoluteAnchor: twoCellAnchor from/to가 이동하고 absoluteAnchor는 그대로, 삭제 교차는 거절한다', async () => {
    const twoCellDrawing =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>' +
      '<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="100" cy="100"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="Picture 2"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/></xdr:absoluteAnchor>' +
      '</xdr:wsDr>';
    const base = fixture('golden/09-images.xlsx');
    const archive = readZip(base);
    const entries = archive.entries.map((entry) =>
      entry.name === 'xl/drawings/drawing1.xml' ? textEntry(entry.name, twoCellDrawing) : { name: entry.name, data: entry.data },
    );
    const input = writeZip(entries, { level: 6, mtime: new Date('2026-01-01T00:00:00.000Z') });
    const doc = XlsxDocument.open(input, { documentId: 'r13f-two-cell' });
    // 3행(0-기반 2행) 삽입: from row 1은 그대로, to row 4는 5로 늘어 앵커가 커진다.
    const inserted = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: '그림', at: 3, count: 1 } });
    expect(inserted.ok, inserted.ok ? '' : JSON.stringify(inserted.error)).toBe(true);
    const exported = await doc.export();
    const drawing = part(exported, 'xl/drawings/drawing1.xml');
    expect(drawing).toContain('<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>');
    expect(drawing).toContain('<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>');
    expect(drawing).toContain('<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="100" cy="100"/>');
    expect(XlsxDocument.open(exported, { documentId: 'r13f-two-cell-reopen' }).validate().ok).toBe(true);

    // 앵커가 걸친 2행 삭제 → 거절(무변경).
    const revisionBefore = doc.revision.revision;
    const del = await doc.execute({ functionId: 'xlsx.rows.delete', request: { sheet: '그림', at: 2, count: 1 } });
    expect(del.ok).toBe(false);
    if (!del.ok) expect(del.error.details).toMatchObject({ reason: 'delete-overlap', feature: 'drawing' });
    expect(doc.revision.revision).toBe(revisionBefore);
  });

  it('18-external-links: 하이퍼링크 ref가 이동하고 외부 링크 파트는 바이트 보존, 삭제 침범은 거절한다', async () => {
    const input = fixture('golden/18-external-links.xlsx');
    const beforeParts = unzipMap(input);
    const doc = XlsxDocument.open(input, { documentId: 'r13f-18' });
    const inserted = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: '외부', at: 2, count: 1 } });
    expect(inserted.ok, inserted.ok ? '' : JSON.stringify(inserted.error)).toBe(true);
    const exported = await doc.export();
    const sheet = part(exported, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('ref="A3" r:id="rId1"');
    expect(sheet).toContain('ref="A4" r:id="rId2"');
    const afterParts = unzipMap(exported);
    for (const name of ['xl/externalLinks/externalLink1.xml', 'xl/externalLinks/_rels/externalLink1.xml.rels', 'xl/worksheets/_rels/sheet1.xml.rels']) {
      expect(sha256(afterParts.get(name)!)).toBe(sha256(beforeParts.get(name)!));
    }
    const reopened = XlsxDocument.open(exported, { documentId: 'r13f-18-reopen' });
    expect(reopened.validate().ok).toBe(true);

    // 하이퍼링크가 있는 2행 삭제 → 거절.
    const revisionBefore = doc.revision.revision;
    const del = await doc.execute({ functionId: 'xlsx.rows.delete', request: { sheet: '외부', at: 3, count: 1 } });
    expect(del.ok).toBe(false);
    if (!del.ok) expect(del.error.details).toMatchObject({ reason: 'delete-overlap', feature: 'hyperlinks' });
    expect(doc.revision.revision).toBe(revisionBefore);
  });

  it('11-defined-names: 정의된 이름·인쇄 영역·필터 DB가 이동하고 재개방에서 유효하다', async () => {
    const input = fixture('golden/11-defined-names.xlsx');
    const doc = XlsxDocument.open(input, { documentId: 'r13f-11' });
    const inserted = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: '보고서', at: 2, count: 1 } });
    expect(inserted.ok, inserted.ok ? '' : JSON.stringify(inserted.error)).toBe(true);
    const exported = await doc.export();
    const wb = part(exported, 'xl/workbook.xml');
    expect(wb).toContain('<definedName name="총금액">보고서!$D$3:$D$14</definedName>');
    expect(wb).toContain('<definedName name="머리글">보고서!$A$1:$D$1</definedName>');
    expect(wb).toContain('<definedName name="현재범위" localSheetId="0">보고서!$A$1:$D$14</definedName>');
    expect(wb).toContain("<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">'보고서'!$1:$1</definedName>");
    expect(wb).toContain("<definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">'보고서'!$A$1:$D$14</definedName>");
    const reopened = XlsxDocument.open(exported, { documentId: 'r13f-11-reopen' });
    expect(reopened.validate().ok).toBe(true);
  });

  it('advanced-workbook의 복합 시트 3종은 각각 다른 이유로 무변경 거절된다(extLst·cross-sheet hyperlink·oleObjects)', async () => {
    const input = fixture('advanced-workbook.xlsx');
    const doc = XlsxDocument.open(input, { documentId: 'r13f-adv' });
    const revisionBefore = doc.revision.revision;
    const expectations: Array<[string, string, string]> = [
      ['조건부', 'unsupported-sheet-feature', 'extLst'],
      ['표', 'unsupported-cross-sheet-reference', 'cross-sheet-preserved-block'],
      ['개체', 'unsupported-sheet-feature', 'oleObjects'],
    ];
    for (const [sheet, reason, feature] of expectations) {
      const attempt = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet, at: 2, count: 1 } });
      expect(attempt.ok, sheet).toBe(false);
      if (!attempt.ok) {
        expect(attempt.error.code).toBe('UNSUPPORTED_FEATURE');
        expect(attempt.error.details).toMatchObject({ reason, feature });
      }
    }
    expect(doc.revision.revision).toBe(revisionBefore);
    expect(sha256(await doc.export())).toBe(sha256(input));
  });
});
