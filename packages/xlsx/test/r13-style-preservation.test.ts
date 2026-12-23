/**
 * R1.3 Gate 2 — `StylesPatcher` 비대상 원본 서식 보존 회귀 테스트.
 *
 * 기존 구현은 지원 외 서식(wrapText·세로 정렬·개별 테두리 색/대각선·xfId·theme/tint 글꼴 색·protection 등)이
 * 있는 셀에 서식을 패치하면 모델링된 값만 담은 새 xf(xfId=0)를 만들어 나머지 서식을 조용히 떨어뜨렸다.
 * 이 파일은 실제 OOXML 저장 → 재개방에서:
 *  - 대상 필드는 바뀌고,
 *  - 비대상 속성·자식 요소·미수정 셀(같은 원본 xf를 공유하는 다른 셀 포함)은 원문 그대로 남으며,
 *  - 안전하게 패치할 수 없는 구조(gradientFill에 fill 패치)는 UNSUPPORTED_FEATURE로 거절하고
 *    문서를 바이트 그대로 두는지 확인한다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { createWorkbook, writeXlsxBrowser } from '@pkpilot0026/xlsx';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';
import { unzipMap } from '@pkpilot0026/opc';

import { readZip, textEntry, writeZip } from '../src/browser/zip.js';
import { StylePatchUnsupportedError, StylesPatcher } from '../src/browser/styles-patch.js';
import type { CellStyle } from '../src/model.js';

const text = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);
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
  '<fill><gradientFill degree="90"><stop position="0"><color rgb="FFFF0000"/></stop><stop position="1"><color rgb="FF0000FF"/></stop></gradientFill></fill>' +
  '</fills>' +
  '<borders count="2">' +
  '<border><left/><right/><top/><bottom/><diagonal/></border>' +
  BORDER1 +
  '</borders>' +
  '<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  `<cellXfs count="4">${XF0}${XF1}${XF2_GRADIENT}${XF3_NEIGHBOR}</cellXfs>` +
  '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
  '<tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>' +
  '</styleSheet>';

const SHEET_XML =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:B3"/>' +
  '<sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>' +
  '<sheetFormatPr defaultRowHeight="15"/>' +
  '<sheetData>' +
  '<row r="1"><c r="A1" s="1" t="inlineStr"><is><t>composite</t></is></c><c r="B1" s="3" t="inlineStr"><is><t>neighbor</t></is></c></row>' +
  '<row r="2"><c r="A2" s="2" t="inlineStr"><is><t>gradient</t></is></c><c r="B2" s="3" t="inlineStr"><is><t>neighbor2</t></is></c></row>' +
  '<row r="3"><c r="A3" s="1" t="inlineStr"><is><t>other composite</t></is></c><c r="B3" s="0" t="inlineStr"><is><t>plain</t></is></c></row>' +
  '</sheetData>' +
  '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>';

function compositeWorkbookBytes(): Uint8Array {
  const seed = writeXlsxBrowser(
    createWorkbook({ sheets: [{ name: 'S', rows: [[{ value: 'seed' }]] }] }),
  );
  const archive = readZip(seed);
  const entries = archive.entries.map((entry) => {
    if (entry.name === 'xl/styles.xml') return textEntry(entry.name, STYLES_XML);
    if (entry.name === 'xl/worksheets/sheet1.xml') return textEntry(entry.name, SHEET_XML);
    return { name: entry.name, data: entry.data };
  });
  return writeZip(entries, { level: 6, mtime: new Date('2026-01-01T00:00:00.000Z') });
}

function stylesOf(bytes: Uint8Array): string {
  return text(unzipMap(bytes).get('xl/styles.xml')!);
}
function sheetOf(bytes: Uint8Array): string {
  return text(unzipMap(bytes).get('xl/worksheets/sheet1.xml')!);
}
function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let index = 0; index < a.length; index += 1) if (a[index] !== b[index]) return false;
  return true;
}
/** `cellXfs`에 마지막으로 덧붙은 xf 원문. */
function lastXf(xml: string): string {
  const block = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] ?? '';
  const xfs = block.match(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g) ?? [];
  return xfs[xfs.length - 1] ?? '';
}

const EXPECTED_REOPEN_A1: CellStyle = {
  bold: true,
  fontSizePt: 12,
  fontFamily: 'Arial',
  fill: '#FFF2CC',
  align: 'center',
  border: { top: 'thin', right: 'thin', bottom: 'thin', left: 'thin', color: '#112233' },
};

describe('R1.3 스타일 보존 — StylesPatcher 비대상 원본 서식 유지', () => {
  it('복합 서식 셀에 fontFamily만 패치해도 wrapText·세로 정렬·xfId·theme/tint 색·protection이 save/reopen에서 보존된다', async () => {
    const input = compositeWorkbookBytes();
    const doc = XlsxDocument.open(input, { documentId: 'r13-preserve-font' });
    const styled = await doc.execute<{ cells: number; skipped: number }>({
      functionId: 'xlsx.range.style',
      request: { sheet: 'S', range: 'A1', style: { fontFamily: 'Georgia' } },
    });
    expect(styled.ok).toBe(true);
    if (!styled.ok) return;
    expect(styled.value).toEqual({ sheet: 'S', range: 'A1', cells: 1, skipped: 0 });
    expect(styled.meta.changedParts).toEqual(['xl/styles.xml', 'xl/worksheets/sheet1.xml']);

    const exported = await doc.export();
    const xml = stylesOf(exported);
    // 대상 변경: 글꼴명만 Georgia, 나머지 font 속성(굵게·크기·theme/tint 색·family)은 원문 그대로.
    expect(xml).toContain(
      '<font><b/><sz val="12"/><color theme="4" tint="-0.249977111117893"/><name val="Georgia"/><family val="2"/></font>',
    );
    // 원본 font·xf·border는 append-only로 원문 그대로 남는다.
    expect(xml).toContain(FONT1);
    expect(xml).toContain(XF1);
    expect(xml).toContain(BORDER1);

    // 새 xf: xfId·quotePrefix·apply*·alignment(wrapText/vertical/shrinkToFit/textRotation)·protection 보존.
    const derivedXf = /<xf numFmtId="0" fontId="3" fillId="2" borderId="1" xfId="1"[^>]*>[\s\S]*?<\/xf>/.exec(xml)?.[0] ?? '';
    expect(derivedXf).not.toBe('');
    expect(derivedXf).toContain('applyFont="1"');
    expect(derivedXf).toContain('applyFill="1"');
    expect(derivedXf).toContain('applyBorder="1"');
    expect(derivedXf).toContain('applyAlignment="1"');
    expect(derivedXf).toContain('applyProtection="1"');
    expect(derivedXf).toContain('quotePrefix="1"');
    expect(derivedXf).toContain(ALIGNMENT1);
    expect(derivedXf).toContain(PROTECTION1);

    // 대상 셀만 새 s, 같은 원본 xf를 쓰는 미수정 셀(A3)·이웃 셀은 원본 s 그대로.
    const sheet = sheetOf(exported);
    expect(sheet).toContain('<c r="A1" s="4"');
    expect(sheet).toContain('<c r="A3" s="1"');
    expect(sheet).toContain('<c r="B1" s="3"');
    expect(sheet).toContain('<c r="B2" s="3"');

    const reopened = XlsxDocument.open(exported, { documentId: 'r13-preserve-font-reopen' });
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.model().sheets[0]?.rows[0]?.[0]?.style).toEqual({
      ...EXPECTED_REOPEN_A1,
      fontFamily: 'Georgia',
    });
    // 세션 모델도 재개방 모델과 같다.
    expect(doc.model().sheets[0]?.rows[0]?.[0]?.style).toEqual({
      ...EXPECTED_REOPEN_A1,
      fontFamily: 'Georgia',
    });
    // 미수정 셀: 같은 원본 xf 공유 셀과 이웃 셀 모두 그대로.
    expect(reopened.model().sheets[0]?.rows[2]?.[0]?.style).toEqual(EXPECTED_REOPEN_A1);
    expect(reopened.model().sheets[0]?.rows[0]?.[1]?.style).toBeUndefined();
    expect(reopened.model().sheets[0]?.rows[1]?.[1]?.style).toBeUndefined();
  });

  it('부분 테두리 패치(top만)는 다른 면의 개별 색·선·대각선을 그대로 보존한다', async () => {
    const doc = XlsxDocument.open(compositeWorkbookBytes(), { documentId: 'r13-preserve-border' });
    const styled = await doc.execute({
      functionId: 'xlsx.range.style',
      request: { sheet: 'S', range: 'A1', style: { border: { top: 'thick' } } },
    });
    expect(styled.ok).toBe(true);
    const exported = await doc.export();
    const xml = stylesOf(exported);

    // 대상: top만 thick + 공통 색(#112233). 비대상: left/right/bottom/diagonal의 개별 색·대각선 속성 보존.
    expect(xml).toContain(
      '<border diagonalUp="1">' +
        '<left style="thin"><color rgb="FF112233"/></left>' +
        '<right style="thin"><color rgb="FF445566"/></right>' +
        '<top style="thick"><color rgb="FF112233"/></top>' +
        '<bottom style="thin"><color rgb="FFAABBCC"/></bottom>' +
        '<diagonal style="dashed"><color rgb="FF00FF00"/></diagonal>' +
        '</border>',
    );
    expect(xml).toContain(BORDER1); // 원본 테두리 append-only 보존

    const reopened = XlsxDocument.open(exported, { documentId: 'r13-preserve-border-reopen' });
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.model().sheets[0]?.rows[0]?.[0]?.style).toEqual({
      ...EXPECTED_REOPEN_A1,
      border: { top: 'thick', right: 'thin', bottom: 'thin', left: 'thin', color: '#112233' },
    });
  });

  it('정렬만 패치하면 wrapText·세로 정렬·회전·축소 맞춤·protection을 보존한다', async () => {
    const doc = XlsxDocument.open(compositeWorkbookBytes(), { documentId: 'r13-preserve-align' });
    const styled = await doc.execute({
      functionId: 'xlsx.range.style',
      request: { sheet: 'S', range: 'A1', style: { align: 'right' } },
    });
    expect(styled.ok).toBe(true);
    const exported = await doc.export();
    const xml = stylesOf(exported);
    const derivedXf = lastXf(xml);
    expect(derivedXf).not.toBe('');
    expect(derivedXf).toContain('fontId="1"');
    expect(derivedXf).toContain('fillId="2"');
    expect(derivedXf).toContain('borderId="1"');
    expect(derivedXf).toContain('xfId="1"');
    expect(derivedXf).toContain(
      '<alignment horizontal="right" vertical="center" wrapText="1" shrinkToFit="1" textRotation="45"/>',
    );
    expect(derivedXf).toContain(PROTECTION1);

    const reopened = XlsxDocument.open(exported, { documentId: 'r13-preserve-align-reopen' });
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.model().sheets[0]?.rows[0]?.[0]?.style).toEqual({
      ...EXPECTED_REOPEN_A1,
      align: 'right',
    });
  });

  it('굵게 해제 패치는 font의 나머지 속성(theme/tint 색·이름·크기·family)을 보존한다', async () => {
    const doc = XlsxDocument.open(compositeWorkbookBytes(), { documentId: 'r13-preserve-bold-off' });
    const styled = await doc.execute({
      functionId: 'xlsx.range.style',
      request: { sheet: 'S', range: 'A1', style: { bold: null } },
    });
    expect(styled.ok).toBe(true);
    const exported = await doc.export();
    const xml = stylesOf(exported);
    expect(xml).toContain(
      '<font><sz val="12"/><color theme="4" tint="-0.249977111117893"/><name val="Arial"/><family val="2"/></font>',
    );
    expect(xml).toContain(FONT1);

    const reopened = XlsxDocument.open(exported, { documentId: 'r13-preserve-bold-off-reopen' });
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.model().sheets[0]?.rows[0]?.[0]?.style).toEqual({
      fontSizePt: 12,
      fontFamily: 'Arial',
      fill: '#FFF2CC',
      align: 'center',
      border: { top: 'thin', right: 'thin', bottom: 'thin', left: 'thin', color: '#112233' },
    });
  });

  it('gradientFill 셀에 fill 패치를 시도하면 UNSUPPORTED_FEATURE로 거절하고 문서를 바꾸지 않는다', async () => {
    const input = compositeWorkbookBytes();
    const doc = XlsxDocument.open(input, { documentId: 'r13-preserve-gradient' });
    const revisionBefore = doc.revision.revision;
    const stylesBefore = stylesOf(await doc.export());

    const rejected = await doc.execute({
      functionId: 'xlsx.range.style',
      request: { sheet: 'S', range: 'A2', style: { fill: '#00FF00' } },
    });
    expect(rejected.ok).toBe(false);
    if (!rejected.ok) {
      expect(rejected.error.code).toBe('UNSUPPORTED_FEATURE');
      expect(rejected.error.details?.['reason']).toBe('gradient-fill-patch');
    }
    // 문서 무변경: 리비전·모델·파트 바이트 그대로.
    expect(doc.revision.revision).toBe(revisionBefore);
    expect(doc.model().sheets[0]?.rows[1]?.[0]?.style).toBeUndefined();
    const afterFail = await doc.export();
    expect(sameBytes(afterFail, input)).toBe(true);
    expect(stylesOf(afterFail)).toBe(stylesBefore);

    // 실패 뒤에도 문서는 정상이고, fill을 건드리지 않는 패치는 성공하며 gradientFill을 보존한다.
    const bold = await doc.execute({
      functionId: 'xlsx.range.style',
      request: { sheet: 'S', range: 'A2', style: { bold: true } },
    });
    expect(bold.ok).toBe(true);
    const exported = await doc.export();
    const xml = stylesOf(exported);
    expect(xml).toContain(
      '<fill><gradientFill degree="90"><stop position="0"><color rgb="FFFF0000"/></stop><stop position="1"><color rgb="FF0000FF"/></stop></gradientFill></fill>',
    );
    // A2 새 xf는 원본 gradient fillId(3)를 그대로 참조한다.
    expect(xml).toMatch(/<xf numFmtId="0" fontId="3" fillId="3" borderId="0" xfId="0"[^>]*\/>/);
    const reopened = XlsxDocument.open(exported, { documentId: 'r13-preserve-gradient-reopen' });
    expect(reopened.validate().ok).toBe(true);
    // gradient fill은 모델에 없지만 글꼴 변경은 반영된다.
    expect(reopened.model().sheets[0]?.rows[1]?.[0]?.style).toEqual({ bold: true });
  });

  it('StylesPatcher 단위: sourceXfIndex 파생은 원본 xf를 복제하고 같은 요청을 재사용한다', () => {
    const patcher = StylesPatcher.from(STYLES_XML);
    expect(patcher.changed).toBe(false);
    const first = patcher.styleIndex({ ...EXPECTED_REOPEN_A1, fontFamily: 'Georgia' }, 1);
    expect(first).toBe(4); // cellXfs 4개(0~3) 뒤에 덧붙는다.
    const again = patcher.styleIndex({ ...EXPECTED_REOPEN_A1, fontFamily: 'Georgia' }, 1);
    expect(again).toBe(first);
    expect(patcher.addedXfCount).toBe(1);
    expect(patcher.stats.fonts).toBe(1);
    const xml = patcher.toXml();
    expect(xml).toContain(XF1); // 원본 xf 원문 보존
    expect(xml).toContain(BORDER1); // 비대상 테두리 원문 보존
    const cellXfs = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] ?? '';
    expect((cellXfs.match(/<xf\b/g) ?? []).length).toBe(5);
  });

  it('StylesPatcher 단위: 안전하지 않은 채움 패치는 StylePatchUnsupportedError이고 XML을 바꾸지 않는다', () => {
    const patcher = StylesPatcher.from(STYLES_XML);
    expect(() => patcher.styleIndex({ fill: '#00FF00' }, 2)).toThrow(StylePatchUnsupportedError);
    try {
      patcher.styleIndex({ fill: '#00FF00' }, 2);
    } catch (error) {
      expect(error).toBeInstanceOf(StylePatchUnsupportedError);
      expect((error as StylePatchUnsupportedError).reason).toBe('gradient-fill-patch');
      expect((error as StylePatchUnsupportedError).code).toBe('UNSUPPORTED_FEATURE');
    }
    expect(patcher.changed).toBe(false);
    expect(patcher.toXml()).toBe(STYLES_XML);
  });

  it('행 삽입으로 셀이 옮겨간 주소에서는 다른 셀의 원본 xf를 잘못 복제하지 않는다(기존 모델 기반 경로)', async () => {
    const doc = XlsxDocument.open(compositeWorkbookBytes(), { documentId: 'r13-preserve-rows-insert' });
    // 1행 삽입 → 원본 A1(복합 서식)은 A2로, 원본 A2(gradient)는 A3로 내려간다.
    // A2 주소에 남아 있던 원본 s="2"(gradient)를 복합 서식 셀에 복제하면 fill 패치 오판·거절이 난다.
    const inserted = await doc.execute({
      functionId: 'xlsx.rows.insert',
      request: { sheet: 'S', at: 1, count: 1 },
    });
    expect(inserted.ok, inserted.ok ? '' : JSON.stringify(inserted.error)).toBe(true);
    if (!inserted.ok) return;
    const exported = await doc.export();
    const reopened = XlsxDocument.open(exported, { documentId: 'r13-preserve-rows-insert-reopen' });
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.model().sheets[0]?.rows[1]?.[0]?.style).toEqual(EXPECTED_REOPEN_A1);
    // R1.3 FINAL 핀셋 — 이동한 셀이 원본 `s`(xf)를 그대로 들고 간다(모델 밖 wrapText·세로 정렬·
    // 회전·축소·보호·theme/tint 글꼴색·면별 테두리·gradientFill 정의 존재만 보던 허점 보완).
    const movedSheet = sheetOf(exported);
    expect(movedSheet).toContain('<c r="A2" s="1"');
    expect(movedSheet).toContain('<c r="A3" s="2"');
    expect(movedSheet).toContain('<c r="B2" s="3"');
    expect(stylesOf(exported)).toBe(STYLES_XML);
    // 옮겨간 gradient 셀(A3)은 gradientFill을 유지한다(fillId=3).
    expect(stylesOf(exported)).toContain(
      '<fill><gradientFill degree="90"><stop position="0"><color rgb="FFFF0000"/></stop><stop position="1"><color rgb="FF0000FF"/></stop></gradientFill></fill>',
    );
    // 이후 A2에 서식 패치를 해도 정상 동작한다.
    const styled = await doc.execute({
      functionId: 'xlsx.range.style',
      request: { sheet: 'S', range: 'A2', style: { fontFamily: 'Georgia' } },
    });
    expect(styled.ok).toBe(true);
    const after = XlsxDocument.open(await doc.export(), { documentId: 'r13-preserve-rows-insert-after' });
    expect(after.model().sheets[0]?.rows[1]?.[0]?.style?.fontFamily).toBe('Georgia');
  });

  it('실제 픽스처(03-styles)의 wrapText 셀을 패치해도 정렬 속성이 save/reopen에서 보존된다', async () => {
    const input = fixture('golden/03-styles.xlsx');
    const doc = XlsxDocument.open(input, { documentId: 'r13-preserve-fixture' });
    // C1(xf 3): horizontal center + vertical center + wrapText, 테두리 있음. 시트 이름은 '서식'.
    const styled = await doc.execute({
      functionId: 'xlsx.range.style',
      request: { sheet: '서식', range: 'C1', style: { fontFamily: 'Georgia' } },
    });
    expect(styled.ok).toBe(true);
    const exported = await doc.export();
    const xml = stylesOf(exported);
    // 새로 덧붙인 xf(fontId=4)가 원본 alignment(center/center/wrapText)를 그대로 달고 있어야 한다.
    const derivedXf = lastXf(xml);
    expect(derivedXf).not.toBe('');
    expect(derivedXf).toContain('fontId="4"');
    expect(derivedXf).toContain('<alignment horizontal="center" vertical="center" wrapText="1"/>');
    expect(xml).toContain('<name val="Georgia"/>');
    const reopened = XlsxDocument.open(exported, { documentId: 'r13-preserve-fixture-reopen' });
    expect(reopened.validate().ok).toBe(true);
    // C1 모델에 글꼴명과 함께 정렬(center)이 남는다.
    const styleC1 = reopened.model().sheets[0]?.rows[0]?.[2]?.style;
    expect(styleC1?.fontFamily).toBe('Georgia');
    expect(styleC1?.align).toBe('center');
  });
});
