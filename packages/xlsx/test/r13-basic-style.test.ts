/**
 * R1.3 Gate 2 핀셋 — XLSX 기본 서식(font name/size · number · alignment · border · fill) 최소 additive 검증.
 *
 *  - `xlsx.range.style` 10필드(bold·italic·underline·color·fill·numFmt·align·fontFamily·fontSizePt·border)
 *  - 실제 OOXML 저장 → 재개방에서 styles.xml·시트 XML 정합, 비대상 셀 서식 보존
 *  - 기존 styles.xml append-only(기존 `s="N"` xf 불변)
 *  - 잘못된 입력은 INVALID_REQUEST + 문서 무변경
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { createWorkbook, readStylesheet, writeXlsxBrowser } from '@pkpilot0026/xlsx';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';
import { unzipMap } from '@pkpilot0026/opc';

import { mergeCellStyle } from '../src/browser/range.js';

const text = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);
const fixture = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../fixtures/xlsx/${name}`, import.meta.url))));

function basicWorkbook() {
  return createWorkbook({
    sheets: [
      {
        name: 'S',
        rows: [
          [{ value: 'head', style: { bold: true } }, { value: 12.5 }, { value: { formula: 'B1*2' } }],
          [{ value: 'keep', style: { italic: true, fill: '#EEEEEE' } }, { value: 1 }, { value: 2 }],
          [{ value: 'other', style: { border: { top: 'thin', bottom: 'thin', color: '#333333' } } }],
        ],
      },
      {
        name: 'Untouched',
        rows: [[{ value: 'x', style: { bold: true, color: '#112233' } }]],
      },
    ],
  });
}

describe('R1.3 핀셋 — XLSX 기본 서식 최소 additive (fontFamily·fontSizePt·border)', () => {
  it('range.style 10필드: 글꼴명·크기·테두리를 적용하고 저장→재개방에서 유지된다', async () => {
    const doc = XlsxDocument.open(writeXlsxBrowser(basicWorkbook()), { documentId: 'r13-style-basic' });
    const styled = await doc.execute<{ cells: number; skipped: number }>({
      functionId: 'xlsx.range.style',
      request: {
        sheet: 'S',
        range: 'B2',
        style: {
          fontFamily: '맑은 고딕',
          fontSizePt: 14,
          bold: true,
          italic: true,
          underline: true,
          color: '#112233',
          fill: '#FFEEDD',
          numFmt: '#,##0.00',
          align: 'center',
          border: { all: 'thin', color: '#445566' },
        },
      },
    });
    expect(styled.ok).toBe(true);
    if (!styled.ok) return;
    expect(styled.value).toEqual({ sheet: 'S', range: 'B2', cells: 1, skipped: 0 });
    expect(styled.meta.changedParts).toEqual(['xl/styles.xml', 'xl/worksheets/sheet1.xml']);

    const modelStyle = doc.model().sheets[0]?.rows[1]?.[1]?.style;
    expect(modelStyle).toEqual({
      bold: true,
      italic: true,
      underline: true,
      color: '#112233',
      fill: '#FFEEDD',
      numFmt: '#,##0.00',
      align: 'center',
      fontFamily: '맑은 고딕',
      fontSizePt: 14,
      border: { top: 'thin', right: 'thin', bottom: 'thin', left: 'thin', color: '#445566' },
    });

    const out = await doc.export();
    const xml = text(unzipMap(out).get('xl/styles.xml')!);
    expect(xml).toContain('<sz val="14"/>');
    expect(xml).toContain('<name val="맑은 고딕"/>');
    expect(xml).toContain(
      '<border><left style="thin"><color rgb="FF445566"/></left><right style="thin"><color rgb="FF445566"/></right><top style="thin"><color rgb="FF445566"/></top><bottom style="thin"><color rgb="FF445566"/></bottom><diagonal/></border>',
    );
    expect(xml).toMatch(/applyBorder="1"/);

    const reopened = XlsxDocument.open(out, { documentId: 'r13-style-basic-reopen' });
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.model().sheets[0]?.rows[1]?.[1]?.style).toEqual(modelStyle);
    // 비대상 셀·다른 시트 서식은 그대로
    expect(reopened.model().sheets[0]?.rows[0]?.[0]?.style).toEqual({ bold: true });
    expect(reopened.model().sheets[0]?.rows[1]?.[0]?.style).toEqual({ italic: true, fill: '#EEEEEE' });
    expect(reopened.model().sheets[0]?.rows[2]?.[0]?.style).toEqual({
      border: { top: 'thin', bottom: 'thin', color: '#333333' },
    });
    expect(reopened.model().sheets[1]?.rows[0]?.[0]?.style).toEqual({ bold: true, color: '#112233' });
  });

  it('기존 테두리·글꼴은 유지하고 부분 패치·null 해제가 동작한다', async () => {
    const doc = XlsxDocument.open(writeXlsxBrowser(basicWorkbook()), { documentId: 'r13-style-merge' });
    // 기존 border(top·bottom thin #333333)에 right/thick 추가 + 글꼴 크기만 변경
    const partial = await doc.execute<{ cells: number }>({
      functionId: 'xlsx.range.style',
      request: {
        sheet: 'S',
        range: 'A3',
        style: { border: { right: 'thick' }, fontSizePt: 9 },
      },
    });
    expect(partial.ok).toBe(true);
    const afterPartial = doc.model().sheets[0]?.rows[2]?.[0]?.style;
    expect(afterPartial).toEqual({
      fontSizePt: 9,
      border: { top: 'thin', right: 'thick', bottom: 'thin', color: '#333333' },
    });

    // 같은 패치 반복 → No-op
    const same = await doc.execute<{ cells: number }>({
      functionId: 'xlsx.range.style',
      request: { sheet: 'S', range: 'A3', style: { border: { right: 'thick' }, fontSizePt: 9 } },
    });
    expect(same.ok).toBe(true);
    if (same.ok) {
      expect(same.value.cells).toBe(0);
      expect(same.meta.changedParts).toEqual([]);
    }

    // 면 해제 + 글꼴 크기 해제 → 남은 면(top·bottom)만 유지
    const cleared = await doc.execute({
      functionId: 'xlsx.range.style',
      request: { sheet: 'S', range: 'A3', style: { border: { right: null }, fontSizePt: null } },
    });
    expect(cleared.ok).toBe(true);
    expect(doc.model().sheets[0]?.rows[2]?.[0]?.style).toEqual({
      border: { top: 'thin', bottom: 'thin', color: '#333333' },
    });

    // border: null → 테두리 전체 해제
    const clearedAll = await doc.execute({
      functionId: 'xlsx.range.style',
      request: { sheet: 'S', range: 'A3', style: { border: null } },
    });
    expect(clearedAll.ok).toBe(true);
    expect(doc.model().sheets[0]?.rows[2]?.[0]?.style).toBeUndefined();

    // 재개방에서도 동일
    const reopened = XlsxDocument.open(await doc.export(), { documentId: 'r13-style-merge-reopen' });
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.model().sheets[0]?.rows[2]?.[0]?.style).toBeUndefined();
    expect(reopened.model().sheets[0]?.rows[1]?.[1]?.style).toBeUndefined();
  });

  it('기존 워크북의 글꼴명/크기·테두리(03-styles 픽스처)를 모델이 읽고 기본 글꼴(Calibri 11)은 생략한다', () => {
    const xml = text(unzipMap(fixture('golden/03-styles.xlsx')).get('xl/styles.xml')!);
    const styles = readStylesheet(xml);
    // xf 1: bold, fontId 1(맑은 고딕 16, 흰색), fill 2, borderId 1(thin #808080)
    expect(styles.styleAt(1)).toEqual({
      bold: true,
      color: '#FFFFFF',
      fill: '#1F4E78',
      fontFamily: '맑은 고딕',
      fontSizePt: 16,
      border: { top: 'thin', right: 'thin', bottom: 'thin', left: 'thin', color: '#808080' },
    });
    // xf 6: numFmt 10(0.00%) + borderId 1, font 0(기본 Calibri 11) → fontFamily/fontSizePt 없음
    expect(styles.styleAt(6)).toEqual({
      numFmt: '0.00%',
      border: { top: 'thin', right: 'thin', bottom: 'thin', left: 'thin', color: '#808080' },
    });
  });

  it('기본 글꼴과 같은 값·테두리 없는 서식은 모델에 군더더기 없이 남는다', async () => {
    const doc = XlsxDocument.open(writeXlsxBrowser(basicWorkbook()), { documentId: 'r13-style-defaults' });
    const styled = await doc.execute({
      functionId: 'xlsx.range.style',
      request: { sheet: 'S', range: 'C1', style: { fontFamily: 'Calibri', fontSizePt: 11, numFmt: '0.00' } },
    });
    expect(styled.ok).toBe(true);
    const reopened = XlsxDocument.open(await doc.export(), { documentId: 'r13-style-defaults-reopen' });
    expect(reopened.validate().ok).toBe(true);
    // save 뒤 재개방 모델은 기본 글꼴(Calibri 11)을 생략한다 — numFmt만 서식으로 남는다.
    expect(reopened.model().sheets[0]?.rows[0]?.[2]?.style).toEqual({ numFmt: '0.00' });
  });

  it('잘못된 서식 값은 상세 사유와 함께 INVALID_REQUEST이고 문서가 변하지 않는다', async () => {
    const doc = XlsxDocument.open(writeXlsxBrowser(basicWorkbook()), { documentId: 'r13-style-errors' });
    const before = doc.revision.revision;
    const cases: Array<Record<string, unknown>> = [
      { fontSizePt: 0 },
      { fontSizePt: 500 },
      { fontSizePt: 'big' },
      { fontFamily: '' },
      { fontFamily: 'x'.repeat(65) },
      { border: { all: 'triple' } },
      { border: { top: 'thin', color: 'red' } },
      { border: 'thin' },
      { fontName: 'Arial' },
    ];
    for (const style of cases) {
      const result = await doc.execute({ functionId: 'xlsx.range.style', request: { sheet: 'S', range: 'B2', style } });
      expect(result.ok, JSON.stringify(style)).toBe(false);
      if (!result.ok) expect(result.error.code).toBe('INVALID_REQUEST');
    }
    expect(doc.revision.revision).toBe(before);
  });

  it('mergeCellStyle은 기존 7필드 동작을 그대로 두고 새 필드를 정규화한다', () => {
    expect(mergeCellStyle({ bold: true }, { color: '#ff0000' })).toEqual({ bold: true, color: '#FF0000' });
    expect(mergeCellStyle(undefined, { fontFamily: '  Arial  ', fontSizePt: 12 })).toEqual({
      fontFamily: 'Arial',
      fontSizePt: 12,
    });
    // 기존 테두리에 all 해제(null) 후 남은 면이 없으면 border 제거 → 서식 없음(undefined)
    expect(
      mergeCellStyle(
        { border: { top: 'thin', bottom: 'thin', color: '#000000' } },
        { border: { all: null } },
      ),
    ).toBeUndefined();
    // all + 개별 면 덮어쓰기
    expect(mergeCellStyle(undefined, { border: { all: 'thin', bottom: 'double', color: '#AABBCC' } })).toEqual({
      border: { top: 'thin', right: 'thin', bottom: 'double', left: 'thin', color: '#AABBCC' },
    });
  });

  it('기존 styles.xml은 append-only — 기존 폰트·채움·테두리 블록은 접두 그대로 남는다', async () => {
    const input = fixture('golden/03-styles.xlsx');
    const doc = XlsxDocument.open(input, { documentId: 'r13-style-append' });
    const listed = await doc.execute<{ sheets: Array<{ sheet: string }> }>({ functionId: 'xlsx.sheet.list', request: {} });
    expect(listed.ok).toBe(true);
    if (!listed.ok) return;
    const sheet = listed.value.sheets[0]!.sheet;
    const beforeXml = text(unzipMap(input).get('xl/styles.xml')!);
    const inner = (xml: string, tag: string): string =>
      new RegExp(`<${tag}\\b[^>]*>([\\s\\S]*?)</${tag}>`).exec(xml)?.[1] ?? '';
    const styled = await doc.execute({
      functionId: 'xlsx.range.style',
      request: {
        sheet,
        range: 'A1',
        style: { fontFamily: 'Georgia', fontSizePt: 13, border: { all: 'medium', color: '#123456' } },
      },
    });
    expect(styled.ok).toBe(true);
    const afterXml = text(unzipMap(await doc.export()).get('xl/styles.xml')!);
    for (const tag of ['fonts', 'fills', 'borders', 'cellXfs']) {
      const beforeInner = inner(beforeXml, tag);
      expect(beforeInner.length, tag).toBeGreaterThan(0);
      expect(inner(afterXml, tag).startsWith(beforeInner), tag).toBe(true);
    }
    // 바뀐 블록은 fonts·borders·cellXfs만 — fills는 그대로다.
    expect(inner(afterXml, 'fonts').length).toBeGreaterThan(inner(beforeXml, 'fonts').length);
    expect(inner(afterXml, 'borders').length).toBeGreaterThan(inner(beforeXml, 'borders').length);
    expect(inner(afterXml, 'cellXfs').length).toBeGreaterThan(inner(beforeXml, 'cellXfs').length);
    expect(inner(afterXml, 'fills')).toBe(inner(beforeXml, 'fills'));
    expect(afterXml).toContain('<name val="Georgia"/>');
    expect(afterXml).toContain('<left style="medium"><color rgb="FF123456"/></left>');
  });
});
