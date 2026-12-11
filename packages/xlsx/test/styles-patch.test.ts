import { describe, expect, it } from 'vitest';

import type { Workbook } from '../src/model.js';
import { StylesPatcher } from '../src/browser/styles-patch.js';
import { readStylesheet } from '../src/browser/styles.js';
import { writeXlsxParts } from '../src/browser/writer.js';
import { entryText, readZip } from '../src/browser/zip.js';

function stylesOf(workbook: Workbook): string {
  const written = writeXlsxParts(workbook);
  return entryText(readZip(written.bytes), 'xl/styles.xml');
}

const WORKBOOK: Workbook = {
  meta: { title: 'styles' },
  sheets: [
    {
      name: 'S',
      rows: [
        [
          { value: '머리글', style: { bold: true } },
          { value: 1234.5, style: { numFmt: '#,##0.00', align: 'right' } },
          { value: '채움', style: { fill: '#F4F1FC' } },
        ],
      ],
    },
  ],
};

describe('StylesPatcher — 기존 styles.xml 증분', () => {
  it('기존 서식은 같은 인덱스를 돌려주고 XML을 바꾸지 않는다', () => {
    const xml = stylesOf(WORKBOOK);
    const patcher = StylesPatcher.from(xml);
    expect(patcher.changed).toBe(false);

    const bold = patcher.styleIndex({ bold: true });
    const boldAgain = patcher.styleIndex({ bold: true });
    expect(bold).toBeDefined();
    expect(boldAgain).toBe(bold);
    expect(patcher.styleIndex({})).toBeUndefined();
    expect(patcher.styleIndex(undefined)).toBeUndefined();
    expect(patcher.changed).toBe(false);
    expect(patcher.toXml()).toBe(xml);

    const before = readStylesheet(xml);
    expect(before.styleAt(bold)).toEqual({ bold: true });
  });

  it('새 서식만 덧붙이고 기존 인덱스는 그대로 둔다', () => {
    const xml = stylesOf(WORKBOOK);
    const before = readStylesheet(xml);
    const patcher = StylesPatcher.from(xml);
    const fill = patcher.styleIndex({ fill: '#FFD966', numFmt: '0.0%', align: 'center' });
    expect(fill).toBeDefined();
    expect(patcher.changed).toBe(true);
    expect(patcher.addedXfCount).toBe(1);

    const after = readStylesheet(patcher.toXml());
    expect(after.styleAt(fill)).toEqual({ fill: '#FFD966', numFmt: '0.0%', align: 'center' });
    expect(after.styleAt(0)).toEqual(before.styleAt(0));
    expect(after.styleAt(1)).toEqual(before.styleAt(1));
    expect(patcher.toXml()).toMatch(/<cellXfs count="\d+">/);
    expect(patcher.toXml()).toMatch(/<fonts count="\d+">/);
  });

  it('같은 새 서식을 두 번 요청하면 한 번만 추가한다', () => {
    const patcher = StylesPatcher.from(stylesOf(WORKBOOK));
    const first = patcher.styleIndex({ color: '#FF0000' });
    const second = patcher.styleIndex({ color: '#FF0000' });
    expect(second).toBe(first);
    expect(patcher.addedXfCount).toBe(1);
    expect(readStylesheet(patcher.toXml()).styleAt(first)).toEqual({ color: '#FF0000' });
  });

  it('테두리가 있는 기존 xf는 재사용하지 않는다(서식이 잘못 입혀지는 것을 막는다)', () => {
    const xml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="1"><border/></borders>' +
      '<cellXfs count="2">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0"/>' +
      '</cellXfs>' +
      '</styleSheet>';
    const patcher = StylesPatcher.from(xml);
    const index = patcher.styleIndex({ bold: true });
    expect(index).not.toBe(1);
    expect(patcher.changed).toBe(true);
    expect(readStylesheet(patcher.toXml()).styleAt(index)).toEqual({ bold: true });
  });

  it('styles.xml이 없으면 StyleWriter로 새 문서를 만든다', () => {
    const patcher = StylesPatcher.from(undefined);
    expect(patcher.changed).toBe(false);
    const index = patcher.styleIndex({ bold: true });
    expect(index).toBe(1);
    expect(patcher.changed).toBe(true);
    const xml = patcher.toXml();
    expect(xml).toContain('<styleSheet');
    expect(readStylesheet(xml).styleAt(1)).toEqual({ bold: true });
  });

  it('표시 형식 코드는 내장 id를 재사용하고 사용자 형식은 새 id를 만든다', () => {
    const patcher = StylesPatcher.from(stylesOf(WORKBOOK));
    const builtin = patcher.styleIndex({ numFmt: '#,##0' });
    const custom = patcher.styleIndex({ numFmt: '0.000 "kg"' });
    expect(builtin).toBeDefined();
    expect(custom).toBeDefined();
    expect(custom).not.toBe(builtin);
    const xml = patcher.toXml();
    expect(xml).toContain('0.000 &quot;kg&quot;');
    expect(readStylesheet(xml).styleAt(custom)).toEqual({ numFmt: '0.000 "kg"' });
  });
});
