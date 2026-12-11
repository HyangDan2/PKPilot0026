import { readFile } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import {
  XlsxFormatError,
  assertXlsx,
  diffWorkbooks,
  hasZipSignature,
  probeFormat,
  readXlsxBrowser,
  readZip,
  writeXlsxBrowser,
  writeXlsxParts,
  workbookSummary,
} from '../src/index.js';
import type { Cell, Workbook } from '../src/index.js';
import { readXlsx as readWithExcelJs } from '../src/exceljs/index.js';
import { createDemoWorkbook } from '../src/demo.js';
import { textEntry, writeZip } from '../src/browser/zip.js';

const here = dirname(fileURLToPath(import.meta.url));
const fixture = (name: string): string => resolve(here, '../../../fixtures/xlsx', name);

async function fixtureBytes(name: string): Promise<Uint8Array> {
  return new Uint8Array(await readFile(fixture(name)));
}

function partText(bytes: Uint8Array, name: string): string {
  const archive = readZip(bytes);
  const entry = archive.entries.find((candidate) => candidate.name === name);
  if (entry === undefined) throw new Error(`파트 없음: ${name}`);
  return new TextDecoder().decode(entry.data);
}

describe('B101 — 브라우저 XLSX 생성 (OPC 패키지)', () => {
  it('실제 ZIP/OPC 파트를 만든다', () => {
    const written = writeXlsxParts(createDemoWorkbook());
    expect(hasZipSignature(written.bytes)).toBe(true);
    expect(Array.from(written.bytes.slice(0, 4))).toEqual([0x50, 0x4b, 0x03, 0x04]);

    // OPC 관례: [Content_Types].xml 이 첫 엔트리
    expect(written.partNames[0]).toBe('[Content_Types].xml');
    for (const required of [
      '_rels/.rels',
      'docProps/core.xml',
      'docProps/app.xml',
      'xl/workbook.xml',
      'xl/_rels/workbook.xml.rels',
      'xl/styles.xml',
      'xl/sharedStrings.xml',
      'xl/worksheets/sheet1.xml',
    ]) {
      expect(written.partNames).toContain(required);
    }

    const contentTypes = partText(written.bytes, '[Content_Types].xml');
    expect(contentTypes).toContain('spreadsheetml.sheet.main+xml');
    expect(contentTypes).toContain('spreadsheetml.worksheet+xml');

    const workbookXml = partText(written.bytes, 'xl/workbook.xml');
    expect(workbookXml).toContain('fullCalcOnLoad="1"');
    expect(workbookXml).toContain('매출 요약');
  });

  it('시트가 없으면 만들지 않는다(부분 파일 금지)', () => {
    expect(() => writeXlsxBrowser({ meta: {}, sheets: [] })).toThrow(/시트/);
  });
});

describe('B102 — 열기/재개방 (실제 파일)', () => {
  it('모델 → .xlsx → 모델 왕복이 무손실이다', async () => {
    const model = createDemoWorkbook();
    const bytes = writeXlsxBrowser(model);
    const parsed = await readXlsxBrowser(bytes);
    expect(parsed.sheets.map((sheet) => sheet.name)).toEqual(['표지', '매출 요약', '일정', '체크리스트']);
    expect(diffWorkbooks(model, parsed, { compareFormulaResults: true })).toEqual([]);
    expect(workbookSummary(parsed)).toEqual(workbookSummary(model));
  });

  it('ExcelJS(독립 구현)가 브라우저 산출물을 같은 모델로 읽는다', async () => {
    const model = createDemoWorkbook();
    const bytes = writeXlsxBrowser(model);
    const back = await readWithExcelJs(bytes);
    expect(diffWorkbooks(model, back, { compareFormulaResults: true })).toEqual([]);
  });

  it('ExcelJS가 만든 fixture를 브라우저 리더가 읽는다', async () => {
    const parsed = await readXlsxBrowser(await fixtureBytes('demo-workbook.xlsx'));
    expect(diffWorkbooks(createDemoWorkbook(), parsed, { compareFormulaResults: true })).toEqual([]);
  });

  it('커밋된 브라우저 fixture가 모델 덤프와 일치한다', async () => {
    const model = JSON.parse(await readFile(fixture('browser-workbook.json'), 'utf8')) as Workbook;
    const parsed = await readXlsxBrowser(await fixtureBytes('browser-workbook.xlsx'));
    expect(diffWorkbooks(model, parsed, { compareFormulaResults: true })).toEqual([]);
    expect(parsed.sheets.map((sheet) => sheet.name)).toEqual(['요약', '메모']);
  });
});

describe('B103 — 수식·서식·구조 보존', () => {
  it('수식 텍스트·캐시 결과·표시 형식이 보존된다', async () => {
    const parsed = await readXlsxBrowser(await fixtureBytes('browser-workbook.xlsx'));
    const summary = parsed.sheets[0];
    const amount = summary?.rows[2]?.[3];
    expect(amount?.value).toEqual({ formula: 'B3*C3', result: 3_700_000 });
    expect(amount?.style).toMatchObject({ numFmt: '#,##0', align: 'right' });

    const total = summary?.rows[5]?.[3];
    expect(total?.value).toEqual({ formula: 'SUM(D3:D5)', result: 5_555_000 });
    expect(total?.style).toMatchObject({ bold: true, fill: '#F4F1FC', numFmt: '#,##0' });
  });

  it('병합 슬레이브 셀은 비고, 앵커만 값을 갖는다', async () => {
    const parsed = await readXlsxBrowser(await fixtureBytes('browser-workbook.xlsx'));
    const summary = parsed.sheets[0];
    expect(summary?.merges).toEqual(['A1:D1']);
    expect(summary?.rows[0]?.[0]?.value).toBe('브라우저 XLSX 엔진 검증');
    expect(summary?.rows[0]?.[1]?.value).toBeNull();
    expect(summary?.rows[0]?.[3]?.value).toBeNull();
  });

  it('틀 고정·열 너비·탭 색이 보존된다', async () => {
    const parsed = await readXlsxBrowser(await fixtureBytes('browser-workbook.xlsx'));
    const summary = parsed.sheets[0];
    expect(summary?.frozen).toEqual({ rows: 2, columns: 1 });
    expect(summary?.columns?.[0]?.width).toBe(16);
    expect(summary?.columns?.[3]?.width).toBe(16);
    expect(summary?.tabColor).toBe('#8B6CE8');
  });

  it('한글·공백·특수문자가 그대로 보존된다', async () => {
    const model: Workbook = {
      meta: { title: '특수문자' },
      sheets: [
        {
          name: '텍스트',
          rows: [
            [{ value: '한글 · 공백   보존' }, { value: '<&>"\'' }],
            [{ value: '앞 공백' }, { value: '줄\n바꿈' }],
          ],
        },
      ],
    };
    const parsed = await readXlsxBrowser(writeXlsxBrowser(model));
    expect(diffWorkbooks(model, parsed)).toEqual([]);
  });

  it('같은 문자열은 공유 문자열 한 항목으로 저장된다', () => {
    const model: Workbook = {
      meta: {},
      sheets: [
        {
          name: 'S',
          rows: [[{ value: '중복' }, { value: '중복' }, { value: '다른 값' }]],
        },
      ],
    };
    const written = writeXlsxParts(model);
    const sst = partText(written.bytes, 'xl/sharedStrings.xml');
    expect(sst).toContain('count="3"');
    expect(sst).toContain('uniqueCount="2"');
    expect(written.sharedStrings).toBe(2);
  });
});

describe('B103 — 규모·성능', () => {
  it('2,000행 × 6열 왕복이 성립하고 시간 예산 안에 든다', async () => {
    const rows: Cell[][] = [['번호', '항목', '수량', '단가', '금액', '비고'].map((value) => ({ value }))];
    for (let index = 1; index <= 2_000; index += 1) {
      const quantity = (index % 17) + 1;
      const price = 1_000 + (index % 500);
      rows.push([
        { value: index },
        { value: `항목 ${index}` },
        { value: quantity },
        { value: price, style: { numFmt: '#,##0' } },
        { value: { formula: `C${index + 1}*D${index + 1}`, result: quantity * price } },
        { value: index % 2 === 0 ? '짝' : '홀' },
      ]);
    }
    const model: Workbook = { meta: { title: 'scale' }, sheets: [{ name: 'scale', rows }] };

    const startedAt = performance.now();
    const bytes = writeXlsxBrowser(model);
    const parsed = await readXlsxBrowser(bytes);
    const elapsed = performance.now() - startedAt;

    expect(parsed.sheets[0]?.rows).toHaveLength(2_001);
    expect(diffWorkbooks(model, parsed, { compareFormulaResults: true })).toEqual([]);
    expect(elapsed).toBeLessThan(20_000);
    console.info(`[B103] 2,001행 브라우저 왕복: ${Math.round(elapsed)} ms, ${bytes.byteLength.toLocaleString()} bytes`);
  });
});

describe('B106 — 형식 탐지 (확장자 + ZIP/OPC 내부 구조)', () => {
  it('실제 .xlsx를 통과시킨다', async () => {
    const probe = probeFormat(await fixtureBytes('browser-workbook.xlsx'), 'browser-workbook.xlsx');
    expect(probe.format).toBe('xlsx');
    expect(probe.isZip).toBe(true);
    expect(probe.hasContentTypes).toBe(true);
    expect(probe.mainPart).toBe('xl/workbook.xml');
    expect(probe.extensionMatches).toBe(true);
  });

  it('확장자가 없어도 내부 구조로 판정한다', async () => {
    const probe = probeFormat(await fixtureBytes('browser-workbook.xlsx'));
    expect(probe.format).toBe('xlsx');
    expect(probe.extension).toBeNull();
    expect(probe.extensionMatches).toBeNull();
  });

  it('ZIP이 아닌 파일을 거부한다', () => {
    const text = new TextEncoder().encode('a,b,c\n1,2,3\n');
    const probe = probeFormat(text, 'data.xlsx');
    expect(probe.format).toBe('unknown');
    expect(probe.isZip).toBe(false);
    expect(() => assertXlsx(text, 'data.xlsx')).toThrow(XlsxFormatError);
    try {
      assertXlsx(text, 'data.xlsx');
    } catch (cause) {
      expect((cause as XlsxFormatError).code).toBe('not-zip');
    }
  });

  it('OPC이지만 주 파트가 없는 ZIP을 거부한다', () => {
    const bytes = writeZip([textEntry('hello/readme.txt', 'not a document')]);
    const probe = probeFormat(bytes, 'broken.xlsx');
    expect(probe.isZip).toBe(true);
    expect(probe.hasContentTypes).toBe(false);
    expect(probe.format).toBe('zip');
    try {
      assertXlsx(bytes, 'broken.xlsx');
    } catch (cause) {
      // WO-0004B — 계약 오류 코드로 정규화(구 'not-opc').
      expect((cause as XlsxFormatError).code).toBe('INVALID_PACKAGE');
    }
  });

  it('DOCX/PPTX를 XLSX로 받아들이지 않는다', () => {
    const docxLike = writeZip([
      textEntry(
        '[Content_Types].xml',
        '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
      ),
      textEntry('word/document.xml', '<document/>'),
    ]);
    expect(probeFormat(docxLike, 'memo.docx').format).toBe('docx');
    expect(() => assertXlsx(docxLike, 'memo.docx')).toThrow(XlsxFormatError);
    // 확장자만 xlsx로 바꿔도 내부 구조가 다르면 거부한다.
    try {
      assertXlsx(docxLike, 'memo.xlsx');
    } catch (cause) {
      expect((cause as XlsxFormatError).code).toBe('not-xlsx');
    }
  });

  it('확장자와 내부 구조가 다르면 거부한다', async () => {
    const xlsx = await fixtureBytes('browser-workbook.xlsx');
    try {
      assertXlsx(xlsx, 'renamed.docx');
    } catch (cause) {
      expect((cause as XlsxFormatError).code).toBe('extension-mismatch');
    }
  });

  it('잘린 ZIP을 손상으로 판정한다', async () => {
    const bytes = await fixtureBytes('browser-workbook.xlsx');
    const truncated = bytes.slice(0, 40);
    const probe = probeFormat(truncated, 'cut.xlsx');
    expect(probe.isZip).toBe(true);
    expect(probe.format).toBe('zip');
    expect(probe.reason).toContain('손상');
  });
});
