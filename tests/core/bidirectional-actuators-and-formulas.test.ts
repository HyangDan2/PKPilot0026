import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { unzipMap, zipParts } from '@pkpilot0026/opc';
import { evaluateFormula, recalculateWorkbook, SUPPORTED_FUNCTIONS, writeXlsxBrowser } from '@pkpilot0026/xlsx';
import type { Sheet, Workbook } from '@pkpilot0026/xlsx';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';
import { describe, expect, it } from 'vitest';

import type { DocumentHostRef, HostDocument } from '../../apps/workbench/src/lib/document-host';
import { openOfficeDocument, type OfficeDocument } from '../../apps/workbench/src/lib/office';
import { runOfficeOpsWithDocument } from '../../apps/workbench/src/lib/office-edit';
import { openReference } from '../../apps/workbench/src/agent/references';
import { TOOLS, callTool, detectEmptyValues } from '../../apps/workbench/src/agent/tools';

const fixture = (rel: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../fixtures/${rel}`, import.meta.url))));

const XLSX_IMAGES = fixture('xlsx/golden/09-images.xlsx');
const PPTX_IMAGES = fixture('pptx/golden/08-images.pptx');
const PPTX_TABLE = fixture('pptx/golden/03-table.pptx');
const DOCX_IMAGE = fixture('docx/golden/04-image.docx');
const DOCX_TABLE = fixture('docx/golden/03-table.docx');

function makeOfficeHost(office: OfficeDocument): DocumentHostRef {
  const doc: HostDocument = {
    kind: office.kind,
    fileName: office.fileName,
    office,
    revision: () => office.revision(),
    execute: (id, request) => office.execute(id, request),
    ...(office.readMediaPart === undefined ? {} : { readMediaPart: (p) => office.readMediaPart!(p) }),
  };
  return {
    current: {
      active: async () => doc,
      apply: async (ops, expected) =>
        office.revision() === expected
          ? runOfficeOpsWithDocument(office, ops)
          : { ok: false, results: [], error: { code: 'STALE_REVISION', message: 'stale' } },
    },
  };
}

function makeXlsxHost(xlsx: XlsxDocument, fileName = 'template.xlsx'): DocumentHostRef {
  const doc: HostDocument = {
    kind: 'xlsx',
    fileName,
    revision: () => xlsx.revision.revision,
    execute: (functionId, request) => xlsx.execute({ functionId, request }),
    readMediaPart: (p) => xlsx.readMediaPart(p),
  };
  return {
    current: {
      active: async () => doc,
      apply: async (ops, expected) =>
        xlsx.revision.revision === expected
          ? runOfficeOpsWithDocument(
              {
                kind: 'xlsx',
                revision: () => xlsx.revision.revision,
                execute: (functionId, request, history) =>
                  xlsx.execute({ functionId, request, ...(history === undefined ? {} : { history }) }),
              },
              ops,
            )
          : { ok: false, results: [], error: { code: 'STALE_REVISION', message: 'stale' } },
    },
  };
}

/* ── 1. 확장된 XLSX 수식 엔진 ───────────────────────────────────────── */

describe('XLSX 수식 엔진 확장', () => {
  const makeGrid = (rows: (string | number | boolean | null)[][]): Workbook => ({
    meta: {},
    sheets: [
      {
        name: 'Sheet1',
        rows: rows.map((row) =>
          row.map((value) =>
            typeof value === 'string' && value.startsWith('=')
              ? { value: { formula: value.slice(1) } }
              : { value },
          ),
        ),
      } as Sheet,
    ],
  });

  const calc = (rows: (string | number | boolean | null)[][]): (string | number | boolean | null)[][] => {
    const recalc = recalculateWorkbook(makeGrid(rows));
    return recalc.sheets[0]!.rows.map((row) =>
      row.map((cell) => {
        const v = cell.value;
        if (v !== null && typeof v === 'object' && 'formula' in v) return v.result ?? null;
        return v;
      }),
    );
  };

  it('필수 함수 28종이 SUPPORTED_FUNCTIONS에 등록된다', () => {
    for (const fn of [
      'IF', 'IFERROR', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'ABS',
      'SUMIF', 'COUNTIF', 'AVERAGEIF',
      'CONCAT', 'CONCATENATE', 'LEFT', 'RIGHT', 'MID', 'LEN', 'TRIM', 'UPPER', 'LOWER',
      'VLOOKUP', 'INDEX', 'MATCH',
    ]) {
      expect(SUPPORTED_FUNCTIONS).toContain(fn);
    }
  });

  it('IF와 IFERROR는 지연 평가 및 오류 폴백을 정확히 처리한다', () => {
    const out = calc([
      [10, 0, '=IF(B1=0, 0, A1/B1)', '=IF(A1>5, "HIGH", "LOW")', '=IFERROR(A1/B1, "DIV_ERR")', '=IFERROR(A1/2, 99)'],
    ]);
    expect(out[0]).toEqual([10, 0, 0, 'HIGH', 'DIV_ERR', 5]);
  });

  it('ROUND, ROUNDUP, ROUNDDOWN, ABS를 정확히 계산한다', () => {
    const out = calc([
      ['=ROUND(3.14159, 2)', '=ROUNDUP(3.141, 2)', '=ROUNDUP(-3.141, 2)', '=ROUNDDOWN(3.149, 2)', '=ROUNDDOWN(-3.149, 2)', '=ABS(-42.5)'],
    ]);
    expect(out[0]).toEqual([3.14, 3.15, -3.15, 3.14, -3.14, 42.5]);
  });

  it('SUMIF, COUNTIF, AVERAGEIF 조건부 집계를 계산한다', () => {
    const out = calc([
      ['North', 100, '=SUMIF(A1:A4, "North", B1:B4)'],
      ['South', 250, '=COUNTIF(B1:B4, ">=200")'],
      ['North', 300, '=AVERAGEIF(A1:A4, "north", B1:B4)'],
      ['East', 150, '=COUNTIF(A1:A4, "*th")'],
    ]);
    expect(out[0]![2]).toBe(400);
    expect(out[1]![2]).toBe(2);
    expect(out[2]![2]).toBe(200);
    expect(out[3]![2]).toBe(3);
  });

  it('문자열 함수 CONCAT, CONCATENATE, LEFT, RIGHT, MID, LEN, TRIM, UPPER, LOWER를 계산한다', () => {
    const out = calc([
      ['  Hello   World  ', '=TRIM(A1)', '=LEN(B1)', '=UPPER(B1)', '=LOWER(B1)'],
      ['ABCDEF', '=LEFT(A2, 3)', '=RIGHT(A2, 2)', '=MID(A2, 2, 3)', '=CONCAT(B2, "-", C2)'],
      ['foo', 'bar', '=CONCATENATE(A3, "_", B3)', null, null],
    ]);
    expect(out[0]!.slice(1)).toEqual(['Hello World', 11, 'HELLO WORLD', 'hello world']);
    expect(out[1]!.slice(1)).toEqual(['ABC', 'EF', 'BCD', 'ABC-EF']);
    expect(out[2]![2]).toBe('foo_bar');
  });

  it('VLOOKUP, INDEX, MATCH를 정확/근사 일치와 함께 계산하고 미일치는 IFERROR로 잡힌다', () => {
    const out = calc([
      ['A100', 'Alpha', 10, '=VLOOKUP("B200", A1:C3, 3, FALSE)'],
      ['B200', 'Beta', 20, '=INDEX(B1:B3, MATCH("C300", A1:A3, 0))'],
      ['C300', 'Gamma', 30, '=IFERROR(VLOOKUP("NOPE", A1:C3, 2, FALSE), "MISSING")'],
      [0, 'D', null, '=VLOOKUP(25, C1:C3, 1, TRUE)'],
    ]);
    expect(out[0]![3]).toBe(20);
    expect(out[1]![3]).toBe('Gamma');
    expect(out[2]![3]).toBe('MISSING');
    expect(out[3]![3]).toBe(20);
  });

  it('미지원 수식은 오류를 꾸며내지 않고 기존 캐시 결과를 보존한다', () => {
    const wb: Workbook = {
      meta: {},
      sheets: [
        {
          name: 'S1',
          rows: [[{ value: { formula: 'XIRR(A1:A2, B1:B2)', result: 0.1234 } }]],
        } as Sheet,
      ],
    };
    const recalc = recalculateWorkbook(wb);
    const cell = recalc.sheets[0]!.rows[0]![0]!.value as { formula: string; result?: unknown };
    expect(cell.result).toBe(0.1234);

    const direct = evaluateFormula('XIRR(A1:A2, B1:B2)', { cellValue: () => null });
    expect(direct.ok).toBe(false);
    expect(direct.error).toBe('unsupported');
  });
});

/* ── 2. 100,000-cell XLSX 요약 성능·정확성·범주별 집계·이미지 메타 ─────── */

describe('100,000-cell XLSX summary 성능 및 정확성', () => {
  it('10,000행 × 10열(100,000셀) 시트를 500ms 이내에 요약하고 합계행 제외 + 범주별 집계를 산출한다', async () => {
    const categories = ['Alpha', 'Beta', 'Gamma', 'Delta'];
    const dataRows = 9_998; // + 1 header + 1 total row = 10,000 rows × 10 cols = 100,000 cells
    const rows: Sheet['rows'] = [
      [
        { value: 'Category' },
        { value: 'Region' },
        { value: 'Amount' },
        { value: 'Qty' },
        { value: 'C5' },
        { value: 'C6' },
        { value: 'C7' },
        { value: 'C8' },
        { value: 'C9' },
        { value: 'C10' },
      ],
    ];
    let expectedAmount = 0;
    let expectedAlphaAmount = 0;
    let expectedAlphaCount = 0;
    for (let i = 0; i < dataRows; i += 1) {
      const cat = categories[i % categories.length]!;
      const amt = (i % 100) + 1;
      const qty = (i % 5) + 1;
      expectedAmount += amt;
      if (cat === 'Alpha') {
        expectedAlphaAmount += amt;
        expectedAlphaCount += 1;
      }
      rows.push([
        { value: cat },
        { value: i % 2 === 0 ? 'KR' : 'US' },
        { value: amt },
        { value: qty },
        { value: i },
        { value: i * 2 },
        { value: i * 3 },
        { value: i * 4 },
        { value: i * 5 },
        { value: i * 6 },
      ]);
    }
    // 마지막 합계행(집계 시 제외되어야 함)
    rows.push([
      { value: 'Total' },
      { value: '' },
      { value: { formula: `SUM(C2:C${dataRows + 1})`, result: expectedAmount } },
      { value: 0 },
      { value: 0 },
      { value: 0 },
      { value: 0 },
      { value: 0 },
      { value: 0 },
      { value: 0 },
    ]);

    const bytes = writeXlsxBrowser({ meta: {}, sheets: [{ name: 'Ledger', rows }] } as Workbook);
    const refDoc = await openReference('ledger-100k.xlsx', bytes);
    const host: DocumentHostRef = { current: null };
    const refs = new Map<string, HostDocument>([['ref1', refDoc]]);

    const start = performance.now();
    const res = await callTool('office_document_read', { documentId: 'ref1', mode: 'summary' }, host, { documents: refs });
    const elapsed = performance.now() - start;

    expect(res.isError).not.toBe(true);
    expect(elapsed).toBeLessThan(500);
    const text = res.content[0]!.text;
    expect(text).toContain('10000행 × 10열, 총 100000셀');
    expect(text).toContain(`C(Amount): 숫자 ${dataRows}개, 합계=${expectedAmount}`);
    expect(text).toContain('감지된 합계/집계 행');
    expect(text).toContain('범주별 집계 — A(Category) (고유 4개)');
    expect(text).toContain(`Alpha (${expectedAlphaCount}건): C(Amount)=${expectedAlphaAmount}`);
  });

  it('임베디드 이미지가 포함된 XLSX의 summary에서 partName·MIME·앵커 메타를 노출한다', async () => {
    const refDoc = await openReference('09-images.xlsx', XLSX_IMAGES);
    const res = await callTool(
      'office_document_read',
      { documentId: 'ref1', mode: 'summary' },
      { current: null },
      { documents: new Map([['ref1', refDoc]]) },
    );
    expect(res.isError).not.toBe(true);
    const text = res.content[0]!.text;
    expect(text).toContain('[이미지/도형]');
    expect(text).toContain('part=xl/media/image1.png');
    expect(text).toContain('image/png');
    expect(text).toContain('@');
  });
});

/* ── 3. 정방향·역방향 양방향 교차 문서 결정적 액추에이터 E2E ──────────── */

describe('양방향 교차 문서 결정적 액추에이터', () => {
  it('MCP 4개 도구 스키마 크기가 16,000바이트 미만이고 신규 액추에이터가 describe에 노출된다', async () => {
    expect(TOOLS.length).toBe(4);
    expect(JSON.stringify(TOOLS).length).toBeLessThan(16_000);

    const res = await callTool(
      'office_function_describe',
      { functionIds: ['xlsx.range.fill', 'pptx.template.fill', 'pptx.table.fillRows', 'office.media.copy'] },
      { current: null },
      { documents: new Map() },
    );
    expect(res.isError).not.toBe(true);
    const described = JSON.parse(res.content[0]!.text) as { functionId: string; request: Record<string, unknown> }[];
    expect(described.map((d) => d.functionId)).toEqual([
      'xlsx.range.fill',
      'pptx.template.fill',
      'pptx.table.fillRows',
      'office.media.copy',
    ]);
    expect(JSON.stringify(described[1]!.request)).toContain('slideNumber');
  });

  it('정방향 E2E: XLSX(이미지 포함) + DOCX → 1페이지 PPTX 템플릿(template.fill + table.fillRows + media.copy) 및 1회 Undo', async () => {
    // 08-images.pptx(그림 포함)의 1번 슬라이드에 {{제목}} 텍스트 상자와 03-table.pptx의 표를 결합한 1페이지 템플릿 생성
    const imgParts = unzipMap(PPTX_IMAGES);
    const tblParts = unzipMap(PPTX_TABLE);
    const tblSlideXml = new TextDecoder().decode(tblParts.get('ppt/slides/slide1.xml')!);
    const tblFrameMatch = /<p:graphicFrame[\s\S]*?<\/p:graphicFrame>/.exec(tblSlideXml);
    expect(tblFrameMatch).not.toBeNull();

    // 표 도형 id를 고유값(999)으로 바꿔 충돌 방지
    const tableXml = tblFrameMatch![0].replace(/<p:cNvPr\b([^>]*)\bid="[^"]+"/, '<p:cNvPr$1id="999"');
    const slide1Xml = new TextDecoder().decode(imgParts.get('ppt/slides/slide1.xml')!);
    const tokenShapeXml = `<p:sp><p:nvSpPr><p:cNvPr id="998" name="TokenTitle"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="274320"/><a:ext cx="4572000" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{{</a:t></a:r><a:r><a:t>title</a:t></a:r><a:r><a:t>}}</a:t></a:r></a:p></p:txBody></p:sp>`;
    const mergedSlide1 = slide1Xml.replace('</p:spTree>', `${tokenShapeXml}${tableXml}</p:spTree>`);
    imgParts.set('ppt/slides/slide1.xml', new TextEncoder().encode(mergedSlide1));
    const templatePptxBytes = zipParts([...imgParts].map(([name, data]) => ({ name, data })));

    const pptxOffice = await openOfficeDocument(templatePptxBytes, 'report-template.pptx', 'pptx');
    const host = makeOfficeHost(pptxOffice);
    const refXlsx = await openReference('source-data.xlsx', XLSX_IMAGES);
    const refDocx = await openReference('source-notes.docx', DOCX_TABLE);
    const refs = new Map<string, HostDocument>([
      ['ref1', refXlsx],
      ['ref2', refDocx],
    ]);

    // 읽기 단계: PPTX의 토큰, 표 ref, 그림 파트 확인
    const pptxRead = await callTool('office_document_read', { documentId: 'screen' }, host, { documents: refs });
    expect(pptxRead.isError).not.toBe(true);
    const pptxText = pptxRead.content[0]!.text;
    expect(pptxText).toContain('[채울 칸] {{title}}×1');
    const tableRefMatch = /shapeId=999 ref=(pkref1:\S+)/.exec(pptxText);
    expect(tableRefMatch).not.toBeNull();
    const tableRef = tableRefMatch![1]!;

    const beforeDigest = pptxOffice.contentDigest();
    const srcMedia = await refXlsx.readMediaPart!('xl/media/image1.png');
    expect(srcMedia.ok).toBe(true);

    // 단일 승인 트랜잭션으로 template.fill + table.fillRows + media.copy 실행
    const applyRes = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: pptxOffice.revision(),
        changes: [
          { functionId: 'pptx.template.fill', request: { slideNumber: 1, values: { title: 'Q4 Executive Summary' } } },
          {
            functionId: 'pptx.table.fillRows',
            request: {
              ref: tableRef,
              startRow: 1,
              rows: [
                ['Alpha', '1200'],
                ['Beta', '950'],
                ['Gamma', '780'],
                ['Delta', '640'],
              ],
            },
          },
          {
            functionId: 'office.media.copy',
            request: {
              sourceDocumentId: 'ref1',
              sourcePartName: 'xl/media/image1.png',
              targetPartName: 'ppt/media/image1.png',
            },
          },
        ],
      },
      host,
      { documents: refs },
    );

    expect(applyRes.isError, applyRes.content[0]!.text).not.toBe(true);

    const afterRead = (await callTool('office_document_read', { documentId: 'screen' }, host, { documents: refs })).content[0]!.text;
    expect(afterRead).toContain('Q4 Executive Summary');
    expect(afterRead).toContain('Alpha');
    expect(afterRead).toContain('Delta');
    expect(afterRead).toContain('640');

    // 이미지 바이트가 ref1의 PNG와 정확히 일치하는지 확인
    const copiedMedia = await pptxOffice.readMediaPart!('ppt/media/image1.png');
    expect(copiedMedia.ok).toBe(true);
    if (copiedMedia.ok && srcMedia.ok) {
      expect(copiedMedia.value.dataBase64).toBe(srcMedia.value.dataBase64);
    }

    // 단일 Undo로 3개 변경 모두 원자적으로 원복
    await pptxOffice.execute('pptx.history.undo', {});
    expect(pptxOffice.contentDigest()).toBe(beforeDigest);

    // MIME 불일치(JPEG → PNG 대상) 거부 확인
    const refPptxImg = await openReference('imgs.pptx', PPTX_IMAGES);
    refs.set('ref3', refPptxImg);
    const mismatch = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: pptxOffice.revision(),
        changes: [
          {
            functionId: 'office.media.copy',
            request: {
              sourceDocumentId: 'ref3',
              sourcePartName: 'ppt/media/image2.jpg',
              targetPartName: 'ppt/media/image1.png',
            },
          },
        ],
      },
      host,
      { documents: refs },
    );
    expect(mismatch.isError).toBe(true);
    expect(pptxOffice.contentDigest()).toBe(beforeDigest);
  });

  it('역방향 E2E (PPTX → XLSX): xlsx.range.fill로 2D 데이터·수식 기록 및 자동 재계산 + 1회 Undo', async () => {
    const xlsx = XlsxDocument.open(writeXlsxBrowser({ meta: {}, sheets: [{ name: 'Summary', rows: [] }] } as Workbook));
    const host = makeXlsxHost(xlsx, 'summary-template.xlsx');
    const refPptx = await openReference('deck.pptx', PPTX_TABLE);
    const refs = new Map<string, HostDocument>([['ref1', refPptx]]);

    const beforeRev = xlsx.revision.revision;
    const applyRes = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: beforeRev,
        changes: [
          {
            functionId: 'xlsx.range.fill',
            request: {
              sheet: 'Summary',
              startCell: 'A1',
              values: [
                ['Item', 'Revenue', 'Status'],
                ['North', 1200, '=IF(B2>=1000, "PASS", "CHECK")'],
                ['South', 800, '=IF(B3>=1000, "PASS", "CHECK")'],
                ['Total', '=SUM(B2:B3)', '=COUNTIF(C2:C3, "PASS")'],
              ],
            },
          },
        ],
      },
      host,
      { documents: refs },
    );

    expect(applyRes.isError, applyRes.content[0]!.text).not.toBe(true);

    const readAfter = (await callTool('office_document_read', { documentId: 'screen' }, host, { documents: refs })).content[0]!.text;
    expect(readAfter).toContain('A2=North | B2=1200 | C2==IF(B2>=1000, "PASS", "CHECK") → PASS');
    expect(readAfter).toContain('A3=South | B3=800 | C3==IF(B3>=1000, "PASS", "CHECK") → CHECK');
    expect(readAfter).toContain('A4=Total | B4==SUM(B2:B3) → 2000 | C4==COUNTIF(C2:C3, "PASS") → 1');

    // detectEmptyValues 확인
    const warnings = detectEmptyValues([
      { functionId: 'xlsx.range.fill', request: { sheet: 'Summary', startCell: 'A1', values: [['x', null, '']] } },
      { functionId: 'pptx.template.fill', request: { values: { k: '  ' } } },
      { functionId: 'pptx.table.fillRows', request: { ref: 'r', rows: [['ok', '']] } },
    ]);
    expect(warnings.map((w) => `${w.functionId}:${w.field}`)).toEqual([
      'xlsx.range.fill:values[0][1]',
      'xlsx.range.fill:values[0][2]',
      'pptx.template.fill:values.k',
      'pptx.table.fillRows:rows[0][1]',
    ]);

    // 1회 Undo로 원복
    await xlsx.execute({ functionId: 'xlsx.history.undo', request: {} });
    const afterUndo = (await callTool('office_document_read', { documentId: 'screen' }, host, { documents: refs })).content[0]!.text;
    expect(afterUndo).not.toContain('North');
  });

  it('역방향 E2E (PPTX → DOCX): docx.template.fill + docx.table.fillRows + office.media.copy 단일 트랜잭션 및 1회 Undo', async () => {
    // 04-image.docx(PNG 포함)에 {{title}} 문단과 2열 표를 결합한 DOCX 템플릿 생성
    const docxParts = unzipMap(DOCX_IMAGE);
    const bodyXml = new TextDecoder().decode(docxParts.get('word/document.xml')!);
    const cell = (t: string) => `<w:tc><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
    const tbl = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid><w:tr>${cell('항목')}${cell('값')}</w:tr><w:tr>${cell('')}${cell('')}</w:tr></w:tbl>`;
    const heading = `<w:p><w:r><w:t>{{title}}</w:t></w:r></w:p>`;
    const updatedBody = bodyXml.replace('<w:body>', `<w:body>${heading}${tbl}`);
    docxParts.set('word/document.xml', new TextEncoder().encode(updatedBody));
    const templateDocxBytes = zipParts([...docxParts].map(([name, data]) => ({ name, data })));

    const docxOffice = await openOfficeDocument(templateDocxBytes, 'summary-report.docx', 'docx');
    const host = makeOfficeHost(docxOffice);

    // 원본 PPTX(이미지 포함 — 08-images.pptx의 image3.png는 1703B로 04-image.docx의 image1.png 1917B와 다름)
    const refPptx = await openReference('presentation.pptx', PPTX_IMAGES);
    const refs = new Map<string, HostDocument>([['ref1', refPptx]]);

    const beforeDigest = docxOffice.contentDigest();
    const srcMedia = await refPptx.readMediaPart!('ppt/media/image3.png');
    expect(srcMedia.ok).toBe(true);

    const applyRes = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: docxOffice.revision(),
        changes: [
          { functionId: 'docx.template.fill', request: { values: { title: 'Deck Summary Report' }, missing: 'fail' } },
          {
            functionId: 'docx.table.fillRows',
            request: {
              table: 0,
              row: 1,
              rows: [
                ['Slide 1', 'Overview'],
                ['Slide 2', 'Metrics'],
              ],
            },
          },
          {
            functionId: 'office.media.copy',
            request: {
              sourceDocumentId: 'ref1',
              sourcePartName: 'ppt/media/image3.png',
              targetPartName: 'word/media/image1.png',
            },
          },
        ],
      },
      host,
      { documents: refs },
    );

    expect(applyRes.isError, applyRes.content[0]!.text).not.toBe(true);

    const afterRead = (await callTool('office_document_read', { documentId: 'screen' }, host, { documents: refs })).content[0]!.text;
    expect(afterRead).toContain('Deck Summary Report');
    expect(afterRead).toContain('r1c0=Slide 1 | r1c1=Overview');
    expect(afterRead).toContain('r2c0=Slide 2 | r2c1=Metrics');

    const copiedMedia = await docxOffice.readMediaPart!('word/media/image1.png');
    expect(copiedMedia.ok).toBe(true);
    if (copiedMedia.ok && srcMedia.ok) {
      expect(copiedMedia.value.dataBase64).toBe(srcMedia.value.dataBase64);
    }

    // 단일 Undo로 전체 원복
    await docxOffice.execute('docx.history.undo', {});
    expect(docxOffice.contentDigest()).toBe(beforeDigest);
  });
});
