/**
 * R1.1 B — XLSX Contract v1.1.0 17함수·외과 경로·표 머리글 동기화 테스트.
 *
 * 다루는 것:
 *  - 카탈로그 20함수·manifest 검증(물질화·digest)
 *  - `xlsx.range.set/clear/style/merge/unmerge` (병합 슬레이브 skip·No-op·수식 정규화·한도)
 *  - `xlsx.cell.set` 외과 경로 정렬(sharedStrings 바이트 불변·비대상 시트 보존·inlineStr)
 *  - `xl/calcChain.xml` 제거 + `fullCalcOnLoad="1"` + `meta.unsupported {feature:'calcChain'}`
 *  - 표(table) 머리글 동기화(빈 값·중복 `ColumnN` 보정·비교차 시 바이트 불변·재개방)
 *  - `xlsx.history.*`·`xlsx.transaction.*`·`xlsx.batch.execute`
 */
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { CONTRACT_VERSION } from '@pkpilot0026/contracts';
import { writeXlsxBrowser } from '../src/browser/writer.js';
import { XlsxDocument } from '../src/session.js';
import { XLSX_CATALOG_FUNCTION_IDS, XLSX_FUNCTION_IDS, XLSX_FUNCTIONS } from '../src/schemas.js';
import { XLSX_MANIFEST, validateXlsxManifest } from '../src/manifest.js';
import { listTables } from '../src/browser/objects.js';
import { openWorkbookPackage } from '../src/browser/package.js';

const here = dirname(fileURLToPath(import.meta.url));
const fixturePath = (name: string): string => resolve(here, '../../../fixtures/xlsx', name);
const fixtureBytes = (name: string): Uint8Array => new Uint8Array(readFileSync(fixturePath(name)));
const golden = (name: string): Uint8Array => fixtureBytes(`golden/${name}`);

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let index = 0; index < a.length; index += 1) if (a[index] !== b[index]) return false;
  return true;
}

async function exportAndReopen(doc: XlsxDocument): Promise<{ bytes: Uint8Array; z: Record<string, Uint8Array>; reopened: XlsxDocument }> {
  const bytes = await doc.export();
  const z = unzipSync(bytes) as Record<string, Uint8Array>;
  return { bytes, z, reopened: XlsxDocument.open(bytes) };
}

/* ── 카탈로그 · manifest ──────────────────────────────────────────── */

describe('R1.1/R1.2/R1.3 XLSX 카탈로그·manifest (25함수)', () => {
  it('카탈로그는 27함수(기존 3 + R1.1 신규 17 + R1.2 styles.compact 1 + R1.3 행·열 4 + 이미지 2)이고 스키마 ID가 중복·접두 위반 없이 물질화된다', () => {
    expect(XLSX_FUNCTIONS).toHaveLength(27);
    expect(XLSX_CATALOG_FUNCTION_IDS).toHaveLength(27);
    expect(new Set(XLSX_CATALOG_FUNCTION_IDS).size).toBe(27);
    expect(XLSX_CATALOG_FUNCTION_IDS.every((id) => id.startsWith('xlsx.'))).toBe(true);
    const validation = validateXlsxManifest();
    expect(validation.violations).toEqual([]);
    expect(validation.ok).toBe(true);
    expect(XLSX_MANIFEST.functions).toHaveLength(27);
    expect(XLSX_MANIFEST.contractVersion).toBe(CONTRACT_VERSION);
    for (const entry of XLSX_MANIFEST.functions) {
      expect(entry.input.materialized, entry.functionId).toBe(true);
      expect(entry.output.schemaId, entry.functionId).toBe(`${entry.functionId}/output@1`);
      expect(entry.output.materialized, entry.functionId).toBe(true);
      expect(entry.outputKind, entry.functionId).toBe('execution-result');
      expect(entry.preservation, entry.functionId).toBe('part-preserving');
      expect(entry.evidence.length, entry.functionId).toBeGreaterThan(0);
      expect(entry.errorCodes.length, entry.functionId).toBeGreaterThan(0);
    }
  });

  it('XLSX_FUNCTION_IDS는 R1.0 계약(v1.0.0) 동안 기존 3함수만 노출한다(전환 게이트)', () => {
    if ((CONTRACT_VERSION as string) === '1.0.0') {
      expect([...XLSX_FUNCTION_IDS]).toEqual(['xlsx.sheet.list', 'xlsx.sheet.read', 'xlsx.cell.set']);
    } else {
      expect([...XLSX_FUNCTION_IDS]).toEqual([...XLSX_CATALOG_FUNCTION_IDS]);
    }
  });

  it('모르는 함수는 UNSUPPORTED_FEATURE 실패 봉투', async () => {
    const doc = XlsxDocument.open(fixtureBytes('browser-workbook.xlsx'), { documentId: 'cat' });
    const result = await doc.execute({ functionId: 'xlsx.nope', request: {} });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('UNSUPPORTED_FEATURE');
  });
});

/* ── xlsx.range.set / clear / style ───────────────────────────────── */

describe('xlsx.range.set / clear / style', () => {
  it('range.set — 값·수식 정규화·캐시, 기존 서식 유지, 비대상 시트·sharedStrings 바이트 보존', async () => {
    const input = fixtureBytes('browser-workbook.xlsx');
    const before = unzipSync(input) as Record<string, Uint8Array>;
    const doc = XlsxDocument.open(input, { documentId: 'range-set' });
    const headerStyle = doc.model().sheets[0]?.rows[1]?.[0]?.style;
    expect(headerStyle).toBeDefined();

    const result = await doc.execute<{
      sheet: string;
      range: string;
      rows: number;
      cols: number;
      cells: number;
      skipped: number;
    }>({
      functionId: 'xlsx.range.set',
      request: {
        sheet: '요약',
        range: 'a2:b3',
        values: [
          [{ kind: 'string', value: '범위값' }, { kind: 'number', value: 7 }],
          [{ kind: 'boolean', value: true }, { kind: 'formula', formula: '=B2*2', result: { kind: 'number', value: 14 } }],
        ],
      },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value).toEqual({ sheet: '요약', range: 'A2:B3', rows: 2, cols: 2, cells: 4, skipped: 0 });
    expect(result.meta.changedParts).toEqual(['xl/worksheets/sheet1.xml']);

    const { z, reopened } = await exportAndReopen(doc);
    // 비대상 시트(`메모`)와 sharedStrings는 바이트 동일 — R1.0 결함(밀림) 재현 불가.
    expect(sameBytes(before['xl/worksheets/sheet2.xml'] as Uint8Array, z['xl/worksheets/sheet2.xml'] as Uint8Array)).toBe(true);
    expect(sameBytes(before['xl/sharedStrings.xml'] as Uint8Array, z['xl/sharedStrings.xml'] as Uint8Array)).toBe(true);
    expect(sameBytes(before['xl/styles.xml'] as Uint8Array, z['xl/styles.xml'] as Uint8Array)).toBe(true);

    // 다시 쓴 시트는 inlineStr(공유 문자열 인덱스를 건드리지 않는다).
    expect(strFromU8(z['xl/worksheets/sheet1.xml'] as Uint8Array)).toContain('t="inlineStr"');
    const sheet1 = reopened.model().sheets[0];
    expect(sheet1?.rows[1]?.[0]?.value).toBe('범위값');
    expect(sheet1?.rows[1]?.[0]?.style).toEqual(headerStyle);
    expect(sheet1?.rows[2]?.[1]?.value).toEqual({ formula: 'B2*2', result: 14 });
    // 다른 시트의 문자열이 어긋나지 않는다(재개방).
    expect(reopened.model().sheets[1]?.rows[0]?.[0]?.value).toBe('번호');
    expect(reopened.model().sheets[1]?.rows[1]?.[0]?.value).toBe(1);
  });

  it('range.set — 크기 불일치 INVALID_REQUEST, 같은 값 No-op, 없는 시트 TARGET_NOT_FOUND', async () => {
    const doc = XlsxDocument.open(fixtureBytes('browser-workbook.xlsx'), { documentId: 'range-err' });
    const before = doc.revision.revision;

    const mismatch = await doc.execute({
      functionId: 'xlsx.range.set',
      request: { sheet: '요약', range: 'A2:B3', values: [[{ kind: 'number', value: 1 }]] },
    });
    expect(mismatch.ok).toBe(false);
    if (!mismatch.ok) expect(mismatch.error.code).toBe('INVALID_REQUEST');
    expect(doc.revision.revision).toBe(before);

    const current = doc.model().sheets[0]?.rows[1]?.[0]?.value;
    const noop = await doc.execute<{ cells: number; skipped: number }>({
      functionId: 'xlsx.range.set',
      request: { sheet: '요약', range: 'A2', values: [[toOffice(current)]] },
    });
    expect(noop.ok).toBe(true);
    if (noop.ok) {
      expect(noop.value.cells).toBe(0);
      expect(noop.meta.changedParts).toEqual([]);
    }
    expect(doc.revision.revision).toBe(before);

    const missing = await doc.execute({
      functionId: 'xlsx.range.set',
      request: { sheet: '없음', range: 'A1', values: [[{ kind: 'number', value: 1 }]] },
    });
    expect(missing.ok).toBe(false);
    if (!missing.ok) expect(missing.error.code).toBe('TARGET_NOT_FOUND');
  });

  it('range.set — error 값 UNSUPPORTED_VALUE, 100,000셀 초과 LIMIT_EXCEEDED, 1MiB 초과 INVALID_REQUEST', async () => {
    const doc = XlsxDocument.open(fixtureBytes('browser-workbook.xlsx'), { documentId: 'range-limit' });

    const errorValue = await doc.execute({
      functionId: 'xlsx.range.set',
      request: { sheet: '요약', range: 'A2', values: [[{ kind: 'error', value: '#N/A' }]] },
    });
    expect(errorValue.ok).toBe(false);
    if (!errorValue.ok) expect(errorValue.error.code).toBe('UNSUPPORTED_VALUE');

    const tooMany = await doc.execute({
      functionId: 'xlsx.range.set',
      request: { sheet: '요약', range: 'A1:CZ1000', values: [[{ kind: 'empty' }]] },
    });
    expect(tooMany.ok).toBe(false);
    if (!tooMany.ok) expect(tooMany.error.code).toBe('LIMIT_EXCEEDED');

    const huge = 'x'.repeat(1024 * 1024 + 10);
    const payload = await doc.execute({
      functionId: 'xlsx.range.set',
      request: { sheet: '요약', range: 'A2', values: [[{ kind: 'string', value: huge }]] },
    });
    expect(payload.ok).toBe(false);
    if (!payload.ok) expect(payload.error.code).toBe('INVALID_REQUEST');
  });

  it('range.set — 병합 슬레이브는 건너뛰고 skipped로 센다(오류 아님, 병합 유지)', async () => {
    // browser-workbook 요약 시트에는 A1:D1 병합이 있다.
    const doc = XlsxDocument.open(fixtureBytes('browser-workbook.xlsx'), { documentId: 'range-merge-skip' });
    const result = await doc.execute<{ cells: number; skipped: number }>({
      functionId: 'xlsx.range.set',
      request: {
        sheet: '요약',
        range: 'A1:B1',
        values: [[{ kind: 'string', value: '새 머리글' }, { kind: 'string', value: '무시됨' }]],
      },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.cells).toBe(1);
    expect(result.value.skipped).toBe(1);
    const reopened = XlsxDocument.open(await doc.export());
    expect(reopened.model().sheets[0]?.merges).toContain('A1:D1');
    expect(reopened.model().sheets[0]?.rows[0]?.[0]?.value).toBe('새 머리글');
    expect(reopened.model().sheets[0]?.rows[0]?.[1]?.value ?? null).toBeNull();
  });

  it('range.clear — contents(값만)·styles(서식만)·all(값+서식), No-op, 슬레이브 skip', async () => {
    const doc = XlsxDocument.open(fixtureBytes('browser-workbook.xlsx'), { documentId: 'range-clear' });
    const originalStyle = doc.model().sheets[0]?.rows[1]?.[0]?.style;
    const originalA1 = doc.model().sheets[0]?.rows[0]?.[0]?.value;
    expect(originalStyle).toBeDefined();
    expect(originalA1).toBeDefined();

    const contents = await doc.execute<{ cells: number; skipped: number }>({
      functionId: 'xlsx.range.clear',
      request: { sheet: '요약', range: 'A2', what: 'contents' },
    });
    expect(contents.ok).toBe(true);
    if (!contents.ok) return;
    expect(contents.value.cells).toBe(1);
    // 값만 지움 — 서식 유지.
    expect(doc.model().sheets[0]?.rows[1]?.[0]?.value).toBeNull();
    expect(doc.model().sheets[0]?.rows[1]?.[0]?.style).toEqual(originalStyle);

    // 이미 빈 셀 → No-op.
    const emptyAgain = await doc.execute<{ cells: number }>({
      functionId: 'xlsx.range.clear',
      request: { sheet: '요약', range: 'A2', what: 'contents' },
    });
    expect(emptyAgain.ok).toBe(true);
    if (emptyAgain.ok) {
      expect(emptyAgain.value.cells).toBe(0);
      expect(emptyAgain.meta.changedParts).toEqual([]);
    }

    // styles: 값은 남기고 서식 제거. B2(항목)는 문자열 값 + 서식(있다면).
    const styled = await doc.execute<{ cells: number; skipped: number }>(
      { functionId: 'xlsx.range.clear', request: { sheet: '요약', range: 'A1:D1', what: 'styles' } },
    );
    expect(styled.ok).toBe(true);
    if (styled.ok) expect(styled.value.skipped).toBe(3); // A1 앵커 외 슬레이브 3개
    expect(doc.model().sheets[0]?.rows[0]?.[0]?.value).toBe(originalA1);
    expect(doc.model().sheets[0]?.rows[0]?.[0]?.style).toBeUndefined();

    const all = await doc.execute<{ cells: number }>({
      functionId: 'xlsx.range.clear',
      request: { sheet: '요약', range: 'B2', what: 'all' },
    });
    expect(all.ok).toBe(true);
    expect(doc.model().sheets[0]?.rows[1]?.[1]?.value ?? null).toBeNull();
    expect(doc.model().sheets[0]?.rows[1]?.[1]?.style).toBeUndefined();
  });

  it('range.style — CellStylePatch 7필드 parity(null/general 해제), 추가 필드 거부, 같은 패치는 No-op', async () => {
    const doc = XlsxDocument.open(fixtureBytes('browser-workbook.xlsx'), { documentId: 'range-style' });
    const beforeStylesXml = unzipSync(await doc.export())['xl/styles.xml'] as Uint8Array;

    const styled = await doc.execute<{ cells: number; skipped: number }>({
      functionId: 'xlsx.range.style',
      request: {
        sheet: '요약',
        range: 'B3:B4',
        style: { bold: true, italic: true, underline: true, color: '#112233', fill: '#FFEEDD', numFmt: '0.00', align: 'center' },
      },
    });
    expect(styled.ok).toBe(true);
    if (!styled.ok) return;
    expect(styled.value).toEqual({ sheet: '요약', range: 'B3:B4', cells: 2, skipped: 0 });
    expect(styled.meta.changedParts).toEqual(['xl/styles.xml', 'xl/worksheets/sheet1.xml']);
    const style = doc.model().sheets[0]?.rows[2]?.[1]?.style;
    expect(style).toEqual({ bold: true, italic: true, underline: true, color: '#112233', fill: '#FFEEDD', numFmt: '0.00', align: 'center' });

    // 같은 패치 반복 → No-op(changedParts 빈 배열).
    const same = await doc.execute<{ cells: number }>({
      functionId: 'xlsx.range.style',
      request: { sheet: '요약', range: 'B3:B4', style: { bold: true } },
    });
    expect(same.ok).toBe(true);
    if (same.ok) {
      expect(same.value.cells).toBe(0);
      expect(same.meta.changedParts).toEqual([]);
    }

    // `general`은 정렬 해제(null과 같은 의미).
    const general = await doc.execute({
      functionId: 'xlsx.range.style',
      request: { sheet: '요약', range: 'B3:B4', style: { align: 'general' } },
    });
    expect(general.ok).toBe(true);
    expect(doc.model().sheets[0]?.rows[2]?.[1]?.style?.align).toBeUndefined();

    // 7필드 밖(글꼴 이름)은 스키마 단계에서 거부.
    const extra = await doc.execute({
      functionId: 'xlsx.range.style',
      request: { sheet: '요약', range: 'B3', style: { fontName: 'Arial' } },
    });
    expect(extra.ok).toBe(false);
    if (!extra.ok) expect(extra.error.code).toBe('INVALID_REQUEST');

    // 기존 styles.xml은 append-only — 원본 `<cellXfs>`의 xf 목록이 새 파일의 접두 그대로 남는다(기존 `s="N"` 불변).
    const afterStylesXml = unzipSync(await doc.export())['xl/styles.xml'] as Uint8Array;
    const xfsInner = (xml: string): string => /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml)?.[1] ?? '';
    const beforeInner = xfsInner(strFromU8(beforeStylesXml));
    const afterInner = xfsInner(strFromU8(afterStylesXml));
    expect(beforeInner.length).toBeGreaterThan(0);
    expect(afterInner.startsWith(beforeInner)).toBe(true);
    expect(afterInner.length).toBeGreaterThan(beforeInner.length);
  });

  it('range.merge / unmerge — 단일 셀·겹침 INVALID_REQUEST, 없는 병합은 No-op', async () => {
    const doc = XlsxDocument.open(fixtureBytes('golden/04-merges.xlsx'), { documentId: 'merge' });
    const sheetName = doc.model().sheets[0]?.name as string;

    const single = await doc.execute({ functionId: 'xlsx.range.merge', request: { sheet: sheetName, range: 'J1' } });
    expect(single.ok).toBe(false);
    if (!single.ok) expect(single.error.code).toBe('INVALID_REQUEST');

    const merged = await doc.execute<{ range: string; merges: string[] }>({
      functionId: 'xlsx.range.merge',
      request: { sheet: sheetName, range: 'K5:L6' },
    });
    expect(merged.ok).toBe(true);
    if (merged.ok) {
      expect(merged.value.merges).toContain('K5:L6');
      expect(doc.model().sheets[0]?.merges).toContain('K5:L6');
    }

    const overlap = await doc.execute({
      functionId: 'xlsx.range.merge',
      request: { sheet: sheetName, range: 'L6:M7' },
    });
    expect(overlap.ok).toBe(false);
    if (!overlap.ok) expect(overlap.error.code).toBe('INVALID_REQUEST');

    const baseMerges = [...(doc.model().sheets[0]?.merges ?? [])];
    const none = await doc.execute<{ removed: string[]; merges: string[] }>({
      functionId: 'xlsx.range.unmerge',
      request: { sheet: sheetName, range: 'Z100' },
    });
    expect(none.ok).toBe(true);
    if (none.ok) {
      expect(none.value.removed).toEqual([]);
      expect(none.value.merges).toEqual(baseMerges);
      expect(none.meta.changedParts).toEqual([]);
    }

    const unmerged = await doc.execute<{ removed: string[]; merges: string[] }>({
      functionId: 'xlsx.range.unmerge',
      request: { sheet: sheetName, range: 'K5' },
    });
    expect(unmerged.ok).toBe(true);
    if (unmerged.ok) {
      expect(unmerged.value.removed).toEqual(['K5:L6']);
      expect(unmerged.value.merges).not.toContain('K5:L6');
    }
  });
});

/* ── calcChain · 외과 경로 ────────────────────────────────────────── */

describe('calcChain 제거 + fullCalcOnLoad + meta.unsupported', () => {
  function formulasWithCalcChain(): Uint8Array {
    const z = unzipSync(golden('02-formulas.xlsx')) as Record<string, Uint8Array>;
    z['xl/workbook.xml'] = strToU8(
      strFromU8(z['xl/workbook.xml'] as Uint8Array).replace('fullCalcOnLoad="1"', 'fullCalcOnLoad="0"'),
    );
    z['xl/calcChain.xml'] = strToU8(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="C2" i="1"/></calcChain>',
    );
    z['xl/_rels/workbook.xml.rels'] = strToU8(
      strFromU8(z['xl/_rels/workbook.xml.rels'] as Uint8Array).replace(
        '</Relationships>',
        '<Relationship Id="rIdCalc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>',
      ),
    );
    z['[Content_Types].xml'] = strToU8(
      strFromU8(z['[Content_Types].xml'] as Uint8Array).replace(
        '</Types>',
        '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>',
      ),
    );
    return zipSync(z as never);
  }

  it('수식 시트를 편집하면 calcChain.xml을 제거하고 fullCalcOnLoad="1"을 보장하며 보고한다', async () => {
    const doc = XlsxDocument.open(formulasWithCalcChain(), { documentId: 'calc' });
    const sheetName = doc.model().sheets[0]?.name as string;
    const result = await doc.execute({
      functionId: 'xlsx.range.set',
      request: { sheet: sheetName, range: 'A1', values: [[{ kind: 'number', value: 9 }]] },
    });
    expect(result.ok).toBe(true);
    expect(result.meta.changedParts).toContain('xl/calcChain.xml');
    expect(result.meta.changedParts).toContain('xl/_rels/workbook.xml.rels');
    expect(result.meta.changedParts).toContain('[Content_Types].xml');
    expect(result.meta.changedParts).toContain('xl/workbook.xml');
    const calc = result.meta.unsupported.find((entry) => entry.feature === 'calcChain');
    expect(calc).toBeDefined();
    expect(calc?.action).toBe('ignored');
    expect(calc?.partName).toBe('xl/calcChain.xml');

    const { z } = await exportAndReopen(doc);
    expect(z['xl/calcChain.xml']).toBeUndefined();
    expect(strFromU8(z['xl/workbook.xml'] as Uint8Array)).toContain('fullCalcOnLoad="1"');
    expect(strFromU8(z['[Content_Types].xml'] as Uint8Array)).not.toContain('/xl/calcChain.xml');
  });
});

/* ── 표 머리글 동기화 (Acting PO 판정 2번) ─────────────────────────── */

describe('표(table) 머리글 동기화', () => {
  function tableColumnNames(bytes: Uint8Array): string[] {
    const pkg = openWorkbookPackage(bytes, 't.xlsx');
    return listTables(pkg)[0]?.columns ? [...(listTables(pkg)[0]?.columns ?? [])] : [];
  }

  it('range.set이 머리글 셀을 바꾸면 tableColumn@name을 동기화하고 changedParts에 표 파트를 포함한다(빈 값·중복 → ColumnN)', async () => {
    const input = golden('06-table.xlsx');
    const doc = XlsxDocument.open(input, { documentId: 'table-sync' });
    expect(tableColumnNames(input)).toEqual(['지역', '매출', '비용', '이익']);

    // B1 → '매출액', C1 → 빈 문자열(Column3 보정).
    const result = await doc.execute({
      functionId: 'xlsx.range.set',
      request: {
        sheet: '표',
        range: 'B1:C1',
        values: [[{ kind: 'string', value: '매출액' }, { kind: 'string', value: '' }]],
      },
    });
    expect(result.ok).toBe(true);
    expect(result.meta.changedParts).toContain('xl/tables/table1.xml');
    expect(result.meta.changedParts).toContain('xl/worksheets/sheet1.xml');

    const { bytes, z, reopened } = await exportAndReopen(doc);
    expect(tableColumnNames(bytes)).toEqual(['지역', '매출액', 'Column3', '이익']);
    expect(strFromU8(z['xl/tables/table1.xml'] as Uint8Array)).toContain('name="Column3"');
    // 재개방: 머리글 셀 값과 표 열 이름이 일치한다.
    expect(reopened.model().sheets[0]?.rows[0]?.slice(0, 4).map((cell) => cell.value)).toEqual(['지역', '매출액', '', '이익']);
    // autoFilter·style 등 나머지 표 XML은 보존된다.
    expect(strFromU8(z['xl/tables/table1.xml'] as Uint8Array)).toContain('ref="A1:D6"');
    expect(strFromU8(z['xl/tables/table1.xml'] as Uint8Array)).toContain('TableStyleMedium2');
  });

  it('중복 머리글은 ColumnN으로 결정 보정한다', async () => {
    const doc = XlsxDocument.open(golden('06-table.xlsx'), { documentId: 'table-dup' });
    const result = await doc.execute({
      functionId: 'xlsx.range.set',
      request: {
        sheet: '표',
        range: 'A1:B1',
        values: [[{ kind: 'string', value: '같음' }, { kind: 'string', value: '같음' }]],
      },
    });
    expect(result.ok).toBe(true);
    expect(result.meta.changedParts).toContain('xl/tables/table1.xml');
    const { bytes, reopened } = await exportAndReopen(doc);
    expect(tableColumnNames(bytes)).toEqual(['같음', 'Column2', '비용', '이익']);
    expect(reopened.model().sheets[0]?.rows[0]?.[0]?.value).toBe('같음');
  });

  it('range.clear로 머리글을 비우면 ColumnN으로 보정하고, 머리글 밖 범위는 표 파트 바이트를 바꾸지 않는다', async () => {
    const input = golden('06-table.xlsx');
    const doc = XlsxDocument.open(input, { documentId: 'table-clear' });
    const before = unzipSync(input) as Record<string, Uint8Array>;

    // 머리글 밖(A2:B2) 편집 → 표 파트 불변, changedParts에 표 없음.
    const body = await doc.execute({
      functionId: 'xlsx.range.set',
      request: { sheet: '표', range: 'A2:B2', values: [[{ kind: 'string', value: '서울' }, { kind: 'number', value: 10 }]] },
    });
    expect(body.ok).toBe(true);
    expect(body.meta.changedParts).not.toContain('xl/tables/table1.xml');
    const mid = await doc.export();
    expect(sameBytes(before['xl/tables/table1.xml'] as Uint8Array, (unzipSync(mid) as Record<string, Uint8Array>)['xl/tables/table1.xml'] as Uint8Array)).toBe(true);

    // 머리글 A1 비우기 → Column1.
    const cleared = await doc.execute({
      functionId: 'xlsx.range.clear',
      request: { sheet: '표', range: 'A1', what: 'contents' },
    });
    expect(cleared.ok).toBe(true);
    expect(cleared.meta.changedParts).toContain('xl/tables/table1.xml');
    const { bytes } = await exportAndReopen(doc);
    expect(tableColumnNames(bytes)[0]).toBe('Column1');
  });

  it('xlsx.cell.set도 머리글 셀이면 표 열 이름을 동기화한다', async () => {
    const doc = XlsxDocument.open(golden('06-table.xlsx'), { documentId: 'table-cellset' });
    const result = await doc.execute({
      functionId: 'xlsx.cell.set',
      request: { sheet: '표', address: 'D1', value: { kind: 'string', value: '순이익' } },
    });
    expect(result.ok).toBe(true);
    expect(result.meta.changedParts).toContain('xl/tables/table1.xml');
    const { bytes } = await exportAndReopen(doc);
    expect(tableColumnNames(bytes)[3]).toBe('순이익');
  });
});

/* ── 히스토리 · 트랜잭션 · 배치 ───────────────────────────────────── */

describe('xlsx.history.* · xlsx.transaction.* · xlsx.batch.execute', () => {
  it('undo/redo/state — 편집 1회=1 Undo 단위, 되돌릴 것 없으면 UndoRedoResult ok:false', async () => {
    const input = fixtureBytes('browser-workbook.xlsx');
    const doc = XlsxDocument.open(input, { documentId: 'hist' });
    const initialRevision = doc.revision.revision;
    const first = await doc.execute<undefined>({ functionId: 'xlsx.history.undo', request: {} });
    expect(first.ok).toBe(true);
    if (first.ok) {
      const value = first.value as unknown as { ok: boolean; error?: { code: string } };
      expect(value.ok).toBe(false);
      expect(value.error?.code).toBe('INVALID_REQUEST');
    }

    const edit = await doc.execute({
      functionId: 'xlsx.cell.set',
      request: { sheet: '메모', address: 'B2', value: { kind: 'string', value: 'undo 대상' } },
    });
    expect(edit.ok).toBe(true);
    const state = await doc.execute<{ undoDepth: number; canUndo: boolean; revision: string }>({
      functionId: 'xlsx.history.state',
      request: {},
    });
    expect(state.ok).toBe(true);
    if (state.ok) {
      expect(state.value.undoDepth).toBe(1);
      expect(state.value.canUndo).toBe(true);
    }

    const undone = await doc.execute<{ ok: boolean; revisionAfter: string }>({ functionId: 'xlsx.history.undo', request: {} });
    expect(undone.ok).toBe(true);
    if (undone.ok) {
      expect(undone.value.ok).toBe(true);
      expect(undone.value.revisionAfter).toBe(initialRevision);
    }
    // 모델도 되돌아간다(afterRestore 재파싱). 되돌린 결과의 내보내기 바이트는 입력 원본 그대로다(No-op 보존).
    expect(doc.model().sheets[1]?.rows[1]?.[1]?.value).not.toBe('undo 대상');
    expect(sameBytes(await doc.export(), input)).toBe(true);

    const redone = await doc.execute<{ ok: boolean }>({ functionId: 'xlsx.history.redo', request: {} });
    expect(redone.ok).toBe(true);
    expect(doc.model().sheets[1]?.rows[1]?.[1]?.value).toBe('undo 대상');
  });

  it('markSaved(D-7 저장 경계) — 커널 markSaved에 연결되어 true를 돌려주고 병합 체인을 닫는다', async () => {
    const doc = XlsxDocument.open(fixtureBytes('browser-workbook.xlsx'), { documentId: 'marksaved' });
    const before = doc.revision.revision;
    expect(typeof doc.markSaved).toBe('function');
    expect(doc.markSaved()).toBe(true);
    expect(doc.revision.revision).toBe(before);

    // 같은 mergeKey·targetRef의 셀 편집이 저장 지점(markSaved) 앞뒤로는 다른 Undo 단위가 된다.
    const history = { label: '셀 값 변경', mergeKey: 'cell:요약!E1', targetRef: 'xlsx:요약!E1' };
    const first = await doc.execute({
      functionId: 'xlsx.cell.set',
      request: { sheet: '요약', address: 'E1', value: { kind: 'string', value: 'A1' } },
      history,
    });
    expect(first.ok).toBe(true);
    expect(doc.markSaved(doc.revision.revision)).toBe(true);
    const second = await doc.execute({
      functionId: 'xlsx.cell.set',
      request: { sheet: '요약', address: 'E1', value: { kind: 'string', value: 'A2' } },
      history,
    });
    expect(second.ok).toBe(true);

    const state = await doc.execute<{ undoDepth: number; undoLabel?: string }>({
      functionId: 'xlsx.history.state',
      request: {},
    });
    expect(state.ok).toBe(true);
    if (state.ok) {
      expect(state.value.undoDepth).toBe(2);
      expect(state.value.undoLabel).toBe('셀 값 변경');
    }
    const steps = doc.historySteps();
    expect(steps).toHaveLength(3);
    expect(steps[1]?.targetRef).toBe('xlsx:요약!E1');
    expect(steps[2]?.label).toBe('셀 값 변경');
  });

  it('transaction — apply 스테이징·commit 1 Undo 단위·abort 시작 상태 복원·status 목록', async () => {
    const doc = XlsxDocument.open(fixtureBytes('browser-workbook.xlsx'), { documentId: 'tx' });
    const baseRevision = doc.revision.revision;
    const begin = await doc.execute<{ transactionId: string; state: string }>({ functionId: 'xlsx.transaction.begin', request: {} });
    expect(begin.ok).toBe(true);
    if (!begin.ok) return;
    const txId = begin.value.transactionId;
    expect(txId).toMatch(/^tx:/);

    const step1 = await doc.execute<{ result: unknown; changedParts: string[] }>({
      functionId: 'xlsx.transaction.apply',
      request: {
        transactionId: txId,
        operationId: 'op-1',
        functionId: 'xlsx.cell.set',
        request: { sheet: '메모', address: 'C2', value: { kind: 'number', value: 11 } },
      },
    });
    expect(step1.ok).toBe(true);
    const step2 = await doc.execute({
      functionId: 'xlsx.transaction.apply',
      request: {
        transactionId: txId,
        operationId: 'op-2',
        functionId: 'xlsx.cell.set',
        request: { sheet: '메모', address: 'C3', value: { kind: 'number', value: 22 } },
      },
    });
    expect(step2.ok).toBe(true);

    // 스테이징 중에는 Undo 단위가 없다.
    const midState = await doc.execute<{ undoDepth: number }>({ functionId: 'xlsx.history.state', request: {} });
    if (midState.ok) expect(midState.value.undoDepth).toBe(0);

    // 중첩 금지.
    const nested = await doc.execute({
      functionId: 'xlsx.transaction.apply',
      request: {
        transactionId: txId,
        functionId: 'xlsx.transaction.begin',
        request: {},
      },
    });
    expect(nested.ok).toBe(false);
    if (!nested.ok) expect(nested.error.code).toBe('INVALID_REQUEST');

    const commit = await doc.execute<{ state: string; undoPointCreated: boolean; operations: number }>({
      functionId: 'xlsx.transaction.commit',
      request: { transactionId: txId },
    });
    expect(commit.ok).toBe(true);
    if (commit.ok) {
      expect(commit.value.state).toBe('committed');
      expect(commit.value.undoPointCreated).toBe(true);
      expect(commit.value.operations).toBe(2);
    }
    const afterCommit = await doc.execute<{ undoDepth: number }>({ functionId: 'xlsx.history.state', request: {} });
    if (afterCommit.ok) expect(afterCommit.value.undoDepth).toBe(1);

    // status — transactionId 있으면 TransactionStatus, 없으면 {transactions:[...]} oneOf.
    const status = await doc.execute<{ state: string; stagedCount: number }>({
      functionId: 'xlsx.transaction.status',
      request: { transactionId: txId },
    });
    expect(status.ok).toBe(true);
    if (status.ok) expect(status.value.state).toBe('committed');
    const list = await doc.execute<{ transactions: Array<{ transactionId: string }> }>({
      functionId: 'xlsx.transaction.status',
      request: {},
    });
    expect(list.ok).toBe(true);
    if (list.ok) expect(list.value.transactions.some((entry) => entry.transactionId === txId)).toBe(true);

    // abort: 새 트랜잭션에서 스테이징 후 중단 → 시작 상태 복원(바이트·모델).
    const bytesBeforeAbort = await doc.export();
    const begin2 = await doc.execute<{ transactionId: string }>({ functionId: 'xlsx.transaction.begin', request: {} });
    const txId2 = begin2.ok ? begin2.value.transactionId : '';
    await doc.execute({
      functionId: 'xlsx.transaction.apply',
      request: {
        transactionId: txId2,
        functionId: 'xlsx.cell.set',
        request: { sheet: '요약', address: 'H9', value: { kind: 'string', value: '중단될 값' } },
      },
    });
    const abort = await doc.execute<{ state: string; undoPointCreated: boolean }>({
      functionId: 'xlsx.transaction.abort',
      request: { transactionId: txId2 },
    });
    expect(abort.ok).toBe(true);
    if (abort.ok) {
      expect(abort.value.state).toBe('aborted');
      expect(abort.value.undoPointCreated).toBe(false);
    }
    expect(sameBytes(await doc.export(), bytesBeforeAbort)).toBe(true);
    expect(doc.model().sheets[0]?.rows[8]?.[7]?.value ?? null).toBeNull();

    // commit 뒤 1 Undo로 트랜잭션 시작 상태(=baseRevision) 복원.
    const undo = await doc.execute<{ ok: boolean; revisionAfter: string }>({ functionId: 'xlsx.history.undo', request: {} });
    expect(undo.ok).toBe(true);
    if (undo.ok) expect(undo.value.revisionAfter).toBe(baseRevision);
    void step1;
  });

  it('batch.execute — all-or-nothing 롤백·BATCH_CONFLICT·best-effort 부분 커밋·1 Undo 단위', async () => {
    const input = fixtureBytes('browser-workbook.xlsx');
    const doc = XlsxDocument.open(input, { documentId: 'batch' });
    const baseRevision = doc.revision.revision;

    // 겹치는 범위 충돌 → 아무것도 쓰지 않는다.
    const conflict = await doc.execute<{
      committed: boolean;
      results: Array<{ ok: boolean; error?: { code: string } }>;
    }>({
      functionId: 'xlsx.batch.execute',
      request: {
        operations: [
          {
            operationId: 'o1',
            functionId: 'xlsx.range.set',
            request: { sheet: '요약', range: 'A1:B2', values: [[{ kind: 'number', value: 1 }, { kind: 'number', value: 1 }], [{ kind: 'number', value: 1 }, { kind: 'number', value: 1 }]] },
          },
          {
            operationId: 'o2',
            functionId: 'xlsx.range.set',
            request: { sheet: '요약', range: 'B2:C3', values: [[{ kind: 'number', value: 1 }, { kind: 'number', value: 1 }], [{ kind: 'number', value: 1 }, { kind: 'number', value: 1 }]] },
          },
        ],
      },
    });
    expect(conflict.ok).toBe(true);
    if (conflict.ok) {
      expect(conflict.value.committed).toBe(false);
      expect(conflict.value.results.every((entry) => entry.ok === false && entry.error?.code === 'BATCH_CONFLICT')).toBe(true);
    }
    expect(doc.revision.revision).toBe(baseRevision);

    // all-or-nothing: 두 번째가 실패하면 첫 번째도 롤백.
    const failing = await doc.execute<{
      committed: boolean;
      changedParts: string[];
      skipped: string[];
      results: Array<{ ok: boolean }>;
    }>({
      functionId: 'xlsx.batch.execute',
      request: {
        operations: [
          { operationId: 'ok-1', functionId: 'xlsx.cell.set', request: { sheet: '메모', address: 'D2', value: { kind: 'string', value: '롤백될 값' } } },
          { operationId: 'bad', functionId: 'xlsx.cell.set', request: { sheet: '없는시트', address: 'A1', value: { kind: 'string', value: 'x' } } },
          { operationId: 'never', functionId: 'xlsx.cell.set', request: { sheet: '메모', address: 'D3', value: { kind: 'string', value: 'x' } } },
        ],
      },
    });
    expect(failing.ok).toBe(true);
    if (failing.ok) {
      expect(failing.value.committed).toBe(false);
      expect(failing.value.changedParts).toEqual([]);
      expect(failing.value.results[0]?.ok).toBe(true);
      expect(failing.value.results[1]?.ok).toBe(false);
      expect(failing.value.skipped).toContain('never');
    }
    expect(doc.revision.revision).toBe(baseRevision);
    expect(doc.model().sheets[1]?.rows[1]?.[3]?.value ?? null).toBeNull();

    // best-effort: 성공한 명령만 반영, 1 Undo 단위.
    const partial = await doc.execute<{ committed: boolean; changedParts: string[] }>({
      functionId: 'xlsx.batch.execute',
      request: {
        atomicity: 'best-effort',
        operations: [
          { operationId: 'p1', functionId: 'xlsx.cell.set', request: { sheet: '메모', address: 'D2', value: { kind: 'string', value: '반영됨' } } },
          { operationId: 'p2', functionId: 'xlsx.cell.set', request: { sheet: '없는시트', address: 'A1', value: { kind: 'string', value: 'x' } } },
        ],
      },
    });
    expect(partial.ok).toBe(true);
    if (partial.ok) {
      expect(partial.value.committed).toBe(true);
      expect(partial.value.changedParts).toContain('xl/worksheets/sheet2.xml');
    }
    expect(doc.model().sheets[1]?.rows[1]?.[3]?.value).toBe('반영됨');
    const state = await doc.execute<{ undoDepth: number }>({ functionId: 'xlsx.history.state', request: {} });
    if (state.ok) expect(state.value.undoDepth).toBe(1);

    const undo = await doc.execute<{ ok: boolean; revisionAfter: string }>({ functionId: 'xlsx.history.undo', request: {} });
    expect(undo.ok).toBe(true);
    if (undo.ok) expect(undo.value.revisionAfter).toBe(baseRevision);
    expect(sameBytes(await doc.export(), input)).toBe(true);
  });
});

function toOffice(value: unknown): Record<string, unknown> {
  if (typeof value === 'string') return { kind: 'string', value };
  if (typeof value === 'number') return { kind: 'number', value };
  if (typeof value === 'boolean') return { kind: 'boolean', value };
  if (value === null || value === undefined) return { kind: 'empty' };
  const formula = (value as { formula?: string }).formula;
  if (formula !== undefined) return { kind: 'formula', formula };
  return { kind: 'empty' };
}

// writeXlsxBrowser 참조 유지(다른 테스트와 공유하는 헬퍼)
void writeXlsxBrowser;
