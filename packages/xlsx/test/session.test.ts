import { readFile } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { CONTRACT_VERSION } from '@pkpilot0026/contracts';
import { revisionId } from '@pkpilot0026/core';

import { XLSX_CAPABILITY, XLSX_FUNCTION_IDS, XlsxDocument, xlsxEngine } from '../src/session.js';
import { writeXlsxBrowser, readXlsxBrowser, diffWorkbooks } from '../src/index.js';
import type { Workbook } from '../src/index.js';

const here = dirname(fileURLToPath(import.meta.url));
const fixture = (name: string): string => resolve(here, '../../../fixtures/xlsx', name);

async function fixtureBytes(name: string): Promise<Uint8Array> {
  return new Uint8Array(await readFile(fixture(name)));
}

function bytesEqual(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let index = 0; index < a.length; index += 1) if (a[index] !== b[index]) return false;
  return true;
}

async function partBytes(bytes: Uint8Array, name: string): Promise<Uint8Array | null> {
  const doc = XlsxDocument.open(bytes, { validatePackage: false });
  const ctx = doc.context();
  if (!(await ctx.parts.hasPart(name))) return null;
  return ctx.parts.readPart(name);
}

describe('CC-08 — XLSX 세션이 계약 v0.2.0을 쓴다', () => {
  it('엔진 바인딩이 계약 버전과 포맷을 노출한다', () => {
    expect(xlsxEngine.format).toBe('xlsx');
    expect(xlsxEngine.contractVersion).toBe(CONTRACT_VERSION);
    expect(XLSX_FUNCTION_IDS).toContain('xlsx.cell.set');
    expect(XLSX_CAPABILITY.documentFormats).toContain('xlsx');
    expect(XLSX_CAPABILITY.preservation).toBe('part-preserving');
  });

  it('열면 정체성·리비전·파트 인벤토리를 만든다', async () => {
    const bytes = await fixtureBytes('browser-workbook.xlsx');
    const doc = XlsxDocument.open(bytes, { documentId: 'doc:test:1', source: { kind: 'upload' } });
    expect(doc.identity.documentId).toBe('doc:test:1');
    expect(doc.identity.documentType).toBe('xlsx');
    expect(doc.identity.byteLength).toBe(bytes.byteLength);
    expect(doc.revision.revision).toBe(revisionId(bytes));
    expect(doc.revision.byteLength).toBe(bytes.byteLength);

    const inventory = doc.inspect();
    expect(inventory.format).toBe('xlsx');
    expect(inventory.parts.length).toBeGreaterThan(5);
    expect(inventory.objects.map((entry) => entry.object.locator['sheet'])).toEqual(['요약', '메모']);
    expect(inventory.validation.ok).toBe(true);
    expect(inventory.parts.every((part) => part.partName.length > 0)).toBe(true);
  });

  it('documentId를 주지 않으면 콘텐츠 주소로 유도한다', async () => {
    const bytes = await fixtureBytes('browser-workbook.xlsx');
    const doc = XlsxDocument.open(bytes);
    expect(doc.identity.documentId.startsWith('doc:xlsx:')).toBe(true);
    // 같은 바이트 → 같은 id
    expect(XlsxDocument.open(bytes).identity.documentId).toBe(doc.identity.documentId);
  });

  it('readUsedRange가 계약 CellValue(태그드 유니온)로 돌려준다', async () => {
    const doc = XlsxDocument.open(await fixtureBytes('browser-workbook.xlsx'));
    const result = await doc.readUsedRange(doc.context(), '요약');
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.sheet).toBe('요약');
    expect(result.value.address).toMatch(/^A1:/);
    const header = result.value.rows[1]?.[0];
    expect(header).toEqual({ kind: 'string', value: '항목' });
    const formula = result.value.rows[2]?.[3];
    expect(formula?.kind).toBe('formula');
    if (formula?.kind === 'formula') {
      expect(formula.formula).toBe('B3*C3');
      expect(formula.result).toEqual({ kind: 'number', value: 3_700_000 });
    }
    expect(result.meta.functionId).toBe('xlsx.sheet.read');
  });

  it('없는 시트는 TARGET_NOT_FOUND', async () => {
    const doc = XlsxDocument.open(await fixtureBytes('browser-workbook.xlsx'));
    const result = await doc.readUsedRange(doc.context(), '없음');
    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe('TARGET_NOT_FOUND');
  });
});

describe('CC-03·CC-05 — 편집은 바뀐 파트만 쓰고 리비전이 콘텐츠 주소다', () => {
  it('셀을 쓰면 시트 파트만 바뀌고 테마 파트는 바이트 동일하다', async () => {
    const bytes = await fixtureBytes('demo-workbook.xlsx'); // ExcelJS 산출물 — xl/theme/theme1.xml 포함
    const doc = XlsxDocument.open(bytes, { documentId: 'doc:demo' });
    const themeBefore = await partBytes(bytes, 'xl/theme/theme1.xml');
    expect(themeBefore).not.toBeNull();

    const result = await doc.setCellValue(doc.context(), { sheet: '매출 요약', address: 'B2' }, { kind: 'number', value: 12_345_678 });
    expect(result.ok).toBe(true);
    if (!result.ok) return;

    expect(result.meta.changedParts).toContain('xl/worksheets/sheet2.xml');
    expect(result.meta.changedParts).not.toContain('xl/theme/theme1.xml');
    expect(result.meta.revisionAfter).not.toBe(result.meta.revisionBefore);

    const out = await doc.export();
    // CC-05: revisionAfter === sha256(내보낸 바이트)
    expect(result.meta.revisionAfter).toBe(revisionId(out));
    // CC-03: 건드리지 않은 파트는 바이트 동일
    const themeAfter = await partBytes(out, 'xl/theme/theme1.xml');
    expect(themeAfter).not.toBeNull();
    if (themeBefore && themeAfter) expect(bytesEqual(themeBefore, themeAfter)).toBe(true);

    const reopened = await readXlsxBrowser(out);
    expect(reopened.sheets[1]?.rows[1]?.[1]?.value).toBe(12_345_678);
    // 수식·서식 보존
    expect(reopened.sheets[1]?.rows[1]?.[5]?.value).toMatchObject({ formula: 'SUM(B2:E2)' });
    expect(reopened.sheets[1]?.rows[0]?.[0]?.style).toMatchObject({ bold: true, fill: '#8B6CE8' });
  });

  it('변경이 없으면 export가 입력 바이트를 그대로 돌려준다', async () => {
    const bytes = await fixtureBytes('browser-workbook.xlsx');
    const doc = XlsxDocument.open(bytes);
    const out = await doc.export();
    expect(bytesEqual(out, bytes)).toBe(true);
  });

  it('같은 값을 다시 쓰면 파트가 바뀌지 않는다(멱등)', async () => {
    const doc = XlsxDocument.open(await fixtureBytes('browser-workbook.xlsx'));
    const first = await doc.setCellValue(doc.context(), { sheet: '요약', address: 'B3' }, { kind: 'number', value: 2 });
    expect(first.ok).toBe(true);
    const revisionAfterFirst = doc.revision.revision;
    const second = await doc.setCellValue(doc.context(), { sheet: '요약', address: 'B3' }, { kind: 'number', value: 2 });
    expect(second.ok).toBe(true);
    if (!second.ok) return;
    expect(second.meta.changedParts).toEqual([]);
    expect(doc.revision.revision).toBe(revisionAfterFirst);
  });

  it('수식 셀 쓰기도 캐시 결과와 함께 보존된다', async () => {
    const doc = XlsxDocument.open(await fixtureBytes('browser-workbook.xlsx'));
    const result = await doc.setCellValue(
      doc.context(),
      { sheet: '요약', address: 'D3' },
      { kind: 'formula', formula: 'B3*C3*2' },
    );
    expect(result.ok).toBe(true);
    const reopened = await readXlsxBrowser(await doc.export());
    expect(reopened.sheets[0]?.rows[2]?.[3]?.value).toMatchObject({ formula: 'B3*C3*2' });
  });
});

describe('CC-02·CC-06 — 요청 검증과 실패 무변경', () => {
  it('스키마 위반 요청은 파트를 쓰지 않는다', async () => {
    const bytes = await fixtureBytes('browser-workbook.xlsx');
    const doc = XlsxDocument.open(bytes);
    const result = await doc.execute({ functionId: 'xlsx.cell.set', request: { sheet: '요약', address: '??', value: { kind: 'number', value: 1 } } });
    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe('INVALID_REQUEST');
    expect(result.meta.changedParts).toEqual([]);
    expect(bytesEqual(await doc.export(), bytes)).toBe(true);
  });

  it('표현할 수 없는 값은 UNSUPPORTED_VALUE', async () => {
    const bytes = await fixtureBytes('browser-workbook.xlsx');
    const doc = XlsxDocument.open(bytes);
    const result = await doc.setCellValue(doc.context(), { sheet: '요약', address: 'A3' }, { kind: 'error', value: '#N/A' });
    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe('UNSUPPORTED_VALUE');
    expect(bytesEqual(await doc.export(), bytes)).toBe(true);
  });

  it('낙관적 잠금이 어긋나면 STALE_REVISION', async () => {
    const doc = XlsxDocument.open(await fixtureBytes('browser-workbook.xlsx'));
    const result = await doc.execute({
      functionId: 'xlsx.cell.set',
      request: { sheet: '요약', address: 'B3', value: { kind: 'number', value: 9 } },
      expectedRevision: 'sha256:000000000000:1',
    });
    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe('STALE_REVISION');
  });

  it('모르는 함수는 UNSUPPORTED_FEATURE', async () => {
    const doc = XlsxDocument.open(await fixtureBytes('browser-workbook.xlsx'));
    const result = await doc.execute({ functionId: 'xlsx.chart.add', request: {} });
    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe('UNSUPPORTED_FEATURE');
  });

  it('다른 문서 문맥으로는 쓸 수 없다', async () => {
    const bytes = await fixtureBytes('browser-workbook.xlsx');
    const doc = XlsxDocument.open(bytes, { documentId: 'doc:mine' });
    const other = XlsxDocument.open(bytes, { documentId: 'doc:other' });
    const result = await doc.setCellValue(other.context(), { sheet: '요약', address: 'B3' }, { kind: 'number', value: 3 });
    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe('INVALID_REQUEST');
  });
});

describe('CancellationSignal — 협조적 취소', () => {
  it('취소된 신호는 쓰기 전에 거절한다', async () => {
    const bytes = await fixtureBytes('browser-workbook.xlsx');
    const doc = XlsxDocument.open(bytes);
    const ctx = { ...doc.context(), signal: { aborted: true, reason: 'test' } };
    const write = await doc.setCellValue(ctx, { sheet: '요약', address: 'B3' }, { kind: 'number', value: 5 });
    expect(write.ok).toBe(false);
    if (write.ok) return;
    expect(write.error.recoverable).toBe(true);
    expect(write.meta.changedParts).toEqual([]);
    const read = await doc.readUsedRange(ctx, '요약');
    expect(read.ok).toBe(false);
    expect(bytesEqual(await doc.export(), bytes)).toBe(true);
  });
});

describe('PartStore 공용 경계', () => {
  it('preservedParts가 건드리지 않은 파트 목록을 준다', async () => {
    const doc = XlsxDocument.open(await fixtureBytes('demo-workbook.xlsx'));
    const before = await doc.preservedParts(doc.context());
    expect(before).toContain('xl/theme/theme1.xml');
  });

  it('execute(xlsx.sheet.list)가 시트를 나열한다', async () => {
    const doc = XlsxDocument.open(await fixtureBytes('browser-workbook.xlsx'));
    const result = await doc.execute({ functionId: 'xlsx.sheet.list', request: {} });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value).toEqual({ sheets: [{ sheet: '요약', index: 0 }, { sheet: '메모', index: 1 }] });
  });

  it('세션 모델과 독립 리더 결과가 같다', async () => {
    const bytes = writeXlsxBrowser({
      meta: { title: 's' },
      sheets: [{ name: 'S', rows: [[{ value: 'a' }, { value: 1 }]] }],
    } satisfies Workbook);
    const doc = XlsxDocument.open(bytes);
    const parsed = await readXlsxBrowser(bytes);
    expect(diffWorkbooks(doc.model(), parsed)).toEqual([]);
  });
});
