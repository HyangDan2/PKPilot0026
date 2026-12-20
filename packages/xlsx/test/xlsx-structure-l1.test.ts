/**
 * R1.1 B — XLSX 시트 구조 교정(D-6 / L-1) · 참조 보고 · afterRestore(D-6) 회귀 테스트.
 *
 * 다루는 것:
 *  - `xlsx.sheet.add`(index 중간 삽입): `definedNames@localSheetId` +1, `workbookView@activeTab/@firstSheet` +1
 *  - `xlsx.sheet.remove`: 삭제 시트 범위 이름 제거, 뒤 인덱스 -1, activeTab/firstSheet 클램프,
 *    삭제 시트 참조 보고(`sheet.formulaReference`), 고아 파트 보존 보고(`sheet.orphanedParts`)
 *  - `xlsx.sheet.rename`: 깨진 참조 보고(`meta.unsupported` 1건, 0건이면 없음), 파트 바이트 보존
 *  - 외부 참조(`externalLink`) 보존 보고 — add/rename/remove 공통
 *  - `afterRestore`: ZIP 재압축 없는 파트 재파싱, 실패 시 예외 없이 stale → 다음 실행 구조화 INVALID_PACKAGE
 */
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

import { XlsxDocument, xlsxStaleModelFailure } from '../src/session.js';
import { XlsxModelCache } from '../src/kernel-adapter.js';
import { readWorkbookFromParts } from '../src/browser/reader.js';

const here = dirname(fileURLToPath(import.meta.url));
const fixturePath = (name: string): string => resolve(here, '../../../fixtures/xlsx', name);
const fixtureBytes = (name: string): Uint8Array => new Uint8Array(readFileSync(fixturePath(name)));
const golden = (name: string): Uint8Array => fixtureBytes(`golden/${name}`);

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let index = 0; index < a.length; index += 1) if (a[index] !== b[index]) return false;
  return true;
}

const RELS_WS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const WS_CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';

/**
 * 11-defined-names.xlsx(시트 `보고서`, localSheetId 0 이름 3 + 전역 이름 2)에 두 번째 시트 `둘`
 * (localSheetId 1 이름 `둘범위`, 수식 `보고서!A1`)을 붙인 결정적 픽스처.
 */
function twoSheetFixture(options: { activeTab?: number; firstSheet?: number } = {}): Uint8Array {
  const z = unzipSync(golden('11-defined-names.xlsx')) as Record<string, Uint8Array>;
  let workbook = strFromU8(z['xl/workbook.xml'] as Uint8Array);
  workbook = workbook.replace(
    '</sheets>',
    `<sheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" name="둘" sheetId="2" state="visible" r:id="rId4"/></sheets>`,
  );
  workbook = workbook.replace(
    '</definedNames>',
    '<definedName name="둘범위" localSheetId="1">둘!$A$1:$B$2</definedName></definedNames>',
  );
  if (options.activeTab !== undefined) {
    workbook = workbook
      .replace(/firstSheet="\d+"/, `firstSheet="${options.firstSheet ?? options.activeTab}"`)
      .replace(/activeTab="\d+"/, `activeTab="${options.activeTab}"`);
  }
  z['xl/workbook.xml'] = strToU8(workbook);
  z['xl/_rels/workbook.xml.rels'] = strToU8(
    strFromU8(z['xl/_rels/workbook.xml.rels'] as Uint8Array).replace(
      '</Relationships>',
      `<Relationship Type="${RELS_WS}" Target="/xl/worksheets/sheet2.xml" Id="rId4"/></Relationships>`,
    ),
  );
  z['[Content_Types].xml'] = strToU8(
    strFromU8(z['[Content_Types].xml'] as Uint8Array).replace(
      '</Types>',
      `<Override PartName="/xl/worksheets/sheet2.xml" ContentType="${WS_CT}"/></Types>`,
    ),
  );
  z['docProps/app.xml'] = strToU8(
    strFromU8(z['docProps/app.xml'] as Uint8Array)
      .replace('</vt:vector></TitlesOfParts>', '<vt:lpstr>둘</vt:lpstr></vt:vector></TitlesOfParts>')
      .replace('<vt:i4>1</vt:i4>', '<vt:i4>2</vt:i4>'),
  );
  z['xl/worksheets/sheet2.xml'] = strToU8(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetData>' +
      '<row r="1"><c r="A1" t="inlineStr"><is><t>둘</t></is></c></row>' +
      '<row r="2"><c r="A2"><f>보고서!A1</f></c></row>' +
      '</sheetData></worksheet>',
  );
  return zipSync(z as never);
}

function workbookXmlOf(bytes: Uint8Array): string {
  return strFromU8((unzipSync(bytes) as Record<string, Uint8Array>)['xl/workbook.xml'] as Uint8Array);
}

function definedNameLocalIds(xml: string): Record<string, number | null> {
  const out: Record<string, number | null> = {};
  for (const match of xml.matchAll(/<definedName\b([^>]*)>/g)) {
    const attrs = match[1] ?? '';
    const name = /\bname="([^"]*)"/.exec(attrs)?.[1] ?? '';
    const local = /\blocalSheetId="(\d+)"/.exec(attrs)?.[1];
    out[name] = local === undefined ? null : Number(local);
  }
  return out;
}

function viewAttrs(xml: string): { activeTab?: number; firstSheet?: number } {
  const tag = /<workbookView\b[^>]*>/.exec(xml)?.[0] ?? '';
  const active = /\bactiveTab="(\d+)"/.exec(tag)?.[1];
  const first = /\bfirstSheet="(\d+)"/.exec(tag)?.[1];
  return {
    ...(active === undefined ? {} : { activeTab: Number(active) }),
    ...(first === undefined ? {} : { firstSheet: Number(first) }),
  };
}

/* ── sheet.add (index 삽입) ────────────────────────────────────────── */

describe('xlsx.sheet.add — index 중간 삽입과 구조 교정(D-6 / L-1)', () => {
  it('index 0 삽입 시 localSheetId·activeTab·firstSheet를 +1하고 새 시트 파트·관계·ContentTypes·app.xml을 갱신한다', async () => {
    const input = twoSheetFixture();
    const before = unzipSync(input) as Record<string, Uint8Array>;
    const doc = XlsxDocument.open(input, { documentId: 'sheet-add' });

    const result = await doc.execute<{ sheet: string; index: number; sheets: Array<{ sheet: string; index: number }> }>({
      functionId: 'xlsx.sheet.add',
      request: { name: '맨앞', index: 0 },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.sheet).toBe('맨앞');
    expect(result.value.index).toBe(0);
    expect(result.value.sheets.map((entry) => entry.sheet)).toEqual(['맨앞', '보고서', '둘']);
    for (const part of ['xl/workbook.xml', 'xl/_rels/workbook.xml.rels', '[Content_Types].xml', 'docProps/app.xml']) {
      expect(result.meta.changedParts, part).toContain(part);
    }

    const bytes = await doc.export();
    const xml = workbookXmlOf(bytes);
    expect(definedNameLocalIds(xml)).toEqual({
      총금액: null,
      머리글: null,
      현재범위: 1,
      '_xlnm.Print_Titles': 1,
      '_xlnm.Print_Area': 1,
      둘범위: 2,
    });
    expect(viewAttrs(xml)).toEqual({ activeTab: 1, firstSheet: 1 });
    // 시트 순서: 맨앞 → 보고서 → 둘. 기존 시트 파트 바이트는 그대로다.
    expect(xml.indexOf('name="맨앞"')).toBeLessThan(xml.indexOf('name="보고서"'));
    const z = unzipSync(bytes) as Record<string, Uint8Array>;
    expect(sameBytes(before['xl/worksheets/sheet1.xml'] as Uint8Array, z['xl/worksheets/sheet1.xml'] as Uint8Array)).toBe(true);
    expect(sameBytes(before['xl/worksheets/sheet2.xml'] as Uint8Array, z['xl/worksheets/sheet2.xml'] as Uint8Array)).toBe(true);
    expect(strFromU8(z['[Content_Types].xml'] as Uint8Array)).toContain('/xl/worksheets/sheet3.xml');
    expect(strFromU8(z['docProps/app.xml'] as Uint8Array)).toContain('<vt:lpstr>맨앞</vt:lpstr>');

    const reopened = XlsxDocument.open(bytes);
    expect(reopened.model().sheets.map((sheet) => sheet.name)).toEqual(['맨앞', '보고서', '둘']);
    expect(reopened.model().sheets[2]?.rows[1]?.[0]?.value).toEqual({ formula: '보고서!A1' });
  });

  it('index 없으면 끝 추가, 빈/중복 이름은 결정적 자동 번호, 범위 밖 index는 INVALID_REQUEST', async () => {
    const doc = XlsxDocument.open(fixtureBytes('browser-workbook.xlsx'), { documentId: 'sheet-add-name' });
    const append = await doc.execute<{ sheet: string; index: number }>({
      functionId: 'xlsx.sheet.add',
      request: {},
    });
    expect(append.ok).toBe(true);
    if (append.ok) {
      expect(append.value.sheet).toBe('Sheet');
      expect(append.value.index).toBe(2);
    }
    const dup = await doc.execute<{ sheet: string }>({
      functionId: 'xlsx.sheet.add',
      request: { name: '요약' },
    });
    expect(dup.ok).toBe(true);
    if (dup.ok) expect(dup.value.sheet).toBe('요약2');

    const beforeRevision = doc.revision.revision;
    const outOfRange = await doc.execute({
      functionId: 'xlsx.sheet.add',
      request: { name: 'x', index: 99 },
    });
    expect(outOfRange.ok).toBe(false);
    if (!outOfRange.ok) expect(outOfRange.error.code).toBe('INVALID_REQUEST');
    expect(doc.revision.revision).toBe(beforeRevision);
  });
});

/* ── sheet.rename ─────────────────────────────────────────────────── */

describe('xlsx.sheet.rename — 파트 보존·깨진 참조 보고', () => {
  it('이름만 바꾸고 시트 파트 바이트·definedNames는 그대로 둔다(참조 0건이면 보고 없음)', async () => {
    const input = fixtureBytes('browser-workbook.xlsx');
    const before = unzipSync(input) as Record<string, Uint8Array>;
    const doc = XlsxDocument.open(input, { documentId: 'rename' });
    const result = await doc.execute<{ from: string; sheet: string; sheets: Array<{ sheet: string }> }>({
      functionId: 'xlsx.sheet.rename',
      request: { sheet: '메모', name: '참고' },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.from).toBe('메모');
    expect(result.value.sheet).toBe('참고');
    expect(result.value.sheets.map((entry) => entry.sheet)).toEqual(['요약', '참고']);
    expect(result.meta.changedParts).toContain('xl/workbook.xml');
    expect(result.meta.unsupported.some((entry) => entry.feature === 'sheet.formulaReference')).toBe(false);

    const z = unzipSync(await doc.export()) as Record<string, Uint8Array>;
    expect(sameBytes(before['xl/worksheets/sheet2.xml'] as Uint8Array, z['xl/worksheets/sheet2.xml'] as Uint8Array)).toBe(true);
    expect(workbookXmlOf(await doc.export())).toContain('name="참고"');
  });

  it('옛 이름 참조를 스캔해 sheet.formulaReference 1건으로 보고한다(definedNames·차트·시트 수식)', async () => {
    // definedNames 5건이 '보고서'를 참조하고, 둘 시트 수식 1건이 '보고서!A1'을 참조한다.
    const definedDoc = XlsxDocument.open(twoSheetFixture(), { documentId: 'rename-scan-dn' });
    const dnResult = await definedDoc.execute({
      functionId: 'xlsx.sheet.rename',
      request: { sheet: '보고서', name: '리포트' },
    });
    expect(dnResult.ok).toBe(true);
    const dnReports = dnResult.meta.unsupported.filter((entry) => entry.feature === 'sheet.formulaReference');
    expect(dnReports).toHaveLength(1);
    expect(dnReports[0]?.action).toBe('ignored');
    expect(dnReports[0]?.partName).toBe('xl/workbook.xml');
    expect(dnReports[0]?.detail).toContain('definedNames 5');
    expect(dnReports[0]?.detail).toContain('시트 수식 1');
    expect(dnReports[0]?.detail).toContain('시트 이름 참조 6건');

    // 차트 시리즈 수식 `'데이터'!$B$1` 등 3건.
    const chartDoc = XlsxDocument.open(golden('07-chart-bar.xlsx'), { documentId: 'rename-scan-chart' });
    const chartResult = await chartDoc.execute({
      functionId: 'xlsx.sheet.rename',
      request: { sheet: '데이터', name: '자료' },
    });
    expect(chartResult.ok).toBe(true);
    const chartReports = chartResult.meta.unsupported.filter((entry) => entry.feature === 'sheet.formulaReference');
    expect(chartReports).toHaveLength(1);
    expect(chartReports[0]?.detail).toContain('차트 3');
    // 차트 파트는 바이트 그대로(이름 참조 미갱신 — known limitation).
    const beforeChart = unzipSync(golden('07-chart-bar.xlsx')) as Record<string, Uint8Array>;
    const afterChart = unzipSync(await chartDoc.export()) as Record<string, Uint8Array>;
    expect(sameBytes(beforeChart['xl/charts/chart1.xml'] as Uint8Array, afterChart['xl/charts/chart1.xml'] as Uint8Array)).toBe(true);
  });

  it('같은 이름은 No-op, 중복·규칙 위반은 INVALID_REQUEST, 없는 시트는 TARGET_NOT_FOUND', async () => {
    const doc = XlsxDocument.open(fixtureBytes('browser-workbook.xlsx'), { documentId: 'rename-err' });
    const beforeRevision = doc.revision.revision;

    const same = await doc.execute<{ from: string; sheet: string }>({
      functionId: 'xlsx.sheet.rename',
      request: { sheet: '요약', name: '요약' },
    });
    expect(same.ok).toBe(true);
    if (same.ok) expect(same.meta.changedParts).toEqual([]);
    expect(doc.revision.revision).toBe(beforeRevision);

    const duplicate = await doc.execute({
      functionId: 'xlsx.sheet.rename',
      request: { sheet: '요약', name: '메모' },
    });
    expect(duplicate.ok).toBe(false);
    if (!duplicate.ok) expect(duplicate.error.code).toBe('INVALID_REQUEST');

    const badChar = await doc.execute({
      functionId: 'xlsx.sheet.rename',
      request: { sheet: '요약', name: 'a/b' },
    });
    expect(badChar.ok).toBe(false);
    if (!badChar.ok) expect(badChar.error.code).toBe('INVALID_REQUEST');

    const missing = await doc.execute({
      functionId: 'xlsx.sheet.rename',
      request: { sheet: '없음', name: '새이름' },
    });
    expect(missing.ok).toBe(false);
    if (!missing.ok) expect(missing.error.code).toBe('TARGET_NOT_FOUND');
  });
});

/* ── sheet.remove ─────────────────────────────────────────────────── */

describe('xlsx.sheet.remove — localSheetId 교정·activeTab 클램프·참조/고아 파트 보고', () => {
  it('뒤 시트 삭제: localSheetId == 삭제 인덱스 이름을 제거하고 다른 시트 파트는 바이트 보존한다', async () => {
    const input = twoSheetFixture();
    const before = unzipSync(input) as Record<string, Uint8Array>;
    const doc = XlsxDocument.open(input, { documentId: 'remove-last' });

    const result = await doc.execute<{ removed: string; sheets: Array<{ sheet: string }> }>({
      functionId: 'xlsx.sheet.remove',
      request: { sheet: '둘' },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.removed).toBe('둘');
    expect(result.value.sheets.map((entry) => entry.sheet)).toEqual(['보고서']);

    const bytes = await doc.export();
    const xml = workbookXmlOf(bytes);
    // 둘범위(localSheetId=1)는 제거, 보고서 범위 이름(localSheetId=0)과 전역 이름은 유지.
    expect(definedNameLocalIds(xml)).toEqual({
      총금액: null,
      머리글: null,
      현재범위: 0,
      '_xlnm.Print_Titles': 0,
      '_xlnm.Print_Area': 0,
    });
    const z = unzipSync(bytes) as Record<string, Uint8Array>;
    expect(z['xl/worksheets/sheet2.xml']).toBeUndefined();
    expect(sameBytes(before['xl/worksheets/sheet1.xml'] as Uint8Array, z['xl/worksheets/sheet1.xml'] as Uint8Array)).toBe(true);
    expect(strFromU8(z['[Content_Types].xml'] as Uint8Array)).not.toContain('/xl/worksheets/sheet2.xml');
    expect(strFromU8(z['xl/_rels/workbook.xml.rels'] as Uint8Array)).not.toContain('sheet2.xml');
    expect(strFromU8(z['docProps/app.xml'] as Uint8Array)).not.toContain('<vt:lpstr>둘</vt:lpstr>');
    // 삭제 시트를 참조한 정의된 이름이 있었다는 보고.
    const report = result.meta.unsupported.find((entry) => entry.feature === 'sheet.formulaReference');
    expect(report).toBeDefined();
    expect(report?.detail).toContain('definedNames 1');
  });

  it('앞 시트 삭제(activeTab=1): localSheetId 0 이름 제거·1→0 재매핑, activeTab/firstSheet 1→0 클램프, 전역 이름은 유지+보고', async () => {
    const input = twoSheetFixture({ activeTab: 1, firstSheet: 1 });
    const doc = XlsxDocument.open(input, { documentId: 'remove-first' });

    const result = await doc.execute<{ removed: string; sheets: Array<{ sheet: string }> }>({
      functionId: 'xlsx.sheet.remove',
      request: { sheet: '보고서' },
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.sheets.map((entry) => entry.sheet)).toEqual(['둘']);

    const bytes = await doc.export();
    const xml = workbookXmlOf(bytes);
    // localSheetId 0(현재범위/Print_Titles/Print_Area)은 제거, 둘범위는 1→0. 전역 이름은 원문 유지.
    expect(definedNameLocalIds(xml)).toEqual({
      총금액: null,
      머리글: null,
      둘범위: 0,
    });
    expect(viewAttrs(xml)).toEqual({ activeTab: 0, firstSheet: 0 });
    // 전역 이름 참조(보고서!)와 둘 시트 수식(보고서!A1)이 보고된다.
    const report = result.meta.unsupported.find((entry) => entry.feature === 'sheet.formulaReference');
    expect(report).toBeDefined();
    expect(report?.detail).toContain('시트 수식 1');
    expect(report?.detail).toContain('definedNames 5');
  });

  it('삭제 시트의 그림·차트 파트는 삭제하지 않고 고아 파트로 보존·보고한다', async () => {
    const input = golden('07-chart-bar.xlsx');
    const before = unzipSync(input) as Record<string, Uint8Array>;
    const doc = XlsxDocument.open(input, { documentId: 'remove-orphan' });
    const add = await doc.execute({ functionId: 'xlsx.sheet.add', request: { name: '둘' } });
    expect(add.ok).toBe(true);

    const result = await doc.execute<{ removed: string }>({
      functionId: 'xlsx.sheet.remove',
      request: { sheet: '데이터' },
    });
    expect(result.ok).toBe(true);
    const orphan = result.meta.unsupported.find((entry) => entry.feature === 'sheet.orphanedParts');
    expect(orphan).toBeDefined();
    expect(orphan?.action).toBe('preserved');
    expect(orphan?.detail).toContain('xl/charts/chart1.xml');
    expect(orphan?.detail).toContain('xl/drawings/drawing1.xml');
    const reference = result.meta.unsupported.find((entry) => entry.feature === 'sheet.formulaReference');
    expect(reference?.detail).toContain('차트 3');

    const z = unzipSync(await doc.export()) as Record<string, Uint8Array>;
    expect(z['xl/charts/chart1.xml']).toBeDefined();
    expect(z['xl/drawings/drawing1.xml']).toBeDefined();
    expect(sameBytes(before['xl/charts/chart1.xml'] as Uint8Array, z['xl/charts/chart1.xml'] as Uint8Array)).toBe(true);
  });

  it('마지막 시트는 INVALID_REQUEST, 없는 시트는 TARGET_NOT_FOUND', async () => {
    const single = XlsxDocument.open(golden('01-minimal.xlsx'), { documentId: 'remove-single' });
    const last = await single.execute({ functionId: 'xlsx.sheet.remove', request: { sheet: single.model().sheets[0]?.name } });
    expect(last.ok).toBe(false);
    if (!last.ok) expect(last.error.code).toBe('INVALID_REQUEST');

    const missing = await single.execute({ functionId: 'xlsx.sheet.remove', request: { sheet: '없음' } });
    expect(missing.ok).toBe(false);
    if (!missing.ok) expect(missing.error.code).toBe('TARGET_NOT_FOUND');
  });
});

/* ── 외부 참조 보존 보고 ───────────────────────────────────────────── */

describe('externalLink — add/rename/remove에서 보존 보고', () => {
  it('외부 참조 파트가 있으면 구조 편집 성공 시 externalLink preserved를 보고하고 파트는 바이트 동일하다', async () => {
    const input = golden('18-external-links.xlsx');
    const before = unzipSync(input) as Record<string, Uint8Array>;
    const doc = XlsxDocument.open(input, { documentId: 'ext' });

    const added = await doc.execute({ functionId: 'xlsx.sheet.add', request: { name: '둘' } });
    expect(added.ok).toBe(true);
    const addReport = added.meta.unsupported.find((entry) => entry.feature === 'externalLink');
    expect(addReport).toBeDefined();
    expect(addReport?.action).toBe('preserved');
    expect(addReport?.partName).toBe('xl/externalLinks/externalLink1.xml');

    const out = await doc.export();
    const z = unzipSync(out) as Record<string, Uint8Array>;
    expect(sameBytes(before['xl/externalLinks/externalLink1.xml'] as Uint8Array, z['xl/externalLinks/externalLink1.xml'] as Uint8Array)).toBe(true);
    expect(sameBytes(before['xl/externalLinks/_rels/externalLink1.xml.rels'] as Uint8Array, z['xl/externalLinks/_rels/externalLink1.xml.rels'] as Uint8Array)).toBe(true);
    expect(strFromU8(z['xl/_rels/workbook.xml.rels'] as Uint8Array)).toContain('externalLink1.xml');

    const renamed = await doc.execute({ functionId: 'xlsx.sheet.rename', request: { sheet: '외부', name: '바깥' } });
    expect(renamed.ok).toBe(true);
    expect(renamed.meta.unsupported.some((entry) => entry.feature === 'externalLink')).toBe(true);
  });
});

/* ── afterRestore(D-6) · stale 구조화 실패 ─────────────────────────── */

describe('afterRestore — 파트 재파싱(재압축 없음)과 stale 구조화 실패', () => {
  it('undo/redo/transaction abort 뒤 모델이 파트에서 다시 파싱돼 구조 변경까지 정확히 복원된다', async () => {
    const doc = XlsxDocument.open(twoSheetFixture(), { documentId: 'restore' });
    const initial = doc.model().sheets.map((sheet) => sheet.name);

    const added = await doc.execute({ functionId: 'xlsx.sheet.add', request: { name: '셋째', index: 1 } });
    expect(added.ok).toBe(true);
    expect(doc.model().sheets.map((sheet) => sheet.name)).toEqual(['보고서', '셋째', '둘']);

    const undo = await doc.execute<{ ok: boolean }>({ functionId: 'xlsx.history.undo', request: {} });
    expect(undo.ok).toBe(true);
    expect(doc.model().sheets.map((sheet) => sheet.name)).toEqual(initial);
    expect(workbookXmlOf(await doc.export())).toContain('name="보고서"');

    const redo = await doc.execute<{ ok: boolean }>({ functionId: 'xlsx.history.redo', request: {} });
    expect(redo.ok).toBe(true);
    expect(doc.model().sheets.map((sheet) => sheet.name)).toEqual(['보고서', '셋째', '둘']);
  });

  it('XlsxModelCache — 파싱 성공 시에만 교체, 실패는 예외 없이 stale만 세우고 이전 모델을 지킨다', () => {
    const validParts = unzipSync(twoSheetFixture());
    const map = new Map<string, Uint8Array>(Object.entries(validParts));
    const initial = readWorkbookFromParts(map, 'xl/workbook.xml');
    const cache = new XlsxModelCache(initial);
    let reindexed = 0;

    expect(cache.restoreFromParts(map, 'xl/workbook.xml', () => { reindexed += 1; })).toBe(true);
    expect(cache.stale).toBe(false);
    expect(reindexed).toBe(1);
    expect(cache.current.sheets.map((sheet) => sheet.name)).toEqual(['보고서', '둘']);

    // 손상(주 파트 누락) — 예외를 밖으로 던지지 않는다(kernel.restore가 예외를 잡지 않으므로).
    const broken = new Map(map);
    broken.delete('xl/workbook.xml');
    const previous = cache.current;
    expect(() => cache.restoreFromParts(broken, 'xl/workbook.xml', () => { reindexed += 1; })).not.toThrow();
    expect(cache.stale).toBe(true);
    expect(cache.current).toBe(previous); // 성공한 파싱만 교체한다.

    // 정상 파트로 다시 복원하면 stale이 풀린다.
    expect(cache.restoreFromParts(map, 'xl/workbook.xml', () => {})).toBe(true);
    expect(cache.stale).toBe(false);
  });

  it('stale 상태의 다음 함수 실행은 구조화된 INVALID_PACKAGE 실패 봉투를 돌려준다', () => {
    const result = xlsxStaleModelFailure('xlsx.range.set', {
      revision: 'sha256:000000000000:100',
      algorithm: 'sha256',
      byteLength: 100,
      at: '2026-12-20T00:00:00.000Z',
    });
    expect(result.ok).toBe(false);
    if (result.ok) return;
    expect(result.error.code).toBe('INVALID_PACKAGE');
    expect(result.error.details?.['reason']).toBe('model-stale');
    expect(result.meta.functionId).toBe('xlsx.range.set');
    expect(result.meta.documentType).toBe('xlsx');
    expect(result.meta.changedParts).toEqual([]);
    expect(result.meta.revisionBefore).toBe(result.meta.revisionAfter);
  });
});
