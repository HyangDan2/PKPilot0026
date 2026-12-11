import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { strFromU8 } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
  exportWorkbookPackage,
  inspectXlsxObjects,
  listCharts,
  listTables,
  mergeRange,
  openWorkbook,
  openWorkbookPackage,
  readZip,
  setCellInput,
  setChartTitle,
  updateTable,
  withBaseFingerprints,
} from '../src/index.js';
import type { WorkbookPackage } from '../src/index.js';

const here = dirname(fileURLToPath(import.meta.url));
const FIXTURE = resolve(here, '../../../fixtures/xlsx/advanced-workbook.xlsx');

const source = new Uint8Array(readFileSync(FIXTURE));

function reopen(bytes: Uint8Array): Map<string, string> {
  const entries = readZip(bytes).entries;
  return new Map(
    entries.filter((entry) => !entry.name.endsWith('.bin') && !entry.name.endsWith('.png')).map((entry) => [entry.name, strFromU8(entry.data)]),
  );
}

function rawEntries(bytes: Uint8Array): Map<string, Uint8Array> {
  return new Map(readZip(bytes).entries.map((entry) => [entry.name, entry.data]));
}

function blockOf(xml: string, name: string): string {
  const match = new RegExp(`<${name}\\b[\\s\\S]*?</${name}>`).exec(xml);
  return match?.[0] ?? '';
}

async function openPackage(): Promise<{ workbook: Awaited<ReturnType<typeof openWorkbook>>['workbook']; pkg: WorkbookPackage }> {
  const opened = await openWorkbook(source, 'advanced-workbook.xlsx');
  const pkg = withBaseFingerprints(openWorkbookPackage(source, 'advanced-workbook.xlsx'), opened.workbook);
  return { workbook: opened.workbook, pkg };
}

describe('B302 — 조건부 서식·유효성·extLst 보존', () => {
  it('시트를 다시 써도 조건부 서식·데이터 유효성·extLst·자동 필터가 바이트 그대로 남는다', async () => {
    const { workbook, pkg } = await openPackage();
    const original = strFromU8(rawEntries(source).get('xl/worksheets/sheet1.xml') as Uint8Array);

    const edited = setCellInput(workbook, '조건부', 'E2', '추가 값');
    const report = await exportWorkbookPackage(pkg, edited.workbook);

    expect(report.verified).toBe(true);
    expect(report.rewrittenParts).toContain('xl/worksheets/sheet1.xml');

    const features = report.preservedFeatures.filter((entry) => entry.partName === 'xl/worksheets/sheet1.xml');
    const byName = new Map(features.map((entry) => [entry.feature, entry.count]));
    expect(byName.get('conditionalFormatting')).toBe(2);
    expect(byName.get('dataValidations')).toBe(1);
    expect(byName.get('extLst')).toBe(1);
    expect(byName.get('autoFilter')).toBe(1);
    expect(byName.get('hyperlinks')).toBe(1);
    expect(byName.get('x14:conditionalFormattings')).toBe(1);
    expect(report.verification.preservedFeaturesChecked).toBeGreaterThanOrEqual(6);

    const xml = reopen(report.bytes).get('xl/worksheets/sheet1.xml') as string;
    expect(xml).toContain('추가 값');
    for (const name of ['conditionalFormatting', 'dataValidations', 'extLst', 'autoFilter', 'hyperlinks']) {
      expect(xml).toContain(`<${name}`);
    }
    // 조건부 서식 블록은 원본과 **문자열 단위로 같다**.
    expect(blockOf(xml, 'conditionalFormatting')).toBe(blockOf(original, 'conditionalFormatting'));
    expect(xml).toContain('<x14:conditionalFormattings>');
    // 데이터 유효성도 동일.
    expect(blockOf(xml, 'dataValidations')).toBe(blockOf(original, 'dataValidations'));
  });

  it('행 높이·숨김·열 너비·열 서식 같은 모델 밖 속성을 잃지 않는다', async () => {
    const { workbook, pkg } = await openPackage();
    const edited = setCellInput(workbook, '조건부', 'B7', '55');
    const report = await exportWorkbookPackage(pkg, edited.workbook);
    const xml = reopen(report.bytes).get('xl/worksheets/sheet1.xml') as string;

    expect(xml).toContain('<row r="2" ht="24" customHeight="1">');
    expect(xml).toContain('<row r="6" hidden="1">');
    expect(xml).toContain('<col min="1" max="1" width="14.5" customWidth="1"/>');
    expect(xml).toContain('width="11"');
  });

  it('새 병합을 추가해도 스키마 순서(mergeCells → conditionalFormatting)를 지킨다', async () => {
    const { workbook, pkg } = await openPackage();
    const merged = mergeRange(workbook, '조건부', 'E4:F5');
    const report = await exportWorkbookPackage(pkg, merged.workbook);
    expect(report.verified).toBe(true);
    const xml = reopen(report.bytes).get('xl/worksheets/sheet1.xml') as string;
    const mergeIndex = xml.indexOf('<mergeCells');
    const cfIndex = xml.indexOf('<conditionalFormatting');
    expect(mergeIndex).toBeGreaterThan(-1);
    expect(cfIndex).toBeGreaterThan(mergeIndex);
  });
});

describe('B303 — 그림·차트·OLE·컨트롤·표 관계 보존', () => {
  it('개체 시트를 편집해도 drawing·oleObjects·controls와 관계 대상 파트가 남는다', async () => {
    const { workbook, pkg } = await openPackage();
    const before = rawEntries(source);

    const edited = setCellInput(workbook, '개체', 'A3', '편집 후에도 개체 유지');
    const report = await exportWorkbookPackage(pkg, edited.workbook);
    expect(report.verified).toBe(true);

    const features = report.preservedFeatures.filter((entry) => entry.partName === 'xl/worksheets/sheet3.xml');
    const byName = new Map(features.map((entry) => [entry.feature, entry.count]));
    expect(byName.get('drawing')).toBe(1);
    expect(byName.get('oleObjects')).toBe(1);
    expect(byName.get('controls')).toBe(1);
    expect(report.verification.preservedRelationshipTargets).toBeGreaterThanOrEqual(3);

    const after = rawEntries(report.bytes);
    const xml = reopen(report.bytes).get('xl/worksheets/sheet3.xml') as string;
    expect(xml).toContain('편집 후에도 개체 유지');
    expect(xml).toContain('<drawing r:id="rId1"/>');
    expect(xml).toContain('<oleObject progId="Package" shapeId="1025" r:id="rId2"/>');
    expect(xml).toContain('<control shapeId="1026" r:id="rId3" name="Button 1"/>');

    // 관계·대상 파트는 바이트 동일.
    for (const part of [
      'xl/worksheets/_rels/sheet3.xml.rels',
      'xl/drawings/drawing1.xml',
      'xl/drawings/_rels/drawing1.xml.rels',
      'xl/charts/chart1.xml',
      'xl/media/pixel.png',
      'xl/embeddings/oleObject1.bin',
      'xl/ctrlProps/ctrlProp1.xml',
    ]) {
      const a = before.get(part);
      const b = after.get(part);
      expect(a, part).toBeDefined();
      expect(b, part).toBeDefined();
      expect(Buffer.compare(Buffer.from(a as Uint8Array), Buffer.from(b as Uint8Array)), part).toBe(0);
    }
  });

  it('표 시트를 편집해도 tableParts와 표 파트가 그대로다', async () => {
    const { workbook, pkg } = await openPackage();
    const edited = setCellInput(workbook, '표', 'B5', '300');
    const report = await exportWorkbookPackage(pkg, edited.workbook);
    const before = rawEntries(source);
    const after = rawEntries(report.bytes);

    expect(reopen(report.bytes).get('xl/worksheets/sheet2.xml')).toContain('<tablePart r:id="rId1"/>');
    expect(reopen(report.bytes).get('xl/worksheets/_rels/sheet2.xml.rels')).toContain('table1.xml');
    expect(Buffer.compare(Buffer.from(before.get('xl/tables/table1.xml') as Uint8Array), Buffer.from(after.get('xl/tables/table1.xml') as Uint8Array))).toBe(0);
    expect(report.verified).toBe(true);
  });
});

describe('B301 — 표·차트 객체 조회와 지원 범위 편집', () => {
  it('표·차트·개체 인벤토리를 해석한다', async () => {
    const { pkg } = await openPackage();
    const tables = listTables(pkg);
    expect(tables).toHaveLength(1);
    expect(tables[0]).toMatchObject({
      partName: 'xl/tables/table1.xml',
      sheetPart: 'xl/worksheets/sheet2.xml',
      name: 'SalesTable',
      ref: 'A1:C4',
      headerRowCount: 1,
      totalsRowCount: 1,
    });
    expect(tables[0]?.columns).toEqual(['지역', '매출', '상태']);

    const charts = listCharts(pkg);
    expect(charts).toHaveLength(1);
    expect(charts[0]).toMatchObject({ partName: 'xl/charts/chart1.xml', title: '매출 차트' });
    expect(charts[0]?.chartTypes).toContain('barChart');
    expect(charts[0]?.series[0]?.valuesRef).toBe('표!$B$2:$B$3');

    const inventory = inspectXlsxObjects(pkg);
    expect(inventory.counts['table']).toBe(1);
    expect(inventory.counts['chart']).toBe(1);
    expect(inventory.counts['oleObject']).toBe(1);
    expect(inventory.counts['control']).toBe(1);
    expect(inventory.counts['conditionalFormatting']).toBe(2);
    expect(inventory.counts['dataValidation']).toBe(1);
    expect(inventory.objects.some((entry) => entry.kind === 'drawing')).toBe(true);
  });

  it('표 속성 편집은 표 파트만 바꾸고 시트 바이트는 건드리지 않는다', async () => {
    const { pkg } = await openPackage();
    const before = rawEntries(source);
    const result = updateTable(pkg, 'xl/tables/table1.xml', {
      name: 'SalesRename',
      totalsRowCount: 0,
      styleName: 'TableStyleMedium9',
    });
    expect(result.after.name).toBe('SalesRename');
    expect(result.after.totalsRowCount).toBe(0);

    const report = await exportWorkbookPackage(result.pkg, (await openWorkbook(source, 'a.xlsx')).workbook);
    expect(report.verified).toBe(true);
    expect(report.patchedParts).toContain('xl/tables/table1.xml');
    expect(report.rewrittenParts).not.toContain('xl/worksheets/sheet2.xml');

    const after = rawEntries(report.bytes);
    expect(Buffer.compare(Buffer.from(before.get('xl/worksheets/sheet2.xml') as Uint8Array), Buffer.from(after.get('xl/worksheets/sheet2.xml') as Uint8Array))).toBe(0);
    const tableXml = reopen(report.bytes).get('xl/tables/table1.xml') as string;
    expect(tableXml).toContain('name="SalesRename"');
    expect(tableXml).toContain('totalsRowCount="0"');
    expect(tableXml).toContain('TableStyleMedium9');
    // 합계 행을 끄면 자동 필터 범위가 표 끝행까지 넓어진다.
    expect(tableXml).toContain('ref="A1:C4"');
  });

  it('표 이름 규칙을 지킨다 — 공백·중복 거부', async () => {
    const { pkg } = await openPackage();
    expect(() => updateTable(pkg, 'xl/tables/table1.xml', { name: 'has space' })).toThrow(/표 이름/);
    const renamed = updateTable(pkg, 'xl/tables/table1.xml', { name: 'Another' });
    const withSecond = {
      ...renamed.pkg,
      patched: new Map([
        ...renamed.pkg.patched,
        ['xl/tables/table2.xml', new TextEncoder().encode('<table xmlns="x" id="2" name="Another" displayName="Another" ref="A1:B2"><tableColumns count="1"><tableColumn id="1" name="a"/></tableColumns></table>')],
      ]),
    } as WorkbookPackage;
    expect(() => updateTable(withSecond, 'xl/tables/table2.xml', { name: 'Another' })).toThrow(/이미 있는 표 이름/);
    expect(() => updateTable(renamed.pkg, 'xl/tables/table1.xml', { name: 'Another' })).not.toThrow();
  });

  it('차트 제목만 바꾸고 나머지 차트 XML·시트는 그대로 둔다', async () => {
    const { pkg, workbook } = await openPackage();
    const before = rawEntries(source);
    const result = setChartTitle(pkg, 'xl/charts/chart1.xml', '분기 매출');
    expect(result.before).toBe('매출 차트');
    expect(result.after).toBe('분기 매출');

    const report = await exportWorkbookPackage(result.pkg, workbook);
    expect(report.verified).toBe(true);
    const after = rawEntries(report.bytes);
    const chartXml = reopen(report.bytes).get('xl/charts/chart1.xml') as string;
    expect(chartXml).toContain('분기 매출');
    expect(chartXml).toContain('<c:barChart>');
    expect(chartXml).toContain('표!$B$2:$B$3');
    expect(Buffer.compare(Buffer.from(before.get('xl/worksheets/sheet3.xml') as Uint8Array), Buffer.from(after.get('xl/worksheets/sheet3.xml') as Uint8Array))).toBe(0);
    expect(Buffer.compare(Buffer.from(before.get('xl/drawings/drawing1.xml') as Uint8Array), Buffer.from(after.get('xl/drawings/drawing1.xml') as Uint8Array))).toBe(0);
  });
});
