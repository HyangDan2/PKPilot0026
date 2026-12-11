import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import type { Cell, Sheet, Workbook } from '../src/model.js';
import { setCellInput } from '../src/browser/edit.js';
import { openWorkbook } from '../src/browser/engine.js';
import {
  PackageStructureError,
  addSheetToPackage,
  classifyPreservedParts,
  deleteSheetFromPackage,
  duplicateSheetInPackage,
  exportWorkbookPackage,
  openWorkbookPackage,
  renameSheetInPackage,
  withBaseFingerprints,
} from '../src/browser/package.js';
import { mergeRange, setRangeStyle, writeRange } from '../src/browser/range.js';
import { readXlsxBrowser } from '../src/browser/reader.js';
import { entryText, readZip } from '../src/browser/zip.js';
import { addSheet, removeSheet, renameSheet } from '../src/browser/edit.js';

const FIXTURE = fileURLToPath(new URL('../../../fixtures/xlsx/browser-workbook.xlsx', import.meta.url));
const original = new Uint8Array(readFileSync(FIXTURE));

function partData(bytes: Uint8Array, name: string): Uint8Array | undefined {
  return readZip(bytes).entries.find((entry) => entry.name === name)?.data;
}

function sameBytes(a: Uint8Array | undefined, b: Uint8Array | undefined): boolean {
  if (a === undefined || b === undefined) return false;
  if (a.length !== b.length) return false;
  for (let index = 0; index < a.length; index += 1) if (a[index] !== b[index]) return false;
  return true;
}

function copySheet(sheet: Sheet, name: string): Sheet {
  const rows: Cell[][] = sheet.rows.map((row) => row.map((cell) => ({ ...cell })));
  return {
    ...sheet,
    name,
    rows,
    ...(sheet.merges === undefined ? {} : { merges: [...sheet.merges] }),
  };
}

async function freshState(): Promise<{ workbook: Workbook; pkg: ReturnType<typeof openWorkbookPackage> }> {
  const opened = await openWorkbook(original, 'browser-workbook.xlsx');
  const pkg = withBaseFingerprints(openWorkbookPackage(original, 'browser-workbook.xlsx'), opened.workbook);
  return { workbook: opened.workbook, pkg };
}

describe('패키지 시트 추가 (B202)', () => {
  it('실제 시트 파트를 만들고 비대상 시트 바이트를 보존한다', async () => {
    const { workbook, pkg } = await freshState();
    const added = addSheetToPackage(pkg, '신규');
    const model = addSheet(workbook, '신규');
    const report = await exportWorkbookPackage(added.pkg, model);

    expect(report.verified).toBe(true);
    expect(report.createdParts).toEqual([added.ref.partName]);
    expect(report.rewrittenParts).toEqual([]);
    expect(report.preservedSheetParts).toEqual(['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml']);

    const reopened = await readXlsxBrowser(report.bytes);
    expect(reopened.sheets.map((sheet) => sheet.name)).toEqual(['요약', '메모', '신규']);
    expect(sameBytes(partData(report.bytes, 'xl/worksheets/sheet1.xml'), partData(original, 'xl/worksheets/sheet1.xml'))).toBe(true);
    expect(sameBytes(partData(report.bytes, 'xl/worksheets/sheet2.xml'), partData(original, 'xl/worksheets/sheet2.xml'))).toBe(true);

    const types = entryText(readZip(report.bytes), '[Content_Types].xml');
    expect(types).toContain(`/${added.ref.partName}`);
    const rels = entryText(readZip(report.bytes), 'xl/_rels/workbook.xml.rels');
    expect(rels).toContain(`worksheets/sheet3.xml`);
    expect(entryText(readZip(report.bytes), 'xl/workbook.xml')).toContain('name="신규"');
    expect(entryText(readZip(report.bytes), 'docProps/app.xml')).toContain('신규');
  });

  it('새 시트에 값을 쓰면 그 시트만 다시 쓴다', async () => {
    const { workbook, pkg } = await freshState();
    const added = addSheetToPackage(pkg, '신규');
    let model = addSheet(workbook, '신규');
    model = writeRange(model, '신규', 'A1', [['값', '=1+1']]).workbook;
    const report = await exportWorkbookPackage(added.pkg, model);
    expect(report.verified).toBe(true);
    expect(report.rewrittenParts).toEqual([added.ref.partName]);
    const reopened = await readXlsxBrowser(report.bytes);
    const sheet = reopened.sheets.find((candidate) => candidate.name === '신규');
    expect(sheet?.rows[0]?.[0]?.value).toBe('값');
    expect(sheet?.rows[0]?.[1]?.value).toMatchObject({ formula: '1+1' });
  });
});

describe('패키지 시트 복제 (B202)', () => {
  it('복제본은 원본 시트 파트 바이트를 그대로 갖는다', async () => {
    const { workbook, pkg } = await freshState();
    const duplicated = duplicateSheetInPackage(pkg, '요약', '요약 복사본');
    const model: Workbook = {
      meta: workbook.meta,
      sheets: [...workbook.sheets, copySheet(workbook.sheets[0] as Sheet, '요약 복사본')],
    };
    const report = await exportWorkbookPackage(duplicated.pkg, model);
    expect(report.verified).toBe(true);
    const copyPart = partData(report.bytes, duplicated.ref.partName);
    expect(sameBytes(copyPart, partData(original, 'xl/worksheets/sheet1.xml'))).toBe(true);

    const reopened = await readXlsxBrowser(report.bytes);
    expect(reopened.sheets.map((sheet) => sheet.name)).toEqual(['요약', '메모', '요약 복사본']);
    const copy = reopened.sheets[2];
    expect(copy?.merges).toEqual(['A1:D1']);
    expect(copy?.rows[0]?.[0]?.value).toBe('브라우저 XLSX 엔진 검증');
    expect(sameBytes(partData(report.bytes, 'xl/worksheets/sheet2.xml'), partData(original, 'xl/worksheets/sheet2.xml'))).toBe(true);
  });
});

describe('패키지 시트 삭제 (B202)', () => {
  it('시트·관계·ContentTypes에서 지우고 나머지는 보존한다', async () => {
    const { workbook, pkg } = await freshState();
    const deleted = deleteSheetFromPackage(pkg, '메모');
    const report = await exportWorkbookPackage(deleted, removeSheet(workbook, '메모'));
    expect(report.verified).toBe(true);
    expect(report.removedParts).toContain('xl/worksheets/sheet2.xml');
    expect(partData(report.bytes, 'xl/worksheets/sheet2.xml')).toBeUndefined();
    expect(entryText(readZip(report.bytes), '[Content_Types].xml')).not.toContain('sheet2.xml');
    expect(entryText(readZip(report.bytes), 'xl/_rels/workbook.xml.rels')).not.toContain('sheet2.xml');
    const reopened = await readXlsxBrowser(report.bytes);
    expect(reopened.sheets.map((sheet) => sheet.name)).toEqual(['요약']);
    expect(sameBytes(partData(report.bytes, 'xl/worksheets/sheet1.xml'), partData(original, 'xl/worksheets/sheet1.xml'))).toBe(true);
  });

  it('마지막 시트는 지울 수 없다', () => {
    expect(() => deleteSheetFromPackage({ ...openWorkbookPackage(original), sheetParts: [openWorkbookPackage(original).sheetParts[0] as never] }, '요약')).toThrow(
      PackageStructureError,
    );
  });
});

describe('패키지 시트 이름 변경 (B202)', () => {
  it('시트 파트는 바이트 그대로 두고 workbook.xml만 바꾼다', async () => {
    const { workbook, pkg } = await freshState();
    const renamed = renameSheetInPackage(pkg, '메모', '노트');
    const report = await exportWorkbookPackage(renamed, renameSheet(workbook, '메모', '노트'));
    expect(report.verified).toBe(true);
    expect(report.rewrittenParts).toEqual([]);
    expect(sameBytes(partData(report.bytes, 'xl/worksheets/sheet2.xml'), partData(original, 'xl/worksheets/sheet2.xml'))).toBe(true);
    const reopened = await readXlsxBrowser(report.bytes);
    expect(reopened.sheets.map((sheet) => sheet.name)).toEqual(['요약', '노트']);
    expect(entryText(readZip(report.bytes), 'docProps/app.xml')).toContain('노트');
  });
});

describe('패키지 내용 저장 (B201·B203·B204)', () => {
  it('셀 편집은 그 시트만 다시 쓰고 수식 캐시를 재계산한다', async () => {
    const { workbook, pkg } = await freshState();
    const edited = setCellInput(workbook, '요약', 'B3', '4').workbook;
    const report = await exportWorkbookPackage(pkg, edited);
    expect(report.verified).toBe(true);
    expect(report.rewrittenParts).toEqual(['xl/worksheets/sheet1.xml']);
    expect(report.preservedSheetParts).toEqual(['xl/worksheets/sheet2.xml']);
    expect(sameBytes(partData(report.bytes, 'xl/worksheets/sheet2.xml'), partData(original, 'xl/worksheets/sheet2.xml'))).toBe(true);

    const reopened = await readXlsxBrowser(report.bytes);
    expect(reopened.sheets[0]?.rows[2]?.[1]?.value).toBe(4);
    expect(reopened.sheets[0]?.rows[2]?.[3]?.value).toMatchObject({ formula: 'B3*C3', result: 7_400_000 });
  });

  it('범위 서식은 styles.xml에 새 xf만 덧붙여 다른 시트 서식을 지키지 않는다', async () => {
    const { workbook, pkg } = await freshState();
    const styled = setRangeStyle(workbook, '메모', 'A1:B2', { bold: true, fill: '#FFD966', numFmt: '#,##0' });
    const report = await exportWorkbookPackage(pkg, styled.workbook);
    expect(report.verified).toBe(true);
    expect(report.stylesPatched).toBe(true);
    expect(report.styleAddedXfs).toBeGreaterThan(0);
    expect(sameBytes(partData(report.bytes, 'xl/worksheets/sheet1.xml'), partData(original, 'xl/worksheets/sheet1.xml'))).toBe(true);

    const reopened = await readXlsxBrowser(report.bytes);
    const memo = reopened.sheets.find((sheet) => sheet.name === '메모');
    // 적용한 모델 서식이 그대로 돌아온다(기존 서식은 병합 유지).
    const expectedStyle = styled.workbook.sheets.find((sheet) => sheet.name === '메모')?.rows[0]?.[0]?.style;
    expect(memo?.rows[0]?.[0]?.style).toEqual(expectedStyle);
    expect(memo?.rows[0]?.[0]?.style).toMatchObject({ fill: '#FFD966', numFmt: '#,##0' });
    // 손대지 않은 시트의 서식 인덱스가 그대로 살아 있다.
    const summary = reopened.sheets[0];
    expect(summary?.rows[1]?.[0]?.style).toEqual(workbook.sheets[0]?.rows[1]?.[0]?.style);
    expect(summary?.rows[2]?.[3]?.value).toMatchObject({ formula: 'B3*C3' });
  });

  it('병합 입력이 재개방에서도 유지된다', async () => {
    const { workbook, pkg } = await freshState();
    const merged = mergeRange(workbook, '메모', 'A1:B1');
    const report = await exportWorkbookPackage(pkg, merged.workbook);
    expect(report.verified).toBe(true);
    const reopened = await readXlsxBrowser(report.bytes);
    expect(reopened.sheets.find((sheet) => sheet.name === '메모')?.merges).toContain('A1:B1');
    // 기존 병합(A1:D1)도 그대로다.
    expect(reopened.sheets[0]?.merges).toEqual(['A1:D1']);
  });

  it('미지원 수식은 결과를 만들어 내지 않는다(캐시 없이 저장)', async () => {
    const { workbook, pkg } = await freshState();
    const edited = setCellInput(workbook, '메모', 'C4', '=VLOOKUP(1,A1:B2,2,FALSE)').workbook;
    const report = await exportWorkbookPackage(pkg, edited);
    expect(report.verified).toBe(true);
    const reopened = await readXlsxBrowser(report.bytes);
    const cell = reopened.sheets.find((sheet) => sheet.name === '메모')?.rows[3]?.[2];
    expect(cell?.value).toEqual({ formula: 'VLOOKUP(1,A1:B2,2,FALSE)' });
  });

  it('구조가 어긋난 모델은 저장을 거부한다', async () => {
    const { workbook, pkg } = await freshState();
    const broken: Workbook = { ...workbook, sheets: workbook.sheets.slice(0, 1) };
    await expect(exportWorkbookPackage(pkg, broken)).rejects.toThrow(PackageStructureError);
  });
});

describe('보존 파트 분류', () => {
  it('차트·그림·표·피벗·메모·customXml·매크로를 나눈다', async () => {
    const { pkg } = await freshState();
    expect(classifyPreservedParts(pkg)).toEqual([]);
    const withParts = {
      ...pkg,
      entries: [
        ...pkg.entries,
        { name: 'xl/charts/chart1.xml', data: new Uint8Array([1]) },
        { name: 'xl/media/image1.png', data: new Uint8Array([2]) },
        { name: 'xl/tables/table1.xml', data: new Uint8Array([3]) },
        { name: 'xl/pivotTables/pivotTable1.xml', data: new Uint8Array([4]) },
        { name: 'customXml/item1.xml', data: new Uint8Array([5]) },
        { name: 'xl/vbaProject.bin', data: new Uint8Array([6]) },
      ],
    };
    const groups = classifyPreservedParts(withParts);
    expect(groups.map((group) => group.kind)).toEqual(['chart', 'image', 'table', 'pivot', 'customXml', 'macro']);
  });
});
