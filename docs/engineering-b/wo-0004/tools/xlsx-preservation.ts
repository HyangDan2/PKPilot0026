/**
 * B408 — XLSX 원본 보존 계측 하네스.
 *
 * 18종 Golden Fixture 각각에 대해
 *   1) 무편집(no-op) export가 **모든 파트를 바이트 동일**하게 내는지,
 *   2) 셀 하나를 편집했을 때 **대상 시트 파트만** 바뀌고 나머지 파트는 바이트 동일인지,
 *   3) 다시 쓴 시트 파트에서 조건부 서식·유효성·개체·표·그림 관계가 남는지,
 *   4) 재개방 모델이 편집 결과와 같은지(차이 0),
 * 를 계측해 `docs/engineering-b/wo-0004/evidence/xlsx-preservation.json`에 남긴다.
 *
 * 실행: `npx tsx docs/engineering-b/wo-0004/tools/xlsx-preservation.ts`
 */
import { execSync } from 'node:child_process';
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { cpus, platform, release, totalmem } from 'node:os';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { diffWorkbooks } from '../../../../packages/xlsx/src/verify.js';
import { setCellInput } from '../../../../packages/xlsx/src/browser/edit.js';
import { recalculateWorkbook } from '../../../../packages/xlsx/src/browser/formula.js';
import { openWorkbook } from '../../../../packages/xlsx/src/browser/engine.js';
import {
  classifyPreservedParts,
  exportWorkbookPackage,
  openWorkbookPackage,
  withBaseFingerprints,
} from '../../../../packages/xlsx/src/browser/package.js';
import { readZip } from '../../../../packages/xlsx/src/browser/zip.js';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../../..');
const fixtureDir = resolve(repoRoot, 'fixtures/xlsx/golden');
const evidencePath = resolve(here, '../evidence/xlsx-preservation.json');

/** 편집 대상 — 표·차트·인쇄 영역을 건드리지 않는 빈 셀을 고른다. */
const EDIT_TARGETS: Readonly<Record<string, { readonly sheet: string; readonly cell: string; readonly value: string }>> = {
  '01-minimal': { sheet: 'Sheet1', cell: 'B2', value: '4242' },
  '02-formulas': { sheet: '수식', cell: 'A1', value: '99' },
  '03-styles': { sheet: '서식', cell: 'D5', value: '새 값' },
  '04-merges': { sheet: '병합', cell: 'D2', value: '메모' },
  '05-conditional': { sheet: '조건부', cell: 'A8', value: '55' },
  '06-table': { sheet: '표', cell: 'A8', value: '추가' },
  '07-chart-bar': { sheet: '데이터', cell: 'E1', value: '1' },
  '08-chart-multi': { sheet: '데이터', cell: 'E2', value: '2' },
  '09-images': { sheet: '그림', cell: 'B1', value: '값' },
  '10-comments': { sheet: '메모', cell: 'D1', value: '5' },
  '11-defined-names': { sheet: '보고서', cell: 'F2', value: '7' },
  '12-panes-hidden': { sheet: '고정', cell: 'G2', value: '3' },
  '13-unicode': { sheet: '유니코드', cell: 'C1', value: '추가' },
  '14-large-2000': { sheet: '대량 데이터', cell: 'B2001', value: '마지막 수정' },
  '15-mixed-complex': { sheet: '종합', cell: 'A9', value: '메모2' },
  '16-macro-flagged': { sheet: '매크로', cell: 'B1', value: '편집' },
  '17-embedded-ole': { sheet: '개체', cell: 'B2', value: '42' },
  '18-external-links': { sheet: '외부', cell: 'C1', value: '로컬' },
};

const FEATURE_TAGS = [
  'conditionalFormatting',
  'dataValidation',
  'extLst',
  'autoFilter',
  'hyperlinks',
  'mergeCells',
  'drawing',
  'oleObjects',
  'controls',
  'tableParts',
  'pane',
  'protectedRanges',
  'ignoredErrors',
] as const;

export interface FixturePreservationResult {
  readonly fixture: string;
  readonly bytes: number;
  readonly parts: number;
  readonly sheets: string[];
  readonly edit: { readonly sheet: string; readonly cell: string };
  readonly noop: {
    readonly verified: boolean;
    readonly partSetEqual: boolean;
    readonly partsCompared: number;
    readonly partsByteIdentical: number;
  };
  readonly edited: {
    readonly verified: boolean;
    readonly lostParts: string[];
    readonly addedParts: string[];
    readonly changedParts: string[];
    readonly changedNonTargetParts: string[];
    readonly preservedSheetParts: string[];
    readonly preservedFeatureChecks: number;
  };
  readonly features: {
    readonly before: Record<string, number>;
    readonly after: Record<string, number>;
    readonly regressions: string[];
  };
  readonly objects: {
    readonly before: Record<string, number>;
    readonly after: Record<string, number>;
    readonly lost: string[];
  };
  readonly reopen: {
    readonly compareDiffs: number;
    readonly exportDiffs: number;
    readonly editedCell: string | null;
    readonly editedCellValue: string | null;
  };
}

export interface PreservationSummary {
  readonly generatedAt: string;
  readonly environment: {
    readonly node: string;
    readonly platform: string;
    readonly release: string;
    readonly cpus: number;
    readonly totalMemBytes: number;
    readonly commit: string;
    readonly zipLevel: number;
  };
  readonly fixtures: FixturePreservationResult[];
  readonly totals: {
    readonly fixtures: number;
    readonly parts: number;
    readonly noopByteIdentical: number;
    readonly lostParts: number;
    readonly changedNonTargetParts: number;
    readonly featureRegressions: number;
    readonly objectLosses: number;
    readonly reopenDiffs: number;
  };
}

function countTag(xml: string, tag: string): number {
  return (xml.match(new RegExp(`<${tag}\\b`, 'g')) ?? []).length;
}

function featureMap(parts: ReadonlyMap<string, Uint8Array>): Record<string, number> {
  const counts: Record<string, number> = {};
  for (const [name, data] of parts) {
    if (!name.startsWith('xl/worksheets/') || !name.endsWith('.xml')) continue;
    const xml = new TextDecoder().decode(data);
    for (const tag of FEATURE_TAGS) {
      const count = countTag(xml, tag);
      if (count > 0) counts[tag] = (counts[tag] ?? 0) + count;
    }
    counts['rows'] = (counts['rows'] ?? 0) + countTag(xml, 'row');
    counts['cells'] = (counts['cells'] ?? 0) + countTag(xml, 'c');
  }
  const workbook = parts.get('xl/workbook.xml');
  if (workbook !== undefined) {
    const count = countTag(new TextDecoder().decode(workbook), 'definedName');
    if (count > 0) counts['definedNames'] = count;
  }
  return counts;
}

function objectMap(pkg: Parameters<typeof classifyPreservedParts>[0]): Record<string, number> {
  const counts: Record<string, number> = {};
  for (const group of classifyPreservedParts(pkg)) counts[group.kind] = group.partNames.length;
  const names = pkg.entries.map((entry) => entry.name);
  const add = (key: string, predicate: (name: string) => boolean): void => {
    const count = names.filter(predicate).length;
    if (count > 0) counts[key] = count;
  };
  add('theme', (name) => name.startsWith('xl/theme/'));
  add('sharedStrings', (name) => name === 'xl/sharedStrings.xml');
  add('externalLink', (name) => name.startsWith('xl/externalLinks/') && name.endsWith('.xml'));
  add('vmlDrawing', (name) => name.startsWith('xl/drawings/vmlDrawing'));
  add('calcChain', (name) => name === 'xl/calcChain.xml');
  add('docProps', (name) => name.startsWith('docProps/'));
  return counts;
}

function bytesOf(entries: readonly { name: string; data: Uint8Array }[]): Map<string, Uint8Array> {
  return new Map(entries.map((entry) => [entry.name, entry.data]));
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.byteLength !== b.byteLength) return false;
  for (let index = 0; index < a.byteLength; index += 1) if (a[index] !== b[index]) return false;
  return true;
}

function cellValueText(
  workbook: { sheets: readonly { name: string; rows: readonly { value: unknown }[][] }[] },
  sheet: string,
  cell: string,
): string | null {
  const target = workbook.sheets.find((candidate) => candidate.name === sheet);
  if (target === undefined) return null;
  const match = /^([A-Z]+)(\d+)$/.exec(cell);
  if (match === null) return null;
  let column = 0;
  for (const char of match[1] as string) column = column * 26 + (char.charCodeAt(0) - 64);
  const row = Number(match[2]) - 1;
  const value = target.rows[row]?.[column - 1]?.value ?? null;
  if (value === null) return null;
  if (typeof value === 'object' && value !== null && 'formula' in value) {
    const formula = value as { formula: string; result?: unknown };
    return `=${formula.formula}${formula.result === undefined ? '' : ` → ${String(formula.result)}`}`;
  }
  return String(value);
}

export async function measureFixture(name: string): Promise<FixturePreservationResult> {
  const bytes = new Uint8Array(readFileSync(resolve(fixtureDir, `${name}.xlsx`)));
  const opened = await openWorkbook(bytes, `${name}.xlsx`);
  const pkg = withBaseFingerprints(openWorkbookPackage(bytes, `${name}.xlsx`, { structure: false }), opened.workbook);
  const originalParts = bytesOf(pkg.entries);
  const featuresBefore = featureMap(originalParts);
  const objectsBefore = objectMap(pkg);

  const noopReport = await exportWorkbookPackage(pkg, opened.workbook, { fileName: `${name}.xlsx` });
  const noopParts = bytesOf(readZip(noopReport.bytes).entries);
  let noopIdentical = 0;
  for (const [partName, data] of originalParts) {
    const after = noopParts.get(partName);
    if (after !== undefined && sameBytes(data, after)) noopIdentical += 1;
  }
  const noopPartSetEqual =
    noopParts.size === originalParts.size && [...originalParts.keys()].every((partName) => noopParts.has(partName));

  const edit = EDIT_TARGETS[name] ?? { sheet: opened.workbook.sheets[0]?.name ?? 'Sheet1', cell: 'Z1', value: '1' };
  const edited = setCellInput(opened.workbook, edit.sheet, edit.cell, edit.value);
  const report = await exportWorkbookPackage(pkg, edited.workbook, { fileName: `${name}.xlsx` });
  const editedParts = bytesOf(readZip(report.bytes).entries);

  const lostParts = [...originalParts.keys()].filter((partName) => !editedParts.has(partName));
  const addedParts = [...editedParts.keys()].filter((partName) => !originalParts.has(partName));
  const changedParts: string[] = [];
  for (const [partName, data] of originalParts) {
    const after = editedParts.get(partName);
    if (after !== undefined && !sameBytes(data, after)) changedParts.push(partName);
  }
  const targetSheetPart = pkg.sheetParts.find((ref) => ref.name === edit.sheet)?.partName ?? '';
  const changedNonTargetParts = changedParts.filter((partName) => !targetSheetPart.endsWith(partName) && partName !== targetSheetPart);

  const featuresAfter = featureMap(editedParts);
  const regressions: string[] = [];
  for (const [tag, count] of Object.entries(featuresBefore)) {
    if (tag === 'rows' || tag === 'cells') continue;
    const after = featuresAfter[tag] ?? 0;
    if (after < count) regressions.push(`${tag}: ${count} → ${after}`);
  }
  const objectsAfter = objectMap({ ...pkg, entries: readZip(report.bytes).entries });
  const lostObjects = Object.entries(objectsBefore)
    .filter(([kind, count]) => (objectsAfter[kind] ?? 0) < count)
    .map(([kind, count]) => `${kind}: ${count} → ${objectsAfter[kind] ?? 0}`);

  const reopened = await openWorkbook(report.bytes, `${name}-reopened.xlsx`);
  // 저장 시 채워지는 수식 캐시 결과까지 같은 기준으로 비교한다(편집 모델 → 재계산 → 재개방).
  const compareDiffs = diffWorkbooks(recalculateWorkbook(edited.workbook), reopened.workbook, {
    compareFormulaResults: true,
  });

  return {
    fixture: name,
    bytes: bytes.byteLength,
    parts: originalParts.size,
    sheets: opened.workbook.sheets.map((sheet) => sheet.name),
    edit: { sheet: edit.sheet, cell: edit.cell },
    noop: {
      verified: noopReport.verified,
      partSetEqual: noopPartSetEqual,
      partsCompared: originalParts.size,
      partsByteIdentical: noopIdentical,
    },
    edited: {
      verified: report.verified,
      lostParts,
      addedParts,
      changedParts,
      changedNonTargetParts,
      preservedSheetParts: [...report.preservedSheetParts],
      preservedFeatureChecks: report.verification.preservedFeaturesChecked,
    },
    features: { before: featuresBefore, after: featuresAfter, regressions },
    objects: { before: objectsBefore, after: objectsAfter, lost: lostObjects },
    reopen: {
      compareDiffs: compareDiffs.length,
      exportDiffs: report.diffs.length,
      editedCell: `${edit.sheet}!${edit.cell}`,
      editedCellValue: cellValueText(reopened.workbook as never, edit.sheet, edit.cell),
    },
  };
}

export async function runPreservation(): Promise<PreservationSummary> {
  const inventory = JSON.parse(readFileSync(resolve(fixtureDir, 'INVENTORY.json'), 'utf8')) as {
    golden: { name: string }[];
  };
  const results: FixturePreservationResult[] = [];
  for (const item of inventory.golden) results.push(await measureFixture(item.name));
  let commit = 'unknown';
  try {
    commit = execSync('git rev-parse --short HEAD', { cwd: repoRoot }).toString().trim();
  } catch {
    /* git 없이도 계측은 돈다 */
  }
  return {
    generatedAt: new Date().toISOString(),
    environment: {
      node: process.version,
      platform: platform(),
      release: release(),
      cpus: cpus().length,
      totalMemBytes: totalmem(),
      commit,
      zipLevel: 6,
    },
    fixtures: results,
    totals: {
      fixtures: results.length,
      parts: results.reduce((sum, item) => sum + item.parts, 0),
      noopByteIdentical: results.reduce((sum, item) => sum + item.noop.partsByteIdentical, 0),
      lostParts: results.reduce((sum, item) => sum + item.edited.lostParts.length, 0),
      changedNonTargetParts: results.reduce((sum, item) => sum + item.edited.changedNonTargetParts.length, 0),
      featureRegressions: results.reduce((sum, item) => sum + item.features.regressions.length, 0),
      objectLosses: results.reduce((sum, item) => sum + item.objects.lost.length, 0),
      reopenDiffs: results.reduce((sum, item) => sum + item.reopen.compareDiffs + item.reopen.exportDiffs, 0),
    },
  };
}

async function main(): Promise<void> {
  const summary = await runPreservation();
  mkdirSync(dirname(evidencePath), { recursive: true });
  writeFileSync(evidencePath, `${JSON.stringify(summary, null, 2)}\n`);
  for (const item of summary.fixtures) {
    const flag =
      item.edited.lostParts.length === 0 &&
      item.edited.changedNonTargetParts.length === 0 &&
      item.features.regressions.length === 0 &&
      item.objects.lost.length === 0 &&
      item.reopen.compareDiffs === 0 &&
      item.reopen.exportDiffs === 0 &&
      item.noop.partsByteIdentical === item.parts &&
      (item.edited.verified || item.fixture === '') 
        ? '✓'
        : '✗';
    console.log(
      `${flag} ${item.fixture}: parts ${item.parts} · no-op bytes ${item.noop.partsByteIdentical}/${item.parts} · changed ${item.edited.changedParts.length} (비대상 ${item.edited.changedNonTargetParts.length}) · 유실 ${item.edited.lostParts.length} · 회귀 ${item.features.regressions.length} · 재개방 차이 ${item.reopen.compareDiffs}`,
    );
  }
  console.log(
    `총계: 픽스처 ${summary.totals.fixtures} · 파트 ${summary.totals.parts} · 비대상 변경 ${summary.totals.changedNonTargetParts} · 유실 ${summary.totals.lostParts} · 회귀 ${summary.totals.featureRegressions} · 객체 유실 ${summary.totals.objectLosses} · 재개방 차이 ${summary.totals.reopenDiffs}`,
  );
  console.log(`증빙: ${evidencePath}`);
}

if (process.argv[1]?.endsWith('xlsx-preservation.ts') === true) {
  await main();
}
