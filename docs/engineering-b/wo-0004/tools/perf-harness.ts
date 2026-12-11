/**
 * B404·B405·B406 — 엔진 성능 실측 하네스(Node).
 *
 * 측정 항목(픽스처별): Import · Object Discovery · Command Execution · Export · Reopen.
 * 규모: XLSX 소형(01-minimal) → 중형(15-mixed-complex) → 대형(14-large-2000, 2,000행)
 *       → 초대형(5,000행 합성) / PPTX·DOCX 소형·중형·대형.
 *
 * 방법: 워크오프 1회 + 측정 5회, 중앙값·최소·최대를 기록한다.
 * 메모리: 작업 전후 `process.memoryUsage()`의 heapUsed/RSS 차이(피크 아님, GC 미강제) —
 *         증빙에 방법을 함께 남긴다. 시간은 `performance.now()`.
 *
 * 실행: `npx tsx docs/engineering-b/wo-0004/tools/perf-harness.ts`
 */
import { readFileSync, mkdirSync, writeFileSync } from 'node:fs';
import { cpus, platform, release, totalmem } from 'node:os';
import { dirname, resolve } from 'node:path';
import { performance } from 'node:perf_hooks';
import { fileURLToPath } from 'node:url';

import { DocxDocument } from '../../../../packages/docx/src/document.js';
import { PptxDocument } from '../../../../packages/pptx/src/document.js';
import { setCellInput } from '../../../../packages/xlsx/src/browser/edit.js';
import { openWorkbook } from '../../../../packages/xlsx/src/browser/engine.js';
import { inspectXlsxObjects } from '../../../../packages/xlsx/src/browser/objects.js';
import { classifyPreservedParts, exportWorkbookPackage, openWorkbookPackage, withBaseFingerprints } from '../../../../packages/xlsx/src/browser/package.js';
import { writeXlsxParts } from '../../../../packages/xlsx/src/browser/writer.js';
import type { Workbook } from '../../../../packages/xlsx/src/model.js';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../../..');
const evidencePath = resolve(here, '../evidence/perf-node.json');
const ITERATIONS = 5;

interface Timing {
  readonly median: number;
  readonly min: number;
  readonly max: number;
  readonly samples: number[];
}

function timing(samples: number[]): Timing {
  const sorted = [...samples].sort((a, b) => a - b);
  const median = sorted[Math.floor(sorted.length / 2)] ?? 0;
  return {
    median: Number(median.toFixed(2)),
    min: Number((sorted[0] ?? 0).toFixed(2)),
    max: Number((sorted[sorted.length - 1] ?? 0).toFixed(2)),
    samples: samples.map((value) => Number(value.toFixed(2))),
  };
}

interface MemoryDelta {
  readonly heapUsedBytes: number;
  readonly rssBytes: number;
}

function memorySnapshot(): { heapUsed: number; rss: number } {
  const usage = process.memoryUsage();
  return { heapUsed: usage.heapUsed, rss: usage.rss };
}

function delta(before: { heapUsed: number; rss: number }, after: { heapUsed: number; rss: number }): MemoryDelta {
  return { heapUsedBytes: after.heapUsed - before.heapUsed, rssBytes: after.rss - before.rss };
}

async function measure(operation: () => Promise<void> | void): Promise<number> {
  const started = performance.now();
  await operation();
  return performance.now() - started;
}

function syntheticWorkbook(rows: number): Workbook {
  const sheetRows: Workbook['sheets'][number]['rows'] = [
    [
      { value: '번호' },
      { value: '항목' },
      { value: '수량' },
      { value: '단가' },
      { value: '금액' },
      { value: '비고' },
    ],
  ];
  for (let index = 1; index <= rows; index += 1) {
    sheetRows.push([
      { value: index },
      { value: `항목 ${index}` },
      { value: (index % 17) + 1 },
      { value: 1000 + (index % 500) },
      { value: { formula: `C${index + 1}*D${index + 1}`, result: ((index % 17) + 1) * (1000 + (index % 500)) } },
      { value: index % 25 === 0 ? '확인 필요' : null },
    ]);
  }
  return { meta: { title: `합성 ${rows}행` }, sheets: [{ name: '합성', rows: sheetRows }] };
}

interface FixtureReport {
  readonly format: 'xlsx' | 'pptx' | 'docx';
  readonly fixture: string;
  readonly sizeClass: 'small' | 'medium' | 'large' | 'xlarge';
  readonly bytes: number;
  readonly rows: number;
  readonly import: Timing;
  readonly discovery: Timing;
  readonly command: Timing;
  readonly export: Timing;
  readonly reopen: Timing;
  readonly memory: { readonly import: MemoryDelta; readonly export: MemoryDelta };
  readonly exportedBytes: number;
  readonly discoveredObjects: number;
}

async function measureXlsx(name: string, bytes: Uint8Array, sizeClass: FixtureReport['sizeClass']): Promise<FixtureReport> {
  const samples = { import: [] as number[], discovery: [] as number[], command: [] as number[], export: [] as number[], reopen: [] as number[] };
  let exportedBytes = 0;
  let discoveredObjects = 0;
  let rows = 0;
  let memoryImport: MemoryDelta = { heapUsedBytes: 0, rssBytes: 0 };
  let memoryExport: MemoryDelta = { heapUsedBytes: 0, rssBytes: 0 };

  for (let iteration = 0; iteration <= ITERATIONS; iteration += 1) {
    const measureRun = iteration > 0; // 첫 회는 워크오프
    const memoryBefore = memorySnapshot();
    let opened: Awaited<ReturnType<typeof openWorkbook>> | null = null;
    const importMs = await measure(async () => {
      opened = await openWorkbook(bytes, `${name}.xlsx`);
    });
    const memoryAfterImport = memorySnapshot();
    const pkg = withBaseFingerprints(openWorkbookPackage(bytes, `${name}.xlsx`, { structure: false }), opened!.workbook);
    const discoveryMs = await measure(() => {
      const objects = inspectXlsxObjects(pkg, opened!.workbook);
      discoveredObjects = objects.objects.length;
      classifyPreservedParts(pkg);
    });
    const sheet = opened!.workbook.sheets[0];
    const target = sheet?.rows.length ?? 0;
    rows = target;
    const commandMs = await measure(() => {
      setCellInput(opened!.workbook, sheet?.name ?? 'Sheet1', `A${Math.max(1, target)}`, '성능측정');
    });
    const edited = setCellInput(opened!.workbook, sheet?.name ?? 'Sheet1', `B${Math.max(1, target)}`, '성능측정');
    const memoryBeforeExport = memorySnapshot();
    let exportMs = 0;
    let exported: Uint8Array | null = null;
    exportMs = await measure(async () => {
      const report = await exportWorkbookPackage(pkg, edited.workbook, { fileName: `${name}.xlsx` });
      exported = report.bytes;
      exportedBytes = report.byteLength;
    });
    memoryExport = delta(memoryBeforeExport, memorySnapshot());
    const reopenMs = await measure(async () => {
      await openWorkbook(exported as Uint8Array, `${name}-reopened.xlsx`);
    });
    if (measureRun) {
      samples.import.push(importMs);
      samples.discovery.push(discoveryMs);
      samples.command.push(commandMs);
      samples.export.push(exportMs);
      samples.reopen.push(reopenMs);
      memoryImport = delta(memoryBefore, memoryAfterImport);
    }
  }

  return {
    format: 'xlsx',
    fixture: name,
    sizeClass,
    bytes: bytes.byteLength,
    rows,
    import: timing(samples.import),
    discovery: timing(samples.discovery),
    command: timing(samples.command),
    export: timing(samples.export),
    reopen: timing(samples.reopen),
    memory: { import: memoryImport, export: memoryExport },
    exportedBytes,
    discoveredObjects,
  };
}

async function measureOffice(
  format: 'pptx' | 'docx',
  name: string,
  path: string,
  sizeClass: FixtureReport['sizeClass'],
): Promise<FixtureReport> {
  const bytes = new Uint8Array(readFileSync(path));
  const samples = { import: [] as number[], discovery: [] as number[], command: [] as number[], export: [] as number[], reopen: [] as number[] };
  let exportedBytes = 0;
  let discoveredObjects = 0;
  let rows = 0;
  let memoryImport: MemoryDelta = { heapUsedBytes: 0, rssBytes: 0 };
  let memoryExport: MemoryDelta = { heapUsedBytes: 0, rssBytes: 0 };

  for (let iteration = 0; iteration <= ITERATIONS; iteration += 1) {
    const measureRun = iteration > 0;
    const memoryBefore = memorySnapshot();
    let doc: PptxDocument | DocxDocument | null = null;
    const importMs = await measure(() => {
      doc = format === 'pptx' ? PptxDocument.open(bytes) : DocxDocument.open(bytes);
    });
    const memoryAfterImport = memorySnapshot();
    const discoveryMs = await measure(() => {
      const inventory = (doc as PptxDocument | DocxDocument).inspect();
      discoveredObjects = inventory.objects.length;
      if (format === 'pptx') {
        rows = (doc as PptxDocument).slides().length;
      } else {
        rows = (doc as DocxDocument).runs((doc as DocxDocument).bodyPartName).length;
      }
    });
    const commandMs = await measure(() => {
      if (format === 'pptx') {
        const presentation = doc as PptxDocument;
        const slide = presentation.slides()[0];
        const run = slide === undefined ? undefined : presentation.runs(slide.position)[0];
        if (run !== undefined) presentation.setText({ slideIndex: slide.position, paragraphIndex: run.paragraphIndex, runIndex: run.runIndex, text: '성능측정', expectedText: run.text });
      } else {
        const document = doc as DocxDocument;
        const run = document.runs(document.bodyPartName)[0];
        if (run !== undefined) {
          document.setText({ kind: 'paragraph', partName: document.bodyPartName, paragraphIndex: run.paragraphIndex, runIndex: run.runIndex, text: '성능측정', expectedText: run.text });
        }
      }
    });
    const memoryBeforeExport = memorySnapshot();
    let exported: Uint8Array | null = null;
    const exportMs = await measure(async () => {
      exported = await (doc as PptxDocument | DocxDocument).export();
      exportedBytes = (exported as Uint8Array).byteLength;
    });
    memoryExport = delta(memoryBeforeExport, memorySnapshot());
    const reopenMs = await measure(() => {
      if (format === 'pptx') PptxDocument.open(exported as Uint8Array);
      else DocxDocument.open(exported as Uint8Array);
    });
    if (measureRun) {
      samples.import.push(importMs);
      samples.discovery.push(discoveryMs);
      samples.command.push(commandMs);
      samples.export.push(exportMs);
      samples.reopen.push(reopenMs);
      memoryImport = delta(memoryBefore, memoryAfterImport);
    }
  }

  return {
    format,
    fixture: name,
    sizeClass,
    bytes: bytes.byteLength,
    rows,
    import: timing(samples.import),
    discovery: timing(samples.discovery),
    command: timing(samples.command),
    export: timing(samples.export),
    reopen: timing(samples.reopen),
    memory: { import: memoryImport, export: memoryExport },
    exportedBytes,
    discoveredObjects,
  };
}

export async function runPerfHarness(): Promise<{
  generatedAt: string;
  environment: Record<string, unknown>;
  methodology: Record<string, string>;
  fixtures: FixtureReport[];
}> {
  const fixtures: FixtureReport[] = [];
  fixtures.push(await measureXlsx('01-minimal', new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/xlsx/golden/01-minimal.xlsx'))), 'small'));
  fixtures.push(await measureXlsx('15-mixed-complex', new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/xlsx/golden/15-mixed-complex.xlsx'))), 'medium'));
  fixtures.push(await measureXlsx('14-large-2000', new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/xlsx/golden/14-large-2000.xlsx'))), 'large'));
  const synthetic = writeXlsxParts(syntheticWorkbook(5000)).bytes;
  fixtures.push(await measureXlsx('synthetic-5000', synthetic, 'xlarge'));

  fixtures.push(await measureOffice('pptx', 'pptx-01-minimal', resolve(repoRoot, 'fixtures/pptx/golden/01-minimal.pptx'), 'small'));
  fixtures.push(await measureOffice('pptx', 'pptx-complex-deck', resolve(repoRoot, 'fixtures/pptx/complex-deck.pptx'), 'medium'));
  fixtures.push(await measureOffice('pptx', 'pptx-14-large-deck', resolve(repoRoot, 'fixtures/pptx/golden/14-large-deck.pptx'), 'large'));
  fixtures.push(await measureOffice('docx', 'docx-01-minimal', resolve(repoRoot, 'fixtures/docx/golden/01-minimal.docx'), 'small'));
  fixtures.push(await measureOffice('docx', 'docx-complex-report', resolve(repoRoot, 'fixtures/docx/complex-report.docx'), 'medium'));
  fixtures.push(await measureOffice('docx', 'docx-13-large-doc', resolve(repoRoot, 'fixtures/docx/golden/13-large-doc.docx'), 'large'));

  return {
    generatedAt: new Date().toISOString(),
    environment: {
      node: process.version,
      platform: platform(),
      release: release(),
      cpus: cpus().length,
      cpuModel: cpus()[0]?.model ?? 'unknown',
      totalMemBytes: totalmem(),
      iterations: ITERATIONS,
      warmup: 1,
    },
    methodology: {
      time: 'performance.now() — 워크오프 1회 제외, 5회 측정의 중앙값·최소·최대',
      memory: 'process.memoryUsage() heapUsed/RSS — 작업 직전/직후 차이(피크 아님, GC 미강제)',
      import: 'openWorkbook / PptxDocument.open / DocxDocument.open (열기 + 패키지 인덱싱)',
      discovery: 'inspectXlsxObjects + classifyPreservedParts / inspect() + 슬라이드·런 순회',
      command: 'XLSX 셀 1개 편집 / PPTX·DOCX 텍스트 런 1개 편집',
      export: 'exportWorkbookPackage(재개방 자기검증 포함) / Document.export()',
      reopen: '산출물 바이트를 다시 열어 모델·인벤토리 생성',
    },
    fixtures,
  };
}

async function main(): Promise<void> {
  const report = await runPerfHarness();
  mkdirSync(dirname(evidencePath), { recursive: true });
  writeFileSync(evidencePath, `${JSON.stringify(report, null, 2)}\n`);
  for (const item of report.fixtures) {
    console.log(
      `${item.format.toUpperCase()} ${item.fixture} (${item.sizeClass}, ${item.bytes.toLocaleString()}B): import ${item.import.median}ms · discovery ${item.discovery.median}ms · command ${item.command.median}ms · export ${item.export.median}ms · reopen ${item.reopen.median}ms · heap Δimport ${Math.round(item.memory.import.heapUsedBytes / 1024)}KB`,
    );
  }
  console.log(`증빙: ${evidencePath}`);
}

if (process.argv[1]?.endsWith('perf-harness.ts') === true) {
  await main();
}
