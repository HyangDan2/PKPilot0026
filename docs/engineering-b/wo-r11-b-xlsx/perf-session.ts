/**
 * R1.1 B — XLSX 세션 커널 성능 하네스 (Duet D-8 사전 측정).
 *
 * `qa:perf:b`(WO-0004 `perf-harness.ts`)는 패키지 외과 경로(openWorkbook/exportWorkbookPackage)를
 * 측정한다. 이 하네스는 그 위에 올라가는 **계약 세션(XlsxDocument → DocumentKernel)** 경로를
 * 측정한다 — 열기, 읽기, 셀 1개 편집, 범위 편집(함수 존재 시), Undo/Redo, 내보내기, 재개방.
 *
 * 같은 스크립트를 변경 전(`beta@d0feb1b`)과 변경 후에 실행해 전후 수치를 비교한다.
 * 출력 JSON 은 `docs/engineering-b/wo-r11-b-xlsx/evidence/perf-session-<label>.json` 에 저장한다.
 *
 * 실행: `npx tsx docs/engineering-b/wo-r11-b-xlsx/perf-session.ts <label>`
 */
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { cpus, platform, release, totalmem } from 'node:os';
import { dirname, resolve } from 'node:path';
import { performance } from 'node:perf_hooks';
import { fileURLToPath } from 'node:url';

import { writeXlsxParts } from '../../../packages/xlsx/src/browser/writer.js';
import { writeXlsxBrowser } from '../../../packages/xlsx/src/browser/writer.js';
import type { Workbook } from '../../../packages/xlsx/src/model.js';
import { XlsxDocument } from '../../../packages/xlsx/src/session.js';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../..');
const label = process.argv[2] ?? 'run';
const evidencePath = resolve(here, `evidence/perf-session-${label}.json`);
const ITERATIONS = 5;

function median(values: number[]): number {
  const sorted = [...values].sort((a, b) => a - b);
  return Number((sorted[Math.floor(sorted.length / 2)] ?? 0).toFixed(2));
}

function timing(samples: number[]): { median: number; min: number; max: number } {
  const sorted = [...samples].sort((a, b) => a - b);
  return {
    median: median(samples),
    min: Number((sorted[0] ?? 0).toFixed(2)),
    max: Number((sorted[sorted.length - 1] ?? 0).toFixed(2)),
  };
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

interface SessionReport {
  readonly fixture: string;
  readonly bytes: number;
  readonly sheets: number;
  readonly openMs: number;
  readonly listMs: number;
  readonly readMs: number;
  readonly cellSetMs: number;
  readonly rangeSetMs: number | null;
  readonly undoMs: number;
  readonly redoMs: number;
  readonly exportMs: number;
  readonly reopenMs: number;
  readonly editHeapDeltaBytes: number;
  readonly exportedBytes: number;
}

async function measureFixture(name: string, bytes: Uint8Array): Promise<SessionReport> {
  const samples = { open: [] as number[], list: [] as number[], read: [] as number[], cellSet: [] as number[], rangeSet: [] as number[], undo: [] as number[], redo: [] as number[], export: [] as number[], reopen: [] as number[] };
  let exportedBytes = 0;
  let sheets = 0;
  let editHeapDeltaBytes = 0;
  let rangeSupported = true;

  for (let iteration = 0; iteration <= ITERATIONS; iteration += 1) {
    const measureRun = iteration > 0;
    const heapBefore = process.memoryUsage().heapUsed;
    const t0 = performance.now();
    const doc = XlsxDocument.open(bytes);
    const openMs = performance.now() - t0;

    const listStart = performance.now();
    const listed = await doc.execute({ functionId: 'xlsx.sheet.list', request: {} });
    const listMs = performance.now() - listStart;
    sheets = doc.model().sheets.length;
    const sheetName = doc.model().sheets[0]?.name ?? 'Sheet1';

    const readStart = performance.now();
    await doc.execute({ functionId: 'xlsx.sheet.read', request: { sheet: sheetName } });
    const readMs = performance.now() - readStart;

    const cellStart = performance.now();
    await doc.execute({
      functionId: 'xlsx.cell.set',
      request: { sheet: sheetName, address: 'A1', value: { kind: 'string', value: '성능측정' } },
    });
    const cellSetMs = performance.now() - cellStart;

    let rangeSetMs: number | null = null;
    if (rangeSupported) {
      const rangeStart = performance.now();
      const rangeResult = await doc.execute({
        functionId: 'xlsx.range.set',
        request: {
          sheet: sheetName,
          range: 'B2:C3',
          values: [
            [{ kind: 'string', value: 'r1c1' }, { kind: 'number', value: 1 }],
            [{ kind: 'string', value: 'r2c1' }, { kind: 'number', value: 2 }],
          ],
        },
      });
      rangeSetMs = performance.now() - rangeStart;
      if (!rangeResult.ok && (rangeResult.error.code === 'UNSUPPORTED_FEATURE' || rangeResult.error.code === 'INVALID_REQUEST')) {
        rangeSupported = false;
        rangeSetMs = null;
      }
    }

    const undoStart = performance.now();
    await doc.execute({ functionId: 'xlsx.history.undo', request: {} });
    const undoMs = performance.now() - undoStart;
    const redoStart = performance.now();
    const redo = await doc.execute({ functionId: 'xlsx.history.redo', request: {} });
    const redoMs = performance.now() - redoStart;
    void redo;

    const exportStart = performance.now();
    const out = await doc.export();
    const exportMs = performance.now() - exportStart;
    exportedBytes = out.byteLength;

    const reopenStart = performance.now();
    XlsxDocument.open(out);
    const reopenMs = performance.now() - reopenStart;

    editHeapDeltaBytes = process.memoryUsage().heapUsed - heapBefore;
    void listed;
    void listed;

    if (measureRun) {
      samples.open.push(openMs);
      samples.list.push(listMs);
      samples.read.push(readMs);
      samples.cellSet.push(cellSetMs);
      if (rangeSetMs !== null) samples.rangeSet.push(rangeSetMs);
      samples.undo.push(undoMs);
      samples.redo.push(redoMs);
      samples.export.push(exportMs);
      samples.reopen.push(reopenMs);
    }
  }

  return {
    fixture: name,
    bytes: bytes.byteLength,
    sheets,
    openMs: timing(samples.open).median,
    listMs: timing(samples.list).median,
    readMs: timing(samples.read).median,
    cellSetMs: timing(samples.cellSet).median,
    rangeSetMs: samples.rangeSet.length > 0 ? timing(samples.rangeSet).median : null,
    undoMs: timing(samples.undo).median,
    redoMs: timing(samples.redo).median,
    exportMs: timing(samples.export).median,
    reopenMs: timing(samples.reopen).median,
    editHeapDeltaBytes,
    exportedBytes,
  };
}

async function main(): Promise<void> {
  const fixtures: SessionReport[] = [];
  fixtures.push(await measureFixture('01-minimal', new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/xlsx/golden/01-minimal.xlsx')))));
  fixtures.push(await measureFixture('15-mixed-complex', new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/xlsx/golden/15-mixed-complex.xlsx')))));
  fixtures.push(await measureFixture('14-large-2000', new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/xlsx/golden/14-large-2000.xlsx')))));
  const synthetic = writeXlsxBrowser(syntheticWorkbook(5000));
  fixtures.push(await measureFixture('synthetic-5000', synthetic));
  void writeXlsxParts;
  const report = {
    label,
    generatedAt: new Date().toISOString(),
    environment: {
      node: process.version,
      platform: platform(),
      release: release(),
      cpus: cpus().length,
      totalMemBytes: totalmem(),
      iterations: ITERATIONS,
      warmup: 1,
    },
    note: 'median ms over 5 measured runs after 1 warmup. editHeapDeltaBytes: heapUsed after full open→edit→undo/redo→export→reopen cycle minus before open (GC not forced).',
    fixtures,
  };
  mkdirSync(dirname(evidencePath), { recursive: true });
  writeFileSync(evidencePath, `${JSON.stringify(report, null, 2)}\n`);
  for (const item of fixtures) {
    console.log(
      `${item.fixture} (${item.bytes}B): open ${item.openMs}ms · list ${item.listMs}ms · read ${item.readMs}ms · cell.set ${item.cellSetMs}ms · range.set ${item.rangeSetMs ?? 'n/a'}ms · undo ${item.undoMs}ms · redo ${item.redoMs}ms · export ${item.exportMs}ms · reopen ${item.reopenMs}ms · heapΔ ${Math.round(item.editHeapDeltaBytes / 1024)}KB`,
    );
  }
  console.log(`증빙: ${evidencePath}`);
}

await main();
