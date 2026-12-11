/**
 * WO-0000B · B004–B007 실행 PoC — ExcelJS(MIT)로 실제 `.xlsx`를 만들고 다시 읽는다.
 *
 * 실행: `npm run poc:xlsx`
 * 산출물:
 *   - `fixtures/xlsx/demo-workbook.xlsx`  (워크벤치가 여는 실제 파일)
 *   - `fixtures/xlsx/demo-workbook.json`  (같은 내용의 모델 덤프 — 사람이 읽는 기준값)
 */
import { mkdir, writeFile } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { gzipSync } from 'node:zlib';

import { diffWorkbooks, workbookSummary } from '../src/index.js';
import { createDemoWorkbook } from '../src/demo.js';
import { readXlsx, writeXlsx } from '../src/exceljs/index.js';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../..');
const fixtureDir = resolve(repoRoot, 'fixtures/xlsx');

function bench(label: string, startedAt: number): number {
  const ms = Number(process.hrtime.bigint() / 1_000_000n) - startedAt;
  console.log(`  ${label}: ${ms} ms`);
  return ms;
}

async function main(): Promise<void> {
  await mkdir(fixtureDir, { recursive: true });

  const model = createDemoWorkbook();
  console.log('▶ 모델 요약', workbookSummary(model));

  const writeStart = Number(process.hrtime.bigint() / 1_000_000n);
  const bytes = await writeXlsx(model);
  bench('ExcelJS write', writeStart);
  console.log(`  파일 크기: ${bytes.byteLength.toLocaleString()} bytes → gzip ${gzipSync(bytes).byteLength.toLocaleString()} bytes`);
  console.log(`  ZIP 시그니처: ${String.fromCharCode(bytes[0] ?? 0, bytes[1] ?? 0)}`);

  const readStart = Number(process.hrtime.bigint() / 1_000_000n);
  const parsed = await readXlsx(bytes);
  bench('ExcelJS read', readStart);

  const diffs = diffWorkbooks(model, parsed, { compareFormulaResults: true });
  console.log(`▶ 왕복 차이: ${diffs.length}건`);
  for (const diff of diffs.slice(0, 10)) {
    console.log(`  · ${diff.path} | expected=${diff.expected} | actual=${diff.actual}`);
  }

  const xlsxPath = resolve(fixtureDir, 'demo-workbook.xlsx');
  const jsonPath = resolve(fixtureDir, 'demo-workbook.json');
  await writeFile(xlsxPath, bytes);
  await writeFile(jsonPath, `${JSON.stringify(model, null, 2)}\n`);
  console.log(`▶ 산출물\n  - ${xlsxPath}\n  - ${jsonPath}`);
}

await main();
