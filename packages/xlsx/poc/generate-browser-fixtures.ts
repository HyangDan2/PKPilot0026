/**
 * WO-0001B 픽스처 생성 — **브라우저 엔진**(`src/browser`)으로 실제 `.xlsx`를 만든다.
 *
 * 실행: `npm run poc:xlsx:browser`
 * 산출물:
 *   - `fixtures/xlsx/browser-workbook.xlsx`  (E2E·단위 테스트가 여는 실물 파일)
 *   - `fixtures/xlsx/browser-workbook.json`  (같은 내용의 모델 덤프)
 *
 * ExcelJS 픽스처(`demo-workbook.xlsx`)와 달리 이 파일은 브라우저 코드 경로만으로
 * 만들어지므로, 워크벤치가 여는 파일과 테스트가 검증하는 바이트가 같은 계보를 갖는다.
 */
import { mkdir, writeFile } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { diffWorkbooks, workbookSummary } from '../src/index.js';
import type { Cell, Sheet, Workbook } from '../src/model.js';
import { writeXlsxBrowser } from '../src/browser/writer.js';
import { readXlsxBrowser } from '../src/browser/reader.js';
import { probeFormat } from '../src/browser/detect.js';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../..');
const fixtureDir = resolve(repoRoot, 'fixtures/xlsx');

const headerStyle = { bold: true, color: '#FFFFFF', fill: '#8B6CE8', align: 'center' } as const;
const totalStyle = { bold: true, fill: '#F4F1FC', numFmt: '#,##0', align: 'right' } as const;

function header(labels: readonly string[]): Cell[] {
  return labels.map((label) => ({ value: label, style: headerStyle }));
}

function buildWorkbook(): Workbook {
  const items: ReadonlyArray<readonly [string, number, number]> = [
    ['노트북', 2, 1_850_000],
    ['모니터', 3, 420_000],
    ['키보드', 5, 119_000],
  ];

  const summaryRows: Cell[][] = [
    [{ value: '브라우저 XLSX 엔진 검증', style: { bold: true, color: '#6B4CD6', align: 'center' } }, { value: null }, { value: null }, { value: null }],
    header(['항목', '수량', '단가', '금액']),
    ...items.map(([name, quantity, price], index) => {
      const rowNumber = index + 3;
      return [
        { value: name },
        { value: quantity, style: { align: 'right' } as const },
        { value: price, style: { numFmt: '#,##0', align: 'right' } as const },
        {
          value: { formula: `B${rowNumber}*C${rowNumber}`, result: quantity * price },
          style: { numFmt: '#,##0', align: 'right' } as const,
        },
      ];
    }),
    [
      { value: '합계', style: { bold: true, fill: '#F4F1FC' } },
      { value: null },
      { value: null },
      {
        value: { formula: 'SUM(D3:D5)', result: items.reduce((sum, [, quantity, price]) => sum + quantity * price, 0) },
        style: totalStyle,
      },
    ],
  ];

  const summary: Sheet = {
    name: '요약',
    rows: summaryRows,
    columns: [{ width: 16 }, { width: 10 }, { width: 14 }, { width: 16 }],
    merges: ['A1:D1'],
    frozen: { rows: 2, columns: 1 },
    tabColor: '#8B6CE8',
  };

  const notes: Sheet = {
    name: '메모',
    rows: [
      header(['번호', '메모', '상태']),
      [{ value: 1 }, { value: '브라우저에서 생성 · ExcelJS 미사용' }, { value: '완료', style: { bold: true, color: '#0F9D76' } }],
      [{ value: 2 }, { value: '수식 · 서식 · 병합 · 틀 고정 보존' }, { value: '검증', style: { bold: true, color: '#B8760A' } }],
      [{ value: 3 }, { value: '한글 · 공백   보존 · 특수문자 <&>' }, { value: null }],
    ],
    columns: [{ width: 8 }, { width: 44 }, { width: 10 }],
    frozen: { rows: 1, columns: 0 },
    tabColor: '#10B981',
  };

  return {
    meta: {
      title: 'WO-0001B 브라우저 엔진 픽스처',
      creator: 'HyangDan2',
      createdAt: '2026-12-11T13:00:00.000Z',
      generator: '@pkpilot0026/xlsx browser',
    },
    sheets: [summary, notes],
  };
}

async function main(): Promise<void> {
  await mkdir(fixtureDir, { recursive: true });
  const model = buildWorkbook();
  const bytes = writeXlsxBrowser(model);
  const parsed = await readXlsxBrowser(bytes);
  const diffs = diffWorkbooks(model, parsed, { compareFormulaResults: true });
  const probe = probeFormat(bytes, 'browser-workbook.xlsx');

  console.log('▶ 모델', workbookSummary(model));
  console.log(`▶ 파일 ${bytes.byteLength.toLocaleString()} bytes · ${probe.format} · ${probe.mainPart}`);
  console.log(`▶ 왕복 차이 ${diffs.length}건`);

  await writeFile(resolve(fixtureDir, 'browser-workbook.xlsx'), bytes);
  await writeFile(resolve(fixtureDir, 'browser-workbook.json'), `${JSON.stringify(model, null, 2)}\n`);
  console.log(`▶ 산출물\n  - ${resolve(fixtureDir, 'browser-workbook.xlsx')}\n  - ${resolve(fixtureDir, 'browser-workbook.json')}`);
}

await main();
