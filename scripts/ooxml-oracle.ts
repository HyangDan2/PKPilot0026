/**
 * CI 스키마 오라클 — Open XML SDK(`ooxml-validate`)로 실제 산출물을 재검증한다 (HANDOFF_TO_B 요청 3).
 *
 * 왜 필요한가: 파트 해시·왕복 비교는 "의미상 같은지"만 본다. 스키마 위반(예: `CT_Font` 자식 순서)은
 * 해시가 그대로여도 Excel이 복구 대화상자를 띄운다. 이 스크립트는 **긍정 통제**(우리 산출물은
 * 스키마를 통과해야 한다)와 **부정 통제**(필수 파트를 지운 파일은 반드시 실패해야 한다)를 함께 본다.
 *
 * 실행: `npm run qa:ooxml` (Node 20+; 바이너리는 Node 24에서 동작, .NET 단일 파일 40MB)
 * 환경: 오라클은 GitHub 릴리스 provenance를 gh로 확인한다. CI·컨테이너에서는
 *       `OOXML_VALIDATE_SKIP_ATTESTATION=1`(체크섬만)로 두고, libicu가 없는 환경에서는
 *       `DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1`을 켠다. 둘 다 아래에서 기본 설정한다.
 */
import { spawnSync } from 'node:child_process';
import { mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { unzipSync, zipSync } from 'fflate';
import { sha256Hex } from '@pkpilot0026/core';

import { XlsxDocument } from '../packages/xlsx/src/session.js';
import { writeXlsxBrowser } from '../packages/xlsx/src/browser/writer.js';
import { createDemoWorkbook } from '../packages/xlsx/src/demo.js';
import { openWorkbook } from '../packages/xlsx/src/browser/engine.js';
import {
  addSheetToPackage,
  exportWorkbookPackage,
  openWorkbookPackage,
  withBaseFingerprints,
} from '../packages/xlsx/src/browser/package.js';
import { addSheet, setCellInput } from '../packages/xlsx/src/browser/edit.js';
import { setChartTitle } from '../packages/xlsx/src/browser/objects.js';
import { readFileSync } from 'node:fs';


const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '..');
const workDir = resolve(repoRoot, 'tmp/ooxml-oracle');
const VALIDATOR = 'ooxml-validate@0.0.5';

interface Case {
  readonly name: string;
  readonly path: string;
  readonly expectValid: boolean;
  readonly note?: string;
}

async function buildEditedWorkbook(): Promise<Uint8Array> {
  const doc = XlsxDocument.open(writeXlsxBrowser(createDemoWorkbook()), {
    documentId: 'doc:oracle',
    validatePackage: false,
  });
  const result = await doc.setCellValue(
    doc.context(),
    { sheet: '매출 요약', address: 'B2' },
    { kind: 'number', value: 12_345_678 },
  );
  if (!result.ok) throw new Error(`편집 실패: ${result.error.code} ${result.error.message}`);
  return doc.export();
}

/** 패키지 증분 저장 산출물 — 시트를 추가하고 저장해 스키마 오라클로 검증한다. */
/** B302·B303 — 고급 픽스처를 편집해 조건부 서식·개체가 남은 산출물을 스키마 검증한다. */
async function buildAdvancedEditedWorkbook(): Promise<Uint8Array> {
  const source = new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/xlsx/advanced-workbook.xlsx')));
  const opened = await openWorkbook(source, 'advanced-workbook.xlsx');
  const pkg = withBaseFingerprints(openWorkbookPackage(source, 'advanced-workbook.xlsx'), opened.workbook);
  const edited = setCellInput(opened.workbook, '조건부', 'B7', '55');
  const report = await exportWorkbookPackage(pkg, edited.workbook, { fileName: 'advanced-edited.xlsx' });
  if (!report.verified) throw new Error(`고급 픽스처 저장 검증 실패: ${report.diffs.length}건`);
  if (report.preservedFeatures.length === 0) throw new Error('보존 기능이 보고되지 않았다.');
  return report.bytes;
}

/**
 * B408 — Golden 18종을 셀 하나씩 편집한 산출물을 만든다.
 * 원본 픽스처(정상 문서)와 편집 산출물을 모두 SDK로 검증해 스키마 회귀를 막는다.
 */
async function buildGoldenEdited(name: string, sheet: string, cell: string, value: string): Promise<string> {
  const source = new Uint8Array(readFileSync(resolve(repoRoot, `fixtures/xlsx/golden/${name}.xlsx`)));
  const opened = await openWorkbook(source, `${name}.xlsx`);
  const pkg = withBaseFingerprints(
    openWorkbookPackage(source, `${name}.xlsx`, { structure: false }),
    opened.workbook,
  );
  const edited = setCellInput(opened.workbook, sheet, cell, value);
  const report = await exportWorkbookPackage(pkg, edited.workbook, { fileName: `${name}-edited.xlsx` });
  if (!report.verified) throw new Error(`${name} 편집 산출물 검증 실패: ${report.diffs.length}건`);
  const path = resolve(workDir, `golden-${name}-edited.xlsx`);
  writeFileSync(path, report.bytes);
  return path;
}

/** B301 — 표·차트 파트를 바꾼 산출물의 스키마 검증. */
async function buildAdvancedObjectWorkbook(): Promise<Uint8Array> {
  const source = new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/xlsx/advanced-workbook.xlsx')));
  const opened = await openWorkbook(source, 'advanced-workbook.xlsx');
  let pkg = withBaseFingerprints(openWorkbookPackage(source, 'advanced-workbook.xlsx'), opened.workbook);
  pkg = setChartTitle(pkg, 'xl/charts/chart1.xml', '오라클 차트').pkg;
  const report = await exportWorkbookPackage(pkg, opened.workbook, { fileName: 'advanced-objects.xlsx' });
  if (!report.verified) throw new Error(`객체 편집 저장 검증 실패: ${report.diffs.length}건`);
  return report.bytes;
}

async function buildPackageEditedWorkbook(): Promise<Uint8Array> {
  const source = new Uint8Array(readFileSync(resolve(repoRoot, 'fixtures/xlsx/browser-workbook.xlsx')));
  const opened = await openWorkbook(source, 'browser-workbook.xlsx');
  const pkg = withBaseFingerprints(openWorkbookPackage(source, 'browser-workbook.xlsx'), opened.workbook);
  const added = addSheetToPackage(pkg, '오라클 검증');
  const model = addSheet(opened.workbook, '오라클 검증');
  const report = await exportWorkbookPackage(added.pkg, model, { fileName: 'package-edited.xlsx' });
  if (!report.verified) throw new Error(`패키지 저장 검증 실패: ${report.diffs.length}건 차이`);
  return report.bytes;
}

function corrupt(bytes: Uint8Array): Uint8Array {
  const files = unzipSync(bytes);
  delete files['[Content_Types].xml'];
  return zipSync(files, { mtime: new Date('2026-01-01T00:00:00.000Z') });
}

function runValidator(files: readonly string[]): Map<string, { valid: boolean; errors: string[] }> {
  const unique = [...new Set(files)];
  const args = ['-y', VALIDATOR, '--', ...unique];
  const result = spawnSync('npx', args, {
    cwd: repoRoot,
    encoding: 'utf8',
    maxBuffer: 32 * 1024 * 1024,
    env: {
      ...process.env,
      OOXML_VALIDATE_SKIP_ATTESTATION: process.env['OOXML_VALIDATE_SKIP_ATTESTATION'] ?? '1',
      DOTNET_SYSTEM_GLOBALIZATION_INVARIANT: process.env['DOTNET_SYSTEM_GLOBALIZATION_INVARIANT'] ?? '1',
    },
  });

  const stdout = result.stdout ?? '';
  const jsonStart = stdout.indexOf('{');
  if (jsonStart < 0) {
    throw new Error(`ooxml-validate 출력을 해석할 수 없다:\n${stdout}\n${result.stderr ?? ''}`);
  }
  const parsed = JSON.parse(stdout.slice(jsonStart));
  const out = new Map<string, { valid: boolean; errors: string[] }>();
  for (const entry of parsed.results ?? []) {
    out.set(resolve(repoRoot, entry.file), {
      valid: entry.valid === true,
      errors: (entry.errors ?? []).map((error: { description?: string; xpath?: string }) =>
        `${error.description ?? ''}${error.xpath ? ` @ ${error.xpath}` : ''}`,
      ),
    });
  }
  return out;
}

async function main(): Promise<void> {
  mkdirSync(workDir, { recursive: true });

  const generatedPath = resolve(workDir, 'generated-demo.xlsx');
  const editedPath = resolve(workDir, 'edited-session.xlsx');
  const packagePath = resolve(workDir, 'package-edited.xlsx');
  const corruptPath = resolve(workDir, 'negative-control.xlsx');
  const advancedPath = resolve(workDir, 'advanced-edited.xlsx');
  const advancedObjectsPath = resolve(workDir, 'advanced-objects.xlsx');

  const generated = writeXlsxBrowser(createDemoWorkbook());
  writeFileSync(generatedPath, generated);
  writeFileSync(editedPath, await buildEditedWorkbook());
  writeFileSync(packagePath, await buildPackageEditedWorkbook());
  writeFileSync(advancedPath, await buildAdvancedEditedWorkbook());
  writeFileSync(advancedObjectsPath, await buildAdvancedObjectWorkbook());
  writeFileSync(corruptPath, corrupt(generated));

  const inventory = JSON.parse(readFileSync(resolve(repoRoot, 'fixtures/xlsx/golden/INVENTORY.json'), 'utf8')) as {
    golden: { name: string }[];
  };
  const edits: Record<string, [string, string, string]> = {
    '01-minimal': ['Sheet1', 'B2', '4242'],
    '02-formulas': ['수식', 'A1', '99'],
    '03-styles': ['서식', 'D5', '새 값'],
    '04-merges': ['병합', 'D2', '메모'],
    '05-conditional': ['조건부', 'A8', '55'],
    '06-table': ['표', 'A8', '추가'],
    '07-chart-bar': ['데이터', 'E1', '1'],
    '08-chart-multi': ['데이터', 'E2', '2'],
    '09-images': ['그림', 'B1', '값'],
    '10-comments': ['메모', 'D1', '5'],
    '11-defined-names': ['보고서', 'F2', '7'],
    '12-panes-hidden': ['고정', 'G2', '3'],
    '13-unicode': ['유니코드', 'C1', '추가'],
    '14-large-2000': ['대량 데이터', 'B2001', '마지막 수정'],
    '15-mixed-complex': ['종합', 'A9', '메모2'],
    '16-macro-flagged': ['매크로', 'B1', '편집'],
    '17-embedded-ole': ['개체', 'B2', '42'],
    '18-external-links': ['외부', 'C1', '로컬'],
  };
  const goldenCases: Case[] = [];
  for (const item of inventory.golden) {
    goldenCases.push({
      name: `B408 golden ${item.name}`,
      path: resolve(repoRoot, `fixtures/xlsx/golden/${item.name}.xlsx`),
      expectValid: true,
      note: '원본 픽스처',
    });
    const target = edits[item.name];
    if (target === undefined) continue;
    goldenCases.push({
      name: `B408 golden ${item.name} 편집 산출물`,
      path: await buildGoldenEdited(item.name, target[0], target[1], target[2]),
      expectValid: true,
      note: '셀 1개 편집 후 패키지 증분 저장',
    });
  }

  const cases: Case[] = [
    ...goldenCases,
    {
      name: '브라우저 엔진 산출물(픽스처)',
      path: resolve(repoRoot, 'fixtures/xlsx/browser-workbook.xlsx'),
      expectValid: true,
    },
    { name: '브라우저 엔진 생성(데모)', path: generatedPath, expectValid: true },
    { name: '세션 편집 후 내보내기', path: editedPath, expectValid: true },
    {
      name: '패키지 증분 저장(시트 추가)',
      path: packagePath,
      expectValid: true,
      note: 'WO-0002B — 원본 파트 보존 경로의 스키마 검증',
    },
    {
      name: '고급 XLSX 픽스처 (조건부 서식·개체)',
      path: resolve(repoRoot, 'fixtures/xlsx/advanced-workbook.xlsx'),
      expectValid: true,
      note: 'B304 — 조건부 서식·데이터 유효성·extLst·OLE·컨트롤 포함',
    },
    {
      name: '고급 픽스처 편집 산출물 (보존 경로)',
      path: advancedPath,
      expectValid: true,
      note: 'B302·B303 — 다시 쓴 시트에서 원본 기능 유지',
    },
    {
      name: '고급 픽스처 객체 편집 산출물 (표·차트)',
      path: advancedObjectsPath,
      expectValid: true,
      note: 'B301 — 차트 제목 패치 후 스키마',
    },
    { name: '대형 워크북 (B306)', path: resolve(repoRoot, 'fixtures/xlsx/large-workbook.xlsx'), expectValid: true },
    { name: 'PPTX 기본 덱 (A 픽스처)', path: resolve(repoRoot, 'fixtures/pptx/base-deck.pptx'), expectValid: true },
    { name: 'PPTX 복합 덱 (A 픽스처)', path: resolve(repoRoot, 'fixtures/pptx/complex-deck.pptx'), expectValid: true },
    { name: 'DOCX 기본 문서 (A 픽스처)', path: resolve(repoRoot, 'fixtures/docx/base-report.docx'), expectValid: true },
    { name: 'DOCX 복합 문서 (A 픽스처)', path: resolve(repoRoot, 'fixtures/docx/complex-report.docx'), expectValid: true },
    {
      name: '부정 통제 — [Content_Types].xml 제거',
      path: corruptPath,
      expectValid: false,
      note: '스키마 오라클이 실제로 실패를 잡는지 확인',
    },
  ];

  const results = runValidator(cases.map((entry) => entry.path));
  let failures = 0;

  console.log('▶ Open XML SDK 스키마 오라클 (ooxml-validate 0.0.5)');
  for (const testCase of cases) {
    const result = results.get(testCase.path);
    if (result === undefined) {
      failures += 1;
      console.log(`  ✗ ${testCase.name}: 검증 결과 없음`);
      continue;
    }
    const matched = result.valid === testCase.expectValid;
    if (!matched) failures += 1;
    const label = matched ? '✓' : '✗';
    const expected = testCase.expectValid ? 'valid' : 'invalid';
    console.log(`  ${label} ${testCase.name}: ${result.valid ? 'valid' : 'invalid'} (기대: ${expected})${
      testCase.note === undefined ? '' : ` — ${testCase.note}`
    }`);
    for (const error of result.errors.slice(0, 3)) console.log(`      · ${error}`);
  }

  const bytes = readFileSync(generatedPath);
  console.log(`▶ 입력 식별자 sha256:${sha256Hex(new Uint8Array(bytes)).slice(0, 12)} · ${bytes.byteLength.toLocaleString()} bytes`);

  // 성공 시 임시 산출물을 지운다(부정 통제 입력 포함).
  if (failures === 0) {
    for (const name of [
      'generated-demo.xlsx',
      'edited-session.xlsx',
      'package-edited.xlsx',
      'advanced-edited.xlsx',
      'advanced-objects.xlsx',
      'negative-control.xlsx',
    ]) {
      rmSync(resolve(workDir, name), { force: true });
    }
  }

  if (failures > 0) {
    console.error(`✗ 오라클 불일치 ${failures}건`);
    process.exit(1);
  }
  console.log(`✓ 오라클 통과 (긍정 통제 ${cases.filter((entry) => entry.expectValid).length}건 · 부정 통제 1건)`);
}

await main();
