/**
 * B403 — Open XML SDK 스키마 스윕 증빙.
 *
 * XLSX Golden 18종 원본 + 각각을 셀 1개 편집한 산출물 18종 = 36파일을
 * `ooxml-validate 0.0.5`(Open XML SDK)로 검증하고 결과를 JSON으로 남긴다.
 * (LibreOffice는 컨테이너에 없어 NOT RUN — evidence/libreoffice-probe.json)
 *
 * 실행: `npx tsx docs/engineering-b/wo-0004/tools/ooxml-sweep.ts`
 */
import { spawnSync } from 'node:child_process';
import { mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { setCellInput } from '../../../../packages/xlsx/src/browser/edit.js';
import { openWorkbook } from '../../../../packages/xlsx/src/browser/engine.js';
import { exportWorkbookPackage, openWorkbookPackage, withBaseFingerprints } from '../../../../packages/xlsx/src/browser/package.js';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../../..');
const workDir = resolve(repoRoot, 'tmp/ooxml-sweep');
const evidencePath = resolve(here, '../evidence/ooxml-validation.json');
const EDITS: Record<string, [string, string, string]> = {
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

interface ValidatorResult {
  readonly file: string;
  readonly valid: boolean;
  readonly errors: { description?: string; partUri?: string; xpath?: string }[];
}

async function main(): Promise<void> {
  rmSync(workDir, { recursive: true, force: true });
  mkdirSync(workDir, { recursive: true });
  const inventory = JSON.parse(readFileSync(resolve(repoRoot, 'fixtures/xlsx/golden/INVENTORY.json'), 'utf8')) as {
    golden: { name: string }[];
  };
  const files: { name: string; path: string }[] = [];
  for (const item of inventory.golden) {
    files.push({ name: `${item.name} (원본)`, path: resolve(repoRoot, `fixtures/xlsx/golden/${item.name}.xlsx`) });
    const target = EDITS[item.name];
    if (target === undefined) continue;
    const source = new Uint8Array(readFileSync(resolve(repoRoot, `fixtures/xlsx/golden/${item.name}.xlsx`)));
    const opened = await openWorkbook(source, `${item.name}.xlsx`);
    const pkg = withBaseFingerprints(openWorkbookPackage(source, `${item.name}.xlsx`, { structure: false }), opened.workbook);
    const report = await exportWorkbookPackage(pkg, setCellInput(opened.workbook, target[0], target[1], target[2]).workbook, {
      fileName: `${item.name}-edited.xlsx`,
    });
    const path = resolve(workDir, `${item.name}-edited.xlsx`);
    writeFileSync(path, report.bytes);
    files.push({ name: `${item.name} (편집 산출물)`, path });
  }

  const args = ['-y', 'ooxml-validate@0.0.5', '--', ...files.map((entry) => entry.path)];
  const result = spawnSync('npx', args, {
    cwd: repoRoot,
    encoding: 'utf8',
    maxBuffer: 64 * 1024 * 1024,
    env: {
      ...process.env,
      OOXML_VALIDATE_SKIP_ATTESTATION: process.env['OOXML_VALIDATE_SKIP_ATTESTATION'] ?? '1',
      DOTNET_SYSTEM_GLOBALIZATION_INVARIANT: process.env['DOTNET_SYSTEM_GLOBALIZATION_INVARIANT'] ?? '1',
    },
  });
  const stdout = result.stdout ?? '';
  const jsonStart = stdout.indexOf('{');
  if (jsonStart < 0) {
    console.error(stdout.slice(0, 2000));
    console.error(result.stderr?.slice(0, 2000));
    process.exit(1);
  }
  const parsed = JSON.parse(stdout.slice(jsonStart)) as { results?: ValidatorResult[] };
  const byPath = new Map((parsed.results ?? []).map((entry) => [resolve(entry.file), entry]));
  const rows = files.map((file) => {
    const entry = byPath.get(resolve(file.path));
    return {
      name: file.name,
      file: file.path.replace(`${repoRoot}/`, ''),
      valid: entry?.valid ?? false,
      errors: (entry?.errors ?? []).slice(0, 5),
    };
  });
  const invalid = rows.filter((row) => !row.valid);
  mkdirSync(dirname(evidencePath), { recursive: true });
  writeFileSync(
    evidencePath,
    `${JSON.stringify(
      {
        generatedAt: new Date().toISOString(),
        validator: 'ooxml-validate@0.0.5 (Open XML SDK)',
        environment: { node: process.version, env: 'OOXML_VALIDATE_SKIP_ATTESTATION=1' },
        total: rows.length,
        valid: rows.length - invalid.length,
        invalid: invalid.length,
        rows,
      },
      null,
      2,
    )}\n`,
  );
  for (const row of rows) console.log(`${row.valid ? '✓' : '✗'} ${row.name}`);
  console.log(`총 ${rows.length} · valid ${rows.length - invalid.length} · invalid ${invalid.length}`);
  if (invalid.length > 0) process.exit(1);
}

await main();
