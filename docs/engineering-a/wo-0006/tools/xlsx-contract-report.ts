/**
 * G04 증빙 생성기 — XLSX 계약 호환성 검증 (WO-0006A).
 *
 * `tests/support/xlsx-contract.ts`의 `verifyXlsxContract()`를 그대로 호출해
 * `docs/engineering-a/wo-0006/evidence/xlsx-contract.json`을 쓴다. 테스트와 증빙이
 * 같은 코드를 쓰므로 두 숫자가 갈라지지 않는다.
 *
 * 실행: `npx tsx docs/engineering-a/wo-0006/tools/xlsx-contract-report.ts`
 */
import { mkdir, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';

import { verifyXlsxContract } from '../../../../tests/support/xlsx-contract.js';

async function main(): Promise<void> {
  const repoRoot = resolve(new URL('../../../../', import.meta.url).pathname);
  const outPath = join(repoRoot, 'docs/engineering-a/wo-0006/evidence/xlsx-contract.json');

  const report = await verifyXlsxContract(repoRoot);
  await mkdir(dirname(outPath), { recursive: true });
  await writeFile(outPath, `${JSON.stringify(report, null, 2)}\n`, 'utf8');

  const failed = report.checks.filter((check) => !check.ok);
  console.log(
    `G04 XLSX 계약 호환성: ${report.checks.length - failed.length}/${report.checks.length} PASS → ${report.ok ? 'PASS' : 'FAIL'}`,
  );
  for (const check of failed) console.log(`  FAIL ${check.id} ${check.title} — ${check.detail}`);
  console.log(`증빙: ${outPath}`);
  process.exitCode = report.ok ? 0 : 1;
}

void main();
