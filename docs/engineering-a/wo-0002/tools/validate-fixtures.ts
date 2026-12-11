/**
 * A 소유 픽스처 스키마 검증 — Open XML SDK `ooxml-validate` (WO-0002A A208).
 *
 * B의 `npm run qa:ooxml`(scripts/ooxml-oracle.ts)은 XLSX 산출물 긍정/부정 통제만 본다.
 * 이 도구는 A가 소유한 PPTX·DOCX 픽스처가 **스키마 valid**임을 고정하고,
 * 편집 결과(선택 경로)도 같은 오라클로 확인한다.
 *
 * 실행: npx tsx docs/engineering-a/wo-0002/tools/validate-fixtures.ts [--edited]
 *   --edited  : 픽스처를 실제로 편집·재저장한 산출물까지 검증(임시 파일은 종료 시 삭제)
 *
 * 환경: CI·컨테이너에서는 `OOXML_VALIDATE_SKIP_ATTESTATION=1`,
 *       libicu가 없으면 `DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1` (기본값으로 설정한다).
 */
import { spawnSync } from 'node:child_process';
import { mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { DocxDocument } from '@pkpilot0026/docx';
import { PptxDocument } from '@pkpilot0026/pptx';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../../..');
const workDir = resolve(repoRoot, 'tmp/ooxml-fixtures');
const VALIDATOR = 'ooxml-validate@0.0.5';
const edited = process.argv.includes('--edited');

mkdirSync(workDir, { recursive: true });

const fixtures = [
  'fixtures/pptx/complex-deck.pptx',
  'fixtures/pptx/base-deck.pptx',
  'fixtures/docx/complex-report.docx',
  'fixtures/docx/base-report.docx',
].map((path) => resolve(repoRoot, path));

const produced: string[] = [];
if (edited) {
  const pptx = PptxDocument.open(new Uint8Array(readFileSync(fixtures[0]!)));
  pptx.addSlide({ title: 'oracle' });
  const box = pptx.addTextBox({ slideIndex: 1, x: 0, y: 0, cx: 100000, cy: 100000, text: 'oracle' });
  if (!box.ok) throw new Error(box.error.message);
  pptx.setShapeGeometry({ slideIndex: 1, shapeId: box.value.shapeId, cx: 200000, rotation: 5 });
  pptx.setTableCellText({ slideIndex: 2, shapeId: '3', row: 1, col: 1, text: 'ORACLE' });
  pptx.setNotesText({ slideIndex: 4, text: 'oracle notes' });
  pptx.duplicateSlide({ slideIndex: 1 });
  pptx.deleteSlide({ slideIndex: 2 });
  const pptxOut = resolve(workDir, 'edited-pptx.pptx');
  writeFileSync(pptxOut, pptx.save());
  produced.push(pptxOut);

  const docx = DocxDocument.open(new Uint8Array(readFileSync(fixtures[2]!)));
  docx.insertParagraph({ index: 1, text: 'oracle 문단' });
  docx.setParagraphText({ index: 2, text: 'oracle 교체' });
  docx.setSectionPage({ sectionIndex: 2, orientation: 'landscape', width: 16838, height: 11906 });
  docx.setTableCellText({ table: 0, row: 1, col: 1, text: 'ORACLE' });
  docx.insertTableRow({ table: 0, at: 0 });
  docx.deleteTableRow({ table: 0, row: 1 });
  docx.setHeaderFooterText({ role: 'header', paragraphIndex: 0, runIndex: 0, text: 'oracle 머리글' });
  const docxOut = resolve(workDir, 'edited-docx.docx');
  writeFileSync(docxOut, docx.save());
  produced.push(docxOut);
}

const files = [...fixtures, ...produced];
const args = ['-y', VALIDATOR, '--', ...files];
const run = spawnSync('npx', args, {
  cwd: repoRoot,
  encoding: 'utf8',
  maxBuffer: 32 * 1024 * 1024,
  env: {
    ...process.env,
    OOXML_VALIDATE_SKIP_ATTESTATION: process.env['OOXML_VALIDATE_SKIP_ATTESTATION'] ?? '1',
    DOTNET_SYSTEM_GLOBALIZATION_INVARIANT: process.env['DOTNET_SYSTEM_GLOBALIZATION_INVARIANT'] ?? '1',
  },
});

const stdout = run.stdout ?? '';
const jsonStart = stdout.indexOf('{');
if (jsonStart < 0) {
  console.error(`ooxml-validate 출력을 해석할 수 없다:\n${stdout}\n${run.stderr ?? ''}`);
  process.exit(1);
}
const parsed = JSON.parse(stdout.slice(jsonStart)) as {
  results?: Array<{ file: string; valid: boolean; errors?: Array<{ description?: string; xpath?: string }> }>;
};

let failures = 0;
console.log('▶ A 픽스처 스키마 오라클 (ooxml-validate 0.0.5)');
for (const entry of parsed.results ?? []) {
  const label = entry.valid ? '✓ valid' : '✗ INVALID';
  console.log(`  ${label}  ${entry.file.replace(`${repoRoot}/`, '')}`);
  if (!entry.valid) {
    failures += 1;
    for (const error of (entry.errors ?? []).slice(0, 4)) {
      console.log(`      · ${error.description ?? ''}${error.xpath ? ` @ ${error.xpath}` : ''}`);
    }
  }
}

if (failures === 0) {
  for (const file of produced) rmSync(file, { force: true });
  console.log(`✓ ${(parsed.results ?? []).length}건 모두 valid`);
} else {
  console.error(`✗ invalid ${failures}건`);
  process.exit(1);
}
