/**
 * WO-0003A 산출물 스키마 검증 — Open XML SDK `ooxml-validate` (A208/A409 선행 증거).
 *
 * 픽스처 4종 + WO-0003A 편집 산출물 2종(PPTX: 레이아웃 materialize·차트 캐시/제목·
 * cross-run·차트 분리 복제 / DOCX: 머리글 파트 생성·다단·페이지 번호·템플릿 치환)을
 * 같은 오라클로 확인한다. 임시 파일은 종료 시 삭제한다.
 *
 * 실행: npx tsx docs/engineering-a/wo-0003/tools/validate-wo-0003.ts
 */
import { spawnSync } from 'node:child_process';
import { mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { DocxDocument } from '@pkpilot0026/docx';
import { PptxDocument } from '@pkpilot0026/pptx';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../../..');
const workDir = resolve(repoRoot, 'tmp/ooxml-wo-0003');
const VALIDATOR = 'ooxml-validate@0.0.5';

mkdirSync(workDir, { recursive: true });

const fixtures = [
  'fixtures/pptx/complex-deck.pptx',
  'fixtures/pptx/base-deck.pptx',
  'fixtures/docx/complex-report.docx',
  'fixtures/docx/base-report.docx',
].map((path) => resolve(repoRoot, path));

const produced: string[] = [];

const pptx = PptxDocument.open(new Uint8Array(readFileSync(fixtures[0]!)));
pptx.addSlide({ layoutIndex: 1, title: 'oracle cover', materializePlaceholders: true });
const chart = pptx.chartInspect({ slideIndex: 4 }).charts[0]!;
pptx.chartSetSeries({ slideIndex: 4, shapeId: chart.shapeId, seriesIndex: 0, values: [11, 22, 33, 44] });
pptx.chartSetTitle({ slideIndex: 4, shapeId: chart.shapeId, title: 'oracle chart' });
pptx.crossRunReplace({ find: 'Sprint 32 — OPC layer', replace: 'oracle cross-run' });
pptx.duplicateSlide({ slideIndex: 4 });
pptx.templateFill({ values: {} });
const pptxOut = resolve(workDir, 'edited-pptx.pptx');
writeFileSync(pptxOut, pptx.save());
produced.push(pptxOut);

const docx = DocxDocument.open(new Uint8Array(readFileSync(fixtures[2]!)));
docx.insertParagraph({ index: 1, text: '{{title}}' });
docx.createHeaderFooter({ role: 'footer', type: 'first', section: 1, text: 'oracle {{org}}' });
docx.setSectionColumns({ sectionIndex: 2, count: 2, space: 720, separator: true });
docx.setSectionPageNumbering({ sectionIndex: 2, start: 5 });
docx.templateFill({ values: { title: 'oracle', org: 'HD2Lab' }, missing: 'keep' });
docx.setTableCellText({ table: 0, row: 1, col: 1, text: 'ORACLE_A3' });
const docxOut = resolve(workDir, 'edited-docx.docx');
writeFileSync(docxOut, docx.save());
produced.push(docxOut);

const files = [...fixtures, ...produced];
const run = spawnSync('npx', ['-y', VALIDATOR, '--', ...files], {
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
console.log('▶ WO-0003A 스키마 오라클 (ooxml-validate 0.0.5)');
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
