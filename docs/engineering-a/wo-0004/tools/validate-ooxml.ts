/**
 * WO-0004A — Open XML SDK 전수 스키마 검증 (`ooxml-validate`).
 *
 * WO-0002A의 `validate-fixtures.ts`는 4종 픽스처 + 2개 편집 산출물만 봤다. 이 도구는
 * **모든 골든 픽스처(PPTX 16 + DOCX 15)와 기존 문서 4종**, 그리고 각 픽스처에서 실제
 * 편집(A 텍스트 편집 경로)으로 만든 산출물을 같은 오라클로 검증한다. 부정 통제로
 * 필수 파트를 지운 파일이 반드시 invalid 로 나오는지도 함께 본다.
 *
 * 실행: `npx tsx docs/engineering-a/wo-0004/tools/validate-ooxml.ts`
 *   환경: CI·컨테이너 기본값으로 `OOXML_VALIDATE_SKIP_ATTESTATION=1`,
 *         libicu가 없으면 `DOTNET_SYSTEM_GLOBALIZATION_INVARIANT=1`을 켠다.
 * 출력: `docs/engineering-a/wo-0004/evidence/ooxml-validation.json`
 */
import { spawnSync } from 'node:child_process';
import { mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { basename, dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { PptxDocument } from '@pkpilot0026/pptx';
import { DocxDocument } from '@pkpilot0026/docx';
import { unzipMap, zipParts } from '@pkpilot0026/opc';

import { goldenDocx, goldenPptx, legacyDocx, legacyPptx, REPO_ROOT } from '../../../../tests/support/preservation.js';

const here = dirname(fileURLToPath(import.meta.url));
const workDir = resolve(REPO_ROOT, 'tmp/ooxml-wo-0004');
const evidencePath = resolve(here, '../evidence/ooxml-validation.json');
const VALIDATOR = 'ooxml-validate@0.0.5';

interface Case {
  name: string;
  path: string;
  expectValid: boolean;
  note: string;
}

function buildEditedPptx(path: string, out: string): string | null {
  const doc = PptxDocument.open(new Uint8Array(readFileSync(path)));
  const run = doc.findRuns('', { exact: false }).find((candidate) => candidate.text.trim().length >= 3);
  if (!run) return null;
  const result = doc.setText({
    slideIndex: run.slideIndex,
    shapeId: run.shapeId,
    paragraphIndex: run.paragraphIndex,
    runIndex: run.runIndex,
    text: `WO-0004A oracle ${run.slideIndex}`,
    expectedText: run.text,
  });
  if (!result.ok) return null;
  writeFileSync(out, doc.save());
  return out;
}

function buildEditedDocx(path: string, out: string): string | null {
  const doc = DocxDocument.open(new Uint8Array(readFileSync(path)));
  for (const paragraph of doc.paragraphs().filter((candidate) => candidate.text.trim().length >= 3).slice(0, 5)) {
    const result = doc.setParagraphText({ index: paragraph.index, text: `WO-0004A oracle ${paragraph.index}` });
    if (result.ok) {
      writeFileSync(out, doc.save());
      return out;
    }
  }
  return null;
}

function buildNegativeControl(path: string, out: string): string {
  const parts = unzipMap(new Uint8Array(readFileSync(path)));
  parts.delete('[Content_Types].xml');
  writeFileSync(out, zipParts([...parts.entries()].map(([name, data]) => ({ name, data }))));
  return out;
}

function runValidator(files: readonly string[]): Map<string, { valid: boolean; errors: string[] }> {
  const args = ['-y', VALIDATOR, '--', ...files];
  const result = spawnSync('npx', args, {
    encoding: 'utf8',
    maxBuffer: 64 * 1024 * 1024,
    env: {
      ...process.env,
      OOXML_VALIDATE_SKIP_ATTESTATION: process.env.OOXML_VALIDATE_SKIP_ATTESTATION ?? '1',
      DOTNET_SYSTEM_GLOBALIZATION_INVARIANT: process.env.DOTNET_SYSTEM_GLOBALIZATION_INVARIANT ?? '1',
    },
  });
  const stdout = result.stdout ?? '';
  const start = stdout.indexOf('{');
  const end = stdout.lastIndexOf('}');
  if (start < 0 || end < start) {
    throw new Error(`ooxml-validate 출력을 해석할 수 없다: ${stdout.slice(0, 400)} ${result.stderr ?? ''}`);
  }
  const parsed = JSON.parse(stdout.slice(start, end + 1)) as {
    results: Array<{ file: string; valid: boolean; errors: Array<{ partUri: string; description: string }> }>;
  };
  const map = new Map<string, { valid: boolean; errors: string[] }>();
  for (const entry of parsed.results) {
    map.set(resolve(entry.file), {
      valid: entry.valid,
      errors: entry.errors.map((error) => `${error.partUri}: ${error.description}`),
    });
  }
  return map;
}

function main() {
  mkdirSync(workDir, { recursive: true });
  mkdirSync(dirname(evidencePath), { recursive: true });

  const cases: Case[] = [];
  const cleanup: string[] = [];

  for (const path of [...legacyPptx(), ...goldenPptx()]) {
    cases.push({ name: basename(path), path, expectValid: true, note: 'fixture' });
    const edited = buildEditedPptx(path, resolve(workDir, `edited-${basename(path)}`));
    if (edited) {
      cases.push({ name: basename(edited), path: edited, expectValid: true, note: 'edited' });
      cleanup.push(edited);
    }
  }
  for (const path of [...legacyDocx(), ...goldenDocx()]) {
    cases.push({ name: basename(path), path, expectValid: true, note: 'fixture' });
    const edited = buildEditedDocx(path, resolve(workDir, `edited-${basename(path)}`));
    if (edited) {
      cases.push({ name: basename(edited), path: edited, expectValid: true, note: 'edited' });
      cleanup.push(edited);
    }
  }

  // 부정 통제 — 필수 파트를 지운 파일은 반드시 invalid 여야 한다.
  const negative = buildNegativeControl(resolve(REPO_ROOT, 'fixtures/pptx/golden/01-minimal.pptx'), resolve(workDir, 'negative-no-content-types.pptx'));
  cases.push({ name: 'negative-no-content-types.pptx', path: negative, expectValid: false, note: 'negative control' });
  cleanup.push(negative);

  const results = runValidator(cases.map((entry) => entry.path));
  const records = cases.map((entry) => {
    const result = results.get(resolve(entry.path));
    if (!result) throw new Error(`검증 결과가 없다: ${entry.path}`);
    return {
      name: entry.name,
      note: entry.note,
      path: entry.path.replace(`${REPO_ROOT}/`, ''),
      expectValid: entry.expectValid,
      valid: result.valid,
      passed: result.valid === entry.expectValid,
      errors: result.errors,
    };
  });

  const summary = {
    generatedAt: new Date().toISOString(),
    validator: VALIDATOR,
    total: records.length,
    fixtures: records.filter((record) => record.note === 'fixture').length,
    edited: records.filter((record) => record.note === 'edited').length,
    negativeControls: records.filter((record) => record.note === 'negative control').length,
    valid: records.filter((record) => record.valid).length,
    invalid: records.filter((record) => !record.valid).length,
    passed: records.every((record) => record.passed),
  };
  writeFileSync(evidencePath, `${JSON.stringify({ summary, records }, null, 2)}\n`);

  for (const record of records) {
    if (!record.passed) {
      console.log(`FAIL ${record.name} (expect ${record.expectValid ? 'valid' : 'invalid'})`);
      for (const error of record.errors.slice(0, 5)) console.log(`   ${error}`);
    }
  }
  console.log(
    `ooxml-validate: ${summary.total} files (fixtures ${summary.fixtures}, edited ${summary.edited}, negative ${summary.negativeControls}) — ` +
      `valid ${summary.valid}, invalid ${summary.invalid}, ${summary.passed ? 'PASS' : 'FAIL'}`,
  );
  console.log(`evidence: ${evidencePath}`);

  for (const path of cleanup) rmSync(path, { force: true });
  if (!summary.passed) process.exitCode = 1;
}

main();
