/**
 * A110 — headless 실행 경로(CLI) · WO-0002A 확장.
 *
 * CLI는 문서 연산을 직접 하지 않고 엔진에 위임한다. 여기서는 실제 프로세스로 띄워
 * 파일 읽기 → 인벤토리 → 구조 편집(exec) → 파일 쓰기 → 재열기가 이어지는지 확인한다.
 */
import { execFile } from 'node:child_process';
import { mkdtemp, readFile, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';

import { describe, expect, it, vi } from 'vitest';

// 모든 케이스가 tsx 하위 프로세스를 띄운다. 기본 5s는 병렬 실행 부하에서 간헐 초과하므로
// 이 파일에 한해 프로세스 기동 여유를 준다(단언·동작은 그대로).
vi.setConfig({ testTimeout: 20_000 });

const exec = promisify(execFile);
const repoRoot = resolve(fileURLToPath(new URL('../..', import.meta.url)));
const tsx = join(repoRoot, 'node_modules/tsx/dist/cli.mjs');
const cli = join(repoRoot, 'apps/cli/src/index.ts');

async function runCli(args: string[]): Promise<{ code: number; stdout: string }> {
  try {
    const { stdout } = await exec(process.execPath, [tsx, cli, ...args], { cwd: repoRoot, maxBuffer: 8 * 1024 * 1024 });
    return { code: 0, stdout };
  } catch (error) {
    const failure = error as { code?: number; stdout?: string };
    return { code: failure.code ?? 1, stdout: failure.stdout ?? '' };
  }
}

async function tmpDir(): Promise<string> {
  return mkdtemp(join(tmpdir(), 'pkpilot0026-cli-'));
}

describe('hd2lab-office CLI', () => {
  it('catalog가 PPTX·DOCX 계약 함수 목록을 JSON으로 낸다', async () => {
    const { code, stdout } = await runCli(['catalog']);
    expect(code).toBe(0);
    const parsed = JSON.parse(stdout) as {
      contractVersion: string;
      capabilities: { pptx: unknown; docx: unknown };
      functions: Array<{ identity: { functionId: string } }>;
    };
    const ids = parsed.functions.map((entry) => entry.identity.functionId);
    expect(parsed.contractVersion).toBe('1.0.0');
    expect(ids).toEqual(
      expect.arrayContaining([
        'pptx.text.set',
        'pptx.slide.inspect',
        'pptx.slide.add',
        'pptx.slide.duplicate',
        'pptx.slide.delete',
        'pptx.slide.move',
        'pptx.shape.addTextBox',
        'pptx.shape.setGeometry',
        'pptx.table.setCellText',
        'pptx.notes.setText',
        'pptx.image.replace',
        'pptx.presentation.create',
        'docx.text.set',
        'docx.paragraph.insert',
        'docx.paragraph.delete',
        'docx.section.setPage',
        'docx.table.setCellText',
        'docx.headerFooter.setText',
        'docx.image.replace',
        'docx.document.create',
      ]),
    );
    expect(parsed.capabilities.pptx).toBeDefined();
    expect(parsed.capabilities.docx).toBeDefined();
  });

  it('pptx inspect가 슬라이드·도형·표·런 수를 보고한다', async () => {
    const { code, stdout } = await runCli(['inspect', 'fixtures/pptx/complex-deck.pptx']);
    expect(code).toBe(0);
    const parsed = JSON.parse(stdout) as {
      ok: boolean;
      format: string;
      slides: number;
      objects: { slide: number; shape: number; table: number; run: number; notes: number; image: number };
      validation: { ok: boolean };
    };
    expect(parsed.ok).toBe(true);
    expect(parsed.format).toBe('pptx');
    expect(parsed.objects.slide).toBe(5);
    expect(parsed.objects.shape).toBe(15);
    expect(parsed.objects.table).toBe(1);
    expect(parsed.objects.run).toBe(30);
    expect(parsed.objects.notes).toBe(2);
    expect(parsed.objects.image).toBe(2);
    expect(parsed.validation.ok).toBe(true);
  });

  it('docx inspect가 문단·표·섹션·머리글 수를 보고한다', async () => {
    const { code, stdout } = await runCli(['inspect', 'fixtures/docx/complex-report.docx']);
    expect(code).toBe(0);
    const parsed = JSON.parse(stdout) as {
      format: string;
      objects: Record<string, number>;
      validation: { ok: boolean };
    };
    expect(parsed.format).toBe('docx');
    expect(parsed.objects.paragraph).toBe(11);
    expect(parsed.objects.table).toBe(1);
    expect(parsed.objects.tableCell).toBe(15);
    expect(parsed.objects.section).toBe(2);
    expect(parsed.objects.headerFooter).toBe(4);
    expect(parsed.objects.image).toBe(1);
    expect(parsed.validation.ok).toBe(true);
  });

  it('replace --out이 실제 파일을 쓰고 다시 열어 치환을 확인한다', async () => {
    const dir = await tmpDir();
    const out = join(dir, 'edited.pptx');
    const replaced = await runCli([
      'replace',
      'fixtures/pptx/complex-deck.pptx',
      'REPLACE_ME_RUN',
      'CLI_REPLACED',
      '--out',
      out,
    ]);
    expect(replaced.code).toBe(0);
    const report = JSON.parse(replaced.stdout) as { ok: boolean; replacements: number; partsChanged: string[] };
    expect(report.ok).toBe(true);
    expect(report.replacements).toBe(1);
    expect(report.partsChanged).toEqual(['ppt/slides/slide3.xml']);
    const bytes = await readFile(out);
    expect(bytes.length).toBeGreaterThan(1000);
    const found = await runCli(['find', out, 'CLI_REPLACED']);
    expect(found.code).toBe(0);
    expect((JSON.parse(found.stdout) as { value: { total: number } }).value.total).toBe(1);
  });

  it('exec로 슬라이드를 추가하고 결과 파일을 inspect로 확인한다', async () => {
    const dir = await tmpDir();
    const out = join(dir, 'added.pptx');
    const result = await runCli([
      'exec',
      'fixtures/pptx/complex-deck.pptx',
      'pptx.slide.add',
      '--request',
      '{"position":2,"title":"CLI 추가"}',
      '--out',
      out,
    ]);
    expect(result.code).toBe(0);
    const parsed = JSON.parse(result.stdout) as {
      ok: boolean;
      value: { slideIndex: number; partName: string; layoutPartName: string };
      changedParts: string[];
    };
    expect(parsed.ok).toBe(true);
    expect(parsed.value.slideIndex).toBe(2);
    expect(parsed.changedParts).toContain('ppt/presentation.xml');
    const inspected = await runCli(['inspect', out]);
    expect((JSON.parse(inspected.stdout) as { objects: { slide: number } }).objects.slide).toBe(6);
    const slides = await runCli(['slides', out, '--slide', '2']);
    expect((JSON.parse(slides.stdout) as { value: { slides: Array<{ index: number }> } }).value.slides[0]!.index).toBe(2);
  });

  it('exec로 DOCX 문단을 추가하고 재열기로 확인한다', async () => {
    const dir = await tmpDir();
    const out = join(dir, 'edited.docx');
    const result = await runCli([
      'exec',
      'fixtures/docx/complex-report.docx',
      'docx.paragraph.insert',
      '--request',
      '{"index":1,"text":"CLI 문단"}',
      '--out',
      out,
    ]);
    expect(result.code).toBe(0);
    const parsed = JSON.parse(result.stdout) as { ok: boolean; value: { index: number; partName: string } };
    expect(parsed.ok).toBe(true);
    expect(parsed.value.index).toBe(1);
    const inspected = await runCli(['inspect', out]);
    expect((JSON.parse(inspected.stdout) as { objects: { paragraph: number } }).objects.paragraph).toBe(12);
  });

  it('refs가 참조를 나열하고 resolve가 같은 객체를 해석한다', async () => {
    const listed = await runCli(['refs', 'fixtures/pptx/complex-deck.pptx', '--kind', 'shape']);
    expect(listed.code).toBe(0);
    const refs = (JSON.parse(listed.stdout) as { refs: Array<{ ref: string }> }).refs;
    expect(refs.length).toBeGreaterThan(0);
    const ref = refs[0]!.ref;
    expect(ref).toMatch(/^pkref1:pptx:shape:/);
    const resolved = await runCli(['resolve', 'fixtures/pptx/complex-deck.pptx', ref]);
    expect(resolved.code).toBe(0);
    const value = JSON.parse(resolved.stdout) as { ok: boolean; value: { found: boolean; slideIndex: number } };
    expect(value.ok).toBe(true);
    expect(value.value.found).toBe(true);
    const missing = await runCli([
      'resolve',
      'fixtures/pptx/complex-deck.pptx',
      'pkref1:pptx:shape:ppt/slides/slide1.xml?shapeId=999',
    ]);
    expect(missing.code).toBe(65);
    expect((JSON.parse(missing.stdout) as { ok: boolean }).ok).toBe(false);
  });

  it('create --format docx가 실제 DOCX를 만든다', async () => {
    const dir = await tmpDir();
    const out = join(dir, 'new.docx');
    const created = await runCli(['create', out, '--format', 'docx', '--title', 'CLI 생성']);
    expect(created.code).toBe(0);
    const bytes = await readFile(out);
    expect(bytes.subarray(0, 2).toString('latin1')).toBe('PK');
    const inspected = await runCli(['inspect', out]);
    expect((JSON.parse(inspected.stdout) as { format: string }).format).toBe('docx');
  });

  it('손상 파일은 종료 코드 65와 구조화 오류를 낸다', async () => {
    const dir = await tmpDir();
    const broken = join(dir, 'broken.pptx');
    await writeFile(broken, new Uint8Array([1, 2, 3, 4]));
    const { code, stdout } = await runCli(['inspect', broken]);
    expect(code).toBe(65);
    const parsed = JSON.parse(stdout) as { ok: boolean; error: { code: string } };
    expect(parsed.ok).toBe(false);
    expect(parsed.error.code).toBe('INVALID_PACKAGE');
  });

  it('capability가 함수·미지원 목록을 JSON으로 낸다', async () => {
    const result = await runCli(['capability', 'fixtures/docx/complex-report.docx']);
    expect(result.code).toBe(0);
    const parsed = JSON.parse(result.stdout) as {
      ok: boolean;
      value: { format: string; transaction: boolean; functions: Array<{ functionId: string }> };
    };
    expect(parsed.ok).toBe(true);
    expect(parsed.value.format).toBe('docx');
    expect(parsed.value.transaction).toBe(true);
    expect(parsed.value.functions.map((entry) => entry.functionId)).toContain('docx.batch.execute');
  });

  it('layout·chart가 레이아웃과 차트 시리즈를 낸다', async () => {
    const layout = await runCli(['layout', 'fixtures/pptx/complex-deck.pptx']);
    expect(layout.code).toBe(0);
    const layoutValue = JSON.parse(layout.stdout) as {
      value: { masters: unknown[]; layouts: Array<{ type: string | null }> };
    };
    expect(layoutValue.value.masters).toHaveLength(1);
    expect(layoutValue.value.layouts.length).toBe(11);

    const chart = await runCli(['chart', 'fixtures/pptx/complex-deck.pptx', '--slide', '4']);
    expect(chart.code).toBe(0);
    const chartValue = JSON.parse(chart.stdout) as {
      value: { charts: Array<{ chartType: string; series: Array<{ values: string[] }> }> };
    };
    expect(chartValue.value.charts[0]!.chartType).toBe('barChart');
    expect(chartValue.value.charts[0]!.series[0]!.values).toEqual(['182', '41', '96', '12']);
  });

  it('batch가 원자성 실패를 65로 보고하고 파일을 쓰지 않는다', async () => {
    const dir = await tmpDir();
    const requestFile = join(dir, 'batch.json');
    await writeFile(
      requestFile,
      JSON.stringify({
        operations: [
          { operationId: 'ok', functionId: 'pptx.text.set', request: { slideIndex: 3, shapeId: '2', paragraphIndex: 0, runIndex: 0, text: 'CLI_BATCH' } },
          { operationId: 'bad', functionId: 'pptx.slide.delete', request: { slideIndex: 99 } },
        ],
      }),
    );
    const out = join(dir, 'batch.pptx');
    const result = await runCli(['batch', 'fixtures/pptx/complex-deck.pptx', '--request-file', requestFile, '--out', out]);
    expect(result.code).toBe(65);
    const parsed = JSON.parse(result.stdout) as { ok: boolean; committed: boolean; failed: number };
    expect(parsed.ok).toBe(false);
    expect(parsed.committed).toBe(false);
    expect(parsed.failed).toBe(1);
    await expect(readFile(out)).rejects.toThrow();
  });

  it('tx run이 트랜잭션을 커밋하고 파일로 남긴다', async () => {
    const dir = await tmpDir();
    const requestFile = join(dir, 'tx.json');
    await writeFile(
      requestFile,
      JSON.stringify({
        operations: [
          { operationId: 'one', functionId: 'docx.paragraph.insert', request: { index: 1, text: 'CLI_TX_ONE' } },
          { operationId: 'two', functionId: 'docx.paragraph.insert', request: { text: 'CLI_TX_TWO' } },
        ],
      }),
    );
    const out = join(dir, 'tx.docx');
    const result = await runCli(['tx', 'fixtures/docx/complex-report.docx', 'run', '--request-file', requestFile, '--out', out]);
    expect(result.code).toBe(0);
    const parsed = JSON.parse(result.stdout) as { ok: boolean; committed: boolean; applied: Array<{ ok: boolean }> };
    expect(parsed.committed).toBe(true);
    expect(parsed.applied.every((entry) => entry.ok)).toBe(true);
    const inspected = await runCli(['inspect', out]);
    expect((JSON.parse(inspected.stdout) as { objects: { paragraph: number } }).objects.paragraph).toBe(13);
  });

  it('tx run 실패는 abort하고 파일을 쓰지 않는다', async () => {
    const dir = await tmpDir();
    const requestFile = join(dir, 'tx-bad.json');
    await writeFile(
      requestFile,
      JSON.stringify({
        operations: [
          { operationId: 'one', functionId: 'pptx.text.set', request: { slideIndex: 3, shapeId: '2', paragraphIndex: 0, runIndex: 0, text: 'CLI_TX_ABORT' } },
          { operationId: 'bad', functionId: 'pptx.slide.delete', request: { slideIndex: 99 } },
        ],
      }),
    );
    const out = join(dir, 'tx-bad.pptx');
    const result = await runCli(['tx', 'fixtures/pptx/complex-deck.pptx', 'run', '--request-file', requestFile, '--out', out]);
    expect(result.code).toBe(65);
    const parsed = JSON.parse(result.stdout) as { committed: boolean; aborted: boolean };
    expect(parsed.committed).toBe(false);
    expect(parsed.aborted).toBe(true);
    await expect(readFile(out)).rejects.toThrow();
  });

  it('check가 참조 수명주기를 판정한다', async () => {
    const listed = await runCli(['refs', 'fixtures/pptx/complex-deck.pptx', '--kind', 'shape']);
    const ref = (JSON.parse(listed.stdout) as { refs: Array<{ ref: string }> }).refs[0]!.ref;
    const result = await runCli(['check', 'fixtures/pptx/complex-deck.pptx', ref]);
    expect(result.code).toBe(0);
    const parsed = JSON.parse(result.stdout) as { value: { status: string; found: boolean } };
    expect(parsed.value.status).toBe('valid');
    expect(parsed.value.found).toBe(true);
  });

  it('실패하는 exec는 65와 계약 오류 코드를 낸다', async () => {
    const result = await runCli([
      'exec',
      'fixtures/pptx/complex-deck.pptx',
      'pptx.slide.delete',
      '--request',
      '{"slideIndex":99}',
    ]);
    expect(result.code).toBe(65);
    const parsed = JSON.parse(result.stdout) as { ok: boolean; error: { code: string } };
    expect(parsed.ok).toBe(false);
    expect(parsed.error.code).toBe('TARGET_NOT_FOUND');
  });
});

describe('hd2lab-office CLI — WO-0005A (함수 인벤토리·스키마 export·export)', () => {
  it('functions가 manifest 기반 함수 인벤토리를 낸다(파일 불필요)', async () => {
    const { code, stdout } = await runCli(['functions', '--format', 'pptx']);
    expect(code).toBe(0);
    const parsed = JSON.parse(stdout) as {
      ok: boolean;
      format: string;
      manifestDigest: string;
      functions: Array<{ functionId: string; inputSchemaId: string; outputKind: string }>;
    };
    expect(parsed.format).toBe('pptx');
    expect(parsed.manifestDigest).toMatch(/^[0-9a-f]{64}$/);
    expect(parsed.functions).toHaveLength(40);
    const setText = parsed.functions.find((entry) => entry.functionId === 'pptx.text.set')!;
    expect(setText.inputSchemaId).toBe('pptx.text.set/input@1');
    expect(setText.outputKind).toBe('execution-result');
    expect(parsed.functions.find((entry) => entry.functionId === 'pptx.presentation.create')!.outputKind).toBe('document-bytes');
  });

  it('manifest가 두 포맷의 JSON Schema를 파일로 내고 digest를 보고한다', async () => {
    const dir = await tmpDir();
    const out = join(dir, 'manifest.json');
    const { code, stdout } = await runCli(['manifest', '--out', out]);
    expect(code).toBe(0);
    const parsed = JSON.parse(stdout) as { ok: boolean; out: string; digest: string; formats: Record<string, { count: number }>; validation: { pptx: boolean; docx: boolean } };
    expect(parsed.validation).toEqual({ pptx: true, docx: true });
    expect(parsed.formats['pptx']!.count).toBe(40);
    expect(parsed.formats['docx']!.count).toBe(34);
    const written = JSON.parse(await readFile(out, 'utf8')) as { documents: Array<{ format: string; functions: unknown[] }> };
    expect(written.documents.map((entry) => entry.format)).toEqual(['docx', 'pptx']);
    expect(written.documents[1]!.functions).toHaveLength(40);
  });

  it('schema가 함수 스키마와 요청 검증 결과를 낸다', async () => {
    const ok = await runCli(['schema', 'pptx.text.set', '--request', '{"slideIndex":1,"paragraphIndex":0,"runIndex":0,"text":"x"}']);
    expect(ok.code).toBe(0);
    const okParsed = JSON.parse(ok.stdout) as { ok: boolean; requestValidation: { ok: boolean } };
    expect(okParsed.requestValidation.ok).toBe(true);

    const bad = await runCli(['schema', 'pptx.text.set', '--request', '{"slideIndex":"one"}']);
    expect(bad.code).toBe(65);
    const badParsed = JSON.parse(bad.stdout) as { ok: boolean; requestValidation: { ok: boolean; violations: Array<{ path: string }> } };
    expect(badParsed.ok).toBe(false);
    expect(badParsed.requestValidation.violations.map((entry) => entry.path)).toContain('slideIndex');
  });

  it('export가 변경 없는 문서를 원본 바이트 그대로 쓴다', async () => {
    const dir = await tmpDir();
    const out = join(dir, 'copy.pptx');
    const { code, stdout } = await runCli(['export', 'fixtures/pptx/complex-deck.pptx', '--out', out]);
    expect(code).toBe(0);
    const parsed = JSON.parse(stdout) as { ok: boolean; bytes: number; changed: boolean };
    expect(parsed.changed).toBe(false);
    const original = await readFile('fixtures/pptx/complex-deck.pptx');
    const copy = await readFile(out);
    expect(copy.length).toBe(original.length);
    expect(copy.equals(original)).toBe(true);
  });

  it('tools가 manifest에서 생성한 도구 목록을 낸다', async () => {
    const { code, stdout } = await runCli(['tools']);
    expect(code).toBe(0);
    const parsed = JSON.parse(stdout) as { toolCount: number; tools: Array<{ name: string; annotations: { destructive: boolean } }> };
    expect(parsed.toolCount).toBe(74);
    expect(parsed.tools.find((tool) => tool.name === 'pptx.text.set')!.annotations.destructive).toBe(true);
    expect(parsed.tools.find((tool) => tool.name === 'pptx.slide.inspect')!.annotations.destructive).toBe(false);
  });

  it('사용법 오류는 구조화 JSON과 종료 코드 64로 끝난다', async () => {
    const { code, stdout } = await runCli(['schema']);
    expect(code).toBe(64);
    const parsed = JSON.parse(stdout) as { ok: boolean; error: { code: string; stage: string } };
    expect(parsed.ok).toBe(false);
    expect(parsed.error.code).toBe('CLI_USAGE');
    expect(parsed.error.stage).toBe('request');
  });
});
