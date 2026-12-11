/**
 * A110 — headless 실행 경로(CLI).
 *
 * CLI는 문서 연산을 직접 하지 않고 엔진에 위임한다. 여기서는 실제 프로세스로 띄워
 * 파일 읽기 → 인벤토리 → 치환 → 파일 쓰기 → 재열기가 이어지는지 확인한다.
 */
import { execFile } from 'node:child_process';
import { mkdtemp, readFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';

import { describe, expect, it } from 'vitest';

const exec = promisify(execFile);
const repoRoot = resolve(fileURLToPath(new URL('../..', import.meta.url)));
const tsx = join(repoRoot, 'node_modules/tsx/dist/cli.mjs');
const cli = join(repoRoot, 'apps/cli/src/index.ts');

async function runCli(args: string[]): Promise<{ code: number; stdout: string }> {
  try {
    const { stdout } = await exec(process.execPath, [tsx, cli, ...args], { cwd: repoRoot });
    return { code: 0, stdout };
  } catch (error) {
    const failure = error as { code?: number; stdout?: string };
    return { code: failure.code ?? 1, stdout: failure.stdout ?? '' };
  }
}

describe('hd2lab-office CLI', () => {
  it('catalog가 계약 함수 목록을 JSON으로 낸다', async () => {
    const { code, stdout } = await runCli(['catalog']);
    expect(code).toBe(0);
    const parsed = JSON.parse(stdout) as { functions: Array<{ identity: { functionId: string } }> };
    const ids = parsed.functions.map((entry) => entry.identity.functionId);
    expect(ids).toEqual(
      expect.arrayContaining([
        'pptx.text.set',
        'pptx.text.setBatch',
        'pptx.text.find',
        'pptx.text.replace',
        'pptx.slide.inspect',
        'pptx.presentation.create',
      ]),
    );
  });

  it('inspect가 슬라이드·도형·표·런 수를 보고한다', async () => {
    const { code, stdout } = await runCli(['inspect', 'fixtures/pptx/complex-deck.pptx']);
    expect(code).toBe(0);
    const parsed = JSON.parse(stdout) as {
      ok: boolean;
      slides: number;
      objects: { shapes: number; tables: number; runs: number };
      validation: { ok: boolean };
    };
    expect(parsed.ok).toBe(true);
    expect(parsed.slides).toBe(5);
    expect(parsed.objects).toEqual({ slides: 5, shapes: 15, tables: 1, runs: 30 });
    expect(parsed.validation.ok).toBe(true);
  });

  it('replace --out이 실제 파일을 쓰고 다시 열어 치환을 확인한다', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'pkpilot0026-cli-'));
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
    const foundReport = JSON.parse(found.stdout) as { value: { total: number } };
    expect(foundReport.value.total).toBe(1);
  });

  it('손상 파일은 종료 코드 65와 구조화 오류를 낸다', async () => {
    const dir = await mkdtemp(join(tmpdir(), 'pkpilot0026-cli-'));
    const broken = join(dir, 'broken.pptx');
    const { writeFile } = await import('node:fs/promises');
    await writeFile(broken, new Uint8Array([1, 2, 3, 4]));
    const { code, stdout } = await runCli(['inspect', broken]);
    expect(code).toBe(65);
    const parsed = JSON.parse(stdout) as { ok: boolean; error: { code: string } };
    expect(parsed.ok).toBe(false);
    expect(parsed.error.code).toBe('INVALID_PACKAGE');
  });
});
