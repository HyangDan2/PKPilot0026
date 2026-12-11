/**
 * Gate A5 — Runtime Parity & Headless Execution (WO-0005A A501~A506).
 *
 * 여기서 검증하는 것:
 *  1. 함수 스키마 manifest가 카탈로그·엔진과 일치하고 스스로 검증된다(A504)
 *  2. Headless 호출·계획이 런타임 중립적으로 동작한다(A502)
 *  3. Node와 Worker(별도 스레드)가 같은 다이제스트를 낸다(A503)
 *  4. 런타임 오류와 엔진 오류가 구분된다(A506)
 *  5. Agent(MCP) 도구 기술자가 manifest에서 생성되고 호출 경로가 같다(A502)
 *
 * 실제 Chromium 페이지·Web Worker·Workbench 페이지 패리티는
 * `docs/engineering-a/wo-0005/tools/parity-harness.mjs`가 증거 JSON을 남긴다(로컬 실행).
 */
import { execFile } from 'node:child_process';
import { readFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { promisify } from 'node:util';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import {
  CONTRACT_VERSION,
  COMMON_ERROR_CODES,
  RUNTIME_ERROR_CODES,
  type FormatFunctionManifest,
  type ParityObservation,
} from '@pkpilot0026/contracts';
import {
  PARITY_COMPARED_FIELDS,
  compareParity,
  digestJson,
  digestStable,
  errorContractDigest,
  functionInventory,
  invokeFunction,
  manifestFunction,
  runHeadlessPlan,
  sha256Hex,
  summarizeDocument,
  validateFormatManifest,
} from '@pkpilot0026/core';
import { PPTX_FUNCTIONS, PPTX_INPUT_SCHEMAS, PPTX_MANIFEST, PptxDocument, validatePptxManifest } from '@pkpilot0026/pptx';
import { DOCX_FUNCTIONS, DOCX_INPUT_SCHEMAS, DOCX_MANIFEST, DocxDocument, validateDocxManifest } from '@pkpilot0026/docx';
import { describeRuntimeFailure, nodeRuntime, openDocumentFile } from '@pkpilot0026/node-adapter';
import { createAgentTools, invokeAgentTool, toolListJson } from '@pkpilot0026/mcp-adapter';
import { validateSchema } from '@pkpilot0026/core';

import { PARITY_SCENARIOS } from './parity/scenarios.js';
import { runScenario, compareRunners } from './parity/engine-parity.js';

const execFileAsync = promisify(execFile);
const repoRoot = resolve(fileURLToPath(new URL('../..', import.meta.url)));
const tsxCli = join(repoRoot, 'node_modules/tsx/dist/cli.mjs');
const workerHost = join(repoRoot, 'tests/core/parity/worker-host.ts');

/** 별도 프로세스에서 같은 시나리오를 실행한다(`node --import tsx`). */
async function runParityProcess(): Promise<ParityObservation[]> {
  const payload = JSON.stringify({
    scenarios: PARITY_SCENARIOS,
    fixturePaths: {
      pptx: 'fixtures/pptx/complex-deck.pptx',
      docx: 'fixtures/docx/complex-report.docx',
    },
    runner: 'separate-process',
  });
  const { stdout } = await execFileAsync(process.execPath, [tsxCli, workerHost, payload], {
    cwd: repoRoot,
    maxBuffer: 32 * 1024 * 1024,
  });
  const parsed = JSON.parse(stdout.trim().split('\n').pop() ?? '{}') as { ok: boolean; observations?: ParityObservation[]; message?: string };
  if (!parsed.ok || !parsed.observations) throw new Error(`process 실패: ${parsed.message ?? 'unknown'}`);
  return parsed.observations;
}

async function bytesOf(relative: string): Promise<Uint8Array> {
  return new Uint8Array(await readFile(join(repoRoot, relative)));
}

describe('Gate A5 — A504 Function Schema Export', () => {
  it('PPTX·DOCX manifest가 카탈로그와 일치하고 스스로 검증된다', () => {
    expect(validatePptxManifest().ok).toBe(true);
    expect(validateDocxManifest().ok).toBe(true);
    expect(PPTX_MANIFEST.functions).toHaveLength(PPTX_FUNCTIONS.length);
    expect(DOCX_MANIFEST.functions).toHaveLength(DOCX_FUNCTIONS.length);
    expect(PPTX_MANIFEST.functionIds).toEqual(PPTX_FUNCTIONS.map((entry) => entry.identity.functionId));
    expect(DOCX_MANIFEST.functionIds).toEqual(DOCX_FUNCTIONS.map((entry) => entry.identity.functionId));
    expect(PPTX_MANIFEST.contractVersion).toBe(CONTRACT_VERSION);
  });

  it('모든 함수가 실제 입력 스키마를 export한다(물질화 누락 0)', () => {
    for (const manifest of [PPTX_MANIFEST, DOCX_MANIFEST]) {
      const missing = manifest.functions.filter((entry) => !entry.input.materialized).map((entry) => entry.functionId);
      expect(missing, `${manifest.format}: ${missing.join(', ')}`).toEqual([]);
    }
  });

  it('생성 함수만 document-bytes 출력을 갖는다', () => {
    const creates = PPTX_MANIFEST.functions.filter((entry) => entry.creates).map((entry) => entry.functionId);
    expect(creates).toEqual(['pptx.presentation.create']);
    for (const entry of [...PPTX_MANIFEST.functions, ...DOCX_MANIFEST.functions]) {
      expect(entry.outputKind).toBe(entry.creates ? 'document-bytes' : 'execution-result');
    }
  });

  it('manifest digest는 두 번 생성해도 같고, 손상되면 검증이 실패한다', () => {
    const again = validatePptxManifest();
    expect(again.ok).toBe(true);
    expect(PPTX_MANIFEST.digest).toBe(JSON.parse(JSON.stringify(PPTX_MANIFEST)).digest);
    const corrupted: FormatFunctionManifest = {
      ...PPTX_MANIFEST,
      functions: PPTX_MANIFEST.functions.map((entry) =>
        entry.functionId === 'pptx.text.set' ? { ...entry, errorCodes: ['NOT_A_CODE' as never] } : entry,
      ),
    };
    const verdict = validateFormatManifest(corrupted, {
      format: 'pptx',
      contractVersion: CONTRACT_VERSION,
      catalog: PPTX_FUNCTIONS,
      inputSchemas: PPTX_INPUT_SCHEMAS,
    });
    expect(verdict.ok).toBe(false);
    expect(verdict.violations.map((entry) => entry.path)).toContain('functions.pptx.text.set.errorCodes');
  });

  it('엔진 함수 인벤토리가 카탈로그 스키마 id와 실제 스키마 객체를 그대로 준다', async () => {
    const pptx = PptxDocument.open(await bytesOf('fixtures/pptx/complex-deck.pptx'));
    const docx = DocxDocument.open(await bytesOf('fixtures/docx/complex-report.docx'));
    for (const [session, catalog, registry] of [
      [pptx, PPTX_FUNCTIONS, PPTX_INPUT_SCHEMAS],
      [docx, DOCX_FUNCTIONS, DOCX_INPUT_SCHEMAS],
    ] as const) {
      const inventory = functionInventory(session)!;
      expect(inventory.length).toBe(catalog.filter((entry) => !entry.creates).length);
      for (const entry of inventory) {
        const catalogEntry = catalog.find((candidate) => candidate.identity.functionId === entry.functionId)!;
        expect(entry.schemaId).toBe(catalogEntry.inputSchemaId);
        expect(entry.inputSchema).toBe(registry[catalogEntry.inputSchemaId]);
      }
    }
  });

  it('export한 스키마가 엔진의 거부와 같은 위반을 낸다(표본 전수)', async () => {
    const cases: Array<[string, typeof PPTX_FUNCTIONS]> = [
      ['fixtures/pptx/complex-deck.pptx', PPTX_FUNCTIONS],
      ['fixtures/docx/complex-report.docx', DOCX_FUNCTIONS],
    ];
    const mismatches: string[] = [];
    for (const [fixture, catalog] of cases) {
      for (const entry of catalog) {
        if (entry.creates) continue;
        const bytes = await bytesOf(fixture);
        const session = fixture.endsWith('.pptx') ? PptxDocument.open(bytes) : DocxDocument.open(bytes);
        const exported = manifestFunction(fixture.endsWith('.pptx') ? PPTX_MANIFEST : DOCX_MANIFEST, entry.identity.functionId)!;
        const schemaVerdict = validateSchema({}, exported.input.schema);
        const result = await session.execute({ functionId: entry.identity.functionId, request: {} });
        if (!schemaVerdict.ok) {
          const engineViolations = result.ok ? null : (result.error.details?.['violations'] as unknown[] | undefined);
          if (result.ok || result.error.code !== 'INVALID_REQUEST' || !engineViolations) {
            mismatches.push(`${entry.identity.functionId}: export는 거부하지만 엔진은 ${result.ok ? '성공' : result.error.code}`);
          }
        }
      }
    }
    expect(mismatches).toEqual([]);
  });
});

describe('Gate A5 — A502 Headless Execution', () => {
  it('계획 실행이 단계별 결과·내보내기 다이제스트를 남긴다', async () => {
    const session = PptxDocument.open(await bytesOf('fixtures/pptx/complex-deck.pptx'));
    const plan = {
      planId: 'gate-a5-plan',
      steps: [
        { stepId: 'p1', functionId: 'pptx.slide.inspect', request: {} },
        { stepId: 'p2', functionId: 'pptx.text.replace', request: { find: 'REPLACE_ME_RUN', replace: 'HEADLESS_OK' } },
      ],
    };
    const result = await runHeadlessPlan(session, plan);
    expect(result.steps.map((entry) => entry.ok)).toEqual([true, true]);
    expect(result.steps[1]!.changedParts).toEqual(['ppt/slides/slide3.xml']);
    expect(result.finalRevision).toBe(result.steps[1]!.revisionAfter);
    expect(result.exported).toBe(true);
    expect(result.byteLength).toBe((await session.export()).length);
    expect(result.nonDeterministic.zipTimestamp).toBe('fixed');
  });

  it('실패한 단계 뒤는 stopOnFailure로 건너뛰고 문서를 바꾸지 않는다', async () => {
    const bytes = await bytesOf('fixtures/pptx/complex-deck.pptx');
    const session = PptxDocument.open(bytes);
    const plan = {
      planId: 'gate-a5-fail',
      steps: [
        { stepId: 'q1', functionId: 'pptx.slide.delete', request: { slideIndex: 99 } },
        { stepId: 'q2', functionId: 'pptx.text.replace', request: { find: 'REPLACE_ME_RUN', replace: 'SHOULD_NOT_APPLY' } },
      ],
    };
    const result = await runHeadlessPlan(session, plan);
    expect(result.steps[0]!.ok).toBe(false);
    expect(result.steps[1]!.ok).toBe(false);
    expect(result.steps[1]!.changedParts).toEqual([]);
    expect(Array.from(await session.export())).toEqual(Array.from(bytes));
  });

  it('no-op 계획의 export는 입력 바이트와 같다', async () => {
    const bytes = await bytesOf('fixtures/docx/complex-report.docx');
    const session = DocxDocument.open(bytes);
    const result = await runHeadlessPlan(session, { planId: 'noop', steps: [{ stepId: 'n1', functionId: 'docx.paragraph.list', request: {} }] });
    expect(result.exportDigest).toBe(sha256Hex(bytes));
    expect(result.finalRevision).toBe(summarizeDocument(session).revision);
  });

  it('호출 결과의 valueDigest는 실행 시간과 무관하다', async () => {
    const session = PptxDocument.open(await bytesOf('fixtures/pptx/complex-deck.pptx'));
    const first = await invokeFunction(session, { functionId: 'pptx.slide.inspect', request: {} });
    const second = await invokeFunction(session, { functionId: 'pptx.slide.inspect', request: {} });
    expect(first.valueDigest).toBe(second.valueDigest);
    expect(first.requestDigest).toBe(digestJson({}));
  });
});

describe('Gate A5 — A503 Browser/Worker/Node Parity', () => {
  it('같은 시나리오를 두 번 실행하면 다이제스트가 완전히 같다(결정론)', async () => {
    const fixtures = { pptx: Buffer.from(await bytesOf('fixtures/pptx/complex-deck.pptx')).toString('base64') };
    const scenarios = PARITY_SCENARIOS.filter((scenario) => scenario.format === 'pptx');
    const first = await runScenario(scenarios, fixtures, 'node-a');
    const second = await runScenario(scenarios, fixtures, 'node-b');
    for (const [index, observation] of first.entries()) {
      const twin = second[index]!;
      const verdict = compareParity([observation, twin]);
      expect(verdict.pass, JSON.stringify(verdict.differences)).toBe(true);
      expect(twin.exportDigest).toBe(observation.exportDigest);
      expect(twin.after.revision).toBe(observation.after.revision);
      expect(twin.steps.map((step) => step.valueDigest)).toEqual(observation.steps.map((step) => step.valueDigest));
    }
    expect(compareParity(first).comparedFields).toEqual([...PARITY_COMPARED_FIELDS]);
  });

  it('별도 프로세스 런타임이 Node와 같은 결과를 낸다', async () => {
    const fixtures = {
      pptx: Buffer.from(await bytesOf('fixtures/pptx/complex-deck.pptx')).toString('base64'),
      docx: Buffer.from(await bytesOf('fixtures/docx/complex-report.docx')).toString('base64'),
    };
    const nodeRuns = await runScenario(PARITY_SCENARIOS, fixtures, 'node');
    const workerRuns = await runParityProcess();
    expect(workerRuns).toHaveLength(PARITY_SCENARIOS.length);
    const verdict = compareRunners({ node: nodeRuns, worker: workerRuns });
    expect(verdict.pass, JSON.stringify(verdict.scenarios)).toBe(true);
    expect(workerRuns[0]!.runner).toBe('separate-process');
    expect(nodeRuns[0]!.runner).toBe('node');
  });

  it('패리티 관측은 실행 시간을 비교 대상에서 뺀다', () => {
    const verdict = compareParity([]);
    expect(verdict.pass).toBe(false);
    expect(verdict.excludedFields).toContain('nonDeterministic');
    expect(verdict.comparedFields).toContain('exportDigest');
  });
});

describe('Gate A5 — A506 Runtime Error Contract', () => {
  it('런타임 오류 코드는 엔진 코드와 섞이지 않는다', () => {
    const engineCodes = COMMON_ERROR_CODES.map((entry) => entry.code);
    const runtimeCodes = RUNTIME_ERROR_CODES.map((entry) => entry.code);
    expect(runtimeCodes.filter((code) => (engineCodes as string[]).includes(code))).toEqual([]);
    expect(errorContractDigest()).toBe(errorContractDigest());
  });

  it('Node 어댑터가 파일 오류를 RUNTIME_*로, 엔진 오류를 engine 단계로 보고한다', async () => {
    const missing = await openDocumentFile('fixtures/does-not-exist.pptx').then(
      () => null,
      (error) => error,
    );
    const report = describeRuntimeFailure(missing);
    expect(report.code).toBe('RUNTIME_IO_NOT_FOUND');
    expect(report.stage).toBe('io');
    expect(report.documentUnchanged).toBe(true);

    // OOXML이 아닌 파일은 포맷 단계에서 끝난다(엔진을 부르지 않는다).
    const notOffice = await openDocumentFile('package.json').then(
      () => null,
      (error) => describeRuntimeFailure(error),
    );
    expect(notOffice?.code).toBe('RUNTIME_INVALID_CONTAINER');
    expect(notOffice?.stage).toBe('format');
    expect(notOffice?.engineCode).toBe('INVALID_PACKAGE');
  });

  it('같은 실패가 pptx·docx에서 같은 코드를 낸다', async () => {
    const pptx = PptxDocument.open(await bytesOf('fixtures/pptx/complex-deck.pptx'));
    const docx = DocxDocument.open(await bytesOf('fixtures/docx/complex-report.docx'));
    const a = await invokeFunction(pptx, { functionId: 'pptx.slide.delete', request: { slideIndex: 99 } });
    const b = await invokeFunction(docx, { functionId: 'docx.paragraph.delete', request: { index: 999 } });
    expect(a.error?.code).toBe('TARGET_NOT_FOUND');
    expect(b.error?.code).toBe('TARGET_NOT_FOUND');
    expect(a.ok || b.ok).toBe(false);
  });

  it('Node 어댑터는 없는 능력을 보고하고, 있는 능력을 실제로 수행한다', async () => {
    expect(nodeRuntime.kind).toBe('node');
    expect(nodeRuntime.capabilities.readPath).toBe(true);
    expect(nodeRuntime.capabilities.download).toBe(false);
    expect(nodeRuntime.formats()).toEqual(['pptx', 'docx']);
    await expect(nodeRuntime.open('xlsx', await bytesOf('fixtures/pptx/complex-deck.pptx'))).rejects.toThrow(/엔진/);
    const opened = await nodeRuntime.open('pptx', await bytesOf('fixtures/pptx/complex-deck.pptx'));
    expect(opened.format).toBe('pptx');
    expect(opened.inspect().format).toBe('pptx');
  });
});

describe('Gate A5 — Agent/MCP 실행 경로', () => {
  it('도구 기술자는 manifest에서 생성되고 쓰기/조회를 구분한다', () => {
    const list = toolListJson([PPTX_MANIFEST, DOCX_MANIFEST]);
    expect(list.count).toBe(PPTX_MANIFEST.functions.length + DOCX_MANIFEST.functions.length);
    const tools = createAgentTools([PPTX_MANIFEST]);
    const setText = tools.find((tool) => tool.name === 'pptx.text.set')!;
    const inspect = tools.find((tool) => tool.name === 'pptx.slide.inspect')!;
    expect(setText.annotations.destructive).toBe(true);
    expect(inspect.annotations.destructive).toBe(false);
    expect(setText.inputSchema).toBe(PPTX_MANIFEST.functions.find((entry) => entry.functionId === 'pptx.text.set')!.input.schema);
    expect(list.digest).toHaveLength(64);
  });

  it('도구 호출이 headless 경로와 같은 결과를 낸다', async () => {
    const session = PptxDocument.open(await bytesOf('fixtures/pptx/complex-deck.pptx'));
    const viaTool = await invokeAgentTool(session, 'pptx.text.replace', { find: 'REPLACE_ME_RUN', replace: 'AGENT_OK' }, { includeDocument: true });
    expect(viaTool.ok).toBe(true);
    expect(viaTool.changedParts).toEqual(['ppt/slides/slide3.xml']);
    expect(viaTool.document?.byteLength).toBeGreaterThan(0);
    expect(viaTool.document?.sha256).toMatch(/^[0-9a-f]{64}$/);
    const unknown = await invokeAgentTool(session, 'pptx.not.a.function', {});
    expect(unknown.ok).toBe(false);
    expect(unknown.error?.code).toBe('UNSUPPORTED_FEATURE');
  });
});
