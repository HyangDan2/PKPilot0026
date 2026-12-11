/**
 * WO-0005A — Gate A5 런타임 패리티 증거 생성기 (A503).
 *
 * **같은 번들**을 네 런타임에 올려 같은 시나리오를 실행하고 다이제스트를 비교한다:
 *
 *   1. Node (번들 자체를 Node에서 실행 — 코드 경로 분기 금지)
 *   2. Chromium 페이지(정적 Workbench 문서 위)
 *   3. Web Worker (DOM 없음, `self`만)
 *   4. 빌드된 Workbench 페이지(있다면 — B의 정적 산출물 위에서도 같은 결과)
 *
 * 비교 항목은 `PARITY_COMPARED_FIELDS`(문서·객체 인벤토리, 명령 결과, Capability,
 * 오류 계약, 변경 파트, 트랜잭션 결과, export 바이트)다. 실행 시간은 비교하지 않는다.
 *
 * 실행:
 *   npm run build            # Workbench 페이지까지 검사하려면
 *   node docs/engineering-a/wo-0005/tools/parity-harness.mjs
 *
 * 종료 코드: 0 = 전 런타임 동일, 1 = 패리티 불일치, 2 = 환경 문제(Chromium 없음 등).
 */
import { mkdtempSync, readFileSync, unlinkSync, writeFileSync, existsSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../../..');
const require = createRequire(join(repoRoot, 'package.json'));

const esbuild = require('esbuild');
const { chromium } = require('@playwright/test');

const fixturePaths = {
  pptx: 'fixtures/pptx/complex-deck.pptx',
  docx: 'fixtures/docx/complex-report.docx',
};

const fixtures = Object.fromEntries(
  Object.entries(fixturePaths).map(([format, path]) => [format, readFileSync(join(repoRoot, path)).toString('base64')]),
);

const entryPath = join(repoRoot, '.parity-entry.ts');
writeFileSync(
  entryPath,
  `import { PARITY_SCENARIOS } from './tests/core/parity/scenarios.ts';
import { runScenario, compareRunners } from './tests/core/parity/engine-parity.ts';

const api = { PARITY_SCENARIOS, runScenario, compareRunners };
(globalThis as unknown as Record<string, unknown>)['parityEngine'] = api;
export default api;
`,
);

let bundle;
try {
  const built = await esbuild.build({
    entryPoints: [entryPath],
    bundle: true,
    format: 'iife',
    globalName: 'PARITY',
    platform: 'browser',
    target: 'es2022',
    write: false,
    logLevel: 'error',
    metafile: true,
  });
  bundle = built.outputFiles[0].text;
  var metafile = built.metafile;
} finally {
  unlinkSync(entryPath);
}

const nodeBuiltins = Object.keys(metafile.inputs).filter(
  (input) => input.startsWith('node:') || /^(fs|path|os|stream|buffer|crypto|url|util|https|child_process)\//.test(input),
);

// 1) Node — 같은 번들을 그대로 실행한다.
const nodeApi = new Function(`${bundle}\nreturn globalThis.parityEngine;`)();
const nodeRuns = {};
for (const format of ['pptx', 'docx']) {
  nodeRuns[format] = await nodeApi.runScenario(
    nodeApi.PARITY_SCENARIOS.filter((scenario) => scenario.format === format),
    fixtures,
    'node',
    ['readPath'],
  );
}

const browser = await chromium.launch({ args: ['--no-sandbox'] });
let pageRuns;
let workerRuns;
let workbenchRuns = null;

try {
  const page = await browser.newPage();
  await page.addScriptTag({ content: bundle });
  pageRuns = {};
  for (const format of ['pptx', 'docx']) {
    pageRuns[format] = await page.evaluate(
      async ([format, fixturesPayload]) => {
        const api = globalThis.parityEngine;
        return api.runScenario(
          api.PARITY_SCENARIOS.filter((scenario) => scenario.format === format),
          fixturesPayload,
          'chromium-page',
          ['dom', 'blob', 'worker'],
        );
      },
      [format, fixtures],
    );
  }

  // 3) Web Worker — DOM이 없는 런타임에서 같은 번들.
  workerRuns = await page.evaluate(
    async ([bundleCode, fixturesPayload, happy]) => {
      const workerCode = `${bundleCode}
        self.onmessage = async (event) => {
          try {
            const api = globalThis.parityEngine;
            const result = await api.runScenario(
              api.PARITY_SCENARIOS.filter((scenario) => scenario.format === event.data.format),
              event.data.fixtures,
              'chromium-worker',
              ['worker'],
            );
            self.postMessage({ ok: true, result });
          } catch (error) {
            self.postMessage({ ok: false, message: String(error && error.stack ? error.stack : error) });
          }
        };`;
      const worker = new Worker(URL.createObjectURL(new Blob([workerCode], { type: 'text/javascript' })));
      const run = (format) =>
        new Promise((resolvePromise) => {
          worker.onmessage = (event) => resolvePromise(event.data);
          worker.postMessage({ format, fixtures: fixturesPayload });
        });
      const out = {};
      for (const format of happy) {
        const message = await run(format);
        if (!message.ok) throw new Error(message.message);
        out[format] = message.result;
      }
      worker.terminate();
      return out;
    },
    [bundle, fixtures, ['pptx', 'docx']],
  );

  // 4) B의 정적 Workbench 페이지에서도 (빌드가 있으면)
  const workbenchHtml = join(repoRoot, 'apps/workbench/dist/index.html');
  if (existsSync(workbenchHtml)) {
    const workbench = await browser.newPage();
    await workbench.goto(`file://${workbenchHtml}`);
    await workbench.addScriptTag({ content: bundle });
    workbenchRuns = {};
    for (const format of ['pptx', 'docx']) {
      workbenchRuns[format] = await workbench.evaluate(
        async ([format, fixturesPayload]) => {
          const api = globalThis.parityEngine;
          return api.runScenario(
            api.PARITY_SCENARIOS.filter((scenario) => scenario.format === format),
            fixturesPayload,
            'workbench-page',
            ['dom', 'workbench'],
          );
        },
        [format, fixtures],
      );
    }
  }
} finally {
  await browser.close();
}

// 비교 — 포맷별로 모든 런타임을 첫 번째와 대조.
const comparison = {};
let pass = true;
for (const format of ['pptx', 'docx']) {
  const runs = { node: nodeRuns[format], page: pageRuns[format], worker: workerRuns[format] };
  if (workbenchRuns) runs.workbench = workbenchRuns[format];
  const names = Object.keys(runs);
  const perScenario = {};
  const scenarioIds = runs.node.map((entry) => entry.scenarioId);
  for (const scenarioId of scenarioIds) {
    const observations = names.map((name) => runs[name].find((entry) => entry.scenarioId === scenarioId));
    const verdict = nodeApi.compareRunners(
      Object.fromEntries(names.map((name, index) => [name, [observations[index]]])),
    );
    perScenario[scenarioId] = verdict.scenarios[scenarioId];
    if (!verdict.pass) pass = false;
  }
  comparison[format] = { runners: names, scenarios: perScenario };
}

const evidence = {
  workOrder: 'WO-0005A',
  gate: 'A5',
  generatedAt: new Date().toISOString(),
  bundle: { bytes: bundle.length, nodeBuiltins },
  fixtures: fixturePaths,
  runners: ['node', 'chromium-page', 'chromium-worker', ...(workbenchRuns ? ['workbench-page'] : [])],
  comparison,
  observations: {
    node: nodeRuns,
    page: pageRuns,
    worker: workerRuns,
    ...(workbenchRuns ? { workbench: workbenchRuns } : {}),
  },
  pass,
};

const outPath = join(repoRoot, 'docs/engineering-a/wo-0005/evidence/parity.json');
writeFileSync(outPath, `${JSON.stringify(evidence, null, 2)}\n`);

const summary = Object.fromEntries(
  Object.entries(comparison).map(([format, value]) => [
    format,
    Object.fromEntries(Object.entries(value.scenarios).map(([id, verdict]) => [id, verdict.pass ? 'PASS' : `FAIL(${verdict.differences})`])),
  ]),
);
console.log(JSON.stringify({ pass, nodeBuiltins, bundleBytes: bundle.length, runners: evidence.runners, summary }, null, 2));
process.exit(pass ? 0 : 1);
