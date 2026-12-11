/**
 * WO-0001A — Gate A1 브라우저 실행 증거.
 *
 * 같은 엔진 번들을 (1) Node, (2) Chromium 페이지, (3) Web Worker, (4) **B의 정적
 * Workbench 페이지**에 올려 Gate A1의 핵심 시나리오를 실행하고 결과 해시를 비교한다.
 *
 * 확인 항목:
 *  - 기존 PPTX Import + 구조 검증
 *  - Slide / Shape 인벤토리
 *  - 지정 텍스트 편집(text.set) · 치환(text.replace)
 *  - Export / Reopen 무결성, 비대상 파트 바이트 보존(61 → 1 파트 변경)
 *  - No-op export가 원본 바이트와 동일
 *  - 브라우저 번들에 Node 빌트인 0개
 *
 * 실행:
 *   CHROMIUM_PATH=/path/to/chrome node docs/engineering-a/wo-0001/tools/browser-gate-a1.mjs
 */
import { mkdtempSync, readFileSync, unlinkSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../../..');
const require = createRequire(join(repoRoot, 'package.json'));

const esbuild = require('esbuild');
const { chromium } = require('@playwright/test');

const pptx = new Uint8Array(readFileSync(join(repoRoot, 'fixtures/pptx/complex-deck.pptx')));
const workbenchHtml = join(repoRoot, 'apps/workbench/dist/index.html');

const workDir = mkdtempSync(join(tmpdir(), 'pkpilot0026-gate-a1-'));
const entryPath = join(repoRoot, '.gate-a1-entry.ts');
writeFileSync(
  entryPath,
  `import { PptxDocument } from '@pkpilot0026/pptx';
import { sha256Hex } from '@pkpilot0026/core';
import { buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';

function summarize(bytes: Uint8Array, label: string) {
  const doc = PptxDocument.open(bytes);
  const slides = doc.slides();
  const shapes = slides.flatMap((slide) => doc.shapes(slide.position));
  const before = unzipMap(bytes);
  const noop = doc.save();

  const found = doc.findText({ text: 'REPLACE_ME_RUN' });
  if (!found.ok) throw new Error(found.error.code + ':' + found.error.message);
  const target = found.value.matches[0];
  if (!target) throw new Error('fixture target not found');

  const replaced = doc.replaceText({ find: 'REPLACE_ME_RUN', replace: 'GATE_A1_' + label });
  if (!replaced.ok) throw new Error(replaced.error.code + ':' + replaced.error.message);

  const edited = doc.save();
  const changed = diffManifests(buildManifest(before), buildManifest(unzipMap(edited)));
  const reopened = PptxDocument.open(edited);
  const validation = reopened.validate();

  return {
    label,
    runtime: typeof document === 'undefined' ? 'worker' : 'page',
    slides: slides.length,
    shapes: shapes.length,
    tables: shapes.filter((shape) => shape.table !== null).length,
    runs: shapes.reduce((sum, shape) => sum + shape.runCount, 0),
    noOpIdentical: noop.length === bytes.length && sha256Hex(noop) === sha256Hex(bytes),
    changedParts: [...changed.added, ...changed.removed, ...changed.changed].sort(),
    unchangedParts: changed.unchanged.length,
    editHash: sha256Hex(edited),
    replacedCount: replaced.value.replacements.length,
    textAfter: reopened.findText({ text: 'GATE_A1_' + label }).ok
      ? reopened.findText({ text: 'GATE_A1_' + label }).value.total
      : -1,
    validationOk: validation.ok,
    validationErrors: validation.errors,
    reopenHash: sha256Hex(reopened.save()),
    shapeSample: shapes.slice(0, 3).map((shape) => ({
      kind: shape.elementKind,
      id: shape.shapeId,
      w: shape.geometry ? Math.round(shape.geometry.cx) : null,
      text: shape.text.slice(0, 24),
    })),
  };
}

export function runGate(bytes: Uint8Array) {
  return summarize(bytes, 'browser');
}

export function createDeck() {
  return import('@pkpilot0026/pptx/create').then(async (mod) => {
    const created = await mod.createPptx({
      title: 'Gate A1',
      slides: [{ title: '표지' }, { title: '내용', bullets: ['항목 1', '항목 2'], table: [['A', 'B'], ['1', '2']] }],
    });
    const doc = PptxDocument.open(created);
    const shapes = doc.slides().flatMap((slide) => doc.shapes(slide.position));
    return {
      bytes: created.length,
      slides: doc.slides().length,
      shapes: shapes.length,
      tables: shapes.filter((shape) => shape.table !== null).length,
      validationOk: doc.validate().ok,
      hash: sha256Hex(created),
    };
  });
}
`,
);

const built = await esbuild.build({
  entryPoints: [entryPath],
  bundle: true,
  format: 'iife',
  globalName: 'GATE',
  platform: 'browser',
  target: 'es2022',
  write: false,
  logLevel: 'error',
  metafile: true,
});
const bundle = built.outputFiles[0].text;
writeFileSync(join(workDir, 'bundle.js'), bundle);

const nodeBuiltins = Object.keys(built.metafile.inputs).filter(
  (input) => input.startsWith('node:') || /^(fs|path|os|stream|buffer|crypto|url|util|https|child_process)\//.test(input),
);

// Node 기준 실행도 같은 번들로 돌린다(코드 경로 분기 금지).
const nodeModule = new Function(`${bundle}\nreturn GATE;`)();
const nodeResult = nodeModule.runGate(pptx);
const nodeCreated = await nodeModule.createDeck();

const browser = await chromium.launch({
  ...(process.env.CHROMIUM_PATH ? { executablePath: process.env.CHROMIUM_PATH } : {}),
  args: ['--no-sandbox'],
});

const b64 = (bytes) => Buffer.from(bytes).toString('base64');
const decodeInPage = (value) => Uint8Array.from(atob(value), (char) => char.charCodeAt(0));

const page = await browser.newPage();
await page.addScriptTag({ content: bundle });
const pageResult = await page.evaluate(
  ([payload]) => GATE.runGate(Uint8Array.from(atob(payload), (char) => char.charCodeAt(0))),
  [b64(pptx)],
);
const pageCreated = await page.evaluate(() => GATE.createDeck());

// B의 정적 Workbench 문서 안에서도 같은 번들이 돈다.
const workbench = await browser.newPage();
const workbenchExists = readFileSync(workbenchHtml, 'utf8').length > 0;
await workbench.goto(`file://${workbenchHtml}`);
await workbench.addScriptTag({ content: bundle });
const workbenchResult = await workbench.evaluate(
  ([payload]) => GATE.runGate(Uint8Array.from(atob(payload), (char) => char.charCodeAt(0))),
  [b64(pptx)],
);

// Web Worker(no DOM)에서도 같은 결과.
const workerResult = await page.evaluate(
  async ([bundleCode, payload]) => {
    const workerCode = `${bundleCode}
      self.onmessage = (event) => {
        try {
          self.postMessage({ ok: true, value: GATE.runGate(Uint8Array.from(atob(event.data.p), (c) => c.charCodeAt(0))) });
        } catch (error) {
          self.postMessage({ ok: false, message: String(error) });
        }
      };`;
    const worker = new Worker(URL.createObjectURL(new Blob([workerCode], { type: 'text/javascript' })));
    return await new Promise((resolvePromise) => {
      worker.onmessage = (event) => resolvePromise(event.data);
      worker.postMessage({ p: payload });
    });
  },
  [bundle, b64(pptx)],
);

await browser.close();
unlinkSync(entryPath);

const report = {
  generatedAt: new Date().toISOString(),
  node: nodeResult,
  page: pageResult,
  worker: workerResult.ok ? workerResult.value : workerResult,
  workbench: workbenchResult,
  created: { node: nodeCreated, page: pageCreated },
  bundle: { bytes: bundle.length, nodeBuiltins },
  workbenchHtmlPresent: workbenchExists,
};
writeFileSync(join(repoRoot, 'docs/engineering-a/wo-0001/evidence/browser-gate-a1.json'), `${JSON.stringify(report, null, 2)}\n`);
console.log(JSON.stringify(report, null, 2));

const fail = (message) => {
  console.error(`FAIL — ${message}`);
  process.exit(1);
};

for (const [name, value] of Object.entries({ node: nodeResult, page: pageResult, workbench: workbenchResult })) {
  if (!value.validationOk) fail(`${name}: 구조 검증 실패`);
  if (!value.noOpIdentical) fail(`${name}: no-op export가 원본과 다르다`);
  if (value.changedParts.join(',') !== 'ppt/slides/slide3.xml') fail(`${name}: 변경 파트가 다르다`);
  if (value.unchangedParts !== 60) fail(`${name}: 비대상 파트 보존 실패`);
  if (value.replacedCount !== 1 || value.textAfter !== 1) fail(`${name}: 텍스트 치환 실패`);
  if (value.editHash !== value.reopenHash) fail(`${name}: reopen 해시 불일치`);
  if (value.slides !== 5 || value.shapes !== 15 || value.tables !== 1) fail(`${name}: 인벤토리 수치 불일치`);
}
if (!workerResult.ok) fail(`worker: ${workerResult.message}`);
if (workerResult.value.editHash !== pageResult.editHash) fail('worker와 page의 export 해시가 다르다');
if (nodeResult.editHash !== pageResult.editHash) fail('node와 page의 export 해시가 다르다');
if (workbenchResult.editHash !== pageResult.editHash) fail('workbench와 page의 export 해시가 다르다');
if (!pageCreated.validationOk) fail('브라우저 생성 문서 구조 검증 실패');
if (!pageCreated.tables) fail('브라우저 생성 문서에 표가 없다');
if (nodeBuiltins.length > 0) fail(`번들에 Node 빌트인: ${nodeBuiltins.join(', ')}`);

console.log('OK — Node · Chromium page · Worker · Workbench 동일 결과, Node 빌트인 0개');
