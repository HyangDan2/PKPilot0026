/**
 * A006 — 하나의 엔진, 세 개의 런타임 (수동 검증 도구, `npm test`에 포함되지 않는다).
 *
 * 같은 편집을 (1) Node.js, (2) 브라우저 페이지, (3) Web Worker(no DOM)에서 실행하고
 * 내보낸 바이트의 SHA-256이 모두 같은지 확인한다. 번들에 Node 빌트인이 섞이면 실패한다.
 *
 * 필요한 것(저장소 의존성 아님 — CI 기본 잡에는 넣지 않았다):
 *   - esbuild (브라우저 번들 생성)
 *   - Chromium (Playwright). 경로를 모르면 `CHROMIUM_PATH`로 지정한다.
 *
 * 실행:
 *   npx esbuild --version   # esbuild가 있는 환경이어야 한다
 *   CHROMIUM_PATH=/path/to/chrome node docs/engineering-a/wo-0000/tools/cross-runtime.mjs
 *
 * 2026-12-11 Gate A0 실측(Node 22.16.0 / Chromium 1255):
 *   pptx a1004a5c7b5e76dc1a1d1f20aba9a81a1da010ed604ccc92b5d772f0f8e0a136
 *   docx d52a0fe4dd32aace245e76346265f7277e1972c017ceb4721c0e968b075db489
 *   → 세 런타임 모두 동일, 번들 121.5KB min / 41.2KB gzip, Node 빌트인 0개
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
const docx = new Uint8Array(readFileSync(join(repoRoot, 'fixtures/docx/complex-report.docx')));
const TEXT = '브라우저 편집 ✓';

const workDir = mkdtempSync(join(tmpdir(), 'pkpilot0026-parity-'));
const entryPath = join(repoRoot, '.parity-entry.ts');
writeFileSync(
  entryPath,
  `import { PptxDocument } from '@pkpilot0026/pptx';
import { DocxDocument } from '@pkpilot0026/docx';
import { sha256Hex } from '@pkpilot0026/core';

export function editPptx(bytes: Uint8Array, text: string): string {
  const doc = PptxDocument.open(bytes);
  const run = doc.findRuns('REPLACE_ME_RUN')[0];
  if (!run) throw new Error('fixture run not found');
  const result = doc.setText({
    slideIndex: run.slideIndex, shapeId: run.shapeId,
    paragraphIndex: run.paragraphIndex, runIndex: run.runIndex, text,
  });
  if (!result.ok) throw new Error(result.error.code + ':' + result.error.message);
  return sha256Hex(doc.save());
}

export function editDocx(bytes: Uint8Array, text: string): string {
  const doc = DocxDocument.open(bytes);
  const run = doc.findRuns('REPLACE_ME_DOCX')[0];
  if (!run) throw new Error('fixture run not found');
  const result = doc.setText({ kind: 'paragraph', paragraphIndex: run.paragraphIndex, runIndex: run.runIndex, text });
  if (!result.ok) throw new Error(result.error.code + ':' + result.error.message);
  return sha256Hex(doc.save());
}
`,
);

const built = await esbuild.build({
  entryPoints: [entryPath],
  bundle: true,
  format: 'iife',
  globalName: 'CR',
  platform: 'browser',
  target: 'es2022',
  write: false,
  logLevel: 'error',
  metafile: true,
});
const bundle = built.outputFiles[0].text;
writeFileSync(join(workDir, 'bundle.js'), bundle);
const nodeBuiltins = Object.keys(built.metafile.inputs).filter(
  (input) => input.startsWith('node:') || /^(fs|path|os|stream|buffer|crypto|url|util|https)\//.test(input),
);

// Node 참조 실행도 **같은 번들**로 돌린다 — 코드 경로가 갈리지 않게 하기 위해서다.
const { editPptx, editDocx } = new Function(`${bundle}\nreturn CR;`)();

const nodeResult = { pptx: editPptx(pptx, TEXT), docx: editDocx(docx, TEXT) };

const browser = await chromium.launch({
  ...(process.env.CHROMIUM_PATH ? { executablePath: process.env.CHROMIUM_PATH } : {}),
  args: ['--no-sandbox'],
});
const page = await browser.newPage();
await page.addScriptTag({ content: bundle });
const b64 = (bytes) => Buffer.from(bytes).toString('base64');

const pageResult = await page.evaluate(
  ([p, d, text]) => {
    const dec = (value) => Uint8Array.from(atob(value), (char) => char.charCodeAt(0));
    return { pptx: CR.editPptx(dec(p), text), docx: CR.editDocx(dec(d), text), kind: 'page' };
  },
  [b64(pptx), b64(docx), TEXT],
);

const workerResult = await page.evaluate(
  async ([bundleCode, p, d, text]) => {
    const workerCode = `${bundleCode}
      self.onmessage = (event) => {
        const dec = (value) => Uint8Array.from(atob(value), (char) => char.charCodeAt(0));
        try {
          self.postMessage({
            ok: true,
            pptx: CR.editPptx(dec(event.data.p), event.data.t),
            docx: CR.editDocx(dec(event.data.d), event.data.t),
            kind: typeof document === 'undefined' ? 'worker' : 'page',
          });
        } catch (error) {
          self.postMessage({ ok: false, message: String(error) });
        }
      };`;
    const worker = new Worker(URL.createObjectURL(new Blob([workerCode], { type: 'text/javascript' })));
    return await new Promise((resolvePromise) => {
      worker.onmessage = (event) => resolvePromise(event.data);
      worker.postMessage({ p, d, t: text });
    });
  },
  [bundle, b64(pptx), b64(docx), TEXT],
);

await browser.close();
unlinkSync(entryPath);

const report = { node: nodeResult, page: pageResult, worker: workerResult, nodeBuiltins, bundleBytes: bundle.length };
console.log(JSON.stringify(report, null, 2));

const hashes = new Set([nodeResult.pptx, nodeResult.docx, pageResult.pptx, pageResult.docx, workerResult.pptx, workerResult.docx]);
if (pageResult.kind !== 'page' || workerResult.kind !== 'worker') throw new Error('런타임 감지가 다르다');
if (hashes.size !== 2) throw new Error('런타임 간 export 바이트가 다르다');
if (nodeBuiltins.length > 0) throw new Error(`번들에 Node 빌트인이 있다: ${nodeBuiltins.join(', ')}`);
console.log('OK — Node · browser · worker 동일 해시, Node 빌트인 0개');
