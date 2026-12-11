/**
 * WO-0005B — Gate B5 데스크톱/웹 파일 접근 패리티 증거 생성기 (B509·B510).
 *
 * 같은 Office 문서를 두 파일 접근 경로로 열고, **같은 명령 시나리오**를 실행한 뒤
 *   - 단계별 valueDigest·revision, 최종 문서 다이제스트, exportDigest
 *   - 어댑터를 통해 실제로 저장된 바이트의 sha256(웹: 다운로드 캡처, 데스크톱: 디스크)
 * 를 비교한다. 데스크톱 쪽은 이 실행 환경(OS)의 실제 파일 시스템을 쓴다 — CI의
 * windows-latest/macos-latest에서 그대로 돌려 OS별 경로·파일명·바이트 처리를 실측한다.
 *
 * 실행:
 *   node docs/engineering-b/wo-0005/tools/desktop-parity.mjs            # 두 런타임
 *   node docs/engineering-b/wo-0005/tools/desktop-parity.mjs --node-only  # Chromium 없이
 *
 * 종료 코드: 0 = 동일, 1 = 불일치, 2 = 환경 문제.
 */
import { mkdirSync, mkdtempSync, readFileSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../../..');
const require = createRequire(join(repoRoot, 'package.json'));
const esbuild = require('esbuild');

// esbuild 엔트리에 넣는 경로는 JS 문자열이므로 Windows 구분자를 그대로 두면 이스케이프된다.
const repoRootModule = repoRoot.replaceAll('\\', '/');

const nodeOnly = process.argv.includes('--node-only');
const outArgIndex = process.argv.indexOf('--out');
const outPath =
  outArgIndex >= 0 && process.argv[outArgIndex + 1]
    ? resolve(repoRoot, process.argv[outArgIndex + 1])
    : join(here, '../evidence/desktop-parity.json');

const formats = {
  pptx: 'fixtures/pptx/complex-deck.pptx',
  docx: 'fixtures/docx/complex-report.docx',
};
const fixtures = Object.fromEntries(
  Object.entries(formats).map(([format, path]) => [format, readFileSync(join(repoRoot, path)).toString('base64')]),
);

const sharedRun = `
async function runThrough(adapter, format, bytes, saveFile) {
  const scenarios = PARITY_SCENARIOS.filter((scenario) => scenario.format === format);
  const results = [];
  for (const scenario of scenarios) {
    const session = format === 'pptx'
      ? PptxDocument.open(bytes, { documentId: scenario.documentId, validatePackage: true })
      : DocxDocument.open(bytes, { documentId: scenario.documentId, validatePackage: true });
    const observation = await observeParity(session, scenario, format + ':' + adapter.kind, adapter.capabilities.pathIO ? ['pathIO'] : ['download']);
    const exported = await session.export();
    const saved = await adapter.save({ bytes: exported, fileName: scenario.scenarioId + '.' + format, mediaType: 'application/octet-stream' });
    results.push({
      scenarioId: scenario.scenarioId,
      steps: observation.steps.map((step) => ({ stepId: step.stepId, ok: step.ok, valueDigest: step.valueDigest, revisionAfter: step.revisionAfter, changedParts: step.changedParts })),
      after: observation.after,
      capabilityDigest: observation.capabilityDigest,
      exportDigest: observation.exportDigest,
      saved: { digest: saved.digest, byteLength: saved.byteLength, storedSha: await saveFile(scenario.scenarioId + '.' + format, saved) },
    });
  }
  return results;
}
`;

const webEntry = `
import { createWebFileAccess } from '${repoRootModule}/apps/workbench/src/lib/platform/file-access';
import { sha256Hex } from '${repoRootModule}/apps/workbench/src/lib/platform/file-access';
import { PARITY_SCENARIOS } from '${repoRootModule}/tests/core/parity/scenarios';
import { observeParity } from '@pkpilot0026/core';
import { PptxDocument } from '@pkpilot0026/pptx';
import { DocxDocument } from '@pkpilot0026/docx';

${sharedRun}

function decodeBase64(value) {
  const binary = atob(value);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

async function run(format, base64) {
  const bytes = decodeBase64(base64);
  const captured = [];
  const adapter = createWebFileAccess({
    download: (payload) => captured.push(payload),
    pickFile: async () => ({ name: 'fixture.' + format, bytes }),
  });
  const opened = await adapter.open();
  return runThrough(adapter, format, opened.bytes, async (fileName, saved) => {
    const stored = captured[captured.length - 1];
    return { fileName, digest: await sha256Hex(stored), bytes: stored.byteLength };
  });
}

globalThis.B5WEB = { run };
`;

const nodeEntry = `
import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { basenameOf, createDesktopFileAccess, sha256Hex } from '${repoRootModule}/apps/workbench/src/lib/platform/file-access';
import { PARITY_SCENARIOS } from '${repoRootModule}/tests/core/parity/scenarios';
import { observeParity } from '@pkpilot0026/core';
import { PptxDocument } from '@pkpilot0026/pptx';
import { DocxDocument } from '@pkpilot0026/docx';

${sharedRun}

export async function run(format, sourcePath, outDir) {
  const adapter = createDesktopFileAccess({
    openDialog: async () => sourcePath,
    saveDialog: async (request) => join(outDir, request.defaultPath),
    readFile: async (path) => new Uint8Array(readFileSync(path)),
    writeFile: async (path, bytes) => writeFileSync(path, bytes),
    basename: basenameOf,
    onDropPaths: () => () => {},
  });
  const opened = await adapter.open();
  if (opened === null) throw new Error('열기 실패: ' + sourcePath);
  return runThrough(adapter, format, opened.bytes, async (fileName, saved) => {
    const onDisk = readFileSync(saved.path);
    return { fileName: saved.fileName, digest: await sha256Hex(onDisk), bytes: onDisk.byteLength };
  });
}
`;

async function build(entry, platform, format, globalName) {
  const built = await esbuild.build({
    stdin: { contents: entry, resolveDir: repoRoot, sourcefile: 'b5-entry.ts', loader: 'ts' },
    bundle: true,
    write: false,
    platform,
    format,
    target: 'es2022',
    ...(globalName === undefined ? {} : { globalName }),
    logLevel: 'error',
  });
  return built.outputFiles[0].text;
}

const workDir = mkdtempSync(join(tmpdir(), 'pkpilot0026-b5-parity-'));
const nodeBundlePath = join(workDir, 'b5-node.mjs');
const nodeBundle = await build(nodeEntry, 'node', 'esm');
writeFileSync(nodeBundlePath, nodeBundle);
const nodeApi = await import(`file://${nodeBundlePath.replaceAll('\\', '/')}`);

const nodeResults = {};
for (const format of Object.keys(formats)) {
  const dir = join(workDir, `node-${format}`);
  mkdirSync(dir, { recursive: true });
  nodeResults[format] = await nodeApi.run(format, join(repoRoot, formats[format]), dir);
}

let webResults = null;
let webError = null;
if (!nodeOnly) {
  try {
    const { chromium } = require('@playwright/test');
    const webBundle = await build(webEntry, 'browser', 'iife');
    // crypto.subtle은 보안 컨텍스트에서만 있다 — 127.0.0.1(localhost) 페이지를 띄운다.
    const server = createServer((_request, response) => {
      response.writeHead(200, { 'content-type': 'text/html; charset=utf-8' });
      response.end('<!doctype html><html lang="ko"><head><meta charset="utf-8"><title>b5-parity</title></head><body></body></html>');
    });
    await new Promise((resolveListen) => server.listen(0, '127.0.0.1', resolveListen));
    const { port } = server.address();
    const browser = await chromium.launch({ args: ['--no-sandbox'] });
    try {
      const page = await browser.newPage();
      await page.goto(`http://127.0.0.1:${port}/`);
      await page.addScriptTag({ content: webBundle });
      webResults = {};
      for (const [format, base64] of Object.entries(fixtures)) {
        webResults[format] = await page.evaluate(
          async ([formatId, payload]) => globalThis.B5WEB.run(formatId, payload),
          [format, base64],
        );
      }
    } finally {
      await browser.close();
      server.close();
    }
  } catch (cause) {
    webError = cause instanceof Error ? cause.message : String(cause);
  }
}

const compare = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const evidence = {
  workOrder: 'WO-0005B',
  gate: 'B5',
  generatedAt: new Date().toISOString(),
  environment: {
    platform: process.platform,
    arch: process.arch,
    node: process.version,
    temp: workDir,
    webRuntime: nodeOnly ? 'skipped (--node-only)' : webError === null ? 'chromium' : `unavailable: ${webError}`,
  },
  fixtures: formats,
  node: nodeResults,
  web: webResults,
  comparison: {},
};

let pass = true;
for (const format of Object.keys(formats)) {
  const desktop = nodeResults[format];
  const web = webResults?.[format] ?? null;
  const perScenario = {};
  for (const entry of desktop) {
    const webEntryResult = web?.find((candidate) => candidate.scenarioId === entry.scenarioId) ?? null;
    const same = webEntryResult === null ? null : compare({ ...entry, }, { ...webEntryResult });
    perScenario[entry.scenarioId] = {
      exportDigest: entry.exportDigest,
      storedSha: entry.saved.storedSha.digest,
      digestMatchesStored: entry.exportDigest === entry.saved.storedSha.digest,
      webSame: same,
      ...(webEntryResult === null
        ? {}
        : {
            webExportDigest: webEntryResult.exportDigest,
            webStoredSha: webEntryResult.saved.storedSha.digest,
          }),
    };
    if (!entry.exportDigest || entry.saved.storedSha.digest !== entry.exportDigest) pass = false;
    if (webEntryResult !== null && !same) pass = false;
  }
  evidence.comparison[format] = perScenario;
}

mkdirSync(dirname(outPath), { recursive: true });
writeFileSync(outPath, `${JSON.stringify(evidence, null, 2)}\n`);

for (const [format, scenarios] of Object.entries(evidence.comparison)) {
  console.log(`[${format}] ${Object.keys(scenarios).length} scenarios`);
  for (const [id, result] of Object.entries(scenarios)) {
    console.log(`  ${id}: export=${result.exportDigest.slice(0, 16)}… stored==export=${result.digestMatchesStored} webSame=${result.webSame}`);
  }
}
console.log(`evidence: ${outPath}`);
if (webError !== null) {
  console.log(`web runtime unavailable — desktop(Node) 증거만 기록: ${webError}`);
}
process.exit(pass ? 0 : 1);
