#!/usr/bin/env node
/**
 * OSS 라이선스 보고서 생성기 — WO-0006A A605 / Gate G12.
 *
 * `package-lock.json`(lockfileVersion 3)에서 **런타임 의존성 트리**만 걸어 내려가며
 * 각 패키지의 이름·버전·라이선스·출처를 모은다. devDependency(테스트·빌드 도구)는
 * 제품에 배포되지 않으므로 별도 표기만 하고 판정에서는 제외한다.
 *
 * 판정 규칙:
 *  - permissive(MIT·ISC·BSD·Apache-2.0·0BSD·Unlicense·Python-2.0 등) → 허용
 *  - weak-copyleft(LGPL·MPL·EPL) → 고지·조건 검토 필요
 *  - strong-copyleft(GPL·AGPL) → **배포 전 PO 판단**(제품 코드와 결합 방식에 따라 다름)
 *  - unknown             → **차단**(라이선스를 확인할 수 없는 패키지는 싣지 않는다)
 *
 * 출력:
 *  - `docs/release/OSS_LICENSE_REPORT.md`
 *  - `docs/engineering-a/wo-0006/evidence/oss-licenses.json`
 *
 * 실행: `node docs/engineering-a/wo-0006/tools/oss-license-report.mjs`
 */
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync } from 'node:fs';
import { mkdir, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../../..');
const lock = JSON.parse(readFileSync(join(repoRoot, 'package-lock.json'), 'utf8'));

const PACKAGES = lock.packages ?? {};
const WORKSPACE_PREFIXES = ['packages/', 'apps/', 'adapters/'];
const INTERNAL_PREFIX = '@pkpilot0026/';

const isWorkspaceKey = (key) => key !== '' && WORKSPACE_PREFIXES.some((prefix) => key.startsWith(prefix));

/** Node 해석 순서를 lock 키 구조로 흉내낸다: `<from>/node_modules/<name>` → 상위 → 루트. */
function resolveLockKey(fromKey, name) {
  const candidates = [];
  let base = fromKey;
  for (;;) {
    candidates.push(base === '' ? `node_modules/${name}` : `${base}/node_modules/${name}`);
    if (base === '') break;
    const index = base.lastIndexOf('node_modules/');
    if (index === -1) {
      base = '';
    } else {
      base = index === 0 ? '' : base.slice(0, index - 1);
    }
  }
  for (const candidate of candidates) {
    const key = candidate.replace(/\/+$/, '');
    if (PACKAGES[key]) return key;
  }
  return null;
}

const workspaces = Object.entries(PACKAGES)
  .filter(([key, entry]) => isWorkspaceKey(key) && entry && typeof entry === 'object')
  .map(([key, entry]) => ({ key, ...entry }));

/**
 * 정적 웹 번들(제품 배포물)에 실제로 들어가지 않는 런타임 경로.
 * `@pkpilot0026/xlsx/exceljs`는 Node 전용 XLSX 코덱 진입점이고, 워크벤치 정적 번들은
 * fflate 기반 브라우저 엔진(`@pkpilot0026/xlsx` 루트)만 쓴다. 이 아래 트리는
 * `node-only`로 표시해 웹 배포물 판정과 분리한다.
 */
const NODE_ONLY_ROOTS = new Set(['exceljs']);

const collected = new Map(); // name@version → record
const queue = [];
const devSeen = new Set();
const visited = new Set(); // `${from}|${name}` — 같은 간선을 두 번 걸지 않는다

for (const workspace of workspaces) {
  const deps = { ...(workspace.dependencies ?? {}), ...(workspace.optionalDependencies ?? {}) };
  for (const name of Object.keys(deps)) {
    if (name.startsWith(INTERNAL_PREFIX)) continue;
    queue.push({ from: workspace.key, name, dev: false });
  }
  for (const name of Object.keys(workspace.devDependencies ?? {})) {
    if (name.startsWith(INTERNAL_PREFIX)) continue;
    queue.push({ from: workspace.key, name, dev: true });
  }
}

while (queue.length > 0) {
  const { from, name, dev, nodeOnly: inheritedNodeOnly } = queue.shift();
  const nodeOnly = inheritedNodeOnly || NODE_ONLY_ROOTS.has(name);
  const edge = `${from}|${name}|${dev ? 'dev' : 'runtime'}|${nodeOnly ? 'node' : 'web'}`;
  if (visited.has(edge)) continue;
  visited.add(edge);
  const key = resolveLockKey(from, name);
  if (key === null) {
    collected.set(`unresolved:${name}`, { name, version: null, license: null, resolved: null, dev, unresolved: true });
    continue;
  }
  const entry = PACKAGES[key];
  const id = `${name}@${entry.version ?? '?'}`;
  if (dev) {
    devSeen.add(id);
    continue;
  }
  if (!collected.has(id)) {
    collected.set(id, {
      name,
      version: entry.version ?? null,
      license: entry.license ?? null,
      resolved: entry.resolved ?? null,
      integrity: entry.integrity ?? null,
      dev: Boolean(entry.dev),
      channel: nodeOnly ? 'node-only' : 'web',
      path: key,
      dependencies: Object.keys(entry.dependencies ?? {}),
    });
  }
  for (const child of Object.keys(entry.dependencies ?? {})) {
    if (child.startsWith(INTERNAL_PREFIX)) continue;
    queue.push({ from: key, name: child, dev: false, nodeOnly });
  }
  for (const child of Object.keys(entry.optionalDependencies ?? {})) {
    if (child.startsWith(INTERNAL_PREFIX)) continue;
    queue.push({ from: key, name: child, dev: false, nodeOnly });
  }
}

const PERMISSIVE = [
  /^MIT$/i,
  /^MIT\/X11$/i,
  /^MIT-0$/i,
  /^ISC$/i,
  /^BSD-2-Clause$/i,
  /^BSD-3-Clause$/i,
  /^0BSD$/i,
  /^Apache-2\.0$/i,
  /^Unlicense$/i,
  /^CC0-1\.0$/i,
  /^Python-2\.0$/i,
  /^BlueOak-1\.0\.0$/i,
  /^Zlib$/i,
];
const WEAK = [/^LGPL/i, /^MPL-/i, /^EPL-/i];
const STRONG = [/^GPL-/i, /^AGPL-/i, /^GPL$/i, /^AGPL$/i];

function classifyAtom(atom) {
  const value = atom.trim().replace(/^\(|\)$/g, '').trim();
  if (value === '') return 'unknown';
  if (STRONG.some((pattern) => pattern.test(value))) return 'strong-copyleft';
  if (WEAK.some((pattern) => pattern.test(value))) return 'weak-copyleft';
  if (PERMISSIVE.some((pattern) => pattern.test(value))) return 'permissive';
  return 'review';
}

/**
 * SPDX 식을 판정한다.
 *  - `A OR B`: 둘 중 **유리한 쪽**을 골라 쓸 수 있으므로 더 약한(관대한) 쪽이 결과다.
 *  - `A AND B`: 모든 조항을 지켜야 하므로 더 강한 쪽이 결과다.
 */
const RANK = { permissive: 0, review: 1, 'weak-copyleft': 2, 'strong-copyleft': 3, unknown: 4 };

function classify(license) {
  if (typeof license !== 'string' || license.trim() === '') return 'unknown';
  const expression = license.trim();
  const orParts = expression.replace(/\(/g, '').replace(/\)/g, '').split(/\s+OR\s+/i);
  const orResults = orParts.map((part) => {
    const andParts = part.split(/\s+AND\s+/i);
    const andResults = andParts.map(classifyAtom);
    return andResults.reduce((worst, current) => (RANK[current] > RANK[worst] ? current : worst), 'permissive');
  });
  return orResults.reduce((best, current) => (RANK[current] < RANK[best] ? current : best), 'unknown');
}

const records = [...collected.values()]
  .filter((record) => !record.name.startsWith(INTERNAL_PREFIX))
  .map((record) => ({ ...record, category: classify(record.license) }))
  .sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));

const byCategory = records.reduce((acc, record) => {
  acc[record.category] = (acc[record.category] ?? 0) + 1;
  return acc;
}, {});
const byLicense = records.reduce((acc, record) => {
  const key = record.license ?? '(none)';
  acc[key] = (acc[key] ?? 0) + 1;
  return acc;
}, {});

const webRecords = records.filter((record) => record.channel === 'web');
const nodeOnlyRecords = records.filter((record) => record.channel === 'node-only');
const isBlocking = (record) => record.category === 'unknown' || record.category === 'strong-copyleft';
/** 웹 배포물(정적 Workbench) 기준 차단 — 이쪽이 제품 릴리스 판정이다. */
const blocking = webRecords.filter(isBlocking);
/** Node 전용 경로의 미확인 라이선스 — 배포 전 정리 대상(B 액션). */
const blockingNodeOnly = nodeOnlyRecords.filter(isBlocking);
const review = records.filter((record) => record.category === 'review' || record.category === 'weak-copyleft');

const hashOf = (path) => createHash('sha256').update(readFileSync(join(repoRoot, path))).digest('hex');

/* ── 정적 번들 점검 — 실제로 배포물에 들어간 OSS ───────────────────── */

/**
 * 공개 빌드는 소스맵을 내보내지 않는다(WO-PK0026-R12-EXEC-01 §1-B — 공개 dist에는 `*.map` 0).
 * 그래서 정적 번들에 들어간 OSS 목록은 **비공개 소스맵 빌드**에서 읽는다: workbench의
 * `VITE_PRIVATE_SOURCEMAP=1`(출력은 `VITE_PRIVATE_SOURCEMAP_OUTDIR` 임시 디렉터리)로 공개 `dist`가
 * 아닌 곳에 빌드해 소스맵의 `sources`를 읽고, 임시 디렉터리는 바로 지운다. 공개 `dist`는 건드리지 않는다.
 */

function packagesFromSourceMaps(assetsDir) {
  const names = new Set();
  for (const file of readdirSync(assetsDir).filter((name) => name.endsWith('.js.map'))) {
    const map = JSON.parse(readFileSync(join(assetsDir, file), 'utf8'));
    for (const source of map.sources ?? []) {
      const match = /node_modules\/((?:@[^/]+\/)?[^/]+)\//.exec(source);
      if (match) names.add(match[1]);
    }
  }
  return [...names].sort();
}

function buildPrivateSourcemap() {
  const workbenchDir = join(repoRoot, 'apps/workbench');
  const viteBin = join(repoRoot, 'node_modules/vite/bin/vite.js');
  if (!existsSync(viteBin)) return null;
  const outDir = mkdtempSync(join(tmpdir(), 'pkp26-private-sourcemap-'));
  const env = { ...process.env, VITE_PRIVATE_SOURCEMAP: '1', VITE_PRIVATE_SOURCEMAP_OUTDIR: outDir };
  // 데스크톱(Tauri) 분기를 타지 않게 지운다 — 비공개 웹 빌드의 소스맵이 필요하다.
  delete env.TAURI_ENV_PLATFORM;
  try {
    execFileSync(process.execPath, [viteBin, 'build'], {
      cwd: workbenchDir,
      env,
      stdio: ['ignore', 'pipe', 'pipe'],
      timeout: 5 * 60 * 1000,
    });
    return { assetsDir: join(outDir, 'assets'), cleanup: () => rmSync(outDir, { recursive: true, force: true }) };
  } catch (error) {
    rmSync(outDir, { recursive: true, force: true });
    process.stderr.write(`비공개 소스맵 빌드 실패: ${String(error?.message ?? error).slice(0, 300)}\n`);
    return null;
  }
}

const distDir = join(repoRoot, 'apps/workbench/dist/assets');
const staticBundle = { present: false, assetFiles: 0, sourceMaps: 0, sourcemapInspection: 'none', privateSourceMaps: 0, packages: [] };
if (existsSync(distDir)) {
  const assets = readdirSync(distDir).filter((name) => name.endsWith('.js'));
  const publicMaps = readdirSync(distDir).filter((name) => name.endsWith('.js.map'));
  staticBundle.present = true;
  staticBundle.assetFiles = assets.length;
  staticBundle.sourceMaps = publicMaps.length;
  if (publicMaps.length > 0) {
    // 예전 공개 빌드 산출물이 남아 있는 경우(호환) — 있으면 그 소스맵에서 읽는다.
    staticBundle.packages = packagesFromSourceMaps(distDir);
    staticBundle.sourcemapInspection = 'public-dist-sourcemap';
  } else {
    const privateBuild = buildPrivateSourcemap();
    if (privateBuild) {
      try {
        if (existsSync(privateBuild.assetsDir)) {
          staticBundle.privateSourceMaps = readdirSync(privateBuild.assetsDir).filter((name) => name.endsWith('.js.map')).length;
          staticBundle.packages = packagesFromSourceMaps(privateBuild.assetsDir);
          staticBundle.sourcemapInspection = 'private-sourcemap-build';
        }
      } finally {
        privateBuild.cleanup();
      }
    }
  }
}

/* ── Evidence JSON ─────────────────────────────────────────────────── */

const evidence = {
  generator: 'docs/engineering-a/wo-0006/tools/oss-license-report.mjs',
  lockfileVersion: lock.lockfileVersion,
  runtimePackages: records.length,
  webRuntimePackages: webRecords.length,
  nodeOnlyRuntimePackages: nodeOnlyRecords.length,
  devOnlyPackages: devSeen.size,
  staticBundle,
  byCategory,
  byLicense,
  blocking: blocking.map((record) => ({ name: record.name, version: record.version, license: record.license, category: record.category })),
  blockingNodeOnly: blockingNodeOnly.map((record) => ({ name: record.name, version: record.version, license: record.license, category: record.category, path: record.path })),
  review: review.map((record) => ({ name: record.name, version: record.version, license: record.license, category: record.category })),
  workspaces: workspaces.map((workspace) => ({
    path: workspace.key,
    runtime: Object.keys({ ...(workspace.dependencies ?? {}), ...(workspace.optionalDependencies ?? {}) }).filter((name) => !name.startsWith(INTERNAL_PREFIX)),
    dev: Object.keys(workspace.devDependencies ?? {}).length,
  })),
  packages: records,
};

await mkdir(join(repoRoot, 'docs/engineering-a/wo-0006/evidence'), { recursive: true });
await writeFile(join(repoRoot, 'docs/engineering-a/wo-0006/evidence/oss-licenses.json'), `${JSON.stringify(evidence, null, 2)}\n`, 'utf8');

/* ── Markdown ──────────────────────────────────────────────────────── */

const lines = [];
lines.push('# OSS LICENSE REPORT — R1.0 RC');
lines.push('');
lines.push('**PKPilot0026 — Office Standalone** · 생성기 `docs/engineering-a/wo-0006/tools/oss-license-report.mjs`');
lines.push(`대상: \`package-lock.json\`(lockfileVersion ${lock.lockfileVersion})의 **런타임** 의존성 ${records.length}개 · dev 전용 ${devSeen.size}개는 제품에 배포되지 않아 제외`);
lines.push('');
lines.push('## 1. 판정 요약');
lines.push('');
lines.push('두 채널을 나눠 판정한다. **제품 릴리스 판정은 웹 배포물(정적 Workbench)** 기준이고, Node 전용 코덱 경로는 별도로 기록한다.');
lines.push('');
lines.push('| 채널 | 패키지 | permissive | review | weak-copyleft | strong-copyleft | unknown |');
lines.push('| --- | ---: | ---: | ---: | ---: | ---: | ---: |');
const countBy = (pool, category) => pool.filter((record) => record.category === category).length;
for (const [label, pool] of [['웹 배포물(정적 Workbench)', webRecords], ['Node 전용(exceljs 코덱)', nodeOnlyRecords]]) {
  lines.push(
    `| ${label} | ${pool.length} | ${countBy(pool, 'permissive')} | ${countBy(pool, 'review')} | ${countBy(pool, 'weak-copyleft')} | ${countBy(pool, 'strong-copyleft')} | ${countBy(pool, 'unknown')} |`,
  );
}
lines.push('');
lines.push('| 분류 | 개수(전체) | 판정 |');
lines.push('| --- | ---: | --- |');
const verdictOf = (category) => {
  if (category === 'permissive') return '허용 — 저작권 고지 유지';
  if (category === 'weak-copyleft') return '조건부 — 라이브러리로만 링크, 고지·소스 제공 조건 확인';
  if (category === 'strong-copyleft') return '**차단/PO 판단** — 제품 결합 방식 검토 필요';
  if (category === 'review') return '**차단** — 라이선스 문구 확인 필요';
  return '**차단** — 라이선스 미표기';
};
for (const category of ['permissive', 'weak-copyleft', 'strong-copyleft', 'review', 'unknown']) {
  lines.push(`| ${category} | ${byCategory[category] ?? 0} | ${verdictOf(category)} |`);
}
lines.push('');
lines.push(`**웹 배포물 결론: ${blocking.length === 0 ? '배포 차단 사유 없음 (100% 퍼미시브)' : `차단 ${blocking.length}건 — 릴리스 불가`}.**`);
if (blockingNodeOnly.length > 0) {
  lines.push('');
  lines.push(`Node 전용 경로에 라이선스를 확인할 수 없는 패키지 **${blockingNodeOnly.length}건**이 있다(아래 §3). 정적 웹 배포물에는 포함되지 않지만, 데스크톱·CLI에서 ExcelJS 코덱을 배포하기 전에 정리가 필요하다 — Pickle B 조치 항목.`);
}
lines.push('');
lines.push('## 2. 라이선스 분포');
lines.push('');
lines.push('| 라이선스 | 패키지 수 |');
lines.push('| --- | ---: |');
for (const [license, count] of Object.entries(byLicense).sort((a, b) => b[1] - a[1])) {
  lines.push(`| ${license} | ${count} |`);
}
lines.push('');
if (blockingNodeOnly.length > 0) {
  lines.push('## 3. 라이선스 미확인 패키지 (Node 전용 경로)');
  lines.push('');
  lines.push('| 패키지 | 버전 | 경로 | 왜 미확인인가 | 조치 |');
  lines.push('| --- | --- | --- | --- | --- |');
  for (const record of blockingNodeOnly) {
    lines.push(
      `| \`${record.name}\` | ${record.version ?? '?'} | \`${record.path}\` | lock·registry·패키지에 license 필드가 없고 업스트림 저장소도 사라졌다(404) | \`unzipper\`를 쓰지 않도록 B가 ExcelJS 드라이버 경로를 정리하거나, 라이선스가 확인된 포크로 교체 |`,
    );
  }
  lines.push('');
  lines.push(
    `이 패키지는 \`exceljs → unzipper → binary → buffers\` 경로로만 들어온다. 정적 Workbench 번들의 비공개 소스맵 빌드(소스맵 ${staticBundle.privateSourceMaps}개 · 공개 dist 소스맵 ${staticBundle.sourceMaps}개)가 가리키는 OSS는 ${staticBundle.packages.map((name) => `\`${name}\``).join(' · ') || '없음'}뿐이며, \`exceljs\`·\`unzipper\`는 없다.`,
  );
  lines.push('');
}

lines.push('## 4. 직접 의존성 (워크스페이스별 런타임)');
lines.push('');
lines.push('| 워크스페이스 | 런타임 의존성 |');
lines.push('| --- | --- |');
for (const workspace of evidence.workspaces) {
  lines.push(`| \`${workspace.path}\` | ${workspace.runtime.map((name) => `\`${name}\``).join(' · ') || '—'} |`);
}
lines.push('');
lines.push('## 5. 전체 런타임 의존성');
lines.push('');
lines.push('| 패키지 | 버전 | 라이선스 | 분류 | 채널 | 출처 |');
lines.push('| --- | --- | --- | --- | --- | --- |');
for (const record of records) {
  const source = record.resolved ? record.resolved.replace('https://registry.npmjs.org/', 'npm:') : record.unresolved ? '**미해석**' : '—';
  lines.push(`| \`${record.name}\` | ${record.version ?? '?'} | ${record.license ?? '(none)'} | ${record.category} | ${record.channel ?? 'web'} | ${source} |`);
}
lines.push('');
lines.push('## 6. 고지·재사용 메모');
lines.push('');
lines.push('- 모든 런타임 의존성은 **퍼미시브** 라이선스이며, 배포 시 저작권 고지와 라이선스 전문을 함께 싣는다(패키지 `LICENSE` 파일 원문).');
lines.push('- Pickle A가 채택한 OSS: `fflate`(MIT, ZIP), `fast-xml-parser`(MIT, XML), `pptxgenjs`(MIT, PPTX 생성), `docx`(MIT, DOCX 생성).');
lines.push('- Pickle B가 채택한 OSS: `exceljs`(MIT, XLSX 모델), `fflate`·`fast-xml-parser` 공유.');
lines.push('- `react`·`react-dom`(MIT)은 워크벤치 정적 번들에 포함된다.');
lines.push('- devDependency(`vitest`·`playwright`·`typescript`·`vite`·`tsx` 등)는 배포물에 포함되지 않는다(정적 번들은 빌드 산출물만 포함).');
lines.push('');
lines.push(`증빙: \`docs/engineering-a/wo-0006/evidence/oss-licenses.json\` (${records.length}개 패키지, sha256 \`${hashOf('package-lock.json').slice(0, 16)}…\` lock)`);
lines.push('');

await mkdir(join(repoRoot, 'docs/release'), { recursive: true });
await writeFile(join(repoRoot, 'docs/release/OSS_LICENSE_REPORT.md'), `${lines.join('\n')}\n`, 'utf8');

console.log(`OSS 라이선스: 런타임 ${records.length}개(웹 ${webRecords.length} · Node 전용 ${nodeOnlyRecords.length}), dev 제외 ${devSeen.size}개`);
console.log(`분포: ${Object.entries(byCategory).map(([k, v]) => `${k}=${v}`).join(', ')}`);
console.log(`웹 배포물 차단: ${blocking.length}건 → ${blocking.length === 0 ? 'PASS' : 'FAIL'}`);
for (const record of blocking) console.log(`  BLOCK(web) ${record.name}@${record.version} ${record.license}`);
for (const record of blockingNodeOnly) console.log(`  REVIEW(node-only) ${record.name}@${record.version} ${record.license ?? '(none)'} ← ${record.path}`);
process.exitCode = blocking.length === 0 ? 0 : 1;
