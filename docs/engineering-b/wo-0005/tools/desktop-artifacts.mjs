/**
 * WO-0005B — 데스크톱 번들 아티팩트 실측 (B507·B508).
 *
 * `tauri build`가 만든 설치/실행 아티팩트의 **실제 파일 크기와 sha256**을 기록한다.
 * CI에서는 `GITHUB_STEP_SUMMARY`에도 표를 남긴다.
 *
 * 실행:
 *   node docs/engineering-b/wo-0005/tools/desktop-artifacts.mjs \
 *     --bundle apps/desktop/src-tauri/target/release/bundle \
 *     --out docs/engineering-b/wo-0005/evidence/desktop-artifacts-windows.json
 */
import { createHash } from 'node:crypto';
import { readdirSync, readFileSync, statSync, writeFileSync, mkdirSync, existsSync, appendFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../../../..');

function arg(name, fallback) {
  const index = process.argv.indexOf(`--${name}`);
  return index >= 0 && process.argv[index + 1] ? process.argv[index + 1] : fallback;
}

const bundleDir = resolve(repoRoot, arg('bundle', 'apps/desktop/src-tauri/target/release/bundle'));
const outPath = resolve(repoRoot, arg('out', 'docs/engineering-b/wo-0005/evidence/desktop-artifacts.json'));

/** 설치/실행 아티팩트만 센다 — DMG 제작 도우미 스크립트·아이콘 같은 부산물은 제외. */
const ARTIFACT_EXTENSIONS = ['.exe', '.msi', '.msix', '.dmg', '.pkg', '.deb', '.appimage', '.app'];

function isArtifact(name) {
  const lower = name.toLowerCase();
  return ARTIFACT_EXTENSIONS.some((extension) => lower.endsWith(extension));
}

function walk(dir, out = [], filterArtifacts = true) {
  if (!existsSync(dir)) return out;
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const path = join(dir, entry.name);
    if (entry.isDirectory()) {
      // macOS `.app`은 디렉터리지만 아티팩트 한 덩어리로 본다.
      if (entry.name.endsWith('.app')) {
        const files = walk(path, [], false);
        const bytes = files.reduce((sum, file) => sum + file.bytes, 0);
        const hash = createHash('sha256');
        for (const file of files.sort((a, b) => a.path.localeCompare(b.path))) {
          hash.update(file.path.slice(path.length));
          hash.update(readFileSync(file.path));
        }
        out.push({ path, kind: 'app-bundle', bytes, files: files.length, sha256: hash.digest('hex') });
        continue;
      }
      walk(path, out, filterArtifacts);
      continue;
    }
    if (filterArtifacts && !isArtifact(entry.name)) continue;
    const stat = statSync(path);
    const hash = createHash('sha256');
    hash.update(readFileSync(path));
    out.push({ path, kind: 'file', bytes: stat.size, files: 1, sha256: hash.digest('hex') });
  }
  return out;
}

const artifacts = walk(bundleDir).sort((a, b) => a.path.localeCompare(b.path));
const relative = (path) => path.slice(repoRoot.length + 1).replaceAll('\\', '/');
const evidence = {
  workOrder: 'WO-0005B',
  gate: 'B5',
  generatedAt: new Date().toISOString(),
  environment: { platform: process.platform, arch: process.arch, node: process.version },
  bundleDir: relative(bundleDir),
  artifacts: artifacts.map((artifact) => ({
    path: relative(artifact.path),
    kind: artifact.kind,
    bytes: artifact.bytes,
    mib: Number((artifact.bytes / 1024 / 1024).toFixed(2)),
    files: artifact.files,
    sha256: artifact.sha256,
  })),
  totalBytes: artifacts.reduce((sum, artifact) => sum + artifact.bytes, 0),
};

mkdirSync(dirname(outPath), { recursive: true });
writeFileSync(outPath, `${JSON.stringify(evidence, null, 2)}\n`);

const lines = [
  `### 데스크톱 아티팩트 실측 (${process.platform}/${process.arch})`,
  '',
  '| 아티팩트 | 크기 | MiB | sha256 |',
  '| --- | ---: | ---: | --- |',
  ...evidence.artifacts.map(
    (artifact) =>
      `| \`${artifact.path.startsWith(`${relative(bundleDir)}/`) ? artifact.path.slice(relative(bundleDir).length + 1) : artifact.path}\` | ${artifact.bytes.toLocaleString('en-US')} B | ${artifact.mib} | \`${artifact.sha256.slice(0, 16)}…\` |`,
  ),
  '',
  `합계 ${evidence.totalBytes.toLocaleString('en-US')} B · 증거 \`${relative(outPath)}\``,
];
console.log(lines.join('\n'));
if (process.env['GITHUB_STEP_SUMMARY']) {
  appendFileSync(process.env['GITHUB_STEP_SUMMARY'], `${lines.join('\n')}\n`);
}
if (artifacts.length === 0) {
  console.error('아티팩트가 없다 — 번들 경로를 확인하라.');
  process.exit(1);
}
