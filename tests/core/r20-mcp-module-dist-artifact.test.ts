/**
 * R2.0 P1-1 잔여 교정 — **독립 배포 아티팩트**(standalone CLI 포함 번들 + tar.gz + sha256) 테스트.
 *
 * frozen SDK 체크아웃 없이도 실행된다(frozen SDK 가 필요한 전체 설치·호스트 기동 흐름은
 * `tests/core/r20-install-boundary-artifact.test.ts` 에서 검증).
 *
 *  1) `pack` 산출물: host 2개 + `cli/office-mcp-module.mjs` + `manifest.json`, manifest.files 3개·해시·bundleSha256
 *  2) `hd2lab-office-mcp-module-2.0.0.tar.gz` + `.sha256` — 체크섬 일치, 아카이브 안에 private SDK 원본 없음
 *  3) 아카이브를 격리 디렉터리에 압축 해제 → repo/tsx/npm 없이 **node 단독** CLI(`cli/office-mcp-module.mjs`) 실행
 *  4) CLI 오류 코드 유지: MCP_MODULE_NOT_INSTALLED · MCP_MODULE_MANIFEST_INVALID · MCP_MODULE_CORRUPT ·
 *     MCP_SDK_MISSING · MCP_SDK_INCOMPATIBLE
 */

import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { gunzipSync } from 'node:zlib';

import { afterAll, beforeAll, describe, expect, it } from 'vitest';

import { computeBundleDigest, resolveAppDataDir, sha256HexOfBytes, type McpModuleManifest } from '../../apps/desktop/host/install-boundary';

const repoRoot = resolve(fileURLToPath(new URL('../..', import.meta.url)));
const tsxCli = join(repoRoot, 'node_modules/tsx/dist/cli.mjs');
const installerScript = join(repoRoot, 'scripts/office-mcp-module-installer.ts');
const MODULE_DIR_NAME = 'hd2lab-office-mcp-module-2.0.0';

let root = '';
let outDir = '';
let bundleDir = '';
let archivePath = '';
let checksumPath = '';
let extractRoot = '';
let extractedBundle = '';
let cliPath = '';

interface CliResult {
  readonly status: number | null;
  readonly stdout: string;
  readonly stderr: string;
}

function runNode(args: readonly string[], env: NodeJS.ProcessEnv, cwd: string): CliResult {
  const result = spawnSync(process.execPath, [...args], { cwd, env, encoding: 'utf8' });
  return { status: result.status, stdout: result.stdout ?? '', stderr: result.stderr ?? '' };
}

/** 소스 checkout 과 분리된 환경 — PKPILOT_MCP_HOST_SCRIPT · MCPILOT_DIR 없음, repo 도 PATH 에 없다. */
function isolatedEnv(name: string): NodeJS.ProcessEnv {
  const base = join(root, name);
  return {
    PATH: process.env['PATH'] ?? '',
    HOME: join(base, 'home'),
    XDG_DATA_HOME: join(base, 'xdg'),
    APPDATA: join(base, 'appdata'),
    USERPROFILE: join(base, 'winhome'),
  };
}

function runCli(env: NodeJS.ProcessEnv, args: readonly string[]): CliResult {
  return runNode([cliPath, ...args], env, extractRoot);
}

function runDevInstaller(args: readonly string[]): CliResult {
  return runNode([tsxCli, installerScript, ...args], { PATH: process.env['PATH'] ?? '' }, repoRoot);
}

function targetDirFor(env: NodeJS.ProcessEnv): string {
  const appData = resolveAppDataDir({ platform: process.platform, env });
  if (appData === null) throw new Error('app data dir not resolvable in test env');
  return join(appData, 'mcp-module');
}

interface TarEntry {
  readonly path: string;
  readonly content: Buffer;
}

/** ustar 아카이브의 파일 엔트리를 직접 읽는다(외부 tar 없이 내용·경로 검사). */
function listTarEntries(tar: Buffer): TarEntry[] {
  const entries: TarEntry[] = [];
  let offset = 0;
  while (offset + 512 <= tar.length) {
    const header = tar.subarray(offset, offset + 512);
    if (header.every((byte) => byte === 0)) break;
    expect(header.subarray(257, 262).toString('ascii')).toBe('ustar');
    const name = header.subarray(0, 100).toString('utf8').replace(/\0.*$/s, '');
    const sizeText = header.subarray(124, 136).toString('ascii').replace(/\0.*$/s, '').trim();
    const size = Number.parseInt(sizeText === '' ? '0' : sizeText, 8);
    entries.push({ path: name, content: Buffer.from(tar.subarray(offset + 512, offset + 512 + size)) });
    offset += 512 + Math.ceil(size / 512) * 512;
  }
  return entries;
}

function copyDir(from: string, to: string): void {
  mkdirSync(to, { recursive: true });
  for (const entry of readdirSync(from, { withFileTypes: true })) {
    const source = join(from, entry.name);
    const destination = join(to, entry.name);
    if (entry.isDirectory()) copyDir(source, destination);
    else writeFileSync(destination, readFileSync(source));
  }
}

describe('R2.0 독립 배포 아티팩트 — pack 산출물 · tar.gz · sha256 · node 단독 CLI', () => {
  beforeAll(() => {
    root = mkdtempSync(join(tmpdir(), 'pk26-dist-artifact-'));
    outDir = join(root, 'pack-out');
    const packed = runDevInstaller(['pack', '--out', outDir]);
    expect(packed.status, packed.stderr).toBe(0);
    bundleDir = join(outDir, MODULE_DIR_NAME);
    archivePath = join(outDir, `${MODULE_DIR_NAME}.tar.gz`);
    checksumPath = `${archivePath}.sha256`;
    extractRoot = join(root, 'extract');
    mkdirSync(extractRoot, { recursive: true });
    const extracted = spawnSync('tar', ['-xzf', archivePath, '-C', extractRoot], { encoding: 'utf8' });
    expect(extracted.status, extracted.stderr).toBe(0);
    extractedBundle = join(extractRoot, MODULE_DIR_NAME);
    cliPath = join(extractedBundle, 'cli', 'office-mcp-module.mjs');
  }, 180_000);

  afterAll(() => {
    if (root !== '') rmSync(root, { recursive: true, force: true });
  });

  function manifestOf(dir: string): McpModuleManifest {
    return JSON.parse(readFileSync(join(dir, 'manifest.json'), 'utf8')) as McpModuleManifest;
  }

  it('pack 은 host 2개 + 독립 실행 CLI + manifest 를 만들고 manifest.files·bundleSha256 에 CLI 를 포함한다', () => {
    expect(readdirSync(bundleDir).sort()).toEqual(['cli', 'host', 'manifest.json']);
    expect(readdirSync(join(bundleDir, 'host')).sort()).toEqual(['office-mcp-host.mjs', 'office-mcp-server-child.mjs']);
    expect(readdirSync(join(bundleDir, 'cli'))).toEqual(['office-mcp-module.mjs']);

    const manifest = manifestOf(bundleDir);
    expect(manifest.files.map((file) => file.path)).toEqual([
      'cli/office-mcp-module.mjs',
      'host/office-mcp-host.mjs',
      'host/office-mcp-server-child.mjs',
    ]);
    expect(manifest.bundleSha256).toBe(computeBundleDigest(manifest.files));
    for (const file of manifest.files) {
      const bytes = readFileSync(join(bundleDir, file.path));
      expect(file.bytes).toBe(bytes.length);
      expect(file.sha256).toBe(sha256HexOfBytes(bytes));
    }
    expect(manifest.entryPoint).toBe('host/office-mcp-host.mjs');
    expect(manifest.childEntryPoint).toBe('host/office-mcp-server-child.mjs');

    // 독립 실행 CLI 번들은 install-boundary·node: 내장 모듈만 쓴다 — esbuild/pack 의존과 private SDK 경로가 없다.
    const cliSource = readFileSync(join(bundleDir, 'cli/office-mcp-module.mjs'), 'utf8');
    expect(cliSource).not.toContain('esbuild');
    expect(cliSource).not.toContain('MCPilot0001/packages');
    expect(cliSource).not.toContain(repoRoot);
    expect(manifest.files.length).toBe(3);
  }, 60_000);

  it('tar.gz 아카이브 + .sha256 체크섬 — 체크섬 일치, private SDK 원본 미포함, 경로 안전', () => {
    expect(existsSync(archivePath)).toBe(true);
    expect(existsSync(checksumPath)).toBe(true);
    expect(existsSync(join(outDir, 'manifest.json'))).toBe(true);

    const archiveBytes = readFileSync(archivePath);
    const checksumText = readFileSync(checksumPath, 'utf8');
    expect(checksumText).toBe(`${createHash('sha256').update(archiveBytes).digest('hex')}  ${MODULE_DIR_NAME}.tar.gz\n`);
    expect(checksumText.startsWith(`${sha256HexOfBytes(archiveBytes)}  `)).toBe(true);

    const tar = gunzipSync(archiveBytes);
    const entries = listTarEntries(tar);
    expect(entries.map((entry) => entry.path)).toEqual([
      `${MODULE_DIR_NAME}/cli/office-mcp-module.mjs`,
      `${MODULE_DIR_NAME}/host/office-mcp-host.mjs`,
      `${MODULE_DIR_NAME}/host/office-mcp-server-child.mjs`,
      `${MODULE_DIR_NAME}/manifest.json`,
    ]);
    // private SDK(frozen MCPilot0001) 원본 파일이 아카이브에 들어가지 않는다.
    for (const entry of entries) {
      expect(entry.path.startsWith('/')).toBe(false);
      expect(entry.path).not.toContain('..');
      expect(entry.path).not.toMatch(/(^|\/)(packages|node_modules)\//);
      expect(entry.content.toString('utf8')).not.toContain(repoRoot);
      expect(entry.content.toString('utf8')).not.toContain('/MCPilot0001');
    }
    const archivedManifest = JSON.parse(
      entries.find((entry) => entry.path.endsWith('/manifest.json'))!.content.toString('utf8'),
    ) as McpModuleManifest;
    expect(archivedManifest).toEqual(manifestOf(bundleDir));
  }, 60_000);

  it('압축 해제한 격리 디렉터리에서 node 단독으로 CLI(help · install · verify · uninstall)가 동작한다', () => {
    expect(existsSync(cliPath)).toBe(true);
    expect(readdirSync(extractedBundle).sort()).toEqual(['cli', 'host', 'manifest.json']);

    const help = runCli(isolatedEnv('help'), ['help']);
    expect(help.status).toBe(0);
    expect(help.stdout).toContain('node cli/office-mcp-module.mjs');
    expect(help.stdout).toContain('install');
    expect(help.stdout).toContain('verify');
    expect(help.stdout).toContain('uninstall');

    const env = isolatedEnv('flow');
    const target = targetDirFor(env);

    // 미설치 상태의 verify → MCP_MODULE_NOT_INSTALLED.
    const before = runCli(env, ['verify']);
    expect(before.status).toBe(1);
    expect(before.stderr).toContain('MCP_MODULE_NOT_INSTALLED');

    // SDK 없이 설치 → 경고(MCP_SDK_MISSING)와 함께 설치되지만 verify 는 MCP_SDK_MISSING 으로 실패(거짓 성공 없음).
    const installed = runCli(env, ['install']);
    expect(installed.status).toBe(0);
    expect(installed.stdout).toContain('INSTALLED hd2lab-office-mcp-module');
    expect(installed.stdout).toContain('MCP_SDK_MISSING');
    expect(existsSync(join(target, 'cli', 'office-mcp-module.mjs'))).toBe(true);
    expect(existsSync(join(target, 'host', 'office-mcp-host.mjs'))).toBe(true);

    const verifySdkMissing = runCli(env, ['verify']);
    expect(verifySdkMissing.status).toBe(1);
    expect(verifySdkMissing.stderr).toContain('MCP_SDK_MISSING');

    // 제거 → 다시 미설치.
    const removed = runCli(env, ['uninstall']);
    expect(removed.status).toBe(0);
    expect(removed.stdout).toContain('UNINSTALLED hd2lab-office-mcp-module');
    expect(existsSync(target)).toBe(false);
    expect(runCli(env, ['verify']).stderr).toContain('MCP_MODULE_NOT_INSTALLED');
    expect(runCli(env, ['uninstall']).stdout).toContain('NOT INSTALLED');
  }, 120_000);

  it('CLI 도 기존 오류 코드를 유지한다 — SDK 비호환 · 파일 변조 · 매니페스트 손상', () => {
    const manifest = manifestOf(extractedBundle);

    // 호환 범위 밖 SDK(0.2.0) — install 거부(MCP_SDK_INCOMPATIBLE), 대상 디렉터리 미생성.
    const fakeSdk = join(root, 'sdk-0.2.0');
    for (const relativeEntry of manifest.frozenSdk.requiredEntries) {
      const destination = join(fakeSdk, relativeEntry);
      mkdirSync(dirname(destination), { recursive: true });
      writeFileSync(
        destination,
        relativeEntry === 'packages/core/package.json'
          ? JSON.stringify({ name: '@mcpilot/core', version: '0.2.0' })
          : 'export {};\n',
        'utf8',
      );
    }
    const incompatibleEnv = isolatedEnv('incompatible');
    const rejected = runCli(incompatibleEnv, ['install', '--sdk', fakeSdk]);
    expect(rejected.status).toBe(1);
    expect(rejected.stderr).toContain('MCP_SDK_INCOMPATIBLE');
    expect(existsSync(targetDirFor(incompatibleEnv))).toBe(false);

    // 번들 파일 변조 → install 거부(MCP_MODULE_CORRUPT).
    const tamperedBundle = join(root, 'tampered-bundle');
    copyDir(extractedBundle, tamperedBundle);
    const tamperedHost = join(tamperedBundle, 'host', 'office-mcp-server-child.mjs');
    writeFileSync(tamperedHost, `${readFileSync(tamperedHost, 'utf8')}\n// tampered\n`, 'utf8');
    const corruptEnv = isolatedEnv('corrupt-bundle');
    const corrupt = runNode([join(tamperedBundle, 'cli', 'office-mcp-module.mjs'), 'install'], corruptEnv, root);
    expect(corrupt.status).toBe(1);
    expect(corrupt.stderr).toContain('MCP_MODULE_CORRUPT');
    expect(existsSync(targetDirFor(corruptEnv))).toBe(false);

    // 번들 매니페스트 손상 → install 거부(MCP_MODULE_MANIFEST_INVALID).
    const badManifestBundle = join(root, 'bad-manifest-bundle');
    copyDir(extractedBundle, badManifestBundle);
    writeFileSync(join(badManifestBundle, 'manifest.json'), '{not-json', 'utf8');
    const badManifestEnv = isolatedEnv('bad-manifest');
    const invalid = runNode([join(badManifestBundle, 'cli', 'office-mcp-module.mjs'), 'install'], badManifestEnv, root);
    expect(invalid.status).toBe(1);
    expect(invalid.stderr).toContain('MCP_MODULE_MANIFEST_INVALID');
    expect(existsSync(targetDirFor(badManifestEnv))).toBe(false);

    // 설치 후 변조 → verify 가 MCP_MODULE_CORRUPT, manifest 손상 → MCP_MODULE_MANIFEST_INVALID.
    const env = isolatedEnv('tamper-installed');
    expect(runCli(env, ['install']).status).toBe(0);
    const target = targetDirFor(env);
    const installedChild = join(target, 'host', 'office-mcp-server-child.mjs');
    writeFileSync(installedChild, `${readFileSync(installedChild, 'utf8')}\n// tampered\n`, 'utf8');
    const tamperedVerify = runCli(env, ['verify']);
    expect(tamperedVerify.status).toBe(1);
    expect(tamperedVerify.stderr).toContain('MCP_MODULE_CORRUPT');

    writeFileSync(join(target, 'manifest.json'), '{not-json', 'utf8');
    const brokenVerify = runCli(env, ['verify']);
    expect(brokenVerify.status).toBe(1);
    expect(brokenVerify.stderr).toContain('MCP_MODULE_MANIFEST_INVALID');
  }, 120_000);
});
