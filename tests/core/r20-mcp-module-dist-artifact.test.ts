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
import {
  chmodSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  readdirSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from 'node:fs';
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

  function makeSdk(name: string, version: string): string {
    const manifest = manifestOf(extractedBundle);
    const sdkDir = join(root, name);
    for (const relativeEntry of manifest.frozenSdk.requiredEntries) {
      const destination = join(sdkDir, relativeEntry);
      mkdirSync(dirname(destination), { recursive: true });
      writeFileSync(
        destination,
        relativeEntry === 'packages/core/package.json'
          ? JSON.stringify({ name: '@mcpilot/core', version })
          : 'export {};\n',
        'utf8',
      );
    }
    return sdkDir;
  }

  it('합성 비모듈 폴더(keep.txt) — install·uninstall 모두 거부하고 원본을 보존한다(standalone CLI · 개발용 installer 일치)', () => {
    const env = isolatedEnv('nonmodule');
    const target = join(root, 'nonmodule-folder');
    mkdirSync(target, { recursive: true });
    writeFileSync(join(target, 'keep.txt'), 'precious-user-data\n', 'utf8');

    const installed = runCli(env, ['install', '--target', target]);
    expect(installed.status).toBe(1);
    expect(installed.stderr).toContain('MCP_TARGET_NOT_OWNED');
    expect(readdirSync(target)).toEqual(['keep.txt']);
    expect(readFileSync(join(target, 'keep.txt'), 'utf8')).toBe('precious-user-data\n');

    const uninstalled = runCli(env, ['uninstall', '--target', target]);
    expect(uninstalled.status).toBe(1);
    expect(uninstalled.stderr).toContain('MCP_TARGET_NOT_OWNED');
    expect(readdirSync(target)).toEqual(['keep.txt']);
    expect(readFileSync(join(target, 'keep.txt'), 'utf8')).toBe('precious-user-data\n');

    // 기본 경로(<app_data_dir>/mcp-module)에 유관 파일이 있는 경우도 동일하게 거부·보존.
    const defaultEnv = isolatedEnv('nonmodule-default');
    const defaultTarget = targetDirFor(defaultEnv);
    mkdirSync(defaultTarget, { recursive: true });
    writeFileSync(join(defaultTarget, 'keep.txt'), 'default-keep\n', 'utf8');
    const defaultInstall = runCli(defaultEnv, ['install']);
    expect(defaultInstall.status).toBe(1);
    expect(defaultInstall.stderr).toContain('MCP_TARGET_NOT_OWNED');
    const defaultUninstall = runCli(defaultEnv, ['uninstall']);
    expect(defaultUninstall.status).toBe(1);
    expect(defaultUninstall.stderr).toContain('MCP_TARGET_NOT_OWNED');
    expect(readdirSync(defaultTarget)).toEqual(['keep.txt']);
    expect(readFileSync(join(defaultTarget, 'keep.txt'), 'utf8')).toBe('default-keep\n');

    // 개발용 installer 도 같은 로직(공유 모듈)을 쓴다 — 같은 거부·보존.
    const devInstall = runDevInstaller(['install', '--bundle', bundleDir, '--target', target]);
    expect(devInstall.status).toBe(1);
    expect(devInstall.stderr).toContain('MCP_TARGET_NOT_OWNED');
    const devUninstall = runDevInstaller(['uninstall', '--target', target]);
    expect(devUninstall.status).toBe(1);
    expect(devUninstall.stderr).toContain('MCP_TARGET_NOT_OWNED');
    expect(readdirSync(target)).toEqual(['keep.txt']);
    expect(readFileSync(join(target, 'keep.txt'), 'utf8')).toBe('precious-user-data\n');
  }, 120_000);

  it('경로 오지정(파일 · 홈 · 심볼릭 링크 · 루트)은 install/uninstall 모두 거부하고 원본을 보존한다', () => {
    const env = isolatedEnv('unsafe-path');

    // 파일 경로.
    const fileTarget = join(root, 'not-a-dir.txt');
    writeFileSync(fileTarget, 'file-content\n', 'utf8');
    const fileInstall = runCli(env, ['install', '--target', fileTarget]);
    expect(fileInstall.status).toBe(1);
    expect(fileInstall.stderr).toContain('MCP_TARGET_NOT_DIRECTORY');
    const fileUninstall = runCli(env, ['uninstall', '--target', fileTarget]);
    expect(fileUninstall.status).toBe(1);
    expect(fileUninstall.stderr).toContain('MCP_TARGET_NOT_DIRECTORY');
    expect(readFileSync(fileTarget, 'utf8')).toBe('file-content\n');

    // 홈 디렉터리 자체(HOME 은 격리된 테스트 홈).
    const homeDir = env['HOME']!;
    mkdirSync(homeDir, { recursive: true });
    writeFileSync(join(homeDir, 'keep.txt'), 'home-keep\n', 'utf8');
    const homeInstall = runCli(env, ['install', '--target', homeDir]);
    expect(homeInstall.status).toBe(1);
    expect(homeInstall.stderr).toContain('MCP_TARGET_PATH_UNSAFE');
    expect(homeInstall.stderr).toContain('home-directory');
    const homeUninstall = runCli(env, ['uninstall', '--target', homeDir]);
    expect(homeUninstall.status).toBe(1);
    expect(homeUninstall.stderr).toContain('MCP_TARGET_PATH_UNSAFE');
    expect(readFileSync(join(homeDir, 'keep.txt'), 'utf8')).toBe('home-keep\n');

    // 심볼릭 링크.
    const linkReal = join(root, 'symlink-real');
    mkdirSync(linkReal, { recursive: true });
    writeFileSync(join(linkReal, 'keep.txt'), 'link-keep\n', 'utf8');
    const linkTarget = join(root, 'symlink-target');
    spawnSync('ln', ['-s', linkReal, linkTarget]);
    const linkInstall = runCli(env, ['install', '--target', linkTarget]);
    expect(linkInstall.status).toBe(1);
    expect(linkInstall.stderr).toContain('MCP_TARGET_PATH_UNSAFE');
    expect(linkInstall.stderr).toContain('symlink-target');
    expect(readFileSync(join(linkReal, 'keep.txt'), 'utf8')).toBe('link-keep\n');

    // 파일 시스템 루트.
    const rootInstall = runCli(env, ['install', '--target', '/']);
    expect(rootInstall.status).toBe(1);
    expect(rootInstall.stderr).toContain('MCP_TARGET_PATH_UNSAFE');
    expect(rootInstall.stderr).toContain('filesystem-root');
  }, 120_000);

  it('소유 모듈 폴더 + keep.txt — 업데이트·제거 시 모듈 파일만 교체/삭제하고 무관 파일을 보존한다', () => {
    const env = isolatedEnv('owned-preserve');
    const sdk = makeSdk('owned-sdk', '0.1.0-alpha');
    const target = targetDirFor(env);

    const first = runCli(env, ['install', '--sdk', sdk]);
    expect(first.status, first.stderr).toBe(0);
    expect(first.stdout).toContain('INSTALLED hd2lab-office-mcp-module');
    const firstVerify = runCli(env, ['verify']);
    expect(firstVerify.status, firstVerify.stderr).toBe(0);
    expect(firstVerify.stdout).toContain('VERIFY OK hd2lab-office-mcp-module');
    expect(firstVerify.stdout).toContain('tools 124');

    // 소유 모듈 폴더 안에 사용자 무관 파일(루트 + 하위 디렉터리 + 관리 디렉터리 내부).
    writeFileSync(join(target, 'keep.txt'), 'user-keep\n', 'utf8');
    mkdirSync(join(target, 'notes'), { recursive: true });
    writeFileSync(join(target, 'notes', 'memo.txt'), 'note-keep\n', 'utf8');
    writeFileSync(join(target, 'host', 'host-keep.txt'), 'host-keep\n', 'utf8');

    // 업데이트(재설치) — 모듈 파일은 새로 교체, 무관 파일 3개는 보존.
    const updated = runCli(env, ['install', '--sdk', sdk]);
    expect(updated.status, updated.stderr).toBe(0);
    expect(updated.stdout).toContain('INSTALLED hd2lab-office-mcp-module');
    expect(updated.stdout).toContain('preservedUnrelatedFiles: 3');
    expect(readFileSync(join(target, 'keep.txt'), 'utf8')).toBe('user-keep\n');
    expect(readFileSync(join(target, 'notes', 'memo.txt'), 'utf8')).toBe('note-keep\n');
    expect(readFileSync(join(target, 'host', 'host-keep.txt'), 'utf8')).toBe('host-keep\n');
    expect(runCli(env, ['verify']).status).toBe(0);

    // 제거 — 매니페스트에 기록된 모듈 파일 + manifest.json + local.json 만 삭제, 무관 파일 보존.
    const removed = runCli(env, ['uninstall']);
    expect(removed.status, removed.stderr).toBe(0);
    expect(removed.stdout).toContain('UNINSTALLED hd2lab-office-mcp-module');
    expect(removed.stdout).toContain('무관 파일 3개 보존');
    expect(existsSync(join(target, 'manifest.json'))).toBe(false);
    expect(existsSync(join(target, 'local.json'))).toBe(false);
    expect(existsSync(join(target, 'cli', 'office-mcp-module.mjs'))).toBe(false);
    expect(existsSync(join(target, 'host', 'office-mcp-host.mjs'))).toBe(false);
    expect(existsSync(join(target, 'host', 'office-mcp-server-child.mjs'))).toBe(false);
    expect(readFileSync(join(target, 'keep.txt'), 'utf8')).toBe('user-keep\n');
    expect(readFileSync(join(target, 'notes', 'memo.txt'), 'utf8')).toBe('note-keep\n');
    expect(readFileSync(join(target, 'host', 'host-keep.txt'), 'utf8')).toBe('host-keep\n');
    // 빈 디렉터리(cli)는 정리되고, 무관 파일이 남은 디렉터리는 보존된다.
    expect(existsSync(join(target, 'cli'))).toBe(false);
    expect(existsSync(target)).toBe(true);
    // 이제 manifest 가 없으니 재제거는 NOT INSTALLED 가 아니라 비모듈 폴더 거부.
    const again = runCli(env, ['uninstall']);
    expect(again.status).toBe(1);
    expect(again.stderr).toContain('MCP_TARGET_NOT_OWNED');
    expect(readFileSync(join(target, 'keep.txt'), 'utf8')).toBe('user-keep\n');
  }, 120_000);

  it('빈 디렉터리 / 미존재 경로 정상 install → verify → uninstall PASS (빈 디렉터리는 제거 후 함께 정리)', () => {
    const env = isolatedEnv('empty-dir');
    const sdk = makeSdk('empty-sdk', '0.1.0-alpha');
    const emptyTarget = join(root, 'empty-target');
    mkdirSync(emptyTarget, { recursive: true });

    const installed = runCli(env, ['install', '--target', emptyTarget, '--sdk', sdk]);
    expect(installed.status, installed.stderr).toBe(0);
    expect(installed.stdout).toContain('INSTALLED hd2lab-office-mcp-module');
    const verified = runCli(env, ['verify', '--target', emptyTarget]);
    expect(verified.status, verified.stderr).toBe(0);
    expect(verified.stdout).toContain('VERIFY OK hd2lab-office-mcp-module');
    const removed = runCli(env, ['uninstall', '--target', emptyTarget]);
    expect(removed.status, removed.stderr).toBe(0);
    expect(removed.stdout).toContain('UNINSTALLED hd2lab-office-mcp-module');
    expect(existsSync(emptyTarget)).toBe(false);

    const absentTarget = join(root, 'absent-path', 'nested', 'mcp-module');
    const installedAbsent = runCli(env, ['install', '--target', absentTarget, '--sdk', sdk]);
    expect(installedAbsent.status, installedAbsent.stderr).toBe(0);
    expect(runCli(env, ['verify', '--target', absentTarget]).status).toBe(0);
    const removedAbsent = runCli(env, ['uninstall', '--target', absentTarget]);
    expect(removedAbsent.status, removedAbsent.stderr).toBe(0);
    expect(existsSync(absentTarget)).toBe(false);
  }, 120_000);

  it('소유 설치본 내부 host(상위 디렉터리)가 외부를 가리키는 심볼릭 링크 — uninstall·install(업데이트) 모두 거부하고 외부 파일을 원문 보존한다', () => {
    const env = isolatedEnv('symlink-host');
    const sdk = makeSdk('symlink-sdk', '0.1.0-alpha');
    const target = targetDirFor(env);
    const installed = runCli(env, ['install', '--sdk', sdk]);
    expect(installed.status, installed.stderr).toBe(0);
    expect(runCli(env, ['verify']).status).toBe(0);

    // 외부 합성 디렉터리 — 설치본 내부 host 를 이곳을 가리키는 심볼릭 링크로 교체한다.
    const external = join(root, 'symlink-host-external');
    mkdirSync(join(external, 'host'), { recursive: true });
    const externalHost = join(external, 'host', 'office-mcp-host.mjs');
    const externalChild = join(external, 'host', 'office-mcp-server-child.mjs');
    writeFileSync(externalHost, 'EXTERNAL-HOST-ORIGINAL\n', 'utf8');
    writeFileSync(externalChild, 'EXTERNAL-CHILD-ORIGINAL\n', 'utf8');
    writeFileSync(join(external, 'keep.txt'), 'external-keep\n', 'utf8');

    const originalManifest = readFileSync(join(target, 'manifest.json'), 'utf8');
    rmSync(join(target, 'host'), { recursive: true, force: true });
    symlinkSync(join(external, 'host'), join(target, 'host'), 'dir');

    // uninstall — exit 0 으로 성공 표시하지 않고 non-zero 거부, 외부 파일은 원문 보존.
    const uninstalled = runCli(env, ['uninstall']);
    expect(uninstalled.status).toBe(1);
    expect(uninstalled.stderr).toContain('MCP_TARGET_PATH_UNSAFE');
    expect(uninstalled.stderr).toContain('symlink-component');
    expect(readFileSync(externalHost, 'utf8')).toBe('EXTERNAL-HOST-ORIGINAL\n');
    expect(readFileSync(externalChild, 'utf8')).toBe('EXTERNAL-CHILD-ORIGINAL\n');
    expect(readFileSync(join(external, 'keep.txt'), 'utf8')).toBe('external-keep\n');
    expect(readFileSync(join(target, 'manifest.json'), 'utf8')).toBe(originalManifest);
    expect(existsSync(join(target, 'cli', 'office-mcp-module.mjs'))).toBe(true);

    // install(업데이트) — 같은 심볼릭 링크 조건에서도 non-zero 거부, 외부 파일 원문 보존.
    const updated = runCli(env, ['install', '--sdk', sdk]);
    expect(updated.status).toBe(1);
    expect(updated.stderr).toContain('MCP_TARGET_PATH_UNSAFE');
    expect(updated.stderr).toContain('symlink-component');
    expect(readFileSync(externalHost, 'utf8')).toBe('EXTERNAL-HOST-ORIGINAL\n');
    expect(readFileSync(externalChild, 'utf8')).toBe('EXTERNAL-CHILD-ORIGINAL\n');
    expect(readFileSync(join(external, 'keep.txt'), 'utf8')).toBe('external-keep\n');
    expect(readFileSync(join(target, 'manifest.json'), 'utf8')).toBe(originalManifest);
    // 거부는 변경 전에 일어난다 — 스테이징·백업·실패 잔여물이 생기지 않는다.
    const leftovers = readdirSync(dirname(target)).filter((name) => name.startsWith('mcp-module.'));
    expect(leftovers).toEqual([]);
  }, 120_000);

  it('제거 중 실패 + 백업 복원 실패 시 non-zero 실패로 보고하고 유일한 백업 디렉터리를 삭제하지 않고 보존한다', () => {
    const env = isolatedEnv('rollback-fail');
    const sdk = makeSdk('rollback-fail-sdk', '0.1.0-alpha');
    const target = targetDirFor(env);
    expect(runCli(env, ['install', '--sdk', sdk]).status).toBe(0);

    const hostDir = join(target, 'host');
    const hostFiles = [join(hostDir, 'office-mcp-host.mjs'), join(hostDir, 'office-mcp-server-child.mjs')];
    const originalHost = readFileSync(hostFiles[0]!);
    // unlink(제거)와 cpSync(백업 복원)가 모두 실패하도록 디렉터리 쓰기 불가 + 파일 읽기 전용.
    chmodSync(hostFiles[0]!, 0o444);
    chmodSync(hostFiles[1]!, 0o444);
    chmodSync(hostDir, 0o555);
    try {
      const removed = runCli(env, ['uninstall']);
      expect(removed.status).toBe(1);
      expect(removed.stderr).toContain('UNINSTALL FAILED');
      expect(removed.stderr).toContain('rollback: 실패');
      expect(removed.stderr).toContain('백업 디렉터리를 보존했습니다');
      expect(removed.stderr).not.toContain('원상 복구했습니다');
      expect(removed.stdout).not.toContain('UNINSTALLED');

      const backups = readdirSync(dirname(target)).filter((name) => name.startsWith('mcp-module.uninstall-backup-'));
      expect(backups).toHaveLength(1);
      const backupDir = join(dirname(target), backups[0]!);
      expect(existsSync(join(backupDir, 'manifest.json'))).toBe(true);
      expect(existsSync(join(backupDir, 'host', 'office-mcp-host.mjs'))).toBe(true);
      expect(readFileSync(join(backupDir, 'host', 'office-mcp-host.mjs')).equals(originalHost)).toBe(true);
      // 무관 파일이 있었다면 그것도 보존된다.
    } finally {
      chmodSync(hostDir, 0o755);
      for (const file of hostFiles) {
        try {
          chmodSync(file, 0o644);
        } catch {
          /* 삭제됐을 수 있음 */
        }
      }
    }
  }, 120_000);

  it('업데이트 실패(스왑 후 검사 실패) 시 rollback — 기존 설치본과 무관 파일을 정확히 보존한다', () => {
    const env = isolatedEnv('rollback');
    const sdk = makeSdk('rollback-sdk', '0.1.0-alpha');
    const target = targetDirFor(env);

    const installed = runCli(env, ['install', '--sdk', sdk]);
    expect(installed.status, installed.stderr).toBe(0);
    writeFileSync(join(target, 'keep.txt'), 'rollback-keep\n', 'utf8');
    const originalManifest = readFileSync(join(target, 'manifest.json'), 'utf8');
    const originalHost = readFileSync(join(target, 'host', 'office-mcp-host.mjs'));

    // 업데이트 번들: 파일은 그대로, 매니페스트 runtime.node 만 만족 불가(>=99.0.0) — 스왑 후 검사에서 실패한다.
    const futureBundle = join(root, 'rollback-future-bundle');
    copyDir(extractedBundle, futureBundle);
    const futureManifest = manifestOf(futureBundle);
    writeFileSync(
      join(futureBundle, 'manifest.json'),
      `${JSON.stringify({ ...futureManifest, runtime: { node: '>=99.0.0' } }, null, 2)}\n`,
      'utf8',
    );

    const failed = runCli(env, ['install', '--sdk', sdk, '--bundle', futureBundle]);
    expect(failed.status).toBe(1);
    expect(failed.stderr).toContain('MCP_RUNTIME_INCOMPATIBLE');
    expect(failed.stderr).toContain('rollback: 완료');

    // 기존 설치본이 바이트 그대로 보존되고, 무관 파일도 남고, verify 가 통과한다.
    expect(readFileSync(join(target, 'manifest.json'), 'utf8')).toBe(originalManifest);
    expect(Buffer.compare(readFileSync(join(target, 'host', 'office-mcp-host.mjs')), originalHost)).toBe(0);
    expect(readFileSync(join(target, 'keep.txt'), 'utf8')).toBe('rollback-keep\n');
    expect(runCli(env, ['verify']).status).toBe(0);
    // 백업·스테이징·실패 잔여물이 남지 않는다.
    const leftovers = readdirSync(dirname(target)).filter((name) => name.startsWith('mcp-module.'));
    expect(leftovers).toEqual([]);
  }, 120_000);
});
