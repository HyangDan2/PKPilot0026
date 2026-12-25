/**
 * R2.0 P1-1 잔여 교정 — 설치 경계 단위 테스트(외부 SDK·실제 호스트 없이 규칙만 검증).
 *
 *  - 기본 탐색 경로(OS별 앱 데이터 디렉터리 → `<app_data_dir>/mcp-module` → `<resource_dir>/mcp-module`)
 *  - manifest 모양 검증 · 파일 무결성(sha256) · Node 런타임 범위 · frozen SDK 호환 범위
 *  - 미설치/손상/런타임/SDK 상태 코드와 한국어 메시지, 손상된 사용자 설치의 거짓 폴백 금지
 */

import { createHash } from 'node:crypto';
import {
  chmodSync,
  cpSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  symlinkSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';

import { afterEach, describe, expect, it } from 'vitest';

import {
  compareVersions,
  computeBundleDigest,
  defaultModuleSearchCandidates,
  discoverInstalledModule,
  inspectInstallTarget,
  inspectModuleDir,
  MCP_MODULE_APP_IDENTIFIER,
  moduleManagedRelativePaths,
  parseVersion,
  resolveAppDataDir,
  resolveFrozenSdkDir,
  satisfiesVersionRange,
  validateManifestShape,
  verifyModuleIntegrity,
  type McpModuleManifest,
  type McpModuleManifestFile,
} from '../../apps/desktop/host/install-boundary';
import { removeManagedFiles, rollbackCommittedInstall } from '../../scripts/office-mcp-module-cli';

const cleanups: string[] = [];

afterEach(() => {
  while (cleanups.length > 0) {
    const dir = cleanups.pop()!;
    rmSync(dir, { recursive: true, force: true });
  }
});

function tempDir(prefix: string): string {
  const dir = mkdtempSync(join(tmpdir(), prefix));
  cleanups.push(dir);
  return dir;
}

function sha256(content: string): string {
  return createHash('sha256').update(content).digest('hex');
}

const HOST_CONTENT = '// host entry\nexport const host = true;\n';
const CHILD_CONTENT = '// child entry\nexport const child = true;\n';
const REQUIRED_SDK_ENTRIES = ['packages/core/dist/index.js', 'packages/core/package.json'];

function makeManifest(files: McpModuleManifestFile[], overrides: { node?: string; sdkRange?: string } = {}): McpModuleManifest {
  return {
    schemaVersion: 1,
    artifact: 'hd2lab-office-mcp-module',
    version: '2.0.0',
    module: {
      id: 'office',
      name: 'Office Standalone',
      version: '2.0.0',
      toolManifestVersion: '1.0.0',
      toolCount: 124,
      toolListDigest: '3e1a1373ac237578fe9afdb515e6fe841f132dab6703ec83ff613d2397ed108a',
    },
    entryPoint: 'host/office-mcp-host.mjs',
    childEntryPoint: 'host/office-mcp-server-child.mjs',
    files,
    bundleSha256: computeBundleDigest(files),
    runtime: { node: overrides.node ?? '>=20.19.0' },
    frozenSdk: {
      name: 'mcpilot0001',
      version: '0.1.0-alpha',
      compatibleRange: overrides.sdkRange ?? '>=0.1.0-alpha <0.2.0',
      requiredEntries: REQUIRED_SDK_ENTRIES,
      mcpSdkVersion: '1.32.2',
    },
    builtAt: '2026-12-25T00:00:00.000Z',
    sourceCommit: 'test',
  };
}

function createModuleDir(overrides: { node?: string; sdkRange?: string } = {}): { dir: string; manifest: McpModuleManifest } {
  const dir = tempDir('pk26-ib-module-');
  mkdirSync(join(dir, 'host'), { recursive: true });
  writeFileSync(join(dir, 'host/office-mcp-host.mjs'), HOST_CONTENT, 'utf8');
  writeFileSync(join(dir, 'host/office-mcp-server-child.mjs'), CHILD_CONTENT, 'utf8');
  const files: McpModuleManifestFile[] = [
    { path: 'host/office-mcp-host.mjs', sha256: sha256(HOST_CONTENT), bytes: Buffer.byteLength(HOST_CONTENT) },
    { path: 'host/office-mcp-server-child.mjs', sha256: sha256(CHILD_CONTENT), bytes: Buffer.byteLength(CHILD_CONTENT) },
  ].sort((a, b) => (a.path < b.path ? -1 : a.path > b.path ? 1 : 0));
  const manifest = makeManifest(files, overrides);
  writeFileSync(join(dir, 'manifest.json'), `${JSON.stringify(manifest, null, 2)}\n`, 'utf8');
  return { dir, manifest };
}

function createFakeSdk(version = '0.1.0-alpha'): string {
  const dir = tempDir('pk26-ib-sdk-');
  mkdirSync(join(dir, 'packages/core/dist'), { recursive: true });
  writeFileSync(join(dir, 'packages/core/dist/index.js'), 'export {};\n', 'utf8');
  writeFileSync(join(dir, 'packages/core/package.json'), JSON.stringify({ name: '@mcpilot/core', version }), 'utf8');
  return dir;
}

function isolatedEnv(): NodeJS.ProcessEnv {
  const root = tempDir('pk26-ib-home-');
  return {
    HOME: join(root, 'home'),
    XDG_DATA_HOME: join(root, 'xdg'),
    APPDATA: join(root, 'appdata'),
    USERPROFILE: join(root, 'win-home'),
  };
}

describe('R2.0 설치 경계 — 기본 탐색 경로(OS별 앱 데이터 디렉터리)', () => {
  it('app_data_dir 는 Tauri 규칙(identifier 하위)과 같다', () => {
    expect(resolveAppDataDir({ platform: 'linux', env: { XDG_DATA_HOME: '/xdg' } })).toBe(
      join('/xdg', MCP_MODULE_APP_IDENTIFIER),
    );
    expect(resolveAppDataDir({ platform: 'linux', env: { HOME: '/home/u' } })).toBe(
      join('/home/u', '.local', 'share', MCP_MODULE_APP_IDENTIFIER),
    );
    expect(resolveAppDataDir({ platform: 'darwin', env: { HOME: '/Users/u' } })).toBe(
      join('/Users/u', 'Library', 'Application Support', MCP_MODULE_APP_IDENTIFIER),
    );
    expect(resolveAppDataDir({ platform: 'win32', env: { APPDATA: 'C:\\Users\\u\\AppData\\Roaming' } })).toBe(
      join('C:\\Users\\u\\AppData\\Roaming', MCP_MODULE_APP_IDENTIFIER),
    );
    expect(resolveAppDataDir({ platform: 'linux', env: {} })).toBeNull();
  });

  it('탐색 후보 순서는 사용자 설치(mcp-module) → 앱 리소스(mcp-module)다', () => {
    const candidates = defaultModuleSearchCandidates({
      platform: 'linux',
      env: { XDG_DATA_HOME: '/xdg' },
      resourceDir: '/app/resources',
    });
    expect(candidates).toEqual([
      { source: 'user-install', dir: join('/xdg', MCP_MODULE_APP_IDENTIFIER, 'mcp-module') },
      { source: 'app-resource', dir: join('/app/resources', 'mcp-module') },
    ]);
    const withoutResource = defaultModuleSearchCandidates({ platform: 'linux', env: { XDG_DATA_HOME: '/xdg' } });
    expect(withoutResource).toHaveLength(1);
    expect(withoutResource[0]).toEqual({ source: 'user-install', dir: join('/xdg', MCP_MODULE_APP_IDENTIFIER, 'mcp-module') });
  });
});

describe('R2.0 설치 경계 — semver 범위', () => {
  it('prerelease 포함 버전 비교와 AND 절 범위를 판정한다', () => {
    expect(parseVersion('v20.19.5')).toMatchObject({ major: 20, minor: 19, patch: 5 });
    expect(compareVersions('0.1.0-alpha', '0.1.0')).toBe(-1);
    expect(compareVersions('0.1.0-alpha', '0.1.0-alpha')).toBe(0);
    expect(compareVersions('0.2.0', '0.1.0-alpha')).toBeGreaterThan(0);
    expect(satisfiesVersionRange('20.19.0', '>=20.19.0')).toBe(true);
    expect(satisfiesVersionRange('20.18.9', '>=20.19.0')).toBe(false);
    expect(satisfiesVersionRange('0.1.0-alpha', '>=0.1.0-alpha <0.2.0')).toBe(true);
    expect(satisfiesVersionRange('0.2.0', '>=0.1.0-alpha <0.2.0')).toBe(false);
    expect(satisfiesVersionRange('0.1.0', '>=0.1.0-alpha <0.2.0')).toBe(true);
    expect(satisfiesVersionRange('not-a-version', '>=20.19.0')).toBe(false);
    expect(satisfiesVersionRange('20.19.0', '')).toBe(false);
  });
});

describe('R2.0 설치 경계 — 매니페스트·무결성', () => {
  it('정상 매니페스트는 통과하고 위험한 경로·필드 누락은 거부한다', () => {
    const { manifest } = createModuleDir();
    expect(validateManifestShape(manifest)).not.toBeNull();

    const withEntryEscape = { ...manifest, entryPoint: '../escape.mjs' };
    expect(validateManifestShape(withEntryEscape)).toBeNull();
    const withBadSchema = { ...manifest, schemaVersion: 2 };
    expect(validateManifestShape(withBadSchema)).toBeNull();
    const withMissingEntryInFiles = {
      ...manifest,
      files: manifest.files.map((file) => ({ ...file, path: 'host/other.mjs' })),
    };
    expect(validateManifestShape(withMissingEntryInFiles)).toBeNull();
    const withBadHash = {
      ...manifest,
      files: manifest.files.map((file) => ({ ...file, sha256: 'zz' })),
    };
    expect(validateManifestShape(withBadHash)).toBeNull();
    const withSdkEscape = {
      ...manifest,
      frozenSdk: { ...manifest.frozenSdk, requiredEntries: ['../secret'] },
    };
    expect(validateManifestShape(withSdkEscape)).toBeNull();
  });

  it('내용이 같으면 통과, 파일 변조·삭제·크기 변경은 MCP_MODULE_CORRUPT', () => {
    const { dir, manifest } = createModuleDir();
    expect(verifyModuleIntegrity(dir, manifest)).toBeNull();

    writeFileSync(join(dir, 'host/office-mcp-host.mjs'), '// tampered\n', 'utf8');
    const tampered = verifyModuleIntegrity(dir, manifest);
    expect(tampered).toMatchObject({ code: 'MCP_MODULE_CORRUPT' });
    expect(tampered?.details).toMatchObject({ path: 'host/office-mcp-host.mjs', reason: 'size-mismatch' });

    writeFileSync(join(dir, 'host/office-mcp-host.mjs'), HOST_CONTENT, 'utf8');
    rmSync(join(dir, 'host/office-mcp-server-child.mjs'));
    const missing = verifyModuleIntegrity(dir, manifest);
    expect(missing).toMatchObject({ code: 'MCP_MODULE_CORRUPT' });
    expect(missing?.details).toMatchObject({ reason: 'file-missing' });
  });

  it('manifest.json 이 깨졌으면 MCP_MODULE_MANIFEST_INVALID', () => {
    const { dir } = createModuleDir();
    writeFileSync(join(dir, 'manifest.json'), '{not-json', 'utf8');
    const inspection = inspectModuleDir(dir, { env: {}, nodeVersion: '20.19.0' });
    expect(inspection.ok).toBe(false);
    if (!inspection.ok) {
      expect(inspection.error.code).toBe('MCP_MODULE_MANIFEST_INVALID');
      expect(inspection.error.details).toMatchObject({ reason: 'manifest-not-json' });
    }
  });
});

describe('R2.0 설치 경계 — Node 런타임 · frozen SDK', () => {
  it('런타임 버전이 낮으면 MCP_RUNTIME_INCOMPATIBLE', () => {
    const { dir } = createModuleDir();
    const sdk = createFakeSdk();
    const inspection = inspectModuleDir(dir, { env: { MCPILOT_DIR: sdk }, nodeVersion: '18.20.0' });
    expect(inspection.ok).toBe(false);
    if (!inspection.ok) {
      expect(inspection.error.code).toBe('MCP_RUNTIME_INCOMPATIBLE');
      expect(inspection.error.message).toContain('Node.js 런타임 버전');
      expect(inspection.error.details).toMatchObject({ requiredRange: '>=20.19.0', actualVersion: '18.20.0' });
    }
  });

  it('SDK 경로가 없거나 엔트리가 빠지면 MCP_SDK_MISSING, 버전이 범위 밖이면 MCP_SDK_INCOMPATIBLE', () => {
    const { dir, manifest } = createModuleDir();
    const noSdk = inspectModuleDir(dir, { env: {}, nodeVersion: '20.19.0' });
    expect(noSdk.ok).toBe(false);
    if (!noSdk.ok) {
      expect(noSdk.error.code).toBe('MCP_SDK_MISSING');
      expect(noSdk.error.details).toMatchObject({ reason: 'sdk-path-unset' });
      expect(noSdk.error.message).toContain('frozen MCPilot0001 SDK');
    }

    const emptySdk = tempDir('pk26-ib-empty-sdk-');
    const missingEntries = inspectModuleDir(dir, { env: { MCPILOT_DIR: emptySdk }, nodeVersion: '20.19.0' });
    expect(missingEntries.ok).toBe(false);
    if (!missingEntries.ok) {
      expect(missingEntries.error.code).toBe('MCP_SDK_MISSING');
      expect(missingEntries.error.details).toMatchObject({ reason: 'sdk-entries-missing' });
    }

    const incompatibleSdk = createFakeSdk('0.2.0');
    const incompatible = inspectModuleDir(dir, { env: { MCPILOT_DIR: incompatibleSdk }, nodeVersion: '20.19.0' });
    expect(incompatible.ok).toBe(false);
    if (!incompatible.ok) {
      expect(incompatible.error.code).toBe('MCP_SDK_INCOMPATIBLE');
      expect(incompatible.error.details).toMatchObject({
        requiredRange: manifest.frozenSdk.compatibleRange,
        actualVersion: '0.2.0',
      });
    }
  });

  it('frozen SDK 경로는 MCPILOT_DIR 이 local.json(frozenSdkDir) 보다 우선한다', () => {
    const { dir } = createModuleDir();
    const localSdk = createFakeSdk('0.1.0-alpha');
    const envSdk = createFakeSdk('0.1.0-alpha');
    writeFileSync(join(dir, 'local.json'), JSON.stringify({ frozenSdkDir: localSdk }), 'utf8');

    expect(resolveFrozenSdkDir(dir, {})).toBe(localSdk);
    expect(resolveFrozenSdkDir(dir, { MCPILOT_DIR: envSdk })).toBe(envSdk);

    const viaLocal = inspectModuleDir(dir, { env: {}, nodeVersion: '20.19.0' });
    expect(viaLocal.ok).toBe(true);
    if (viaLocal.ok) expect(viaLocal.info.frozenSdkDir).toBe(localSdk);
  });
});

describe('R2.0 설치 경계 — 기본 탐색과 상태 코드', () => {
  it('미설치면 MCP_MODULE_NOT_INSTALLED + 한국어 메시지 + 탐색 경로', () => {
    const env = isolatedEnv();
    const discovery = discoverInstalledModule({ platform: 'linux', env, resourceDir: null });
    expect(discovery.ok).toBe(false);
    if (!discovery.ok) {
      expect(discovery.error.code).toBe('MCP_MODULE_NOT_INSTALLED');
      expect(discovery.error.message).toContain('설치되어 있지 않습니다');
      expect(discovery.error.recoverable).toBe(true);
      expect(discovery.error.documentUnchanged).toBe(true);
      const searched = (discovery.error.details as { searchedPaths: string[] }).searchedPaths;
      expect(searched).toEqual([join(env['XDG_DATA_HOME']!, MCP_MODULE_APP_IDENTIFIER, 'mcp-module')]);
    }
  });

  it('사용자 설치 경로에서 발견하면 source=user-install 로 ok', () => {
    const env = isolatedEnv();
    const sdk = createFakeSdk();
    const { dir } = createModuleDir();
    writeFileSync(join(dir, 'local.json'), JSON.stringify({ frozenSdkDir: sdk }), 'utf8');
    const target = join(env['XDG_DATA_HOME']!, MCP_MODULE_APP_IDENTIFIER, 'mcp-module');
    mkdirSync(dirname(target), { recursive: true });
    cpSync(dir, target, { recursive: true });

    const discovery = discoverInstalledModule({ platform: 'linux', env, resourceDir: null, nodeVersion: '20.19.0' });
    expect(discovery.ok).toBe(true);
    if (discovery.ok) {
      expect(discovery.source).toBe('user-install');
      expect(discovery.info.moduleDir).toBe(target);
      expect(discovery.info.manifest.module.toolCount).toBe(124);
    }
  });

  it('손상된 사용자 설치가 있으면 유효한 앱 리소스로 조용히 폴백하지 않는다', () => {
    const env = isolatedEnv();
    const sdk = createFakeSdk();
    const resourceRoot = tempDir('pk26-ib-resource-');
    const good = createModuleDir();
    writeFileSync(join(good.dir, 'local.json'), JSON.stringify({ frozenSdkDir: sdk }), 'utf8');
    const resourceModule = join(resourceRoot, 'mcp-module');
    mkdirSync(dirname(resourceModule), { recursive: true });
    cpSync(good.dir, resourceModule, { recursive: true });

    const broken = createModuleDir();
    writeFileSync(join(broken.dir, 'local.json'), JSON.stringify({ frozenSdkDir: sdk }), 'utf8');
    writeFileSync(join(broken.dir, 'host/office-mcp-host.mjs'), 'tampered', 'utf8');
    const userModule = join(env['XDG_DATA_HOME']!, MCP_MODULE_APP_IDENTIFIER, 'mcp-module');
    mkdirSync(dirname(userModule), { recursive: true });
    cpSync(broken.dir, userModule, { recursive: true });

    const discovery = discoverInstalledModule({
      platform: 'linux',
      env,
      resourceDir: resourceRoot,
      nodeVersion: '20.19.0',
    });
    expect(discovery.ok).toBe(false);
    if (!discovery.ok) {
      expect(discovery.error.code).toBe('MCP_MODULE_CORRUPT');
      expect((discovery.error.details as { moduleDir: string }).moduleDir).toBe(userModule);
    }
  });

  it('사용자 설치가 없고 앱 리소스에만 있으면 app-resource 로 찾는다', () => {
    const env = isolatedEnv();
    const sdk = createFakeSdk();
    const resourceRoot = tempDir('pk26-ib-resource-');
    const good = createModuleDir();
    writeFileSync(join(good.dir, 'local.json'), JSON.stringify({ frozenSdkDir: sdk }), 'utf8');
    const resourceModule = join(resourceRoot, 'mcp-module');
    mkdirSync(dirname(resourceModule), { recursive: true });
    cpSync(good.dir, resourceModule, { recursive: true });

    const discovery = discoverInstalledModule({
      platform: 'linux',
      env,
      resourceDir: resourceRoot,
      nodeVersion: '20.19.0',
    });
    expect(discovery.ok).toBe(true);
    if (discovery.ok) expect(discovery.source).toBe('app-resource');
  });
});

describe('R2.0 설치/제거 대상 소유권 검증 — 비모듈 위치·경로 오지정 거부, 무관 파일 보존', () => {
  it('없음·빈 디렉터리·소유 모듈 폴더를 구분하고 관리 파일 목록을 돌려준다', () => {
    const absent = join(tempDir('pk26-target-'), 'mcp-module');
    expect(inspectInstallTarget(absent)).toEqual({ kind: 'absent' });

    const empty = tempDir('pk26-target-empty-');
    expect(inspectInstallTarget(empty)).toEqual({ kind: 'empty' });

    const { dir, manifest } = createModuleDir();
    writeFileSync(join(dir, 'keep.txt'), 'keep\n', 'utf8');
    const owned = inspectInstallTarget(dir);
    expect(owned.kind).toBe('owned');
    if (owned.kind === 'owned') {
      expect(owned.manifest).toEqual(manifest);
      expect(owned.managedFiles).toEqual(['manifest.json', 'local.json', ...manifest.files.map((file) => file.path)]);
      expect(moduleManagedRelativePaths(manifest)).toEqual(owned.managedFiles);
    }
  });

  it('비어 있지 않은 비모듈 폴더 · 깨진 매니페스트 · 파일 경로는 거부한다(쓰기 없음)', () => {
    const nonModule = tempDir('pk26-target-nonmodule-');
    writeFileSync(join(nonModule, 'keep.txt'), 'keep\n', 'utf8');
    const rejectedNonModule = inspectInstallTarget(nonModule);
    expect(rejectedNonModule.kind).toBe('rejected');
    if (rejectedNonModule.kind === 'rejected') {
      expect(rejectedNonModule.error.code).toBe('MCP_TARGET_NOT_OWNED');
      expect(rejectedNonModule.error.details).toMatchObject({ reason: 'manifest-missing' });
    }

    const brokenManifest = createModuleDir();
    writeFileSync(join(brokenManifest.dir, 'manifest.json'), '{not-json', 'utf8');
    const rejectedBroken = inspectInstallTarget(brokenManifest.dir);
    expect(rejectedBroken.kind).toBe('rejected');
    if (rejectedBroken.kind === 'rejected') {
      expect(rejectedBroken.error.code).toBe('MCP_TARGET_NOT_OWNED');
      expect(rejectedBroken.error.details).toMatchObject({ reason: 'manifest-invalid' });
    }

    const fileTarget = join(tempDir('pk26-target-file-'), 'not-a-dir.txt');
    writeFileSync(fileTarget, 'file\n', 'utf8');
    const rejectedFile = inspectInstallTarget(fileTarget);
    expect(rejectedFile.kind).toBe('rejected');
    if (rejectedFile.kind === 'rejected') {
      expect(rejectedFile.error.code).toBe('MCP_TARGET_NOT_DIRECTORY');
    }

    const rootTarget = inspectInstallTarget('/');
    expect(rootTarget.kind).toBe('rejected');
    if (rootTarget.kind === 'rejected') {
      expect(rootTarget.error.code).toBe('MCP_TARGET_PATH_UNSAFE');
      expect(rootTarget.error.details).toMatchObject({ reason: 'filesystem-root' });
    }
  });
});

describe('R2.0 설치 경계 — 관리 경로 하위 심볼릭 링크 · realpath 경계 검증(초설이 delta QA `#issuecomment-8064955800`)', () => {
  function ownedModuleWithHostSymlink(): { target: string; external: string; externalHost: string; externalChild: string } {
    const { dir } = createModuleDir({});
    writeFileSync(join(dir, 'local.json'), JSON.stringify({ frozenSdkDir: '/tmp/unused' }), 'utf8');
    const external = tempDir('pk26-ib-external-');
    mkdirSync(join(external, 'host'), { recursive: true });
    const externalHost = join(external, 'host', 'office-mcp-host.mjs');
    const externalChild = join(external, 'host', 'office-mcp-server-child.mjs');
    writeFileSync(externalHost, 'EXTERNAL-HOST\n', 'utf8');
    writeFileSync(externalChild, 'EXTERNAL-CHILD\n', 'utf8');
    writeFileSync(join(external, 'keep.txt'), 'external-keep\n', 'utf8');
    rmSync(join(dir, 'host'), { recursive: true, force: true });
    symlinkSync(join(external, 'host'), join(dir, 'host'), 'dir');
    return { target: dir, external, externalHost, externalChild };
  }

  it('소유 설치본 내부 host(상위 디렉터리)가 외부를 가리키는 심볼릭 링크면 inspectInstallTarget 이 거부한다', () => {
    const { target } = ownedModuleWithHostSymlink();
    const inspected = inspectInstallTarget(target);
    expect(inspected.kind).toBe('rejected');
    if (inspected.kind === 'rejected') {
      expect(inspected.error.code).toBe('MCP_TARGET_PATH_UNSAFE');
      expect(inspected.error.details).toMatchObject({
        relPath: 'host/office-mcp-host.mjs',
        component: 'host',
        reason: 'symlink-component',
      });
    }
  });

  it('removeManagedFiles 는 하위 심볼릭 링크가 있으면 아무것도 지우지 않고 거부하며 외부 파일을 보존한다', () => {
    const { target, external, externalHost, externalChild } = ownedModuleWithHostSymlink();
    const originalManifest = readFileSync(join(target, 'manifest.json'), 'utf8');
    const manifest = JSON.parse(originalManifest) as McpModuleManifest;

    const result = removeManagedFiles(target, moduleManagedRelativePaths(manifest));
    expect(result.ok).toBe(false);
    expect(result.errorCode).toBe('MCP_TARGET_PATH_UNSAFE');
    expect(result.error).toContain('MCP_TARGET_PATH_UNSAFE');
    expect(result.rollback).toBe('not-needed');
    expect(result.removed).toEqual([]);

    // 링크 너머 외부 파일과 링크 밖 무관 파일, 설치본 자신의 파일이 모두 원문 그대로다.
    expect(readFileSync(externalHost, 'utf8')).toBe('EXTERNAL-HOST\n');
    expect(readFileSync(externalChild, 'utf8')).toBe('EXTERNAL-CHILD\n');
    expect(readFileSync(join(external, 'keep.txt'), 'utf8')).toBe('external-keep\n');
    expect(readFileSync(join(target, 'manifest.json'), 'utf8')).toBe(originalManifest);
    expect(existsSync(join(target, 'local.json'))).toBe(true);
  });

  it('매니페스트가 기록한 leaf(local.json)가 심볼릭 링크여도 거부한다', () => {
    const { dir } = createModuleDir({});
    const external = tempDir('pk26-ib-external-local-');
    const externalLocal = join(external, 'local.json');
    writeFileSync(externalLocal, JSON.stringify({ frozenSdkDir: '/external' }), 'utf8');
    symlinkSync(externalLocal, join(dir, 'local.json'));

    const inspected = inspectInstallTarget(dir);
    expect(inspected.kind).toBe('rejected');
    if (inspected.kind === 'rejected') {
      expect(inspected.error.code).toBe('MCP_TARGET_PATH_UNSAFE');
      expect(inspected.error.details).toMatchObject({ relPath: 'local.json', component: 'local.json', reason: 'symlink-component' });
    }
    const manifest = JSON.parse(readFileSync(join(dir, 'manifest.json'), 'utf8')) as McpModuleManifest;
    const result = removeManagedFiles(dir, moduleManagedRelativePaths(manifest));
    expect(result.ok).toBe(false);
    expect(result.errorCode).toBe('MCP_TARGET_PATH_UNSAFE');
    expect(readFileSync(externalLocal, 'utf8')).toBe(JSON.stringify({ frozenSdkDir: '/external' }));
    expect(existsSync(join(dir, 'host', 'office-mcp-host.mjs'))).toBe(true);
  });

  it('제거 중 실패 + 백업 복원 실패 시 ok:false · rollback failed 를 반환하고 백업 디렉터리를 보존한다', () => {
    const { dir, manifest } = createModuleDir({});
    writeFileSync(join(dir, 'local.json'), JSON.stringify({ frozenSdkDir: '/tmp/unused' }), 'utf8');
    writeFileSync(join(dir, 'keep.txt'), 'keep-me\n', 'utf8');
    const hostDir = join(dir, 'host');
    const hostFiles = [join(hostDir, 'office-mcp-host.mjs'), join(hostDir, 'office-mcp-server-child.mjs')];
    const originalManifest = readFileSync(join(dir, 'manifest.json'), 'utf8');

    // host 디렉터리를 쓰기 불가(0555) + 파일을 읽기 전용(0444)으로 만들어 unlink(제거)와 cpSync(복원)를 모두 실패시킨다.
    chmodSync(hostFiles[0]!, 0o444);
    chmodSync(hostFiles[1]!, 0o444);
    chmodSync(hostDir, 0o555);
    try {
      const result = removeManagedFiles(dir, moduleManagedRelativePaths(manifest));
      expect(result.ok).toBe(false);
      expect(result.rollback).toBe('failed');
      expect(result.backupDir).toBeTruthy();
      const backupDir = result.backupDir!;
      cleanups.push(backupDir);
      expect(existsSync(backupDir)).toBe(true);
      expect(readFileSync(join(backupDir, 'manifest.json'), 'utf8')).toBe(originalManifest);
      expect(readFileSync(join(backupDir, 'host', 'office-mcp-host.mjs'), 'utf8')).toBe(HOST_CONTENT);
      expect(readFileSync(join(backupDir, 'local.json'), 'utf8')).toContain('/tmp/unused');
      // 무관 파일은 여전히 원문 그대로다.
      expect(readFileSync(join(dir, 'keep.txt'), 'utf8')).toBe('keep-me\n');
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
  });

  it('업데이트 rollback 이 실패하면 false 를 반환하고 백업 디렉터리를 삭제하지 않고 보존한다', () => {
    const parent = tempDir('pk26-ib-rb-parent-');
    const target = join(parent, 'mcp-module');
    const backup = join(parent, 'mcp-module.backup-test');
    mkdirSync(target, { recursive: true });
    mkdirSync(backup, { recursive: true });
    writeFileSync(join(target, 'new.txt'), 'new-install\n', 'utf8');
    writeFileSync(join(backup, 'old.txt'), 'old-install\n', 'utf8');

    // 부모 디렉터리를 쓰기 불가로 만들어 새 설치를 `.failed-*` 로 치우는 rename 이 실패하게 한다.
    chmodSync(parent, 0o555);
    try {
      const rolledBack = rollbackCommittedInstall(target, backup, 'owned', []);
      expect(rolledBack).toBe(false);
      expect(existsSync(backup)).toBe(true);
      expect(readFileSync(join(backup, 'old.txt'), 'utf8')).toBe('old-install\n');
      expect(existsSync(join(target, 'new.txt'))).toBe(true);
    } finally {
      chmodSync(parent, 0o755);
    }
  });
});
