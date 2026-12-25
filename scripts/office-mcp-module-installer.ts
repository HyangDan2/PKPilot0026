/**
 * R2.0 P1-1 잔여 교정 — 선택 모듈(Office MCP Module) **개발자용** 번들·아카이브 조립 도구.
 *
 *   npm run pack:mcp-module        → dist/mcp-module/hd2lab-office-mcp-module-<version>/ (디렉터리 번들 + manifest.json)
 *                                    + dist/mcp-module/hd2lab-office-mcp-module-<version>.tar.gz (+ .sha256)
 *   npm run install:mcp-module     → 번들을 OS 표준 사용자 앱 데이터 경로 `<app_data_dir>/mcp-module` 에 설치(개발 편의)
 *   npm run verify:mcp-module      → 설치된 선택 모듈 검사(매니페스트·해시·Node·frozen SDK)
 *   npm run uninstall:mcp-module   → 설치 디렉터리 제거
 *
 * **최종 사용자**는 이 스크립트가 아니라 배포 아카이브(`hd2lab-office-mcp-module-<version>.tar.gz`)를 압축 해제한 뒤
 * 아카이브 안의 standalone CLI 를 `node` 로 실행한다(repo checkout·tsx·npm 불필요):
 *   node hd2lab-office-mcp-module-<version>/cli/office-mcp-module.mjs install --sdk <frozen MCPilot0001 경로>
 *   node hd2lab-office-mcp-module-<version>/cli/office-mcp-module.mjs verify
 *   node hd2lab-office-mcp-module-<version>/cli/office-mcp-module.mjs uninstall
 *
 * `pack` 은 `scripts/office-mcp-module-cli.ts`(install/verify/uninstall 로직)를 esbuild 로
 * `cli/office-mcp-module.mjs` 로 번들해 번들·아카이브에 포함한다. private SDK(frozen `MCPilot0001`) 원본은
 * 복사·번들하지 않는다 — 런타임에 `MCPILOT_DIR` 또는 설치 시 `--sdk` 로 기록한 `local.json` 의 `frozenSdkDir` 를 사용한다.
 *
 * 사용법(개발):
 *   tsx scripts/office-mcp-module-installer.ts pack [--out <dir>]
 *   tsx scripts/office-mcp-module-installer.ts install [--bundle <dir>] [--sdk <frozen MCPilot0001 dir>] [--target <module dir>]
 *   tsx scripts/office-mcp-module-installer.ts verify [--target <module dir>]
 *   tsx scripts/office-mcp-module-installer.ts uninstall [--target <module dir>]
 */

import { execFileSync } from 'node:child_process';
import { existsSync, mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { build } from 'esbuild';

import {
  computeBundleDigest,
  MCP_MODULE_MANIFEST_FILE,
  sha256HexOfBytes,
  verifyModuleIntegrity,
  type McpModuleManifest,
  type McpModuleManifestFile,
} from '../apps/desktop/host/install-boundary';
import {
  OFFICE_MCP_MODULE_ID,
  OFFICE_MCP_MODULE_NAME,
  OFFICE_MCP_MODULE_VERSION,
  OFFICE_MCP_TOOL_MANIFEST_VERSION,
  officeToolListJson,
} from '../packages/office-mcp-module/src/registry';
import { createTarGz, type ArchiveEntry } from './office-mcp-module-archive';
import {
  die,
  flagString,
  parseCli,
  runInstall,
  runUninstall,
  runVerify,
  type ParsedCli,
} from './office-mcp-module-cli';

const repoRoot = resolve(dirname(fileURLToPath(import.meta.url)), '..');

/** 이 선택 모듈이 호환되는 frozen 플랫폼 pin — SDK 원본은 복사하지 않고 범위·엔트리만 기록한다. */
export const FROZEN_SDK_COMPATIBILITY = {
  name: 'mcpilot0001',
  version: '0.1.0-alpha',
  compatibleRange: '>=0.1.0-alpha <0.2.0',
  mcpSdkVersion: '1.32.2',
  requiredEntries: [
    'packages/core/dist/index.js',
    'packages/core/package.json',
    'packages/transports/dist/index.js',
    'node_modules/@modelcontextprotocol/sdk/dist/esm/client/index.js',
    'node_modules/@modelcontextprotocol/sdk/dist/esm/client/stdio.js',
    'node_modules/@modelcontextprotocol/sdk/dist/esm/client/streamableHttp.js',
  ],
} as const;

/** 필수 Node 런타임 버전(루트 package.json engines 와 같은 하한). */
export const NODE_RUNTIME_RANGE = '>=20.19.0';

const HOST_ENTRY_REL = 'host/office-mcp-host.mjs';
const CHILD_ENTRY_REL = 'host/office-mcp-server-child.mjs';
/** 독립 실행 CLI — esbuild 번들(install/verify/uninstall). */
const CLI_ENTRY_REL = 'cli/office-mcp-module.mjs';

function tryGitCommit(): string {
  try {
    return execFileSync('git', ['rev-parse', 'HEAD'], { cwd: repoRoot, encoding: 'utf8' }).trim();
  } catch {
    return 'unknown';
  }
}

function bundleName(): string {
  return `hd2lab-office-mcp-module-${OFFICE_MCP_MODULE_VERSION}`;
}

function bundleDirFor(outRoot: string): string {
  return join(outRoot, bundleName());
}

/* ------------------------------------------------------------------------- */
/* pack                                                                       */
/* ------------------------------------------------------------------------- */

async function runPack(cli: ParsedCli): Promise<void> {
  const outFlag = flagString(cli, 'out');
  const outRoot = outFlag === null ? join(repoRoot, 'dist', 'mcp-module') : resolve(outFlag);
  const bundleDir = bundleDirFor(outRoot);

  rmSync(bundleDir, { recursive: true, force: true });
  mkdirSync(join(bundleDir, 'host'), { recursive: true });

  const esbuildOptions = {
    bundle: true,
    format: 'esm' as const,
    platform: 'node' as const,
    target: 'node20',
    logLevel: 'warning' as const,
    legalComments: 'none' as const,
    sourcemap: false,
  };
  await build({
    ...esbuildOptions,
    entryPoints: [join(repoRoot, 'apps/desktop/host/office-mcp-host.ts')],
    outfile: join(bundleDir, HOST_ENTRY_REL),
  });
  await build({
    ...esbuildOptions,
    entryPoints: [join(repoRoot, 'apps/desktop/host/office-mcp-server-child.ts')],
    outfile: join(bundleDir, CHILD_ENTRY_REL),
  });
  // 독립 실행 CLI — node: 내장 모듈 + install-boundary 만 포함한다(esbuild/pack 로직 제외).
  await build({
    ...esbuildOptions,
    entryPoints: [join(repoRoot, 'scripts/office-mcp-module-cli.ts')],
    outfile: join(bundleDir, CLI_ENTRY_REL),
  });

  // 번들에는 호스트·자식 MCP 서버(Office 엔진 + A office-mcp-module)와 독립 실행 CLI 만 들어간다.
  // frozen MCPilot0001 SDK(private) 원본은 복사하지 않는다.
  const files: McpModuleManifestFile[] = [HOST_ENTRY_REL, CHILD_ENTRY_REL, CLI_ENTRY_REL]
    .map((relativePath) => {
      const bytes = readFileSync(join(bundleDir, relativePath));
      return { path: relativePath, sha256: sha256HexOfBytes(bytes), bytes: bytes.length };
    })
    .sort((a, b) => (a.path < b.path ? -1 : a.path > b.path ? 1 : 0));

  const toolList = officeToolListJson();
  const manifest: McpModuleManifest = {
    schemaVersion: 1,
    artifact: 'hd2lab-office-mcp-module',
    version: OFFICE_MCP_MODULE_VERSION,
    module: {
      id: OFFICE_MCP_MODULE_ID,
      name: OFFICE_MCP_MODULE_NAME,
      version: OFFICE_MCP_MODULE_VERSION,
      toolManifestVersion: OFFICE_MCP_TOOL_MANIFEST_VERSION,
      toolCount: toolList.tools.length,
      toolListDigest: toolList.digest,
    },
    entryPoint: HOST_ENTRY_REL,
    childEntryPoint: CHILD_ENTRY_REL,
    files,
    bundleSha256: computeBundleDigest(files),
    runtime: { node: NODE_RUNTIME_RANGE },
    frozenSdk: {
      name: FROZEN_SDK_COMPATIBILITY.name,
      version: FROZEN_SDK_COMPATIBILITY.version,
      compatibleRange: FROZEN_SDK_COMPATIBILITY.compatibleRange,
      requiredEntries: [...FROZEN_SDK_COMPATIBILITY.requiredEntries],
      mcpSdkVersion: FROZEN_SDK_COMPATIBILITY.mcpSdkVersion,
    },
    builtAt: new Date().toISOString(),
    sourceCommit: tryGitCommit(),
  };
  const manifestJson = `${JSON.stringify(manifest, null, 2)}\n`;
  writeFileSync(join(bundleDir, MCP_MODULE_MANIFEST_FILE), manifestJson, 'utf8');

  // 번들 자체의 무결성 재확인.
  const integrity = verifyModuleIntegrity(bundleDir, manifest);
  if (integrity !== null) die(`${integrity.code}: ${integrity.message}`);

  // 독립 배포 아카이브(tar.gz) + sha256 체크섬 — 압축 해제 후 node 단독 CLI 실행 기준.
  const archiveName = `${bundleName()}.tar.gz`;
  const archivePath = join(outRoot, archiveName);
  const archivePrefix = bundleName();
  const archiveEntries: ArchiveEntry[] = [
    { path: `${archivePrefix}/${MCP_MODULE_MANIFEST_FILE}`, content: Buffer.from(manifestJson, 'utf8') },
    ...manifest.files.map((file) => ({
      path: `${archivePrefix}/${file.path}`,
      content: readFileSync(join(bundleDir, file.path)),
    })),
  ].sort((a, b) => (a.path < b.path ? -1 : a.path > b.path ? 1 : 0));
  const mtimeSeconds = Math.floor(Date.parse(manifest.builtAt) / 1000);
  const archiveBytes = createTarGz(archiveEntries, { mtimeSeconds });
  writeFileSync(archivePath, archiveBytes);
  const archiveSha256 = sha256HexOfBytes(archiveBytes);
  writeFileSync(`${archivePath}.sha256`, `${archiveSha256}  ${archiveName}\n`, 'utf8');
  // 매니페스트 사본(아카이브 밖에서도 바로 확인).
  writeFileSync(join(outRoot, MCP_MODULE_MANIFEST_FILE), manifestJson, 'utf8');

  process.stdout.write(
    [
      'PACKED hd2lab-office-mcp-module',
      `  bundleDir: ${bundleDir}`,
      `  manifest: ${join(bundleDir, MCP_MODULE_MANIFEST_FILE)}`,
      `  archive: ${archivePath}`,
      `  archiveSha256: ${archiveSha256}`,
      `  checksumFile: ${archivePath}.sha256`,
      `  module: ${manifest.module.id}@${manifest.module.version} · tools ${manifest.module.toolCount} · digest ${manifest.module.toolListDigest}`,
      `  entryPoint: ${manifest.entryPoint} · childEntryPoint: ${manifest.childEntryPoint} · cli: ${CLI_ENTRY_REL}`,
      `  bundleSha256: ${manifest.bundleSha256}`,
      `  runtime.node: ${manifest.runtime.node} · frozenSdk: ${manifest.frozenSdk.name}@${manifest.frozenSdk.version} (${manifest.frozenSdk.compatibleRange})`,
      ...manifest.files.map((file) => `  file: ${file.path} · ${file.bytes} B · sha256:${file.sha256}`),
    ].join('\n') + '\n',
  );
}

/* ------------------------------------------------------------------------- */
/* install · verify · uninstall (개발 편의 — 로직은 office-mcp-module-cli 공유)  */
/* ------------------------------------------------------------------------- */

function devDefaultBundleDir(): string {
  return bundleDirFor(join(repoRoot, 'dist', 'mcp-module'));
}

function printHelp(): void {
  process.stdout.write(
    [
      '사용법: tsx scripts/office-mcp-module-installer.ts <command> [flags]',
      '  pack      [--out <dir>]                                   독립 배포 번들 + tar.gz 아카이브 생성 (기본 dist/mcp-module)',
      '  install   [--bundle <dir>] [--sdk <MCPilot0001 dir>] [--target <dir>]  표준 경로 <app_data_dir>/mcp-module 에 설치',
      '  verify    [--target <dir>]                               설치 검사(매니페스트·해시·Node·frozen SDK)',
      '  uninstall [--target <dir>]                               설치 디렉터리 제거',
      '',
      '최종 사용자는 배포 아카이브를 압축 해제한 뒤 `node cli/office-mcp-module.mjs install|verify|uninstall` 을 사용합니다.',
    ].join('\n') + '\n',
  );
}

async function main(): Promise<void> {
  const cli = parseCli(process.argv.slice(2));
  switch (cli.command) {
    case 'pack':
      await runPack(cli);
      break;
    case 'install':
      if (flagString(cli, 'bundle') === null && !existsSync(join(devDefaultBundleDir(), MCP_MODULE_MANIFEST_FILE))) {
        die(
          `번들 매니페스트가 없습니다: ${join(devDefaultBundleDir(), MCP_MODULE_MANIFEST_FILE)} — 먼저 'npm run pack:mcp-module' 을 실행하거나 --bundle <dir> 을 지정하세요.`,
        );
      }
      runInstall(cli, { defaultBundleDir: devDefaultBundleDir() });
      break;
    case 'verify':
      runVerify(cli);
      break;
    case 'uninstall':
      runUninstall(cli);
      break;
    default:
      printHelp();
      if (cli.command !== 'help' && cli.command !== '--help' && cli.command !== '-h') process.exit(2);
  }
}

main().catch((error: unknown) => {
  die(error instanceof Error ? error.stack ?? error.message : String(error));
});
