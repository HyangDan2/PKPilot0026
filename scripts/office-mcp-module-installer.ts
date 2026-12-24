/**
 * R2.0 P1-1 잔여 교정 — 선택 모듈(Office MCP Module) **독립 설치/배포** 도구.
 *
 *   npm run pack:mcp-module        → dist/mcp-module/hd2lab-office-mcp-module-<version>/ (디렉터리 번들 + manifest.json)
 *   npm run install:mcp-module     → 번들을 OS 표준 사용자 앱 데이터 경로 `<app_data_dir>/mcp-module` 에 설치
 *   npm run verify:mcp-module      → 설치된 선택 모듈 검사(매니페스트·해시·Node·frozen SDK)
 *   npm run uninstall:mcp-module   → 설치 디렉터리 제거
 *
 * 선택 모듈은 Office 설치본에 강제 번들되지 않는다. 이 번들은 소스 checkout·tsx 없이
 * `node <app_data_dir>/mcp-module/host/office-mcp-host.mjs --module-dir <...>` 로 실행된다.
 * private SDK(frozen `MCPilot0001`) 원본은 복사하지 않는다 — 런타임에 `MCPILOT_DIR` 또는
 * 설치 시 `--sdk` 로 기록한 `local.json` 의 `frozenSdkDir` 를 사용한다.
 *
 * 사용법:
 *   tsx scripts/office-mcp-module-installer.ts pack [--out <dir>]
 *   tsx scripts/office-mcp-module-installer.ts install [--bundle <dir>] [--sdk <frozen MCPilot0001 dir>] [--target <module dir>]
 *   tsx scripts/office-mcp-module-installer.ts verify [--target <module dir>]
 *   tsx scripts/office-mcp-module-installer.ts uninstall [--target <module dir>]
 */

import { execFileSync } from 'node:child_process';
import { copyFileSync, cpSync, existsSync, mkdirSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { build } from 'esbuild';

import {
  checkFrozenSdk,
  computeBundleDigest,
  defaultModuleSearchCandidates,
  inspectModuleDir,
  MCP_MODULE_LOCAL_CONFIG_FILE,
  MCP_MODULE_MANIFEST_FILE,
  readModuleLocalConfig,
  readModuleManifest,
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

interface ParsedCli {
  readonly command: string;
  readonly flags: ReadonlyMap<string, string | true>;
}

function parseCli(argv: readonly string[]): ParsedCli {
  const command = argv[0] ?? 'help';
  const flags = new Map<string, string | true>();
  for (let index = 1; index < argv.length; index += 1) {
    const arg = argv[index]!;
    if (!arg.startsWith('--')) continue;
    const equals = arg.indexOf('=');
    if (equals >= 0) {
      flags.set(arg.slice(2, equals), arg.slice(equals + 1));
      continue;
    }
    const next = argv[index + 1];
    if (next !== undefined && !next.startsWith('--')) {
      flags.set(arg.slice(2), next);
      index += 1;
    } else {
      flags.set(arg.slice(2), true);
    }
  }
  return { command, flags };
}

function flagString(cli: ParsedCli, name: string): string | null {
  const value = cli.flags.get(name);
  return typeof value === 'string' && value !== '' ? value : null;
}

function die(message: string, code = 1): never {
  process.stderr.write(`[mcp-module] ${message}\n`);
  process.exit(code);
}

function tryGitCommit(): string {
  try {
    return execFileSync('git', ['rev-parse', 'HEAD'], { cwd: repoRoot, encoding: 'utf8' }).trim();
  } catch {
    return 'unknown';
  }
}

function bundleDirFor(outRoot: string): string {
  return join(outRoot, `hd2lab-office-mcp-module-${OFFICE_MCP_MODULE_VERSION}`);
}

function defaultTargetDir(): string {
  const candidates = defaultModuleSearchCandidates({ resourceDir: null });
  const userInstall = candidates.find((candidate) => candidate.source === 'user-install');
  if (userInstall === undefined) {
    die('표준 사용자 앱 데이터 경로를 결정할 수 없습니다(HOME/APPDATA/XDG_DATA_HOME 미설정) — --target 을 지정하세요.');
  }
  return userInstall.dir;
}

function targetDirFrom(cli: ParsedCli): string {
  const explicit = flagString(cli, 'target');
  return explicit === null ? defaultTargetDir() : resolve(explicit);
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

  // 번들에는 호스트·자식 MCP 서버(Office 엔진 + A office-mcp-module)만 들어간다.
  // frozen MCPilot0001 SDK(private) 원본은 복사하지 않는다.
  const files: McpModuleManifestFile[] = [HOST_ENTRY_REL, CHILD_ENTRY_REL]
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
  writeFileSync(join(bundleDir, MCP_MODULE_MANIFEST_FILE), `${JSON.stringify(manifest, null, 2)}\n`, 'utf8');

  // 번들 자체의 무결성 재확인.
  const integrity = verifyModuleIntegrity(bundleDir, manifest);
  if (integrity !== null) die(`${integrity.code}: ${integrity.message}`);

  process.stdout.write(
    [
      'PACKED hd2lab-office-mcp-module',
      `  bundleDir: ${bundleDir}`,
      `  manifest: ${join(bundleDir, MCP_MODULE_MANIFEST_FILE)}`,
      `  module: ${manifest.module.id}@${manifest.module.version} · tools ${manifest.module.toolCount} · digest ${manifest.module.toolListDigest}`,
      `  entryPoint: ${manifest.entryPoint} · childEntryPoint: ${manifest.childEntryPoint}`,
      `  bundleSha256: ${manifest.bundleSha256}`,
      `  runtime.node: ${manifest.runtime.node} · frozenSdk: ${manifest.frozenSdk.name}@${manifest.frozenSdk.version} (${manifest.frozenSdk.compatibleRange})`,
      ...manifest.files.map((file) => `  file: ${file.path} · ${file.bytes} B · sha256:${file.sha256}`),
    ].join('\n') + '\n',
  );
}

/* ------------------------------------------------------------------------- */
/* install                                                                    */
/* ------------------------------------------------------------------------- */

function runInstall(cli: ParsedCli): void {
  const bundleFlag = flagString(cli, 'bundle');
  const bundleDir =
    bundleFlag === null ? bundleDirFor(join(repoRoot, 'dist', 'mcp-module')) : resolve(bundleFlag);
  if (!existsSync(join(bundleDir, MCP_MODULE_MANIFEST_FILE))) {
    die(`번들 매니페스트가 없습니다: ${join(bundleDir, MCP_MODULE_MANIFEST_FILE)} — 먼저 'npm run pack:mcp-module' 을 실행하세요.`);
  }
  const manifestResult = readModuleManifest(bundleDir);
  if (!manifestResult.ok) die(`${manifestResult.error.code}: ${manifestResult.error.message}`);
  const manifest = manifestResult.manifest;
  const integrity = verifyModuleIntegrity(bundleDir, manifest);
  if (integrity !== null) die(`${integrity.code}: ${integrity.message}`);

  const targetDir = targetDirFrom(cli);

  const sdkFlag = flagString(cli, 'sdk');
  const envSdk = process.env['MCPILOT_DIR'];
  const sdkDir = sdkFlag !== null ? resolve(sdkFlag) : envSdk !== undefined && envSdk !== '' ? resolve(envSdk) : '';
  if (sdkDir !== '') {
    const sdkError = checkFrozenSdk(sdkDir, manifest);
    if (sdkError !== null) die(`${sdkError.code}: ${sdkError.message}`);
  }

  // 스테이징에 전부 쓴 뒤 대상 디렉터리를 교체한다(부분 설치 방지).
  const staging = `${targetDir}.staging-${process.pid}`;
  rmSync(staging, { recursive: true, force: true });
  mkdirSync(join(staging, 'host'), { recursive: true });
  for (const file of manifest.files) {
    const destination = join(staging, file.path);
    mkdirSync(dirname(destination), { recursive: true });
    cpSync(join(bundleDir, file.path), destination);
  }
  copyFileSync(join(bundleDir, MCP_MODULE_MANIFEST_FILE), join(staging, MCP_MODULE_MANIFEST_FILE));

  const previousLocal = readModuleLocalConfig(targetDir);
  const frozenSdkDir = sdkDir !== '' ? sdkDir : previousLocal.frozenSdkDir;
  writeFileSync(
    join(staging, MCP_MODULE_LOCAL_CONFIG_FILE),
    `${JSON.stringify(
      {
        ...(frozenSdkDir === undefined ? {} : { frozenSdkDir }),
        installedAt: new Date().toISOString(),
        installedFrom: `${manifest.artifact}@${manifest.version}`,
      },
      null,
      2,
    )}\n`,
    'utf8',
  );

  mkdirSync(dirname(targetDir), { recursive: true });
  rmSync(targetDir, { recursive: true, force: true });
  renameSync(staging, targetDir);

  const inspection = inspectModuleDir(targetDir, { env: process.env });
  if (inspection.ok) {
    process.stdout.write(
      [
        'INSTALLED hd2lab-office-mcp-module',
        `  target: ${inspection.info.moduleDir}`,
        `  module: ${inspection.info.manifest.module.id}@${inspection.info.manifest.module.version} · tools ${inspection.info.manifest.module.toolCount}`,
        `  entryPoint: ${inspection.info.entryPoint}`,
        `  bundleSha256: ${inspection.info.manifest.bundleSha256}`,
        `  frozenSdkDir: ${inspection.info.frozenSdkDir}`,
        `  runtime.node: ${inspection.info.manifest.runtime.node} · frozenSdk: ${inspection.info.manifest.frozenSdk.name} (${inspection.info.manifest.frozenSdk.compatibleRange})`,
      ].join('\n') + '\n',
    );
    return;
  }

  process.stdout.write(
    [
      'INSTALLED hd2lab-office-mcp-module (검사 경고)',
      `  target: ${resolve(targetDir)}`,
      `  install-boundary: ${inspection.error.code}: ${inspection.error.message}`,
      `  details: ${JSON.stringify(inspection.error.details ?? {})}`,
      inspection.error.code === 'MCP_SDK_MISSING'
        ? '  → frozen SDK 경로를 기록하려면: npm run install:mcp-module -- --sdk <frozen MCPilot0001 경로> (또는 MCPILOT_DIR 환경 변수)'
        : '  → 설치를 다시 확인하세요: npm run verify:mcp-module',
    ].join('\n') + '\n',
  );
  if (inspection.error.code !== 'MCP_SDK_MISSING') process.exit(1);
}

/* ------------------------------------------------------------------------- */
/* verify · uninstall                                                         */
/* ------------------------------------------------------------------------- */

function runVerify(cli: ParsedCli): void {
  const targetDir = targetDirFrom(cli);
  const inspection = inspectModuleDir(targetDir, { env: process.env });
  if (!inspection.ok) {
    process.stderr.write(
      `VERIFY FAILED\n  target: ${resolve(targetDir)}\n  ${inspection.error.code}: ${inspection.error.message}\n  details: ${JSON.stringify(inspection.error.details ?? {})}\n`,
    );
    process.exit(1);
  }
  process.stdout.write(
    [
      'VERIFY OK hd2lab-office-mcp-module',
      `  target: ${inspection.info.moduleDir}`,
      `  module: ${inspection.info.manifest.module.id}@${inspection.info.manifest.module.version} · tools ${inspection.info.manifest.module.toolCount} · digest ${inspection.info.manifest.module.toolListDigest}`,
      `  entryPoint: ${inspection.info.entryPoint}`,
      `  childEntryPoint: ${inspection.info.childEntryPoint}`,
      `  bundleSha256: ${inspection.info.manifest.bundleSha256}`,
      `  runtime.node: ${inspection.info.manifest.runtime.node} · frozenSdk: ${inspection.info.manifest.frozenSdk.name}@${inspection.info.manifest.frozenSdk.version} (${inspection.info.manifest.frozenSdk.compatibleRange})`,
      `  frozenSdkDir: ${inspection.info.frozenSdkDir}`,
    ].join('\n') + '\n',
  );
}

function runUninstall(cli: ParsedCli): void {
  const targetDir = targetDirFrom(cli);
  if (!existsSync(targetDir)) {
    process.stdout.write(`NOT INSTALLED — ${resolve(targetDir)}\n`);
    return;
  }
  rmSync(targetDir, { recursive: true, force: true });
  process.stdout.write(`UNINSTALLED hd2lab-office-mcp-module — ${resolve(targetDir)}\n`);
}

function printHelp(): void {
  process.stdout.write(
    [
      '사용법: tsx scripts/office-mcp-module-installer.ts <command> [flags]',
      '  pack      [--out <dir>]                                   독립 설치 번들 생성 (기본 dist/mcp-module)',
      '  install   [--bundle <dir>] [--sdk <MCPilot0001 dir>] [--target <dir>]  표준 경로 <app_data_dir>/mcp-module 에 설치',
      '  verify    [--target <dir>]                               설치 검사(매니페스트·해시·Node·frozen SDK)',
      '  uninstall [--target <dir>]                               설치 디렉터리 제거',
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
      runInstall(cli);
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
