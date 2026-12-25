/**
 * R2.0 P1-1 잔여 교정 — 선택 모듈(Office MCP Module) **독립 실행 CLI** 의 원본.
 *
 * 이 파일은 `install`/`verify`/`uninstall` 만 담는다(esbuild·pack 의존 없음 → node: 내장 모듈과
 * `apps/desktop/host/install-boundary.ts` 만 import). `npm run pack:mcp-module` 이 이 파일을
 * esbuild 로 `cli/office-mcp-module.mjs` 로 번들해 배포 번들·아카이브에 넣는다.
 *
 * 배포 아카이브를 압축 해제한 뒤 **Node.js(>=20.19.0) 만으로**(repo checkout·tsx·npm 없이):
 *   node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs install --sdk <frozen MCPilot0001 경로>
 *   node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs verify
 *   node hd2lab-office-mcp-module-2.0.0/cli/office-mcp-module.mjs uninstall
 *
 * `--bundle` 를 주지 않으면 CLI 옆(`../manifest.json`)의 모듈 번들을 사용한다.
 * private SDK(frozen `MCPilot0001`) 원본은 복사하지 않는다 — 런타임에 `MCPILOT_DIR` 또는
 * 설치 시 `--sdk` 로 기록한 `<module dir>/local.json` 의 `frozenSdkDir` 를 사용한다.
 */

import { copyFileSync, cpSync, existsSync, mkdirSync, realpathSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  checkFrozenSdk,
  defaultModuleSearchCandidates,
  inspectModuleDir,
  MCP_MODULE_LOCAL_CONFIG_FILE,
  MCP_MODULE_MANIFEST_FILE,
  readModuleLocalConfig,
  readModuleManifest,
  verifyModuleIntegrity,
} from '../apps/desktop/host/install-boundary';

export interface ParsedCli {
  readonly command: string;
  readonly flags: ReadonlyMap<string, string | true>;
}

export function parseCli(argv: readonly string[]): ParsedCli {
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

export function flagString(cli: ParsedCli, name: string): string | null {
  const value = cli.flags.get(name);
  return typeof value === 'string' && value !== '' ? value : null;
}

export function die(message: string, code = 1): never {
  process.stderr.write(`[mcp-module] ${message}\n`);
  process.exit(code);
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

/**
 * CLI 파일 옆의 번들 디렉터리 — 압축 해제한 `<module>/cli/office-mcp-module.mjs` 이면 `<module>`.
 * manifest.json 이 없으면 null(아카이브 밖에서 실행한 경우).
 */
export function siblingBundleDir(cliModuleUrl: string = import.meta.url): string | null {
  const parent = resolve(dirname(fileURLToPath(cliModuleUrl)), '..');
  return existsSync(join(parent, MCP_MODULE_MANIFEST_FILE)) ? parent : null;
}

/* ------------------------------------------------------------------------- */
/* install                                                                    */
/* ------------------------------------------------------------------------- */

export interface InstallCommandOptions {
  /** `--bundle` 를 주지 않았을 때 쓸 번들 디렉터리. */
  readonly defaultBundleDir: string | null;
}

export function runInstall(cli: ParsedCli, options: InstallCommandOptions): void {
  const bundleFlag = flagString(cli, 'bundle');
  const bundleDir = bundleFlag !== null ? resolve(bundleFlag) : options.defaultBundleDir;
  if (bundleDir === null) {
    die(
      '번들 매니페스트를 찾지 못했습니다 — 압축 해제한 모듈 디렉터리의 cli/office-mcp-module.mjs 를 실행하거나 --bundle <전개된 번들 디렉터리> 를 지정하세요.',
    );
  }
  if (!existsSync(join(bundleDir, MCP_MODULE_MANIFEST_FILE))) {
    die(
      `번들 매니페스트가 없습니다: ${join(bundleDir, MCP_MODULE_MANIFEST_FILE)} — 압축 해제한 모듈 디렉터리에서 실행하거나 --bundle <dir> 을 지정하세요.`,
    );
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
        ? '  → frozen SDK 경로를 기록하려면 --sdk <frozen MCPilot0001 경로> 로 다시 설치하세요(또는 MCPILOT_DIR 환경 변수).'
        : '  → 설치를 다시 확인하세요: verify',
    ].join('\n') + '\n',
  );
  if (inspection.error.code !== 'MCP_SDK_MISSING') process.exit(1);
}

/* ------------------------------------------------------------------------- */
/* verify · uninstall                                                         */
/* ------------------------------------------------------------------------- */

export function runVerify(cli: ParsedCli): void {
  const targetDir = targetDirFrom(cli);
  if (!existsSync(join(targetDir, MCP_MODULE_MANIFEST_FILE))) {
    process.stderr.write(
      [
        'VERIFY FAILED',
        `  target: ${resolve(targetDir)}`,
        `  MCP_MODULE_NOT_INSTALLED: 선택 모듈(Office MCP Module)이 설치되어 있지 않습니다 — ${resolve(targetDir)} 에 manifest.json 이 없습니다.`,
        `  details: ${JSON.stringify({ moduleDir: resolve(targetDir), reason: 'manifest-missing' })}`,
        '',
      ].join('\n'),
    );
    process.exit(1);
  }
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

export function runUninstall(cli: ParsedCli): void {
  const targetDir = targetDirFrom(cli);
  if (!existsSync(targetDir)) {
    process.stdout.write(`NOT INSTALLED — ${resolve(targetDir)}\n`);
    return;
  }
  rmSync(targetDir, { recursive: true, force: true });
  process.stdout.write(`UNINSTALLED hd2lab-office-mcp-module — ${resolve(targetDir)}\n`);
}

/* ------------------------------------------------------------------------- */
/* help · main                                                                */
/* ------------------------------------------------------------------------- */

export const STANDALONE_HELP_LINES: readonly string[] = [
  '사용법: node cli/office-mcp-module.mjs <command> [flags]',
  '  install   [--sdk <MCPilot0001 dir>] [--target <dir>] [--bundle <dir>]  표준 경로 <app_data_dir>/mcp-module 에 설치',
  '  verify    [--target <dir>]                                              설치 검사(매니페스트·해시·Node·frozen SDK)',
  '  uninstall [--target <dir>]                                              설치 디렉터리 제거',
  '  help                                                                    이 도움말',
];

function printHelp(): void {
  process.stdout.write(`${STANDALONE_HELP_LINES.join('\n')}\n`);
}

async function main(argv: readonly string[]): Promise<void> {
  const cli = parseCli(argv);
  switch (cli.command) {
    case 'install':
      runInstall(cli, { defaultBundleDir: siblingBundleDir() });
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

function isDirectExecution(): boolean {
  const entry = process.argv[1];
  if (typeof entry !== 'string' || entry === '') return false;
  try {
    return realpathSync(fileURLToPath(import.meta.url)) === realpathSync(entry);
  } catch {
    return resolve(fileURLToPath(import.meta.url)) === resolve(entry);
  }
}

if (isDirectExecution()) {
  main(process.argv.slice(2)).catch((error: unknown) => {
    die(error instanceof Error ? error.stack ?? error.message : String(error));
  });
}
