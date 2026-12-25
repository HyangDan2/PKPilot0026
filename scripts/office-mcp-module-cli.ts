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
 *
 * **설치/제거 대상 데이터 보존**(초설이 delta QA `#issuecomment-8057421726` 후속):
 *   - 대상 경로에 대한 `rmSync(targetDir, {recursive:true, force:true})` 는 하지 않는다.
 *   - 대상이 없거나 빈 디렉터리일 때만 새 설치를 허용하고, 비어 있지 않은 디렉터리는
 *     매니페스트로 이 모듈 소유가 확인될 때만 업데이트·제거한다. 그 밖의 위치(비모듈 폴더·파일·심볼릭·
 *     루트·홈)는 안전한 오류 코드로 거부하고 원본 파일을 건드리지 않는다.
 *   - 소유가 확인된 모듈 폴더 안의 무관(unrelated) 파일은 업데이트·제거 시에도 보존한다.
 *     업데이트는 스테이징 후 백업 스왑으로 진행하고, 실패하면 백업으로 정확히 되돌린다.
 */

import {
  copyFileSync,
  cpSync,
  existsSync,
  lstatSync,
  mkdirSync,
  readdirSync,
  readlinkSync,
  realpathSync,
  renameSync,
  rmdirSync,
  rmSync,
  symlinkSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs';
import { dirname, join, relative, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  checkFrozenSdk,
  defaultModuleSearchCandidates,
  inspectInstallTarget,
  inspectModuleDir,
  isPathWithinRealRoot,
  MCP_MODULE_LOCAL_CONFIG_FILE,
  MCP_MODULE_MANIFEST_FILE,
  readModuleLocalConfig,
  readModuleManifest,
  resolveTargetBoundary,
  validateManagedPathsBoundary,
  verifyModuleIntegrity,
  type InstallTargetError,
  type InstallTargetInspection,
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

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

/** 설치/제거 대상 거부 — 구조화 코드 + 한국어 메시지 + details 를 stderr 로 내고 종료 코드 1. */
function refuseTarget(error: InstallTargetError): never {
  die(`${error.code}: ${error.message} details=${JSON.stringify(error.details ?? {})}`);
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
/* 소유 모듈 폴더의 무관 파일 보존 · 스테이징 스왑 · managed 파일 제거            */
/* ------------------------------------------------------------------------- */

interface UnrelatedEntry {
  readonly relPath: string;
  readonly absPath: string;
  readonly kind: 'file' | 'symlink';
}

function toPosixRelative(rootDir: string, fullPath: string): string {
  return relative(rootDir, fullPath).split(sep).join('/');
}

/**
 * 작업용 임시 경로(staging · backup · failed · uninstall-backup)를 **새 경로**로 고른다.
 * 이미 존재하는 경로(특히 심볼릭 링크·이전 백업)는 재사용하거나 지우지 않고 다음 후보로 넘어간다.
 */
function nextScratchPath(targetDir: string, kind: string): string {
  for (let attempt = 0; attempt < 100; attempt += 1) {
    const candidate = `${targetDir}.${kind}-${process.pid}${attempt === 0 ? '' : `-${attempt}`}`;
    try {
      lstatSync(candidate);
    } catch (error) {
      if ((error as NodeJS.ErrnoException).code === 'ENOENT') return candidate;
      throw error;
    }
  }
  throw new Error(`작업 경로를 준비하지 못했습니다(${targetDir}.${kind})`);
}

function boundaryResult(error: InstallTargetError): RemoveManagedResult {
  return {
    ok: false,
    removed: [],
    preserved: [],
    error: `${error.code}: ${error.message}`,
    errorCode: error.code,
    ...(error.details === undefined ? {} : { details: error.details }),
    rollback: 'not-needed',
  };
}

/** 대상 폴더에서 이 모듈이 소유(매니페스트 기록)하지 않은 파일만 모은다(디렉터리는 재귀). */
function collectUnrelatedEntries(rootDir: string, managedFiles: ReadonlySet<string>): UnrelatedEntry[] {
  const result: UnrelatedEntry[] = [];
  const walk = (dir: string): void => {
    for (const entry of readdirSync(dir, { withFileTypes: true })) {
      const abs = join(dir, entry.name);
      const rel = toPosixRelative(rootDir, abs);
      if (entry.isSymbolicLink()) {
        result.push({ relPath: rel, absPath: abs, kind: 'symlink' });
        continue;
      }
      if (entry.isDirectory()) {
        walk(abs);
        continue;
      }
      if (entry.isFile() && !managedFiles.has(rel)) {
        result.push({ relPath: rel, absPath: abs, kind: 'file' });
      }
    }
  };
  walk(rootDir);
  return result;
}

function copyUnrelatedEntry(entry: UnrelatedEntry, stagingDir: string): void {
  const destination = join(stagingDir, ...entry.relPath.split('/'));
  mkdirSync(dirname(destination), { recursive: true });
  if (entry.kind === 'symlink') {
    symlinkSync(readlinkSync(entry.absPath), destination);
  } else {
    copyFileSync(entry.absPath, destination);
  }
}

/**
 * 빈 디렉터리만 위쪽으로 정리한다(비어 있지 않으면 그대로 둔다). 대상 루트도 비었을 때만 지운다.
 * 심볼릭 링크는 절대 따라가거나 지우지 않으며(lstat/isSymbolicLink 로 중단), realpath 가 모듈 경계
 * 밖인 디렉터리는 정리하지 않는다.
 */
function pruneEmptyDirectories(rootDir: string, includeRoot: boolean, realRootDir: string): void {
  const prune = (dir: string): void => {
    let entries: { readonly name: string; readonly isDirectory: boolean; readonly isSymbolicLink: boolean }[];
    try {
      const stat = lstatSync(dir);
      if (stat.isSymbolicLink() || !stat.isDirectory()) return;
      entries = readdirSync(dir, { withFileTypes: true }).map((entry) => ({
        name: entry.name,
        isDirectory: entry.isDirectory(),
        isSymbolicLink: entry.isSymbolicLink(),
      }));
    } catch {
      return;
    }
    for (const entry of entries) {
      if (entry.isSymbolicLink || !entry.isDirectory) continue;
      prune(join(dir, entry.name));
    }
    if (dir === rootDir && !includeRoot) return;
    try {
      if (!isPathWithinRealRoot(realRootDir, realpathSync(dir))) return;
      if (readdirSync(dir).length === 0) rmdirSync(dir);
    } catch {
      /* 비어 있지 않거나 이미 없음 · 경계 불확정 — 보존 */
    }
  };
  prune(rootDir);
}

export type StagedTargetOwnership = 'absent' | 'empty' | 'owned';

export type CommitStagedResult =
  | { readonly ok: true; readonly backupDir: string | null }
  | { readonly ok: false; readonly error: string; readonly rolledBack: boolean; readonly backupDir: string | null };

/**
 * 스테이징 디렉터리를 대상 위치로 옮긴다.
 *  - `owned`: 기존 대상을 먼저 백업 이름으로 rename → 스테이징 rename. 스테이징 rename 실패 시 백업을 되돌린다.
 *  - `empty`: 빈 디렉터리를 비재귀 rmdir 후 rename(그 사이 내용이 생기면 rmdir 실패 → 거부).
 *  - `absent`: rename 만.
 * 어떤 경우에도 `rmSync(targetDir, {recursive:true})` 는 하지 않는다. 백업·스테이징 경로는 새 경로만 쓰고
 * 기존 경로(심볼릭 링크·이전 백업)를 지우지 않는다. rollback 이 실패하면 백업 디렉터리를 보존하고 경로를 돌려준다.
 */
export function commitStagedInstall(
  targetDir: string,
  stagingDir: string,
  ownership: StagedTargetOwnership,
): CommitStagedResult {
  let backupDir: string | null = null;
  if (ownership === 'owned') {
    try {
      backupDir = nextScratchPath(targetDir, 'backup');
    } catch (error) {
      rmSync(stagingDir, { recursive: true, force: true });
      return { ok: false, error: `백업 경로를 준비하지 못했습니다: ${errorMessage(error)}`, rolledBack: true, backupDir: null };
    }
    try {
      renameSync(targetDir, backupDir);
    } catch (error) {
      rmSync(stagingDir, { recursive: true, force: true });
      return { ok: false, error: `기존 설치본을 백업 위치로 옮기지 못했습니다: ${errorMessage(error)}`, rolledBack: true, backupDir: null };
    }
  } else if (ownership === 'empty') {
    try {
      rmdirSync(targetDir);
    } catch (error) {
      rmSync(stagingDir, { recursive: true, force: true });
      return { ok: false, error: `빈 대상 디렉터리를 정리하지 못했습니다: ${errorMessage(error)}`, rolledBack: true, backupDir: null };
    }
  }

  try {
    renameSync(stagingDir, targetDir);
  } catch (error) {
    let rolledBack = true;
    try {
      if (ownership === 'owned' && backupDir !== null) renameSync(backupDir, targetDir);
      else if (ownership === 'empty') mkdirSync(targetDir, { recursive: true });
    } catch {
      rolledBack = false;
    }
    rmSync(stagingDir, { recursive: true, force: true });
    return {
      ok: false,
      error: `스테이징을 대상 위치로 옮기지 못했습니다: ${errorMessage(error)}`,
      rolledBack,
      backupDir: ownership === 'owned' ? backupDir : null,
    };
  }

  return { ok: true, backupDir };
}

/** 스왑이 확정된 뒤(설치 후 검사 통과)에만 이전 설치 백업을 지운다. */
export function finalizeCommittedInstall(backupDir: string | null): void {
  if (backupDir !== null) rmSync(backupDir, { recursive: true, force: true });
}

/**
 * 스왑 후 설치 검사가 실패했을 때 되돌린다.
 *  - 이전 설치(owned)가 있으면: 새 대상을 `.failed-<pid>` 로 치우고 백업을 원위치로 되돌린다(기존 원본 그대로).
 *  - 이전 설치가 없었으면(absent/empty): 방금 쓴 관리 파일만 지우고 빈 디렉터리를 정리한다.
 */
export function rollbackCommittedInstall(
  targetDir: string,
  backupDir: string | null,
  previousOwnership: StagedTargetOwnership,
  installedManagedFiles: readonly string[],
): boolean {
  if (previousOwnership === 'owned' && backupDir !== null) {
    let failedDir: string;
    try {
      failedDir = nextScratchPath(targetDir, 'failed');
    } catch {
      return false;
    }
    try {
      renameSync(targetDir, failedDir);
      try {
        renameSync(backupDir, targetDir);
      } catch (error) {
        try {
          renameSync(failedDir, targetDir);
        } catch {
          /* ignore */
        }
        throw error;
      }
      rmSync(failedDir, { recursive: true, force: true });
      return true;
    } catch {
      // rollback 실패 — 백업 디렉터리(backupDir)는 지우지 않고 보존한다.
      return false;
    }
  }
  const removed = removeManagedFiles(targetDir, installedManagedFiles);
  if (previousOwnership === 'empty') {
    try {
      mkdirSync(targetDir, { recursive: true });
    } catch {
      /* ignore */
    }
  }
  return removed.ok;
}

export interface RemoveManagedResult {
  readonly ok: boolean;
  readonly removed: readonly string[];
  readonly preserved: readonly string[];
  readonly error?: string;
  readonly errorCode?: string;
  readonly details?: Record<string, unknown>;
  /** 실패 시 rollback 상태 — `restored`(완료) · `failed`(백업 보존) · `not-needed`(변경 전 실패). */
  readonly rollback: 'not-needed' | 'restored' | 'failed';
  /** rollback 실패 시 보존된 백업 디렉터리 경로. */
  readonly backupDir?: string;
}

/**
 * 소유가 확인된 모듈 폴더에서 매니페스트에 기록된 관리 파일(+`manifest.json`·`local.json`)만 삭제한다.
 * 무관 파일은 그대로 두고, 비게 된 디렉터리만 위쪽으로 정리한다(대상 루트도 비었을 때만 삭제).
 * 삭제 전에 모든 관리 경로 구성요소(상위 디렉터리 포함)를 lstat/realpath 로 검사해 심볼릭 링크·경계 이탈이
 * 있으면 아무것도 바꾸지 않고 거부한다. 실패하면 백업에서 관리 파일을 복원하고, 복원에 실패하면 성공을 주장하지
 * 않고 유일한 백업 디렉터리를 보존한 채 `rollback: 'failed'` 와 경로를 돌려준다.
 */
export function removeManagedFiles(targetDir: string, managedFiles: readonly string[]): RemoveManagedResult {
  // 1) 변경 전 경계 검증 — 심볼릭 링크 구성요소/realpath 경계 이탈/불확정은 즉시 거부.
  const boundaryError = validateManagedPathsBoundary(targetDir, managedFiles);
  if (boundaryError !== null) return boundaryResult(boundaryError);
  const boundary = resolveTargetBoundary(targetDir);
  if (!boundary.ok) return boundaryResult(boundary.error);

  const existing: string[] = [];
  for (const relPath of managedFiles) {
    const abs = join(targetDir, ...relPath.split('/'));
    let stat: ReturnType<typeof lstatSync>;
    try {
      stat = lstatSync(abs);
    } catch {
      continue;
    }
    // 심볼릭 링크 leaf 는 위 경계 검증에서 이미 거부됐다 — 실제 파일만 삭제 대상으로 모은다.
    if (stat.isFile()) existing.push(relPath);
  }

  let backupDir: string;
  try {
    backupDir = nextScratchPath(targetDir, 'uninstall-backup');
  } catch (error) {
    return { ok: false, removed: [], preserved: [], error: errorMessage(error), rollback: 'not-needed' };
  }
  const backedUp: string[] = [];
  let mutationStarted = false;
  try {
    for (const relPath of existing) {
      const source = join(targetDir, ...relPath.split('/'));
      const destination = join(backupDir, ...relPath.split('/'));
      mkdirSync(dirname(destination), { recursive: true });
      cpSync(source, destination, { dereference: false });
      backedUp.push(relPath);
    }
    mutationStarted = true;
    const removed: string[] = [];
    for (const relPath of existing) {
      const abs = join(targetDir, ...relPath.split('/'));
      try {
        unlinkSync(abs);
        removed.push(relPath);
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error;
      }
    }
    pruneEmptyDirectories(targetDir, true, boundary.context.realRootDir);
    rmSync(backupDir, { recursive: true, force: true });
    const preserved = existsSync(targetDir)
      ? collectUnrelatedEntries(targetDir, new Set(managedFiles)).map((entry) => entry.relPath)
      : [];
    return { ok: true, removed, preserved, rollback: 'not-needed' };
  } catch (error) {
    if (!mutationStarted) {
      rmSync(backupDir, { recursive: true, force: true });
      return { ok: false, removed: [], preserved: [], error: errorMessage(error), rollback: 'not-needed' };
    }
    // rollback — 지우다 실패하면 백업에서 관리 파일을 복원한다.
    const restoreFailures: { relPath: string; error: string }[] = [];
    for (const relPath of backedUp) {
      const source = join(backupDir, ...relPath.split('/'));
      const destination = join(targetDir, ...relPath.split('/'));
      try {
        mkdirSync(dirname(destination), { recursive: true });
        cpSync(source, destination);
      } catch (restoreError) {
        restoreFailures.push({ relPath, error: errorMessage(restoreError) });
      }
    }
    if (restoreFailures.length > 0) {
      // 복원 실패 — 성공을 주장하지 않고, 유일한 백업 디렉터리를 삭제하지 않고 보존한다.
      return {
        ok: false,
        removed: [],
        preserved: [],
        error: errorMessage(error),
        details: { restoreFailures },
        rollback: 'failed',
        backupDir,
      };
    }
    rmSync(backupDir, { recursive: true, force: true });
    return { ok: false, removed: [], preserved: [], error: errorMessage(error), rollback: 'restored' };
  }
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

  // 소유권 검증 — 비어 있지 않은 비모듈 위치 · 경로 오지정은 쓰기 전에 거부한다(원본 보존).
  const ownership = inspectInstallTarget(targetDir);
  if (ownership.kind === 'rejected') refuseTarget(ownership.error);

  const sdkFlag = flagString(cli, 'sdk');
  const envSdk = process.env['MCPILOT_DIR'];
  const sdkDir = sdkFlag !== null ? resolve(sdkFlag) : envSdk !== undefined && envSdk !== '' ? resolve(envSdk) : '';
  if (sdkDir !== '') {
    const sdkError = checkFrozenSdk(sdkDir, manifest);
    if (sdkError !== null) die(`${sdkError.code}: ${sdkError.message}`);
  }

  // 스테이징에 전부 쓴 뒤 대상 디렉터리를 교체한다(부분 설치 방지). 대상 폴더는 통째로 rmSync 하지 않는다.
  // 스테이징·백업 경로는 기존 경로(심볼릭 링크·이전 백업 포함)를 지우지 않고 새 경로만 쓴다.
  let staging: string;
  try {
    staging = nextScratchPath(targetDir, 'staging');
  } catch (error) {
    die(`INSTALL FAILED: 스테이징 경로를 준비하지 못했습니다(대상 디렉터리는 변경되지 않음) — ${errorMessage(error)}`);
  }
  let unrelatedCount = 0;
  try {
    mkdirSync(dirname(targetDir), { recursive: true });
    mkdirSync(join(staging, 'host'), { recursive: true });
    for (const file of manifest.files) {
      const destination = join(staging, file.path);
      mkdirSync(dirname(destination), { recursive: true });
      cpSync(join(bundleDir, file.path), destination);
    }
    copyFileSync(join(bundleDir, MCP_MODULE_MANIFEST_FILE), join(staging, MCP_MODULE_MANIFEST_FILE));

    const previousLocal = ownership.kind === 'owned' ? readModuleLocalConfig(targetDir) : {};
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

    // 소유 모듈 폴더 안의 무관 파일은 새 스테이징으로 옮겨 보존한다(업데이트 시 데이터 손실 없음).
    if (ownership.kind === 'owned') {
      const unrelated = collectUnrelatedEntries(targetDir, new Set(ownership.managedFiles));
      for (const entry of unrelated) copyUnrelatedEntry(entry, staging);
      unrelatedCount = unrelated.length;
    }
  } catch (error) {
    rmSync(staging, { recursive: true, force: true });
    die(`INSTALL FAILED: 스테이징을 만들지 못했습니다(대상 디렉터리는 변경되지 않음) — ${errorMessage(error)}`);
  }

  const previousOwnership: StagedTargetOwnership =
    ownership.kind === 'owned' ? 'owned' : ownership.kind === 'empty' ? 'empty' : 'absent';
  const commit = commitStagedInstall(targetDir, staging, previousOwnership);
  if (!commit.ok) {
    const stateNote = commit.rolledBack
      ? ' — 기존 상태를 원상 복구했습니다.'
      : ` — rollback: 실패. 백업 디렉터리를 보존했습니다: ${commit.backupDir ?? '(없음)'}`;
    die(`INSTALL FAILED: ${commit.error}${stateNote}`);
  }

  const inspection = inspectModuleDir(targetDir, { env: process.env });
  if (inspection.ok) {
    finalizeCommittedInstall(commit.backupDir);
    process.stdout.write(
      [
        'INSTALLED hd2lab-office-mcp-module',
        `  target: ${inspection.info.moduleDir}`,
        `  module: ${inspection.info.manifest.module.id}@${inspection.info.manifest.module.version} · tools ${inspection.info.manifest.module.toolCount}`,
        `  entryPoint: ${inspection.info.entryPoint}`,
        `  bundleSha256: ${inspection.info.manifest.bundleSha256}`,
        `  frozenSdkDir: ${inspection.info.frozenSdkDir}`,
        `  runtime.node: ${inspection.info.manifest.runtime.node} · frozenSdk: ${inspection.info.manifest.frozenSdk.name} (${inspection.info.manifest.frozenSdk.compatibleRange})`,
        ...(unrelatedCount > 0 ? [`  preservedUnrelatedFiles: ${unrelatedCount}`] : []),
      ].join('\n') + '\n',
    );
    return;
  }

  if (inspection.error.code === 'MCP_SDK_MISSING') {
    finalizeCommittedInstall(commit.backupDir);
    process.stdout.write(
      [
        'INSTALLED hd2lab-office-mcp-module (검사 경고)',
        `  target: ${resolve(targetDir)}`,
        `  install-boundary: ${inspection.error.code}: ${inspection.error.message}`,
        `  details: ${JSON.stringify(inspection.error.details ?? {})}`,
        '  → frozen SDK 경로를 기록하려면 --sdk <frozen MCPilot0001 경로> 로 다시 설치하세요(또는 MCPILOT_DIR 환경 변수).',
        ...(unrelatedCount > 0 ? [`  preservedUnrelatedFiles: ${unrelatedCount}`] : []),
      ].join('\n') + '\n',
    );
    return;
  }

  // 스왑 후 검사 실패 — 방금 설치를 되돌려 기존 설치본(또는 이전 상태)을 보존한다.
  const rolledBack = rollbackCommittedInstall(targetDir, commit.backupDir, previousOwnership, [MCP_MODULE_MANIFEST_FILE, MCP_MODULE_LOCAL_CONFIG_FILE, ...manifest.files.map((file) => file.path)]);
  process.stderr.write(
    [
      `[mcp-module] INSTALL FAILED: ${inspection.error.code}: ${inspection.error.message}`,
      `  details: ${JSON.stringify(inspection.error.details ?? {})}`,
      rolledBack
        ? '  rollback: 완료 — 기존 상태를 보존했습니다.'
        : `  rollback: 실패 — 기존 상태를 원상 복구하지 못했습니다. 백업 디렉터리를 보존했습니다: ${commit.backupDir ?? '(없음)'}`,
      '',
    ].join('\n'),
  );
  process.exit(1);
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
  const ownership: InstallTargetInspection = inspectInstallTarget(targetDir);
  if (ownership.kind === 'rejected') refuseTarget(ownership.error);
  if (ownership.kind === 'absent' || ownership.kind === 'empty') {
    process.stdout.write(`NOT INSTALLED — ${resolve(targetDir)}\n`);
    return;
  }
  if (ownership.kind !== 'owned') {
    // exhaustive guard — 위에서 처리됨
    refuseTarget({ code: 'MCP_TARGET_NOT_OWNED', message: '대상 디렉터리를 선택 모듈 설치본으로 확인하지 못했습니다.' });
  }
  const result = removeManagedFiles(targetDir, ownership.managedFiles);
  if (!result.ok) {
    if (result.rollback === 'failed') {
      die(
        `UNINSTALL FAILED: ${result.error} — rollback: 실패. 기존 설치본을 원상 복구하지 못했습니다. 백업 디렉터리를 보존했습니다: ${result.backupDir ?? '(없음)'} details=${JSON.stringify(result.details ?? {})}`,
      );
    }
    if (result.rollback === 'restored') {
      die(`UNINSTALL FAILED: ${result.error} — 기존 설치본을 원상 복구했습니다.`);
    }
    die(`UNINSTALL FAILED: ${result.error}`);
  }
  process.stdout.write(
    `UNINSTALLED hd2lab-office-mcp-module — ${resolve(targetDir)}${result.preserved.length > 0 ? ` (무관 파일 ${result.preserved.length}개 보존)` : ''}\n`,
  );
}

/* ------------------------------------------------------------------------- */
/* help · main                                                                */
/* ------------------------------------------------------------------------- */

export const STANDALONE_HELP_LINES: readonly string[] = [
  '사용법: node cli/office-mcp-module.mjs <command> [flags]',
  '  install   [--sdk <MCPilot0001 dir>] [--target <dir>] [--bundle <dir>]  표준 경로 <app_data_dir>/mcp-module 에 설치',
  '  verify    [--target <dir>]                                              설치 검사(매니페스트·해시·Node·frozen SDK)',
  '  uninstall [--target <dir>]                                              설치 디렉터리 제거(모듈 파일만, 무관 파일 보존)',
  '  help                                                                    이 도움말',
  '메모: install/uninstall 은 이 모듈 소유가 확인된(매니페스트 있는) 디렉터리 또는 빈 디렉터리에서만 동작하며,',
  '      무관한 파일은 삭제하지 않습니다.',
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
