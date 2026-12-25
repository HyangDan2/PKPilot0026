/**
 * R2.0 P1-1 잔여 교정 — **설치 경계(설치 가능한 제품 경계)** 규칙.
 *
 * 초설이 delta QA(`#issuecomment-8038242056`) 지적: 데스크톱 `spawn_host` 가 `PKPILOT_MCP_HOST_SCRIPT`
 * 환경 변수를 필수로 요구하고, host CLI 는 별도 frozen platform 경로를 요구해 "Office 설치본만으로
 * 선택 모듈이 기동된다"는 증거가 없었다. 이 파일은 그 경계를 **선택 모듈 독립 설치**로 닫는다.
 *
 *  - 선택 모듈은 Office 설치본에 강제 번들되지 않는다. `npm run pack:mcp-module` 이 만든
 *    **독립 배포 아카이브**(`hd2lab-office-mcp-module-<version>.tar.gz` — `host/office-mcp-host.mjs` ·
 *    `host/office-mcp-server-child.mjs` · `cli/office-mcp-module.mjs` · `manifest.json`)를 압축 해제한 뒤
 *    아카이브 안의 `node cli/office-mcp-module.mjs install` 로 OS 표준 사용자 앱 데이터 경로
 *    (`<app_data_dir>/mcp-module`, app_data_dir = 데이터 디렉터리/`io.hd2lab.office`)에 설치한다.
 *  - 기본 탐색 순서(환경 변수 미설정 시):
 *      1) `<app_data_dir>/mcp-module`  (사용자 설치 — `install:mcp-module` 기본 대상)
 *      2) `<resource_dir>/mcp-module`  (설치 관리자가 선택 모듈을 앱 리소스에 같이 넣은 경우)
 *    `PKPILOT_MCP_HOST_SCRIPT` 는 **개발/테스트용 override** 로만 남는다(기본 탐색을 대체).
 *  - 미설치 · 매니페스트 손상 · 파일 무결성 손상 · Node 런타임 누락/미달 · frozen SDK 누락/비호환을
 *    **구조화된 상태 코드 + 한국어 메시지**(`details` 포함)로 반환한다. 거짓 연결·폴백 성공은 없다.
 *  - private SDK(frozen `MCPilot0001`) 원본은 번들에 복사하지 않는다. 매니페스트에는 **호환 범위**와
 *    **필수 엔트리**만 적고, 런타임에는 로컬 SDK 경로(`MCPILOT_DIR` 환경 변수 또는 설치 시 기록한
 *    `local.json` 의 `frozenSdkDir`)를 사용한다.
 *
 * 이 파일의 규칙은 `apps/desktop/src-tauri/src/mcp_host.rs` 의 설치 경계와 같은 표를 쓴다
 * (Rust: 매니페스트·엔트리·런타임·해시·SDK 사전 검증 / Node: 동일 규칙 + 호스트 런타임 재검증).
 */

import { createHash } from 'node:crypto';
import { existsSync, lstatSync, readFileSync, readdirSync, realpathSync } from 'node:fs';
import { homedir } from 'node:os';
import { isAbsolute, join, parse, relative, resolve, sep } from 'node:path';

/* ------------------------------------------------------------------------- */
/* 상수 · 코드                                                                */
/* ------------------------------------------------------------------------- */

export const MCP_MODULE_APP_IDENTIFIER = 'io.hd2lab.office';
export const MCP_MODULE_DIR_NAME = 'mcp-module';
export const MCP_MODULE_MANIFEST_FILE = 'manifest.json';
export const MCP_MODULE_LOCAL_CONFIG_FILE = 'local.json';
export const MCP_MODULE_MANIFEST_SCHEMA_VERSION = 1;

/** 설치 경계 상태 코드 — UI(`MCP_ERROR_HINTS`)·Rust(`mcp_host.rs`)와 같은 철자. */
export type InstallBoundaryCode =
  | 'MCP_MODULE_NOT_INSTALLED'
  | 'MCP_MODULE_MANIFEST_INVALID'
  | 'MCP_MODULE_CORRUPT'
  | 'MCP_RUNTIME_MISSING'
  | 'MCP_RUNTIME_INCOMPATIBLE'
  | 'MCP_SDK_MISSING'
  | 'MCP_SDK_INCOMPATIBLE';

export const INSTALL_BOUNDARY_CODES: readonly InstallBoundaryCode[] = [
  'MCP_MODULE_NOT_INSTALLED',
  'MCP_MODULE_MANIFEST_INVALID',
  'MCP_MODULE_CORRUPT',
  'MCP_RUNTIME_MISSING',
  'MCP_RUNTIME_INCOMPATIBLE',
  'MCP_SDK_MISSING',
  'MCP_SDK_INCOMPATIBLE',
];

export interface InstallBoundaryError {
  readonly code: InstallBoundaryCode;
  readonly message: string;
  readonly recoverable: true;
  readonly documentUnchanged: true;
  readonly details?: Record<string, unknown>;
}

function boundaryError(
  code: InstallBoundaryCode,
  message: string,
  details?: Record<string, unknown>,
): InstallBoundaryError {
  return {
    code,
    message,
    recoverable: true,
    documentUnchanged: true,
    ...(details === undefined ? {} : { details }),
  };
}

/* ------------------------------------------------------------------------- */
/* 해시 · 버전                                                                */
/* ------------------------------------------------------------------------- */

export function sha256HexOfBytes(bytes: Uint8Array | string): string {
  return createHash('sha256').update(bytes).digest('hex');
}

/** 파일 sha256(64hex) — 읽지 못하면 null. */
export function sha256HexOfFile(path: string): string | null {
  try {
    return sha256HexOfBytes(readFileSync(path));
  } catch {
    return null;
  }
}

export interface ParsedVersion {
  readonly major: number;
  readonly minor: number;
  readonly patch: number;
  readonly prerelease: readonly string[];
}

/** `v?major.minor.patch(-prerelease)?(+build)?` — 엄격 semver(빌드 메타데이터는 무시). */
export function parseVersion(raw: string): ParsedVersion | null {
  const match = /^v?(\d+)\.(\d+)\.(\d+)(?:-([0-9A-Za-z.-]+))?(?:\+[0-9A-Za-z.-]+)?$/.exec(raw.trim());
  if (match === null) return null;
  const prerelease = match[4] === undefined ? [] : match[4].split('.').filter((part) => part.length > 0);
  return {
    major: Number(match[1]),
    minor: Number(match[2]),
    patch: Number(match[3]),
    prerelease,
  };
}

function comparePrereleaseIdentifier(a: string, b: string): number {
  const aNumeric = /^\d+$/.test(a);
  const bNumeric = /^\d+$/.test(b);
  if (aNumeric && bNumeric) return Number(a) - Number(b);
  if (aNumeric) return -1;
  if (bNumeric) return 1;
  return a < b ? -1 : a > b ? 1 : 0;
}

export function compareParsedVersions(a: ParsedVersion, b: ParsedVersion): number {
  if (a.major !== b.major) return a.major - b.major;
  if (a.minor !== b.minor) return a.minor - b.minor;
  if (a.patch !== b.patch) return a.patch - b.patch;
  if (a.prerelease.length === 0 && b.prerelease.length === 0) return 0;
  if (a.prerelease.length === 0) return 1;
  if (b.prerelease.length === 0) return -1;
  const length = Math.min(a.prerelease.length, b.prerelease.length);
  for (let index = 0; index < length; index += 1) {
    const order = comparePrereleaseIdentifier(a.prerelease[index]!, b.prerelease[index]!);
    if (order !== 0) return order;
  }
  return a.prerelease.length - b.prerelease.length;
}

/** 두 버전 비교 — 형식이 아니면 null. */
export function compareVersions(a: string, b: string): number | null {
  const left = parseVersion(a);
  const right = parseVersion(b);
  if (left === null || right === null) return null;
  return compareParsedVersions(left, right);
}

function satisfiesClause(version: ParsedVersion, clause: string): boolean {
  const match = /^(>=|<=|>|<|=)?(.+)$/.exec(clause);
  if (match === null) return false;
  const operator = match[1] ?? '=';
  const target = parseVersion(match[2]!);
  if (target === null) return false;
  const order = compareParsedVersions(version, target);
  switch (operator) {
    case '>=':
      return order >= 0;
    case '>':
      return order > 0;
    case '<=':
      return order <= 0;
    case '<':
      return order < 0;
    default:
      return order === 0;
  }
}

/** 공백으로 이어 붙인 AND 절 범위(`>=20.19.0`, `>=0.1.0-alpha <0.2.0`). 빈 범위는 불만족. */
export function satisfiesVersionRange(version: string, range: string): boolean {
  const parsed = parseVersion(version);
  if (parsed === null) return false;
  const clauses = range.trim().split(/\s+/).filter((clause) => clause.length > 0);
  if (clauses.length === 0) return false;
  return clauses.every((clause) => satisfiesClause(parsed, clause));
}

/* ------------------------------------------------------------------------- */
/* 매니페스트                                                                  */
/* ------------------------------------------------------------------------- */

export interface McpModuleManifestFile {
  readonly path: string;
  readonly sha256: string;
  readonly bytes: number;
}

export interface McpModuleManifest {
  readonly schemaVersion: number;
  readonly artifact: string;
  readonly version: string;
  readonly module: {
    readonly id: string;
    readonly name: string;
    readonly version: string;
    readonly toolManifestVersion: string;
    readonly toolCount: number;
    readonly toolListDigest: string;
  };
  readonly entryPoint: string;
  readonly childEntryPoint: string;
  readonly files: readonly McpModuleManifestFile[];
  readonly bundleSha256: string;
  readonly runtime: { readonly node: string };
  readonly frozenSdk: {
    readonly name: string;
    readonly version: string;
    readonly compatibleRange: string;
    readonly requiredEntries: readonly string[];
    readonly mcpSdkVersion: string;
  };
  readonly builtAt: string;
  readonly sourceCommit: string;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function isNonEmptyString(value: unknown): value is string {
  return typeof value === 'string' && value.trim() !== '';
}

const HEX64 = /^[0-9a-f]{64}$/;

/** 상대 경로 안전성 — 절대 경로·상위 탈출(`..`)·빈 세그먼트·역슬래시·드라이브를 거부한다. */
export function isSafeRelativePath(value: unknown): value is string {
  if (!isNonEmptyString(value)) return false;
  if (value.includes('\\') || value.includes('\0')) return false;
  if (isAbsolute(value) || value.startsWith('/')) return false;
  const segments = value.split('/');
  return segments.every((segment) => segment !== '' && segment !== '.' && segment !== '..' && !segment.includes(':'));
}

/** 파일 목록의 정렬된 `path:sha256` 줄들의 sha256 — 번들 전체 지문. */
export function computeBundleDigest(files: readonly McpModuleManifestFile[]): string {
  const lines = [...files]
    .sort((a, b) => (a.path < b.path ? -1 : a.path > b.path ? 1 : 0))
    .map((file) => `${file.path}:${file.sha256}`);
  return sha256HexOfBytes(lines.join('\n'));
}

/** JSON 값을 매니페스트 모양으로 검증한다(손상·임의 경로 거부). */
export function validateManifestShape(value: unknown): McpModuleManifest | null {
  if (!isRecord(value)) return null;
  if (value['schemaVersion'] !== MCP_MODULE_MANIFEST_SCHEMA_VERSION) return null;
  if (!isNonEmptyString(value['artifact'])) return null;
  if (!isNonEmptyString(value['version'])) return null;

  const module = value['module'];
  if (!isRecord(module)) return null;
  if (module['id'] !== 'office') return null;
  if (!isNonEmptyString(module['name']) || !isNonEmptyString(module['version'])) return null;
  if (!isNonEmptyString(module['toolManifestVersion'])) return null;
  if (typeof module['toolCount'] !== 'number' || !Number.isInteger(module['toolCount']) || module['toolCount'] <= 0) {
    return null;
  }
  if (typeof module['toolListDigest'] !== 'string' || !HEX64.test(module['toolListDigest'])) return null;

  if (!isSafeRelativePath(value['entryPoint']) || !isSafeRelativePath(value['childEntryPoint'])) return null;

  const filesRaw = value['files'];
  if (!Array.isArray(filesRaw) || filesRaw.length === 0) return null;
  const files: McpModuleManifestFile[] = [];
  for (const entry of filesRaw) {
    if (!isRecord(entry)) return null;
    if (!isSafeRelativePath(entry['path'])) return null;
    if (typeof entry['sha256'] !== 'string' || !HEX64.test(entry['sha256'])) return null;
    if (typeof entry['bytes'] !== 'number' || !Number.isInteger(entry['bytes']) || entry['bytes'] < 0) return null;
    files.push({ path: entry['path'], sha256: entry['sha256'], bytes: entry['bytes'] });
  }
  const entryPoint = value['entryPoint'];
  const childEntryPoint = value['childEntryPoint'];
  if (!files.some((file) => file.path === entryPoint)) return null;
  if (!files.some((file) => file.path === childEntryPoint)) return null;
  if (new Set(files.map((file) => file.path)).size !== files.length) return null;

  if (typeof value['bundleSha256'] !== 'string' || !HEX64.test(value['bundleSha256'])) return null;

  const runtime = value['runtime'];
  if (!isRecord(runtime) || !isNonEmptyString(runtime['node'])) return null;

  const frozenSdk = value['frozenSdk'];
  if (!isRecord(frozenSdk)) return null;
  if (!isNonEmptyString(frozenSdk['name']) || !isNonEmptyString(frozenSdk['version'])) return null;
  if (!isNonEmptyString(frozenSdk['compatibleRange']) || !isNonEmptyString(frozenSdk['mcpSdkVersion'])) return null;
  const requiredEntries = frozenSdk['requiredEntries'];
  if (!Array.isArray(requiredEntries) || requiredEntries.length === 0) return null;
  if (!requiredEntries.every((entry) => isSafeRelativePath(entry))) return null;

  if (!isNonEmptyString(value['builtAt'])) return null;
  if (typeof value['sourceCommit'] !== 'string') return null;

  return {
    schemaVersion: MCP_MODULE_MANIFEST_SCHEMA_VERSION,
    artifact: value['artifact'],
    version: value['version'],
    module: {
      id: 'office',
      name: module['name'],
      version: module['version'],
      toolManifestVersion: module['toolManifestVersion'],
      toolCount: module['toolCount'],
      toolListDigest: module['toolListDigest'],
    },
    entryPoint,
    childEntryPoint,
    files,
    bundleSha256: value['bundleSha256'],
    runtime: { node: runtime['node'] },
    frozenSdk: {
      name: frozenSdk['name'],
      version: frozenSdk['version'],
      compatibleRange: frozenSdk['compatibleRange'],
      requiredEntries: requiredEntries as string[],
      mcpSdkVersion: frozenSdk['mcpSdkVersion'],
    },
    builtAt: value['builtAt'],
    sourceCommit: value['sourceCommit'],
  };
}

export type ManifestReadResult =
  | { readonly ok: true; readonly manifest: McpModuleManifest }
  | { readonly ok: false; readonly error: InstallBoundaryError };

export function readModuleManifest(moduleDir: string): ManifestReadResult {
  const manifestPath = join(moduleDir, MCP_MODULE_MANIFEST_FILE);
  let raw: string;
  try {
    raw = readFileSync(manifestPath, 'utf8');
  } catch (error) {
    return {
      ok: false,
      error: boundaryError(
        'MCP_MODULE_MANIFEST_INVALID',
        '설치된 선택 모듈의 manifest.json 을 읽지 못했습니다 — 다시 설치하세요.',
        { moduleDir, reason: 'manifest-unreadable', cause: (error as NodeJS.ErrnoException).code ?? 'read-failed' },
      ),
    };
  }
  let parsed: unknown;
  try {
    parsed = JSON.parse(raw);
  } catch {
    return {
      ok: false,
      error: boundaryError(
        'MCP_MODULE_MANIFEST_INVALID',
        '설치된 선택 모듈의 manifest.json 이 손상되었습니다(JSON 파싱 실패) — 다시 설치하세요.',
        { moduleDir, reason: 'manifest-not-json' },
      ),
    };
  }
  const manifest = validateManifestShape(parsed);
  if (manifest === null) {
    return {
      ok: false,
      error: boundaryError(
        'MCP_MODULE_MANIFEST_INVALID',
        '설치된 선택 모듈의 manifest.json 형식이 올바르지 않습니다(버전·엔트리포인트·해시 필드) — 다시 설치하세요.',
        { moduleDir, reason: 'manifest-shape-invalid' },
      ),
    };
  }
  return { ok: true, manifest };
}

/** 매니페스트의 모든 파일 존재·바이트·sha256 과 번들 지문을 검증한다. 문제없으면 null. */
export function verifyModuleIntegrity(moduleDir: string, manifest: McpModuleManifest): InstallBoundaryError | null {
  for (const file of manifest.files) {
    const path = join(moduleDir, file.path);
    if (!existsSync(path)) {
      return boundaryError(
        'MCP_MODULE_CORRUPT',
        '설치된 선택 모듈 파일이 빠졌습니다(매니페스트에 있으나 디스크에 없음) — 다시 설치하세요.',
        { moduleDir, path: file.path, reason: 'file-missing' },
      );
    }
    let bytes: Buffer;
    try {
      bytes = readFileSync(path);
    } catch {
      return boundaryError(
        'MCP_MODULE_CORRUPT',
        '설치된 선택 모듈 파일을 읽지 못했습니다 — 다시 설치하세요.',
        { moduleDir, path: file.path, reason: 'file-unreadable' },
      );
    }
    if (bytes.length !== file.bytes) {
      return boundaryError(
        'MCP_MODULE_CORRUPT',
        '설치된 선택 모듈 파일 크기가 매니페스트와 다릅니다 — 다시 설치하세요.',
        { moduleDir, path: file.path, reason: 'size-mismatch', expectedBytes: file.bytes, actualBytes: bytes.length },
      );
    }
    const actual = sha256HexOfBytes(bytes);
    if (actual !== file.sha256) {
      return boundaryError(
        'MCP_MODULE_CORRUPT',
        '설치된 선택 모듈 파일이 매니페스트 해시와 일치하지 않습니다 — 다시 설치하세요.',
        { moduleDir, path: file.path, reason: 'sha256-mismatch', expectedDigest: file.sha256, actualDigest: actual },
      );
    }
  }
  const bundleDigest = computeBundleDigest(manifest.files);
  if (bundleDigest !== manifest.bundleSha256) {
    return boundaryError(
      'MCP_MODULE_CORRUPT',
      '설치된 선택 모듈의 번들 지문이 매니페스트와 일치하지 않습니다 — 다시 설치하세요.',
      { moduleDir, reason: 'bundle-digest-mismatch', expectedDigest: manifest.bundleSha256, actualDigest: bundleDigest },
    );
  }
  return null;
}

/* ------------------------------------------------------------------------- */
/* 기본 탐색 경로                                                              */
/* ------------------------------------------------------------------------- */

export interface PlatformEnvironment {
  readonly platform?: NodeJS.Platform;
  readonly env?: NodeJS.ProcessEnv;
}

/**
 * Tauri `app.path().app_data_dir()` 와 같은 규칙의 앱 데이터 디렉터리:
 *  - Windows: `%APPDATA%/io.hd2lab.office`
 *  - macOS:   `~/Library/Application Support/io.hd2lab.office`
 *  - Linux:   `$XDG_DATA_HOME/io.hd2lab.office` (기본 `~/.local/share/io.hd2lab.office`)
 */
export function resolveAppDataDir(options: PlatformEnvironment = {}): string | null {
  const platform = options.platform ?? process.platform;
  const env = options.env ?? process.env;
  let base: string | null = null;
  if (platform === 'win32') {
    const appData = env['APPDATA'];
    const profile = env['USERPROFILE'];
    base = appData !== undefined && appData !== '' ? appData : profile !== undefined && profile !== '' ? join(profile, 'AppData', 'Roaming') : null;
  } else if (platform === 'darwin') {
    const home = env['HOME'];
    base = home !== undefined && home !== '' ? join(home, 'Library', 'Application Support') : null;
  } else {
    const xdg = env['XDG_DATA_HOME'];
    const home = env['HOME'];
    base = xdg !== undefined && xdg !== '' ? xdg : home !== undefined && home !== '' ? join(home, '.local', 'share') : null;
  }
  if (base === null) return null;
  return join(base, MCP_MODULE_APP_IDENTIFIER);
}

export type ModuleCandidateSource = 'user-install' | 'app-resource';

export interface ModuleSearchCandidate {
  readonly source: ModuleCandidateSource;
  readonly dir: string;
}

export interface ModuleSearchOptions extends PlatformEnvironment {
  /** Tauri `resource_dir()` (설치 관리자가 앱 리소스에 선택 모듈을 넣은 경우). */
  readonly resourceDir?: string | null;
}

/** 기본 탐색 순서: 1) 사용자 설치 `<app_data_dir>/mcp-module` 2) `<resource_dir>/mcp-module`. */
export function defaultModuleSearchCandidates(options: ModuleSearchOptions = {}): ModuleSearchCandidate[] {
  const candidates: ModuleSearchCandidate[] = [];
  const appDataDir = resolveAppDataDir(options);
  if (appDataDir !== null) candidates.push({ source: 'user-install', dir: join(appDataDir, MCP_MODULE_DIR_NAME) });
  const resourceDir = options.resourceDir;
  if (typeof resourceDir === 'string' && resourceDir !== '') {
    const resourceCandidate = join(resourceDir, MCP_MODULE_DIR_NAME);
    if (!candidates.some((candidate) => resolve(candidate.dir) === resolve(resourceCandidate))) {
      candidates.push({ source: 'app-resource', dir: resourceCandidate });
    }
  }
  return candidates;
}

/* ------------------------------------------------------------------------- */
/* frozen SDK · Node 런타임                                                   */
/* ------------------------------------------------------------------------- */

export interface ModuleLocalConfig {
  readonly frozenSdkDir?: string;
  readonly installedAt?: string;
  readonly installedFrom?: string;
}

export function readModuleLocalConfig(moduleDir: string): ModuleLocalConfig {
  try {
    const parsed = JSON.parse(readFileSync(join(moduleDir, MCP_MODULE_LOCAL_CONFIG_FILE), 'utf8')) as unknown;
    if (!isRecord(parsed)) return {};
    const frozenSdkDir = parsed['frozenSdkDir'];
    const installedAt = parsed['installedAt'];
    const installedFrom = parsed['installedFrom'];
    return {
      ...(typeof frozenSdkDir === 'string' && frozenSdkDir !== '' ? { frozenSdkDir } : {}),
      ...(typeof installedAt === 'string' ? { installedAt } : {}),
      ...(typeof installedFrom === 'string' ? { installedFrom } : {}),
    };
  } catch {
    return {};
  }
}

/**
 * frozen SDK 경로: 명시 CLI 인자 → `MCPILOT_DIR` 환경 변수(개발/테스트 override)
 * → `<moduleDir>/local.json` 의 `frozenSdkDir`(설치 시 기록). 없으면 null.
 */
export function resolveFrozenSdkDir(
  moduleDir: string,
  env: NodeJS.ProcessEnv = process.env,
  explicit?: string | null,
): string | null {
  if (typeof explicit === 'string' && explicit !== '') return explicit;
  const fromEnv = env['MCPILOT_DIR'];
  if (typeof fromEnv === 'string' && fromEnv !== '') return fromEnv;
  const local = readModuleLocalConfig(moduleDir).frozenSdkDir;
  return typeof local === 'string' && local !== '' ? local : null;
}

/** frozen SDK 누락/비호환을 정확한 코드로 반환한다(없으면 null). SDK 원본은 복사하지 않는다. */
export function checkFrozenSdk(sdkDir: string | null, manifest: McpModuleManifest): InstallBoundaryError | null {
  if (sdkDir === null || sdkDir === '') {
    return boundaryError(
      'MCP_SDK_MISSING',
      'frozen MCPilot0001 SDK 경로가 없습니다 — 설치 시 --sdk 로 기록하거나 MCPILOT_DIR 환경 변수를 설정하세요.',
      { reason: 'sdk-path-unset', requiredRange: manifest.frozenSdk.compatibleRange },
    );
  }
  const resolved = resolve(sdkDir);
  if (!existsSync(resolved)) {
    return boundaryError(
      'MCP_SDK_MISSING',
      'frozen MCPilot0001 SDK 경로를 찾지 못했습니다 — SDK 경로(local.json 의 frozenSdkDir 또는 MCPILOT_DIR)를 확인하세요.',
      { reason: 'sdk-dir-missing', sdkDir: resolved },
    );
  }
  const missing = manifest.frozenSdk.requiredEntries.filter((entry) => !existsSync(join(resolved, entry)));
  if (missing.length > 0) {
    return boundaryError(
      'MCP_SDK_MISSING',
      'frozen MCPilot0001 SDK 의 필수 런타임 엔트리가 없습니다 — 빌드된 frozen SDK 체크아웃인지 확인하세요.',
      { reason: 'sdk-entries-missing', sdkDir: resolved, missing },
    );
  }
  let actualVersion: string | null = null;
  try {
    const pkg = JSON.parse(readFileSync(join(resolved, 'packages/core/package.json'), 'utf8')) as unknown;
    if (isRecord(pkg) && typeof pkg['version'] === 'string') actualVersion = pkg['version'];
  } catch {
    actualVersion = null;
  }
  if (actualVersion === null) {
    return boundaryError(
      'MCP_SDK_MISSING',
      'frozen MCPilot0001 SDK 버전을 읽지 못했습니다(packages/core/package.json) — SDK 체크아웃을 확인하세요.',
      { reason: 'sdk-version-unreadable', sdkDir: resolved },
    );
  }
  if (!satisfiesVersionRange(actualVersion, manifest.frozenSdk.compatibleRange)) {
    return boundaryError(
      'MCP_SDK_INCOMPATIBLE',
      'frozen MCPilot0001 SDK 버전이 선택 모듈의 호환 범위 밖입니다 — 호환되는 frozen SDK 를 사용하세요.',
      { reason: 'sdk-version-out-of-range', sdkDir: resolved, requiredRange: manifest.frozenSdk.compatibleRange, actualVersion },
    );
  }
  return null;
}

/** Node 런타임 버전이 매니페스트의 필수 범위를 만족하는지. */
export function checkNodeRuntime(nodeVersion: string, manifest: McpModuleManifest): InstallBoundaryError | null {
  if (satisfiesVersionRange(nodeVersion, manifest.runtime.node)) return null;
  return boundaryError(
    'MCP_RUNTIME_INCOMPATIBLE',
    'Node.js 런타임 버전이 선택 모듈의 요구 버전보다 낮거나 맞지 않습니다 — 요구 범위의 Node.js 를 설치하세요.',
    { reason: 'node-version-out-of-range', requiredRange: manifest.runtime.node, actualVersion: nodeVersion },
  );
}

/* ------------------------------------------------------------------------- */
/* 설치 검사 · 기본 탐색                                                        */
/* ------------------------------------------------------------------------- */

export interface InstalledModuleInfo {
  readonly moduleDir: string;
  readonly manifest: McpModuleManifest;
  readonly entryPoint: string;
  readonly childEntryPoint: string;
  readonly frozenSdkDir: string;
}

export interface InspectModuleOptions {
  readonly env?: NodeJS.ProcessEnv;
  readonly nodeVersion?: string;
  /** 명시 SDK 경로(CLI `--mcpilot-dir`). */
  readonly frozenSdkDir?: string | null;
  /** 기본 true — 파일 무결성(sha256) 검증. */
  readonly verifyIntegrity?: boolean;
}

export type ModuleInspection =
  | { readonly ok: true; readonly info: InstalledModuleInfo }
  | { readonly ok: false; readonly error: InstallBoundaryError };

/** 설치 디렉터리 하나를 검사한다: 매니페스트 → 무결성 → Node 버전 → frozen SDK. */
export function inspectModuleDir(moduleDir: string, options: InspectModuleOptions = {}): ModuleInspection {
  const manifestResult = readModuleManifest(moduleDir);
  if (!manifestResult.ok) return { ok: false, error: manifestResult.error };
  const manifest = manifestResult.manifest;

  if (options.verifyIntegrity !== false) {
    const integrity = verifyModuleIntegrity(moduleDir, manifest);
    if (integrity !== null) return { ok: false, error: integrity };
  }

  const nodeVersion = options.nodeVersion ?? process.versions.node;
  const runtimeError = checkNodeRuntime(nodeVersion, manifest);
  if (runtimeError !== null) return { ok: false, error: runtimeError };

  const env = options.env ?? process.env;
  const sdkDir = resolveFrozenSdkDir(moduleDir, env, options.frozenSdkDir);
  const sdkError = checkFrozenSdk(sdkDir, manifest);
  if (sdkError !== null) return { ok: false, error: sdkError };

  const root = resolve(moduleDir);
  return {
    ok: true,
    info: {
      moduleDir: root,
      manifest,
      entryPoint: join(root, manifest.entryPoint),
      childEntryPoint: join(root, manifest.childEntryPoint),
      frozenSdkDir: resolve(sdkDir!),
    },
  };
}

export interface DiscoverModuleOptions extends InspectModuleOptions, ModuleSearchOptions {}

export type ModuleDiscovery =
  | { readonly ok: true; readonly info: InstalledModuleInfo; readonly source: ModuleCandidateSource }
  | { readonly ok: false; readonly error: InstallBoundaryError };

/**
 * 기본 탐색 경로를 순서대로 본다. `manifest.json` 이 있는 첫 후보를 검사해 그 결과를 그대로 돌려준다
 * (손상된 사용자 설치를 앱 리소스로 조용히 폴백해 "성공"하지 않는다). 아무 후보에도 없으면
 * `MCP_MODULE_NOT_INSTALLED` + `details.searchedPaths`.
 */
export function discoverInstalledModule(options: DiscoverModuleOptions = {}): ModuleDiscovery {
  const candidates = defaultModuleSearchCandidates(options);
  const searchedPaths = candidates.map((candidate) => candidate.dir);
  for (const candidate of candidates) {
    if (!existsSync(join(candidate.dir, MCP_MODULE_MANIFEST_FILE))) continue;
    const inspection = inspectModuleDir(candidate.dir, options);
    if (!inspection.ok) return { ok: false, error: inspection.error };
    return { ok: true, info: inspection.info, source: candidate.source };
  }
  return {
    ok: false,
    error: boundaryError(
      'MCP_MODULE_NOT_INSTALLED',
      '선택 모듈(Office MCP Module)이 설치되어 있지 않습니다 — 표준 설치 경로에서 manifest.json 을 찾지 못했습니다. 압축 해제한 선택 모듈의 `node cli/office-mcp-module.mjs install` 로 설치하세요.',
      { searchedPaths, platform: options.platform ?? process.platform },
    ),
  };
}

/* ------------------------------------------------------------------------- */
/* 설치/제거 대상 경로 소유권 검증 (데이터 보존)                                  */
/* ------------------------------------------------------------------------- */

/**
 * 초설이 delta QA(`#issuecomment-8057421726`) 지적: standalone CLI 의 `runInstall`/`runUninstall` 이
 * 대상 경로의 모듈 소유 여부를 확인하지 않고 `rmSync(targetDir, {recursive:true, force:true})` 를 실행해
 * 비모듈 폴더의 무관 파일(`keep.txt`)까지 삭제했다.
 *
 * 설치·제거는 **이 선택 모듈(Office MCP Module) 소유가 확인된 경로**에서만 허용한다:
 *  - 대상 없음 / 빈 디렉터리 → 설치 허용(제거는 `NOT INSTALLED`).
 *  - 비어 있지 않은 디렉터리 → 매니페스트(`artifact=hd2lab-office-mcp-module`, `module.id=office`,
 *    스키마 유효)로 소유권이 확인될 때만 업데이트·제거 허용. 아니면 거부하고 무관 파일은 절대 건드리지 않는다.
 *  - 루트·홈 디렉터리·심볼릭 링크·파일 경로 → 거부. 손상된 설치(매니페스트 무효)의 자동 복구(`rmSync`)는 없다.
 *  - 소유 확인된 설치본 내부의 **관리 경로 구성요소(상위 디렉터리 포함)가 심볼릭 링크**이거나 realpath 가
 *    모듈 경계(`targetDir` 실제 경로) 밖이면 변경 전에 거부한다(초설이 delta QA `#issuecomment-8064955800` 후속).
 */

export const MCP_MODULE_ARTIFACT_ID = 'hd2lab-office-mcp-module';

/** 설치/제거 대상 경로 거부 코드 — 호스트 탐색 경계 코드 7종과 분리(CLI install/uninstall 전용). */
export type InstallTargetCode = 'MCP_TARGET_PATH_UNSAFE' | 'MCP_TARGET_NOT_DIRECTORY' | 'MCP_TARGET_NOT_OWNED';

export interface InstallTargetError {
  readonly code: InstallTargetCode;
  readonly message: string;
  readonly details?: Record<string, unknown>;
}

function targetError(code: InstallTargetCode, message: string, details?: Record<string, unknown>): InstallTargetError {
  return { code, message, ...(details === undefined ? {} : { details }) };
}

/* ------------------------------------------------------------------------- */
/* 관리 경로 경계 검증 — 하위 심볼릭 링크 · realpath 경계 이탈 (초설이 delta QA */
/* `#issuecomment-8064955800` 후속)                                            */
/* ------------------------------------------------------------------------- */

export interface TargetBoundaryContext {
  /** `resolve(targetDir)` — 호출자가 넘긴 대상 경로. */
  readonly targetDir: string;
  /** `realpathSync(targetDir)` — 모듈 경계의 실제 경로. */
  readonly realRootDir: string;
}

export type TargetBoundaryResult =
  | { readonly ok: true; readonly context: TargetBoundaryContext }
  | { readonly ok: false; readonly error: InstallTargetError };

/** 실경로가 root 실경로 자체이거나 그 하위인지(`..` 탈출·절대 경로 거부). */
export function isPathWithinRealRoot(realRootDir: string, candidateRealPath: string): boolean {
  const rel = relative(realRootDir, candidateRealPath);
  return rel === '' || (rel !== '..' && !rel.startsWith(`..${sep}`) && !isAbsolute(rel));
}

/**
 * targetDir(실제 디렉터리)의 실제 경계 경로를 확보한다. 대상 자체가 심볼릭 링크·비디렉터리·
 * 확인 불가(realpath 실패)면 거부한다.
 */
export function resolveTargetBoundary(targetDir: string): TargetBoundaryResult {
  const resolved = resolve(targetDir);
  let stat: ReturnType<typeof lstatSync>;
  try {
    stat = lstatSync(resolved);
  } catch (error) {
    return {
      ok: false,
      error: targetError(
        'MCP_TARGET_PATH_UNSAFE',
        '설치/제거 대상 경로의 경계를 확인하지 못했습니다 — 경로를 다시 확인하세요.',
        { targetDir: resolved, reason: 'boundary-stat-failed', cause: (error as NodeJS.ErrnoException).code ?? 'unknown' },
      ),
    };
  }
  if (stat.isSymbolicLink()) {
    return {
      ok: false,
      error: targetError(
        'MCP_TARGET_PATH_UNSAFE',
        '설치/제거 대상 경로가 심볼릭 링크입니다 — 링크 너머의 파일을 건드리지 않도록 거부합니다. 실제 디렉터리 경로를 지정하세요.',
        { targetDir: resolved, reason: 'symlink-target' },
      ),
    };
  }
  if (!stat.isDirectory()) {
    return {
      ok: false,
      error: targetError('MCP_TARGET_NOT_DIRECTORY', '설치/제거 대상 경로가 디렉터리가 아닙니다 — 파일은 건드리지 않습니다.', {
        targetDir: resolved,
        reason: 'not-a-directory',
      }),
    };
  }
  let realRootDir: string;
  try {
    realRootDir = realpathSync(resolved);
  } catch (error) {
    return {
      ok: false,
      error: targetError(
        'MCP_TARGET_PATH_UNSAFE',
        '설치/제거 대상 경로의 실제 경로를 확인하지 못했습니다 — 경로를 다시 확인하세요.',
        { targetDir: resolved, reason: 'boundary-realpath-failed', cause: (error as NodeJS.ErrnoException).code ?? 'unknown' },
      ),
    };
  }
  return { ok: true, context: { targetDir: resolved, realRootDir } };
}

export type ManagedPathCheck =
  | { readonly ok: true; readonly existed: boolean }
  | { readonly ok: false; readonly error: InstallTargetError };

/**
 * 관리 상대 경로 하나를 모듈 경계 안에서 검사한다.
 *  - targetDir 아래의 모든 경로 구성요소(상위 디렉터리 포함)를 `lstat` 으로 검사해 심볼릭 링크가 있으면 거부.
 *  - 존재하는 leaf 는 `realpath` 로 모듈 경계(`realRootDir`) 내부인지 비교한다.
 *  - lstat/realpath 오류(불확정)도 거부한다. 읽기 전용 검사이며 아무것도 변경하지 않는다.
 */
export function inspectManagedRelativePath(context: TargetBoundaryContext, relPath: string): ManagedPathCheck {
  if (!isSafeRelativePath(relPath)) {
    return {
      ok: false,
      error: targetError(
        'MCP_TARGET_PATH_UNSAFE',
        '관리 파일 경로가 안전한 상대 경로가 아닙니다 — 경계를 확인할 수 없어 거부합니다.',
        { targetDir: context.targetDir, relPath, reason: 'unsafe-relative-path' },
      ),
    };
  }
  const segments = relPath.split('/');
  let current = context.targetDir;
  for (let index = 0; index < segments.length; index += 1) {
    current = join(current, segments[index]!);
    const component = segments.slice(0, index + 1).join('/');
    let stat: ReturnType<typeof lstatSync>;
    try {
      stat = lstatSync(current);
    } catch (error) {
      const cause = (error as NodeJS.ErrnoException).code;
      if (cause === 'ENOENT') return { ok: true, existed: false };
      return {
        ok: false,
        error: targetError(
          'MCP_TARGET_PATH_UNSAFE',
          '관리 경로의 구성요소를 확인하지 못했습니다 — 경로를 다시 확인하세요.',
          { targetDir: context.targetDir, relPath, component, reason: 'component-stat-failed', cause: cause ?? 'unknown' },
        ),
      };
    }
    if (stat.isSymbolicLink()) {
      return {
        ok: false,
        error: targetError(
          'MCP_TARGET_PATH_UNSAFE',
          '관리 경로의 구성요소가 심볼릭 링크입니다 — 링크 너머의 파일을 건드리지 않도록 변경 전에 거부합니다.',
          { targetDir: context.targetDir, relPath, component, reason: 'symlink-component' },
        ),
      };
    }
    const isLeaf = index === segments.length - 1;
    if (!isLeaf && !stat.isDirectory()) {
      return {
        ok: false,
        error: targetError(
          'MCP_TARGET_PATH_UNSAFE',
          '관리 경로의 상위 구성요소가 디렉터리가 아닙니다 — 경로를 다시 확인하세요.',
          { targetDir: context.targetDir, relPath, component, reason: 'component-not-directory' },
        ),
      };
    }
    if (isLeaf) {
      let realLeaf: string;
      try {
        realLeaf = realpathSync(current);
      } catch (error) {
        return {
          ok: false,
          error: targetError(
            'MCP_TARGET_PATH_UNSAFE',
            '관리 파일의 실제 경로를 확인하지 못했습니다 — 경로를 다시 확인하세요.',
            { targetDir: context.targetDir, relPath, reason: 'realpath-failed', cause: (error as NodeJS.ErrnoException).code ?? 'unknown' },
          ),
        };
      }
      if (!isPathWithinRealRoot(context.realRootDir, realLeaf)) {
        return {
          ok: false,
          error: targetError(
            'MCP_TARGET_PATH_UNSAFE',
            '관리 파일의 실제 경로가 모듈 디렉터리 경계 밖입니다 — 링크 너머의 파일을 건드리지 않도록 변경 전에 거부합니다.',
            {
              targetDir: context.targetDir,
              relPath,
              reason: 'boundary-escape',
              realRootDir: context.realRootDir,
              realPath: realLeaf,
            },
          ),
        };
      }
      return { ok: true, existed: true };
    }
  }
  return { ok: true, existed: false };
}

/**
 * 소유 확인된 대상의 모든 관리 경로(`manifest.json` · `local.json` · 매니페스트 files)를 경계 검증한다.
 * 문제없으면 null, 있으면 변경 전에 거부할 `MCP_TARGET_PATH_UNSAFE` 오류.
 */
export function validateManagedPathsBoundary(
  targetDir: string,
  managedFiles: readonly string[],
): InstallTargetError | null {
  const boundary = resolveTargetBoundary(targetDir);
  if (!boundary.ok) return boundary.error;
  for (const relPath of managedFiles) {
    const checked = inspectManagedRelativePath(boundary.context, relPath);
    if (!checked.ok) return checked.error;
  }
  return null;
}

export type InstallTargetInspection =
  | { readonly kind: 'absent' }
  | { readonly kind: 'empty' }
  | { readonly kind: 'owned'; readonly manifest: McpModuleManifest; readonly managedFiles: readonly string[] }
  | { readonly kind: 'rejected'; readonly error: InstallTargetError };

/** 이 모듈이 소유한다고 기록하는 파일 상대 경로 — 매니페스트 파일 목록 + `manifest.json` + `local.json`. */
export function moduleManagedRelativePaths(manifest: McpModuleManifest): string[] {
  const paths = [MCP_MODULE_MANIFEST_FILE, MCP_MODULE_LOCAL_CONFIG_FILE, ...manifest.files.map((file) => file.path)];
  return [...new Set(paths)];
}

/** 매니페스트가 이 선택 모듈(Office MCP Module)의 것인지. */
export function isModuleOwnedManifest(manifest: McpModuleManifest): boolean {
  return manifest.artifact === MCP_MODULE_ARTIFACT_ID && manifest.module.id === 'office';
}

/**
 * 설치/제거 대상 경로를 검사한다: 경로 안전성 → 존재/디렉터리 여부 → 비어 있음 → 매니페스트 소유권.
 * 쓰기·삭제는 하지 않는다(읽기 전용 검사).
 */
export function inspectInstallTarget(targetDir: string): InstallTargetInspection {
  const resolved = resolve(targetDir);
  const root = parse(resolved).root;
  if (resolved === root) {
    return {
      kind: 'rejected',
      error: targetError(
        'MCP_TARGET_PATH_UNSAFE',
        '설치/제거 대상 경로가 파일 시스템 루트입니다 — 선택 모듈 전용 디렉터리(예: <app_data_dir>/mcp-module)를 지정하세요.',
        { targetDir: resolved, reason: 'filesystem-root' },
      ),
    };
  }
  let home = '';
  try {
    home = homedir();
  } catch {
    home = '';
  }
  if (home !== '' && resolve(home) === resolved) {
    return {
      kind: 'rejected',
      error: targetError(
        'MCP_TARGET_PATH_UNSAFE',
        '설치/제거 대상 경로가 홈 디렉터리 자체입니다 — 선택 모듈 전용 디렉터리(예: <app_data_dir>/mcp-module)를 지정하세요.',
        { targetDir: resolved, reason: 'home-directory' },
      ),
    };
  }

  let stat: ReturnType<typeof lstatSync>;
  try {
    stat = lstatSync(resolved);
  } catch (error) {
    const cause = (error as NodeJS.ErrnoException).code;
    if (cause === 'ENOENT' || cause === 'ENOTDIR') return { kind: 'absent' };
    return {
      kind: 'rejected',
      error: targetError(
        'MCP_TARGET_PATH_UNSAFE',
        '설치/제거 대상 경로를 확인하지 못했습니다 — 경로를 다시 확인하세요.',
        { targetDir: resolved, reason: 'stat-failed', cause: cause ?? 'unknown' },
      ),
    };
  }
  if (stat.isSymbolicLink()) {
    return {
      kind: 'rejected',
      error: targetError(
        'MCP_TARGET_PATH_UNSAFE',
        '설치/제거 대상 경로가 심볼릭 링크입니다 — 링크 너머의 파일을 건드리지 않도록 거부합니다. 실제 디렉터리 경로를 지정하세요.',
        { targetDir: resolved, reason: 'symlink-target' },
      ),
    };
  }
  if (!stat.isDirectory()) {
    return {
      kind: 'rejected',
      error: targetError(
        'MCP_TARGET_NOT_DIRECTORY',
        '설치/제거 대상 경로가 디렉터리가 아닙니다 — 파일은 건드리지 않습니다.',
        { targetDir: resolved, reason: 'not-a-directory' },
      ),
    };
  }

  let entries: string[];
  try {
    entries = readdirSync(resolved);
  } catch (error) {
    return {
      kind: 'rejected',
      error: targetError(
        'MCP_TARGET_PATH_UNSAFE',
        '설치/제거 대상 디렉터리를 읽지 못했습니다 — 권한과 경로를 확인하세요.',
        { targetDir: resolved, reason: 'unreadable-directory', cause: (error as NodeJS.ErrnoException).code ?? 'unknown' },
      ),
    };
  }
  if (entries.length === 0) return { kind: 'empty' };

  const manifestResult = readModuleManifest(resolved);
  if (!manifestResult.ok) {
    const manifestExists = existsSync(join(resolved, MCP_MODULE_MANIFEST_FILE));
    return {
      kind: 'rejected',
      error: targetError(
        'MCP_TARGET_NOT_OWNED',
        manifestExists
          ? '대상 디렉터리의 manifest.json 이 이 선택 모듈(Office MCP Module) 설치본으로 확인되지 않습니다 — 자동 복구·삭제 없이 거부합니다. 무관한 파일은 보존됩니다.'
          : '대상 디렉터리가 비어 있지 않고 이 선택 모듈(Office MCP Module) 설치본이 아닙니다 — 무관한 파일은 삭제하지 않습니다. 빈 디렉터리나 전용 경로를 지정하세요.',
        { targetDir: resolved, reason: manifestExists ? 'manifest-invalid' : 'manifest-missing' },
      ),
    };
  }
  const manifest = manifestResult.manifest;
  if (!isModuleOwnedManifest(manifest)) {
    return {
      kind: 'rejected',
      error: targetError(
        'MCP_TARGET_NOT_OWNED',
        '대상 디렉터리의 manifest.json 이 이 선택 모듈(Office MCP Module)의 것이 아닙니다 — 무관한 파일은 삭제하지 않습니다.',
        { targetDir: resolved, reason: 'foreign-manifest', artifact: manifest.artifact, moduleId: manifest.module.id },
      ),
    };
  }
  const managedFiles = moduleManagedRelativePaths(manifest);
  // 소유 확인된 설치본 내부의 관리 경로 구성요소(상위 디렉터리 포함) 심볼릭 링크·realpath 경계 이탈을
  // 변경 전에 검사한다(초설이 delta QA `#issuecomment-8064955800`).
  const boundaryError = validateManagedPathsBoundary(resolved, managedFiles);
  if (boundaryError !== null) {
    return { kind: 'rejected', error: boundaryError };
  }
  return { kind: 'owned', manifest, managedFiles };
}

/** 설치 경계 코드인지(UI 가 호스트 경계 오류로 표시). */
export function isInstallBoundaryCode(code: string): code is InstallBoundaryCode {
  return (INSTALL_BOUNDARY_CODES as readonly string[]).includes(code);
}
