/**
 * R2.0 P1-1 잔여 교정 — **설치 가능한 제품 경계** 실제 배포 아티팩트 통합 테스트.
 *
 *  1) `npm run pack:mcp-module`(스크립트) → 독립 번들(host 2개 + 독립 실행 CLI + manifest.json)
 *     + `hd2lab-office-mcp-module-2.0.0.tar.gz`(+ `.sha256`)
 *  2) 아카이브를 소스 checkout **외부** 격리 디렉터리에 압축 해제 → repo/`tsx`/`npm` 없이
 *     **`node` 단독** CLI(`cli/office-mcp-module.mjs install`)로 설치
 *     (HOME/XDG_DATA_HOME/APPDATA 분리, `PKPILOT_MCP_HOST_SCRIPT`·`MCPILOT_DIR` 미설정)
 *  3) 기본 탐색 경로(`<app_data_dir>/mcp-module`)로 발견 → 설치된 번들만으로
 *     호스트 기동 → 모듈 등록(ACTIVE·124도구) → 연결 → 정지 → 재기동 → 연결 → 종료
 *  4) 미설치 · SDK 누락/비호환(MCP_SDK_MISSING / MCP_SDK_INCOMPATIBLE) · 파일 손상(MCP_MODULE_CORRUPT)을
 *     CLI/설치된 호스트가 구조화 코드 + 한국어 메시지로 반환
 *  5) CLI `uninstall` → 미설치 상태 복귀
 *
 * frozen MCPilot0001 체크아웃이 없으면(MCPILOT_DIR 미설정·`../MCPilot0001` 없음) skip 한다
 * (기존 P1-1 통합 테스트와 같은 규칙 — CI 에는 없다).
 */

import { spawn, spawnSync, type ChildProcessWithoutNullStreams } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { createInterface } from 'node:readline';
import { fileURLToPath } from 'node:url';

import { afterAll, beforeAll, describe, expect, it } from 'vitest';

import {
  discoverInstalledModule,
  inspectModuleDir,
  resolveAppDataDir,
  type InstalledModuleInfo,
} from '../../apps/desktop/host/install-boundary';

const repoRoot = resolve(fileURLToPath(new URL('../..', import.meta.url)));
const mcpilotDir = process.env['MCPILOT_DIR'] ?? resolve(repoRoot, '../MCPilot0001');
const available = existsSync(join(mcpilotDir, 'packages/core/dist/index.js'));
const tsxCli = join(repoRoot, 'node_modules/tsx/dist/cli.mjs');
const installerScript = join(repoRoot, 'scripts/office-mcp-module-installer.ts');
const MODULE_DIR_NAME = 'hd2lab-office-mcp-module-2.0.0';

let root = '';
let outDir = '';
let bundleDir = '';
let archivePath = '';
let extractRoot = '';
let cliPath = '';

/** 소스 checkout 과 분리된 환경 — PKPILOT_MCP_HOST_SCRIPT · MCPILOT_DIR 없음. */
function envUnder(name: string, extra: Record<string, string> = {}): NodeJS.ProcessEnv {
  const base = join(root, name);
  return {
    PATH: process.env['PATH'] ?? '',
    HOME: join(base, 'home'),
    XDG_DATA_HOME: join(base, 'xdg'),
    APPDATA: join(base, 'appdata'),
    USERPROFILE: join(base, 'winhome'),
    ...extra,
  };
}

interface CliResult {
  readonly status: number | null;
  readonly stdout: string;
  readonly stderr: string;
}

/** 배포 아카이브의 standalone CLI 를 **node 단독**으로 실행한다(cwd = 격리 압축해제 디렉터리). */
function runCli(args: readonly string[], env: NodeJS.ProcessEnv): CliResult {
  const result = spawnSync(process.execPath, [cliPath, ...args], {
    cwd: extractRoot,
    env,
    encoding: 'utf8',
  });
  return { status: result.status, stdout: result.stdout ?? '', stderr: result.stderr ?? '' };
}

/** 개발용 pack 스크립트 실행(빌드 단계에서만 tsx 사용). */
function runPack(args: readonly string[]): void {
  const result = spawnSync(process.execPath, [tsxCli, installerScript, ...args], {
    cwd: repoRoot,
    env: { PATH: process.env['PATH'] ?? '' },
    encoding: 'utf8',
  });
  if (result.status !== 0) throw new Error(`pack failed: ${result.stderr ?? ''}`);
}

function targetDirFor(env: NodeJS.ProcessEnv): string {
  const appData = resolveAppDataDir({ platform: process.platform, env });
  if (appData === null) throw new Error('app data dir not resolvable in test env');
  return join(appData, 'mcp-module');
}

interface RpcResponse {
  readonly id?: number;
  readonly result?: unknown;
  readonly error?: { readonly code?: string; readonly message?: string; readonly details?: Record<string, unknown> };
}

class HostRpc {
  readonly child: ChildProcessWithoutNullStreams;
  readonly #pending = new Map<number, { resolve: (value: unknown) => void; reject: (cause: unknown) => void }>();
  #nextId = 1;
  stderr = '';

  constructor(command: string, args: readonly string[], env: NodeJS.ProcessEnv) {
    this.child = spawn(command, args, { cwd: root, env, stdio: ['pipe', 'pipe', 'pipe'] });
    this.child.stderr.on('data', (chunk: Buffer) => {
      this.stderr += chunk.toString('utf8');
    });
    createInterface({ input: this.child.stdout, crlfDelay: Infinity }).on('line', (line) => {
      const trimmed = line.trim();
      if (trimmed === '') return;
      let message: RpcResponse;
      try {
        message = JSON.parse(trimmed) as RpcResponse;
      } catch {
        return;
      }
      if (typeof message.id === 'number' && this.#pending.has(message.id)) {
        const waiter = this.#pending.get(message.id)!;
        this.#pending.delete(message.id);
        if (message.error !== undefined) waiter.reject(message.error);
        else waiter.resolve(message.result);
      }
    });
  }

  request(method: string, params: unknown = null): Promise<unknown> {
    const id = this.#nextId++;
    return new Promise((resolveRequest, rejectRequest) => {
      const timer = setTimeout(() => {
        if (this.#pending.has(id)) {
          this.#pending.delete(id);
          rejectRequest(new Error(`host request timeout: ${method}\n${this.stderr.slice(-2000)}`));
        }
      }, 90_000);
      this.#pending.set(id, {
        resolve: (value) => {
          clearTimeout(timer);
          resolveRequest(value);
        },
        reject: (cause) => {
          clearTimeout(timer);
          rejectRequest(cause);
        },
      });
      this.child.stdin.write(`${JSON.stringify({ id, method, params })}\n`);
    });
  }

  async close(): Promise<void> {
    try {
      this.child.stdin.end();
    } catch {
      /* ignore */
    }
    await new Promise<void>((resolveExit) => {
      if (this.child.exitCode !== null) return resolveExit();
      const timer = setTimeout(() => {
        this.child.kill('SIGKILL');
        resolveExit();
      }, 2_000);
      this.child.once('exit', () => {
        clearTimeout(timer);
        resolveExit();
      });
    });
  }
}

function statusOf(value: unknown): {
  module: { state: string; toolCount: number; version: string };
  connection: { state: string; generation: number | null };
  server: { state: string; pid: number | null; transport: string };
} {
  return value as {
    module: { state: string; toolCount: number; version: string };
    connection: { state: string; generation: number | null };
    server: { state: string; pid: number | null; transport: string };
  };
}

describe.skipIf(!available)('R2.0 설치 경계 — 독립 배포 아카이브(격리 압축해제 · node 단독 CLI · 기본 탐색 경로)', () => {
  beforeAll(() => {
    root = mkdtempSync(join(tmpdir(), 'pk26-ib-artifact-'));
    outDir = join(root, 'pack-out');
    runPack(['pack', '--out', outDir]);
    bundleDir = join(outDir, MODULE_DIR_NAME);
    archivePath = join(outDir, `${MODULE_DIR_NAME}.tar.gz`);
    extractRoot = join(root, 'extract');
    mkdirSync(extractRoot, { recursive: true });
    const extracted = spawnSync('tar', ['-xzf', archivePath, '-C', extractRoot], { encoding: 'utf8' });
    if (extracted.status !== 0) throw new Error(`tar extract failed: ${extracted.stderr ?? ''}`);
    cliPath = join(extractRoot, MODULE_DIR_NAME, 'cli', 'office-mcp-module.mjs');
  });

  afterAll(() => {
    if (root !== '') rmSync(root, { recursive: true, force: true });
  });

  it('pack 은 host 2개 + 독립 실행 CLI + manifest.json + tar.gz 를 만들고 private SDK 원본을 복사하지 않는다', () => {
    expect(readdirSync(bundleDir).sort()).toEqual(['cli', 'host', 'manifest.json']);
    expect(readdirSync(join(bundleDir, 'host')).sort()).toEqual([
      'office-mcp-host.mjs',
      'office-mcp-server-child.mjs',
    ]);
    expect(readdirSync(join(bundleDir, 'cli'))).toEqual(['office-mcp-module.mjs']);
    expect(existsSync(archivePath)).toBe(true);
    expect(existsSync(`${archivePath}.sha256`)).toBe(true);

    const manifest = JSON.parse(readFileSync(join(bundleDir, 'manifest.json'), 'utf8')) as {
      module: { id: string; version: string; toolCount: number; toolListDigest: string };
      entryPoint: string;
      childEntryPoint: string;
      files: Array<{ path: string; sha256: string }>;
      runtime: { node: string };
      frozenSdk: { name: string; compatibleRange: string; requiredEntries: string[] };
    };
    expect(manifest.module).toMatchObject({ id: 'office', version: '2.0.0', toolCount: 124 });
    expect(manifest.module.toolListDigest).toBe('3e1a1373ac237578fe9afdb515e6fe841f132dab6703ec83ff613d2397ed108a');
    expect(manifest.entryPoint).toBe('host/office-mcp-host.mjs');
    expect(manifest.childEntryPoint).toBe('host/office-mcp-server-child.mjs');
    expect(manifest.runtime.node).toBe('>=20.19.0');
    expect(manifest.frozenSdk.compatibleRange).toBe('>=0.1.0-alpha <0.2.0');
    expect(manifest.files.map((file) => file.path)).toEqual([
      'cli/office-mcp-module.mjs',
      'host/office-mcp-host.mjs',
      'host/office-mcp-server-child.mjs',
    ]);
    // 번들 텍스트에 private SDK 체크아웃 경로가 박혀 있지 않다.
    for (const file of manifest.files) {
      expect(file.sha256).toMatch(/^[0-9a-f]{64}$/);
      expect(readFileSync(join(bundleDir, file.path), 'utf8')).not.toContain(mcpilotDir);
    }
  }, 120_000);

  it('아카이브 격리 압축해제 → node 단독 CLI install → verify → 기본 탐색 경로로 기동·연결·정지·재기동 → uninstall', async () => {
    const env = envUnder('good');
    // cwd(압축해제 디렉터리) 밖의 타깃을 쓰지 않는다 — --bundle 없이 CLI 옆 모듈 번들을 사용한다.
    const installed = runCli(['install', '--sdk', mcpilotDir], env);
    expect(installed.status, installed.stderr).toBe(0);
    expect(installed.stdout).toContain('INSTALLED hd2lab-office-mcp-module');
    expect(installed.stdout).toContain(mcpilotDir);

    // 기본 탐색 경로(환경 변수 override 없음)로 발견한다.
    const discovery = discoverInstalledModule({ platform: process.platform, env, resourceDir: null });
    expect(discovery.ok).toBe(true);
    if (!discovery.ok) return;
    const info: InstalledModuleInfo = discovery.info;
    expect(discovery.source).toBe('user-install');
    expect(info.moduleDir).toBe(targetDirFor(env));
    expect(info.moduleDir.startsWith(root)).toBe(true);
    expect(info.moduleDir.startsWith(repoRoot)).toBe(false);
    expect(info.entryPoint).toBe(join(info.moduleDir, 'host', 'office-mcp-host.mjs'));
    expect(existsSync(join(info.moduleDir, 'cli', 'office-mcp-module.mjs'))).toBe(true);
    expect(info.frozenSdkDir).toBe(mcpilotDir);
    expect(info.manifest.module.toolCount).toBe(124);

    // node 단독 CLI verify 도 같은 설치를 OK 로 본다.
    const verified = runCli(['verify'], env);
    expect(verified.status, verified.stderr).toBe(0);
    expect(verified.stdout).toContain('VERIFY OK hd2lab-office-mcp-module');

    // 설치된 번들만으로(소스 checkout·tsx 없이) 호스트 기동 → 등록 → 연결 → 정지 → 재기동 → 연결.
    const rpc = new HostRpc(
      process.execPath,
      [info.entryPoint, '--module-dir', info.moduleDir, '--mcpilot-dir', info.frozenSdkDir],
      env,
    );
    try {
      const initial = statusOf(await rpc.request('status'));
      expect(initial.module.state).toBe('NOT_REGISTERED');
      expect(initial.server.state).toBe('stopped');
      expect(initial.connection.state).toBe('disconnected');

      const registered = statusOf(await rpc.request('registerModule'));
      expect(registered.module.state).toBe('ACTIVE');
      expect(registered.module.version).toBe('2.0.0');
      expect(registered.module.toolCount).toBe(124);
      expect(registered.server.state).toBe('running');
      expect(registered.server.transport).toBe('stdio');
      expect(typeof registered.server.pid).toBe('number');

      const connected = statusOf(await rpc.request('connect'));
      expect(connected.connection.state).toBe('connected');
      expect(connected.connection.generation).toBe(1);

      const stopped = statusOf(await rpc.request('stop'));
      expect(stopped.module.state).toBe('DETACHED');
      expect(stopped.server.state).toBe('stopped');
      expect(stopped.connection.state).toBe('disconnected');

      const restarted = statusOf(await rpc.request('start'));
      expect(restarted.module.state).toBe('ACTIVE');
      expect(restarted.module.toolCount).toBe(124);
      expect(restarted.server.state).toBe('running');
      expect(typeof restarted.server.pid).toBe('number');

      const reconnected = statusOf(await rpc.request('connect'));
      expect(reconnected.connection.state).toBe('connected');
      expect(reconnected.connection.generation).toBe(1);

      expect(await rpc.request('shutdown')).toEqual({ ok: true });
    } finally {
      await rpc.close();
    }

    // 제거(node 단독 CLI) → 미설치 상태 코드.
    const removed = runCli(['uninstall'], env);
    expect(removed.status, removed.stderr).toBe(0);
    expect(removed.stdout).toContain('UNINSTALLED hd2lab-office-mcp-module');
    const afterRemove = discoverInstalledModule({ platform: process.platform, env, resourceDir: null });
    expect(afterRemove.ok).toBe(false);
    if (!afterRemove.ok) {
      expect(afterRemove.error.code).toBe('MCP_MODULE_NOT_INSTALLED');
      expect(afterRemove.error.message).toContain('설치되어 있지 않습니다');
    }
    expect(runCli(['verify'], env).stderr).toContain('MCP_MODULE_NOT_INSTALLED');
  }, 240_000);

  it('SDK 경로를 기록하지 않고 설치하면 MCP_SDK_MISSING — 설치된 호스트가 구조화 오류로 답한다', async () => {
    const env = envUnder('nosdk');
    const output = runCli(['install'], env);
    expect(output.status, output.stderr).toBe(0);
    expect(output.stdout).toContain('MCP_SDK_MISSING');

    const discovery = discoverInstalledModule({ platform: process.platform, env, resourceDir: null });
    expect(discovery.ok).toBe(false);
    if (!discovery.ok) {
      expect(discovery.error.code).toBe('MCP_SDK_MISSING');
      expect(discovery.error.details).toMatchObject({ reason: 'sdk-path-unset' });
    }

    const verify = runCli(['verify'], env);
    expect(verify.status).toBe(1);
    expect(verify.stderr).toContain('MCP_SDK_MISSING');

    // 설치된 호스트를 직접 띄워도(환경 변수 없음) 같은 코드를 돌려준다 — 거짓 기동 없음.
    const target = targetDirFor(env);
    const hostEntry = join(target, 'host', 'office-mcp-host.mjs');
    const rpc = new HostRpc(process.execPath, [hostEntry, '--module-dir', target], env);
    try {
      await expect(rpc.request('status')).rejects.toMatchObject({
        code: 'MCP_SDK_MISSING',
        recoverable: true,
        documentUnchanged: true,
        details: { reason: 'sdk-path-unset' },
      });
      expect(await rpc.request('shutdown')).toEqual({ ok: true });
    } finally {
      await rpc.close();
    }
  }, 120_000);

  it('SDK 버전 비호환은 설치 거부(MCP_SDK_INCOMPATIBLE) · 파일 변조는 MCP_MODULE_CORRUPT', async () => {
    // 호환 범위 밖 SDK(0.2.0) — 번들 매니페스트가 요구하는 엔트리를 모두 갖춘 가짜 체크아웃.
    const bundleManifest = JSON.parse(readFileSync(join(bundleDir, 'manifest.json'), 'utf8')) as {
      frozenSdk: { requiredEntries: string[] };
    };
    const fakeSdk = join(root, 'sdk-0.2.0');
    for (const relativeEntry of bundleManifest.frozenSdk.requiredEntries) {
      const destination = join(fakeSdk, relativeEntry);
      mkdirSync(dirname(destination), { recursive: true });
      if (relativeEntry === 'packages/core/package.json') {
        writeFileSync(destination, JSON.stringify({ name: '@mcpilot/core', version: '0.2.0' }), 'utf8');
      } else {
        writeFileSync(destination, 'export {};\n', 'utf8');
      }
    }

    const incompatibleEnv = envUnder('incompatible');
    const rejected = runCli(['install', '--sdk', fakeSdk], incompatibleEnv);
    expect(rejected.status).toBe(1);
    expect(rejected.stderr).toContain('MCP_SDK_INCOMPATIBLE');
    expect(existsSync(targetDirFor(incompatibleEnv))).toBe(false);

    // 좋은 설치본을 설치해 변조·SDK 비호환을 만든다.
    const env = envUnder('corrupt');
    expect(runCli(['install', '--sdk', mcpilotDir], env).status).toBe(0);
    const target = targetDirFor(env);

    // 1) 파일 변조 → 검사기는 MCP_MODULE_CORRUPT, 호스트도 요청마다 MCP_MODULE_CORRUPT.
    const tamperedChild = join(target, 'host', 'office-mcp-server-child.mjs');
    writeFileSync(tamperedChild, `${readFileSync(tamperedChild, 'utf8')}\n// tampered\n`, 'utf8');
    const tamperedVerify = runCli(['verify'], env);
    expect(tamperedVerify.status).toBe(1);
    expect(tamperedVerify.stderr).toContain('MCP_MODULE_CORRUPT');
    const tamperedInspection = inspectModuleDir(target, { env });
    expect(tamperedInspection.ok).toBe(false);
    if (!tamperedInspection.ok) {
      expect(tamperedInspection.error.code).toBe('MCP_MODULE_CORRUPT');
      expect(tamperedInspection.error.details).toMatchObject({ reason: 'size-mismatch' });
    }
    const hostEntry = join(target, 'host', 'office-mcp-host.mjs');
    const rpc = new HostRpc(process.execPath, [hostEntry, '--module-dir', target], env);
    try {
      await expect(rpc.request('status')).rejects.toMatchObject({
        code: 'MCP_MODULE_CORRUPT',
        details: { reason: 'size-mismatch' },
      });
      expect(await rpc.request('shutdown')).toEqual({ ok: true });
    } finally {
      await rpc.close();
    }

    // 2) SDK 비호환(local.json 이 0.2.0 SDK 를 가리킴) → 검사기·호스트 모두 MCP_SDK_INCOMPATIBLE.
    expect(runCli(['install', '--sdk', mcpilotDir], env).status).toBe(0);
    writeFileSync(join(target, 'local.json'), JSON.stringify({ frozenSdkDir: fakeSdk }), 'utf8');
    const incompatibleVerify = runCli(['verify'], env);
    expect(incompatibleVerify.status).toBe(1);
    expect(incompatibleVerify.stderr).toContain('MCP_SDK_INCOMPATIBLE');
    const incompatibleInspection = inspectModuleDir(target, { env });
    expect(incompatibleInspection.ok).toBe(false);
    if (!incompatibleInspection.ok) {
      expect(incompatibleInspection.error.code).toBe('MCP_SDK_INCOMPATIBLE');
      expect(incompatibleInspection.error.details).toMatchObject({ actualVersion: '0.2.0' });
    }
    const rpc2 = new HostRpc(process.execPath, [hostEntry, '--module-dir', target], env);
    try {
      await expect(rpc2.request('status')).rejects.toMatchObject({
        code: 'MCP_SDK_INCOMPATIBLE',
        details: { actualVersion: '0.2.0' },
      });
    } finally {
      await rpc2.close();
    }
  }, 240_000);
});
