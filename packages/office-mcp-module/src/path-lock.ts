/**
 * R2.0 Office MCP Module — 대상 파일 경로 직렬화 락 (REV01 P1-2 · P1-3 교정).
 *
 * 같은 실제 대상 파일(canonical path)에 대한 create/save 임계 구역을 두 겹으로 직렬화한다:
 *  1) 프로세스 내 FIFO 뮤텍스 — 모듈 인스턴스·세션과 무관하게 프로세스 전역 키로 직렬화한다.
 *  2) 프로세스 간 advisory lockfile — `O_CREAT | O_EXCL`(`wx`)로 OS 임시 디렉터리에 만든다.
 *     소유자(pid)가 죽었거나 오래된 stale 락은 회수하고, 정상 락은 기다린다(시간 초과 시 `LOCK_TIMEOUT`).
 *
 * 락 파일은 사용자 workspace가 아니라 OS 임시 디렉터리에 둔다(workspace에 부산물을 남기지 않는다).
 * 락은 `create`/`save`의 '검사 → 쓰기 → 원자적 commit → 상태 갱신' 구간에만 잡고 즉시 푼다.
 */

import { createHash, randomUUID } from 'node:crypto';
import { link, mkdir, open, readFile, realpath, rename, stat, unlink } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { basename, dirname, join } from 'node:path';

export const OFFICE_LOCK_DIR = join(tmpdir(), 'pkpilot0026-office-mcp-locks');

/** 락 대기가 이 시간을 넘으면 `LOCK_TIMEOUT` 오류로 실패한다(문서 무변경). */
export const OFFICE_LOCK_WAIT_MS = 30_000;
/** 소유 pid가 살아 있어도 이 시간을 넘긴 락은 stale로 회수한다(비정상 종료·pid 재사용 대비). */
export const OFFICE_LOCK_STALE_MS = 120_000;

interface LockPayload {
  pid: number;
  token: string;
  acquiredAt: number;
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => {
    setTimeout(resolve, ms);
  });
}

function errnoCode(error: unknown): string | undefined {
  return (error as NodeJS.ErrnoException | undefined)?.code;
}

/**
 * 정규화된 실제 대상 경로(락 키).
 *  - 존재하는 파일: `realpath`(대소문자·링크 별칭 정규화)
 *  - 새로 만들 파일: 존재하는 부모 디렉터리의 `realpath` + 파일 이름
 *  - macOS/Windows(대소문자 비구분 파일시스템)에서는 소문자로 정규화해 같은 파일이 다른 키가 되지 않게 한다.
 */
export async function canonicalLockKey(absolutePath: string, exists: boolean): Promise<string> {
  let canonical: string;
  if (exists) {
    try {
      canonical = await realpath(absolutePath);
    } catch {
      const parent = await realpath(dirname(absolutePath)).catch(() => dirname(absolutePath));
      canonical = join(parent, basename(absolutePath));
    }
  } else {
    const parent = await realpath(dirname(absolutePath)).catch(() => dirname(absolutePath));
    canonical = join(parent, basename(absolutePath));
  }
  return process.platform === 'darwin' || process.platform === 'win32' ? canonical.toLowerCase() : canonical;
}

/** 락 키에 대응하는 lockfile 경로(키 해시 기반, OS 임시 디렉터리). */
export function lockFilePathFor(key: string): string {
  const digest = createHash('sha256').update(key).digest('hex').slice(0, 40);
  return join(OFFICE_LOCK_DIR, `${digest}.lock`);
}

/* ------------------------------------------------------------------------- */
/* 1) 프로세스 내 FIFO 뮤텍스                                                */
/* ------------------------------------------------------------------------- */

const inProcessQueues = new Map<string, Promise<void>>();

async function acquireInProcess(key: string): Promise<() => void> {
  const previous = inProcessQueues.get(key) ?? Promise.resolve();
  let openGate!: () => void;
  const gate = new Promise<void>((resolve) => {
    openGate = resolve;
  });
  const tail = previous.then(() => gate);
  inProcessQueues.set(key, tail);
  await previous;
  let released = false;
  return () => {
    if (released) return;
    released = true;
    openGate();
    if (inProcessQueues.get(key) === tail) inProcessQueues.delete(key);
  };
}

/* ------------------------------------------------------------------------- */
/* 2) 프로세스 간 advisory lockfile                                           */
/* ------------------------------------------------------------------------- */

function isPidAlive(pid: number): boolean {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    return errnoCode(error) === 'EPERM';
  }
}

async function tryCreateLockFile(lockPath: string, token: string): Promise<boolean> {
  let handle;
  try {
    handle = await open(lockPath, 'wx');
  } catch (error) {
    if (errnoCode(error) === 'EEXIST') return false;
    throw error;
  }
  const payload: LockPayload = { pid: process.pid, token, acquiredAt: Date.now() };
  try {
    await handle.writeFile(JSON.stringify(payload), 'utf8');
    await handle.sync().catch(() => undefined);
  } catch (error) {
    await handle.close().catch(() => undefined);
    await unlink(lockPath).catch(() => undefined);
    throw error;
  }
  await handle.close().catch(() => undefined);
  return true;
}

/**
 * stale 락(소유 pid 사망 또는 장시간 경과)을 회수한다.
 * 회수는 원자적 rename으로 격리한 뒤, 우리가 읽었던 내용과 같은지 대조한다.
 * 그 사이 다른 프로세스가 새 락을 잡았으면(내용이 다름) `link`로 되돌려 놓는다(덮어쓰지 않음).
 */
async function reclaimIfStale(lockPath: string, staleMs: number): Promise<void> {
  let raw: string;
  let mtimeMs: number;
  try {
    const [text, info] = await Promise.all([readFile(lockPath, 'utf8'), stat(lockPath)]);
    raw = text;
    mtimeMs = info.mtimeMs;
  } catch {
    return;
  }
  let payload: LockPayload | null = null;
  try {
    const parsed = JSON.parse(raw) as Partial<LockPayload> | null;
    if (parsed && typeof parsed.pid === 'number') {
      payload = { pid: parsed.pid, token: String(parsed.token ?? ''), acquiredAt: Number(parsed.acquiredAt ?? 0) };
    }
  } catch {
    payload = null;
  }
  const age = Date.now() - mtimeMs;
  const stale = payload ? !isPidAlive(payload.pid) || age > staleMs : age > Math.min(2_000, staleMs);
  if (!stale) return;

  const quarantine = `${lockPath}.stale-${randomUUID()}`;
  try {
    await rename(lockPath, quarantine);
  } catch {
    return;
  }
  try {
    const moved = await readFile(quarantine, 'utf8');
    if (moved !== raw) {
      // 새 락을 잘못 옮겼다 — 원위치에 되돌린다(그 사이 또 누가 잡았으면 덮어쓰지 않는다).
      await link(quarantine, lockPath).catch(() => undefined);
      await unlink(quarantine).catch(() => undefined);
      return;
    }
  } catch {
    // 내용을 읽지 못하면 그대로 회수한다.
  }
  await unlink(quarantine).catch(() => undefined);
}

async function releaseLockFile(lockPath: string, token: string): Promise<void> {
  try {
    const raw = await readFile(lockPath, 'utf8');
    const parsed = JSON.parse(raw) as Partial<LockPayload> | null;
    if (parsed?.token !== token) return; // 우리 락이 아니다 — 건드리지 않는다.
  } catch {
    return;
  }
  await unlink(lockPath).catch(() => undefined);
}

async function acquireFileLock(key: string, options: PathLockOptions): Promise<() => Promise<void>> {
  await mkdir(OFFICE_LOCK_DIR, { recursive: true });
  const lockPath = lockFilePathFor(key);
  const token = randomUUID();
  const waitMs = options.waitMs ?? OFFICE_LOCK_WAIT_MS;
  const staleMs = options.staleMs ?? OFFICE_LOCK_STALE_MS;
  const deadline = Date.now() + waitMs;
  for (;;) {
    if (await tryCreateLockFile(lockPath, token)) {
      return () => releaseLockFile(lockPath, token);
    }
    await reclaimIfStale(lockPath, staleMs);
    if (Date.now() >= deadline) {
      const error = new Error(`Timed out waiting for the file lock (${lockPath})`) as NodeJS.ErrnoException;
      error.code = 'LOCK_TIMEOUT';
      throw error;
    }
    await sleep(4 + Math.floor(Math.random() * 12));
  }
}

/* ------------------------------------------------------------------------- */
/* 공개 API                                                                   */
/* ------------------------------------------------------------------------- */

export interface PathLockOptions {
  /** 락 대기 상한(ms). 기본 `OFFICE_LOCK_WAIT_MS`. */
  waitMs?: number;
  /** 소유 pid가 살아 있어도 stale로 회수할 나이(ms). 기본 `OFFICE_LOCK_STALE_MS`. */
  staleMs?: number;
}

/**
 * 정규화된 대상 경로 키에 대해 프로세스 내 뮤텍스 + 프로세스 간 lockfile을 잡고 `fn`을 실행한다.
 * `fn`이 끝나면(성공·실패 무관) 락을 푼다. 대기 시간 초과 시 `code: 'LOCK_TIMEOUT'` 오류를 던진다.
 */
export async function withPathLock<T>(key: string, fn: () => Promise<T>, options: PathLockOptions = {}): Promise<T> {
  const releaseInProcess = await acquireInProcess(key);
  try {
    const releaseFile = await acquireFileLock(key, options);
    try {
      return await fn();
    } finally {
      await releaseFile();
    }
  } finally {
    releaseInProcess();
  }
}
