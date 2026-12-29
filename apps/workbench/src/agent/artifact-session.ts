/**
 * 멀티 아티팩트 세션 공유 스토어 (`hd2-office-api` + `DocumentHostRef`).
 *
 * `Explorer`(왼쪽 사이드바/모바일 드로어)와 `AgentDock`(우측 하단 에이전트 창)이
 * 동일한 `sessionId`·아티팩트 목록·4초 폴링 타이머를 공유하도록 단일 외부 스토어로 관리한다.
 * `hostRef`가 없거나(`/hd2-office-api/` 비활성) 오프라인 환경에서는 네트워크 호출 없이 조용히 비활성화된다.
 */
import { useEffect, useRef, useSyncExternalStore } from 'react';
import { zipSync } from 'fflate';

import type { DocumentHostRef } from '../lib/document-host';
import {
  ArtifactApiError,
  deleteArtifact,
  downloadArtifact,
  listSessionArtifacts,
  updateArtifactRole,
  uploadArtifact,
  type ArtifactRole,
  type OfficeArtifact,
} from './artifact-client';

export const ARTIFACT_SESSION_STORAGE_KEY = 'hd2.office.artifactSessionId';
export const ARTIFACT_SAVED_REVS_STORAGE_KEY = 'hd2.office.artifactSavedRevs';
const POLL_INTERVAL_MS = 4000;

export interface ArtifactSessionState {
  readonly enabled: boolean;
  readonly sessionId: string;
  readonly artifacts: readonly OfficeArtifact[];
  readonly activeFileName: string | null;
  readonly savedRevisions: Readonly<Record<string, number>>;
  readonly unsavedCount: number;
  readonly busy: boolean;
  readonly offline: boolean;
  readonly error: string;
}

export interface ArtifactSessionHandle extends ArtifactSessionState {
  readonly isUnsaved: (artifact: OfficeArtifact) => boolean;
  readonly refresh: (allowAutoSync?: boolean) => Promise<void>;
  readonly uploadFiles: (files: readonly File[] | FileList | null) => Promise<void>;
  readonly syncActive: () => Promise<void>;
  readonly toggleRole: (artifact: OfficeArtifact) => Promise<void>;
  readonly openInCanvas: (artifact: OfficeArtifact) => Promise<boolean>;
  readonly downloadOne: (artifact: OfficeArtifact) => Promise<void>;
  readonly downloadAllZip: () => Promise<void>;
  readonly remove: (artifact: OfficeArtifact) => Promise<void>;
  readonly clearError: () => void;
}

function generateSessionId(): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return crypto.randomUUID();
  }
  return `sess-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;
}

function readOrCreateSessionId(): string {
  try {
    if (typeof window !== 'undefined' && window.sessionStorage) {
      const existing = window.sessionStorage.getItem(ARTIFACT_SESSION_STORAGE_KEY);
      if (existing !== null && existing.trim() !== '') {
        return existing;
      }
      const created = generateSessionId();
      window.sessionStorage.setItem(ARTIFACT_SESSION_STORAGE_KEY, created);
      return created;
    }
  } catch {
    // private browsing / restricted storage fallback
  }
  return generateSessionId();
}

function readSavedRevisions(): Record<string, number> {
  try {
    if (typeof window !== 'undefined' && window.sessionStorage) {
      const raw = window.sessionStorage.getItem(ARTIFACT_SAVED_REVS_STORAGE_KEY);
      if (raw !== null && raw.trim() !== '') {
        const parsed: unknown = JSON.parse(raw);
        if (parsed !== null && typeof parsed === 'object' && !Array.isArray(parsed)) {
          const out: Record<string, number> = {};
          for (const [key, value] of Object.entries(parsed as Record<string, unknown>)) {
            if (typeof value === 'number' && Number.isFinite(value)) {
              out[key] = value;
            }
          }
          return out;
        }
      }
    }
  } catch {
    // private browsing / restricted storage fallback
  }
  return {};
}

function writeSavedRevisions(map: Readonly<Record<string, number>>): void {
  try {
    if (typeof window !== 'undefined' && window.sessionStorage) {
      window.sessionStorage.setItem(ARTIFACT_SAVED_REVS_STORAGE_KEY, JSON.stringify(map));
    }
  } catch {
    // private browsing / restricted storage fallback
  }
}

export function isArtifactUnsaved(
  artifact: OfficeArtifact,
  savedRevisions?: Readonly<Record<string, number>>,
): boolean {
  const map = savedRevisions ?? getSavedRevisions();
  const savedRev = map[artifact.artifactId];
  if (savedRev === undefined) {
    return artifact.role === 'output' || artifact.revision > 0;
  }
  return artifact.revision > savedRev;
}

function countUnsavedArtifacts(
  artifacts: readonly OfficeArtifact[],
  savedRevisions: Readonly<Record<string, number>>,
): number {
  let count = 0;
  for (const artifact of artifacts) {
    if (isArtifactUnsaved(artifact, savedRevisions)) {
      count += 1;
    }
  }
  return count;
}

export function isArtifactApiUnavailableError(cause: unknown): boolean {
  if (cause instanceof TypeError) return true;
  if (cause instanceof ArtifactApiError) {
    return cause.status === 404 || cause.status === 502 || cause.status === 503 || cause.status === 504;
  }
  return false;
}

function triggerBrowserDownload(bytes: Uint8Array, fileName: string, mimeType?: string): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = mimeType !== undefined ? new Blob([copy], { type: mimeType }) : new Blob([copy]);
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  anchor.style.display = 'none';
  document.body.append(anchor);
  anchor.click();
  anchor.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function uniqueArchiveName(name: string, used: Set<string>): string {
  if (!used.has(name)) {
    used.add(name);
    return name;
  }
  const dot = name.lastIndexOf('.');
  const stem = dot > 0 ? name.slice(0, dot) : name;
  const ext = dot > 0 ? name.slice(dot) : '';
  let index = 2;
  while (used.has(`${stem} (${index})${ext}`)) {
    index += 1;
  }
  const candidate = `${stem} (${index})${ext}`;
  used.add(candidate);
  return candidate;
}

// ── Module-level singleton store ────────────────────────────────────────────

const DISABLED_SNAPSHOT: ArtifactSessionState = {
  enabled: false,
  sessionId: '',
  artifacts: [],
  activeFileName: null,
  savedRevisions: {},
  unsavedCount: 0,
  busy: false,
  offline: false,
  error: '',
};

let cachedSessionId: string | null = null;
let cachedSavedRevisions: Record<string, number> | null = null;
let state: ArtifactSessionState = DISABLED_SNAPSHOT;

let activeHostRef: DocumentHostRef | null = null;
let initialLoaded = false;
let autoSynced = false;
let pollTimer: number | null = null;
let visibilityBound = false;
let refreshInFlight: Promise<void> | null = null;

const listeners = new Set<() => void>();
const pollingSubscribers = new Set<symbol>();

function getOrInitSessionId(): string {
  if (cachedSessionId === null) {
    cachedSessionId = readOrCreateSessionId();
  }
  return cachedSessionId;
}

function getSavedRevisions(): Record<string, number> {
  if (cachedSavedRevisions === null) {
    cachedSavedRevisions = readSavedRevisions();
  }
  return cachedSavedRevisions;
}

function markArtifactsSaved(items: readonly OfficeArtifact[]): Record<string, number> {
  const next: Record<string, number> = { ...getSavedRevisions() };
  let changed = false;
  for (const item of items) {
    if (next[item.artifactId] !== item.revision) {
      next[item.artifactId] = item.revision;
      changed = true;
    }
  }
  if (changed) {
    cachedSavedRevisions = next;
    writeSavedRevisions(next);
  }
  return next;
}

function emit(): void {
  for (const listener of listeners) {
    listener();
  }
}

function setState(patch: Partial<ArtifactSessionState>): void {
  const artifacts = patch.artifacts ?? state.artifacts;
  const savedRevisions = patch.savedRevisions ?? state.savedRevisions;
  const unsavedCount = countUnsavedArtifacts(artifacts, savedRevisions);
  const next: ArtifactSessionState = {
    ...state,
    ...patch,
    artifacts,
    savedRevisions,
    unsavedCount,
  };
  if (
    next.enabled === state.enabled &&
    next.sessionId === state.sessionId &&
    next.artifacts === state.artifacts &&
    next.activeFileName === state.activeFileName &&
    next.savedRevisions === state.savedRevisions &&
    next.unsavedCount === state.unsavedCount &&
    next.busy === state.busy &&
    next.offline === state.offline &&
    next.error === state.error
  ) {
    return;
  }
  state = next;
  emit();
}

function ensureEnabled(): string {
  const sid = getOrInitSessionId();
  const savedRevisions = getSavedRevisions();
  if (!state.enabled || state.sessionId !== sid || state.savedRevisions !== savedRevisions) {
    setState({ enabled: true, sessionId: sid, savedRevisions });
  }
  return sid;
}

async function syncActiveFileName(): Promise<void> {
  try {
    const active = await activeHostRef?.current?.active?.();
    setState({ activeFileName: active?.fileName ?? null });
  } catch {
    // ignore active probe errors
  }
}

export async function refreshArtifactSession(allowAutoSync = false): Promise<void> {
  if (activeHostRef === null) return;
  if (refreshInFlight !== null) {
    return refreshInFlight;
  }

  const sid = ensureEnabled();
  const task = (async () => {
    try {
      const [res] = await Promise.all([listSessionArtifacts(sid), syncActiveFileName()]);
      if (allowAutoSync && res.artifacts.length === 0 && !autoSynced) {
        autoSynced = true;
        const active = await activeHostRef?.current?.exportActiveBytes?.();
        if (active !== null && active !== undefined) {
          const uploaded = await uploadArtifact(sid, active.fileName, 'source', active.bytes);
          const savedRevisions = markArtifactsSaved([uploaded]);
          setState({
            offline: false,
            error: '',
            artifacts: [uploaded],
            savedRevisions,
            activeFileName: active.fileName,
          });
          return;
        }
      }
      setState({
        offline: false,
        error: '',
        artifacts: res.artifacts,
      });
    } catch (cause) {
      if (isArtifactApiUnavailableError(cause)) {
        setState({ offline: true, error: '' });
      } else {
        setState({ error: cause instanceof Error ? cause.message : String(cause) });
      }
    } finally {
      refreshInFlight = null;
    }
  })();

  refreshInFlight = task;
  return task;
}

export async function uploadArtifactFiles(files: readonly File[] | FileList | null): Promise<void> {
  if (activeHostRef === null) return;
  const picked = Array.from(files ?? []);
  if (picked.length === 0) return;

  const sid = ensureEnabled();
  setState({ busy: true, error: '' });
  try {
    for (const file of picked) {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const uploaded = await uploadArtifact(sid, file.name, 'source', bytes);
      const savedRevisions = markArtifactsSaved([uploaded]);
      const filtered = state.artifacts.filter((item) => item.artifactId !== uploaded.artifactId);
      setState({ artifacts: [...filtered, uploaded], savedRevisions, offline: false });
    }
  } catch (cause) {
    if (isArtifactApiUnavailableError(cause)) {
      setState({ offline: true });
    }
    setState({ error: cause instanceof Error ? cause.message : String(cause) });
  } finally {
    setState({ busy: false });
  }
}

export async function syncActiveDocumentToSession(): Promise<void> {
  if (activeHostRef === null) return;
  const sid = ensureEnabled();
  setState({ busy: true, error: '' });
  try {
    const active = await activeHostRef.current?.exportActiveBytes?.();
    if (active === null || active === undefined) {
      setState({ error: '열린 문서가 없습니다.' });
      return;
    }
    const uploaded = await uploadArtifact(sid, active.fileName, 'source', active.bytes);
    const savedRevisions = markArtifactsSaved([uploaded]);
    const filtered = state.artifacts.filter((item) => item.artifactId !== uploaded.artifactId);
    setState({
      artifacts: [...filtered, uploaded],
      savedRevisions,
      activeFileName: active.fileName,
      offline: false,
    });
  } catch (cause) {
    if (isArtifactApiUnavailableError(cause)) {
      setState({ offline: true });
    }
    setState({ error: cause instanceof Error ? cause.message : String(cause) });
  } finally {
    setState({ busy: false });
  }
}

export async function toggleArtifactRoleInSession(artifact: OfficeArtifact): Promise<void> {
  if (activeHostRef === null || artifact.role === 'output') return;
  const sid = ensureEnabled();
  const nextRole: Exclude<ArtifactRole, 'output'> = artifact.role === 'source' ? 'target' : 'source';
  setState({ error: '' });
  try {
    const updated = await updateArtifactRole(sid, artifact.artifactId, nextRole);
    setState({
      artifacts: state.artifacts.map((item) => (item.artifactId === updated.artifactId ? updated : item)),
    });
  } catch (cause) {
    setState({ error: cause instanceof Error ? cause.message : String(cause) });
  }
}

export async function openArtifactInCanvas(artifact: OfficeArtifact): Promise<boolean> {
  if (activeHostRef === null) return false;
  const sid = ensureEnabled();
  setState({ busy: true, error: '' });
  try {
    const bytes = await downloadArtifact(sid, artifact.artifactId);
    await activeHostRef.current?.openBytes?.(artifact.name, bytes);
    setState({ activeFileName: artifact.name });
    return true;
  } catch (cause) {
    setState({ error: cause instanceof Error ? cause.message : String(cause) });
    return false;
  } finally {
    setState({ busy: false });
  }
}

export async function downloadArtifactOne(artifact: OfficeArtifact): Promise<void> {
  if (activeHostRef === null) return;
  const sid = ensureEnabled();
  setState({ error: '' });
  try {
    const bytes = await downloadArtifact(sid, artifact.artifactId);
    triggerBrowserDownload(bytes, artifact.name);
    const savedRevisions = markArtifactsSaved([artifact]);
    setState({ savedRevisions });
  } catch (cause) {
    setState({ error: cause instanceof Error ? cause.message : String(cause) });
  }
}

export async function downloadAllArtifactsZip(): Promise<void> {
  if (activeHostRef === null || state.artifacts.length === 0) return;
  const sid = ensureEnabled();
  setState({ busy: true, error: '' });
  try {
    const entries: Record<string, Uint8Array> = {};
    const usedNames = new Set<string>();
    const list = state.artifacts;
    const downloaded = await Promise.all(
      list.map(async (artifact) => ({
        name: artifact.name,
        bytes: await downloadArtifact(sid, artifact.artifactId),
      })),
    );
    for (const item of downloaded) {
      entries[uniqueArchiveName(item.name, usedNames)] = item.bytes;
    }
    const zipped = zipSync(entries);
    triggerBrowserDownload(zipped, 'hd2-office-artifacts.zip', 'application/zip');
    const savedRevisions = markArtifactsSaved(list);
    setState({ savedRevisions });
  } catch (cause) {
    setState({ error: cause instanceof Error ? cause.message : String(cause) });
  } finally {
    setState({ busy: false });
  }
}

export async function removeArtifactFromSession(artifact: OfficeArtifact): Promise<void> {
  if (activeHostRef === null) return;
  const sid = ensureEnabled();
  setState({ error: '' });
  try {
    await deleteArtifact(sid, artifact.artifactId);
    setState({
      artifacts: state.artifacts.filter((item) => item.artifactId !== artifact.artifactId),
    });
  } catch (cause) {
    setState({ error: cause instanceof Error ? cause.message : String(cause) });
  }
}

function clearError(): void {
  setState({ error: '' });
}

function isPageVisible(): boolean {
  return typeof document === 'undefined' || document.visibilityState !== 'hidden';
}

function syncPollingTimer(): void {
  const shouldPoll = pollingSubscribers.size > 0 && activeHostRef !== null && isPageVisible();
  if (shouldPoll && pollTimer === null && typeof window !== 'undefined') {
    pollTimer = window.setInterval(() => {
      if (isPageVisible()) {
        void refreshArtifactSession(false);
      }
    }, POLL_INTERVAL_MS);
  } else if (!shouldPoll && pollTimer !== null && typeof window !== 'undefined') {
    window.clearInterval(pollTimer);
    pollTimer = null;
  }

  if (!visibilityBound && typeof document !== 'undefined') {
    visibilityBound = true;
    document.addEventListener('visibilitychange', () => {
      syncPollingTimer();
      if (isPageVisible() && pollingSubscribers.size > 0 && activeHostRef !== null) {
        void refreshArtifactSession(false);
      }
    });
  }
}

function subscribe(listener: () => void): () => void {
  listeners.add(listener);
  return () => {
    listeners.delete(listener);
  };
}

function getSnapshot(): ArtifactSessionState {
  return state;
}

const NOOP_ASYNC = async (): Promise<void> => {};
const NOOP_OPEN = async (): Promise<boolean> => false;
const NOOP = (): void => {};
const NOOP_IS_UNSAVED = (artifact: OfficeArtifact): boolean => isArtifactUnsaved(artifact, {});

/**
 * 테스트 격리를 위해 모듈 싱글턴 상태를 초기화한다.
 */
export function resetArtifactSessionStoreForTest(): void {
  if (pollTimer !== null && typeof window !== 'undefined') {
    window.clearInterval(pollTimer);
    pollTimer = null;
  }
  pollingSubscribers.clear();
  activeHostRef = null;
  initialLoaded = false;
  autoSynced = false;
  refreshInFlight = null;
  cachedSessionId = null;
  cachedSavedRevisions = null;
  state = DISABLED_SNAPSHOT;
  emit();
}

export function setArtifactHostRefForTest(hostRef: DocumentHostRef | null): void {
  activeHostRef = hostRef;
  if (hostRef !== null) {
    ensureEnabled();
  }
}

export interface UseArtifactSessionOptions {
  /** false이면 이 컴포넌트가 숨겨진 동안 폴링 활성 구독자에서 제외된다. */
  readonly poll?: boolean;
}

/**
 * 멀티 아티팩트 세션 공유 훅.
 * `hostRef`가 `undefined`이면(오프라인/GitHub Pages/데스크톱) 네트워크·타이머 없이 비활성 상태를 반환한다.
 */
export function useArtifactSession(
  hostRef?: DocumentHostRef,
  options?: UseArtifactSessionOptions,
): ArtifactSessionHandle {
  const subscriberIdRef = useRef<symbol | null>(null);
  if (subscriberIdRef.current === null) {
    subscriberIdRef.current = Symbol('artifact-session-subscriber');
  }

  const enabled = hostRef !== undefined;
  const shouldPoll = enabled && options?.poll !== false;

  if (enabled && activeHostRef !== hostRef) {
    activeHostRef = hostRef;
    ensureEnabled();
  }

  const snapshot = useSyncExternalStore(subscribe, getSnapshot, getSnapshot);

  useEffect(() => {
    if (!enabled || hostRef === undefined) return;
    activeHostRef = hostRef;
    ensureEnabled();

    const subId = subscriberIdRef.current!;
    if (shouldPoll) {
      pollingSubscribers.add(subId);
      const isInitial = !initialLoaded;
      initialLoaded = true;
      void refreshArtifactSession(isInitial);
    }
    syncPollingTimer();

    return () => {
      pollingSubscribers.delete(subId);
      syncPollingTimer();
    };
  }, [enabled, hostRef, shouldPoll]);

  if (!enabled) {
    return {
      ...DISABLED_SNAPSHOT,
      isUnsaved: NOOP_IS_UNSAVED,
      refresh: NOOP_ASYNC,
      uploadFiles: NOOP_ASYNC,
      syncActive: NOOP_ASYNC,
      toggleRole: NOOP_ASYNC,
      openInCanvas: NOOP_OPEN,
      downloadOne: NOOP_ASYNC,
      downloadAllZip: NOOP_ASYNC,
      remove: NOOP_ASYNC,
      clearError: NOOP,
    };
  }

  const currentSnapshot = snapshot.enabled ? snapshot : { ...snapshot, enabled: true, sessionId: getOrInitSessionId() };

  return {
    ...currentSnapshot,
    isUnsaved: (artifact: OfficeArtifact) => isArtifactUnsaved(artifact, currentSnapshot.savedRevisions),
    refresh: refreshArtifactSession,
    uploadFiles: uploadArtifactFiles,
    syncActive: syncActiveDocumentToSession,
    toggleRole: toggleArtifactRoleInSession,
    openInCanvas: openArtifactInCanvas,
    downloadOne: downloadArtifactOne,
    downloadAllZip: downloadAllArtifactsZip,
    remove: removeArtifactFromSession,
    clearError,
  };
}
