/**
 * Track 2 Desktop External Office Bridge.
 *
 * `apps/workbench/src/lib/external-office.ts`는 Track 2 엔지니어가 병렬로 제공한다.
 * Vite `import.meta.glob('./external-office.ts', { eager: true })`를 사용해
 * 병합 전후 모두 정적 타입체크·빌드·테스트가 깨지지 않고, 병합 즉시 네이티브 모듈에 직결된다.
 */

export type ExternalOfficeKind = 'docx' | 'xlsx' | 'pptx';

export interface DetectedOfficeApp {
  readonly id: string;
  readonly name: string;
  readonly kind: string;
  readonly isDefault: boolean;
  readonly requiresAppleScriptExport: boolean;
  readonly isPreviewOnly: boolean;
  readonly executablePath: string | null;
}

export interface ExternalOfficeDetectResult {
  readonly os: string;
  readonly apps: readonly DetectedOfficeApp[];
}

export interface ExternalOfficeSafeSaveResult {
  readonly status: 'saved' | 'staged';
  readonly path: string;
  readonly stagedPath: string | null;
  readonly reason: string | null;
}

interface ExternalOfficeModule {
  readonly isTauriDesktop: () => boolean;
  readonly detectExternalOffice: (kind: ExternalOfficeKind) => Promise<ExternalOfficeDetectResult>;
  readonly openInExternalOffice: (opts: {
    path?: string;
    bytes?: Uint8Array;
    filename: string;
    kind: ExternalOfficeKind;
    appId?: string;
  }) => Promise<{ watchedPath: string; appUsed: string; requiresAppleScriptExport: boolean }>;
  readonly safeSaveExternalOffice: (path: string, bytes: Uint8Array) => Promise<ExternalOfficeSafeSaveResult>;
  readonly exportFromMacIWork: (
    appName: string,
    targetPath: string,
    kind: ExternalOfficeKind,
  ) => Promise<{ bytes: Uint8Array; exportedPath: string; appName: string }>;
  readonly openMacQuickLook: (opts: { path?: string; bytes?: Uint8Array; filename: string }) => Promise<string>;
  readonly onExternalOfficeFileChanged: (
    cb: (ev: { path: string; bytes: Uint8Array; sizeBytes: number }) => void,
  ) => Promise<() => void>;
}

const modules = import.meta.glob<ExternalOfficeModule>('./external-office.ts', { eager: true });

function getModule(): ExternalOfficeModule | null {
  const entries = Object.values(modules);
  return entries.length > 0 ? (entries[0] ?? null) : null;
}

export function hasExternalOfficeBridge(): boolean {
  return getModule() !== null;
}

export function isTauriDesktop(): boolean {
  const mod = getModule();
  if (mod !== null && typeof mod.isTauriDesktop === 'function') {
    return mod.isTauriDesktop();
  }
  return typeof window !== 'undefined' && ('__TAURI_INTERNALS__' in window || '__TAURI__' in window);
}

export async function detectExternalOffice(kind: ExternalOfficeKind): Promise<ExternalOfficeDetectResult> {
  const mod = getModule();
  if (mod === null) {
    return { os: 'unknown', apps: [] };
  }
  return mod.detectExternalOffice(kind);
}

export async function openInExternalOffice(opts: {
  path?: string;
  bytes?: Uint8Array;
  filename: string;
  kind: ExternalOfficeKind;
  appId?: string;
}): Promise<{ watchedPath: string; appUsed: string; requiresAppleScriptExport: boolean }> {
  const mod = getModule();
  if (mod === null) {
    throw new Error('외부 오피스 브리지가 이 빌드에 포함되지 않았습니다.');
  }
  return mod.openInExternalOffice(opts);
}

export async function safeSaveExternalOffice(
  path: string,
  bytes: Uint8Array,
): Promise<ExternalOfficeSafeSaveResult> {
  const mod = getModule();
  if (mod === null) {
    throw new Error('외부 오피스 안전 저장 브리지가 이 빌드에 포함되지 않았습니다.');
  }
  return mod.safeSaveExternalOffice(path, bytes);
}

export async function exportFromMacIWork(
  appName: string,
  targetPath: string,
  kind: ExternalOfficeKind,
): Promise<{ bytes: Uint8Array; exportedPath: string; appName: string }> {
  const mod = getModule();
  if (mod === null) {
    throw new Error('macOS iWork 내보내기 브리지가 이 빌드에 포함되지 않았습니다.');
  }
  return mod.exportFromMacIWork(appName, targetPath, kind);
}

export async function openMacQuickLook(opts: {
  path?: string;
  bytes?: Uint8Array;
  filename: string;
}): Promise<string> {
  const mod = getModule();
  if (mod === null) {
    throw new Error('macOS Quick Look 브리지가 이 빌드에 포함되지 않았습니다.');
  }
  return mod.openMacQuickLook(opts);
}

export async function onExternalOfficeFileChanged(
  cb: (ev: { path: string; bytes: Uint8Array; sizeBytes: number }) => void,
): Promise<() => void> {
  const mod = getModule();
  if (mod === null) {
    return () => {};
  }
  return mod.onExternalOfficeFileChanged(cb);
}
