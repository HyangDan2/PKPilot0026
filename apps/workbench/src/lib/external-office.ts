/**
 * Standalone Desktop Native External Office Bridge client (Tauri v2).
 *
 * Wraps the Rust `external_office_*` Tauri commands and `external-office:*` events
 * with a safe `isTauriDesktop()` guard so web builds and Node tests degrade cleanly
 * without importing or touching Tauri IPC internals.
 */

export type OfficeDocumentKind = 'pptx' | 'xlsx' | 'docx';

export interface DetectedOfficeApp {
  readonly id: string;
  readonly name: string;
  readonly kind: string;
  readonly isDefault: boolean;
  readonly requiresApplescriptExport: boolean;
  readonly isPreviewOnly: boolean;
  readonly executablePath: string;
}

export interface ExternalOfficeDetectResult {
  readonly os: string;
  readonly apps: readonly DetectedOfficeApp[];
}

export interface ExternalOfficeOpenRequest {
  readonly path?: string | null;
  readonly bytesBase64?: string | null;
  readonly bytes?: Uint8Array;
  readonly filename: string;
  readonly kind: OfficeDocumentKind;
  readonly appId?: string | null;
}

export interface ExternalOfficeOpenResult {
  readonly watchedPath: string;
  readonly appUsed: string;
  readonly requiresApplescriptExport: boolean;
}

export interface ExternalOfficeLockStatus {
  readonly locked: boolean;
  readonly lockFile: string | null;
  readonly reason: string | null;
}

export type ExternalOfficeSafeSaveStatus = 'saved' | 'staged' | 'unsupported';

export interface ExternalOfficeSafeSaveResult {
  readonly status: ExternalOfficeSafeSaveStatus;
  readonly path: string;
  readonly stagedPath: string | null;
  readonly reason: string | null;
}

export interface ExternalOfficeExportRequest {
  readonly appName: string;
  readonly targetPath: string;
  readonly kind: OfficeDocumentKind;
}

export interface ExternalOfficeExportResult {
  readonly bytesBase64: string;
  readonly exportedPath: string;
  readonly appName: string;
}

export interface ExternalOfficeQuickLookRequest {
  readonly path?: string | null;
  readonly bytesBase64?: string | null;
  readonly bytes?: Uint8Array;
  readonly filename: string;
}

export interface ExternalOfficeFileChangedEvent {
  readonly path: string;
  readonly bytesBase64: string;
  readonly sizeBytes: number;
}

export interface ExternalOfficeLockChangedEvent {
  readonly path: string;
  readonly locked: boolean;
  readonly lockFile: string | null;
  readonly reason: string | null;
}

export type UnlistenFn = () => void;

export const EXTERNAL_OFFICE_FILE_CHANGED_EVENT = 'external-office:file-changed';
export const EXTERNAL_OFFICE_LOCK_CHANGED_EVENT = 'external-office:lock-changed';

/** Returns true when executing inside a Tauri v2 desktop WebView. */
export function isTauriDesktop(): boolean {
  if (typeof window === 'undefined') {
    return false;
  }
  const candidate = window as unknown as Record<string, unknown>;
  return '__TAURI_INTERNALS__' in candidate || '__TAURI__' in candidate;
}

/** Encodes raw bytes to standard base64 (works in both browser and Node). */
export function uint8ArrayToBase64(bytes: Uint8Array): string {
  if (typeof Buffer !== 'undefined') {
    return Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString('base64');
  }
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...slice);
  }
  return btoa(binary);
}

/** Decodes standard base64 to Uint8Array (works in both browser and Node). */
export function base64ToUint8Array(base64: string): Uint8Array {
  if (typeof Buffer !== 'undefined') {
    const buf = Buffer.from(base64, 'base64');
    return new Uint8Array(buf.buffer, buf.byteOffset, buf.byteLength);
  }
  const binary = atob(base64);
  const out = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i += 1) {
    out[i] = binary.charCodeAt(i);
  }
  return out;
}

async function invokeTauri<T>(command: string, args?: Record<string, unknown>): Promise<T> {
  const { invoke } = await import('@tauri-apps/api/core');
  return invoke<T>(command, args);
}

/** Detects installed external Office apps on the host OS in priority order. */
export async function detectExternalOffice(
  kind: OfficeDocumentKind,
): Promise<ExternalOfficeDetectResult> {
  if (!isTauriDesktop()) {
    return { os: 'web', apps: [] };
  }
  return invokeTauri<ExternalOfficeDetectResult>('external_office_detect', { kind });
}

/** Opens a document in an external Office app and starts the native file watcher. */
export async function openInExternalOffice(
  request: ExternalOfficeOpenRequest,
): Promise<ExternalOfficeOpenResult | null> {
  if (!isTauriDesktop()) {
    return null;
  }
  const bytesBase64 =
    request.bytesBase64 ?? (request.bytes ? uint8ArrayToBase64(request.bytes) : null);
  return invokeTauri<ExternalOfficeOpenResult>('external_office_open', {
    path: request.path ?? null,
    bytesBase64,
    filename: request.filename,
    kind: request.kind,
    appId: request.appId ?? null,
  });
}

/** Checks whether the target document has an active external Office lock (`~$` / `.~lock.` / OS lock). */
export async function checkExternalOfficeLock(path: string): Promise<ExternalOfficeLockStatus> {
  if (!isTauriDesktop()) {
    return { locked: false, lockFile: null, reason: null };
  }
  return invokeTauri<ExternalOfficeLockStatus>('external_office_check_lock', { path });
}

/**
 * Safely saves document bytes:
 * - If unlocked, writes atomically and suppresses watcher echo.
 * - If locked externally, stages a non-destructive `.revN` sibling file.
 */
export async function safeSaveExternalOffice(
  path: string,
  bytesOrBase64: Uint8Array | string,
): Promise<ExternalOfficeSafeSaveResult> {
  if (!isTauriDesktop()) {
    return {
      status: 'unsupported',
      path,
      stagedPath: null,
      reason: 'desktop_required',
    };
  }
  const bytesBase64 =
    typeof bytesOrBase64 === 'string' ? bytesOrBase64 : uint8ArrayToBase64(bytesOrBase64);
  return invokeTauri<ExternalOfficeSafeSaveResult>('external_office_safe_save', {
    path,
    bytesBase64,
  });
}

/** Exports the front document from macOS Keynote, Numbers, or Pages via AppleScript. */
export async function exportFromMacIWork(
  request: ExternalOfficeExportRequest,
): Promise<ExternalOfficeExportResult | null> {
  if (!isTauriDesktop()) {
    return null;
  }
  return invokeTauri<ExternalOfficeExportResult>('external_office_export_iwork', {
    appName: request.appName,
    targetPath: request.targetPath,
    kind: request.kind,
  });
}

/** Launches macOS Quick Look (`qlmanage -p`) for zero-footprint native preview. */
export async function openMacQuickLook(
  request: ExternalOfficeQuickLookRequest,
): Promise<string | null> {
  if (!isTauriDesktop()) {
    return null;
  }
  const bytesBase64 =
    request.bytesBase64 ?? (request.bytes ? uint8ArrayToBase64(request.bytes) : null);
  return invokeTauri<string>('external_office_quicklook', {
    path: request.path ?? null,
    bytesBase64,
    filename: request.filename,
  });
}

/** Subscribes to `external-office:file-changed` events from the native watcher. */
export async function onExternalOfficeFileChanged(
  handler: (payload: ExternalOfficeFileChangedEvent) => void,
): Promise<UnlistenFn> {
  if (!isTauriDesktop()) {
    return () => {};
  }
  const { listen } = await import('@tauri-apps/api/event');
  return listen<ExternalOfficeFileChangedEvent>(EXTERNAL_OFFICE_FILE_CHANGED_EVENT, (event) => {
    handler(event.payload);
  });
}

/** Subscribes to `external-office:lock-changed` events from the native watcher. */
export async function onExternalOfficeLockChanged(
  handler: (payload: ExternalOfficeLockChangedEvent) => void,
): Promise<UnlistenFn> {
  if (!isTauriDesktop()) {
    return () => {};
  }
  const { listen } = await import('@tauri-apps/api/event');
  return listen<ExternalOfficeLockChangedEvent>(EXTERNAL_OFFICE_LOCK_CHANGED_EVENT, (event) => {
    handler(event.payload);
  });
}
