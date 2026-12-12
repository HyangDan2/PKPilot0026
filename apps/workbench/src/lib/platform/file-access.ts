/**
 * 파일 접근 플랫폼 어댑터 (WO-0005B B501·B505·B509).
 *
 * 웹(브라우저 페이지)과 데스크톱(Tauri WebView)은 **같은 React UI · 같은 Office 엔진**을
 * 쓰고, 다른 것은 이 계층 하나뿐이다. 문서 바이트를 얻고 내보내는 방법만 런타임별
 * 호스트(웹: `<input type=file>` + 다운로드 앵커, 데스크톱: 네이티브 대화상자 + FS 플러그인)가
 * 감당하고, 어댑터 본체는 두 런타임에서 **완전히 같은 코드**로 동작한다.
 *
 * 이 파일은 DOM·Tauri에 의존하지 않는다(호스트가 주입된다). 그래서 Vitest(Node)에서
 * 두 어댑터를 같은 픽스처·같은 명령으로 돌려 exportDigest를 비교할 수 있다(B509).
 */

export type FileAccessKind = 'web' | 'desktop';

/** 대화상자/드롭으로 얻은 문서 한 건. `path`는 데스크톱에서만 있다. */
export interface OpenedFile {
  readonly fileName: string;
  readonly bytes: Uint8Array;
  readonly path?: string;
}

export interface FileFilter {
  readonly name: string;
  readonly extensions: readonly string[];
}

export interface OpenRequest {
  readonly title?: string;
  readonly filters?: readonly FileFilter[];
}

export interface SaveRequest {
  readonly fileName: string;
  readonly bytes: Uint8Array;
  readonly mediaType: string;
  readonly title?: string;
  readonly filters?: readonly FileFilter[];
}

export interface SaveOutcome {
  /** 사용자가 저장 위치를 고르고 쓰기가 끝났으면 true, 취소·실패면 false. */
  readonly saved: boolean;
  readonly fileName: string;
  readonly byteLength: number;
  /** 저장된(=내보낸) 바이트의 sha256 — 웹/데스크톱 패리티 비교 키. */
  readonly digest: string;
  readonly path?: string;
  /**
   * 저장 성공의 **확정 수준**(WO-UI-0001 §7).
   * - `written`: 파일 쓰기 완료를 안전하게 확인했다(데스크톱 FS 플러그인, 브라우저 File System Access API).
   * - `download`: 브라우저에 바이트를 넘겼을 뿐, 실제 저장·취소는 알 수 없다(`<a download>` 폴백).
   *   이 경로에서는 취소/실패를 추정하지 않는다 — 사용자가 다른 이름으로 저장하거나 취소해도
   *   페이지는 알 수 없으므로, 추정으로 경고를 띄우면 오탐이 된다.
   */
  readonly confirmation?: SaveConfirmation;
  /** `saved: false`의 사유 — 사용자가 닫은 것(`canceled`)과 실제 실패(`failed`)를 구분한다. */
  readonly reason?: SaveFailureReason;
  /** `reason: 'failed'`일 때의 사람이 읽는 메시지. */
  readonly error?: string;
}

export type SaveConfirmation = 'written' | 'download';
export type SaveFailureReason = 'canceled' | 'failed';

export interface FileAccessCapabilities {
  readonly nativeDialog: boolean;
  readonly pathIO: boolean;
  readonly download: boolean;
  readonly dragDropPaths: boolean;
}

export interface FileAccessAdapter {
  readonly kind: FileAccessKind;
  readonly capabilities: FileAccessCapabilities;
  open(request?: OpenRequest): Promise<OpenedFile | null>;
  save(request: SaveRequest): Promise<SaveOutcome>;
  /**
   * OS 드롭 이벤트(경로) 구독. 웹은 기존 dropzone(DOM Drop)이 처리하므로 null을 돌려준다.
   * 돌려준 함수를 호출하면 구독을 푼다.
   */
  onDrop(listener: (file: OpenedFile) => void, onError?: (error: unknown) => void): (() => void) | null;
}

export const OFFICE_MIME = {
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
} as const;

export const OFFICE_EXTENSIONS = ['xlsx', 'pptx', 'docx'] as const;

export const OFFICE_FILTERS: readonly FileFilter[] = [
  { name: 'Office 문서', extensions: [...OFFICE_EXTENSIONS] },
  { name: 'Excel 통합 문서', extensions: ['xlsx'] },
  { name: 'PowerPoint 프레젠테이션', extensions: ['pptx'] },
  { name: 'Word 문서', extensions: ['docx'] },
];

/** 경로에서 마지막 조각(파일 이름)만 뽑는다 — Windows·POSIX 구분자 모두. */
export function basenameOf(path: string): string {
  const parts = path.split(/[\\/]/).filter((part) => part !== '');
  return parts.length === 0 ? path : parts[parts.length - 1]!;
}

/** 파일 이름의 확장자(소문자, 점 없음). 없으면 빈 문자열. */
export function extensionOf(fileName: string): string {
  const dot = fileName.lastIndexOf('.');
  return dot <= 0 ? '' : fileName.slice(dot + 1).toLowerCase();
}

/** 이 앱이 여는 Office 문서인지 — 드롭·대화상자 결과를 한 번 더 거른다. */
export function isOfficeFileName(fileName: string): boolean {
  return (OFFICE_EXTENSIONS as readonly string[]).includes(extensionOf(fileName));
}

/** 파일 이름에 맞는 저장 대화상자 필터. */
export function filtersFor(fileName: string): readonly FileFilter[] {
  const extension = extensionOf(fileName);
  if (extension === '') return OFFICE_FILTERS;
  return [
    { name: `${extension.toUpperCase()} 파일`, extensions: [extension] },
    ...OFFICE_FILTERS,
  ];
}

/** 플랫폼과 무관한 바이트 다이제스트 — 패리티 비교의 단일 키. */
export async function sha256Hex(bytes: Uint8Array): Promise<string> {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const digest = await globalThis.crypto.subtle.digest('SHA-256', copy);
  return [...new Uint8Array(digest)].map((byte) => byte.toString(16).padStart(2, '0')).join('');
}

/**
 * File System Access API 저장 대화상자(있으면 원본 덮어쓰기·`written` 판정이 가능하다).
 * `null`은 사용자가 대화상자를 닫은 것(=취소)이다.
 */
export type SavePicker = (
  request: SaveRequest,
) => Promise<{ readonly fileName: string } | null>;

/** 웹 호스트 — 브라우저가 할 수 있는 두 가지(파일 선택·다운로드)만 주입받는다. */
export interface WebFileAccessDeps {
  /** 다운로드 앵커로 바이트를 내보낸다. */
  readonly download: (bytes: Uint8Array, fileName: string, mediaType: string) => void;
  /**
   * 파일 선택 UI. 기본 구현은 이 어댑터가 만든 숨은 input을 클릭한다.
   * (워크벤치의 `data-testid="file-input"`은 기존 DOM 드롭·E2E 경로라 서로 간섭하지 않는다.)
   */
  readonly pickFile?: (accept: string) => Promise<{ readonly name: string; readonly bytes: Uint8Array } | null>;
  /**
   * File System Access API 저장(있을 때만). 주입되면 저장은 이 대화상자로 나가고
   * 파일 쓰기 완료를 확인해 `confirmation: 'written'`이 된다. 없으면 `<a download>` 폴백이다.
   */
  readonly savePicker?: SavePicker;
}

/** 저장 대화상자를 사용자가 닫았을 때 브라우저가 던지는 이름. */
function isAbortError(cause: unknown): boolean {
  if (typeof cause !== 'object' || cause === null) return false;
  const name = (cause as { name?: unknown }).name;
  return name === 'AbortError' || name === 'NotAllowedError';
}

export interface WebFileAccessOptions {
  /**
   * `cancel` 이벤트를 지원하지 않는 구형 엔진에서, 창 포커스가 돌아온 뒤 취소로 판정하기까지
   * 기다리는 시간(ms). 지원 엔진에서는 쓰이지 않는다 — 대화상자가 오래 열려 있어도 조기 취소하지 않는다.
   */
  readonly cancelGraceMs?: number;
}

/**
 * 브라우저 기본 파일 선택 — 숨은 input 하나를 만들어 클릭하고 결과를 기다린다.
 *
 * 취소 판정은 input의 `cancel` 이벤트로만 한다. 시간 기반 타임아웃으로 취소를 추정하면
 * 사용자가 대화상자에서 1~2초만 고민해도 선택이 버려지므로, `cancel`을 지원하지 않는
 * 엔진에서만(구형 WebKit) 포커스 복귀 + 지연으로 대체한다.
 */
function pickFileWithInput(accept: string, cancelGraceMs: number): Promise<{ name: string; bytes: Uint8Array } | null> {
  if (typeof document === 'undefined') return Promise.resolve(null);
  const input = document.createElement('input');
  input.type = 'file';
  input.accept = accept;
  input.hidden = true;
  document.body.appendChild(input);
  return new Promise((resolve, reject) => {
    let settled = false;
    let legacyFocusHandler: (() => void) | null = null;
    const cleanup = (): void => {
      input.removeEventListener('change', onChange);
      input.removeEventListener('cancel', onCancel);
      if (legacyFocusHandler !== null) window.removeEventListener('focus', legacyFocusHandler);
      input.remove();
    };
    const finish = (value: { name: string; bytes: Uint8Array } | null): void => {
      if (settled) return;
      settled = true;
      cleanup();
      resolve(value);
    };
    const onChange = (): void => {
      const file = input.files?.[0];
      if (file === undefined) {
        finish(null);
        return;
      }
      void file
        .arrayBuffer()
        .then((buffer) => finish({ name: file.name, bytes: new Uint8Array(buffer) }))
        .catch((cause: unknown) => {
          if (settled) return;
          settled = true;
          cleanup();
          reject(cause instanceof Error ? cause : new Error(String(cause)));
        });
    };
    const onCancel = (): void => finish(null);
    input.addEventListener('change', onChange);
    input.addEventListener('cancel', onCancel);
    // `in` 연산으로 좁히면 lib.dom이 항상 true로 판정하므로 런타임 검사로 둔다.
    const supportsCancel = 'oncancel' in (input as unknown as Record<string, unknown>);
    if (!supportsCancel && typeof window !== 'undefined') {
      // 구형 엔진 전용 대체 판정: 대화상자가 닫혀 창이 다시 포커스를 얻으면 잠시 뒤 확인한다.
      legacyFocusHandler = () => {
        window.setTimeout(() => {
          if (!settled && (input.files === null || input.files.length === 0)) finish(null);
        }, cancelGraceMs);
      };
      window.addEventListener('focus', legacyFocusHandler, { once: true });
    }
    input.click();
  });
}

/** File System Access API의 최소 표면 — DOM 타입 정의에 의존하지 않도록 좁게 적는다. */
interface FileSystemWritableLike {
  write(data: Uint8Array): Promise<void>;
  close(): Promise<void>;
  abort?(): Promise<void>;
}
interface FileSystemHandleLike {
  readonly name?: string;
  createWritable(): Promise<FileSystemWritableLike>;
}

/**
 * 브라우저 File System Access API 저장 대화상자 — 지원 브라우저에서만 정의된다.
 *
 * 워크벤치가 웹에서도 **쓰기 완료를 확인**할 수 있게 하는 유일한 경로다(WO-UI-0001 §7).
 * 미지원 브라우저(예: Firefox·Safari, 그리고 헤드리스 CI 크로미움)에서는 `undefined`이고,
 * 그때는 `<a download>` 폴백으로 내려가 `confirmation: 'download'`로 기록된다.
 */
export function browserSavePicker(): SavePicker | undefined {
  if (typeof globalThis === 'undefined') return undefined;
  const candidate = (globalThis as unknown as Record<string, unknown>)['showSaveFilePicker'];
  if (typeof candidate !== 'function') return undefined;
  return async (request: SaveRequest): Promise<{ readonly fileName: string } | null> => {
    const show = candidate as (options: unknown) => Promise<FileSystemHandleLike>;
    const types =
      request.filters === undefined
        ? []
        : request.filters.map((filter) => ({
            description: filter.name,
            accept: { [request.mediaType]: filter.extensions.map((extension) => `.${extension}`) },
          }));
    let handle: FileSystemHandleLike;
    try {
      handle = await show({
        suggestedName: request.fileName,
        ...(types.length === 0 ? {} : { types }),
      });
    } catch (cause) {
      if (isAbortError(cause)) return null; // 사용자가 대화상자를 닫았다.
      throw cause;
    }
    const writable = await handle.createWritable();
    try {
      await writable.write(request.bytes);
      await writable.close();
    } catch (cause) {
      await writable.abort?.().catch(() => undefined);
      throw cause;
    }
    return { fileName: handle.name ?? request.fileName };
  };
}

/** 브라우저 페이지용 어댑터 — 네이티브 대화상자도 경로 IO도 없다. */
export function createWebFileAccess(deps: WebFileAccessDeps, options: WebFileAccessOptions = {}): FileAccessAdapter {
  const cancelGraceMs = options.cancelGraceMs ?? 1_200;
  const pick =
    deps.pickFile ??
    ((accept: string) => pickFileWithInput(accept, cancelGraceMs));
  const savePicker = deps.savePicker;

  return {
    kind: 'web',
    capabilities: {
      nativeDialog: false,
      pathIO: false,
      download: true,
      dragDropPaths: false,
    },
    async open(request: OpenRequest = {}): Promise<OpenedFile | null> {
      const accept = (request.filters ?? OFFICE_FILTERS)
        .flatMap((filter) => filter.extensions.map((extension) => `.${extension}`))
        .join(',');
      const picked = await pick(accept);
      if (picked === null) return null;
      return { fileName: picked.name, bytes: picked.bytes };
    },
    async save(request: SaveRequest): Promise<SaveOutcome> {
      const digest = await sha256Hex(request.bytes);
      const base = { byteLength: request.bytes.byteLength, digest } as const;
      if (savePicker !== undefined) {
        try {
          const picked = await savePicker(request);
          if (picked === null) {
            return { saved: false, reason: 'canceled', fileName: request.fileName, ...base };
          }
          return { saved: true, confirmation: 'written', fileName: picked.fileName, ...base };
        } catch (cause) {
          if (isAbortError(cause)) {
            return { saved: false, reason: 'canceled', fileName: request.fileName, ...base };
          }
          return {
            saved: false,
            reason: 'failed',
            fileName: request.fileName,
            error: `저장에 실패했습니다: ${cause instanceof Error ? cause.message : String(cause)}`,
            ...base,
          };
        }
      }
      // `<a download>` 폴백 — 바이트는 브라우저에 넘어갔지만 쓰기 완료·취소는 알 수 없다.
      deps.download(request.bytes, request.fileName, request.mediaType);
      return {
        saved: true,
        confirmation: 'download',
        fileName: request.fileName,
        ...base,
      };
    },
    onDrop(): null {
      return null;
    },
  };
}

/** 데스크톱 호스트 — Tauri 대화상자·FS 플러그인을 감싼 최소 표면. */
export interface DesktopBridge {
  openDialog(request: { title?: string; filters?: readonly FileFilter[] }): Promise<string | null>;
  saveDialog(request: {
    title?: string;
    defaultPath: string;
    filters?: readonly FileFilter[];
  }): Promise<string | null>;
  readFile(path: string): Promise<Uint8Array>;
  writeFile(path: string, bytes: Uint8Array): Promise<void>;
  /** 경로에서 표시용 파일 이름만 뽑는다(플러그인 없이도 동작해야 하므로 주입). */
  basename(path: string): string;
  /** OS 드롭 이벤트의 경로 목록 구독. */
  onDropPaths(listener: (paths: readonly string[]) => void): () => void;
}

/** 데스크톱(WebView)용 어댑터 — 같은 계약, 다른 호스트. */
export function createDesktopFileAccess(bridge: DesktopBridge): FileAccessAdapter {
  return {
    kind: 'desktop',
    capabilities: {
      nativeDialog: true,
      pathIO: true,
      download: false,
      dragDropPaths: true,
    },
    async open(request: OpenRequest = {}): Promise<OpenedFile | null> {
      const path = await bridge.openDialog({
        ...(request.title === undefined ? {} : { title: request.title }),
        filters: request.filters ?? OFFICE_FILTERS,
      });
      if (path === null) return null;
      const bytes = await bridge.readFile(path);
      return { fileName: bridge.basename(path), bytes, path };
    },
    async save(request: SaveRequest): Promise<SaveOutcome> {
      const digest = await sha256Hex(request.bytes);
      const path = await bridge.saveDialog({
        ...(request.title === undefined ? {} : { title: request.title }),
        defaultPath: request.fileName,
        filters: request.filters ?? filtersFor(request.fileName),
      });
      if (path === null) {
        return {
          saved: false,
          reason: 'canceled',
          fileName: request.fileName,
          byteLength: request.bytes.byteLength,
          digest,
        };
      }
      try {
        await bridge.writeFile(path, request.bytes);
      } catch (cause) {
        // 대화상자는 고른 뒤 쓰기가 실패한 경우 — 취소가 아니라 실패다.
        return {
          saved: false,
          reason: 'failed',
          fileName: request.fileName,
          byteLength: request.bytes.byteLength,
          digest,
          error: `파일을 쓰지 못했습니다: ${cause instanceof Error ? cause.message : String(cause)}`,
        };
      }
      return {
        saved: true,
        confirmation: 'written',
        fileName: bridge.basename(path),
        byteLength: request.bytes.byteLength,
        digest,
        path,
      };
    },
    onDrop(listener, onError): () => void {
      return bridge.onDropPaths((paths) => {
        const target = paths.find((path) => isOfficeFileName(path));
        if (target === undefined) return;
        void bridge
          .readFile(target)
          .then((bytes) => listener({ fileName: bridge.basename(target), bytes, path: target }))
          .catch((cause: unknown) => onError?.(cause));
      });
    },
  };
}

/**
 * Tauri 브리지를 첫 사용 시점에 불러오는 어댑터 — 웹 번들이 플러그인 코드를 즉시 싣지 않고,
 * 데스크톱에서도 대화상자를 열기 전까지는 IPC를 건드리지 않는다.
 */
export function createLazyDesktopFileAccess(load: () => Promise<FileAccessAdapter>): FileAccessAdapter {
  let adapter: FileAccessAdapter | null = null;
  let pending: Promise<FileAccessAdapter> | null = null;
  const resolve = async (): Promise<FileAccessAdapter> => {
    if (adapter !== null) return adapter;
    pending ??= load();
    adapter = await pending;
    return adapter;
  };
  const unsubscribers = new Set<() => void>();
  return {
    kind: 'desktop',
    capabilities: {
      nativeDialog: true,
      pathIO: true,
      download: false,
      dragDropPaths: true,
    },
    open: async (request?: OpenRequest) => (await resolve()).open(request),
    save: async (request: SaveRequest) => (await resolve()).save(request),
    onDrop(listener, onError): () => void {
      let unsubscribe: (() => void) | null = null;
      let cancelled = false;
      void resolve().then((resolved) => {
        if (cancelled) return;
        unsubscribe = resolved.onDrop(listener, onError);
        unsubscribers.add(() => unsubscribe?.());
      });
      return () => {
        cancelled = true;
        unsubscribe?.();
      };
    },
  };
}

/** Tauri WebView 안에서 실행 중인가 — 런타임 감지의 유일한 지점. */
export function isTauriRuntime(): boolean {
  if (typeof window === 'undefined') return false;
  const candidate = window as unknown as Record<string, unknown>;
  return '__TAURI_INTERNALS__' in candidate || '__TAURI__' in candidate;
}
