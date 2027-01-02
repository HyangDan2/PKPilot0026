/**
 * Tauri v2 브리지 (WO-0005B B502~B504).
 *
 * `@tauri-apps/*` 패키지는 **동적 import**로만 부른다 — 웹 번들은 이 파일을 실행하지 않고,
 * 데스크톱에서도 사용자가 처음 열기/저장/드롭을 할 때 IPC가 초기화된다.
 *
 * 여기서 하는 일은 플러그인 호출을 `DesktopBridge` 표면으로 옮기는 것뿐이다. 문서 바이트를
 * 해석·가공하는 코드는 한 줄도 없다(엔진은 TypeScript 쪽에 그대로 있다).
 */
import type { DesktopBridge, FileAccessAdapter, FileFilter } from './file-access';
import { basenameOf, createDesktopFileAccess, sha256Hex } from './file-access';

type DialogFilter = { name: string; extensions: string[] };

/**
 * R2.0 P1-1 — 셸이 "사용자가 연 파일"로 기록하는 호스트 원장에 경로·sha256을 남긴다.
 * 호스트(`apps/desktop/host`)는 이 기록과 지문이 일치하는 파일만 MCP 허용 목록(addDocument)에
 * 넣는다. 호스트가 없거나 응답하지 않아도 파일 열기/저장은 그대로 진행한다(조용히 무시).
 */
async function noteOpenedFileToHost(
  core: { invoke<T>(cmd: string, args?: Record<string, unknown>): Promise<T> },
  path: string,
  bytes: Uint8Array,
): Promise<void> {
  try {
    const digest = await sha256Hex(bytes);
    await core.invoke('mcp_host_call', {
      method: 'noteOpenedFile',
      params: {
        path,
        sha256: `sha256:${digest}`,
        fileName: basenameOf(path),
        byteLength: bytes.byteLength,
      },
    });
  } catch {
    /* 네이티브 호스트가 없는 환경(개발 웹 등)에서는 그냥 넘어간다 */
  }
}

function toDialogFilters(filters: readonly FileFilter[] | undefined): DialogFilter[] | undefined {
  return filters?.map((filter) => ({ name: filter.name, extensions: [...filter.extensions] }));
}

/** 실제 Tauri WebView에서 쓰는 어댑터를 만든다. */
export async function loadTauriFileAccess(): Promise<FileAccessAdapter> {
  const [dialog, fs, webview, core] = await Promise.all([
    import('@tauri-apps/plugin-dialog'),
    import('@tauri-apps/plugin-fs'),
    import('@tauri-apps/api/webview'),
    import('@tauri-apps/api/core'),
  ]);

  const bridge: DesktopBridge = {
    async openDialog(request) {
      const selected = await dialog.open({
        multiple: false,
        directory: false,
        title: request.title ?? 'Office 문서 열기',
        ...(request.filters === undefined ? {} : { filters: toDialogFilters(request.filters) }),
      });
      return typeof selected === 'string' ? selected : null;
    },
    async saveDialog(request) {
      const selected = await dialog.save({
        defaultPath: request.defaultPath,
        title: request.title ?? '내보내기',
        ...(request.filters === undefined ? {} : { filters: toDialogFilters(request.filters) }),
      });
      return typeof selected === 'string' ? selected : null;
    },
    readFile: async (path) => {
      const bytes = await fs.readFile(path);
      await noteOpenedFileToHost(core, path, bytes);
      return bytes;
    },
    writeFile: async (path, bytes) => {
      await fs.writeFile(path, bytes);
      await noteOpenedFileToHost(core, path, bytes);
    },
    basename: basenameOf,
    onDropPaths(listener) {
      let unlisten: (() => void) | null = null;
      let disposed = false;
      void webview
        .getCurrentWebview()
        .onDragDropEvent((event) => {
          if (event.payload.type !== 'drop') return;
          listener(event.payload.paths);
        })
        .then((off) => {
          if (disposed) off();
          else unlisten = off;
        });
      return () => {
        disposed = true;
        unlisten?.();
      };
    },
  };

  return createDesktopFileAccess(bridge);
}
