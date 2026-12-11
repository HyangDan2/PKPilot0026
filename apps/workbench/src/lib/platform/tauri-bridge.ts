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
import { basenameOf, createDesktopFileAccess } from './file-access';

type DialogFilter = { name: string; extensions: string[] };

function toDialogFilters(filters: readonly FileFilter[] | undefined): DialogFilter[] | undefined {
  return filters?.map((filter) => ({ name: filter.name, extensions: [...filter.extensions] }));
}

/** 실제 Tauri WebView에서 쓰는 어댑터를 만든다. */
export async function loadTauriFileAccess(): Promise<FileAccessAdapter> {
  const [dialog, fs, webview] = await Promise.all([
    import('@tauri-apps/plugin-dialog'),
    import('@tauri-apps/plugin-fs'),
    import('@tauri-apps/api/webview'),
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
    readFile: (path) => fs.readFile(path),
    writeFile: (path, bytes) => fs.writeFile(path, bytes),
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
