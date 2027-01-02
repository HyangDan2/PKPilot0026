import { useEffect, useRef, useState } from 'react';

import {
  detectExternalOffice,
  exportFromMacIWork,
  isTauriDesktop,
  onExternalOfficeFileChanged,
  openInExternalOffice,
  openMacQuickLook,
  safeSaveExternalOffice,
  type DetectedOfficeApp,
  type ExternalOfficeKind,
} from '../lib/external-office-bridge';

export interface ExternalOfficeBarProps {
  readonly kind: ExternalOfficeKind;
  readonly fileName: string;
  /** 현재 문서를 OOXML Uint8Array로 내보내는 콜백. */
  readonly getDocumentBytes: () => Promise<Uint8Array | null>;
  /** 외부 오피스에서 편집·내보내기된 바이트를 워크벤치에 다시 불러오는 콜백. */
  readonly onReloadBytes: (name: string, bytes: Uint8Array) => Promise<void>;
  readonly onNotice?: (notice: { readonly kind: 'ok' | 'error'; readonly text: string }) => void;
}

interface WatchedSession {
  readonly watchedPath: string;
  readonly appUsed: string;
  readonly requiresAppleScriptExport: boolean;
}

interface StagedConflict {
  readonly path: string;
  readonly stagedPath: string;
  readonly reason: string | null;
}

function iWorkImportLabel(appName: string, kind: ExternalOfficeKind): string {
  if (/keynote/i.test(appName)) return 'Keynote에서 가져오기';
  if (/numbers/i.test(appName)) return 'Numbers에서 가져오기';
  if (/pages/i.test(appName)) return 'Pages에서 가져오기';
  return kind === 'pptx' ? 'Keynote에서 가져오기' : kind === 'xlsx' ? 'Numbers에서 가져오기' : 'Pages에서 가져오기';
}

/**
 * Track 2 Desktop Standalone 외부 오피스 실행/동기화 컨트롤 바.
 *
 * `isTauriDesktop()`이 true일 때만 표시된다.
 * - `[외부 오피스로 열기]` 드롭다운 (OS에 설치된 앱 자동 탐지)
 * - macOS iWork(Keynote/Numbers/Pages)로 열었을 때 `[...에서 가져오기]` AppleScript 내보내기 버튼
 * - macOS `[Quick Look 미리보기]` 버튼
 * - `safeSaveExternalOffice`가 `status === 'staged'`(.revN 충돌 병합)를 반환했을 때 병합 안내 배너
 */
export function ExternalOfficeBar({
  kind,
  fileName,
  getDocumentBytes,
  onReloadBytes,
  onNotice,
}: ExternalOfficeBarProps): React.JSX.Element | null {
  const desktop = isTauriDesktop();
  const [os, setOs] = useState<string>('');
  const [apps, setApps] = useState<readonly DetectedOfficeApp[]>([]);
  const [menuOpen, setMenuOpen] = useState(false);
  const [busy, setBusy] = useState(false);
  const [watched, setWatched] = useState<WatchedSession | null>(null);
  const [staged, setStaged] = useState<StagedConflict | null>(null);
  const menuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!desktop) return;
    let cancelled = false;
    setWatched(null);
    setStaged(null);
    void detectExternalOffice(kind)
      .then((res) => {
        if (cancelled) return;
        setOs(res.os);
        setApps(res.apps);
      })
      .catch(() => {
        if (!cancelled) setApps([]);
      });
    return () => {
      cancelled = true;
    };
  }, [desktop, kind]);

  useEffect(() => {
    if (!menuOpen) return;
    const onPointerDown = (event: PointerEvent): void => {
      if (menuRef.current !== null && !menuRef.current.contains(event.target as Node)) {
        setMenuOpen(false);
      }
    };
    const onKeyDown = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') setMenuOpen(false);
    };
    document.addEventListener('pointerdown', onPointerDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [menuOpen]);

  // 외부 오피스에서 저장된 파일 변경 이벤트 감지
  useEffect(() => {
    if (!desktop || watched === null) return;
    let unlisten: (() => void) | null = null;
    let active = true;
    void onExternalOfficeFileChanged((ev) => {
      if (!active || ev.path !== watched.watchedPath) return;
      void onReloadBytes(fileName, ev.bytes).then(() => {
        onNotice?.({ kind: 'ok', text: `${watched.appUsed}에서 저장된 변경 사항을 반영했습니다.` });
      });
    }).then((fn) => {
      if (active) {
        unlisten = fn;
      } else {
        fn();
      }
    });
    return () => {
      active = false;
      unlisten?.();
    };
  }, [desktop, watched, fileName, onReloadBytes, onNotice]);

  if (!desktop) return null;

  const handleOpenExternal = async (app?: DetectedOfficeApp): Promise<void> => {
    setMenuOpen(false);
    setBusy(true);
    try {
      const bytes = await getDocumentBytes();
      if (bytes === null) {
        onNotice?.({ kind: 'error', text: '열린 문서를 내보낼 수 없습니다.' });
        return;
      }
      const res = await openInExternalOffice({
        bytes,
        filename: fileName,
        kind,
        ...(app === undefined ? {} : { appId: app.id }),
      });
      setWatched(res);
      setStaged(null);
      onNotice?.({ kind: 'ok', text: `${res.appUsed}에서 문서를 열었습니다.` });
    } catch (cause) {
      onNotice?.({ kind: 'error', text: `외부 오피스 열기 실패: ${cause instanceof Error ? cause.message : String(cause)}` });
    } finally {
      setBusy(false);
    }
  };

  const handleImportFromIWork = async (): Promise<void> => {
    if (watched === null) return;
    setBusy(true);
    try {
      const res = await exportFromMacIWork(watched.appUsed, watched.watchedPath, kind);
      const saveRes = await safeSaveExternalOffice(watched.watchedPath, res.bytes);
      if (saveRes.status === 'staged' && saveRes.stagedPath !== null) {
        setStaged({
          path: saveRes.path,
          stagedPath: saveRes.stagedPath,
          reason: saveRes.reason,
        });
      } else {
        setStaged(null);
      }
      await onReloadBytes(fileName, res.bytes);
      onNotice?.({ kind: 'ok', text: `${res.appName}에서 최신 문서를 가져왔습니다.` });
    } catch (cause) {
      onNotice?.({
        kind: 'error',
        text: `iWork 가져오기 실패: ${cause instanceof Error ? cause.message : String(cause)}`,
      });
    } finally {
      setBusy(false);
    }
  };

  const handleQuickLook = async (): Promise<void> => {
    setBusy(true);
    try {
      const bytes = await getDocumentBytes();
      if (bytes === null) return;
      await openMacQuickLook({ bytes, filename: fileName });
    } catch (cause) {
      onNotice?.({
        kind: 'error',
        text: `Quick Look 열기 실패: ${cause instanceof Error ? cause.message : String(cause)}`,
      });
    } finally {
      setBusy(false);
    }
  };

  const isMac = os.toLowerCase().includes('mac') || os.toLowerCase() === 'darwin';

  return (
    <div className="ext-office" data-testid="external-office-bar">
      <div className="menu ext-office__menu" ref={menuRef}>
        <button
          type="button"
          className="btn btn--tiny ext-office__trigger"
          disabled={busy}
          aria-haspopup="menu"
          aria-expanded={menuOpen}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => {
            if (apps.length <= 1) {
              void handleOpenExternal(apps[0]);
            } else {
              setMenuOpen((open) => !open);
            }
          }}
          data-testid="btn-external-office"
        >
          외부 오피스로 열기{apps.length > 1 ? ' ▾' : ''}
        </button>
        {menuOpen ? (
          <div className="menu__list menu__list--end" role="menu" data-testid="external-office-menu">
            {apps.map((app) => (
              <button
                key={app.id}
                type="button"
                role="menuitem"
                className="menu__item"
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => void handleOpenExternal(app)}
                data-testid={`external-office-app-${app.id}`}
              >
                <span className="menu__item-main">
                  {app.name}
                  {app.isDefault ? ' (기본)' : ''}
                  {app.isPreviewOnly ? ' · 미리보기' : ''}
                </span>
              </button>
            ))}
          </div>
        ) : null}
      </div>

      {watched !== null && watched.requiresAppleScriptExport ? (
        <button
          type="button"
          className="btn btn--tiny btn--primary"
          disabled={busy}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => void handleImportFromIWork()}
          data-testid="btn-iwork-import"
        >
          {iWorkImportLabel(watched.appUsed, kind)}
        </button>
      ) : null}

      {isMac ? (
        <button
          type="button"
          className="btn btn--tiny"
          disabled={busy}
          onMouseDown={(e) => e.preventDefault()}
          onClick={() => void handleQuickLook()}
          data-testid="btn-quick-look"
        >
          Quick Look 미리보기
        </button>
      ) : null}

      {staged !== null ? (
        <div className="ext-office__staged" role="status" data-testid="external-office-staged-banner">
          <span>
            파일이 외부 앱에서 잠겨 있어 <code>{staged.stagedPath}</code>에 안전 저장(.revN)되었습니다.
            {staged.reason ? ` (${staged.reason})` : ''}
          </span>
          <button
            type="button"
            className="btn btn--tiny"
            onClick={() => setStaged(null)}
            data-testid="btn-staged-dismiss"
          >
            확인
          </button>
        </div>
      ) : null}
    </div>
  );
}
