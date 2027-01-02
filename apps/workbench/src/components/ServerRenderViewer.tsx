import { useEffect, useState } from 'react';

import {
  ArtifactApiError,
  getArtifactRenderMeta,
  getArtifactRenderPageUrl,
  type ArtifactRenderMeta,
} from '../agent/artifact-client';

export interface ServerRenderViewerProps {
  readonly sessionId: string;
  readonly artifactId: string;
  readonly kind: 'docx' | 'pptx';
  /** PPTX: 1-based slide page number synced with slide selector. */
  readonly currentPage?: number;
  readonly onPageChange?: (page: number) => void;
  readonly zoom: number;
  readonly dpi?: number;
  readonly onUnavailable?: (reason: string) => void;
  /** 서버 렌더가 503/미지원/오류일 때 렌더링할 Plan B JS 폴백 뷰어. */
  readonly fallback?: React.ReactNode;
}

/**
 * Track 1 서버 LibreOffice Headless 고화질 PNG 페이지 뷰어.
 *
 * 웹/서버 모드(`!isTauriDesktop()`)에서만 사용되며,
 * `/render/meta`가 503 또는 미지원 응답을 주면 자동으로 Plan B JS 뷰어(`fallback`)로 전환한다.
 */
export default function ServerRenderViewer({
  sessionId,
  artifactId,
  kind,
  currentPage = 1,
  onPageChange,
  zoom,
  dpi = 150,
  onUnavailable,
  fallback,
}: ServerRenderViewerProps): React.JSX.Element {
  const [meta, setMeta] = useState<ArtifactRenderMeta | null>(null);
  const [status, setStatus] = useState<'loading' | 'ready' | 'unavailable'>('loading');
  const [reason, setReason] = useState<string>('');
  const [localPage, setLocalPage] = useState<number>(Math.max(1, currentPage));
  const [imageError, setImageError] = useState<boolean>(false);

  useEffect(() => {
    setLocalPage(Math.max(1, currentPage));
  }, [currentPage]);

  useEffect(() => {
    let cancelled = false;
    setStatus('loading');
    setReason('');
    setMeta(null);
    setImageError(false);

    void getArtifactRenderMeta(sessionId, artifactId, dpi)
      .then((result) => {
        if (cancelled) return;
        if (!result || result.pageCount <= 0) {
          const msg = '렌더링된 페이지가 없습니다.';
          setStatus('unavailable');
          setReason(msg);
          onUnavailable?.(msg);
          return;
        }
        setMeta(result);
        setStatus('ready');
      })
      .catch((cause: unknown) => {
        if (cancelled) return;
        const msg =
          cause instanceof ArtifactApiError && cause.status === 503
            ? '서버 LibreOffice 렌더러가 비활성 상태입니다.'
            : cause instanceof Error
              ? cause.message
              : String(cause);
        setStatus('unavailable');
        setReason(msg);
        onUnavailable?.(msg);
      });

    return () => {
      cancelled = true;
    };
  }, [sessionId, artifactId, dpi, onUnavailable]);

  if (status === 'unavailable' || imageError) {
    if (fallback !== undefined) {
      return <>{fallback}</>;
    }
    return (
      <div className="planb-viewer planb-viewer--error" data-testid="server-render-unavailable" role="status">
        서버 고화질 렌더링을 사용할 수 없습니다: {reason || '이미지 로드 실패'}
      </div>
    );
  }

  if (status === 'loading' || meta === null) {
    return (
      <div className="planb-viewer planb-viewer--loading" data-testid="server-render-loading" role="status">
        서버 고화질 원본 페이지를 생성하는 중…
      </div>
    );
  }

  const pageCount = meta.pageCount;
  const activePage = Math.max(1, Math.min(localPage, pageCount));
  const scale = Math.max(0.25, Math.min(3, zoom / 100));

  const goTo = (next: number): void => {
    const clamped = Math.max(1, Math.min(next, pageCount));
    setLocalPage(clamped);
    onPageChange?.(clamped);
  };

  return (
    <div
      className={`server-render server-render--${kind}`}
      data-testid="server-render-viewer"
      data-page-count={pageCount}
      data-dpi={meta.dpi}
    >
      <div className="server-render__bar">
        <span className="server-render__badge">LibreOffice 고화질 원본 ({meta.dpi} DPI)</span>
        <div className="server-render__nav">
          <button
            type="button"
            className="btn btn--tiny"
            disabled={activePage <= 1}
            onClick={() => goTo(activePage - 1)}
            data-testid="server-render-prev"
          >
            이전
          </button>
          <span className="server-render__counter" data-testid="server-render-counter">
            {activePage} / {pageCount}
          </span>
          <button
            type="button"
            className="btn btn--tiny"
            disabled={activePage >= pageCount}
            onClick={() => goTo(activePage + 1)}
            data-testid="server-render-next"
          >
            다음
          </button>
        </div>
      </div>

      {kind === 'pptx' ? (
        <div className="server-render__stage">
          <img
            key={`${meta.sha256}:${activePage}`}
            src={getArtifactRenderPageUrl(sessionId, artifactId, activePage, meta.dpi)}
            alt={`슬라이드 ${activePage} / ${pageCount}`}
            className="server-render__page"
            style={{ width: `${Math.round(960 * scale)}px` }}
            onError={() => setImageError(true)}
            data-testid="server-render-image"
          />
        </div>
      ) : (
        <div className="server-render__pages">
          {Array.from({ length: pageCount }, (_, i) => i + 1).map((pageNum) => (
            <figure
              key={`${meta.sha256}:${pageNum}`}
              className={`server-render__sheet${pageNum === activePage ? ' server-render__sheet--active' : ''}`}
              onClick={() => goTo(pageNum)}
            >
              <img
                src={getArtifactRenderPageUrl(sessionId, artifactId, pageNum, meta.dpi)}
                alt={`페이지 ${pageNum} / ${pageCount}`}
                className="server-render__page"
                style={{ width: `${Math.round(794 * scale)}px` }}
                loading={pageNum > 2 ? 'lazy' : 'eager'}
                onError={() => setImageError(true)}
              />
              <figcaption className="server-render__caption">{pageNum} / {pageCount}</figcaption>
            </figure>
          ))}
        </div>
      )}
    </div>
  );
}
