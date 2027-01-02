import { useEffect, useRef, useState } from 'react';
import { init } from 'pptx-preview';
import type PPTXPreviewer from 'pptx-preview/dist/previewer/index';

export interface PlanBPptxViewerProps {
  readonly bytes: Uint8Array;
  readonly slideIndex: number;
  readonly zoom: number;
  readonly slideSize?: { readonly widthIn: number; readonly heightIn: number };
  readonly onSlideCount?: (count: number) => void;
  readonly onError?: (message: string) => void;
  readonly fallback?: React.ReactNode;
}

const BASE_WIDTH = 960;

/**
 * Plan B 고화질 PPTX 뷰어 (`pptx-preview`).
 *
 * `init(container, { width, height, mode: 'slide' })` + `load(arrayBuffer)` +
 * `renderSingleSlide(slideIndex)`로 왼쪽 슬라이드 탭/썸네일과 동기화한다.
 * 파싱에 실패하면 기존 편집형 `PptxPreview`(`fallback`)로 안전하게 폴백한다.
 */
export default function PlanBPptxViewer({
  bytes,
  slideIndex,
  zoom,
  slideSize,
  onSlideCount,
  onError,
  fallback,
}: PlanBPptxViewerProps): React.JSX.Element {
  const containerRef = useRef<HTMLDivElement>(null);
  const previewerRef = useRef<PPTXPreviewer | null>(null);
  const [status, setStatus] = useState<'loading' | 'ready' | 'error'>('loading');
  const [errorMsg, setErrorMsg] = useState<string>('');
  const [slideCount, setSlideCount] = useState<number>(0);

  const aspectRatio =
    slideSize !== undefined && slideSize.widthIn > 0 && slideSize.heightIn > 0
      ? slideSize.heightIn / slideSize.widthIn
      : 9 / 16;
  const renderWidth = BASE_WIDTH;
  const renderHeight = Math.max(360, Math.round(BASE_WIDTH * aspectRatio));

  useEffect(() => {
    const container = containerRef.current;
    if (container === null) return;

    let cancelled = false;
    setStatus('loading');
    setErrorMsg('');
    container.innerHTML = '';

    let instance: PPTXPreviewer | null = null;
    try {
      instance = init(container, {
        width: renderWidth,
        height: renderHeight,
        mode: 'slide',
      });
      previewerRef.current = instance;
    } catch (cause) {
      const msg = cause instanceof Error ? cause.message : String(cause);
      setStatus('error');
      setErrorMsg(msg);
      onError?.(msg);
      return;
    }

    const buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
    void instance
      .load(buffer)
      .then(() => {
        if (cancelled || instance === null) return;
        const count = instance.slideCount;
        setSlideCount(count);
        onSlideCount?.(count);
        if (count > 0) {
          const clamped = Math.max(0, Math.min(slideIndex, count - 1));
          instance.renderSingleSlide(clamped);
        }
        setStatus('ready');
      })
      .catch((cause: unknown) => {
        if (cancelled) return;
        const msg = cause instanceof Error ? cause.message : String(cause);
        setStatus('error');
        setErrorMsg(msg);
        onError?.(msg);
      });

    return () => {
      cancelled = true;
      try {
        instance?.destroy();
      } catch {
        // ignore cleanup error
      }
      if (previewerRef.current === instance) {
        previewerRef.current = null;
      }
      container.innerHTML = '';
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [bytes, renderWidth, renderHeight]);

  // 슬라이드 인덱스 동기화
  useEffect(() => {
    const instance = previewerRef.current;
    if (status !== 'ready' || instance === null || slideCount <= 0) return;
    const clamped = Math.max(0, Math.min(slideIndex, slideCount - 1));
    try {
      instance.renderSingleSlide(clamped);
    } catch {
      // ignore out-of-range render
    }
  }, [slideIndex, slideCount, status]);

  if (status === 'error' && fallback !== undefined) {
    return (
      <div className="planb-viewer planb-viewer--fallback" data-testid="planb-pptx-fallback">
        <div className="planb-viewer__notice" role="status">
          고화질 뷰어 파싱을 건너뛰고 편집 뷰로 표시합니다{errorMsg ? ` (${errorMsg})` : ''}.
        </div>
        {fallback}
      </div>
    );
  }

  const scale = Math.max(0.25, Math.min(3, zoom / 100));
  const scaledWidth = Math.round(renderWidth * scale);
  const scaledHeight = Math.round(renderHeight * scale);

  return (
    <div
      className="planb-viewer planb-viewer--pptx"
      data-testid="planb-pptx-viewer"
      data-status={status}
    >
      {status === 'loading' ? (
        <div className="planb-viewer__status" role="status">
          슬라이드 원본 레이아웃을 렌더링하는 중…
        </div>
      ) : null}
      {status === 'error' ? (
        <div className="planb-viewer__error" role="alert">
          원본 고화질 PPTX 뷰어로 렌더링하지 못했습니다: {errorMsg}
        </div>
      ) : null}
      <div
        className="planb-pptx__viewport"
        style={{ width: `${scaledWidth}px`, height: `${scaledHeight}px` }}
      >
        <div
          ref={containerRef}
          className="planb-pptx__canvas"
          style={{
            width: `${renderWidth}px`,
            height: `${renderHeight}px`,
            transform: `scale(${scale})`,
            transformOrigin: 'top left',
          }}
        />
      </div>
    </div>
  );
}
