import { useEffect, useRef, useState } from 'react';
import { renderAsync } from 'docx-preview';

export interface PlanBDocxViewerProps {
  readonly bytes: Uint8Array;
  readonly zoom: number;
  readonly fileName?: string;
  readonly onFallback?: () => void;
}

/**
 * Plan B 고화질 DOCX 뷰어 (`docx-preview`).
 *
 * 100% 에어갭 오프라인 환경에서 외부 CDN/웹폰트 요청 없이
 * `ignoreFonts: true` + `useBase64URL: true`로 원본 A4 다중 페이지 레이아웃을 렌더링한다.
 */
export default function PlanBDocxViewer({
  bytes,
  zoom,
  fileName,
  onFallback,
}: PlanBDocxViewerProps): React.JSX.Element {
  const bodyRef = useRef<HTMLDivElement>(null);
  const styleRef = useRef<HTMLDivElement>(null);
  const [status, setStatus] = useState<'loading' | 'ready' | 'error'>('loading');
  const [errorMsg, setErrorMsg] = useState<string>('');

  useEffect(() => {
    const bodyEl = bodyRef.current;
    const styleEl = styleRef.current;
    if (bodyEl === null || styleEl === null) return;

    let cancelled = false;
    setStatus('loading');
    setErrorMsg('');
    bodyEl.innerHTML = '';
    styleEl.innerHTML = '';

    const copy = new Uint8Array(bytes.byteLength);
    copy.set(bytes);
    const blob = new Blob([copy], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });

    void renderAsync(blob, bodyEl, styleEl, {
      inWrapper: true,
      hideWrapperOnPrint: false,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: true,
      breakPages: true,
      debug: false,
      experimental: false,
      className: 'planb-docx',
      trimXmlDeclaration: true,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      renderEndnotes: true,
      ignoreLastRenderedPageBreak: false,
      useBase64URL: true,
      renderChanges: false,
      renderComments: false,
      renderAltChunks: false,
    })
      .then(() => {
        if (!cancelled) setStatus('ready');
      })
      .catch((cause: unknown) => {
        if (cancelled) return;
        setStatus('error');
        setErrorMsg(cause instanceof Error ? cause.message : String(cause));
      });

    return () => {
      cancelled = true;
      bodyEl.innerHTML = '';
      styleEl.innerHTML = '';
    };
  }, [bytes]);

  const scale = Math.max(0.25, Math.min(3, zoom / 100));

  return (
    <div
      className="planb-viewer planb-viewer--docx"
      data-testid="planb-docx-viewer"
      data-status={status}
      aria-label={fileName ? `${fileName} 원본 고화질 미리보기` : 'DOCX 원본 고화질 미리보기'}
    >
      <div ref={styleRef} aria-hidden="true" />
      {status === 'loading' ? (
        <div className="planb-viewer__status" role="status">
          원본 문서 레이아웃을 렌더링하는 중…
        </div>
      ) : null}
      {status === 'error' ? (
        <div className="planb-viewer__error" role="alert">
          <p>원본 고화질 뷰어로 문서를 열지 못했습니다: {errorMsg}</p>
          {onFallback !== undefined ? (
            <button type="button" className="btn btn--tiny" onClick={onFallback}>
              편집 뷰로 전환
            </button>
          ) : null}
        </div>
      ) : null}
      <div
        className="planb-docx__stage"
        style={{
          transform: `scale(${scale})`,
          transformOrigin: 'top center',
          width: scale < 1 ? `${100 / scale}%` : '100%',
        }}
      >
        <div ref={bodyRef} className="planb-docx__body" />
      </div>
    </div>
  );
}
