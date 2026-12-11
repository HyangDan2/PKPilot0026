import type { Theme } from '../lib/theme';

interface HeaderProps {
  readonly theme: Theme;
  readonly onToggleTheme: () => void;
  readonly sheetCount: number;
  readonly formulaCount: number;
  readonly fileName: string;
  readonly dirty: boolean;
  /** 시트/수식 대신 보여줄 요약(PPTX·DOCX 화면). */
  readonly metrics?: string;
}

export function Header({
  theme,
  onToggleTheme,
  sheetCount,
  formulaCount,
  fileName,
  dirty,
  metrics,
}: HeaderProps): React.JSX.Element {
  const isDark = theme === 'dark';
  return (
    <header className="header" data-testid="app-header">
      <div className="brand">
        <span className="brand__mark" aria-hidden="true">HD²</span>
        <div>
          <h1 className="brand__title">Office Standalone</h1>
          <span className="brand__sub">HD2Lab · R1.0 · Workbench</span>
        </div>
      </div>

      <span className="chip chip--accent">WO-0005B</span>
      <span className="chip chip--wide">
        <span className="chip__dot" aria-hidden="true" />
        {metrics ?? `시트 ${sheetCount} · 수식 ${formulaCount}`}
      </span>
      <span className="chip chip--wide chip--file" title="현재 문서" data-testid="header-file">
        <span className={`chip__dot${dirty ? ' chip__dot--dirty' : ''}`} aria-hidden="true" />
        {fileName}
        {dirty ? ' · 편집됨' : ''}
      </span>

      <span className="header__spacer" />

      <div className="header__meta">
        <span className="chip chip--ok chip--wide">
          <span className="chip__dot" aria-hidden="true" />
          브라우저 엔진
        </span>
        <button
          type="button"
          className="icon-btn"
          onClick={onToggleTheme}
          aria-label={isDark ? '라이트 테마로 전환' : '다크 테마로 전환'}
          aria-pressed={isDark}
          title={isDark ? '라이트 테마' : '다크 테마'}
          data-testid="theme-toggle"
        >
          {isDark ? (
            <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" aria-hidden="true">
              <circle cx="12" cy="12" r="4.2" />
              <path d="M12 2.6v2.2M12 19.2v2.2M2.6 12h2.2M19.2 12h2.2M5.4 5.4l1.6 1.6M17 17l1.6 1.6M18.6 5.4L17 7M7 17l-1.6 1.6" strokeLinecap="round" />
            </svg>
          ) : (
            <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" aria-hidden="true">
              <path d="M20.5 14.3A8.6 8.6 0 0 1 9.7 3.5a8.6 8.6 0 1 0 10.8 10.8Z" strokeLinejoin="round" />
            </svg>
          )}
        </button>
      </div>
    </header>
  );
}
