import { useEffect, useRef, useState } from 'react';

import type { Theme } from '../lib/theme';
import type { UiMode } from '../lib/ui-mode';
import { Icon } from './Icon';

interface HeaderProps {
  readonly theme: Theme;
  readonly onToggleTheme: () => void;
  readonly sheetCount: number;
  readonly formulaCount: number;
  readonly fileName: string;
  readonly dirty: boolean;
  /** 저장 진행 중 — 제목 표시줄의 저장 상태를 "저장 중"으로 바꾼다. */
  readonly saving?: boolean;
  /** 비소멸 저장 실패 배너가 떠 있는 상태 — 제목 표시줄에 "저장 실패"를 남긴다. */
  readonly saveError?: boolean;
  /** 일반/개발자 모드 (요구사항 3). */
  readonly mode?: UiMode;
  readonly onToggleMode?: () => void;
  /** CSV 내보내기 — 일반 모드에서는 이 메뉴에만 있다. */
  readonly onExportCsv?: () => void;
  /** 시트/수식 대신 보여줄 요약(PPTX·DOCX 화면). */
  readonly metrics?: string;
}

/**
 * 컴팩트 타이틀 바 (WO-UI-0001 Phase 2 요구사항 1·6).
 *
 * 한 줄(42px)에 브랜드 · 문서 이름 · **저장 상태** · 테마 · 더보기를 담는다. 이전 헤더가
 * 상시 노출하던 WO 칩·엔진 칩·시트/수식 카운트는 개발자 모드에서만 보인다.
 */
export function Header({
  theme,
  onToggleTheme,
  sheetCount,
  formulaCount,
  fileName,
  dirty,
  saving = false,
  saveError = false,
  mode = 'standard',
  onToggleMode,
  onExportCsv,
  metrics,
}: HeaderProps): React.JSX.Element {
  const isDark = theme === 'dark';
  const developer = mode === 'developer';
  const [menuOpen, setMenuOpen] = useState(false);
  const menuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!menuOpen) return;
    const onPointerDown = (event: PointerEvent): void => {
      if (menuRef.current !== null && !menuRef.current.contains(event.target as Node)) setMenuOpen(false);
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

  const saveLabel = saving ? '저장 중…' : saveError ? '저장 실패' : dirty ? '저장 안 됨' : '저장됨';
  const saveState = saving ? 'saving' : saveError ? 'error' : dirty ? 'dirty' : 'saved';

  return (
    <header className="header" data-testid="app-header" data-mode={mode}>
      <div className="brand">
        <span className="brand__mark" aria-hidden="true">HD²</span>
        <h1 className="brand__title">Office Standalone</h1>
      </div>

      <div className="titlebar__doc" data-testid="header-file" title={fileName}>
        <span className="titlebar__name">{fileName}</span>
        {dirty ? <span className="titlebar__dirty">{' · 편집됨'}</span> : null}
      </div>

      <span
        className="save-state"
        data-testid="save-state"
        data-state={saveState}
        role="status"
        aria-live="polite"
      >
        <span className="save-state__dot" aria-hidden="true" />
        {saveLabel}
      </span>

      <span className="header__spacer" />

      {developer ? (
        <div className="header__dev" data-testid="dev-badge">
          <span className="chip chip--accent">WO-0005B</span>
          <span className="chip chip--wide">
            {metrics ?? `시트 ${sheetCount} · 수식 ${formulaCount}`}
          </span>
        </div>
      ) : null}

      {developer ? <span className="chip chip--ok dev-mode-chip">개발자 모드</span> : null}

      <div className="header__meta">
        <button
          type="button"
          className="icon-btn"
          onClick={onToggleTheme}
          aria-label={isDark ? '라이트 테마로 전환' : '다크 테마로 전환'}
          aria-pressed={isDark}
          title={isDark ? '라이트 테마' : '다크 테마'}
          data-testid="theme-toggle"
        >
          <Icon name={isDark ? 'sun' : 'moon'} size={16} />
        </button>

        <div className="menu" ref={menuRef}>
          <button
            type="button"
            className={`icon-btn${menuOpen ? ' icon-btn--on' : ''}`}
            aria-label="더보기"
            aria-haspopup="menu"
            aria-expanded={menuOpen}
            onClick={() => setMenuOpen((open) => !open)}
            data-testid="more-menu"
            title="더보기"
          >
            <Icon name="more" size={17} />
          </button>
          {menuOpen ? (
            <div className="menu__list" role="menu" data-testid="more-menu-list">
              {onExportCsv === undefined ? null : (
                <button
                  type="button"
                  role="menuitem"
                  className="menu__item"
                  data-testid="menu-export-csv"
                  onClick={() => {
                    setMenuOpen(false);
                    onExportCsv();
                  }}
                >
                  <Icon name="download" size={15} />
                  CSV로 내보내기
                </button>
              )}
              {onToggleMode === undefined ? null : (
                <button
                  type="button"
                  role="menuitemcheckbox"
                  aria-checked={developer}
                  className="menu__item"
                  data-testid="mode-toggle"
                  onClick={() => {
                    setMenuOpen(false);
                    onToggleMode();
                  }}
                >
                  <Icon name="sliders" size={15} />
                  개발자 모드
                  <span className="menu__state">{developer ? '켜짐' : '꺼짐'}</span>
                </button>
              )}
              {developer ? (
                <p className="menu__hint">개발자 모드는 검사기·명령 패널·트랜잭션을 엽니다.</p>
              ) : null}
            </div>
          ) : null}
        </div>
      </div>
    </header>
  );
}
