import { useEffect, useRef, useState } from 'react';

import type { Theme } from '../lib/theme';
import type { UiMode } from '../lib/ui-mode';
import { Icon } from './Icon';
import { MenuBar } from './MenuBar';
import type { MenuDefinition } from './MenuBar';

export type HeaderFormat = 'xlsx' | 'pptx' | 'docx';

/** XLSX 그리드 클립보드 — Edit 메뉴에서 그리드와 같은 핸들러를 호출한다. */
export interface XlsxEditCommands {
  readonly onCut: () => void;
  readonly onCopy: () => void;
  readonly onPaste: () => void;
  readonly onClear: () => void;
}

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
  /** CSV 내보내기 — 파일 메뉴(XLSX 전용). */
  readonly onExportCsv?: () => void;
  /** 현재 문서 형식 — 파일/편집 메뉴의 항목이 형식별로 갈린다. */
  readonly format: HeaderFormat;
  /** 왼쪽 탐색기 토글 — 내비게이션과 파일 동작을 분리한다(R1.3). */
  readonly leftPanel: 'open' | 'rail';
  readonly onToggleLeft: () => void;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly onUndo: () => void;
  readonly onRedo: () => void;
  readonly onNewWorkbook: () => void;
  readonly onNewPresentation: () => void;
  readonly onNewDocument: () => void;
  readonly onOpen: () => void;
  readonly onSave: () => void;
  /** R1.3 Gate 2 — 다른 이름으로 저장·문서 닫기(앱 파일 계약 경유). */
  readonly onSaveAs?: () => void;
  readonly onClose?: () => void;
  /** 열린 문서가 있는가 — 닫힘 화면에서는 저장·닫기 메뉴 항목을 비활성화한다. */
  readonly hasDocument?: boolean;
  /** XLSX 되돌리기/잘라내기/복사/붙여넣기/지우기 — 편집 메뉴 전용. */
  readonly xlsxEdit?: XlsxEditCommands;
  /** 시트/수식 대신 보여줄 요약(PPTX·DOCX 화면). */
  readonly metrics?: string;
  /** R2.0 선택 모듈 — MCP 연동 설정 패널 열기(더보기 메뉴). */
  readonly onOpenMcp?: () => void;
  /** 인쇄 / PDF 내보내기(기본값: window.print). */
  readonly onPrint?: () => void;
}

/**
 * 공통 헤더 (R1.3 Gate 1) — 한 줄에 [탐색기 토글] [브랜드] [파일/편집 메뉴] [문서 이름]
 * [저장 상태] [개발자 칩(개발자 모드)] [테마] [⋯ 더보기]를 담는다.
 *
 * - 탐색기(내비게이션) 토글은 헤더 왼쪽에 하나만 둔다(툴바·레일의 중복 햄버거 제거).
 * - 파일/편집 메뉴는 `MenuBar`(Esc·바깥 클릭·포커스·화살표 이동)로 동작한다.
 * - 더보기 메뉴에는 개발자 모드 전환만 남긴다 — CSV 내보내기는 파일 메뉴로 옮겼다.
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
  format,
  leftPanel,
  onToggleLeft,
  canUndo,
  canRedo,
  onUndo,
  onRedo,
  onNewWorkbook,
  onNewPresentation,
  onNewDocument,
  onOpen,
  onSave,
  onSaveAs,
  onClose,
  hasDocument = true,
  xlsxEdit,
  metrics,
  onOpenMcp,
  onPrint,
}: HeaderProps): React.JSX.Element {
  const isDark = theme === 'dark';
  const developer = mode === 'developer';
  const [menuOpen, setMenuOpen] = useState(false);
  const menuRef = useRef<HTMLDivElement>(null);
  const handlePrint = onPrint ?? (() => {
    if (typeof window !== 'undefined' && typeof window.print === 'function') window.print();
  });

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

  const fileItems: MenuDefinition['items'][number][] = [
    {
      kind: 'submenu',
      id: 'new',
      testId: 'file-menu-new',
      label: '새로 만들기',
      items: [
        { kind: 'item', id: 'new-xlsx', testId: 'menu-new-workbook', label: '스프레드시트', icon: 'sheet', shortcut: 'Ctrl+N', onSelect: onNewWorkbook },
        { kind: 'item', id: 'new-pptx', testId: 'menu-new-pptx', label: '프레젠테이션', icon: 'slide', onSelect: onNewPresentation },
        { kind: 'item', id: 'new-docx', testId: 'menu-new-docx', label: '문서', icon: 'page', onSelect: onNewDocument },
      ],
    },
    { kind: 'separator', id: 'sep-open' },
    { kind: 'item', id: 'open', testId: 'menu-open', label: '열기…', icon: 'open', shortcut: 'Ctrl+O', onSelect: onOpen },
    {
      kind: 'item',
      id: 'save',
      testId: 'menu-save',
      label: dirty ? '저장 — 편집됨' : '저장',
      icon: 'save',
      shortcut: 'Ctrl+S',
      disabled: saving || !hasDocument,
      onSelect: onSave,
    },
    ...(onSaveAs === undefined
      ? []
      : [
          {
            kind: 'item' as const,
            id: 'save-as',
            testId: 'menu-save-as',
            label: '다른 이름으로 저장…',
            icon: 'save' as const,
            shortcut: 'Ctrl+Shift+S',
            disabled: saving || !hasDocument,
            onSelect: onSaveAs,
          },
        ]),
    ...(format === 'xlsx' && onExportCsv !== undefined
      ? [
          { kind: 'separator' as const, id: 'sep-csv' },
          {
            kind: 'item' as const,
            id: 'csv',
            testId: 'menu-export-csv',
            label: 'CSV로 내보내기',
            icon: 'download' as const,
            disabled: !hasDocument,
            onSelect: onExportCsv,
          },
        ]
      : []),
    { kind: 'separator', id: 'sep-print' },
    {
      kind: 'item',
      id: 'print',
      testId: 'menu-print',
      label: '인쇄 / PDF…',
      icon: 'page',
      shortcut: 'Ctrl+P',
      disabled: !hasDocument,
      onSelect: handlePrint,
    },
    ...(onClose === undefined
      ? []
      : [
          { kind: 'separator' as const, id: 'sep-close' },
          {
            kind: 'item' as const,
            id: 'close',
            testId: 'menu-close',
            label: '닫기',
            icon: 'close' as const,
            disabled: saving || !hasDocument,
            onSelect: onClose,
          },
        ]),
  ];

  const editItems: MenuDefinition['items'][number][] = [
    { kind: 'item', id: 'undo', testId: 'menu-undo', label: '되돌리기', icon: 'undo', shortcut: 'Ctrl+Z', disabled: !canUndo, onSelect: onUndo },
    { kind: 'item', id: 'redo', testId: 'menu-redo', label: '다시 실행', icon: 'redo', shortcut: 'Ctrl+Shift+Z', disabled: !canRedo, onSelect: onRedo },
    ...(format === 'xlsx' && xlsxEdit !== undefined
      ? [
          { kind: 'separator' as const, id: 'sep-clip' },
          { kind: 'item' as const, id: 'cut', testId: 'menu-cut', label: '잘라내기', shortcut: 'Ctrl+X', onSelect: xlsxEdit.onCut },
          { kind: 'item' as const, id: 'copy', testId: 'menu-copy', label: '복사', shortcut: 'Ctrl+C', onSelect: xlsxEdit.onCopy },
          { kind: 'item' as const, id: 'paste', testId: 'menu-paste', label: '붙여넣기', shortcut: 'Ctrl+V', onSelect: xlsxEdit.onPaste },
          { kind: 'separator' as const, id: 'sep-clear' },
          { kind: 'item' as const, id: 'clear', testId: 'menu-clear', label: '내용 지우기', icon: 'eraser' as const, onSelect: xlsxEdit.onClear },
        ]
      : [
          { kind: 'separator' as const, id: 'sep-hint' },
          {
            kind: 'hint' as const,
            id: 'clip-hint',
            text: '텍스트 편집 중에는 브라우저 기본 단축키(Ctrl+C·V·X)를 사용합니다.',
          },
        ]),
  ];

  const menus: MenuDefinition[] = [
    { id: 'file', label: '파일', testId: 'file-menu-button', listTestId: 'file-menu', items: fileItems },
    { id: 'edit', label: '편집', testId: 'edit-menu-button', listTestId: 'edit-menu', items: editItems },
  ];

  return (
    <header className="header" data-testid="app-header" data-mode={mode}>
      <button
        type="button"
        className={`icon-btn header__nav${leftPanel === 'rail' ? '' : ' icon-btn--on'}`}
        onClick={onToggleLeft}
        aria-label={leftPanel === 'open' ? '문서 구조 접기' : '문서 구조 열기'}
        aria-pressed={leftPanel === 'open'}
        data-testid="panel-left-toggle"
        title={leftPanel === 'open' ? '문서 구조 접기' : '문서 구조 열기'}
      >
        <Icon name="sidebar" size={17} />
      </button>

      <div className="brand">
        <span className="brand__mark" aria-hidden="true">HD²</span>
        <h1 className="brand__title">HD2Office</h1>
      </div>

      <MenuBar ariaLabel="파일과 편집 메뉴" menus={menus} />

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
          onClick={handlePrint}
          disabled={!hasDocument}
          aria-label="인쇄 / PDF"
          title="인쇄 / PDF (Ctrl+P)"
          data-testid="btn-print"
        >
          <svg
            width={16}
            height={16}
            viewBox="0 0 24 24"
            fill="none"
            stroke="currentColor"
            strokeWidth={1.7}
            strokeLinecap="round"
            strokeLinejoin="round"
            aria-hidden="true"
            focusable="false"
          >
            <path d="M6 9V4h12v5" />
            <rect x="4" y="9" width="16" height="8" rx="1.5" />
            <path d="M7 14h10v6H7z" />
          </svg>
        </button>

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

        {onToggleMode === undefined ? null : (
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
              <div className="menu__list menu__list--end" role="menu" data-testid="more-menu-list">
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
                {developer ? (
                  <p className="menu__hint">개발자 모드는 검사기·명령 패널·트랜잭션을 엽니다.</p>
                ) : null}
                {onOpenMcp === undefined ? null : (
                  <>
                    <div className="menu__sep" role="separator" />
                    <button
                      type="button"
                      role="menuitem"
                      className="menu__item"
                      data-testid="mcp-settings-open"
                      onClick={() => {
                        setMenuOpen(false);
                        onOpenMcp();
                      }}
                    >
                      <Icon name="plug" size={15} />
                      MCP 연동…
                    </button>
                  </>
                )}
              </div>
            ) : null}
          </div>
        )}
      </div>
    </header>
  );
}
