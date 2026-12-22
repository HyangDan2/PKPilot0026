import { useEffect, useRef, useState } from 'react';

import type { Pane } from '../App';
import type { UiMode } from '../lib/ui-mode';
import { Icon } from './Icon';

export interface TransactionControls {
  readonly active: boolean;
  readonly canBegin: boolean;
  readonly busy: boolean;
  readonly onBegin: () => void;
  readonly onCommit: () => void;
  readonly onAbort: () => void;
}

export interface ToolbarProps {
  readonly mode: UiMode;
  readonly pane: Pane;
  readonly onPaneChange: (pane: Pane) => void;
  /** 데스크톱 검사기(개발자 모드) 접기/펼치기. */
  readonly rightPanel: 'open' | 'rail' | 'none';
  readonly onToggleRight: () => void;
  readonly zoom: number;
  readonly fit: boolean;
  readonly onZoomChange: (zoom: number) => void;
  readonly onToggleFit: () => void;
  readonly onNewWorkbook: () => void;
  readonly onNewPresentation: () => void;
  readonly onNewDocument: () => void;
  readonly onOpen: () => void;
  readonly onExportXlsx: () => void;
  readonly onExportCsv: () => void;
  readonly onToggleCommands: () => void;
  readonly commandOpen: boolean;
  readonly sheetName: string;
  readonly busy: boolean;
  readonly saveLabel?: string;
  readonly format: 'xlsx' | 'pptx' | 'docx';
  /** B312 — 되돌리기/다시 실행. */
  readonly onUndo: () => void;
  readonly onRedo: () => void;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly historyLabel: string;
  readonly historyTitle: string;
  /** B312 — PPTX·DOCX 트랜잭션 제어(개발자 모드). */
  readonly transaction?: TransactionControls;
  /** XLSX 선택 범위 도구 — 컴팩트 컨텍스트 그룹. */
  readonly rangeTools?: React.ReactNode;
  /** 문서별 도구 그룹(PPTX 슬라이드/도형, DOCX 문단/표/페이지) — 실제 엔진 op만. */
  readonly docTools?: React.ReactNode;
  /** 컨텍스트 속성 패널 토글(일반 모드 공통). */
  readonly contextOpen?: boolean;
  readonly onToggleContext?: () => void;
  /** 저장 안 됨 표시 — 저장 버튼에 점을 남긴다. */
  readonly dirty?: boolean;
}

export const ZOOM_STEPS = [50, 67, 80, 100, 120, 150, 200] as const;

const PANES: ReadonlyArray<{ id: Pane; label: string }> = [
  { id: 'explorer', label: '탐색기' },
  { id: 'preview', label: '미리보기' },
  { id: 'inspector', label: '검사기' },
];

/** 줄임/확대 단계 — 현재 값에서 위/아래 단계로 움직인다(맞춤 상태면 100%로 복귀). */
export function stepZoom(current: number, direction: 1 | -1): number {
  if (direction === 1) {
    const next = ZOOM_STEPS.find((step) => step > current);
    return next ?? ZOOM_STEPS[ZOOM_STEPS.length - 1] ?? current;
  }
  const lower = [...ZOOM_STEPS].reverse().find((step) => step < current);
  return lower ?? ZOOM_STEPS[0] ?? current;
}

/**
 * 아이콘 기반 컴팩트 툴바 (WO-UI-0001 Phase 2 요구사항 1·4·7).
 *
 * 일반 모드는 [문서 구조] [새로 만들기 ▾] [열기] [저장] [↶][↷] [줌] + 선택 범위 도구이며,
 * 개발자 모드에서만 CSV·명령 패널·트랜잭션·패널 스위치가 더해진다.
 */
export function Toolbar({
  mode,
  pane,
  onPaneChange,
  rightPanel,
  onToggleRight,
  zoom,
  fit,
  onZoomChange,
  onToggleFit,
  onNewWorkbook,
  onNewPresentation,
  onNewDocument,
  onOpen,
  onExportXlsx,
  onExportCsv,
  onToggleCommands,
  commandOpen,
  sheetName,
  busy,
  saveLabel = '저장',
  format,
  onUndo,
  onRedo,
  canUndo,
  canRedo,
  historyLabel,
  historyTitle,
  transaction,
  rangeTools,
  docTools,
  contextOpen = false,
  onToggleContext,
  dirty = false,
}: ToolbarProps): React.JSX.Element {
  const developer = mode === 'developer';
  const [newMenuOpen, setNewMenuOpen] = useState(false);
  const newMenuRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!newMenuOpen) return;
    const onPointerDown = (event: PointerEvent): void => {
      if (newMenuRef.current !== null && !newMenuRef.current.contains(event.target as Node)) setNewMenuOpen(false);
    };
    const onKeyDown = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') setNewMenuOpen(false);
    };
    document.addEventListener('pointerdown', onPointerDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [newMenuOpen]);

  const zoomLabel = fit ? '맞춤' : `${zoom}%`;

  return (
    <div className="toolbar" role="toolbar" aria-label="워크벤치 도구" data-testid="toolbar" data-mode={mode}>
      <div className="toolbar__group">
        {!developer ? null : (
          <button
            type="button"
            className={`icon-btn${rightPanel === 'open' ? ' icon-btn--on' : ''}`}
            onClick={onToggleRight}
            aria-label={rightPanel === 'open' ? '검사기 접기' : '검사기 열기'}
            aria-pressed={rightPanel === 'open'}
            data-testid="panel-right-toggle"
            title={rightPanel === 'open' ? '검사기 접기' : '검사기 열기'}
          >
            <Icon name="sliders" size={17} />
          </button>
        )}

        {developer ? (
          <>
            <button type="button" className="btn btn--primary" onClick={onNewWorkbook} data-testid="btn-new">
              <Icon name="plus" size={15} />
              새 워크북
            </button>
            <button type="button" className="btn desktop-only" onClick={onNewPresentation} data-testid="btn-new-pptx">
              새 PPTX
            </button>
            <button type="button" className="btn desktop-only" onClick={onNewDocument} data-testid="btn-new-docx">
              새 DOCX
            </button>
          </>
        ) : (
          <div className="menu" ref={newMenuRef}>
            <button
              type="button"
              className="btn btn--primary"
              onClick={() => setNewMenuOpen((open) => !open)}
              aria-haspopup="menu"
              aria-expanded={newMenuOpen}
              data-testid="btn-new"
              title="새 문서 만들기"
            >
              <Icon name="plus" size={15} />
              <span className="btn__label">새로 만들기</span>
              <Icon name="chevron-down" size={13} />
            </button>
            {newMenuOpen ? (
              <div className="menu__list menu__list--start" role="menu" data-testid="new-menu">
                <button
                  type="button"
                  role="menuitem"
                  className="menu__item"
                  data-testid="btn-new-workbook"
                  onClick={() => {
                    setNewMenuOpen(false);
                    onNewWorkbook();
                  }}
                >
                  <Icon name="grid" size={16} />
                  <span className="menu__item-main">
                    스프레드시트
                    <small>.xlsx</small>
                  </span>
                  <kbd className="menu__kbd">Ctrl+N</kbd>
                </button>
                <button
                  type="button"
                  role="menuitem"
                  className="menu__item"
                  data-testid="btn-new-pptx"
                  onClick={() => {
                    setNewMenuOpen(false);
                    onNewPresentation();
                  }}
                >
                  <Icon name="slide" size={16} />
                  <span className="menu__item-main">
                    프레젠테이션
                    <small>.pptx</small>
                  </span>
                </button>
                <button
                  type="button"
                  role="menuitem"
                  className="menu__item"
                  data-testid="btn-new-docx"
                  onClick={() => {
                    setNewMenuOpen(false);
                    onNewDocument();
                  }}
                >
                  <Icon name="page" size={16} />
                  <span className="menu__item-main">
                    문서
                    <small>.docx</small>
                  </span>
                </button>
              </div>
            ) : null}
          </div>
        )}

        <button type="button" className="btn" onClick={onOpen} data-testid="btn-open" title="문서 열기 (Ctrl+O)">
          <Icon name="open" size={15} />
          <span className="btn__label">열기</span>
        </button>
        <button
          type="button"
          className="btn btn--primary"
          onClick={onExportXlsx}
          disabled={busy}
          data-testid="btn-export"
          title={`${saveLabel} (Ctrl+S)`}
        >
          <Icon name="save" size={15} />
          <span className="btn__label">{saveLabel}</span>
          {dirty ? <span className="btn__dirty" data-testid="save-dirty-dot" aria-hidden="true" /> : null}
        </button>
      </div>

      <span className="divider" aria-hidden="true" />

      <div className="toolbar__group" aria-label="실행 취소">
        <button
          type="button"
          className="icon-btn"
          disabled={busy || !canUndo}
          title={canUndo ? '실행 취소 (Ctrl+Z)' : '되돌릴 편집이 없습니다.'}
          aria-label="실행 취소"
          data-testid="btn-undo"
          onClick={onUndo}
        >
          <Icon name="undo" size={17} />
        </button>
        <button
          type="button"
          className="icon-btn"
          disabled={busy || !canRedo}
          title={canRedo ? '다시 실행 (Ctrl+Shift+Z)' : '다시 실행할 편집이 없습니다.'}
          aria-label="다시 실행"
          data-testid="btn-redo"
          onClick={onRedo}
        >
          <Icon name="redo" size={17} />
        </button>
        {developer ? (
          <span
            className={`chip chip--wide${canUndo || canRedo ? ' undo-state--active' : ''}`}
            id="undo-state"
            data-testid="undo-state"
            title={historyTitle}
          >
            {historyLabel}
          </span>
        ) : null}
        {transaction === undefined ? null : (
          <span
            className="toolbar__group toolbar__group--inline"
            data-testid="transaction-controls"
            data-active={transaction.active ? 'true' : 'false'}
          >
            {transaction.active ? (
              <>
                <span className="chip chip--accent" data-testid="transaction-state">트랜잭션 열림</span>
                <button type="button" className="btn btn--tiny" disabled={transaction.busy} onClick={transaction.onCommit} data-testid="transaction-commit">
                  커밋
                </button>
                <button type="button" className="btn btn--tiny" disabled={transaction.busy} onClick={transaction.onAbort} data-testid="transaction-abort">
                  취소
                </button>
              </>
            ) : (
              <button
                type="button"
                className="btn btn--tiny"
                disabled={transaction.busy || !transaction.canBegin}
                onClick={transaction.onBegin}
                data-testid="transaction-begin"
                title="여러 편집을 한 번의 되돌리기 단위로 묶습니다."
              >
                트랜잭션 시작
              </button>
            )}
          </span>
        )}
      </div>

      {rangeTools === undefined || format !== 'xlsx' ? null : (
        <div className="toolbar__group toolbar__group--format" data-testid="toolbar-format">
          {rangeTools}
        </div>
      )}

      {docTools === undefined ? null : (
        <div className="toolbar__group toolbar__group--doc" data-testid="toolbar-doc">
          {docTools}
        </div>
      )}

      {onToggleContext === undefined ? null : (
        <button
          type="button"
          className={`btn toolbar__context${contextOpen ? ' btn--on' : ''}`}
          onClick={onToggleContext}
          aria-pressed={contextOpen}
          aria-label={contextOpen ? '속성 패널 닫기' : '속성 패널 열기'}
          title={contextOpen ? '속성 패널 닫기' : '속성 패널 열기'}
          data-testid="context-inspector-toggle"
        >
          <Icon name="sliders" size={15} />
          <span className="btn__label">속성</span>
        </button>
      )}

      <span className="toolbar__spacer" />

      {developer ? (
        <div className="toolbar__group toolbar__group--dev">
          {/* CSV는 시트(XLSX)에만 뜻이 있다 — PPTX·DOCX 화면의 부적합한 진입점을 막는다(F3). */}
          {format === 'xlsx' ? (
            <button type="button" className="icon-btn" onClick={onExportCsv} data-testid="export-csv" aria-label="CSV 내보내기" title="CSV 내보내기">
              <Icon name="download" size={16} />
            </button>
          ) : null}
          <button
            type="button"
            className={`icon-btn${commandOpen ? ' icon-btn--on' : ''}`}
            onClick={onToggleCommands}
            aria-pressed={commandOpen}
            data-testid="btn-command"
            aria-label="명령 패널"
            title="명령 패널"
          >
            <Icon name="sliders" size={16} />
          </button>
        </div>
      ) : null}

      <div className="segmented zoom" role="group" aria-label="확대/축소">
        <button
          type="button"
          className="segmented__btn"
          onClick={() => onZoomChange(stepZoom(fit ? 100 : zoom, -1))}
          aria-label="축소"
          title="축소"
        >
          <Icon name="zoom-out" size={15} />
        </button>
        <span className="segmented__btn segmented__btn--value" aria-live="polite" data-testid="zoom-level">
          {zoomLabel}
        </span>
        <button
          type="button"
          className="segmented__btn"
          onClick={() => onZoomChange(stepZoom(fit ? 100 : zoom, 1))}
          aria-label="확대"
          title="확대"
        >
          <Icon name="zoom-in" size={15} />
        </button>
        {format === 'xlsx' ? null : (
          <button
            type="button"
            className={`segmented__btn${fit ? ' segmented__btn--on' : ''}`}
            onClick={onToggleFit}
            aria-label="화면 맞춤"
            aria-pressed={fit}
            title="화면 맞춤"
            data-testid="zoom-fit"
          >
            <Icon name="fit" size={15} />
          </button>
        )}
      </div>

      {developer ? (
        <div className="segmented mobile-only" role="tablist" aria-label="패널 선택">
          {PANES.map((item) => (
            <button
              key={item.id}
              type="button"
              role="tab"
              className="segmented__btn"
              aria-selected={pane === item.id}
              aria-pressed={pane === item.id}
              onClick={() => onPaneChange(item.id)}
              data-testid={`pane-switch-${item.id}`}
            >
              {item.label}
            </button>
          ))}
        </div>
      ) : null}

      {developer && sheetName !== '' ? (
        <span className="chip chip--wide desktop-only" title="현재 시트">
          {sheetName}
        </span>
      ) : null}
    </div>
  );
}
