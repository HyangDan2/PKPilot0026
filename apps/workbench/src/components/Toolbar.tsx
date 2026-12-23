import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react';
import { createPortal } from 'react-dom';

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
  /** XLSX 행·열 삽입·삭제 아이콘 메뉴(1개) — 포털 팝업. */
  readonly structureMenu?: React.ReactNode;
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
 * 단일 행 아이콘 툴바 (R1.3 Final B).
 *
 * 모든 action 버튼은 통일된 아이콘만 표시하고 `aria-label`·`title`(tooltip)을 제공한다.
 * 상태 값이 필요한 컨트롤(서식 선택기·확대 비율)만 압축 선택기로 둔다. 툴바는 항상
 * 한 줄이며, 좁은 화면에서는 가로 스크롤로 나머지 도구에 닿는다(줄바꿈 없음).
 * 팝업 메뉴는 `document.body` 포털(fixed)로 띄워 가로 스크롤에 잘리지 않는다.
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
  structureMenu,
  docTools,
  contextOpen = false,
  onToggleContext,
  dirty = false,
}: ToolbarProps): React.JSX.Element {
  const developer = mode === 'developer';
  const [newMenuOpen, setNewMenuOpen] = useState(false);
  const [newMenuPos, setNewMenuPos] = useState<{ readonly left: number; readonly top: number } | null>(null);
  const newButtonRef = useRef<HTMLButtonElement>(null);
  const newMenuRef = useRef<HTMLDivElement>(null);

  const closeNewMenu = useCallback((restoreFocus: boolean) => {
    setNewMenuOpen(false);
    setNewMenuPos(null);
    if (restoreFocus) newButtonRef.current?.focus();
  }, []);

  const openNewMenu = useCallback(() => {
    const rect = newButtonRef.current?.getBoundingClientRect();
    if (rect === undefined) return;
    setNewMenuPos({ left: Math.max(6, rect.left), top: rect.bottom + 6 });
    setNewMenuOpen(true);
  }, []);

  useLayoutEffect(() => {
    if (!newMenuOpen || newMenuPos === null) return;
    const menu = newMenuRef.current;
    if (menu === null) return;
    const rect = menu.getBoundingClientRect();
    const left = Math.min(newMenuPos.left, Math.max(6, window.innerWidth - rect.width - 6));
    const top = Math.min(newMenuPos.top, Math.max(6, window.innerHeight - rect.height - 6));
    if (left !== newMenuPos.left || top !== newMenuPos.top) setNewMenuPos({ left, top });
  }, [newMenuOpen, newMenuPos]);

  useEffect(() => {
    if (!newMenuOpen) return;
    const first = newMenuRef.current?.querySelector<HTMLButtonElement>('[role="menuitem"]');
    first?.focus();
    const onPointerDown = (event: PointerEvent): void => {
      const target = event.target as Node;
      if (newMenuRef.current?.contains(target) === true) return;
      if (newButtonRef.current?.contains(target) === true) return;
      closeNewMenu(false);
    };
    const onKeyDown = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') {
        event.preventDefault();
        closeNewMenu(true);
      }
    };
    document.addEventListener('pointerdown', onPointerDown, true);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown, true);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [closeNewMenu, newMenuOpen]);

  const onNewMenuKeyDown = (event: React.KeyboardEvent<HTMLDivElement>): void => {
    if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return;
    event.preventDefault();
    const buttons = Array.from(newMenuRef.current?.querySelectorAll<HTMLButtonElement>('[role="menuitem"]') ?? []);
    if (buttons.length === 0) return;
    const current = buttons.indexOf(document.activeElement as HTMLButtonElement);
    const next = ((current + (event.key === 'ArrowDown' ? 1 : -1)) % buttons.length + buttons.length) % buttons.length;
    buttons[next]?.focus();
  };

  const zoomLabel = fit ? '맞춤' : `${zoom}%`;

  const menuItems: ReadonlyArray<{
    readonly id: string;
    readonly testId: string;
    readonly icon: 'grid' | 'slide' | 'page';
    readonly label: string;
    readonly ext: string;
    readonly kbd?: string;
    readonly onSelect: () => void;
  }> = [
    { id: 'xlsx', testId: 'btn-new-workbook', icon: 'grid', label: '스프레드시트', ext: '.xlsx', kbd: 'Ctrl+N', onSelect: onNewWorkbook },
    { id: 'pptx', testId: 'btn-new-pptx', icon: 'slide', label: '프레젠테이션', ext: '.pptx', onSelect: onNewPresentation },
    { id: 'docx', testId: 'btn-new-docx', icon: 'page', label: '문서', ext: '.docx', onSelect: onNewDocument },
  ];

  return (
    <div className="toolbar" role="toolbar" aria-label="워크벤치 도구" data-testid="toolbar" data-mode={mode}>
      <div className="toolbar__group" role="group" aria-label="파일">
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
            <button
              type="button"
              className="icon-btn icon-btn--primary"
              onClick={onNewWorkbook}
              data-testid="btn-new"
              aria-label="새 워크북"
              title="새 워크북 (Ctrl+N)"
            >
              <Icon name="plus" size={17} />
            </button>
            <button
              type="button"
              className="icon-btn desktop-only"
              onClick={onNewPresentation}
              data-testid="btn-new-pptx"
              aria-label="새 PPTX"
              title="새 PPTX"
            >
              <Icon name="slide" size={16} />
            </button>
            <button
              type="button"
              className="icon-btn desktop-only"
              onClick={onNewDocument}
              data-testid="btn-new-docx"
              aria-label="새 DOCX"
              title="새 DOCX"
            >
              <Icon name="page" size={16} />
            </button>
          </>
        ) : (
          <>
            <button
              ref={newButtonRef}
              type="button"
              className={`icon-btn icon-btn--primary${newMenuOpen ? ' icon-btn--on' : ''}`}
              onClick={() => (newMenuOpen ? closeNewMenu(false) : openNewMenu())}
              onKeyDown={(event) => {
                if (event.key === 'ArrowDown') {
                  event.preventDefault();
                  if (!newMenuOpen) openNewMenu();
                }
              }}
              aria-haspopup="menu"
              aria-expanded={newMenuOpen}
              aria-label="새로 만들기"
              data-testid="btn-new"
              title="새로 만들기"
            >
              <Icon name="plus" size={17} />
            </button>
            {newMenuOpen && newMenuPos !== null
              ? createPortal(
                  <div
                    ref={newMenuRef}
                    className="menu__list menu__list--fixed menu__list--start"
                    role="menu"
                    aria-label="새로 만들기"
                    data-testid="new-menu"
                    style={{ position: 'fixed', left: `${newMenuPos.left}px`, top: `${newMenuPos.top}px`, right: 'auto' }}
                    onKeyDown={onNewMenuKeyDown}
                  >
                    {menuItems.map((item) => (
                      <button
                        key={item.id}
                        type="button"
                        role="menuitem"
                        className="menu__item"
                        data-testid={item.testId}
                        onClick={() => {
                          closeNewMenu(false);
                          item.onSelect();
                        }}
                      >
                        <Icon name={item.icon} size={16} />
                        <span className="menu__item-main">
                          {item.label}
                          <small>{item.ext}</small>
                        </span>
                        {item.kbd === undefined ? null : <kbd className="menu__kbd">{item.kbd}</kbd>}
                      </button>
                    ))}
                  </div>,
                  document.body,
                )
              : null}
          </>
        )}

        <button
          type="button"
          className="icon-btn"
          onClick={onOpen}
          data-testid="btn-open"
          aria-label="열기"
          title="문서 열기 (Ctrl+O)"
        >
          <Icon name="open" size={17} />
        </button>
        <button
          type="button"
          className="icon-btn icon-btn--primary toolbar__save"
          onClick={onExportXlsx}
          disabled={busy}
          data-testid="btn-export"
          aria-label={saveLabel}
          title={`${saveLabel} (Ctrl+S)`}
        >
          <Icon name="save" size={17} />
          {dirty ? <span className="btn__dirty" data-testid="save-dirty-dot" aria-hidden="true" /> : null}
        </button>
      </div>

      <span className="divider" aria-hidden="true" />

      <div className="toolbar__group" role="group" aria-label="실행 취소">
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
                <button type="button" className="icon-btn" disabled={transaction.busy} onClick={transaction.onCommit} data-testid="transaction-commit" aria-label="트랜잭션 커밋" title="트랜잭션 커밋">
                  <Icon name="check" size={16} />
                </button>
                <button type="button" className="icon-btn" disabled={transaction.busy} onClick={transaction.onAbort} data-testid="transaction-abort" aria-label="트랜잭션 취소" title="트랜잭션 취소">
                  <Icon name="close" size={16} />
                </button>
              </>
            ) : (
              <button
                type="button"
                className="icon-btn"
                disabled={transaction.busy || !transaction.canBegin}
                onClick={transaction.onBegin}
                data-testid="transaction-begin"
                aria-label="트랜잭션 시작"
                title="트랜잭션 시작 — 여러 편집을 한 번의 되돌리기 단위로 묶습니다."
              >
                <Icon name="sliders" size={16} />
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

      {structureMenu === undefined || format !== 'xlsx' ? null : (
        <div className="toolbar__group toolbar__group--structure" data-testid="toolbar-structure">
          {structureMenu}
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
          className={`icon-btn toolbar__context${contextOpen ? ' icon-btn--on' : ''}`}
          onClick={onToggleContext}
          aria-pressed={contextOpen}
          aria-label={contextOpen ? '속성 패널 닫기' : '속성 패널 열기'}
          title={contextOpen ? '속성 패널 닫기' : '속성 패널 열기'}
          data-testid="context-inspector-toggle"
        >
          <Icon name="sliders" size={16} />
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
