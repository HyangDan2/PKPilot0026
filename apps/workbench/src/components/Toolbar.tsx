import type { Pane } from '../App';

export interface TransactionControls {
  readonly active: boolean;
  readonly canBegin: boolean;
  readonly busy: boolean;
  readonly onBegin: () => void;
  readonly onCommit: () => void;
  readonly onAbort: () => void;
}

interface ToolbarProps {
  readonly pane: Pane;
  readonly onPaneChange: (pane: Pane) => void;
  readonly zoom: number;
  readonly onZoomChange: (zoom: number) => void;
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
  /** B312 — 되돌리기/다시 실행. */
  readonly onUndo: () => void;
  readonly onRedo: () => void;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly historyLabel: string;
  readonly historyTitle: string;
  /** B312 — PPTX·DOCX 트랜잭션 제어. */
  readonly transaction?: TransactionControls;
}

const ZOOM_STEPS = [80, 100, 120] as const;

const PANES: ReadonlyArray<{ id: Pane; label: string }> = [
  { id: 'explorer', label: '탐색기' },
  { id: 'preview', label: '미리보기' },
  { id: 'inspector', label: '검사기' },
];

export function Toolbar({
  pane,
  onPaneChange,
  zoom,
  onZoomChange,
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
  saveLabel = '저장 .xlsx',
  onUndo,
  onRedo,
  canUndo,
  canRedo,
  historyLabel,
  historyTitle,
  transaction,
}: ToolbarProps): React.JSX.Element {
  const zoomIndex = ZOOM_STEPS.indexOf(zoom as (typeof ZOOM_STEPS)[number]);

  return (
    <div className="toolbar" role="toolbar" aria-label="워크벤치 도구" data-testid="toolbar">
      <div className="toolbar__group">
        <button type="button" className="btn btn--primary" onClick={onNewWorkbook} data-testid="btn-new">
          새 워크북
        </button>
        <button type="button" className="btn desktop-only" onClick={onNewPresentation} data-testid="btn-new-pptx">
          새 PPTX
        </button>
        <button type="button" className="btn desktop-only" onClick={onNewDocument} data-testid="btn-new-docx">
          새 DOCX
        </button>
        <button type="button" className="btn" onClick={onOpen} data-testid="btn-open">
          열기
        </button>
        <button type="button" className="btn btn--accent" onClick={onExportXlsx} disabled={busy} data-testid="btn-export">
          {saveLabel}
        </button>
      </div>

      <span className="divider desktop-only" aria-hidden="true" />

      <div className="toolbar__group" aria-label="실행 취소">
        <button
          type="button"
          className="btn"
          disabled={busy || !canUndo}
          title={canUndo ? '실행 취소' : '되돌릴 편집이 없습니다.'}
          data-testid="btn-undo"
          aria-describedby="undo-state"
          onClick={onUndo}
        >
          ↶ 실행 취소
        </button>
        <button
          type="button"
          className="btn"
          disabled={busy || !canRedo}
          title={canRedo ? '다시 실행' : '다시 실행할 편집이 없습니다.'}
          data-testid="btn-redo"
          onClick={onRedo}
        >
          ↷ 다시 실행
        </button>
        <span
          className={`chip chip--wide${canUndo || canRedo ? ' undo-state--active' : ''}`}
          id="undo-state"
          data-testid="undo-state"
          title={historyTitle}
        >
          {historyLabel}
        </span>
        {transaction === undefined ? null : (
          <span className="toolbar__group toolbar__group--inline" data-testid="transaction-controls" data-active={transaction.active ? 'true' : 'false'}>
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

      <span className="divider desktop-only" aria-hidden="true" />

      <div className="toolbar__group">
        <button type="button" className="btn" onClick={onExportCsv} data-testid="export-csv">
          CSV 내보내기
        </button>
        <button
          type="button"
          className={`btn${commandOpen ? ' btn--on' : ''}`}
          onClick={onToggleCommands}
          aria-pressed={commandOpen}
          data-testid="btn-command"
        >
          명령 패널
        </button>
      </div>

      <span className="toolbar__spacer" />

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

      <div className="segmented" aria-label="확대/축소">
        <button
          type="button"
          className="segmented__btn"
          onClick={() => onZoomChange(ZOOM_STEPS[Math.max(0, zoomIndex - 1)] ?? 100)}
          aria-label="축소"
        >
          −
        </button>
        <span className="segmented__btn" aria-live="polite" data-testid="zoom-level">
          {zoom}%
        </span>
        <button
          type="button"
          className="segmented__btn"
          onClick={() =>
            onZoomChange(ZOOM_STEPS[Math.min(ZOOM_STEPS.length - 1, zoomIndex + 1)] ?? 120)
          }
          aria-label="확대"
        >
          +
        </button>
      </div>

      {sheetName === '' ? null : (
        <span className="chip chip--wide desktop-only" title="현재 시트">
          {sheetName}
        </span>
      )}
    </div>
  );
}
