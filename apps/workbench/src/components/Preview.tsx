import { useCallback, useEffect, useMemo, useRef, useState } from 'react';

import { cellAddress, columnLabel, isFormula, parseCellAddress, rangeAddress } from '@pkpilot0026/xlsx';
import type { Cell, CellRange, Sheet } from '@pkpilot0026/xlsx';

import type { Selection } from '../App';
import { alignmentFor, createCellFormatter } from '../lib/format';
import { useImeGuard } from '../lib/use-ime-guard';
import { navActionFor, navigateCell, parseTsv, rangeToTsv } from '../lib/xlsx-grid';

interface PreviewProps {
  readonly sheet: Sheet | undefined;
  readonly sheets: readonly Sheet[];
  readonly sheetIndex: number;
  readonly onSelectSheet: (index: number) => void;
  readonly onAddSheet: () => void;
  readonly selection: Selection;
  readonly range: CellRange;
  readonly onSelectCell: (selection: Selection, extend?: boolean) => void;
  readonly zoom: number;
  readonly editingValue: string;
  readonly onEditingChange: (value: string | null) => void;
  readonly onCommit: (input: string) => void;
  /** Ctrl+V TSV 붙여넣기 — App이 `xlsx.range.set`로 범위에 쓴다. */
  readonly onPasteMatrix?: (matrix: string[][]) => void;
  /** Ctrl+X 잘라내기 뒤 원본 범위 지우기 — App의 `xlsx.range.clear` 경로. */
  readonly onClearRange?: () => void;
  readonly dragging: boolean;
  readonly onDragOver: (event: React.DragEvent<HTMLElement>) => void;
  readonly onDragLeave: () => void;
  readonly onDrop: (event: React.DragEvent<HTMLElement>) => void;
}

/** 빈 시트에서도 셀을 고를 수 있도록 최소 격자를 그린다. */
const MIN_ROWS = 16;
const MIN_COLUMNS = 8;

/** 이 행 수를 넘으면 보이는 구간만 그린다(고밀도 프리뷰 — B306). */
const VIRTUAL_ROW_THRESHOLD = 240;
const OVERSCAN_ROWS = 12;

function cellStyle(cell: Cell): React.CSSProperties {
  const style: React.CSSProperties = {};
  if (cell.style?.bold === true) style.fontWeight = 650;
  if (cell.style?.italic === true) style.fontStyle = 'italic';
  if (cell.style?.underline === true) style.textDecoration = 'underline';
  if (cell.style?.color !== undefined) style.color = cell.style.color;
  if (cell.style?.fill !== undefined) style.background = cell.style.fill;
  return style;
}

/** 클립보드 쓰기 — 권한이 없으면 숨은 textarea + execCommand로 대체한다. */
async function writeClipboard(text: string): Promise<void> {
  try {
    if (typeof navigator !== 'undefined' && navigator.clipboard?.writeText !== undefined) {
      await navigator.clipboard.writeText(text);
      return;
    }
  } catch {
    /* 권한 거부·비보안 문맥 — 대체 경로로 */
  }
  if (typeof document === 'undefined') return;
  const area = document.createElement('textarea');
  area.value = text;
  area.setAttribute('readonly', 'true');
  area.style.position = 'fixed';
  area.style.opacity = '0';
  document.body.appendChild(area);
  area.select();
  try {
    document.execCommand('copy');
  } finally {
    document.body.removeChild(area);
  }
}

export function Preview({
  sheet,
  sheets,
  sheetIndex,
  onSelectSheet,
  onAddSheet,
  selection,
  range,
  onSelectCell,
  zoom,
  editingValue,
  onEditingChange,
  onCommit,
  onPasteMatrix,
  onClearRange,
  dragging,
  onDragOver,
  onDragLeave,
  onDrop,
}: PreviewProps): React.JSX.Element {
  const [dense, setDense] = useState(false);
  const [scrollTop, setScrollTop] = useState(0);
  const [viewportHeight, setViewportHeight] = useState(640);
  /** R1.1 B3 — 셀 내(inline) 편집기 열림 여부. 수식줄과 같은 `editingValue`를 공유한다. */
  const [inline, setInline] = useState(false);
  const inlineRef = useRef<HTMLInputElement | null>(null);
  /** 한글 IME 조합 중 Enter·Esc·화살표를 엔진 동작으로 가로채지 않는다(R1.1 Q7). */
  const ime = useImeGuard();
  const modelRows = sheet?.rows.length ?? 0;
  const modelColumns = sheet?.rows.reduce((max, row) => Math.max(max, row.length), 0) ?? 0;
  const rowCount = Math.max(modelRows, MIN_ROWS);
  const columnCount = Math.max(modelColumns, MIN_COLUMNS);
  const rowHeight = Math.max(12, Math.round((dense ? 20 : 26) * (zoom / 100)));
  const virtual = rowCount > VIRTUAL_ROW_THRESHOLD;
  const windowStart = virtual ? Math.max(0, Math.floor(scrollTop / rowHeight) - OVERSCAN_ROWS) : 0;
  const windowEnd = virtual
    ? Math.min(rowCount, Math.ceil((scrollTop + viewportHeight) / rowHeight) + OVERSCAN_ROWS)
    : rowCount;
  const visibleRows = useMemo(
    () => Array.from({ length: Math.max(0, windowEnd - windowStart) }, (_, offset) => windowStart + offset),
    [windowEnd, windowStart],
  );
  const format = createCellFormatter(sheet);
  const bounds = useMemo(() => ({ rowCount, columnCount }), [columnCount, rowCount]);
  const inRange = useCallback(
    (row: number, column: number): boolean =>
      row >= range.from.row &&
      row <= range.to.row &&
      column >= range.from.column &&
      column <= range.to.column,
    [range],
  );

  // 병합 범위: 앵커는 colSpan/rowSpan으로 그리고 슬레이브는 건너뛴다.
  const merges = useMemo(() => {
    const spans = new Map<string, { rowSpan: number; colSpan: number }>();
    const covered = new Set<string>();
    for (const reference of sheet?.merges ?? []) {
      const [from, to] = reference.split(':');
      if (from === undefined || to === undefined) continue;
      try {
        const start = parseCellAddress(from);
        const end = parseCellAddress(to);
        spans.set(`${start.row}:${start.column}`, {
          rowSpan: end.row - start.row + 1,
          colSpan: end.column - start.column + 1,
        });
        for (let row = start.row; row <= end.row; row += 1) {
          for (let column = start.column; column <= end.column; column += 1) {
            if (row === start.row && column === start.column) continue;
            covered.add(`${row}:${column}`);
          }
        }
      } catch {
        /* 잘못된 병합 참조는 무시 */
      }
    }
    return { spans, covered };
  }, [sheet]);

  // 파일의 열 너비를 화면에 반영한다(문자 폭 ≈ 7px).
  const columnWidth = useCallback(
    (index: number): number => {
      const defined = sheet?.columns?.[index]?.width;
      const characters = defined ?? 12;
      return Math.round((characters * 7 + 5) * (zoom / 100));
    },
    [sheet, zoom],
  );

  // 마우스 드래그로 범위를 잡는다(앵커 → 포커스).
  const draggingRef = useRef(false);
  useEffect(() => {
    const stop = (): void => {
      draggingRef.current = false;
    };
    window.addEventListener('mouseup', stop);
    return () => window.removeEventListener('mouseup', stop);
  }, []);

  useEffect(() => {
    const target = document.querySelector('td[data-selected="true"]');
    target?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }, [selection]);

  useEffect(() => {
    if (inline) inlineRef.current?.focus();
  }, [inline, selection.row, selection.column, sheetIndex]);

  const applyPastedText = useCallback(
    (text: string) => {
      const matrix = parseTsv(text);
      if (matrix.length === 0) return;
      onPasteMatrix?.(matrix);
    },
    [onPasteMatrix],
  );

  const copyRange = useCallback(
    async (cut: boolean) => {
      const text = rangeToTsv(sheet, range);
      await writeClipboard(text);
      if (cut) onClearRange?.();
    },
    [onClearRange, range, sheet],
  );

  const pasteFromClipboard = useCallback(async () => {
    try {
      const text = (await navigator.clipboard?.readText?.()) ?? '';
      if (text !== '') applyPastedText(text);
    } catch {
      /* 클립보드 읽기 권한이 없으면 브라우저 paste 이벤트 경로에 맡긴다. */
    }
  }, [applyPastedText]);

  /**
   * 그리드 키보드 탐색·클립보드 — R1.1 B3.
   * 방향키·Tab/Shift+Tab·Enter/Shift+Enter·Home/End·Ctrl+Home/End·Ctrl+화살표,
   * Ctrl+C/X/V TSV(범위는 `xlsx.range.set` 경유), 문자 키로 셀 내 편집기 진입.
   */
  const handleKeyDown = useCallback(
    (event: React.KeyboardEvent<HTMLDivElement>) => {
      if (event.target instanceof HTMLInputElement || event.target instanceof HTMLTextAreaElement) return;
      if (ime.shouldIgnoreKey(event)) return;
      const mod = event.ctrlKey || event.metaKey;
      if (mod && !event.altKey) {
        const key = event.key.toLowerCase();
        if (key === 'c') {
          event.preventDefault();
          void copyRange(false);
          return;
        }
        if (key === 'x') {
          event.preventDefault();
          void copyRange(true);
          return;
        }
        if (key === 'v') {
          event.preventDefault();
          void pasteFromClipboard();
          return;
        }
      }
      const action = navActionFor(event);
      if (action !== null) {
        event.preventDefault();
        setInline(false);
        onSelectCell(navigateCell(sheet, selection, action, bounds));
        return;
      }
      // 인쇄 문자 키 → 선택 셀의 인라인 편집기 시작(입력한 글자로 대체).
      if (!mod && !event.altKey && event.key.length === 1) {
        event.preventDefault();
        onEditingChange(event.key);
        setInline(true);
      }
    },
    [bounds, copyRange, ime, onEditingChange, onSelectCell, pasteFromClipboard, selection, sheet],
  );

  /** 셀 내 편집기 키 처리 — 조합 중 Enter/Esc/Tab은 IME에 양보한다(Q7). */
  const handleEditorKey = (event: React.KeyboardEvent<HTMLInputElement>): void => {
    if (ime.shouldIgnoreKey(event)) {
      if (event.key === 'Enter') event.preventDefault();
      return;
    }
    const value = event.currentTarget.value;
    if (event.key === 'Enter') {
      event.preventDefault();
      const next = navigateCell(sheet, selection, event.shiftKey ? 'shiftEnter' : 'enter', bounds);
      setInline(false);
      onCommit(value);
      onSelectCell(next);
      return;
    }
    if (event.key === 'Escape') {
      event.preventDefault();
      setInline(false);
      onEditingChange(null);
      return;
    }
    if (event.key === 'Tab') {
      event.preventDefault();
      const next = navigateCell(sheet, selection, event.shiftKey ? 'shiftTab' : 'tab', bounds);
      setInline(false);
      onCommit(value);
      onSelectCell(next);
    }
  };

  return (
    <section
      className={`panel panel--preview sheet${dragging ? ' sheet--dragging' : ''}`}
      aria-label="미리보기"
      data-testid="pane-preview"
      onDragOver={onDragOver}
      onDragLeave={onDragLeave}
      onDrop={onDrop}
    >
      <div className="sheet__bar" role="tablist" aria-label="시트">
        <button
          type="button"
          className={`sheet__tab sheet__tab--density${dense ? ' sheet__tab--on' : ''}`}
          onClick={() => setDense((value) => !value)}
          data-testid="grid-density"
          aria-pressed={dense}
          title="행 높이를 바꿉니다(고밀도)"
        >
          {dense ? '촘촘' : '보통'}
        </button>
        {sheets.map((item, index) => (
          <button
            key={item.name}
            type="button"
            role="tab"
            className="sheet__tab"
            aria-selected={index === sheetIndex}
            onClick={() => onSelectSheet(index)}
            data-testid={`sheet-tab-${index}`}
          >
            <span
              className="sheet__tab-dot"
              style={item.tabColor === undefined ? undefined : { background: item.tabColor }}
              aria-hidden="true"
            />
            {item.name}
          </button>
        ))}
        <button type="button" className="sheet__tab sheet__tab--add" onClick={onAddSheet} data-testid="tab-add-sheet" title="시트 추가">
          +
        </button>
      </div>

      <div className="formula-bar" data-testid="formula-bar">
        <span className="formula-bar__address" data-testid="formula-address">
          {rangeAddress(range)}
        </span>
        <span className="formula-bar__fx" aria-hidden="true">ƒx</span>
        <input
          className="formula-bar__input"
          data-testid="cell-input"
          aria-label="셀 값 또는 수식 입력"
          placeholder="값 또는 =수식 (Enter로 반영)"
          value={editingValue}
          onChange={(event) => onEditingChange(event.target.value)}
          onCompositionStart={ime.onCompositionStart}
          onCompositionEnd={ime.onCompositionEnd}
          onKeyDown={(event) => {
            // 조합 중 Enter/Esc는 조합 확정·취소용이다 — 커밋·편집 취소를 실행하지 않는다.
            if (ime.shouldIgnoreKey(event)) return;
            if (event.key === 'Enter') {
              event.preventDefault();
              setInline(false);
              onCommit(event.currentTarget.value);
            } else if (event.key === 'Escape') {
              event.preventDefault();
              setInline(false);
              onEditingChange(null);
            }
          }}
        />
        <button
          type="button"
          className="btn btn--tiny"
          data-testid="commit-cell"
          onClick={() => {
            setInline(false);
            onCommit(editingValue);
          }}
        >
          입력
        </button>
      </div>

      <div
        className={`sheet__scroll${dense ? ' sheet__scroll--dense' : ''}`}
        tabIndex={0}
        onKeyDown={handleKeyDown}
        onPaste={(event) => {
          if (event.target instanceof HTMLInputElement) return;
          const text = event.clipboardData.getData('text/plain');
          if (text === '') return;
          event.preventDefault();
          applyPastedText(text);
        }}
        onScroll={(event) => setScrollTop(event.currentTarget.scrollTop)}
        ref={(node) => {
          if (node !== null && node.clientHeight > 0 && Math.abs(node.clientHeight - viewportHeight) > 24) {
            setViewportHeight(node.clientHeight);
          }
        }}
        style={{ '--zoom': zoom / 100, '--row-h': `${rowHeight}px` } as React.CSSProperties}
        aria-label={`${sheet?.name ?? ''} 시트 표`}
        data-virtualized={virtual ? 'true' : 'false'}
      >
        {sheet === undefined ? (
          <p className="grid__empty">표시할 시트가 없습니다.</p>
        ) : (
          <table className="grid" data-testid="sheet-grid">
            <colgroup>
              <col />
              {Array.from({ length: columnCount }, (_, column) => (
                <col key={column} style={{ width: `${columnWidth(column)}px` }} />
              ))}
            </colgroup>
            <thead>
              <tr>
                <th aria-label="행 머리글" />
                {Array.from({ length: columnCount }, (_, column) => (
                  <th key={column} scope="col">
                    {columnLabel(column)}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {virtual && windowStart > 0 ? (
                <tr aria-hidden="true" className="grid__spacer">
                  <td colSpan={columnCount + 1} style={{ height: `${windowStart * rowHeight}px`, padding: 0, border: 0 }} />
                </tr>
              ) : null}
              {visibleRows.map((rowIndex) => (
                <tr key={rowIndex} data-row={rowIndex + 1}>
                  <th scope="row">{rowIndex + 1}</th>
                  {Array.from({ length: columnCount }, (_, column) => {
                    const key = `${rowIndex}:${column}`;
                    if (merges.covered.has(key)) return null;
                    const cell = sheet.rows[rowIndex]?.[column];
                    const span = merges.spans.get(key);
                    const isSelected = selection.row === rowIndex && selection.column === column;
                    const value = format(cell);
                    const align = cell === undefined ? 'left' : alignmentFor(cell);
                    return (
                      <td
                        key={column}
                        data-selected={isSelected}
                        colSpan={span?.colSpan}
                        rowSpan={span?.rowSpan}
                        style={cell === undefined ? undefined : cellStyle(cell)}
                        data-in-range={inRange(rowIndex, column)}
                        data-editing={inline && isSelected ? 'true' : undefined}
                        onMouseDown={(event) => {
                          if ((event.target as HTMLElement).closest('.grid__editor') !== null) return;
                          if (event.shiftKey) return; // Shift 클릭은 앵커를 유지하고 범위만 넓힌다.
                          draggingRef.current = true;
                          setInline(false);
                          onSelectCell({ row: rowIndex, column });
                        }}
                        onMouseEnter={() => {
                          if (draggingRef.current) onSelectCell({ row: rowIndex, column }, true);
                        }}
                        onClick={(event) => {
                          if ((event.target as HTMLElement).closest('.grid__editor') !== null) return;
                          setInline(false);
                          onSelectCell({ row: rowIndex, column }, event.shiftKey);
                        }}
                        onDoubleClick={(event) => {
                          if ((event.target as HTMLElement).closest('.grid__editor') !== null) return;
                          event.preventDefault();
                          onSelectCell({ row: rowIndex, column });
                          onEditingChange(cell?.value !== undefined && isFormula(cell.value) ? `=${cell.value.formula}` : value);
                          setInline(true);
                        }}
                        aria-label={cellAddress(rowIndex, column)}
                      >
                        {inline && isSelected ? (
                          <input
                            ref={inlineRef}
                            className="grid__editor"
                            data-testid="cell-editor"
                            aria-label={`${cellAddress(rowIndex, column)} 편집`}
                            value={editingValue}
                            onChange={(event) => onEditingChange(event.target.value)}
                            onCompositionStart={ime.onCompositionStart}
                            onCompositionEnd={ime.onCompositionEnd}
                            onKeyDown={handleEditorKey}
                            onMouseDown={(event) => event.stopPropagation()}
                            onClick={(event) => event.stopPropagation()}
                            onDoubleClick={(event) => event.stopPropagation()}
                          />
                        ) : (
                          <button
                            type="button"
                            className={`grid__cell${align === 'right' ? ' grid__cell--num' : ''}${align === 'center' ? ' grid__cell--center' : ''}${isSelected ? ' grid__cell--selected' : ''}${inRange(rowIndex, column) ? ' grid__cell--range' : ''}`}
                            tabIndex={isSelected ? 0 : -1}
                          >
                            <span style={{ textDecoration: cell?.style?.underline === true ? 'underline' : undefined }}>
                              {value}
                            </span>
                            {cell !== undefined && isFormula(cell.value) ? (
                              <span className="grid__formula" title={`=${cell.value.formula}`}>
                                ƒ
                              </span>
                            ) : null}
                          </button>
                        )}
                      </td>
                    );
                  })}
                </tr>
              ))}
              {virtual && windowEnd < rowCount ? (
                <tr aria-hidden="true" className="grid__spacer">
                  <td colSpan={columnCount + 1} style={{ height: `${(rowCount - windowEnd) * rowHeight}px`, padding: 0, border: 0 }} />
                </tr>
              ) : null}
            </tbody>
          </table>
        )}
      </div>
    </section>
  );
}
