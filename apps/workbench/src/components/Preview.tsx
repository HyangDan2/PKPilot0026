import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';

import { cellAddress, columnLabel, isFormula, parseCellAddress, rangeAddress } from '@pkpilot0026/xlsx';
import type { Cell, CellRange, Sheet } from '@pkpilot0026/xlsx';

import type { Selection } from '../App';
import { alignmentFor, createCellFormatter } from '../lib/format';
import { useImeGuard } from '../lib/use-ime-guard';
import { navActionFor, navigateCell, parseTsv, rangeToTsv } from '../lib/xlsx-grid';
import { Icon } from './Icon';

export interface XlsxGridEditApi {
  readonly cut: () => void;
  readonly copy: () => void;
  readonly paste: () => void;
  readonly clear: () => void;
}

export type XlsxGridSelectionKind = 'cell' | 'row' | 'col';

/**
 * XLSX 셀 앵커 그림 — A 엔진 `xlsx.sheet.read`의 `drawings[]`(R1.3 FINAL additive)에서 만든다.
 * `App`이 `readMediaPart`로 읽은 data URL을 `src`로 넘기며, 여기서는 위치·크기(px, 100% 기준)만 계산한다.
 */
export interface XlsxImageAnchor {
  readonly id: string;
  readonly alt?: string;
  readonly src: string;
  readonly contentType: string;
  /** twoCellAnchor·oneCellAnchor 공통 시작 셀(absoluteAnchor면 undefined). */
  readonly fromColumn?: number;
  readonly fromRow?: number;
  readonly fromColumnOffsetPx?: number;
  readonly fromRowOffsetPx?: number;
  /** twoCellAnchor 끝 셀. */
  readonly toColumn?: number;
  readonly toRow?: number;
  readonly toColumnOffsetPx?: number;
  readonly toRowOffsetPx?: number;
  /** oneCellAnchor의 `ext`(px, 100% 기준) 또는 끝 셀 대신 크기. */
  readonly widthPx?: number;
  readonly heightPx?: number;
  /** absoluteAnchor의 `pos`(px, 100% 기준 — 시트 기준). */
  readonly absoluteX?: number;
  readonly absoluteY?: number;
}

interface PreviewProps {
  readonly sheet: Sheet | undefined;
  readonly sheets: readonly Sheet[];
  readonly sheetIndex: number;
  readonly onSelectSheet: (index: number) => void;
  readonly onAddSheet: () => void;
  readonly selection: Selection;
  readonly range: CellRange;
  readonly onSelectCell: (selection: Selection, extend?: boolean, kind?: XlsxGridSelectionKind) => void;
  readonly zoom: number;
  readonly editingValue: string;
  readonly onEditingChange: (value: string | null) => void;
  readonly onCommit: (input: string) => void;
  /** Ctrl+V TSV 붙여넣기 — App이 `xlsx.range.set`로 범위에 쓴다. */
  readonly onPasteMatrix?: (matrix: string[][]) => void;
  /** Ctrl+X 잘라내기 뒤 원본 범위 지우기 — App의 `xlsx.range.clear` 경로. */
  readonly onClearRange?: () => void;
  /** 편집 메뉴(잘라내기/복사/붙여넣기/지우기)가 같은 그리드 핸들러를 호출하도록 노출한다. */
  readonly editApiRef?: React.MutableRefObject<XlsxGridEditApi | null>;
  /** R1.3 Final B — 행·열 삽입/삭제(엔진 `xlsx.rows.*`·`xlsx.cols.*`). */
  readonly onRowInsert?: () => void;
  readonly onRowDelete?: () => void;
  readonly onColInsert?: () => void;
  readonly onColDelete?: () => void;
  /** 이 시트에 미리보기 미지원 그림(도형 앵커)이 있는가 — 명시 표시용. */
  readonly unsupportedImages?: number;
  /** A 계약 합류 시 채워지는 셀 앵커 그림 목록. */
  readonly imageAnchors?: readonly XlsxImageAnchor[];
  readonly dragging: boolean;
  readonly onDragOver: (event: React.DragEvent<HTMLElement>) => void;
  readonly onDragLeave: () => void;
  readonly onDrop: (event: React.DragEvent<HTMLElement>) => void;
}

/** 빈 시트에서도 넉넉히 편집할 수 있도록 기본 격자를 Excel처럼 넓게 그린다(가상화 · 경계에서 확장). */
const MIN_ROWS = 60;
const MIN_COLUMNS = 12;
/** 선택·스크롤이 경계에 닿을 때 늘리는 행/열 단위. */
const GROW_ROWS = 40;
const GROW_COLUMNS = 8;
/** 최대 추가 확장(총 5,000행·500열까지 — 전체 시트 DOM 렌더링 금지). */
const MAX_EXTRA_ROWS = 5000;
const MAX_EXTRA_COLUMNS = 500;

/** 이 행 수를 넘으면 보이는 구간만 그린다(고밀도 프리뷰 — B306). */
const VIRTUAL_ROW_THRESHOLD = 140;
const OVERSCAN_ROWS = 6;

type GridContextKind = 'row' | 'col' | 'cell';

interface GridContextState {
  readonly x: number;
  readonly y: number;
  readonly kind: GridContextKind;
}

const BORDER_CSS: Readonly<Record<string, { readonly width: string; readonly style: string }>> = {
  thin: { width: '1px', style: 'solid' },
  medium: { width: '2px', style: 'solid' },
  thick: { width: '3px', style: 'solid' },
  dashed: { width: '1px', style: 'dashed' },
  dotted: { width: '1px', style: 'dotted' },
  double: { width: '3px', style: 'double' },
};

function cellBorderCss(cell: Cell): React.CSSProperties {
  const border = cell.style?.border;
  if (border === undefined) return {};
  const color = border.color ?? '#1F2937';
  const css: React.CSSProperties = {};
  const side = (line: string | undefined): string | undefined => {
    if (line === undefined) return undefined;
    const def = BORDER_CSS[line] ?? BORDER_CSS['thin']!;
    return `${def.width} ${def.style} ${color}`;
  };
  const top = side(border.top);
  const right = side(border.right);
  const bottom = side(border.bottom);
  const left = side(border.left);
  if (top !== undefined) css.borderTop = top;
  if (right !== undefined) css.borderRight = right;
  if (bottom !== undefined) css.borderBottom = bottom;
  if (left !== undefined) css.borderLeft = left;
  return css;
}

function cellStyle(cell: Cell): React.CSSProperties {
  const style: React.CSSProperties = {};
  if (cell.style?.bold === true) style.fontWeight = 650;
  if (cell.style?.italic === true) style.fontStyle = 'italic';
  if (cell.style?.underline === true) style.textDecoration = 'underline';
  if (cell.style?.color !== undefined) style.color = cell.style.color;
  if (cell.style?.fill !== undefined) style.background = cell.style.fill;
  // R1.3 — 기본 글꼴명·크기·테두리(`xlsx.range.style` 10필드)
  if (cell.style?.fontFamily !== undefined) style.fontFamily = cell.style.fontFamily;
  if (cell.style?.fontSizePt !== undefined) style.fontSize = `${cell.style.fontSizePt}pt`;
  return { ...style, ...cellBorderCss(cell) };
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
  editApiRef,
  onRowInsert,
  onRowDelete,
  onColInsert,
  onColDelete,
  unsupportedImages = 0,
  imageAnchors,
  dragging,
  onDragOver,
  onDragLeave,
  onDrop,
}: PreviewProps): React.JSX.Element {
  const [dense, setDense] = useState(false);
  const [scrollTop, setScrollTop] = useState(0);
  const [viewportHeight, setViewportHeight] = useState(640);
  /** 확장 격자 — Excel처럼 화면의 16행/8열이 편집 한계가 되지 않게 선택·스크롤에 맞춰 늘린다. */
  const [extraRows, setExtraRows] = useState(0);
  const [extraColumns, setExtraColumns] = useState(0);
  /** R1.1 B3 — 셀 내(inline) 편집기 열림 여부. 수식줄과 같은 `editingValue`를 공유한다. */
  const [inline, setInline] = useState(false);
  const inlineRef = useRef<HTMLInputElement | null>(null);
  /** 그리드 컨텍스트 메뉴 — 우클릭·키보드 메뉴 키·터치로 연다. */
  const [contextMenu, setContextMenu] = useState<GridContextState | null>(null);
  const contextMenuRef = useRef<HTMLDivElement | null>(null);
  const contextTriggerRef = useRef<HTMLElement | null>(null);
  /** 그리드 키보드 탐색의 단일 포커스 지점 — 클릭·편집 종료 뒤 항상 이 컨테이너로 포커스를 되돌린다(R1.3 X1·X2). */
  const gridRef = useRef<HTMLDivElement | null>(null);
  const focusGrid = useCallback(() => {
    const node = gridRef.current;
    if (node === null) return;
    node.focus({ preventScroll: true });
  }, []);
  const focusGridSoon = useCallback(() => {
    if (typeof requestAnimationFrame === 'function') requestAnimationFrame(() => focusGrid());
    else focusGrid();
  }, [focusGrid]);
  /** 한글 IME 조합 중 Enter·Esc·화살표를 엔진 동작으로 가로채지 않는다(R1.1 Q7). */
  const ime = useImeGuard();
  /** 시트가 바뀌면 확장 격자·메뉴·편집 상태를 초기화한다. */
  useEffect(() => {
    setExtraRows(0);
    setExtraColumns(0);
    setInline(false);
    setContextMenu(null);
  }, [sheetIndex]);

  // 병합 범위: 앵커는 colSpan/rowSpan으로 그리고 슬레이브는 건너뛴다. 병합 끝 좌표도 경계에 포함한다.
  const merges = useMemo(() => {
    const spans = new Map<string, { rowSpan: number; colSpan: number }>();
    const covered = new Set<string>();
    let maxRow = 0;
    let maxColumn = 0;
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
        maxRow = Math.max(maxRow, end.row);
        maxColumn = Math.max(maxColumn, end.column);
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
    return { spans, covered, maxRow: maxRow + 1, maxColumn: maxColumn + 1 };
  }, [sheet]);

  const modelRows = sheet?.rows.length ?? 0;
  const modelColumns = sheet?.rows.reduce((max, row) => Math.max(max, row.length), 0) ?? 0;
  const usedRows = Math.max(modelRows, merges.maxRow, 1);
  const usedColumns = Math.max(modelColumns, sheet?.columns?.length ?? 0, merges.maxColumn, 1);
  const rowCount = Math.max(usedRows + 1, MIN_ROWS) + extraRows;
  const columnCount = Math.max(usedColumns + 1, MIN_COLUMNS) + extraColumns;
  const rowHeight = Math.max(12, Math.round((dense ? 20 : 26) * (zoom / 100)));
  const headerHeight = Math.round(24 * (zoom / 100));
  const rowHeaderWidth = Math.round(46 * (zoom / 100));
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
      row >= range.from.row && row <= range.to.row && column >= range.from.column && column <= range.to.column,
    [range],
  );
  /** 열 머리글 클릭으로 그 열 전체가 선택된 상태인가(머리글 하이라이트용). */
  const isWholeColumnSelected = useCallback(
    (column: number): boolean =>
      range.from.column <= column && column <= range.to.column && range.from.row === 0 && range.to.row === rowCount - 1,
    [range, rowCount],
  );
  const isWholeRowSelected = useCallback(
    (row: number): boolean =>
      range.from.row <= row && row <= range.to.row && range.from.column === 0 && range.to.column === columnCount - 1,
    [columnCount, range],
  );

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

  // 선택이 가장자리에 닿으면 격자를 늘린다 — 화살표·Tab·연속 편집이 기본 60행/12열에서 멈추지 않는다.
  useEffect(() => {
    if (selection.row >= rowCount - 3) {
      setExtraRows((current) => Math.min(MAX_EXTRA_ROWS, current + GROW_ROWS));
    }
    if (selection.column >= columnCount - 3) {
      setExtraColumns((current) => Math.min(MAX_EXTRA_COLUMNS, current + GROW_COLUMNS));
    }
  }, [selection.row, selection.column, rowCount, columnCount]);

  useEffect(() => {
    const container = gridRef.current;
    if (container === null) return;
    const target = container.querySelector<HTMLElement>('td[data-selected="true"]');
    if (target !== null) {
      target.scrollIntoView({ block: 'nearest', inline: 'nearest' });
      return;
    }
    // 가상화 구간 밖으로 선택이 점프한 경우(Ctrl+End 등) — 선택 행이 보이도록 스크롤한다.
    if (virtual) {
      const top = selection.row * rowHeight + headerHeight;
      if (top < container.scrollTop + headerHeight || top > container.scrollTop + container.clientHeight - rowHeight) {
        container.scrollTop = Math.max(0, top - headerHeight - rowHeight * 2);
        setScrollTop(container.scrollTop);
      }
    }
  }, [selection, sheetIndex, rowHeight, headerHeight, virtual]);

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

  // 편집 메뉴(파일/편집)도 그리드와 같은 핸들러를 쓰게 노출한다 — 별도 엔진 경로를 만들지 않는다.
  useEffect(() => {
    if (editApiRef === undefined) return;
    editApiRef.current = {
      cut: () => void copyRange(true),
      copy: () => void copyRange(false),
      paste: () => void pasteFromClipboard(),
      clear: () => onClearRange?.(),
    };
    return () => {
      editApiRef.current = null;
    };
  }, [copyRange, editApiRef, onClearRange, pasteFromClipboard]);

  /* ── 컨텍스트 메뉴(우클릭·키보드 메뉴 키·터치) — 선택 기준 행·열 삽입/삭제 ─────── */

  const closeContextMenu = useCallback((restoreFocus: boolean) => {
    setContextMenu(null);
    if (restoreFocus) {
      const trigger = contextTriggerRef.current;
      contextTriggerRef.current = null;
      if (trigger !== null && trigger.isConnected) trigger.focus({ preventScroll: true });
      else focusGrid();
    }
  }, [focusGrid]);

  const clampContextMenu = useCallback((next: GridContextState) => {
    const menu = contextMenuRef.current;
    if (menu === null) return next;
    const rect = menu.getBoundingClientRect();
    const x = Math.min(next.x, Math.max(6, window.innerWidth - rect.width - 6));
    const y = Math.min(next.y, Math.max(6, window.innerHeight - rect.height - 6));
    return { ...next, x: Math.max(6, x), y: Math.max(6, y) };
  }, []);

  useLayoutEffect(() => {
    if (contextMenu === null) return;
    const clamped = clampContextMenu(contextMenu);
    if (clamped.x !== contextMenu.x || clamped.y !== contextMenu.y) setContextMenu(clamped);
  }, [clampContextMenu, contextMenu]);

  useEffect(() => {
    if (contextMenu === null) return;
    const first = contextMenuRef.current?.querySelector<HTMLButtonElement>('[role="menuitem"]:not(:disabled)');
    first?.focus({ preventScroll: true });
    const onPointerDown = (event: PointerEvent): void => {
      if (contextMenuRef.current?.contains(event.target as Node) === true) return;
      closeContextMenu(false);
    };
    const onKeyDown = (event: KeyboardEvent): void => {
      if (event.key === 'Escape') {
        event.preventDefault();
        closeContextMenu(true);
      }
    };
    const onScroll = (): void => closeContextMenu(false);
    document.addEventListener('pointerdown', onPointerDown, true);
    document.addEventListener('keydown', onKeyDown);
    window.addEventListener('scroll', onScroll, true);
    window.addEventListener('resize', onScroll);
    return () => {
      document.removeEventListener('pointerdown', onPointerDown, true);
      document.removeEventListener('keydown', onKeyDown);
      window.removeEventListener('scroll', onScroll, true);
      window.removeEventListener('resize', onScroll);
    };
  }, [closeContextMenu, contextMenu]);

  const openContextMenuAt = useCallback(
    (kind: GridContextKind, x: number, y: number, trigger?: HTMLElement | null) => {
      contextTriggerRef.current = trigger ?? null;
      setInline(false);
      setContextMenu({ x, y, kind });
    },
    [],
  );

  const ensureRowSelected = useCallback(
    (rowIndex: number) => {
      if (range.from.row <= rowIndex && rowIndex <= range.to.row && range.from.column === 0 && range.to.column === columnCount - 1) {
        return;
      }
      onSelectCell({ row: rowIndex, column: 0 }, false, 'row');
      onSelectCell({ row: rowIndex, column: Math.max(0, columnCount - 1) }, true, 'row');
    },
    [columnCount, onSelectCell, range],
  );

  const ensureColumnSelected = useCallback(
    (column: number) => {
      if (range.from.column <= column && column <= range.to.column && range.from.row === 0 && range.to.row === rowCount - 1) {
        return;
      }
      onSelectCell({ row: 0, column }, false, 'col');
      onSelectCell({ row: Math.max(0, rowCount - 1), column }, true, 'col');
    },
    [onSelectCell, range, rowCount],
  );

  const ensureCellSelected = useCallback(
    (rowIndex: number, column: number) => {
      if (inRange(rowIndex, column)) return;
      onSelectCell({ row: rowIndex, column });
    },
    [inRange, onSelectCell],
  );

  /** 키보드 컨텍스트 메뉴 키·Shift+F10 — 선택 셀 아래에 메뉴를 연다. */
  const openContextMenuForSelection = useCallback(() => {
    const cell = gridRef.current?.querySelector<HTMLElement>('td[data-selected="true"]');
    const rect = cell?.getBoundingClientRect();
    const x = rect === undefined ? 24 : Math.min(Math.max(6, rect.left), window.innerWidth - 220);
    const y = rect === undefined ? 24 : Math.min(Math.max(6, rect.bottom), window.innerHeight - 190);
    openContextMenuAt('cell', x, y, null);
  }, [openContextMenuAt]);

  const onContextMenuKeyDown = (event: React.KeyboardEvent<HTMLDivElement>): void => {
    if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp' && event.key !== 'Home' && event.key !== 'End') return;
    event.preventDefault();
    const buttons = Array.from(contextMenuRef.current?.querySelectorAll<HTMLButtonElement>('[role="menuitem"]:not(:disabled)') ?? []);
    if (buttons.length === 0) return;
    const current = buttons.indexOf(document.activeElement as HTMLButtonElement);
    let next = current + 1;
    if (event.key === 'ArrowUp') next = current - 1;
    if (event.key === 'Home') next = 0;
    if (event.key === 'End') next = buttons.length - 1;
    next = ((next % buttons.length) + buttons.length) % buttons.length;
    buttons[next]?.focus();
  };

  interface ContextItem {
    readonly id: string;
    readonly label: string;
    readonly icon: 'row-plus' | 'row-minus' | 'col-plus' | 'col-minus' | 'eraser';
    readonly shortcut?: string;
    readonly testId: string;
    readonly group: 'row' | 'col' | 'clear';
    readonly run: () => void;
  }

  const contextItems: readonly ContextItem[] =
    contextMenu === null
      ? []
      : [
          ...(contextMenu.kind === 'row' || contextMenu.kind === 'cell'
            ? [
                {
                  id: 'row-insert',
                  label: '행 삽입',
                  icon: 'row-plus' as const,
                  shortcut: 'Ctrl+Shift++',
                  testId: 'sheet-context-row-insert',
                  group: 'row' as const,
                  run: () => onRowInsert?.(),
                },
                {
                  id: 'row-delete',
                  label: '행 삭제',
                  icon: 'row-minus' as const,
                  shortcut: 'Ctrl+Shift+-',
                  testId: 'sheet-context-row-delete',
                  group: 'row' as const,
                  run: () => onRowDelete?.(),
                },
              ]
            : []),
          ...(contextMenu.kind === 'col' || contextMenu.kind === 'cell'
            ? [
                {
                  id: 'col-insert',
                  label: '열 삽입',
                  icon: 'col-plus' as const,
                  testId: 'sheet-context-col-insert',
                  group: 'col' as const,
                  run: () => onColInsert?.(),
                },
                {
                  id: 'col-delete',
                  label: '열 삭제',
                  icon: 'col-minus' as const,
                  testId: 'sheet-context-col-delete',
                  group: 'col' as const,
                  run: () => onColDelete?.(),
                },
              ]
            : []),
          {
            id: 'clear',
            label: '내용 지우기',
            icon: 'eraser' as const,
            testId: 'sheet-context-clear',
            group: 'clear' as const,
            run: () => onClearRange?.(),
          },
        ];

  /**
   * 그리드 키보드 탐색·클립보드 — R1.1 B3 + R1.3 Final B.
   * 방향키·Tab/Shift+Tab·Enter/Shift+Enter·Home/End·Ctrl+Home/End·Ctrl+화살표,
   * Ctrl+C/X/V TSV(범위는 `xlsx.range.set` 경유), 문자 키로 셀 내 편집기 진입.
   * Ctrl+Shift+Plus/Minus → 행 삽입/삭제, 메뉴 키·Shift+F10 → 컨텍스트 메뉴, Delete → 내용 지우기.
   */
  const handleKeyDown = useCallback(
    (event: React.KeyboardEvent<HTMLDivElement>) => {
      if (event.target instanceof HTMLInputElement || event.target instanceof HTMLTextAreaElement) return;
      if (ime.shouldIgnoreKey(event)) return;
      const mod = event.ctrlKey || event.metaKey;
      if (mod && event.shiftKey && (event.key === '+' || event.key === '=')) {
        event.preventDefault();
        event.stopPropagation();
        onRowInsert?.();
        return;
      }
      if (mod && event.shiftKey && (event.key === '-' || event.key === '_')) {
        event.preventDefault();
        event.stopPropagation();
        onRowDelete?.();
        return;
      }
      if (event.key === 'ContextMenu' || (event.shiftKey && event.key === 'F10')) {
        event.preventDefault();
        event.stopPropagation();
        openContextMenuForSelection();
        return;
      }
      if (event.key === 'Delete') {
        event.preventDefault();
        onClearRange?.();
        return;
      }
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
    [
      bounds,
      copyRange,
      ime,
      onClearRange,
      onEditingChange,
      onRowDelete,
      onRowInsert,
      onSelectCell,
      openContextMenuForSelection,
      pasteFromClipboard,
      selection,
      sheet,
    ],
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
      focusGridSoon();
      return;
    }
    if (event.key === 'Escape') {
      event.preventDefault();
      setInline(false);
      onEditingChange(null);
      focusGridSoon();
      return;
    }
    if (event.key === 'Tab') {
      event.preventDefault();
      const next = navigateCell(sheet, selection, event.shiftKey ? 'shiftTab' : 'tab', bounds);
      setInline(false);
      onCommit(value);
      onSelectCell(next);
      focusGridSoon();
    }
  };

  /** 스크롤이 끝에 가까워지면 행·열을 더 그린다(가상화 유지 — 전체 시트 DOM 렌더링 금지). */
  const handleScroll = (event: React.UIEvent<HTMLDivElement>): void => {
    const element = event.currentTarget;
    setScrollTop(element.scrollTop);
    const verticalOverflow = element.scrollHeight > element.clientHeight + 4;
    if (verticalOverflow && element.scrollTop + element.clientHeight >= element.scrollHeight - rowHeight * 4) {
      setExtraRows((current) => (current >= MAX_EXTRA_ROWS ? current : Math.min(MAX_EXTRA_ROWS, current + GROW_ROWS)));
    }
    // 가로 스크롤이 실제로 있을 때만 확장한다 — 모든 열이 화면에 들어오면 세로 스크롤만으로 늘리지 않는다.
    const horizontalOverflow = element.scrollWidth > element.clientWidth + 4;
    if (horizontalOverflow && element.scrollLeft + element.clientWidth >= element.scrollWidth - columnWidth(columnCount - 1) * 2) {
      setExtraColumns((current) =>
        current >= MAX_EXTRA_COLUMNS ? current : Math.min(MAX_EXTRA_COLUMNS, current + GROW_COLUMNS),
      );
    }
  };

  const columnOffsets = useMemo(() => {
    const offsets: number[] = [0];
    for (let column = 0; column < columnCount; column += 1) {
      offsets.push((offsets[column] ?? 0) + columnWidth(column));
    }
    return offsets;
  }, [columnCount, columnWidth]);

  const mapColumnOffsetPx = (column: number): number => rowHeaderWidth + (columnOffsets[Math.min(column, columnCount)] ?? 0);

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
        {unsupportedImages > 0 ? (
          <span
            className="sheet__image-note"
            data-testid="xlsx-image-unsupported"
            title="이 시트의 그림·개체 중 미리보기로 배치할 수 없는 항목입니다 — 원본은 그대로 보존됩니다."
          >
            <Icon name="image" size={13} />
            개체 {unsupportedImages} · 미리보기 미지원
          </span>
        ) : null}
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
              focusGridSoon();
            } else if (event.key === 'Escape') {
              event.preventDefault();
              setInline(false);
              onEditingChange(null);
              focusGridSoon();
            }
          }}
        />
        <button
          type="button"
          className="icon-btn icon-btn--sm formula-bar__commit"
          data-testid="commit-cell"
          aria-label="입력한 값 반영"
          title="입력한 값 반영 (Enter)"
          onClick={() => {
            setInline(false);
            onCommit(editingValue);
            focusGridSoon();
          }}
        >
          <Icon name="check" size={15} />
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
        onScroll={handleScroll}
        data-testid="grid-scroll"
        ref={(node) => {
          gridRef.current = node;
          if (node !== null && node.clientHeight > 0 && Math.abs(node.clientHeight - viewportHeight) > 24) {
            setViewportHeight(node.clientHeight);
          }
        }}
        style={{ '--zoom': zoom / 100, '--row-h': `${rowHeight}px` } as React.CSSProperties}
        aria-label={`${sheet?.name ?? ''} 시트 표`}
        data-virtualized={virtual ? 'true' : 'false'}
        data-row-cap={rowCount}
        data-col-cap={columnCount}
      >
        {sheet === undefined ? (
          <p className="grid__empty">표시할 시트가 없습니다.</p>
        ) : (
          <div className="grid__frame">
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
                  {Array.from({ length: columnCount }, (_, column) => {
                    const whole = isWholeColumnSelected(column);
                    return (
                      <th key={column} scope="col" data-selected-column={whole ? 'true' : undefined}>
                        <button
                          type="button"
                          className={`grid__head-btn${whole ? ' grid__head-btn--selected' : ''}`}
                          data-col-header={column}
                          aria-label={`${columnLabel(column)} 열 전체 선택`}
                          aria-pressed={whole}
                          title={`${columnLabel(column)} 열 전체 선택 · 우클릭으로 열 삽입/삭제`}
                          onClick={() => {
                            onSelectCell({ row: 0, column }, false, 'col');
                            onSelectCell({ row: Math.max(0, rowCount - 1), column }, true, 'col');
                            focusGrid();
                          }}
                          onContextMenu={(event) => {
                            event.preventDefault();
                            ensureColumnSelected(column);
                            openContextMenuAt('col', event.clientX, event.clientY, event.currentTarget);
                          }}
                        >
                          {columnLabel(column)}
                        </button>
                      </th>
                    );
                  })}
                </tr>
              </thead>
              <tbody>
                {virtual && windowStart > 0 ? (
                  <tr aria-hidden="true" className="grid__spacer">
                    <td colSpan={columnCount + 1} style={{ height: `${windowStart * rowHeight}px`, padding: 0, border: 0 }} />
                  </tr>
                ) : null}
                {visibleRows.map((rowIndex) => {
                  const wholeRow = isWholeRowSelected(rowIndex);
                  return (
                    <tr key={rowIndex} data-row={rowIndex + 1}>
                      <th scope="row" data-selected-row={wholeRow ? 'true' : undefined}>
                        <button
                          type="button"
                          className={`grid__head-btn${wholeRow ? ' grid__head-btn--selected' : ''}`}
                          data-row-header={rowIndex}
                          aria-label={`${rowIndex + 1}행 전체 선택`}
                          aria-pressed={wholeRow}
                          title={`${rowIndex + 1}행 전체 선택 · 우클릭으로 행 삽입/삭제`}
                          onClick={() => {
                            onSelectCell({ row: rowIndex, column: 0 }, false, 'row');
                            onSelectCell({ row: rowIndex, column: Math.max(0, columnCount - 1) }, true, 'row');
                            focusGrid();
                          }}
                          onContextMenu={(event) => {
                            event.preventDefault();
                            ensureRowSelected(rowIndex);
                            openContextMenuAt('row', event.clientX, event.clientY, event.currentTarget);
                          }}
                        >
                          {rowIndex + 1}
                        </button>
                      </th>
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
                              // 포커스를 그리드 컨테이너에 고정한다 — 버튼 기본 포커스(클릭 후 화살표 무반응)를 막는다.
                              event.preventDefault();
                              focusGrid();
                              if (event.shiftKey) {
                                // Shift 클릭은 앵커를 유지하고 범위만 넓힌다.
                                onSelectCell({ row: rowIndex, column }, true);
                                return;
                              }
                              draggingRef.current = true;
                              setInline(false);
                              onSelectCell({ row: rowIndex, column });
                            }}
                            onMouseEnter={() => {
                              if (draggingRef.current) onSelectCell({ row: rowIndex, column }, true);
                            }}
                            onClick={(event) => {
                              if ((event.target as HTMLElement).closest('.grid__editor') !== null) return;
                              // 키보드(Enter/Space)로 버튼을 누른 경우만 여기로 온다 — 포인터 선택은 mousedown에서 끝난다.
                              if (event.detail === 0) {
                                setInline(false);
                                onSelectCell({ row: rowIndex, column }, event.shiftKey);
                                focusGrid();
                              }
                            }}
                            onDoubleClick={(event) => {
                              if ((event.target as HTMLElement).closest('.grid__editor') !== null) return;
                              event.preventDefault();
                              onSelectCell({ row: rowIndex, column });
                              onEditingChange(cell?.value !== undefined && isFormula(cell.value) ? `=${cell.value.formula}` : value);
                              setInline(true);
                            }}
                            onContextMenu={(event) => {
                              event.preventDefault();
                              focusGrid();
                              ensureCellSelected(rowIndex, column);
                              openContextMenuAt('cell', event.clientX, event.clientY, event.currentTarget);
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
                                onContextMenu={(event) => event.stopPropagation()}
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
                  );
                })}
                {virtual && windowEnd < rowCount ? (
                  <tr aria-hidden="true" className="grid__spacer">
                    <td colSpan={columnCount + 1} style={{ height: `${(rowCount - windowEnd) * rowHeight}px`, padding: 0, border: 0 }} />
                  </tr>
                ) : null}
              </tbody>
            </table>
            {imageAnchors !== undefined && imageAnchors.length > 0 ? (
              <div className="grid__image-layer" data-testid="xlsx-image-layer" aria-label="시트 그림">
                {imageAnchors.map((anchor) => {
                  const zoomScale = zoom / 100;
                  const fromColumn = anchor.fromColumn ?? 0;
                  const fromRow = anchor.fromRow ?? 0;
                  const left =
                    anchor.absoluteX !== undefined
                      ? rowHeaderWidth + anchor.absoluteX * zoomScale
                      : mapColumnOffsetPx(fromColumn) + (anchor.fromColumnOffsetPx ?? 0) * zoomScale;
                  const top =
                    anchor.absoluteY !== undefined
                      ? headerHeight + anchor.absoluteY * zoomScale
                      : headerHeight + fromRow * rowHeight + (anchor.fromRowOffsetPx ?? 0) * zoomScale;
                  let width: number;
                  let height: number;
                  if (anchor.widthPx !== undefined && anchor.heightPx !== undefined) {
                    width = anchor.widthPx * zoomScale;
                    height = anchor.heightPx * zoomScale;
                  } else if (anchor.toColumn !== undefined && anchor.toRow !== undefined) {
                    const right = mapColumnOffsetPx(anchor.toColumn) + (anchor.toColumnOffsetPx ?? 0) * zoomScale;
                    const bottom = headerHeight + anchor.toRow * rowHeight + (anchor.toRowOffsetPx ?? 0) * zoomScale;
                    width = right - left;
                    height = bottom - top;
                  } else {
                    width = 0;
                    height = 0;
                  }
                  if (width <= 0 || height <= 0) return null;
                  return (
                    <div
                      key={anchor.id}
                      className="grid__image-anchor"
                      data-testid="xlsx-image-anchor"
                      data-content-type={anchor.contentType}
                      style={{ left: `${left}px`, top: `${top}px`, width: `${Math.max(1, width)}px`, height: `${Math.max(1, height)}px` }}
                    >
                      <img src={anchor.src} alt={anchor.alt ?? '시트 그림'} draggable={false} />
                    </div>
                  );
                })}
              </div>
            ) : null}
          </div>
        )}
      </div>

      {contextMenu !== null
        ? createPortal(
            <div
              ref={contextMenuRef}
              className="menu__list menu__list--fixed grid-context-menu"
              role="menu"
              aria-label="셀 컨텍스트 메뉴"
              data-testid="grid-context-menu"
              style={{ position: 'fixed', left: `${contextMenu.x}px`, top: `${contextMenu.y}px`, right: 'auto' }}
              onKeyDown={onContextMenuKeyDown}
              onContextMenu={(event) => event.preventDefault()}
            >
              {contextItems.map((item, index) => (
                <div key={item.id}>
                  {index > 0 && contextItems[index - 1]?.group !== item.group ? <div className="menu__sep" role="separator" /> : null}
                  <button
                    type="button"
                    role="menuitem"
                    className="menu__item"
                    data-testid={item.testId}
                    onClick={() => {
                      closeContextMenu(false);
                      item.run();
                      focusGridSoon();
                    }}
                  >
                    <Icon name={item.icon} size={15} />
                    <span>{item.label}</span>
                    {item.shortcut === undefined ? null : <span className="menu__kbd">{item.shortcut}</span>}
                  </button>
                </div>
              ))}
            </div>,
            document.body,
          )
        : null}
    </section>
  );
}
