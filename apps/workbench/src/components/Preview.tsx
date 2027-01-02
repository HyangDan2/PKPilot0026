import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { createPortal } from 'react-dom';

import {
  cellAddress,
  columnLabel,
  createSheetContext,
  evaluateFormula,
  isFormula,
  parseCellAddress,
  rangeAddress,
} from '@pkpilot0026/xlsx';
import type { Cell, CellRange, Sheet } from '@pkpilot0026/xlsx';

import type { Selection } from '../App';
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

export interface ParsedXlsxChartSeries {
  readonly name: string;
  readonly categories: readonly string[];
  readonly values: readonly number[];
}

export interface ParsedXlsxChart {
  readonly kind: 'col' | 'bar' | 'line' | 'area' | 'pie' | 'doughnut';
  readonly title: string;
  readonly series: readonly ParsedXlsxChartSeries[];
}

export interface XlsxChartAnchor {
  readonly id: string;
  readonly chart: ParsedXlsxChart;
  readonly fromColumn?: number;
  readonly fromRow?: number;
  readonly fromColumnOffsetPx?: number;
  readonly fromRowOffsetPx?: number;
  readonly toColumn?: number;
  readonly toRow?: number;
  readonly toColumnOffsetPx?: number;
  readonly toRowOffsetPx?: number;
  readonly widthPx?: number;
  readonly heightPx?: number;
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
  /** Ctrl+V TSV 붙여넣기 및 드래그 채우기 — App이 `xlsx.range.set`로 범위에 쓴다. */
  readonly onPasteMatrix?: (matrix: string[][], origin?: Selection) => void;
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
  /** 시트에 포함된 OOXML 차트(xl/charts/chart*.xml) 앵커 목록. */
  readonly chartAnchors?: readonly XlsxChartAnchor[];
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

/* ── 스마트 숫자 포매팅 · 수식 결과 정렬 · 자동 맞춤 · 드래그 채우기 ─────────────── */

interface PresentedCell {
  readonly text: string;
  readonly isNumeric: boolean;
}

function isDateNumFmt(numFmt: string | undefined): boolean {
  if (numFmt === undefined) return false;
  return /(?:^|[^\\])(?:yy|yyyy|mm|dd|hh|ss|am\/pm)/i.test(numFmt);
}

function serialToIsoDate(serial: number): string {
  const epoch = Date.UTC(1899, 11, 30);
  const millis = epoch + Math.round(serial * 86_400_000);
  return new Date(millis).toISOString().slice(0, 10);
}

function formatSmartNumber(value: number, numFmt: string | undefined): PresentedCell {
  if (!Number.isFinite(value)) return { text: String(value), isNumeric: false };
  const primary = numFmt?.split(';')[0]?.trim();
  if (primary !== undefined && primary !== '' && primary.toLowerCase() !== 'general') {
    if (primary.includes('%')) {
      const digits = /0\.(0+)%/.exec(primary)?.[1]?.length ?? 0;
      return { text: `${(value * 100).toFixed(digits)}%`, isNumeric: true };
    }
    if (isDateNumFmt(primary) && value > 0) {
      return { text: serialToIsoDate(value), isNumeric: false };
    }
    const currencyMatch = /\[\$([^-\]]+)(?:-[^\]]+)?\]/.exec(primary) ?? /([₩$€¥£])/.exec(primary);
    const rawSymbol = currencyMatch?.[1];
    const currencySymbol = rawSymbol === 'KRW' ? '₩' : rawSymbol;
    const dotMatch = /\.(0+|#+)/.exec(primary);
    const digits = dotMatch?.[1]?.length ?? 0;
    const grouped = primary.includes('#,##') || primary.includes('0,0');
    if (currencySymbol !== undefined) {
      const formatted = new Intl.NumberFormat('ko-KR', {
        minimumFractionDigits: digits,
        maximumFractionDigits: digits,
      }).format(Math.abs(value));
      return { text: `${value < 0 ? '-' : ''}${currencySymbol}${formatted}`, isNumeric: true };
    }
    if (grouped) {
      return {
        text: new Intl.NumberFormat('ko-KR', {
          minimumFractionDigits: digits,
          maximumFractionDigits: digits,
        }).format(value),
        isNumeric: true,
      };
    }
    if (/0\.(0+)/.test(primary)) {
      return { text: value.toFixed(digits), isNumeric: true };
    }
    if (primary === '0') {
      return { text: String(Math.round(value)), isNumeric: true };
    }
  }
  if (Number.isInteger(value)) {
    return {
      text: new Intl.NumberFormat('ko-KR', { maximumFractionDigits: 0 }).format(value),
      isNumeric: true,
    };
  }
  const maxFrac = Math.abs(value) > 0 && Math.abs(value) < 1 ? 4 : 2;
  return {
    text: new Intl.NumberFormat('ko-KR', { maximumFractionDigits: maxFrac }).format(value),
    isNumeric: true,
  };
}

function formatSmartScalar(
  value: string | number | boolean | null | undefined,
  numFmt: string | undefined,
): PresentedCell {
  if (value === null || value === undefined) return { text: '', isNumeric: false };
  if (typeof value === 'number') return formatSmartNumber(value, numFmt);
  if (typeof value === 'boolean') return { text: value ? 'TRUE' : 'FALSE', isNumeric: false };
  return { text: value, isNumeric: false };
}

function createSmartCellPresenter(sheet: Sheet | undefined): (cell: Cell | undefined) => PresentedCell {
  const context = sheet === undefined ? undefined : createSheetContext(sheet);
  const cache = new Map<string, PresentedCell>();
  return (cell: Cell | undefined): PresentedCell => {
    if (cell === undefined) return { text: '', isNumeric: false };
    const value = cell.value;
    if (!isFormula(value)) return formatSmartScalar(value, cell.style?.numFmt);
    const key = `${value.formula}|${String(value.result)}|${cell.style?.numFmt ?? ''}`;
    const cached = cache.get(key);
    if (cached !== undefined) return cached;
    let presented: PresentedCell = { text: '', isNumeric: false };
    if (context !== undefined) {
      const evaluated = evaluateFormula(value.formula, context);
      if (evaluated.ok) presented = formatSmartScalar(evaluated.value, cell.style?.numFmt);
    }
    if (presented.text === '') {
      presented = formatSmartScalar(value.result ?? null, cell.style?.numFmt);
    }
    cache.set(key, presented);
    return presented;
  };
}

function rawCellEditorValue(cell: Cell | undefined): string {
  if (cell === undefined) return '';
  const value = cell.value;
  if (value === null) return '';
  if (isFormula(value)) return `=${value.formula}`;
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  return String(value);
}

function columnLettersToIndex(letters: string): number {
  let index = 0;
  for (let i = 0; i < letters.length; i += 1) {
    index = index * 26 + (letters.charCodeAt(i) - 64);
  }
  return index - 1;
}

/** 상대 A1 셀 참조를 (rowDelta, colDelta)만큼 이동시킨다($ 절대 참조·문자열 리터럴 보존). */
function shiftRelativeFormula(formula: string, rowDelta: number, colDelta: number): string {
  if (rowDelta === 0 && colDelta === 0) return formula;
  let result = '';
  let inString = false;
  let buffer = '';
  const flush = (): void => {
    if (buffer === '') return;
    result += buffer.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)(?!\s*\()/g, (match, colAbs: string, colStr: string, rowAbs: string, rowStr: string) => {
      const colIdx = columnLettersToIndex(colStr);
      const rowIdx = Number.parseInt(rowStr, 10) - 1;
      if (!Number.isFinite(colIdx) || !Number.isFinite(rowIdx) || rowIdx < 0) return match;
      const nextCol = colAbs === '$' ? colIdx : Math.max(0, colIdx + colDelta);
      const nextRow = rowAbs === '$' ? rowIdx : Math.max(0, rowIdx + rowDelta);
      return `${colAbs}${columnLabel(nextCol)}${rowAbs}${nextRow + 1}`;
    });
    buffer = '';
  };
  for (let i = 0; i < formula.length; i += 1) {
    const ch = formula[i]!;
    if (ch === '"') {
      if (!inString) {
        flush();
        inString = true;
        result += ch;
      } else if (formula[i + 1] === '"') {
        result += '""';
        i += 1;
      } else {
        inString = false;
        result += ch;
      }
      continue;
    }
    if (inString) result += ch;
    else buffer += ch;
  }
  flush();
  return result;
}

function computeFillTarget(source: CellRange, hoverRow: number, hoverCol: number): CellRange {
  const down = hoverRow - source.to.row;
  const up = source.from.row - hoverRow;
  const right = hoverCol - source.to.column;
  const left = source.from.column - hoverCol;
  const vDist = Math.max(down, up, 0);
  const hDist = Math.max(right, left, 0);
  if (vDist === 0 && hDist === 0) return source;
  if (vDist >= hDist) {
    return down >= up
      ? { from: source.from, to: { row: hoverRow, column: source.to.column } }
      : { from: { row: hoverRow, column: source.from.column }, to: source.to };
  }
  return right >= left
    ? { from: source.from, to: { row: source.to.row, column: hoverCol } }
    : { from: { row: source.from.row, column: hoverCol }, to: source.to };
}

function detectLinearStep(values: readonly number[]): number | null {
  if (values.length < 2) return null;
  const step = values[1]! - values[0]!;
  for (let i = 2; i < values.length; i += 1) {
    if (Math.abs((values[i]! - values[i - 1]!) - step) > 1e-9) return null;
  }
  return step;
}

function buildFillMatrix(sheet: Sheet | undefined, source: CellRange, target: CellRange): string[][] {
  const srcHeight = source.to.row - source.from.row + 1;
  const srcWidth = source.to.column - source.from.column + 1;
  const verticalFill = target.from.column === source.from.column && target.to.column === source.to.column;
  const horizontalFill = target.from.row === source.from.row && target.to.row === source.to.row;

  const colSeries = new Map<number, { base: number; step: number }>();
  if (verticalFill && srcHeight >= 2) {
    for (let c = source.from.column; c <= source.to.column; c += 1) {
      const nums: number[] = [];
      let allNums = true;
      for (let r = source.from.row; r <= source.to.row; r += 1) {
        const val = sheet?.rows[r]?.[c]?.value;
        if (typeof val === 'number' && Number.isFinite(val)) nums.push(val);
        else {
          allNums = false;
          break;
        }
      }
      const step = allNums ? detectLinearStep(nums) : null;
      if (step !== null) colSeries.set(c, { base: nums[0]!, step });
    }
  }

  const rowSeries = new Map<number, { base: number; step: number }>();
  if (horizontalFill && srcWidth >= 2) {
    for (let r = source.from.row; r <= source.to.row; r += 1) {
      const nums: number[] = [];
      let allNums = true;
      for (let c = source.from.column; c <= source.to.column; c += 1) {
        const val = sheet?.rows[r]?.[c]?.value;
        if (typeof val === 'number' && Number.isFinite(val)) nums.push(val);
        else {
          allNums = false;
          break;
        }
      }
      const step = allNums ? detectLinearStep(nums) : null;
      if (step !== null) rowSeries.set(r, { base: nums[0]!, step });
    }
  }

  const matrix: string[][] = [];
  for (let r = target.from.row; r <= target.to.row; r += 1) {
    const line: string[] = [];
    for (let c = target.from.column; c <= target.to.column; c += 1) {
      const colLinear = colSeries.get(c);
      if (colLinear !== undefined) {
        const val = colLinear.base + (r - source.from.row) * colLinear.step;
        line.push(String(Number(val.toPrecision(12))));
        continue;
      }
      const rowLinear = rowSeries.get(r);
      if (rowLinear !== undefined) {
        const val = rowLinear.base + (c - source.from.column) * rowLinear.step;
        line.push(String(Number(val.toPrecision(12))));
        continue;
      }
      const rowOffset = (((r - source.from.row) % srcHeight) + srcHeight) % srcHeight;
      const colOffset = (((c - source.from.column) % srcWidth) + srcWidth) % srcWidth;
      const srcRow = source.from.row + rowOffset;
      const srcCol = source.from.column + colOffset;
      const srcCell = sheet?.rows[srcRow]?.[srcCol];
      if (srcCell === undefined || srcCell.value === null) {
        line.push('');
      } else if (isFormula(srcCell.value)) {
        line.push(`=${shiftRelativeFormula(srcCell.value.formula, r - srcRow, c - srcCol)}`);
      } else if (typeof srcCell.value === 'boolean') {
        line.push(srcCell.value ? 'TRUE' : 'FALSE');
      } else {
        line.push(String(srcCell.value));
      }
    }
    matrix.push(line);
  }
  return matrix;
}

const CHART_PALETTE = ['#2563EB', '#10B981', '#F59E0B', '#EF4444', '#8B5CF6', '#06B6D4'] as const;

function compactAxisNumber(value: number): string {
  const abs = Math.abs(value);
  if (abs >= 1_000_000_000) return `${(value / 1_000_000_000).toFixed(1)}B`;
  if (abs >= 1_000_000) return `${(value / 1_000_000).toFixed(1)}M`;
  if (abs >= 10_000) return `${(value / 1_000).toFixed(0)}K`;
  return new Intl.NumberFormat('ko-KR', { maximumFractionDigits: 1 }).format(value);
}

function XlsxChartSvg({
  chart,
  width,
  height,
}: {
  readonly chart: ParsedXlsxChart;
  readonly width: number;
  readonly height: number;
}): React.JSX.Element {
  const w = Math.max(220, Math.round(width));
  const h = Math.max(150, Math.round(height));
  const titleHeight = chart.title !== '' ? 24 : 8;
  const hasLegend = chart.series.length > 1 || chart.kind === 'pie' || chart.kind === 'doughnut';
  const legendHeight = hasLegend ? 22 : 6;
  const padLeft = chart.kind === 'bar' ? 68 : 48;
  const padRight = 16;
  const padTop = titleHeight + 8;
  const padBottom = legendHeight + 24;
  const plotW = Math.max(60, w - padLeft - padRight);
  const plotH = Math.max(50, h - padTop - padBottom);

  const primarySeries = chart.series[0];
  const categories =
    primarySeries !== undefined && primarySeries.categories.length > 0
      ? primarySeries.categories
      : Array.from(
          { length: Math.max(...chart.series.map((s) => s.values.length), 1) },
          (_, i) => String(i + 1),
        );
  const allValues = chart.series.flatMap((s) => s.values);
  const maxVal = Math.max(...allValues, 1);
  const minVal = Math.min(...allValues, 0);
  const rangeVal = Math.max(maxVal - minVal, 1e-6);

  return (
    <svg
      width="100%"
      height="100%"
      viewBox={`0 0 ${w} ${h}`}
      role="img"
      aria-label={chart.title !== '' ? `${chart.title} 차트` : '시트 차트'}
      style={{ display: 'block', fontFamily: 'system-ui, -apple-system, sans-serif' }}
    >
      <rect x={0} y={0} width={w} height={h} rx={6} fill="var(--panel, #ffffff)" />
      {chart.title !== '' ? (
        <text
          x={w / 2}
          y={17}
          textAnchor="middle"
          fontSize={12}
          fontWeight={650}
          fill="var(--text, #1f2937)"
        >
          {chart.title.length > 40 ? `${chart.title.slice(0, 39)}…` : chart.title}
        </text>
      ) : null}

      {chart.kind === 'pie' || chart.kind === 'doughnut' ? (
        (() => {
          const vals = primarySeries?.values ?? [];
          const total = vals.reduce((acc, v) => acc + Math.max(0, v), 0) || 1;
          const cx = w * 0.36;
          const cy = titleHeight + (h - titleHeight - 10) / 2;
          const r = Math.max(24, Math.min(w * 0.28, (h - titleHeight - 24) / 2));
          let angle = -Math.PI / 2;
          return (
            <g>
              {vals.map((val, idx) => {
                const frac = Math.max(0, val) / total;
                const sweep = frac * Math.PI * 2;
                const startAngle = angle;
                angle += sweep;
                const x1 = cx + r * Math.cos(startAngle);
                const y1 = cy + r * Math.sin(startAngle);
                const x2 = cx + r * Math.cos(angle);
                const y2 = cy + r * Math.sin(angle);
                const largeArc = sweep > Math.PI ? 1 : 0;
                const color = CHART_PALETTE[idx % CHART_PALETTE.length]!;
                const d =
                  frac >= 0.9999
                    ? `M ${cx} ${cy - r} A ${r} ${r} 0 1 1 ${cx - 0.01} ${cy - r} Z`
                    : `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${largeArc} 1 ${x2} ${y2} Z`;
                return (
                  <path key={idx} d={d} fill={color} stroke="var(--panel, #ffffff)" strokeWidth={1.5}>
                    <title>{`${categories[idx] ?? idx + 1}: ${compactAxisNumber(val)} (${(frac * 100).toFixed(1)}%)`}</title>
                  </path>
                );
              })}
              {chart.kind === 'doughnut' ? <circle cx={cx} cy={cy} r={r * 0.52} fill="var(--panel, #ffffff)" /> : null}
              {vals.slice(0, 6).map((val, idx) => {
                const frac = (Math.max(0, val) / total) * 100;
                const ly = titleHeight + 18 + idx * 17;
                const lx = w * 0.68;
                const label = categories[idx] ?? `항목 ${idx + 1}`;
                return (
                  <g key={idx}>
                    <rect x={lx} y={ly - 8} width={9} height={9} rx={2} fill={CHART_PALETTE[idx % CHART_PALETTE.length]} />
                    <text x={lx + 13} y={ly} fontSize={10} fill="var(--text, #374151)">
                      {`${label.slice(0, 9)} ${frac.toFixed(0)}%`}
                    </text>
                  </g>
                );
              })}
            </g>
          );
        })()
      ) : chart.kind === 'bar' ? (
        <g>
          {[0, 0.25, 0.5, 0.75, 1].map((t) => {
            const x = padLeft + t * plotW;
            const tickVal = minVal + t * rangeVal;
            return (
              <g key={t}>
                <line x1={x} y1={padTop} x2={x} y2={padTop + plotH} stroke="var(--border, #e5e7eb)" strokeDasharray="2 2" />
                <text x={x} y={padTop + plotH + 13} textAnchor="middle" fontSize={9.5} fill="var(--muted, #6b7280)">
                  {compactAxisNumber(tickVal)}
                </text>
              </g>
            );
          })}
          {categories.map((cat, cIdx) => {
            const groupH = plotH / Math.max(categories.length, 1);
            const barH = Math.max(4, (groupH * 0.72) / Math.max(chart.series.length, 1));
            const groupTop = padTop + cIdx * groupH + groupH * 0.14;
            return (
              <g key={cIdx}>
                <text
                  x={padLeft - 6}
                  y={groupTop + (barH * chart.series.length) / 2 + 3}
                  textAnchor="end"
                  fontSize={9.5}
                  fill="var(--muted, #6b7280)"
                >
                  {cat.length > 9 ? `${cat.slice(0, 8)}…` : cat}
                </text>
                {chart.series.map((ser, sIdx) => {
                  const val = ser.values[cIdx] ?? 0;
                  const barW = Math.max(1, ((val - minVal) / rangeVal) * plotW);
                  return (
                    <rect
                      key={sIdx}
                      x={padLeft}
                      y={groupTop + sIdx * barH}
                      width={barW}
                      height={Math.max(2, barH - 1.5)}
                      rx={2}
                      fill={CHART_PALETTE[sIdx % CHART_PALETTE.length]}
                    >
                      <title>{`${ser.name} · ${cat}: ${compactAxisNumber(val)}`}</title>
                    </rect>
                  );
                })}
              </g>
            );
          })}
        </g>
      ) : (
        <g>
          {[0, 0.25, 0.5, 0.75, 1].map((t) => {
            const y = padTop + plotH - t * plotH;
            const tickVal = minVal + t * rangeVal;
            return (
              <g key={t}>
                <line x1={padLeft} y1={y} x2={padLeft + plotW} y2={y} stroke="var(--border, #e5e7eb)" strokeDasharray="2 2" />
                <text x={padLeft - 6} y={y + 3} textAnchor="end" fontSize={9.5} fill="var(--muted, #6b7280)">
                  {compactAxisNumber(tickVal)}
                </text>
              </g>
            );
          })}
          {categories.map((cat, cIdx) => {
            const groupW = plotW / Math.max(categories.length, 1);
            const cx = padLeft + cIdx * groupW + groupW / 2;
            const step = Math.max(1, Math.ceil(categories.length / 8));
            return cIdx % step === 0 ? (
              <text key={cIdx} x={cx} y={padTop + plotH + 13} textAnchor="middle" fontSize={9.5} fill="var(--muted, #6b7280)">
                {cat.length > 8 ? `${cat.slice(0, 7)}…` : cat}
              </text>
            ) : null;
          })}
          {chart.kind === 'col'
            ? categories.map((cat, cIdx) => {
                const groupW = plotW / Math.max(categories.length, 1);
                const barW = Math.max(4, (groupW * 0.72) / Math.max(chart.series.length, 1));
                const groupLeft = padLeft + cIdx * groupW + groupW * 0.14;
                return (
                  <g key={cIdx}>
                    {chart.series.map((ser, sIdx) => {
                      const val = ser.values[cIdx] ?? 0;
                      const barH = Math.max(1, ((val - minVal) / rangeVal) * plotH);
                      const y = padTop + plotH - barH;
                      return (
                        <rect
                          key={sIdx}
                          x={groupLeft + sIdx * barW}
                          y={y}
                          width={Math.max(2, barW - 1.5)}
                          height={barH}
                          rx={2}
                          fill={CHART_PALETTE[sIdx % CHART_PALETTE.length]}
                        >
                          <title>{`${ser.name} · ${cat}: ${compactAxisNumber(val)}`}</title>
                        </rect>
                      );
                    })}
                  </g>
                );
              })
            : chart.series.map((ser, sIdx) => {
                const groupW = plotW / Math.max(categories.length, 1);
                const color = CHART_PALETTE[sIdx % CHART_PALETTE.length]!;
                const pts = categories.map((cat, cIdx) => {
                  const val = ser.values[cIdx] ?? 0;
                  const x = padLeft + cIdx * groupW + groupW / 2;
                  const y = padTop + plotH - ((val - minVal) / rangeVal) * plotH;
                  return { x, y, val, cat };
                });
                const polyline = pts.map((p) => `${p.x},${p.y}`).join(' ');
                const areaPath =
                  chart.kind === 'area' && pts.length > 0
                    ? `M ${pts[0]!.x} ${padTop + plotH} ${pts.map((p) => `L ${p.x} ${p.y}`).join(' ')} L ${pts[pts.length - 1]!.x} ${padTop + plotH} Z`
                    : null;
                return (
                  <g key={sIdx}>
                    {areaPath !== null ? <path d={areaPath} fill={color} fillOpacity={0.16} /> : null}
                    <polyline fill="none" stroke={color} strokeWidth={2} strokeLinejoin="round" points={polyline} />
                    {pts.map((p, i) => (
                      <circle key={i} cx={p.x} cy={p.y} r={3} fill={color} stroke="var(--panel, #ffffff)" strokeWidth={1}>
                        <title>{`${ser.name} · ${p.cat}: ${compactAxisNumber(p.val)}`}</title>
                      </circle>
                    ))}
                  </g>
                );
              })}
        </g>
      )}

      {chart.kind !== 'pie' && chart.kind !== 'doughnut' && chart.series.length > 1 ? (
        <g>
          {chart.series.slice(0, 5).map((ser, sIdx) => {
            const x = padLeft + sIdx * Math.min(92, plotW / Math.min(chart.series.length, 5));
            const y = h - 7;
            return (
              <g key={sIdx}>
                <rect x={x} y={y - 8} width={8} height={8} rx={2} fill={CHART_PALETTE[sIdx % CHART_PALETTE.length]} />
                <text x={x + 11} y={y} fontSize={9.5} fill="var(--muted, #6b7280)">
                  {ser.name.length > 10 ? `${ser.name.slice(0, 9)}…` : ser.name}
                </text>
              </g>
            );
          })}
        </g>
      ) : null}
    </svg>
  );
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
  chartAnchors,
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
  /** 사용자 드래그·더블클릭 자동 맞춤으로 조정한 열 너비(px, 100% 기준). */
  const [colWidths, setColWidths] = useState<Readonly<Record<number, number>>>({});
  /** 드래그 채우기 핸들 진행 상태. */
  const [fillDrag, setFillDrag] = useState<{ readonly source: CellRange; readonly target: CellRange } | null>(null);
  const fillDragRef = useRef<{ readonly source: CellRange; readonly target: CellRange } | null>(null);
  fillDragRef.current = fillDrag;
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
  /** 시트가 바뀌면 확장 격자·메뉴·편집 상태·열 너비 오버라이드를 초기화한다. */
  useEffect(() => {
    setExtraRows(0);
    setExtraColumns(0);
    setInline(false);
    setContextMenu(null);
    setColWidths({});
    setFillDrag(null);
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
  const presentCell = useMemo(() => createSmartCellPresenter(sheet), [sheet]);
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

  // 파일의 열 너비 + 사용자 드래그/자동 맞춤 너비를 화면에 반영한다(문자 폭 ≈ 7px).
  const baseColumnWidth = useCallback(
    (index: number): number => {
      const override = colWidths[index];
      if (override !== undefined) return override;
      const defined = sheet?.columns?.[index]?.width;
      const characters = defined ?? 12;
      return characters * 7 + 5;
    },
    [colWidths, sheet],
  );

  const columnWidth = useCallback(
    (index: number): number => Math.round(baseColumnWidth(index) * (zoom / 100)),
    [baseColumnWidth, zoom],
  );

  const startColumnResize = useCallback(
    (column: number, event: React.MouseEvent<HTMLSpanElement>) => {
      event.preventDefault();
      event.stopPropagation();
      const startX = event.clientX;
      const startBase = baseColumnWidth(column);
      const scale = Math.max(0.25, zoom / 100);
      const onMove = (moveEvent: MouseEvent): void => {
        const delta = (moveEvent.clientX - startX) / scale;
        const next = Math.max(36, Math.min(600, Math.round(startBase + delta)));
        setColWidths((current) => (current[column] === next ? current : { ...current, [column]: next }));
      };
      const onUp = (): void => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
      };
      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    },
    [baseColumnWidth, zoom],
  );

  const autoFitColumn = useCallback(
    (column: number) => {
      const canvas = typeof document !== 'undefined' ? document.createElement('canvas') : null;
      const ctx = canvas?.getContext('2d') ?? null;
      if (ctx !== null) ctx.font = '12.5px system-ui, -apple-system, sans-serif';
      const measureText = (text: string): number => {
        if (ctx !== null) return ctx.measureText(text).width;
        let width = 0;
        for (const ch of text) width += ch.charCodeAt(0) > 127 ? 13 : 7.5;
        return width;
      };
      let maxPx = measureText(columnLabel(column)) + 26;
      const scanLimit = Math.min(sheet?.rows.length ?? 0, 500);
      for (let r = 0; r < scanLimit; r += 1) {
        const cell = sheet?.rows[r]?.[column];
        if (cell === undefined) continue;
        const text = presentCell(cell).text;
        if (text === '') continue;
        const badgeExtra = isFormula(cell.value) ? 24 : 0;
        maxPx = Math.max(maxPx, measureText(text) + 24 + badgeExtra);
      }
      const next = Math.max(48, Math.min(480, Math.ceil(maxPx)));
      setColWidths((current) => ({ ...current, [column]: next }));
    },
    [presentCell, sheet],
  );

  // 마우스 드래그로 범위를 잡는다(앵커 → 포커스) + 드래그 채우기 완료 처리.
  const draggingRef = useRef(false);
  useEffect(() => {
    const stop = (): void => {
      draggingRef.current = false;
      const activeFill = fillDragRef.current;
      if (activeFill !== null) {
        setFillDrag(null);
        const { source, target } = activeFill;
        const changed =
          target.from.row !== source.from.row ||
          target.from.column !== source.from.column ||
          target.to.row !== source.to.row ||
          target.to.column !== source.to.column;
        if (changed) {
          const matrix = buildFillMatrix(sheet, source, target);
          onPasteMatrix?.(matrix, target.from);
          onSelectCell(target.from, false);
          if (target.to.row !== target.from.row || target.to.column !== target.from.column) {
            onSelectCell(target.to, true);
          }
        }
      }
    };
    window.addEventListener('mouseup', stop);
    return () => window.removeEventListener('mouseup', stop);
  }, [onPasteMatrix, onSelectCell, sheet]);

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
      onPasteMatrix?.(matrix, selection);
      const rows = matrix.length;
      const cols = matrix.reduce((max, row) => Math.max(max, row.length), 0);
      if (rows > 1 || cols > 1) {
        onSelectCell(selection, false);
        onSelectCell({ row: selection.row + rows - 1, column: selection.column + cols - 1 }, true);
      }
    },
    [onPasteMatrix, onSelectCell, selection],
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
          // 네이티브 paste 이벤트가 clipboardData를 동기적으로 전달하도록 기본 동작을 유지한다.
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

  const inFillPreview = useCallback(
    (row: number, column: number): boolean => {
      if (fillDrag === null) return false;
      const { target } = fillDrag;
      return row >= target.from.row && row <= target.to.row && column >= target.from.column && column <= target.to.column;
    },
    [fillDrag],
  );

  const computeAnchorRect = useCallback(
    (anchor: {
      readonly fromColumn?: number;
      readonly fromRow?: number;
      readonly fromColumnOffsetPx?: number;
      readonly fromRowOffsetPx?: number;
      readonly toColumn?: number;
      readonly toRow?: number;
      readonly toColumnOffsetPx?: number;
      readonly toRowOffsetPx?: number;
      readonly widthPx?: number;
      readonly heightPx?: number;
      readonly absoluteX?: number;
      readonly absoluteY?: number;
    }): { readonly left: number; readonly top: number; readonly width: number; readonly height: number } | null => {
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
      let width = 0;
      let height = 0;
      if (anchor.widthPx !== undefined && anchor.heightPx !== undefined) {
        width = anchor.widthPx * zoomScale;
        height = anchor.heightPx * zoomScale;
      } else if (anchor.toColumn !== undefined && anchor.toRow !== undefined) {
        const right = mapColumnOffsetPx(anchor.toColumn) + (anchor.toColumnOffsetPx ?? 0) * zoomScale;
        const bottom = headerHeight + anchor.toRow * rowHeight + (anchor.toRowOffsetPx ?? 0) * zoomScale;
        width = right - left;
        height = bottom - top;
      }
      if (width <= 0 || height <= 0) return null;
      return { left, top, width, height };
    },
    [columnCount, columnOffsets, headerHeight, rowHeaderWidth, rowHeight, zoom],
  );

  const positionedCharts = useMemo(() => {
    const anchored: Array<{ readonly anchor: XlsxChartAnchor; readonly rect: { left: number; top: number; width: number; height: number } }> = [];
    const unanchored: XlsxChartAnchor[] = [];
    for (const anchor of chartAnchors ?? []) {
      const rect = computeAnchorRect(anchor);
      if (rect !== null) anchored.push({ anchor, rect });
      else unanchored.push(anchor);
    }
    return { anchored, unanchored };
  }, [chartAnchors, computeAnchorRect]);

  const positionedImages = useMemo(() => {
    const anchored: Array<{ readonly anchor: XlsxImageAnchor; readonly rect: { left: number; top: number; width: number; height: number } }> = [];
    const unanchored: XlsxImageAnchor[] = [];
    for (const anchor of imageAnchors ?? []) {
      const rect = computeAnchorRect(anchor);
      if (rect !== null) anchored.push({ anchor, rect });
      else unanchored.push(anchor);
    }
    return { anchored, unanchored };
  }, [computeAnchorRect, imageAnchors]);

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
        {(chartAnchors?.length ?? 0) > 0 || (imageAnchors?.length ?? 0) > 0 ? (
          <span
            className="sheet__image-note"
            data-testid="xlsx-embedded-count"
            style={{ borderStyle: 'solid', marginLeft: unsupportedImages > 0 ? '6px' : 'auto' }}
            title="시트에 포함된 차트·그림이 미리보기에 표시됩니다."
          >
            <Icon name="image" size={13} />
            {[
              (chartAnchors?.length ?? 0) > 0 ? `차트 ${chartAnchors!.length}` : null,
              (imageAnchors?.length ?? 0) > 0 ? `그림 ${imageAnchors!.length}` : null,
            ]
              .filter((part): part is string => part !== null)
              .join(' · ')}
          </span>
        ) : null}
        {unsupportedImages > 0 ? (
          <span
            className="sheet__image-note"
            data-testid="xlsx-image-unsupported"
            style={(chartAnchors?.length ?? 0) > 0 || (imageAnchors?.length ?? 0) > 0 ? { marginLeft: '6px' } : undefined}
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
        onCopy={(event) => {
          if (event.target instanceof HTMLInputElement || event.target instanceof HTMLTextAreaElement) return;
          const text = rangeToTsv(sheet, range);
          event.clipboardData.setData('text/plain', text);
          event.preventDefault();
        }}
        onCut={(event) => {
          if (event.target instanceof HTMLInputElement || event.target instanceof HTMLTextAreaElement) return;
          const text = rangeToTsv(sheet, range);
          event.clipboardData.setData('text/plain', text);
          event.preventDefault();
          onClearRange?.();
        }}
        onPaste={(event) => {
          if (event.target instanceof HTMLInputElement || event.target instanceof HTMLTextAreaElement) return;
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
                      <th key={column} scope="col" data-selected-column={whole ? 'true' : undefined} style={{ position: 'relative' }}>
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
                        <span
                          role="separator"
                          aria-orientation="vertical"
                          aria-label={`${columnLabel(column)} 열 너비 조절`}
                          data-testid={`col-resize-${column}`}
                          title="끌어서 열 너비 조절 · 더블클릭으로 자동 맞춤"
                          style={{
                            position: 'absolute',
                            top: 0,
                            right: -3,
                            width: 6,
                            height: '100%',
                            cursor: 'col-resize',
                            zIndex: 3,
                          }}
                          onMouseDown={(event) => startColumnResize(column, event)}
                          onDoubleClick={(event) => {
                            event.stopPropagation();
                            autoFitColumn(column);
                          }}
                          onClick={(event) => event.stopPropagation()}
                        />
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
                        const presented = presentCell(cell);
                        const value = presented.text;
                        const hasFormula = cell !== undefined && isFormula(cell.value);
                        const align = cell?.style?.align ?? (presented.isNumeric ? 'right' : 'left');
                        const isFillAnchor =
                          !inline && rowIndex === range.to.row && column === range.to.column;
                        const inFill = inFillPreview(rowIndex, column);
                        const baseTdStyle = cell === undefined ? undefined : cellStyle(cell);
                        const tdStyle: React.CSSProperties | undefined =
                          isFillAnchor || inFill
                            ? {
                                ...baseTdStyle,
                                ...(isFillAnchor ? { position: 'relative' } : {}),
                                ...(inFill
                                  ? {
                                      outline: '1.5px dashed var(--accent, #2563EB)',
                                      outlineOffset: '-1px',
                                    }
                                  : {}),
                              }
                            : baseTdStyle;
                        const cellBtnStyle: React.CSSProperties =
                          align === 'right'
                            ? {
                                justifyContent: hasFormula ? 'space-between' : 'flex-end',
                                textAlign: 'right',
                                fontVariantNumeric: 'tabular-nums',
                              }
                            : align === 'center'
                              ? {
                                  justifyContent: hasFormula ? 'space-between' : 'center',
                                  textAlign: 'center',
                                }
                              : {
                                  justifyContent: 'flex-start',
                                  textAlign: 'left',
                                };
                        return (
                          <td
                            key={column}
                            data-selected={isSelected}
                            colSpan={span?.colSpan}
                            rowSpan={span?.rowSpan}
                            style={tdStyle}
                            data-in-range={inRange(rowIndex, column)}
                            data-fill-preview={inFill ? 'true' : undefined}
                            data-editing={inline && isSelected ? 'true' : undefined}
                            onMouseDown={(event) => {
                              if ((event.target as HTMLElement).closest('.grid__editor, [data-testid="grid-fill-handle"]') !== null) return;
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
                              if (fillDragRef.current !== null) {
                                const source = fillDragRef.current.source;
                                setFillDrag({ source, target: computeFillTarget(source, rowIndex, column) });
                                return;
                              }
                              if (draggingRef.current) onSelectCell({ row: rowIndex, column }, true);
                            }}
                            onClick={(event) => {
                              if ((event.target as HTMLElement).closest('.grid__editor, [data-testid="grid-fill-handle"]') !== null) return;
                              // 키보드(Enter/Space)로 버튼을 누른 경우만 여기로 온다 — 포인터 선택은 mousedown에서 끝난다.
                              if (event.detail === 0) {
                                setInline(false);
                                onSelectCell({ row: rowIndex, column }, event.shiftKey);
                                focusGrid();
                              }
                            }}
                            onDoubleClick={(event) => {
                              if ((event.target as HTMLElement).closest('.grid__editor, [data-testid="grid-fill-handle"]') !== null) return;
                              event.preventDefault();
                              onSelectCell({ row: rowIndex, column });
                              onEditingChange(rawCellEditorValue(cell));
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
                              <>
                                <button
                                  type="button"
                                  className={`grid__cell${align === 'right' ? ' grid__cell--num' : ''}${align === 'center' ? ' grid__cell--center' : ''}${isSelected ? ' grid__cell--selected' : ''}${inRange(rowIndex, column) ? ' grid__cell--range' : ''}`}
                                  style={cellBtnStyle}
                                  tabIndex={isSelected ? 0 : -1}
                                >
                                  {hasFormula ? (
                                    <span className="grid__formula" title={`=${cell.value.formula}`} style={{ flex: 'none' }}>
                                      fx
                                    </span>
                                  ) : null}
                                  <span
                                    style={{
                                      textDecoration: cell?.style?.underline === true ? 'underline' : undefined,
                                      overflow: 'hidden',
                                      textOverflow: 'ellipsis',
                                      whiteSpace: 'nowrap',
                                      flex: align === 'center' && hasFormula ? 1 : undefined,
                                    }}
                                  >
                                    {value}
                                  </span>
                                </button>
                                {isFillAnchor ? (
                                  <span
                                    role="presentation"
                                    data-testid="grid-fill-handle"
                                    title="끌어서 자동 채우기"
                                    style={{
                                      position: 'absolute',
                                      right: -4,
                                      bottom: -4,
                                      width: 8,
                                      height: 8,
                                      background: 'var(--accent, #2563EB)',
                                      border: '1.5px solid var(--panel, #ffffff)',
                                      borderRadius: 1.5,
                                      cursor: 'crosshair',
                                      zIndex: 4,
                                      boxSizing: 'border-box',
                                    }}
                                    onMouseDown={(event) => {
                                      event.preventDefault();
                                      event.stopPropagation();
                                      setFillDrag({ source: range, target: range });
                                    }}
                                  />
                                ) : null}
                              </>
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
            {positionedImages.anchored.length > 0 || positionedCharts.anchored.length > 0 ? (
              <div className="grid__image-layer" data-testid="xlsx-image-layer" aria-label="시트 그림 및 차트">
                {positionedImages.anchored.map(({ anchor, rect }) => (
                  <div
                    key={anchor.id}
                    className="grid__image-anchor"
                    data-testid="xlsx-image-anchor"
                    data-content-type={anchor.contentType}
                    style={{
                      left: `${rect.left}px`,
                      top: `${rect.top}px`,
                      width: `${Math.max(1, rect.width)}px`,
                      height: `${Math.max(1, rect.height)}px`,
                    }}
                  >
                    <img src={anchor.src} alt={anchor.alt ?? '시트 그림'} draggable={false} />
                  </div>
                ))}
                {positionedCharts.anchored.map(({ anchor, rect }) => (
                  <div
                    key={anchor.id}
                    className="grid__image-anchor"
                    data-testid="xlsx-chart-anchor"
                    style={{
                      left: `${rect.left}px`,
                      top: `${rect.top}px`,
                      width: `${Math.max(220, rect.width)}px`,
                      height: `${Math.max(150, rect.height)}px`,
                      border: '1px solid var(--border, #d1d5db)',
                      borderRadius: 6,
                      background: 'var(--panel, #ffffff)',
                      boxShadow: '0 2px 8px rgba(0, 0, 0, 0.08)',
                      pointerEvents: 'auto',
                    }}
                  >
                    <XlsxChartSvg chart={anchor.chart} width={rect.width} height={rect.height} />
                  </div>
                ))}
              </div>
            ) : null}
            {positionedImages.unanchored.length > 0 || positionedCharts.unanchored.length > 0 ? (
              <div
                data-testid="xlsx-chart-gallery"
                aria-label="포함된 차트 및 그림"
                style={{
                  display: 'flex',
                  flexWrap: 'wrap',
                  gap: 12,
                  padding: 12,
                  borderTop: '1px solid var(--border, #e5e7eb)',
                  background: 'var(--bg-subtle, rgba(0,0,0,0.02))',
                }}
              >
                {positionedCharts.unanchored.map((anchor) => (
                  <div
                    key={anchor.id}
                    data-testid="xlsx-chart-card"
                    style={{
                      width: 360,
                      height: 220,
                      border: '1px solid var(--border, #d1d5db)',
                      borderRadius: 8,
                      overflow: 'hidden',
                      background: 'var(--panel, #ffffff)',
                      boxShadow: '0 1px 4px rgba(0,0,0,0.06)',
                    }}
                  >
                    <XlsxChartSvg chart={anchor.chart} width={360} height={220} />
                  </div>
                ))}
                {positionedImages.unanchored.map((anchor) => (
                  <figure
                    key={anchor.id}
                    data-testid="xlsx-image-card"
                    style={{
                      margin: 0,
                      width: 220,
                      border: '1px solid var(--border, #d1d5db)',
                      borderRadius: 8,
                      overflow: 'hidden',
                      background: 'var(--panel, #ffffff)',
                    }}
                  >
                    <img
                      src={anchor.src}
                      alt={anchor.alt ?? '시트 그림'}
                      draggable={false}
                      style={{ display: 'block', width: '100%', height: 150, objectFit: 'contain' }}
                    />
                    <figcaption style={{ padding: '4px 8px', fontSize: 11, color: 'var(--muted, #6b7280)' }}>
                      {anchor.alt ?? '시트 그림'}
                    </figcaption>
                  </figure>
                ))}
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
