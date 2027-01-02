import { useCallback, useEffect, useRef, useState } from 'react';

import type { SlideItem, SlidePreview } from '../lib/preview';
import {
  MIN_SHAPE_INCH,
  PPTX_HANDLES,
  moveGeometry,
  paragraphsOf,
  pointerAngleDeg,
  resizeGeometry,
  rotationFromDrag,
} from '../lib/pptx-edit';
import type { PptxGeometry, PptxHandle, PptxMergeResult, PptxPasteResult, PptxSplitResult } from '../lib/pptx-edit';
import {
  findPptxRenderShape,
  inferPptxElementKind,
  pptxAlignmentCss,
  pptxElementKey,
  pptxRunVisual,
  pptxShapesByKey,
  runVisualCss,
  runVisualDataAttrs,
} from '../lib/render-inspect';
import type { PptxRenderInspectValue, PptxRenderShape, PptxTextRun } from '../lib/render-inspect';
import { isEditableTarget } from '../lib/shortcuts';
import type { UiMode } from '../lib/ui-mode';
import { useImeGuard } from '../lib/use-ime-guard';
import { PptxPictureContent } from './ImageSlot';
import type { PptxPictureSlot } from './ImageSlot';

interface PptxPreviewProps {
  readonly preview: SlidePreview;
  readonly zoom: number;
  readonly selectedShapeId: string | null;
  readonly onSelectShape: (shapeId: string) => void;
  /** 일반 모드에서는 내부 도형 이름(`Rectangle 3 · shape`)을 화면에 드러내지 않는다(F3). */
  readonly mode?: UiMode;
  /** 엔진 주소(1부터) — `pptx.shape.*` 요청의 slideIndex. */
  readonly slidePosition?: number;
  /** R1.2 H-1 — `pptx.render.inspect` 응답(런 서식·그룹 좌표). 없으면 평문 폴백. */
  readonly render?: PptxRenderInspectValue | null;
  /** 드래그 종료(pointerup) 커밋 — 성공 여부. 실패하면 화면은 엔진 상태로 되돌아간다. */
  readonly onGeometryCommit?: (shapeId: string, geometry: PptxGeometry) => Promise<boolean>;
  readonly onDeleteShape?: (shapeId: string) => void;
  readonly onDuplicateShape?: (shapeId: string) => void;
  readonly onZOrder?: (shapeId: string, order: 'front' | 'back' | 'forward' | 'backward') => void;
  /** 문단 텍스트 커밋(blur) — 엔진 반영 성공 여부. */
  readonly onTextCommit?: (item: SlideItem, paragraphIndex: number, original: string, value: string) => Promise<boolean>;
  /** 표 셀 텍스트 커밋 — `pptx.table.setCellText` 경유. 성공 여부. */
  readonly onTableCellCommit?: (shapeId: string, row: number, col: number, value: string) => Promise<boolean>;
  /** Enter 문단 분할 — 캐럿 위치 기반 `pptx.paragraph.split` 경유(대기 편집이 있으면 한 트랜잭션). */
  readonly onSplit?: (
    item: SlideItem,
    paragraphIndex: number,
    original: string,
    value: string,
    offset: number,
  ) => Promise<PptxSplitResult>;
  /** 문단 선두 Backspace 병합 — `pptx.paragraph.merge` 경유(오른쪽 문단 index를 보낸다). */
  readonly onMerge?: (item: SlideItem, paragraphIndex: number, original: string, value: string) => Promise<PptxMergeResult>;
  /** 여러 줄 붙여넣기 — `pptx.text.edit` + `pptx.paragraph.split`×N을 한 트랜잭션으로 실행한다. */
  readonly onPasteLines?: (
    item: SlideItem,
    paragraphIndex: number,
    original: string,
    value: string,
    start: number,
    end: number,
    pastedText: string,
  ) => Promise<PptxPasteResult>;
  /** 편집 세션 경계 — 다음 편집의 Undo 병합 체인을 끊는다(D-7). */
  readonly onBoundary?: () => void;
  /** R1.3 — 툴바 '텍스트 편집' 요청. nonce가 바뀔 때마다 해당 도형의 첫 문단 편집을 연다. */
  readonly editRequest?: { readonly shapeId: string; readonly nonce: number } | null;
  /** R1.3 Final B — 그림 도형의 실제 미디어 슬롯(shapeId → blob URL/미지원 사유). */
  readonly pictures?: ReadonlyMap<string, PptxPictureSlot>;
}

interface PptxParagraphEditing {
  readonly shapeId: string;
  readonly paragraphIndex: number;
  readonly value: string;
  /** 편집 시작 시점 문단 평문 — 바뀌지 않았으면 blur·분할·병합에서 텍스트 op를 보내지 않는다. */
  readonly original: string;
  /** 분할·병합 뒤 캐럿 위치 — 새 문단은 0, 병합 뒤에는 왼쪽 문단 끝. */
  readonly caret?: number;
}

interface PptxTableCellEditing {
  readonly shapeId: string;
  readonly row: number;
  readonly col: number;
  readonly value: string;
  readonly original: string;
}

const EMU_PER_INCH = 914_400;
const CHART_PALETTE = [
  '#4F81BD',
  '#C0504D',
  '#9BBB59',
  '#8064A2',
  '#4BACC6',
  '#F79646',
  '#2C4D75',
  '#772C2A',
] as const;

interface SlideFillSpec {
  readonly type: string;
  readonly color?: { readonly resolvedHex?: string | null };
  readonly stops?: ReadonlyArray<{ readonly position: number; readonly color?: { readonly resolvedHex?: string | null } }>;
}

interface RenderedChartSeries {
  readonly name: string | null;
  readonly categories: readonly string[];
  readonly values: readonly number[];
}

interface RenderedChart {
  readonly partName: string;
  readonly chartType: 'bar' | 'col' | 'line' | 'pie' | 'area' | 'doughnut' | 'scatter' | 'other';
  readonly chartTypeName: string | null;
  readonly grouping: string | null;
  readonly title: string | null;
  readonly hasLegend: boolean;
  readonly series: readonly RenderedChartSeries[];
}

interface RenderedTableCell {
  readonly row: number;
  readonly col: number;
  readonly gridSpan?: number;
  readonly rowSpan?: number;
  readonly coveredBy?: { readonly row: number; readonly col: number } | null;
  readonly fill?: SlideFillSpec | null;
}

interface RenderedTableMeta {
  readonly firstRow?: boolean;
  readonly bandRow?: boolean;
  readonly cells?: readonly RenderedTableCell[];
}

function slideBackgroundCss(bg: SlideFillSpec | null | undefined): { style: React.CSSProperties; dark: boolean } {
  if (bg === null || bg === undefined) return { style: {}, dark: false };
  if (bg.type === 'solid' && bg.color?.resolvedHex) {
    const hex = bg.color.resolvedHex;
    return { style: { background: hex }, dark: isDarkHex(hex) };
  }
  if (bg.type === 'gradient' && bg.stops && bg.stops.length >= 2) {
    const validStops = bg.stops
      .filter((s) => typeof s.color?.resolvedHex === 'string')
      .map((s) => `${s.color!.resolvedHex} ${Math.max(0, Math.min(100, s.position)).toFixed(1)}%`);
    if (validStops.length >= 2) {
      const firstHex = bg.stops[0]?.color?.resolvedHex ?? null;
      return {
        style: { background: `linear-gradient(180deg, ${validStops.join(', ')})` },
        dark: firstHex !== null ? isDarkHex(firstHex) : false,
      };
    }
  }
  return { style: {}, dark: false };
}

function isDarkHex(hex: string): boolean {
  const clean = hex.replace(/^#/, '');
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return false;
  const r = parseInt(clean.slice(0, 2), 16) / 255;
  const g = parseInt(clean.slice(2, 4), 16) / 255;
  const b = parseInt(clean.slice(4, 6), 16) / 255;
  const lum = 0.2126 * r + 0.7152 * g + 0.0722 * b;
  return lum < 0.35;
}

function isNumericCellText(text: string): boolean {
  const trimmed = text.trim();
  if (trimmed === '') return false;
  return /^[+-]?(?:[$₩€£¥]\s*)?\d[\d,]*(?:\.\d+)?(?:\s*[%억만원건개명])?$/.test(trimmed);
}

function formatAxisTick(value: number): string {
  const abs = Math.abs(value);
  if (abs >= 1_000_000) return `${(value / 1_000_000).toFixed(1).replace(/\.0$/, '')}M`;
  if (abs >= 1_000) return `${(value / 1_000).toFixed(1).replace(/\.0$/, '')}k`;
  return Number.isInteger(value) ? String(value) : value.toFixed(1);
}

function truncateLabel(text: string, maxLen = 10): string {
  return text.length > maxLen ? `${text.slice(0, maxLen - 1)}…` : text;
}

function PptxChartSvg({ chart, shapeId }: { readonly chart: RenderedChart; readonly shapeId: string }): React.JSX.Element {
  const W = 420;
  const H = 260;
  const hasTitle = chart.title !== null && chart.title.trim() !== '';
  const showLegend = chart.hasLegend || chart.series.length > 1;
  const topPad = hasTitle ? 32 : 14;
  const bottomPad = showLegend ? 44 : 28;
  const leftPad = chart.chartType === 'bar' ? 76 : 46;
  const rightPad = 16;
  const plotW = W - leftPad - rightPad;
  const plotH = H - topPad - bottomPad;

  const categories =
    chart.series[0]?.categories && chart.series[0].categories.length > 0
      ? chart.series[0].categories
      : Array.from(
          { length: Math.max(0, ...chart.series.map((s) => s.values.length)) },
          (_, i) => `${i + 1}`,
        );
  const allValues = chart.series.flatMap((s) => s.values);
  const maxVal = Math.max(0, ...allValues);
  const minVal = Math.min(0, ...allValues);
  const range = maxVal - minVal || 1;
  const ticks = 4;

  const renderLegend = (): React.JSX.Element | null => {
    if (!showLegend) return null;
    const legendItems =
      chart.chartType === 'pie' || chart.chartType === 'doughnut'
        ? categories.slice(0, 6).map((cat, idx) => ({
            label: truncateLabel(cat || `항목 ${idx + 1}`, 12),
            color: CHART_PALETTE[idx % CHART_PALETTE.length]!,
          }))
        : chart.series.slice(0, 6).map((s, idx) => ({
            label: truncateLabel(s.name || `시리즈 ${idx + 1}`, 14),
            color: CHART_PALETTE[idx % CHART_PALETTE.length]!,
          }));
    const itemW = Math.min(110, (W - 24) / Math.max(1, legendItems.length));
    const startX = (W - itemW * legendItems.length) / 2;
    return (
      <g className="slide__chart-legend" transform={`translate(0, ${H - 16})`}>
        {legendItems.map((entry, idx) => (
          <g key={idx} transform={`translate(${startX + idx * itemW}, 0)`}>
            <rect x={0} y={-8} width={8} height={8} rx={2} fill={entry.color} />
            <text x={12} y={-1} fontSize={9.5} fill="#475569">
              {entry.label}
            </text>
          </g>
        ))}
      </g>
    );
  };

  const renderPie = (): React.JSX.Element => {
    const first = chart.series[0];
    const values = (first?.values ?? []).map((v) => Math.max(0, v));
    const total = values.reduce((sum, v) => sum + v, 0) || 1;
    const cx = W / 2;
    const cy = topPad + plotH / 2;
    const r = Math.min(plotW, plotH) * 0.44;
    const innerR = chart.chartType === 'doughnut' ? r * 0.52 : 0;
    let angle = -Math.PI / 2;
    return (
      <g>
        {values.map((val, idx) => {
          const slice = (val / total) * Math.PI * 2;
          const startAngle = angle;
          const endAngle = angle + slice;
          angle = endAngle;
          if (slice <= 0.001) return null;
          const color = CHART_PALETTE[idx % CHART_PALETTE.length]!;
          if (slice >= Math.PI * 2 - 0.001) {
            return (
              <g key={idx}>
                <circle cx={cx} cy={cy} r={r} fill={color} />
                {innerR > 0 ? <circle cx={cx} cy={cy} r={innerR} fill="#ffffff" /> : null}
              </g>
            );
          }
          const x1 = cx + r * Math.cos(startAngle);
          const y1 = cy + r * Math.sin(startAngle);
          const x2 = cx + r * Math.cos(endAngle);
          const y2 = cy + r * Math.sin(endAngle);
          const largeArc = slice > Math.PI ? 1 : 0;
          const d =
            innerR > 0
              ? [
                  `M ${x1.toFixed(2)} ${y1.toFixed(2)}`,
                  `A ${r.toFixed(2)} ${r.toFixed(2)} 0 ${largeArc} 1 ${x2.toFixed(2)} ${y2.toFixed(2)}`,
                  `L ${(cx + innerR * Math.cos(endAngle)).toFixed(2)} ${(cy + innerR * Math.sin(endAngle)).toFixed(2)}`,
                  `A ${innerR.toFixed(2)} ${innerR.toFixed(2)} 0 ${largeArc} 0 ${(cx + innerR * Math.cos(startAngle)).toFixed(2)} ${(cy + innerR * Math.sin(startAngle)).toFixed(2)}`,
                  'Z',
                ].join(' ')
              : `M ${cx.toFixed(2)} ${cy.toFixed(2)} L ${x1.toFixed(2)} ${y1.toFixed(2)} A ${r.toFixed(2)} ${r.toFixed(2)} 0 ${largeArc} 1 ${x2.toFixed(2)} ${y2.toFixed(2)} Z`;
          const midAngle = (startAngle + endAngle) / 2;
          const pct = Math.round((val / total) * 100);
          const labelR = innerR > 0 ? (r + innerR) / 2 : r * 0.65;
          return (
            <g key={idx}>
              <path d={d} fill={color} stroke="#ffffff" strokeWidth={1.2} />
              {pct >= 8 ? (
                <text
                  x={cx + labelR * Math.cos(midAngle)}
                  y={cy + labelR * Math.sin(midAngle) + 3}
                  textAnchor="middle"
                  fontSize={9.5}
                  fontWeight={600}
                  fill="#ffffff"
                >
                  {pct}%
                </text>
              ) : null}
            </g>
          );
        })}
      </g>
    );
  };

  const renderHorizontalBar = (): React.JSX.Element => {
    const catCount = Math.max(1, categories.length);
    const serCount = Math.max(1, chart.series.length);
    const bandH = plotH / catCount;
    const groupH = bandH * 0.72;
    const barH = Math.max(4, groupH / serCount - 1.5);
    const zeroX = leftPad + ((0 - minVal) / range) * plotW;
    return (
      <g>
        {Array.from({ length: ticks + 1 }, (_, i) => {
          const val = minVal + (range * i) / ticks;
          const x = leftPad + (plotW * i) / ticks;
          return (
            <g key={i}>
              <line x1={x} y1={topPad} x2={x} y2={topPad + plotH} stroke="#e2e8f0" strokeWidth={1} />
              <text x={x} y={topPad + plotH + 12} textAnchor="middle" fontSize={9} fill="#64748b">
                {formatAxisTick(val)}
              </text>
            </g>
          );
        })}
        <line x1={zeroX} y1={topPad} x2={zeroX} y2={topPad + plotH} stroke="#94a3b8" strokeWidth={1} />
        {categories.map((cat, cIdx) => {
          const yCenter = topPad + cIdx * bandH + bandH / 2;
          const groupTop = yCenter - groupH / 2;
          return (
            <g key={cIdx}>
              <text x={leftPad - 6} y={yCenter + 3} textAnchor="end" fontSize={9.5} fill="#334155">
                {truncateLabel(cat, 10)}
              </text>
              {chart.series.map((ser, sIdx) => {
                const v = ser.values[cIdx] ?? 0;
                const valX = leftPad + ((v - minVal) / range) * plotW;
                const x = Math.min(zeroX, valX);
                const w = Math.max(1, Math.abs(valX - zeroX));
                const y = groupTop + sIdx * (groupH / serCount);
                return (
                  <rect
                    key={sIdx}
                    x={x}
                    y={y}
                    width={w}
                    height={barH}
                    rx={2}
                    fill={CHART_PALETTE[sIdx % CHART_PALETTE.length]}
                  />
                );
              })}
            </g>
          );
        })}
      </g>
    );
  };

  const renderVerticalAxisChart = (): React.JSX.Element => {
    const catCount = Math.max(1, categories.length);
    const serCount = Math.max(1, chart.series.length);
    const bandW = plotW / catCount;
    const zeroY = topPad + plotH - ((0 - minVal) / range) * plotH;
    const yOf = (v: number): number => topPad + plotH - ((v - minVal) / range) * plotH;
    const isLine = chart.chartType === 'line' || chart.chartType === 'area';

    return (
      <g>
        {Array.from({ length: ticks + 1 }, (_, i) => {
          const val = minVal + (range * i) / ticks;
          const y = yOf(val);
          return (
            <g key={i}>
              <line x1={leftPad} y1={y} x2={leftPad + plotW} y2={y} stroke="#e2e8f0" strokeWidth={1} />
              <text x={leftPad - 6} y={y + 3} textAnchor="end" fontSize={9} fill="#64748b">
                {formatAxisTick(val)}
              </text>
            </g>
          );
        })}
        <line x1={leftPad} y1={zeroY} x2={leftPad + plotW} y2={zeroY} stroke="#94a3b8" strokeWidth={1} />
        {categories.map((cat, cIdx) => (
          <text
            key={cIdx}
            x={leftPad + cIdx * bandW + bandW / 2}
            y={topPad + plotH + 13}
            textAnchor="middle"
            fontSize={9.5}
            fill="#334155"
          >
            {truncateLabel(cat, 9)}
          </text>
        ))}
        {isLine
          ? chart.series.map((ser, sIdx) => {
              const color = CHART_PALETTE[sIdx % CHART_PALETTE.length]!;
              const pts = ser.values.map((v, cIdx) => ({
                x: leftPad + cIdx * bandW + bandW / 2,
                y: yOf(v),
              }));
              if (pts.length === 0) return null;
              const poly = pts.map((p) => `${p.x.toFixed(1)},${p.y.toFixed(1)}`).join(' ');
              const areaPath =
                chart.chartType === 'area' && pts.length > 0
                  ? `M ${pts[0]!.x.toFixed(1)} ${zeroY.toFixed(1)} ` +
                    pts.map((p) => `L ${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(' ') +
                    ` L ${pts[pts.length - 1]!.x.toFixed(1)} ${zeroY.toFixed(1)} Z`
                  : null;
              return (
                <g key={sIdx}>
                  {areaPath !== null ? <path d={areaPath} fill={color} fillOpacity={0.18} /> : null}
                  <polyline fill="none" stroke={color} strokeWidth={2.2} strokeLinejoin="round" points={poly} />
                  {pts.map((p, idx) => (
                    <circle key={idx} cx={p.x} cy={p.y} r={3.2} fill="#ffffff" stroke={color} strokeWidth={2} />
                  ))}
                </g>
              );
            })
          : categories.map((_, cIdx) => {
              const groupW = bandW * 0.68;
              const barW = Math.max(4, groupW / serCount - 2);
              const groupLeft = leftPad + cIdx * bandW + (bandW - groupW) / 2;
              return (
                <g key={cIdx}>
                  {chart.series.map((ser, sIdx) => {
                    const v = ser.values[cIdx] ?? 0;
                    const vy = yOf(v);
                    const y = Math.min(zeroY, vy);
                    const h = Math.max(1, Math.abs(vy - zeroY));
                    const x = groupLeft + sIdx * (groupW / serCount);
                    return (
                      <rect
                        key={sIdx}
                        x={x}
                        y={y}
                        width={barW}
                        height={h}
                        rx={2}
                        fill={CHART_PALETTE[sIdx % CHART_PALETTE.length]}
                      />
                    );
                  })}
                </g>
              );
            })}
      </g>
    );
  };

  return (
    <svg
      className="slide__chart-svg"
      data-testid={`pptx-chart-svg-${shapeId}`}
      data-chart-type={chart.chartType}
      viewBox={`0 0 ${W} ${H}`}
      width="100%"
      height="100%"
      preserveAspectRatio="xMidYMid meet"
      role="img"
      aria-label={chart.title ?? '차트'}
    >
      {hasTitle ? (
        <text x={W / 2} y={18} textAnchor="middle" fontSize={12} fontWeight={600} fill="#1e293b">
          {chart.title}
        </text>
      ) : null}
      {chart.chartType === 'pie' || chart.chartType === 'doughnut'
        ? renderPie()
        : chart.chartType === 'bar'
          ? renderHorizontalBar()
          : renderVerticalAxisChart()}
      {renderLegend()}
    </svg>
  );
}

/** 일반 모드의 도형 종류 표기 — 사용자 말. 내부 `elementKind` 값은 쓰지 않는다. */
const FRIENDLY_KIND: Readonly<Record<string, string>> = {
  table: '표',
  picture: '그림',
  chart: '차트',
  group: '그룹',
  connector: '연결선',
  text: '텍스트',
  shape: '도형',
};

/** 텍스트 본문을 인라인 편집할 수 있는 도형 종류인가. */
function isTextEditable(item: SlideItem): boolean {
  return item.kind === 'text' || item.kind === 'shape';
}

interface DragSession {
  readonly kind: 'move' | 'resize' | 'rotate';
  readonly shapeId: string;
  readonly startGeometry: PptxGeometry;
  readonly startX: number;
  readonly startY: number;
  readonly handle?: PptxHandle;
  readonly centerX?: number;
  readonly centerY?: number;
  readonly startPointerAngle?: number;
  moved: boolean;
}

/**
 * PPTX 슬라이드 프리뷰 — B305 + R1.1 M-1/B1 직접 편집.
 *
 * 도형을 실제 슬라이드 좌표(EMU → 인치)로 배치한다. 표현할 수 없는 요소(그림 바이트,
 * 차트, SmartArt)는 **빈 칸으로 두지 않고** 이름표가 붙은 상자로 그려 "미지원"임을 밝힌다.
 *
 * R1.1 B1 직접 편집:
 *  - 클릭 선택 + 선택 프레임·8방향 리사이즈 핸들·회전 핸들
 *  - 포인터 드래그 이동/리사이즈/회전 — 드래그 중에는 로컬 미리보기만 바꾸고,
 *    `pointerup`에서 엔진 `pptx.shape.setGeometry`로 **한 번만** 커밋한다(프레임마다 Undo 없음)
 *  - Delete/Backspace 삭제, Ctrl+D 복제, Ctrl+]·[ z-order, 선택 도구 막대
 *  - 더블클릭(또는 선택 후 Enter) 인라인 텍스트 편집 → `pptx.text.edit` / `pptx.paragraph.*`
 *  - 인라인 편집 입력칸에 한글 IME 조합 가드(Q7) — 조합 중 Enter/Esc/단축키를 양보한다
 */
function cssBorderStyleForDash(dash: string | undefined): 'solid' | 'dashed' | 'dotted' {
  if (!dash || dash === 'solid') return 'solid';
  if (/dot/i.test(dash) && !/dash/i.test(dash)) return 'dotted';
  return 'dashed';
}

function resolveShapeFillHex(renderedShape: PptxRenderShape | undefined): string | null {
  const fill = renderedShape?.fill;
  if (!fill) return null;
  if (fill.type === 'solid' && fill.color?.resolvedHex) {
    return fill.color.resolvedHex.startsWith('#') ? fill.color.resolvedHex : `#${fill.color.resolvedHex}`;
  }
  if (fill.type === 'gradient' && Array.isArray(fill.stops) && fill.stops.length > 0) {
    const raw = fill.stops[0]?.color?.resolvedHex;
    if (raw) return raw.startsWith('#') ? raw : `#${raw}`;
  }
  return null;
}

function shapeFillAndLineStyle(
  renderedShape: PptxRenderShape | undefined,
  kind: SlidePreview['items'][number]['kind'],
  backdropHex: string | null,
  slideDarkBg: boolean,
): React.CSSProperties {
  const out: React.CSSProperties = {};
  let effectiveBgHex: string | null = backdropHex;
  if (renderedShape !== undefined && (kind === 'shape' || kind === 'text')) {
    const fill = renderedShape.fill;
    if (fill?.type === 'solid' && fill.color?.resolvedHex) {
      const hex = fill.color.resolvedHex.startsWith('#') ? fill.color.resolvedHex : `#${fill.color.resolvedHex}`;
      out.backgroundColor = hex;
      effectiveBgHex = hex;
    } else if (fill?.type === 'gradient' && Array.isArray(fill.stops) && fill.stops.length >= 2) {
      const stops = fill.stops
        .filter((s) => Boolean(s.color?.resolvedHex))
        .map((s) => {
          const hex = s.color.resolvedHex!.startsWith('#') ? s.color.resolvedHex! : `#${s.color.resolvedHex!}`;
          const pct = Math.max(0, Math.min(100, s.position)).toFixed(1);
          return `${hex} ${pct}%`;
        });
      if (stops.length >= 2) {
        out.backgroundImage = `linear-gradient(180deg, ${stops.join(', ')})`;
        const firstHex = fill.stops[0]?.color?.resolvedHex;
        if (firstHex) effectiveBgHex = firstHex.startsWith('#') ? firstHex : `#${firstHex}`;
      }
    }
  }
  if (effectiveBgHex !== null) {
    out.color = isDarkHex(effectiveBgHex) ? '#f8fafc' : '#0f172a';
  } else {
    out.color = slideDarkBg ? '#f8fafc' : '#0f172a';
  }
  if (renderedShape !== undefined && (kind === 'shape' || kind === 'text' || kind === 'picture')) {
    const line = renderedShape.line;
    if (line?.fill?.type === 'solid' && line.fill.color?.resolvedHex) {
      const hex = line.fill.color.resolvedHex.startsWith('#') ? line.fill.color.resolvedHex : `#${line.fill.color.resolvedHex}`;
      const widthPx = line.width !== undefined && line.width > 0 ? Math.max(1, Math.min(8, Math.round(line.width / 9525))) : 1;
      out.borderColor = hex;
      out.borderStyle = cssBorderStyleForDash(line.dash);
      out.borderWidth = `${widthPx}px`;
    }
  }
  return out;
}

export function PptxPreview({
  preview,
  zoom,
  selectedShapeId,
  onSelectShape,
  mode = 'standard',
  slidePosition = 1,
  render = null,
  onGeometryCommit,
  onDeleteShape,
  onDuplicateShape,
  onZOrder,
  onTextCommit,
  onTableCellCommit,
  onSplit,
  onMerge,
  onPasteLines,
  onBoundary,
  editRequest = null,
  pictures,
}: PptxPreviewProps): React.JSX.Element {
  const scale = zoom / 100;
  const width = Math.round(960 * scale);
  const height = Math.round((960 * preview.heightIn) / preview.widthIn * scale);
  const developer = mode === 'developer';
  const pxPerInX = width / preview.widthIn;
  const pxPerInY = height / preview.heightIn;
  /** pt → 화면 px — 슬라이드 폭 기준(100%에서 13.33″ 슬라이드는 1pt=1px). */
  const pxPerPt = width / (preview.widthIn * 72);
  /** R1.2 H-1 — 엔진 inspect 응답에서 도형별 서식·해석 좌표를 찾는다. */
  const renderedShapes = pptxShapesByKey(render);

  const [draft, setDraft] = useState<{ shapeId: string; geometry: PptxGeometry } | null>(null);
  const [dragging, setDragging] = useState<{ shapeId: string; kind: 'move' | 'resize' | 'rotate' } | null>(null);
  const [editing, setEditing] = useState<PptxParagraphEditing | null>(null);
  const [cellEditing, setCellEditing] = useState<PptxTableCellEditing | null>(null);
  const dragRef = useRef<DragSession | null>(null);
  const lastGeometryRef = useRef<PptxGeometry | null>(null);
  const editorRef = useRef<HTMLTextAreaElement | null>(null);
  const busyRef = useRef(false);
  const ime = useImeGuard();

  // 선택이 바뀌면 다른 도형의 인라인 편집은 닫는다.
  useEffect(() => {
    setEditing((current) => (current !== null && current.shapeId === selectedShapeId ? current : null));
    setCellEditing((current) => (current !== null && current.shapeId === selectedShapeId ? current : null));
  }, [selectedShapeId]);

  // 툴바 '텍스트 편집' 요청 — 해당 도형의 첫 문단 인라인 편집을 연다(요청 nonce 1회 소비).
  const handledEditNonce = useRef<number | null>(null);
  useEffect(() => {
    if (editRequest === null || handledEditNonce.current === editRequest.nonce) return;
    const item = preview.items.find((candidate) => candidate.shapeId === editRequest.shapeId);
    if (item === undefined) return;
    handledEditNonce.current = editRequest.nonce;
    onSelectShape(item.shapeId);
    if (!isTextEditable(item)) return;
    onBoundary?.();
    const paragraphs = item.paragraphCount > 0 ? paragraphsOf(item.text, item.paragraphCount) : [''];
    setEditing({ shapeId: item.shapeId, paragraphIndex: 0, value: paragraphs[0] ?? '', original: paragraphs[0] ?? '' });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editRequest]);

  // 편집 중인 문단으로 포커스를 옮기고, 분할·병합 뒤에는 정해진 캐럿 위치로 되돌린다.
  useEffect(() => {
    if (editing === null) return;
    const element = editorRef.current;
    if (element === null) return;
    element.focus();
    if (editing.caret !== undefined) element.setSelectionRange(editing.caret, editing.caret);
  }, [editing?.shapeId, editing?.paragraphIndex, editing?.caret]);

  const geometryOf = useCallback(
    (item: SlideItem): PptxGeometry =>
      draft !== null && draft.shapeId === item.shapeId
        ? draft.geometry
        : { x: item.x, y: item.y, width: item.width, height: item.height, rotation: item.rotation },
    [draft],
  );

  const installDragListeners = useCallback(
    () => {
      const onMove = (event: PointerEvent): void => {
        const active = dragRef.current;
        if (active === null) return;
        const dxPx = event.clientX - active.startX;
        const dyPx = event.clientY - active.startY;
        if (!active.moved && Math.hypot(dxPx, dyPx) < 3) return;
        active.moved = true;
        const dxIn = dxPx / pxPerInX;
        const dyIn = dyPx / pxPerInY;
        let next: PptxGeometry;
        if (active.kind === 'move') {
          next = moveGeometry(active.startGeometry, dxIn, dyIn, {
            widthIn: preview.widthIn,
            heightIn: preview.heightIn,
          });
        } else if (active.kind === 'resize') {
          next = resizeGeometry(active.startGeometry, active.handle ?? 'se', dxIn, dyIn);
          next = {
            ...next,
            width: Math.max(MIN_SHAPE_INCH, next.width),
            height: Math.max(MIN_SHAPE_INCH, next.height),
          };
        } else {
          const angle = pointerAngleDeg(active.centerX ?? 0, active.centerY ?? 0, event.clientX, event.clientY);
          next = {
            ...active.startGeometry,
            rotation: rotationFromDrag(
              active.startGeometry.rotation,
              active.startPointerAngle ?? 0,
              angle,
            ),
          };
        }
        lastGeometryRef.current = next;
        setDraft({ shapeId: active.shapeId, geometry: next });
        setDragging({ shapeId: active.shapeId, kind: active.kind });
      };
      const onUp = (): void => {
        window.removeEventListener('pointermove', onMove);
        window.removeEventListener('pointerup', onUp);
        window.removeEventListener('pointercancel', onUp);
        const active = dragRef.current;
        dragRef.current = null;
        setDragging(null);
        if (active === null) return;
        if (!active.moved) {
          setDraft(null);
          return;
        }
        const finalGeometry = lastGeometryRef.current ?? active.startGeometry;
        void (async () => {
          await onGeometryCommit?.(active.shapeId, finalGeometry);
          setDraft(null);
        })();
      };
      window.addEventListener('pointermove', onMove);
      window.addEventListener('pointerup', onUp);
      window.addEventListener('pointercancel', onUp);
    },
    [onGeometryCommit, preview.heightIn, preview.widthIn, pxPerInX, pxPerInY],
  );

  const beginMove = (event: React.PointerEvent<HTMLElement>, item: SlideItem): void => {
    if (event.button !== 0 || editing !== null || cellEditing !== null) return;
    event.stopPropagation();
    event.preventDefault();
    onSelectShape(item.shapeId);
    const startGeometry = geometryOf(item);
    dragRef.current = {
      kind: 'move',
      shapeId: item.shapeId,
      startGeometry,
      startX: event.clientX,
      startY: event.clientY,
      moved: false,
    };
    lastGeometryRef.current = startGeometry;
    setDraft({ shapeId: item.shapeId, geometry: startGeometry });
    installDragListeners();
  };

  const beginResize = (event: React.PointerEvent<HTMLElement>, item: SlideItem, handle: PptxHandle): void => {
    if (event.button !== 0) return;
    event.stopPropagation();
    event.preventDefault();
    onSelectShape(item.shapeId);
    const startGeometry = geometryOf(item);
    dragRef.current = {
      kind: 'resize',
      shapeId: item.shapeId,
      startGeometry,
      startX: event.clientX,
      startY: event.clientY,
      handle,
      moved: false,
    };
    lastGeometryRef.current = startGeometry;
    setDraft({ shapeId: item.shapeId, geometry: startGeometry });
    installDragListeners();
  };

  const beginRotate = (event: React.PointerEvent<HTMLElement>, item: SlideItem): void => {
    if (event.button !== 0) return;
    event.stopPropagation();
    event.preventDefault();
    onSelectShape(item.shapeId);
    const startGeometry = geometryOf(item);
    const itemElement = (event.currentTarget as HTMLElement).closest('.slide__item') as HTMLElement | null;
    const rect = itemElement?.getBoundingClientRect();
    const centerX = rect === undefined ? event.clientX : rect.left + rect.width / 2;
    const centerY = rect === undefined ? event.clientY : rect.top + rect.height / 2;
    dragRef.current = {
      kind: 'rotate',
      shapeId: item.shapeId,
      startGeometry,
      startX: event.clientX,
      startY: event.clientY,
      centerX,
      centerY,
      startPointerAngle: pointerAngleDeg(centerX, centerY, event.clientX, event.clientY),
      moved: false,
    };
    lastGeometryRef.current = startGeometry;
    setDraft({ shapeId: item.shapeId, geometry: startGeometry });
    installDragListeners();
  };

  /** 도형의 문단 평문 목록 — 본문이 없는 도형(문단 0개)은 빈 문단 하나로 편집한다. */
  const paragraphsFor = (item: SlideItem): string[] =>
    item.paragraphCount > 0 ? paragraphsOf(item.text, item.paragraphCount) : [''];

  /** 지정한 문단 편집 시작 — 편집 세션 경계를 끊는다(D-7). */
  const beginParagraphEditing = (item: SlideItem, paragraphIndex: number): void => {
    if (!isTextEditable(item)) return;
    onBoundary?.();
    const paragraphs = paragraphsFor(item);
    const index = Math.min(Math.max(paragraphIndex, 0), Math.max(0, paragraphs.length - 1));
    const value = paragraphs[index] ?? '';
    setEditing({ shapeId: item.shapeId, paragraphIndex: index, value, original: value });
  };

  const startInlineEdit = (item: SlideItem): void => {
    if (!isTextEditable(item) || editing !== null) return;
    beginParagraphEditing(item, 0);
  };

  /** blur — 바뀐 문단 텍스트만 최소 변경 구간 `pptx.text.edit` 1회로 커밋한다. */
  const commitEditing = useCallback(async (): Promise<void> => {
    if (editing === null || busyRef.current) return;
    const item = preview.items.find((candidate) => candidate.shapeId === editing.shapeId);
    const { shapeId, paragraphIndex, value, original } = editing;
    if (item === undefined) {
      setEditing(null);
      return;
    }
    if (value === original) {
      setEditing(null);
      return;
    }
    busyRef.current = true;
    try {
      const ok = onTextCommit === undefined ? true : await onTextCommit(item, paragraphIndex, original, value);
      if (ok) {
        // 그 사이 다른 문단으로 편집이 옮겨 갔으면 건드리지 않는다.
        setEditing((current) =>
          current !== null && current.shapeId === shapeId && current.paragraphIndex === paragraphIndex && current.value === value
            ? null
            : current,
        );
      }
    } finally {
      busyRef.current = false;
    }
  }, [editing, onTextCommit, preview.items]);

  /**
   * Enter — 캐럿 위치에서 문단을 둘로 나눈다(`pptx.paragraph.split` 1회 + 대기 텍스트 편집은 한 트랜잭션).
   * 분할 뒤 편집기는 오른쪽(새) 문단으로 옮겨 가고 캐럿을 맨 앞에 둔다.
   */
  const handleSplit = useCallback(
    async (caret: number | null): Promise<void> => {
      if (editing === null || busyRef.current) return;
      const item = preview.items.find((candidate) => candidate.shapeId === editing.shapeId);
      if (item === undefined) return;
      const { shapeId, paragraphIndex, value, original } = editing;
      // 본문이 아예 없는 도형은 나눌 문단이 없다 — Enter는 첫 텍스트 커밋으로 동작한다.
      if (item.paragraphCount <= 0) {
        await commitEditing();
        return;
      }
      busyRef.current = true;
      try {
        const offset = Math.min(Math.max(caret ?? value.length, 0), value.length);
        const result = onSplit === undefined ? undefined : await onSplit(item, paragraphIndex, original, value, offset);
        if (result === undefined || !result.ok) return;
        const right = result.right ?? value.slice(offset);
        const insertedIndex = result.insertedIndex ?? paragraphIndex + 1;
        setEditing({ shapeId, paragraphIndex: insertedIndex, value: right, original: right, caret: 0 });
      } finally {
        busyRef.current = false;
      }
    },
    [commitEditing, editing, onSplit, preview.items],
  );

  /**
   * 문단 선두 Backspace — 앞 문단과 합친다(`pptx.paragraph.merge` 1회 + 대기 텍스트 편집은 한 트랜잭션).
   * 병합 뒤 편집기는 왼쪽 문단으로 옮겨 가고 캐럿을 원래 경계(왼쪽 문단 끝)에 둔다.
   */
  const handleMerge = useCallback(async (): Promise<void> => {
    if (editing === null || busyRef.current) return;
    const item = preview.items.find((candidate) => candidate.shapeId === editing.shapeId);
    if (item === undefined) return;
    const { shapeId, paragraphIndex, value, original } = editing;
    if (paragraphIndex <= 0 || item.paragraphCount <= 1) return;
    busyRef.current = true;
    try {
      const leftText = paragraphsFor(item)[paragraphIndex - 1] ?? '';
      const result = onMerge === undefined ? undefined : await onMerge(item, paragraphIndex, original, value);
      if (result === undefined || !result.ok) return;
      const mergedText = result.mergedText ?? leftText + value;
      const mergedIndex = result.mergedIndex ?? paragraphIndex - 1;
      setEditing({ shapeId, paragraphIndex: mergedIndex, value: mergedText, original: mergedText, caret: leftText.length });
    } finally {
      busyRef.current = false;
    }
  }, [editing, onMerge, preview.items]);

  /**
   * 여러 줄 붙여넣기 — 줄바꿈을 문단 경계로 바꿔 `pptx.text.edit` + `pptx.paragraph.split`×N을
   * 한 트랜잭션으로 실행한다(복수 op이므로 실행기가 한 동작 = Undo 1단계로 묶는다).
   * 편집기는 마지막 줄 문단으로 옮겨 가고 캐럿을 붙여넣은 텍스트 끝에 둔다.
   */
  const handleMultilinePaste = useCallback(
    async (pastedText: string, start: number, end: number): Promise<void> => {
      if (editing === null || busyRef.current) return;
      const item = preview.items.find((candidate) => candidate.shapeId === editing.shapeId);
      if (item === undefined || onPasteLines === undefined) return;
      const { shapeId, paragraphIndex, value, original } = editing;
      busyRef.current = true;
      try {
        const result = await onPasteLines(item, paragraphIndex, original, value, start, end, pastedText);
        if (!result.ok || result.paragraphIndex === undefined || result.value === undefined) return;
        const nextValue = result.value;
        const caret = result.caret ?? nextValue.length;
        setEditing({ shapeId, paragraphIndex: result.paragraphIndex, value: nextValue, original: nextValue, caret });
      } finally {
        busyRef.current = false;
      }
    },
    [editing, onPasteLines, preview.items],
  );

  /**
   * 편집 중 다른 문단을 두번 클릭하면 그 문단으로 편집기를 옮긴다.
   * 대기 편집이 있으면 먼저 최소 구간 `pptx.text.edit`로 커밋한 뒤 옮겨 간다(문단 이동에도 손실 없음).
   */
  const switchEditingParagraph = useCallback(
    async (item: SlideItem, paragraphIndex: number): Promise<void> => {
      if (editing === null || busyRef.current) return;
      if (editing.shapeId !== item.shapeId || editing.paragraphIndex === paragraphIndex) return;
      busyRef.current = true;
      try {
        const { shapeId, paragraphIndex: currentIndex, value, original } = editing;
        if (value !== original) {
          const ok = onTextCommit === undefined ? true : await onTextCommit(item, currentIndex, original, value);
          if (!ok) return;
        }
        const paragraphs = paragraphsFor(item);
        const index = Math.min(Math.max(paragraphIndex, 0), Math.max(0, paragraphs.length - 1));
        const next = paragraphs[index] ?? '';
        setEditing({ shapeId, paragraphIndex: index, value: next, original: next, caret: next.length });
      } finally {
        busyRef.current = false;
      }
    },
    [editing, onTextCommit],
  );

  const commitCellEditing = useCallback(async (): Promise<void> => {
    if (cellEditing === null || busyRef.current) return;
    const { shapeId, row, col, value, original } = cellEditing;
    if (value === original) {
      setCellEditing(null);
      return;
    }
    if (onTableCellCommit === undefined) {
      setCellEditing(null);
      return;
    }
    busyRef.current = true;
    try {
      const ok = await onTableCellCommit(shapeId, row, col, value);
      if (ok) {
        setCellEditing((current) =>
          current !== null && current.shapeId === shapeId && current.row === row && current.col === col && current.value === value
            ? null
            : current,
        );
      }
    } finally {
      busyRef.current = false;
    }
  }, [cellEditing, onTableCellCommit]);

  // 선택 도형 키보드 조작 — 입력 포커스가 아닐 때만(Delete/Backspace·Ctrl+D·Ctrl+]·[).
  useEffect(() => {
    if (selectedShapeId === null) return;
    const onKeyDown = (event: KeyboardEvent): void => {
      if (editing !== null || cellEditing !== null) return;
      if (event.defaultPrevented) return;
      if (isEditableTarget(event.target)) return;
      if (event.key === 'Delete' || event.key === 'Backspace') {
        event.preventDefault();
        onDeleteShape?.(selectedShapeId);
        return;
      }
      const mod = event.ctrlKey || event.metaKey;
      if (!mod) return;
      const key = event.key.toLowerCase();
      if (key === 'd') {
        event.preventDefault();
        onDuplicateShape?.(selectedShapeId);
        return;
      }
      if (event.key === ']' || event.key === '}') {
        event.preventDefault();
        onZOrder?.(selectedShapeId, event.shiftKey ? 'front' : 'forward');
        return;
      }
      if (event.key === '[' || event.key === '{') {
        event.preventDefault();
        onZOrder?.(selectedShapeId, event.shiftKey ? 'back' : 'backward');
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [cellEditing, editing, onDeleteShape, onDuplicateShape, onZOrder, selectedShapeId]);

  const renderSlide = render?.slides.find((s) => s.slideIndex === slidePosition) ?? render?.slides[0] ?? null;
  const slideBg = slideBackgroundCss((renderSlide as { background?: SlideFillSpec | null } | null)?.background);

  // preview.items에 없지만 render.inspect에서 placeholder 상속 등으로 resolved 좌표를 얻은 도형을 보완한다.
  const displayedItems: readonly SlideItem[] = (() => {
    if (renderedShapes.size === 0) return preview.items;
    const existingKeys = new Set(preview.items.map((it) => pptxElementKey(inferPptxElementKind(it), it.shapeId)));
    const extras: SlideItem[] = [];
    for (const rShape of renderedShapes.values()) {
      if (existingKeys.has(pptxElementKey(rShape.elementKind, rShape.shapeId))) continue;
      const resolved = rShape.transform?.resolved;
      if (resolved === null || resolved === undefined) continue;
      const paragraphs = rShape.text?.paragraphs ?? [];
      const text = paragraphs.map((p) => p.text).join('\n');
      const kind: SlideItem['kind'] =
        rShape.elementKind === 'picture'
          ? 'picture'
          : rShape.elementKind === 'graphicFrame'
            ? rShape.table !== null
              ? 'table'
              : 'chart'
            : rShape.elementKind === 'connector'
              ? 'connector'
              : rShape.elementKind === 'group'
                ? 'group'
                : text.trim() === ''
                  ? 'shape'
                  : 'text';
      extras.push({
        shapeId: rShape.shapeId,
        elementKind: rShape.elementKind,
        kind,
        name: rShape.name,
        x: resolved.x / EMU_PER_INCH,
        y: resolved.y / EMU_PER_INCH,
        width: resolved.cx / EMU_PER_INCH,
        height: resolved.cy / EMU_PER_INCH,
        rotation: resolved.rotation,
        paragraphCount: paragraphs.length,
        text,
        paragraphs: paragraphs.map((p) => ({ text: p.text, runs: p.runs.map((r) => r.text) })),
        placeholder: true,
      });
    }
    return extras.length === 0 ? preview.items : [...preview.items, ...extras];
  })();

  const selectedItem = selectedShapeId === null ? null : displayedItems.find((item) => item.shapeId === selectedShapeId) ?? null;
  /** 실렌더된 그림·차트는 미지원 집계에서 뺀다 — 남은 항목만 명시한다. */
  const readyPictureCount = displayedItems.filter((item) => item.kind === 'picture' && pictures?.get(item.shapeId)?.status === 'ready').length;
  const renderedChartCount = displayedItems.filter((item) => {
    if (item.kind !== 'chart') return false;
    const rChart = (findPptxRenderShape(renderedShapes, item) as { chart?: RenderedChart | null } | undefined)?.chart;
    return rChart !== null && rChart !== undefined && rChart.series.some((s) => s.values.length > 0);
  }).length;
  const unsupportedSummary = preview.unsupported
    .map((entry) => {
      if (entry.label === '그림 이미지') return { label: entry.label, count: Math.max(0, entry.count - readyPictureCount) };
      if (entry.label === '차트·SmartArt') return { label: entry.label, count: Math.max(0, entry.count - renderedChartCount) };
      return entry;
    })
    .filter((entry) => entry.count > 0);

  return (
    <div className="slide-stage" data-testid="pptx-preview">
      <div
        className="slide"
        style={{ width: `${width}px`, height: `${height}px`, ...slideBg.style }}
        data-slide-width={preview.widthIn.toFixed(2)}
        data-slide-height={preview.heightIn.toFixed(2)}
        data-slide-position={slidePosition}
        data-dark-bg={slideBg.dark ? 'true' : undefined}
      >
        {displayedItems.length === 0 ? <p className="slide__empty">이 슬라이드에 배치할 수 있는 도형이 없습니다.</p> : null}
        {displayedItems.map((item, index) => {
          const geometry = geometryOf(item);
          const renderedShape = findPptxRenderShape(renderedShapes, item);
          const centerX = geometry.x + geometry.width / 2;
          const centerY = geometry.y + geometry.height / 2;
          let backdropHex: string | null = null;
          for (let prevIdx = index - 1; prevIdx >= 0; prevIdx--) {
            const under = displayedItems[prevIdx]!;
            const uGeom = geometryOf(under);
            if (
              centerX >= uGeom.x &&
              centerX <= uGeom.x + uGeom.width &&
              centerY >= uGeom.y &&
              centerY <= uGeom.y + uGeom.height
            ) {
              const uHex = resolveShapeFillHex(findPptxRenderShape(renderedShapes, under));
              if (uHex !== null) {
                backdropHex = uHex;
                break;
              }
            }
          }
          const shapeVisual = shapeFillAndLineStyle(renderedShape, item.kind, backdropHex, slideBg.dark);
          const scaledDefaultFontPx = Math.max(6, Math.round(14 * pxPerPt * 10) / 10);
          const scaledPadY = Math.max(1, Math.round(4 * pxPerPt));
          const scaledPadX = Math.max(2, Math.round(7 * pxPerPt));
          const style: React.CSSProperties = {
            left: `${(geometry.x / preview.widthIn) * 100}%`,
            top: `${(geometry.y / preview.heightIn) * 100}%`,
            width: `${Math.max((geometry.width / preview.widthIn) * 100, 0.6)}%`,
            height: `${Math.max((geometry.height / preview.heightIn) * 100, 0.6)}%`,
            fontSize: `${scaledDefaultFontPx}px`,
            padding: `${scaledPadY}px ${scaledPadX}px`,
            ...shapeVisual,
            ...(geometry.rotation === 0 ? {} : { transform: `rotate(${geometry.rotation}deg)` }),
          };
          const selected = item.shapeId === selectedShapeId;
          const isDraggingThis = dragging !== null && dragging.shapeId === item.shapeId;
          const renderedChart = (renderedShape as { chart?: RenderedChart | null } | undefined)?.chart ?? null;
          const hasRenderedChart =
            item.kind === 'chart' && renderedChart !== null && renderedChart.series.some((s) => s.values.length > 0);
          const isPictureReady = item.kind === 'picture' && pictures?.get(item.shapeId)?.status === 'ready';
          const className = `slide__item slide__item--${item.kind}${selected ? ' slide__item--selected' : ''}${
            isDraggingThis ? ' slide__item--dragging' : ''
          }${hasRenderedChart ? ' slide__item--chart-rendered' : ''}${isPictureReady ? ' slide__item--picture-ready' : ''}`;
          const friendly = FRIENDLY_KIND[item.kind] ?? '요소';
          // 일반 모드: "도형 3" 수준의 사용자 말. 개발자 모드: 엔진 이름·종류 그대로.
          const label = developer ? `${item.name ?? item.shapeId} · ${item.kind}` : `${friendly} ${index + 1}`;
          const editingThis = editing !== null && editing.shapeId === item.shapeId;
          const resolvedGeometry = renderedShape?.transform?.resolved ?? null;
          const renderedTable = (renderedShape?.table ?? null) as RenderedTableMeta | null;
          const renderedTableCellMap = (() => {
            const map = new Map<string, RenderedTableCell>();
            for (const c of renderedTable?.cells ?? []) map.set(`${c.row}:${c.col}`, c);
            return map;
          })();
          const renderedParagraphs = renderedShape?.text?.paragraphs;
          const paragraphViews: readonly { readonly text: string; readonly runs: readonly PptxTextRun[]; readonly alignment: string | null }[] =
            renderedParagraphs !== undefined && renderedParagraphs.length > 0
              ? renderedParagraphs.map((paragraph) => ({
                  text: paragraph.text,
                  runs: paragraph.runs,
                  alignment: paragraph.alignment,
                }))
              : paragraphsFor(item).map((text) => ({ text, runs: [], alignment: null }));
          return (
            <div
              key={`${inferPptxElementKind(item)}:${item.shapeId}:${index}`}
              role="button"
              tabIndex={0}
              className={className}
              style={style}
              onPointerDown={(event) => beginMove(event, item)}
              onDoubleClick={(event) => {
                event.stopPropagation();
                startInlineEdit(item);
              }}
              onKeyDown={(event) => {
                if (event.key === 'Enter' && !editingThis) {
                  event.preventDefault();
                  onSelectShape(item.shapeId);
                  startInlineEdit(item);
                }
              }}
              data-testid={`slide-item-${item.shapeId}`}
              data-kind={item.kind}
              data-editing={editingThis ? 'true' : undefined}
              data-rotation={geometry.rotation.toFixed(2)}
              data-depth={renderedShape === undefined ? undefined : renderedShape.depth}
              data-group-child={renderedShape !== undefined && renderedShape.depth > 0 ? 'true' : undefined}
              data-resolved-geometry={resolvedGeometry !== null ? 'true' : undefined}
              aria-label={label}
              title={label}
            >
              {item.kind === 'table' && item.table !== undefined ? (
                <table className="slide__table">
                  <tbody>
                    {item.table.cells.map((row, rowIndex) => {
                      const isHeaderRow = rowIndex === 0 && renderedTable?.firstRow !== false;
                      return (
                        <tr key={rowIndex} className={isHeaderRow ? 'slide__table-row--header' : undefined}>
                          {row.map((cell, column) => {
                            const cellMeta = renderedTableCellMap.get(`${rowIndex}:${column}`);
                            if (cellMeta?.coveredBy != null) return null;
                            const colSpan = cellMeta?.gridSpan && cellMeta.gridSpan > 1 ? cellMeta.gridSpan : undefined;
                            const rowSpan = cellMeta?.rowSpan && cellMeta.rowSpan > 1 ? cellMeta.rowSpan : undefined;
                            const fillHex = cellMeta?.fill?.type === 'solid' ? cellMeta.fill.color?.resolvedHex ?? null : null;
                            const numeric = !isHeaderRow && isNumericCellText(cell);
                            const editingThisCell =
                              cellEditing !== null &&
                              cellEditing.shapeId === item.shapeId &&
                              cellEditing.row === rowIndex &&
                              cellEditing.col === column;
                            return (
                              <td
                                key={column}
                                colSpan={colSpan}
                                rowSpan={rowSpan}
                                className={numeric ? 'slide__table-cell--num' : undefined}
                                style={
                                  fillHex !== null
                                    ? { backgroundColor: fillHex, color: isDarkHex(fillHex) ? '#ffffff' : undefined }
                                    : undefined
                                }
                                data-row={rowIndex}
                                data-col={column}
                                data-editing={editingThisCell ? 'true' : undefined}
                                onDoubleClick={(event) => {
                                  event.stopPropagation();
                                  onSelectShape(item.shapeId);
                                  onBoundary?.();
                                  setEditing(null);
                                  setCellEditing({
                                    shapeId: item.shapeId,
                                    row: rowIndex,
                                    col: column,
                                    value: cell,
                                    original: cell,
                                  });
                                }}
                              >
                                {editingThisCell && cellEditing !== null ? (
                                  <textarea
                                    className="pptx-inline-editor"
                                    data-testid="pptx-table-cell-editor"
                                    aria-label={`표 ${rowIndex + 1}행 ${column + 1}열 편집`}
                                    autoFocus
                                    rows={Math.max(1, cellEditing.value.split('\n').length)}
                                    value={cellEditing.value}
                                    onPointerDown={(event) => event.stopPropagation()}
                                    onClick={(event) => event.stopPropagation()}
                                    onDoubleClick={(event) => event.stopPropagation()}
                                    onChange={(event) => {
                                      const nextValue = event.target.value;
                                      setCellEditing((current) =>
                                        current === null || current.shapeId !== item.shapeId ? current : { ...current, value: nextValue },
                                      );
                                    }}
                                    onCompositionStart={ime.onCompositionStart}
                                    onCompositionEnd={ime.onCompositionEnd}
                                    onBlur={() => {
                                      if (!ime.canCommitOnBlur()) return;
                                      void commitCellEditing();
                                    }}
                                    onKeyDown={(event) => {
                                      if (ime.shouldIgnoreKey(event)) {
                                        if (event.key === 'Enter') event.preventDefault();
                                        return;
                                      }
                                      if (event.key === 'Escape') {
                                        event.preventDefault();
                                        setCellEditing(null);
                                        return;
                                      }
                                      if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) {
                                        event.preventDefault();
                                        void commitCellEditing();
                                      }
                                    }}
                                  />
                                ) : (
                                  cell
                                )}
                              </td>
                            );
                          })}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              ) : null}
              {item.kind === 'picture' ? (
                <PptxPictureContent
                  slot={pictures?.get(item.shapeId)}
                  flipH={renderedShape?.transform?.resolved?.flipH === true}
                  flipV={renderedShape?.transform?.resolved?.flipV === true}
                  shapeId={item.shapeId}
                />
              ) : null}
              {item.kind === 'chart' ? (
                hasRenderedChart && renderedChart !== null ? (
                  <PptxChartSvg chart={renderedChart} shapeId={item.shapeId} />
                ) : (
                  <span className="slide__badge">차트 · 미리보기 미지원</span>
                )
              ) : null}
              {item.kind === 'group' ? (
                <span className="slide__badge" data-testid={`pptx-group-badge-${item.shapeId}`}>
                  {resolvedGeometry !== null ? '그룹' : '그룹 · 개별 배치 미지원'}
                </span>
              ) : null}
              {item.kind === 'connector' ? <span className="slide__connector" aria-hidden="true" /> : null}
              {item.kind !== 'table' && (item.text !== '' || editingThis) ? (
                <div
                  className={`slide__text${editingThis ? ' slide__text--editing' : ''}`}
                  data-editing-paragraph={editingThis && editing !== null ? editing.paragraphIndex : undefined}
                >
                  {paragraphViews.map((paragraph, paragraphIndex) => {
                    const paragraphText = paragraph.text;
                    const editingThisParagraph = editingThis && editing !== null && editing.paragraphIndex === paragraphIndex;
                    if (editingThisParagraph && editing !== null) {
                      return (
                        <textarea
                          key={`editor-${paragraphIndex}`}
                          ref={editorRef}
                          className="pptx-inline-editor"
                          data-testid="pptx-inline-editor"
                          aria-label={`문단 ${paragraphIndex + 1} 편집`}
                          rows={1}
                          value={editing.value}
                          onPointerDown={(event) => event.stopPropagation()}
                          onClick={(event) => event.stopPropagation()}
                          onDoubleClick={(event) => event.stopPropagation()}
                          onChange={(event) => {
                            const nextValue = event.target.value;
                            setEditing((current) =>
                              current === null || current.shapeId !== item.shapeId ? current : { ...current, value: nextValue },
                            );
                          }}
                          onCompositionStart={ime.onCompositionStart}
                          onCompositionEnd={ime.onCompositionEnd}
                          onBlur={() => {
                            if (!ime.canCommitOnBlur()) return;
                            void commitEditing();
                          }}
                          onPaste={(event) => {
                            const text = event.clipboardData.getData('text/plain');
                            if (!/\r|\n/.test(text)) return; // 한 줄 붙여넣기는 기본 동작(보통 텍스트 편집)
                            event.preventDefault();
                            const element = event.currentTarget;
                            void handleMultilinePaste(text, element.selectionStart, element.selectionEnd);
                          }}
                          onKeyDown={(event) => {
                            // 조합 중 Enter/Backspace/Escape/단축키는 IME에 양보한다(Q7).
                            // textarea는 양보만 하면 Enter가 줄바꿈을 넣으므로 조합 중 Enter의 기본 동작만 막는다.
                            if (ime.shouldIgnoreKey(event)) {
                              if (event.key === 'Enter') event.preventDefault();
                              return;
                            }
                            const element = event.currentTarget;
                            if (event.key === 'Escape') {
                              event.preventDefault();
                              setEditing(null);
                              return;
                            }
                            if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) {
                              event.preventDefault();
                              void commitEditing();
                              return;
                            }
                            if (event.key === 'Enter') {
                              event.preventDefault();
                              void handleSplit(element.selectionStart);
                              return;
                            }
                            if (
                              event.key === 'Backspace' &&
                              element.selectionStart === 0 &&
                              element.selectionEnd === 0 &&
                              editing.paragraphIndex > 0
                            ) {
                              event.preventDefault();
                              void handleMerge();
                            }
                          }}
                        />
                      );
                    }
                    if (!isTextEditable(item)) {
                      return paragraphText === '' ? null : (
                        <span key={`p-${paragraphIndex}`} className="slide__text-paragraph">
                          {paragraphText}
                        </span>
                      );
                    }
                    const alignment = pptxAlignmentCss(paragraph.alignment);
                    return (
                      <span
                        key={`p-${paragraphIndex}`}
                        className="slide__text-paragraph"
                        data-testid={`pptx-paragraph-${paragraphIndex}`}
                        data-alignment={paragraph.alignment ?? undefined}
                        style={alignment === null ? undefined : { textAlign: alignment }}
                        title={`문단 ${paragraphIndex + 1}`}
                        onMouseDown={editingThis ? (event) => event.preventDefault() : undefined}
                        onDoubleClick={(event) => {
                          event.stopPropagation();
                          if (editingThis) {
                            void switchEditingParagraph(item, paragraphIndex);
                          } else {
                            beginParagraphEditing(item, paragraphIndex);
                          }
                        }}
                      >
                        {paragraphText === '' && editingThis ? (
                          '\u00a0'
                        ) : paragraph.runs.length > 0 ? (
                          // R1.2 H-1 — 엔진 `pptx.render.inspect`의 문단 런(서식 포함). 런 경계는 B-2 미리보기 모델과 같다.
                          paragraph.runs.map((run, runIndex) => {
                            const visual = pptxRunVisual(run.format, run.hyperlink ?? null);
                            const css = runVisualCss(visual, visual.fontSizePt === null ? null : visual.fontSizePt * pxPerPt);
                            const linkTitle =
                              run.hyperlink === null || run.hyperlink === undefined
                                ? undefined
                                : (run.hyperlink.targetPartName ?? `하이퍼링크 (${run.hyperlink.relId})`);
                            return (
                              <span
                                key={`run-${runIndex}`}
                                className={`slide__run${visual.link ? ' slide__run--link' : ''}`}
                                data-testid="pptx-run"
                                data-run-index={runIndex}
                                {...runVisualDataAttrs(visual)}
                                style={css as React.CSSProperties}
                                title={linkTitle}
                              >
                                {run.text}
                              </span>
                            );
                          })
                        ) : (item.paragraphs?.[paragraphIndex]?.runs.length ?? 0) > 0 ? (
                          // R1.2 B-2 — inspect 응답이 없을 때도 엔진 런 경계(평문)를 span으로 보존한다.
                          (item.paragraphs?.[paragraphIndex]?.runs ?? []).map((run, runIndex) => (
                            <span
                              key={`run-${runIndex}`}
                              className="slide__run"
                              data-testid="pptx-run"
                              data-run-index={runIndex}
                            >
                              {run}
                            </span>
                          ))
                        ) : (
                          paragraphText
                        )}
                      </span>
                    );
                  })}
                </div>
              ) : null}
              {selected && !editingThis ? (
                <>
                  {PPTX_HANDLES.map((handle) => (
                    <span
                      key={handle}
                      className={`pptx-handle pptx-handle--${handle}`}
                      data-testid={`pptx-handle-${handle}`}
                      role="presentation"
                      onPointerDown={(event) => beginResize(event, item, handle)}
                    />
                  ))}
                  <span
                    className="pptx-rotate"
                    data-testid="pptx-rotate-handle"
                    role="presentation"
                    title="회전"
                    onPointerDown={(event) => beginRotate(event, item)}
                  />
                  {isDraggingThis ? (
                    <span className="pptx-drag-hud" data-testid="pptx-drag-hud" aria-hidden="true">
                      {geometry.x.toFixed(2)}″, {geometry.y.toFixed(2)}″ · {geometry.width.toFixed(2)}×{geometry.height.toFixed(2)}″
                    </span>
                  ) : null}
                </>
              ) : null}
            </div>
          );
        })}
      </div>
      {selectedShapeId !== null && editing === null ? (
        <div className="pptx-toolbar" data-testid="pptx-shape-toolbar" role="toolbar" aria-label="선택한 도형 조작">
          {selectedItem === null ? null : (
            <span className="pptx-toolbar__title">
              {developer ? selectedItem.name ?? selectedItem.shapeId : FRIENDLY_KIND[selectedItem.kind] ?? '요소'}
            </span>
          )}
          <button type="button" className="btn btn--tiny" data-testid="pptx-shape-edit" onClick={() => selectedItem !== null && startInlineEdit(selectedItem)}>
            텍스트
          </button>
          <button type="button" className="btn btn--tiny" data-testid="pptx-shape-duplicate" onClick={() => onDuplicateShape?.(selectedShapeId)}>
            복제
          </button>
          <button type="button" className="btn btn--tiny" data-testid="pptx-z-front" onClick={() => onZOrder?.(selectedShapeId, 'front')}>
            맨 앞으로
          </button>
          <button type="button" className="btn btn--tiny" data-testid="pptx-z-forward" onClick={() => onZOrder?.(selectedShapeId, 'forward')}>
            앞으로
          </button>
          <button type="button" className="btn btn--tiny" data-testid="pptx-z-backward" onClick={() => onZOrder?.(selectedShapeId, 'backward')}>
            뒤로
          </button>
          <button type="button" className="btn btn--tiny" data-testid="pptx-z-back" onClick={() => onZOrder?.(selectedShapeId, 'back')}>
            맨 뒤로
          </button>
          <button type="button" className="btn btn--tiny" data-testid="pptx-shape-delete" onClick={() => onDeleteShape?.(selectedShapeId)}>
            삭제
          </button>
        </div>
      ) : null}
      <p className="preview__note" data-testid="pptx-preview-note">
        {displayedItems.length}개 요소 배치 · {preview.widthIn.toFixed(2)}″ × {preview.heightIn.toFixed(2)}″
        {preview.withoutGeometry === 0 ? '' : ` · 위치 미지정 ${preview.withoutGeometry}개(보존)`}
        {unsupportedSummary.length === 0
          ? ''
          : ` · 미지원: ${unsupportedSummary.map((entry) => `${entry.label} ${entry.count}`).join(', ')}`}
      </p>
    </div>
  );
}

