/**
 * PPTX 차트 XML 제어 — WO-0003A A302.
 *
 * 차트는 슬라이드 XML이 아니라 별도 파트(`ppt/charts/chartN.xml`)다. 슬라이드는
 * `c:chart@r:id` 관계로만 가리킨다. 여기서는 차트 파트 안의 시리즈 캐시
 * (`c:numCache`/`c:strCache`)와 제목만 **구간 단위로** 바꾼다.
 *
 * 중요한 보존 규칙:
 *  - `c:f`(워크시트 수식 참조)와 `c:externalData`(임베디드 워크북 관계)는 건드리지 않는다.
 *    캐시만 바꾸면 화면 값은 즉시 반영되지만, “원본 데이터 편집”은 임베디드 워크북을
 *    다시 써야 한다. 엔진은 그 사실을 `meta.unsupported`(`chart.embeddedWorkbookSync`)로
 *    보고한다 — 조용히 성공으로 처리하지 않는다.
 *  - 축·범례·서식·시리즈 색은 그대로 둔다.
 */

import { directChildren, findElement, removeElement, replaceElementInner, type ElementRange } from './element.js';
import { decodeEntities, escapeXmlText } from './xml.js';

export const CHART_PART_PREFIX = 'ppt/charts/' as const;

const CHART_TYPES = [
  'c:barChart',
  'c:bar3DChart',
  'c:lineChart',
  'c:line3DChart',
  'c:pieChart',
  'c:pie3DChart',
  'c:ofPieChart',
  'c:doughnutChart',
  'c:areaChart',
  'c:area3DChart',
  'c:scatterChart',
  'c:bubbleChart',
  'c:radarChart',
  'c:surfaceChart',
  'c:surface3DChart',
  'c:stockChart',
] as const;

export interface ChartPoint {
  index: number;
  value: string;
}

export interface ChartSeriesView {
  /** 배열 위치(0부터) — `c:ser` 순서. */
  seriesIndex: number;
  /** `c:idx@val` — 차트 안에서 안정적인 시리즈 id. */
  idx: number;
  order: number;
  name: string | null;
  nameFormula: string | null;
  categories: string[];
  values: string[];
  categoryFormula: string | null;
  valueFormula: string | null;
  valueFormat: string | null;
}

export interface ChartView {
  chartType: string | null;
  /** `c:barChart` 같은 요소 이름. */
  chartTypeName: string | null;
  title: string | null;
  hasLegend: boolean;
  series: ChartSeriesView[];
  /** `c:externalData@r:id` — 임베디드 워크북 관계 id. */
  externalDataRelId: string | null;
}

function chartRoot(xml: string): ElementRange | null {
  return findElement(xml, 'c:chart');
}

function plotArea(xml: string): ElementRange | null {
  const chart = chartRoot(xml);
  if (!chart) return null;
  return findElement(xml, 'c:plotArea', chart.start) ?? null;
}

function chartTypeRange(xml: string): ElementRange | null {
  const plot = plotArea(xml);
  if (!plot) return null;
  for (const name of CHART_TYPES) {
    const found = directChildren(xml, plot, new Set([name]))[0];
    if (found) return found;
  }
  // 알 수 없는 새 차트 종류도 첫 직계 요소로 받아준다(읽기는 관대하게).
  return directChildren(xml, plot)[0] ?? null;
}

function attrOf(raw: string, name: string): string | null {
  const match = new RegExp(`\\b${name}="([^"]*)"`).exec(raw);
  return match ? decodeEntities(match[1]!) : null;
}

function elementText(xml: string, range: ElementRange, name: string): string | null {
  const child = findElement(xml, name, range.start);
  if (!child || child.end > range.end) return null;
  return decodeEntities(xml.slice(child.innerStart, child.innerEnd));
}

interface CacheView {
  values: string[];
  formatCode: string | null;
}

function cacheOf(xml: string, ref: ElementRange | null, cacheName: string): CacheView {
  if (!ref) return { values: [], formatCode: null };
  const cache = directChildren(xml, ref, new Set([cacheName]))[0];
  if (!cache) return { values: [], formatCode: null };
  const formatCode = elementText(xml, cache, 'c:formatCode');
  const points: Array<{ index: number; value: string }> = [];
  for (const point of directChildren(xml, cache, new Set(['c:pt']))) {
    const index = Number(attrOf(point.openTag, 'idx') ?? points.length);
    const value = elementText(xml, point, 'c:v') ?? '';
    points.push({ index, value });
  }
  const size = Math.max(0, ...points.map((point) => point.index + 1));
  const values = new Array<string>(size).fill('');
  for (const point of points) values[point.index] = point.value;
  return { values, formatCode };
}

function strRefOf(xml: string, parent: ElementRange | null, name: string): ElementRange | null {
  if (!parent) return null;
  return directChildren(xml, parent, new Set([name]))[0] ?? null;
}

function seriesRanges(xml: string): { type: ElementRange | null; series: ElementRange[] } {
  const type = chartTypeRange(xml);
  if (!type) return { type: null, series: [] };
  return { type, series: directChildren(xml, type, new Set(['c:ser'])) };
}

function readSeries(xml: string, series: ElementRange, seriesIndex: number): ChartSeriesView {
  const idx = Number(attrOf(series.openTag, 'c:idx') ?? seriesIndex);
  const idxElement = directChildren(xml, series, new Set(['c:idx']))[0];
  const orderElement = directChildren(xml, series, new Set(['c:order']))[0];
  void idxElement;
  const tx = directChildren(xml, series, new Set(['c:tx']))[0] ?? null;
  const cat = directChildren(xml, series, new Set(['c:cat']))[0] ?? null;
  const val = directChildren(xml, series, new Set(['c:val']))[0] ?? null;

  let name: string | null = null;
  let nameFormula: string | null = null;
  if (tx) {
    const strRef = strRefOf(xml, tx, 'c:strRef');
    if (strRef) {
      nameFormula = elementText(xml, strRef, 'c:f');
      name = cacheOf(xml, strRef, 'c:strCache').values[0] ?? null;
    } else {
      name = elementText(xml, tx, 'c:v');
    }
  }

  const catRef = cat ? strRefOf(xml, cat, 'c:strRef') ?? strRefOf(xml, cat, 'c:numRef') : null;
  const categoryCacheName = catRef && directChildren(xml, catRef, new Set(['c:strCache']))[0] ? 'c:strCache' : 'c:numCache';
  const categoryCache = cacheOf(xml, catRef, categoryCacheName);

  const valRef = val ? strRefOf(xml, val, 'c:numRef') ?? strRefOf(xml, val, 'c:strRef') : null;
  const valueCacheName = valRef && directChildren(xml, valRef, new Set(['c:numCache']))[0] ? 'c:numCache' : 'c:strCache';
  const valueCache = cacheOf(xml, valRef, valueCacheName);

  return {
    seriesIndex,
    idx,
    order: Number(attrOf(orderElement?.openTag ?? '', 'val') ?? seriesIndex),
    name,
    nameFormula,
    categories: categoryCache.values,
    values: valueCache.values,
    categoryFormula: catRef ? elementText(xml, catRef, 'c:f') : null,
    valueFormula: valRef ? elementText(xml, valRef, 'c:f') : null,
    valueFormat: valueCache.formatCode,
  };
}

/** 차트 파트 하나를 읽는다. 읽기 전용이며 XML을 바꾸지 않는다. */
export function readChart(xml: string): ChartView {
  const root = chartRoot(xml);
  const type = chartTypeRange(xml);
  const { series } = seriesRanges(xml);
  const chart = root;
  let title: string | null = null;
  if (chart) {
    const titleRange = directChildren(xml, chart, new Set(['c:title']))[0];
    if (titleRange) {
      const richText = directChildren(xml, titleRange, new Set(['c:tx']))[0];
      const firstText = [...xml.slice(titleRange.start, titleRange.end).matchAll(/<a:t\b[^>]*>([^<]*)<\/a:t>/g)][0];
      if (firstText) title = decodeEntities(firstText[1] ?? '');
      else if (richText) {
        const strRef = strRefOf(xml, richText, 'c:strRef');
        if (strRef) title = cacheOf(xml, strRef, 'c:strCache').values[0] ?? null;
      }
    }
  }
  const chartSpace = findElement(xml, 'c:chartSpace');
  const externalData = chartSpace
    ? directChildren(xml, chartSpace, new Set(['c:externalData']))[0]
    : undefined;
  return {
    chartType: type ? type.name : null,
    chartTypeName: type ? type.name.replace(/^c:/, '') : null,
    title,
    hasLegend: chart ? directChildren(xml, chart, new Set(['c:legend'])).length > 0 : false,
    series: series.map((entry, index) => readSeries(xml, entry, index)),
    externalDataRelId: externalData ? attrOf(externalData.openTag, 'r:id') : null,
  };
}

function cacheInner(values: readonly string[], formatCode: string | null): string {
  const points = values
    .map((value, index) => `<c:pt idx="${index}"><c:v>${escapeXmlText(value)}</c:v></c:pt>`)
    .join('');
  return `${formatCode !== null ? `<c:formatCode>${escapeXmlText(formatCode)}</c:formatCode>` : ''}<c:ptCount val="${values.length}"/>${points}`;
}

/** `c:strRef`/`c:numRef` 안의 캐시를 새 값으로 바꾼다(수식·extLst 보존). */
function setCache(
  xml: string,
  ref: ElementRange | null,
  cacheName: 'c:strCache' | 'c:numCache',
  values: readonly string[],
  formatCode: string | null,
): string {
  if (!ref) return xml;
  const cache = directChildren(xml, ref, new Set([cacheName]))[0];
  if (cache) {
    return replaceElementInner(xml, cache, cacheInner(values, formatCode));
  }
  const extLst = directChildren(xml, ref, new Set(['c:extLst']))[0];
  const snippet = `<${cacheName}>${cacheInner(values, formatCode)}</${cacheName}>`;
  if (extLst) return xml.slice(0, extLst.start) + snippet + xml.slice(extLst.start);
  return xml.slice(0, ref.innerEnd) + snippet + xml.slice(ref.innerEnd);
}

export interface SetChartSeriesUpdate {
  name?: string | null;
  categories?: readonly string[];
  values?: readonly (number | string)[];
  valueFormat?: string;
}

export interface SetChartSeriesResult {
  xml: string;
  changed: boolean;
  previous: ChartSeriesView | null;
  seriesIndex: number;
}

function toNumberText(value: number | string): string {
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) {
      throw Object.assign(new Error(`차트 값이 유한수가 아니다: ${value}`), {
        code: 'UNSUPPORTED_VALUE',
        recoverable: true,
      });
    }
    return String(value);
  }
  const trimmed = value.trim();
  if (trimmed.length === 0 || !/^-?\d+(\.\d+)?([eE][+-]?\d+)?$/.test(trimmed)) {
    throw Object.assign(new Error(`차트 값이 수가 아니다: ${value}`), {
      code: 'UNSUPPORTED_VALUE',
      recoverable: true,
    });
  }
  return trimmed;
}

/**
 * 시리즈 하나의 캐시(이름·범주·값)를 바꾼다. `c:f` 수식과 임베디드 워크북은 그대로다.
 * 시리즈 배열 위치(`seriesIndex`)로 지목하며, 없으면 `TARGET_NOT_FOUND`.
 */
export function setChartSeries(
  xml: string,
  seriesIndex: number,
  update: SetChartSeriesUpdate,
): SetChartSeriesResult {
  const { series } = seriesRanges(xml);
  const target = series[seriesIndex];
  if (!target) {
    throw Object.assign(new Error(`차트에 시리즈 ${seriesIndex}번이 없다(총 ${series.length})`), {
      code: 'TARGET_NOT_FOUND',
      recoverable: true,
      details: { seriesIndex, seriesCount: series.length },
    });
  }
  const previous = readSeries(xml, target, seriesIndex);
  let next = xml;

  if (update.name !== undefined) {
    const tx = directChildren(next, target, new Set(['c:tx']))[0];
    const strRef = tx ? strRefOf(next, tx, 'c:strRef') : null;
    if (strRef) {
      next = setCache(next, strRef, 'c:strCache', [update.name ?? ''], null);
    } else if (tx) {
      const valueElement = findElement(next, 'c:v', tx.start);
      if (valueElement && valueElement.end <= tx.end) {
        next = replaceElementInner(next, valueElement, escapeXmlText(update.name ?? ''));
      }
    }
  }

  if (update.categories !== undefined) {
    const cat = directChildren(next, target, new Set(['c:cat']))[0];
    if (cat) {
      const strRef = strRefOf(next, cat, 'c:strRef');
      const numRef = strRef ? null : strRefOf(next, cat, 'c:numRef');
      const ref = strRef ?? numRef;
      if (ref) {
        const usesStr = strRef !== null;
        const cacheName = usesStr ? 'c:strCache' : 'c:numCache';
        next = setCache(next, ref, cacheName, update.categories, null);
      }
    }
  }

  if (update.values !== undefined) {
    const val = directChildren(next, target, new Set(['c:val']))[0];
    if (val) {
      const numRef = strRefOf(next, val, 'c:numRef');
      if (numRef) {
        const existing = cacheOf(next, numRef, 'c:numCache');
        next = setCache(
          next,
          numRef,
          'c:numCache',
          update.values.map((value) => toNumberText(value)),
          update.valueFormat ?? existing.formatCode,
        );
      }
    }
  }

  return { xml: next, changed: next !== xml, previous, seriesIndex };
}

/** 차트 제목 텍스트를 바꾼다. `null`이면 제목을 제거한다. */
export function setChartTitle(xml: string, title: string | null): { xml: string; changed: boolean; before: string | null } {
  const chart = chartRoot(xml);
  if (!chart) return { xml, changed: false, before: null };
  const before = readChart(xml).title;
  const titleRange = directChildren(xml, chart, new Set(['c:title']))[0];

  if (title === null) {
    if (!titleRange) return { xml, changed: false, before };
    return { xml: removeElement(xml, titleRange), changed: true, before };
  }

  if (titleRange) {
    const firstText = findElement(xml, 'a:t', titleRange.start);
    if (firstText && firstText.end <= titleRange.end) {
      const next = replaceElementInner(xml, firstText, escapeXmlText(title));
      return { xml: next, changed: next !== xml, before };
    }
    const tx = directChildren(xml, titleRange, new Set(['c:tx']))[0];
    const strRef = tx ? strRefOf(xml, tx, 'c:strRef') : null;
    if (strRef) {
      const next = setCache(xml, strRef, 'c:strCache', [title], null);
      return { xml: next, changed: next !== xml, before };
    }
    return { xml, changed: false, before };
  }

  const snippet =
    `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${escapeXmlText(title)}</a:t></a:r></a:p></c:rich></c:tx>` +
    `<c:overlay val="0"/></c:title>`;
  return { xml: xml.slice(0, chart.innerStart) + snippet + xml.slice(chart.innerStart), changed: true, before };
}

/** 차트 파트가 시리즈 지향 차트인지(파이처럼 카테고리 수 = 값 수인 경우 구분용). */
export function isPieLike(chartTypeName: string | null): boolean {
  return chartTypeName !== null && /pie|doughnut/i.test(chartTypeName);
}
