/**
 * `pptx.render.inspect` — 슬라이드 렌더 속성 조회 (R1.2 Contract v1.2.0, 결정 2).
 *
 * 읽기 전용(`mutates:false`)이다. 패키지 파트를 쓰지 않으며, 같은 리비전에서 반복 호출하면
 * 같은 값을 돌려준다(키 순서 고정, 슬라이드=`p:sldIdLst` 순, 도형=XML 문서 오프셋 순,
 * 문단·런=문서 순, 테마 파트=마스터 관계 순, 시간·난수 필드 없음).
 *
 * 미정의 값을 추정으로 채우지 않는다:
 *  - 테마 색을 해석할 수 없으면 `resolvedHex: null` + `unresolvedReason`.
 *  - OOXML 스펙 기본값(예: sz=1800)은 문서에 없으면 `null`로 둔다.
 *  - 지원하지 않는 색 변환·모드는 원문을 싣고 `resolvedHex: null`로 보고한다.
 */
import { parseObjectRef } from '@pkpilot0026/contracts';
import {
  decodeEntities,
  directChildren,
  findElement,
  iterTags,
  iterTagsFrom,
  MAX_RASTER_MEDIA_PART_BYTES,
  PackageError,
  rasterMimeTypeOf,
  readChart,
  resolveTarget,
  scanPptxShapes,
  type ElementRange,
  type OoxmlPackage,
  type ShapeGeometry,
  type ShapeRecord,
} from '@pkpilot0026/opc';

import {
  findPlaceholderMatch,
  resolvePlaceholderGeometryForRecord,
  type SlideSizeEmu,
} from './placeholder-geometry.js';

export type PptxRenderInclude =
  | 'theme'
  | 'transform'
  | 'fill'
  | 'line'
  | 'text'
  | 'table'
  | 'picture'
  | 'placeholder';

export interface PptxRenderInspectRequest {
  slideIndex?: number;
  shapeId?: string;
  ref?: string;
  include?: PptxRenderInclude[];
  limit?: number;
}

export interface PptxSlideRefLike {
  position: number;
  partName: string;
}

export interface ColorSpec {
  mode: 'srgb' | 'scheme' | 'sys' | 'prst' | 'scrgb' | 'hsl' | 'none';
  value?: string;
  scheme?: string;
  transform?: Record<string, number>;
  resolvedHex: string | null;
  resolution: 'direct' | 'theme' | 'none';
  unresolvedReason?:
    | 'themeColorMissing'
    | 'themePartMissing'
    | 'sysColorMissingLastClr'
    | 'transformUnsupported'
    | 'unmodeledMode';
}

export interface FillSpec {
  type: 'none' | 'solid' | 'gradient' | 'pattern' | 'picture' | 'group' | 'unmodeled';
  color?: ColorSpec;
  stops?: Array<{ position: number; color: ColorSpec }>;
  pattern?: { prst: string; fg: ColorSpec | null; bg: ColorSpec | null };
  relId?: string;
}

export interface LineSpec {
  width?: number;
  cap?: string;
  dash?: string;
  join?: string;
  fill?: FillSpec | null;
}

export interface FontTriple {
  latin: string | null;
  ea: string | null;
  cs: string | null;
}

export interface RunFormat {
  fontSizePt: number | null;
  fontFamily: FontTriple;
  bold: boolean | null;
  italic: boolean | null;
  underline: string | null;
  strike: string | null;
  color: ColorSpec | null;
  highlight: string | null;
  spacing: number | null;
  baseline: number | null;
  caps: string | null;
  fontResolution?: Partial<Record<'latin' | 'ea' | 'cs', string>>;
}

export interface TextRunView {
  index: number;
  text: string;
  kind: 'run' | 'field';
  fieldType?: string;
  format: RunFormat;
  hyperlink?: { relId: string; targetPartName: string | null } | null;
}

export interface TextParagraphView {
  index: number;
  text: string;
  alignment: string | null;
  level: number;
  marL: number | null;
  marR: number | null;
  indent: number | null;
  lineSpacing: { kind: 'pct' | 'pts'; value: number } | null;
  spaceBefore: { kind: 'pct' | 'pts'; value: number } | null;
  spaceAfter: { kind: 'pct' | 'pts'; value: number } | null;
  bullet: { kind: 'none' | 'char' | 'autoNum' | 'blip'; char?: string } | null;
  defaultRunFormat: RunFormat;
  runs: TextRunView[];
}

export interface TextBodyView {
  bodyPr: {
    anchor: string | null;
    anchorCx: number | null;
    anchorCy: number | null;
    insetL: number | null;
    insetT: number | null;
    insetR: number | null;
    insetB: number | null;
    wrap: string | null;
    vert: string | null;
    autofit: 'none' | 'normAutofit' | 'spAutoFit';
  };
  paragraphs: TextParagraphView[];
}

export interface TableCellRenderView {
  row: number;
  col: number;
  gridSpan: number;
  rowSpan: number;
  hMerge: boolean;
  vMerge: 'restart' | 'continue' | null;
  coveredBy: { row: number; col: number } | null;
  fill: FillSpec | null;
  text: TextBodyView | null;
}

export interface TableRenderView {
  rows: number;
  cols: number;
  gridColumns: number[];
  firstRow?: boolean;
  bandRow?: boolean;
  cells: TableCellRenderView[];
}

export interface TransformView {
  raw: { x: number; y: number; cx: number; cy: number; rotation: number; flipH: boolean; flipV: boolean } | null;
  resolved: {
    x: number;
    y: number;
    cx: number;
    cy: number;
    rotation: number;
    flipH: boolean;
    flipV: boolean;
    scaleX: number;
    scaleY: number;
  } | null;
  chain: Array<{
    groupShapeId: string;
    off: { x: number; y: number };
    ext: { cx: number; cy: number };
    chOff: { x: number; y: number };
    chExt: { cx: number; cy: number };
    rotation: number;
    flipH: boolean;
    flipV: boolean;
  }>;
  unresolvedReason?: 'degenerateGroupExtent';
}

export interface ChartRenderSeriesView {
  name: string | null;
  categories: string[];
  values: number[];
  rawValues: string[];
}

export interface ChartRenderView {
  partName: string;
  chartType: 'bar' | 'col' | 'line' | 'pie' | 'area' | 'doughnut' | 'scatter' | 'other';
  chartTypeName: string | null;
  grouping: string | null;
  title: string | null;
  hasLegend: boolean;
  series: ChartRenderSeriesView[];
}

export interface PptxRenderShapeView {
  slideIndex: number;
  partName: string;
  shapeId: string;
  index: number;
  name: string | null;
  description: string | null;
  elementKind: ShapeRecord['elementKind'];
  depth: number;
  parentShapeId: string | null;
  groupPath: string[];
  placeholder: { type: string; idx: number | null } | null;
  placeholderInheritance: {
    match: { layoutShapeId: string | null; masterShapeId: string | null } | null;
    sources: Record<string, string | null>;
  } | null;
  transform: TransformView | null;
  fill: FillSpec | null;
  line: LineSpec | null;
  text: TextBodyView | null;
  table: TableRenderView | null;
  chart?: ChartRenderView | null;
  picture: {
    relId: string;
    targetPartName: string | null;
    contentType: string | null;
    srcRect?: { l: number; t: number; r: number; b: number };
    placement: 'placed';
    /** R1.3 FINAL additive — 렌더 가능 여부와 래스터 MIME(png/jpeg/gif/bmp/webp). 바이트는 세션 `readMediaPart(targetPartName)`. */
    renderable?: boolean;
    rasterMimeType?: 'image/png' | 'image/jpeg' | 'image/gif' | 'image/bmp' | 'image/webp' | null;
    byteLength?: number | null;
    unsupportedReason?: 'missingPart' | 'nonRaster' | 'tooLarge';
  } | null;
  unsupported: Array<{ feature: string; detail?: string }>;
}

export interface PptxRenderInspectValue {
  format: 'pptx';
  units: 'emu';
  presentation: { slideSize: { cx: number; cy: number; type?: string } };
  theme: {
    parts: Array<{
      partName: string;
      masterPartName: string;
      colorScheme: Record<string, { mode: string; raw: string; resolvedHex: string | null; reason?: string }>;
      clrMap: Record<string, string>;
      fontScheme: { major: FontTriple; minor: FontTriple };
    }>;
  };
  slides: Array<{
    slideIndex: number;
    partName: string;
    layoutPartName: string | null;
    masterPartName: string | null;
    themePartName: string | null;
    background?: FillSpec | null;
    shapes: PptxRenderShapeView[];
  }>;
  truncated: boolean;
}

/* ── 공통 유틸 ──────────────────────────────────────────────────────── */

const SUPPORTED_TRANSFORMS = new Set([
  'lumMod',
  'lumOff',
  'tint',
  'shade',
  'satMod',
  'satOff',
  'alpha',
  'alphaMod',
  'alphaOff',
]);

function toNum(value: string | undefined): number | null {
  if (value === undefined) return null;
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : null;
}

function clamp01(value: number): number {
  return Math.min(1, Math.max(0, value));
}

function normalizeHex(hex: string): string | null {
  const clean = hex.replace(/^#/, '').trim();
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return null;
  return `#${clean.toUpperCase()}`;
}

function hexToRgb(hex: string): [number, number, number] {
  return [
    parseInt(hex.slice(1, 3), 16),
    parseInt(hex.slice(3, 5), 16),
    parseInt(hex.slice(5, 7), 16),
  ];
}

function rgbToHex(r: number, g: number, b: number): string {
  const part = (v: number) =>
    Math.max(0, Math.min(255, Math.round(v)))
      .toString(16)
      .padStart(2, '0')
      .toUpperCase();
  return `#${part(r)}${part(g)}${part(b)}`;
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const l = (max + min) / 2;
  if (max === min) return [0, 0, l];
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h: number;
  if (max === rn) h = (gn - bn) / d + (gn < bn ? 6 : 0);
  else if (max === gn) h = (bn - rn) / d + 2;
  else h = (rn - gn) / d + 4;
  return [h / 6, s, l];
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) return [l * 255, l * 255, l * 255];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const channel = (t: number) => {
    let v = t;
    if (v < 0) v += 1;
    if (v > 1) v -= 1;
    if (v < 1 / 6) return p + (q - p) * 6 * v;
    if (v < 1 / 2) return q;
    if (v < 2 / 3) return p + (q - p) * (2 / 3 - v) * 6;
    return p;
  };
  return [channel(h + 1 / 3) * 255, channel(h) * 255, channel(h - 1 / 3) * 255];
}

function applyColorTransforms(
  hex: string,
  transforms: Array<{ name: string; val: number }>,
): string | null {
  if (transforms.length === 0) return hex;
  for (const transform of transforms) {
    if (!SUPPORTED_TRANSFORMS.has(transform.name)) return null;
  }
  let [r, g, b] = hexToRgb(hex);
  for (const { name, val } of transforms) {
    if (name === 'alpha' || name === 'alphaMod' || name === 'alphaOff') continue;
    if (name === 'tint') {
      const t = val / 100000;
      r = r * t + 255 * (1 - t);
      g = g * t + 255 * (1 - t);
      b = b * t + 255 * (1 - t);
      continue;
    }
    if (name === 'shade') {
      const t = val / 100000;
      r *= t;
      g *= t;
      b *= t;
      continue;
    }
    const [h, s, l] = rgbToHsl(r, g, b);
    const factor = val / 100000;
    let nh = h;
    let ns = s;
    let nl = l;
    if (name === 'lumMod') nl = l * factor;
    else if (name === 'lumOff') nl = l + factor;
    else if (name === 'satMod') ns = s * factor;
    else if (name === 'satOff') ns = s + factor;
    [r, g, b] = hslToRgb(nh, clamp01(ns), clamp01(nl));
  }
  return rgbToHex(r, g, b);
}

interface ThemeContext {
  partName: string | null;
  colorScheme: Record<string, { mode: string; raw: string; resolvedHex: string | null; reason?: string }>;
  clrMap: Record<string, string>;
  fontScheme: { major: FontTriple; minor: FontTriple };
}

const DEFAULT_CLR_MAP: Record<string, string> = {
  bg1: 'lt1',
  tx1: 'dk1',
  bg2: 'dk2',
  tx2: 'lt2',
  accent1: 'accent1',
  accent2: 'accent2',
  accent3: 'accent3',
  accent4: 'accent4',
  accent5: 'accent5',
  accent6: 'accent6',
  hlink: 'hlink',
  folHlink: 'folHlink',
};

function emptyFontTriple(): FontTriple {
  return { latin: null, ea: null, cs: null };
}

function readFontTriple(xml: string, fontRange: ElementRange | null): FontTriple {
  const triple = emptyFontTriple();
  if (!fontRange) return triple;
  for (const child of directChildren(xml, fontRange)) {
    const face = child.openTag;
    const typeface = /\btypeface="([^"]*)"/.exec(face)?.[1];
    if (typeface === undefined) continue;
    if (child.name === 'a:latin') triple.latin = decodeEntities(typeface);
    else if (child.name === 'a:ea') triple.ea = decodeEntities(typeface);
    else if (child.name === 'a:cs') triple.cs = decodeEntities(typeface);
  }
  return triple;
}

function parseTheme(themeXml: string, partName: string, masterPartName: string, masterXml: string | null): ThemeContext & { view: PptxRenderInspectValue['theme']['parts'][number] } {
  const colorScheme: Record<string, { mode: string; raw: string; resolvedHex: string | null; reason?: string }> = {};
  const clrSchemeRange = findElement(themeXml, 'a:clrScheme');
  if (clrSchemeRange) {
    for (const slot of directChildren(themeXml, clrSchemeRange)) {
      const name = slot.name.replace(/^a:/, '');
      const colorChild = directChildren(themeXml, slot)[0];
      if (!colorChild) continue;
      const val = colorChild.attrs['val'] ?? '';
      const lastClr = colorChild.attrs['lastClr'] ?? '';
      let mode = colorChild.name.replace(/^a:/, '').replace(/Clr$/, '');
      if (mode === 'scheme') mode = 'scheme';
      let resolvedHex: string | null = null;
      let reason: string | undefined;
      if (mode === 'srgb') {
        resolvedHex = normalizeHex(val);
        if (resolvedHex === null) reason = 'unmodeledMode';
      } else if (mode === 'sys') {
        resolvedHex = lastClr === '' ? null : normalizeHex(lastClr);
        if (resolvedHex === null) reason = 'sysColorMissingLastClr';
      } else {
        reason = 'unmodeledMode';
      }
      colorScheme[name] = {
        mode,
        raw: val !== '' ? val : lastClr,
        resolvedHex,
        ...(reason === undefined ? {} : { reason }),
      };
    }
  }
  const clrMap: Record<string, string> = { ...DEFAULT_CLR_MAP };
  if (masterXml) {
    const mapRange = findElement(masterXml, 'p:clrMap');
    if (mapRange) {
      for (const match of mapRange.openTag.matchAll(/([A-Za-z0-9]+)="([^"]*)"/g)) {
        clrMap[match[1]!] = match[2]!;
      }
    }
  }
  const fontRange = findElement(themeXml, 'a:fontScheme');
  let major = emptyFontTriple();
  let minor = emptyFontTriple();
  if (fontRange) {
    for (const child of directChildren(themeXml, fontRange)) {
      if (child.name === 'a:majorFont') major = readFontTriple(themeXml, child);
      else if (child.name === 'a:minorFont') minor = readFontTriple(themeXml, child);
    }
  }
  const fontScheme = { major, minor };
  return {
    partName,
    colorScheme,
    clrMap,
    fontScheme,
    view: { partName, masterPartName, colorScheme, clrMap, fontScheme },
  };
}

function resolveFontToken(typeface: string | null, theme: ThemeContext | null): { value: string | null; reason?: string } {
  if (typeface === null) return { value: null };
  const match = /^\+(mj|mn)-(lt|ea|cs)$/.exec(typeface);
  if (!match) return { value: typeface };
  if (!theme || theme.partName === null) return { value: null, reason: 'themeFontMissing' };
  const group = match[1] === 'mj' ? theme.fontScheme.major : theme.fontScheme.minor;
  const field = match[2] === 'lt' ? 'latin' : match[2] === 'ea' ? 'ea' : 'cs';
  const value = group[field];
  return value === null ? { value: null, reason: 'themeFontMissing' } : { value };
}

function colorElementName(name: string): string | null {
  switch (name) {
    case 'a:srgbClr':
      return 'srgb';
    case 'a:schemeClr':
      return 'scheme';
    case 'a:sysClr':
      return 'sys';
    case 'a:prstClr':
      return 'prst';
    case 'a:scrgbClr':
      return 'scrgb';
    case 'a:hslClr':
      return 'hsl';
    default:
      return null;
  }
}

function parseColorElement(xml: string, colorRange: ElementRange, theme: ThemeContext | null): ColorSpec {
  const kind = colorElementName(colorRange.name) ?? 'none';
  if (kind === 'none') return { mode: 'none', resolvedHex: null, resolution: 'none' };
  const value = colorRange.attrs['val'] ?? colorRange.attrs['lastClr'] ?? '';
  if (kind === 'srgb' || kind === 'sys' || kind === 'prst' || kind === 'scrgb' || kind === 'hsl') {
    const transforms: Array<{ name: string; val: number }> = [];
    const transformMap: Record<string, number> = {};
    for (const child of directChildren(xml, colorRange)) {
      const short = child.name.replace(/^a:/, '');
      const val = toNum(child.attrs['val']);
      if (val === null) continue;
      transforms.push({ name: short, val });
      transformMap[short] = val;
    }
    const hasTransform = transforms.length > 0;
    if (kind === 'sys') {
      const lastClr = colorRange.attrs['lastClr'];
      if (lastClr === undefined) {
        return { mode: 'sys', value: colorRange.attrs['val'] ?? '', resolvedHex: null, resolution: 'none', unresolvedReason: 'sysColorMissingLastClr' };
      }
      const base = normalizeHex(lastClr);
      const hex = base === null ? null : applyColorTransforms(base, transforms);
      return {
        mode: 'sys',
        value: colorRange.attrs['val'] ?? lastClr,
        ...(hasTransform ? { transform: transformMap } : {}),
        resolvedHex: hex,
        resolution: hex === null ? 'none' : 'direct',
        ...(hex === null ? { unresolvedReason: 'transformUnsupported' as const } : {}),
      };
    }
    if (kind === 'srgb') {
      const base = normalizeHex(value);
      const hex = base === null ? null : applyColorTransforms(base, transforms);
      return {
        mode: 'srgb',
        value,
        ...(hasTransform ? { transform: transformMap } : {}),
        resolvedHex: hex,
        resolution: hex === null ? 'none' : 'direct',
        ...(hex === null ? { unresolvedReason: 'transformUnsupported' as const } : {}),
      };
    }
    // prst/scrgb/hsl — 해석하지 않고 원문만 싣는다(추정 대체 금지).
    return {
      mode: kind,
      value,
      ...(hasTransform ? { transform: transformMap } : {}),
      resolvedHex: null,
      resolution: 'none',
      unresolvedReason: 'unmodeledMode',
    };
  }
  // schemeClr
  const transforms: Array<{ name: string; val: number }> = [];
  const transformMap: Record<string, number> = {};
  for (const child of directChildren(xml, colorRange)) {
    const short = child.name.replace(/^a:/, '');
    const val = toNum(child.attrs['val']);
    if (val === null) continue;
    transforms.push({ name: short, val });
    transformMap[short] = val;
  }
  const hasTransform = transforms.length > 0;
  const base: ColorSpec = {
    mode: 'scheme',
    scheme: value,
    ...(hasTransform ? { transform: transformMap } : {}),
    resolvedHex: null,
    resolution: 'none',
  };
  if (!theme || theme.partName === null) return { ...base, unresolvedReason: 'themePartMissing' };
  const slot = theme.clrMap[value] ?? value;
  const entry = theme.colorScheme[slot];
  if (!entry) return { ...base, unresolvedReason: 'themeColorMissing' };
  if (entry.resolvedHex === null) {
    return { ...base, unresolvedReason: entry.reason === 'sysColorMissingLastClr' ? 'sysColorMissingLastClr' : 'unmodeledMode' };
  }
  const hex = applyColorTransforms(entry.resolvedHex, transforms);
  if (hex === null) return { ...base, unresolvedReason: 'transformUnsupported' };
  return { ...base, resolvedHex: hex, resolution: 'theme' };
}

function firstColorChild(xml: string, container: ElementRange): ElementRange | null {
  for (const child of directChildren(xml, container)) {
    if (colorElementName(child.name) !== null) return child;
  }
  return null;
}

const FILL_TAGS = new Set(['a:noFill', 'a:solidFill', 'a:gradFill', 'a:pattFill', 'a:blipFill']);

function parseFillFromChildren(xml: string, container: ElementRange, theme: ThemeContext | null, pkg: OoxmlPackage, partName: string): FillSpec | null {
  const children = directChildren(xml, container);
  const fillRange = children.find((child) => FILL_TAGS.has(child.name));
  if (!fillRange) return null;
  if (fillRange.name === 'a:noFill') return { type: 'none' };
  if (fillRange.name === 'a:solidFill') {
    const colorRange = firstColorChild(xml, fillRange);
    return {
      type: 'solid',
      ...(colorRange ? { color: parseColorElement(xml, colorRange, theme) } : {}),
    };
  }
  if (fillRange.name === 'a:gradFill') {
    const stops: Array<{ position: number; color: ColorSpec }> = [];
    for (const child of directChildren(xml, fillRange)) {
      if (child.name !== 'a:gsLst') continue;
      for (const gs of directChildren(xml, child)) {
        if (gs.name !== 'a:gs') continue;
        const colorRange = firstColorChild(xml, gs);
        if (!colorRange) continue;
        stops.push({
          position: Number(gs.attrs['pos'] ?? 0) / 1000,
          color: parseColorElement(xml, colorRange, theme),
        });
      }
    }
    return { type: 'gradient', stops };
  }
  if (fillRange.name === 'a:pattFill') {
    const fg = directChildren(xml, fillRange).find((child) => child.name === 'a:fgClr');
    const bg = directChildren(xml, fillRange).find((child) => child.name === 'a:bgClr');
    const fgColor = fg ? firstColorChild(xml, fg) : null;
    const bgColor = bg ? firstColorChild(xml, bg) : null;
    return {
      type: 'pattern',
      pattern: {
        prst: fillRange.attrs['prst'] ?? '',
        fg: fgColor ? parseColorElement(xml, fgColor, theme) : null,
        bg: bgColor ? parseColorElement(xml, bgColor, theme) : null,
      },
    };
  }
  // a:blipFill
  const blip = directChildren(xml, fillRange).find((child) => child.name === 'a:blip');
  const relId = blip?.attrs['r:embed'];
  if (relId !== undefined) {
    void pkg;
    void partName;
    return { type: 'picture', relId };
  }
  return { type: 'picture' };
}

function parseLine(xml: string, spPr: ElementRange | null, theme: ThemeContext | null, pkg: OoxmlPackage, partName: string): LineSpec | null {
  if (!spPr) return null;
  const children = directChildren(xml, spPr);
  const ln = children.find((child) => child.name === 'a:ln');
  if (!ln) return null;
  const width = toNum(ln.attrs['w']);
  const cap = ln.attrs['cap'];
  const spec: LineSpec = {};
  if (width !== null) spec.width = width;
  if (cap !== undefined) spec.cap = cap;
  for (const child of directChildren(xml, ln)) {
    if (child.name === 'a:prstDash') spec.dash = child.attrs['val'] ?? '';
    else if (child.name === 'a:round') spec.join = 'round';
    else if (child.name === 'a:bevel') spec.join = 'bevel';
    else if (child.name === 'a:miter') spec.join = 'miter';
  }
  const fill = parseFillFromChildren(xml, ln, theme, pkg, partName);
  spec.fill = fill;
  return spec;
}

/* ── 텍스트 ────────────────────────────────────────────────────────── */

function parseRunFormat(
  xml: string,
  rPr: ElementRange | null,
  theme: ThemeContext | null,
  partName: string,
  pkg: OoxmlPackage,
): RunFormat {
  const format: RunFormat = {
    fontSizePt: null,
    fontFamily: emptyFontTriple(),
    bold: null,
    italic: null,
    underline: null,
    strike: null,
    color: null,
    highlight: null,
    spacing: null,
    baseline: null,
    caps: null,
  };
  if (!rPr) return format;
  const boolAttr = (name: string): boolean | null => {
    const raw = rPr.attrs[name];
    if (raw === undefined) return null;
    if (raw === '1' || raw === 'true') return true;
    if (raw === '0' || raw === 'false') return false;
    return null;
  };
  const sz = toNum(rPr.attrs['sz']);
  if (sz !== null) format.fontSizePt = sz / 100;
  format.bold = boolAttr('b');
  format.italic = boolAttr('i');
  format.underline = rPr.attrs['u'] ?? null;
  format.strike = rPr.attrs['strike'] ?? null;
  format.spacing = toNum(rPr.attrs['spc']);
  format.baseline = toNum(rPr.attrs['baseline']);
  format.caps = rPr.attrs['cap'] ?? null;

  const resolution: Partial<Record<'latin' | 'ea' | 'cs', string>> = {};
  for (const child of directChildren(xml, rPr)) {
    if (child.name === 'a:solidFill') {
      const colorRange = firstColorChild(xml, child);
      if (colorRange) format.color = parseColorElement(xml, colorRange, theme);
    } else if (child.name === 'a:highlight') {
      const colorRange = firstColorChild(xml, child);
      if (colorRange) {
        format.highlight = colorRange.attrs['val'] ?? colorRange.attrs['lastClr'] ?? null;
      }
    } else if (child.name === 'a:latin' || child.name === 'a:ea' || child.name === 'a:cs') {
      const key = child.name === 'a:latin' ? 'latin' : child.name === 'a:ea' ? 'ea' : 'cs';
      const resolved = resolveFontToken(child.attrs['typeface'] ?? null, theme);
      format.fontFamily[key] = resolved.value;
      if (resolved.reason !== undefined) resolution[key] = resolved.reason;
    } else if (child.name === 'a:hlinkClick') {
      // 하이퍼링크는 런 뷰에서 따로 읽는다.
    }
  }
  if (Object.keys(resolution).length > 0) format.fontResolution = resolution;
  void partName;
  void pkg;
  return format;
}

function parseSpacing(xml: string, pPr: ElementRange, tag: string): { kind: 'pct' | 'pts'; value: number } | null {
  const child = directChildren(xml, pPr).find((candidate) => candidate.name === tag);
  if (!child) return null;
  for (const inner of directChildren(xml, child)) {
    if (inner.name === 'a:spcPct') {
      const val = toNum(inner.attrs['val']);
      return val === null ? null : { kind: 'pct', value: val };
    }
    if (inner.name === 'a:spcPts') {
      const val = toNum(inner.attrs['val']);
      return val === null ? null : { kind: 'pts', value: val };
    }
  }
  return null;
}

function parseTextBody(
  xml: string,
  txBody: ElementRange,
  theme: ThemeContext | null,
  partName: string,
  pkg: OoxmlPackage,
): { body: TextBodyView; nestedTable: boolean } {
  const children = directChildren(xml, txBody);
  const bodyPrRange = children.find((child) => child.name === 'a:bodyPr');
  let autofit: 'none' | 'normAutofit' | 'spAutoFit' = 'none';
  if (bodyPrRange) {
    for (const child of directChildren(xml, bodyPrRange)) {
      if (child.name === 'a:normAutofit') autofit = 'normAutofit';
      else if (child.name === 'a:spAutoFit') autofit = 'spAutoFit';
    }
  }
  const bp = bodyPrRange?.attrs ?? {};
  const body: TextBodyView = {
    bodyPr: {
      anchor: bp['anchor'] ?? null,
      anchorCx: toNum(bp['anchorCx']),
      anchorCy: toNum(bp['anchorCy']),
      insetL: toNum(bp['lIns']),
      insetT: toNum(bp['tIns']),
      insetR: toNum(bp['rIns']),
      insetB: toNum(bp['bIns']),
      wrap: bp['wrap'] ?? null,
      vert: bp['vert'] ?? null,
      autofit,
    },
    paragraphs: [],
  };
  let nestedTable = false;
  const paragraphRanges = children.filter((child) => child.name === 'a:p');
  for (let pIndex = 0; pIndex < paragraphRanges.length; pIndex += 1) {
    const paragraph = paragraphRanges[pIndex]!;
    const pChildren = directChildren(xml, paragraph);
    const pPr = pChildren.find((child) => child.name === 'a:pPr') ?? null;
    const defRPr = pPr ? directChildren(xml, pPr).find((child) => child.name === 'a:defRPr') ?? null : null;
    let bullet: TextParagraphView['bullet'] = null;
    if (pPr) {
      for (const child of directChildren(xml, pPr)) {
        if (child.name === 'a:buNone') bullet = { kind: 'none' };
        else if (child.name === 'a:buChar') bullet = { kind: 'char', char: child.attrs['char'] ?? '' };
        else if (child.name === 'a:buAutoNum') bullet = { kind: 'autoNum' };
        else if (child.name === 'a:buBlip') bullet = { kind: 'blip' };
      }
    }
    const runs: TextRunView[] = [];
    let runIndex = 0;
    for (const child of pChildren) {
      if (child.name !== 'a:r' && child.name !== 'a:fld') continue;
      const rChildren = directChildren(xml, child);
      const rPr = rChildren.find((candidate) => candidate.name === 'a:rPr') ?? null;
      const textRange = rChildren.find((candidate) => candidate.name === 'a:t');
      const runText = textRange ? xml.slice(textRange.innerStart, textRange.innerEnd) : '';
      const decoded = decodeEntities(runText);
      let hyperlink: { relId: string; targetPartName: string | null } | null = null;
      if (rPr) {
        const hlink = directChildren(xml, rPr).find((candidate) => candidate.name === 'a:hlinkClick');
        const relId = hlink?.attrs['r:id'];
        if (relId !== undefined) {
          const rel = pkg.relationshipsOf(partName).find((entry) => entry.id === relId);
          const target = rel ? resolveTarget(partName, rel) : null;
          hyperlink = { relId, targetPartName: target };
        }
      }
      runs.push({
        index: runIndex,
        text: decoded,
        kind: child.name === 'a:fld' ? 'field' : 'run',
        ...(child.name === 'a:fld' && child.attrs['type'] !== undefined ? { fieldType: child.attrs['type'] } : {}),
        format: parseRunFormat(xml, rPr, theme, partName, pkg),
        hyperlink,
      });
      runIndex += 1;
    }
    body.paragraphs.push({
      index: pIndex,
      text: runs.map((run) => run.text).join(''),
      alignment: pPr?.attrs['algn'] ?? null,
      level: pPr?.attrs['lvl'] !== undefined ? Number(pPr.attrs['lvl']) : 0,
      marL: pPr?.attrs['marL'] !== undefined ? Number(pPr.attrs['marL']) : null,
      marR: pPr?.attrs['marR'] !== undefined ? Number(pPr.attrs['marR']) : null,
      indent: pPr?.attrs['indent'] !== undefined ? Number(pPr.attrs['indent']) : null,
      lineSpacing: pPr ? parseSpacing(xml, pPr, 'a:lnSpc') : null,
      spaceBefore: pPr ? parseSpacing(xml, pPr, 'a:spcBef') : null,
      spaceAfter: pPr ? parseSpacing(xml, pPr, 'a:spcAft') : null,
      bullet,
      defaultRunFormat: parseRunFormat(xml, defRPr, theme, partName, pkg),
      runs,
    });
  }
  return { body, nestedTable };
}

/* ── 표 ────────────────────────────────────────────────────────────── */

function parseTable(
  xml: string,
  record: ShapeRecord,
  theme: ThemeContext | null,
  partName: string,
  pkg: OoxmlPackage,
  includeText: boolean,
): { table: TableRenderView; unsupported: Array<{ feature: string; detail?: string }> } {
  const range: ElementRange = {
    name: 'p:graphicFrame',
    start: record.start,
    end: record.end,
    innerStart: record.start,
    innerEnd: record.end,
    selfClosing: false,
    openTag: xml.slice(record.start, xml.indexOf('>', record.start) + 1),
    attrs: {},
  };
  const tbl = findElement(xml, 'a:tbl', record.start);
  const unsupported: Array<{ feature: string; detail?: string }> = [];
  if (!tbl || tbl.end > record.end) {
    return {
      table: { rows: 0, cols: 0, gridColumns: [], cells: [] },
      unsupported: [{ feature: 'table.unavailable' }],
    };
  }
  void range;
  const gridColumns: number[] = [];
  const tblGrid = directChildren(xml, tbl).find((child) => child.name === 'a:tblGrid');
  if (tblGrid) {
    for (const col of directChildren(xml, tblGrid)) {
      if (col.name === 'a:gridCol') gridColumns.push(Number(col.attrs['w'] ?? 0));
    }
  }
  const tblPr = directChildren(xml, tbl).find((child) => child.name === 'a:tblPr');
  const table: TableRenderView = {
    rows: 0,
    cols: 0,
    gridColumns,
    ...(tblPr?.attrs['firstRow'] !== undefined ? { firstRow: tblPr.attrs['firstRow'] === '1' || tblPr.attrs['firstRow'] === 'true' } : {}),
    ...(tblPr?.attrs['bandRow'] !== undefined ? { bandRow: tblPr.attrs['bandRow'] === '1' || tblPr.attrs['bandRow'] === 'true' } : {}),
    cells: [],
  };
  const rowRanges = directChildren(xml, tbl).filter((child) => child.name === 'a:tr');
  table.rows = rowRanges.length;
  // 병합 커버리지 그리드: covered[row][col] = 원점 좌표.
  const covered: Array<Array<{ row: number; col: number } | null>> = [];
  const ensureRow = (row: number) => {
    while (covered.length <= row) covered.push([]);
    return covered[row]!;
  };
  for (let r = 0; r < rowRanges.length; r += 1) {
    const rowRange = rowRanges[r]!;
    const cellRanges = directChildren(xml, rowRange).filter((child) => child.name === 'a:tc');
    if (cellRanges.length > table.cols) table.cols = cellRanges.length;
    const slots = ensureRow(r);
    for (let col = 0; col < cellRanges.length; col += 1) {
      const tc = cellRanges[col]!;
      const gridSpan = Math.max(1, Number(tc.attrs['gridSpan'] ?? 1) || 1);
      const rowSpan = Math.max(1, Number(tc.attrs['rowSpan'] ?? 1) || 1);
      const hMerge = tc.attrs['hMerge'] === '1' || tc.attrs['hMerge'] === 'true';
      const vMergeRaw = tc.attrs['vMerge'];
      const vMerge: 'restart' | 'continue' | null =
        vMergeRaw === '1' || vMergeRaw === 'true'
          ? 'continue'
          : vMergeRaw === 'restart'
            ? 'restart'
            : vMergeRaw === 'continue'
              ? 'continue'
              : null;
      const isCovered = hMerge || vMerge === 'continue' || (slots[col] !== undefined && slots[col] !== null);
      let origin: { row: number; col: number } | null = null;
      if (isCovered) {
        if (slots[col]) origin = slots[col]!;
        else if (hMerge && col > 0 && slots[col - 1]) origin = slots[col - 1]!;
        else if (vMerge === 'continue' && r > 0 && covered[r - 1]?.[col]) origin = covered[r - 1]![col]!;
        else if (hMerge && col > 0) origin = { row: r, col: col - 1 };
        else if (vMerge === 'continue' && r > 0) origin = { row: r - 1, col };
      }
      const tcPr = directChildren(xml, tc).find((child) => child.name === 'a:tcPr');
      const fill = tcPr ? parseFillFromChildren(xml, tcPr, theme, pkg, partName) : null;
      let text: TextBodyView | null = null;
      if (includeText) {
        const txBody = directChildren(xml, tc).find((child) => child.name === 'a:txBody');
        if (txBody) {
          const parsed = parseTextBody(xml, txBody, theme, partName, pkg);
          text = parsed.body;
          const hasNested = (() => {
            for (const tag of iterTagsFrom(xml, txBody.start)) {
              if (tag.start >= txBody.end) break;
              if (!tag.isClose && tag.name === 'a:tbl') return true;
            }
            return false;
          })();
          if (hasNested) {
            unsupported.push({ feature: 'table.nested' });
            text = null;
          }
        }
      }
      table.cells.push({
        row: r,
        col,
        gridSpan,
        rowSpan,
        hMerge,
        vMerge,
        coveredBy: isCovered ? origin ?? { row: r, col: Math.max(0, col - 1) } : null,
        fill,
        text,
      });
      if (!isCovered) {
        for (let dr = 0; dr < rowSpan; dr += 1) {
          const target = ensureRow(r + dr);
          for (let dc = 0; dc < gridSpan; dc += 1) {
            if (dr === 0 && dc === 0) target[col] = { row: r, col };
            else target[col + dc] = { row: r, col };
          }
        }
      }
    }
  }
  if (table.cols === 0) table.cols = gridColumns.length > 0 ? gridColumns.length : 0;
  return { table, unsupported };
}

/* ── 그룹 좌표 변환 ────────────────────────────────────────────────── */

interface GroupFrame {
  groupShapeId: string;
  off: { x: number; y: number };
  ext: { cx: number; cy: number };
  chOff: { x: number; y: number };
  chExt: { cx: number; cy: number };
  rotation: number;
  flipH: boolean;
  flipV: boolean;
}

function groupFrameOf(xml: string, record: ShapeRecord): GroupFrame {
  const xfrm = findElement(xml, 'a:xfrm', record.start);
  if (!xfrm || xfrm.end > record.end) {
    return {
      groupShapeId: record.shapeId ?? '',
      off: { x: 0, y: 0 },
      ext: { cx: 0, cy: 0 },
      chOff: { x: 0, y: 0 },
      chExt: { cx: 0, cy: 0 },
      rotation: 0,
      flipH: false,
      flipV: false,
    };
  }
  const off = { x: 0, y: 0 };
  const ext = { cx: 0, cy: 0 };
  let chOff: { x: number; y: number } | null = null;
  let chExt: { cx: number; cy: number } | null = null;
  for (const child of directChildren(xml, xfrm)) {
    if (child.name === 'a:off') {
      off.x = Number(child.attrs['x'] ?? 0);
      off.y = Number(child.attrs['y'] ?? 0);
    } else if (child.name === 'a:ext') {
      ext.cx = Number(child.attrs['cx'] ?? 0);
      ext.cy = Number(child.attrs['cy'] ?? 0);
    } else if (child.name === 'a:chOff') {
      chOff = { x: Number(child.attrs['x'] ?? 0), y: Number(child.attrs['y'] ?? 0) };
    } else if (child.name === 'a:chExt') {
      chExt = { cx: Number(child.attrs['cx'] ?? 0), cy: Number(child.attrs['cy'] ?? 0) };
    }
  }
  const rotation = Number(xfrm.attrs['rot'] ?? 0) / 60000;
  return {
    groupShapeId: record.shapeId ?? '',
    off,
    ext,
    chOff: chOff ?? { ...off },
    chExt: chExt ?? { ...ext },
    rotation: Number.isFinite(rotation) ? rotation : 0,
    flipH: xfrm.attrs['flipH'] === '1' || xfrm.attrs['flipH'] === 'true',
    flipV: xfrm.attrs['flipV'] === '1' || xfrm.attrs['flipV'] === 'true',
  };
}

function normalizeDegrees(value: number): number {
  let v = value % 360;
  if (v > 180) v -= 360;
  if (v <= -180) v += 360;
  if (Object.is(v, -0)) v = 0;
  return v;
}

function computeTransform(
  xml: string,
  record: ShapeRecord,
  chainRecords: ShapeRecord[],
  inheritedGeometry: ShapeGeometry | null = null,
): TransformView {
  const raw = record.geometry
    ? {
        x: record.geometry.x,
        y: record.geometry.y,
        cx: record.geometry.cx,
        cy: record.geometry.cy,
        rotation: record.geometry.rotation,
        flipH: record.geometry.flipH,
        flipV: record.geometry.flipV,
      }
    : null;
  const effective = raw
    ?? (inheritedGeometry
      ? {
          x: inheritedGeometry.x,
          y: inheritedGeometry.y,
          cx: inheritedGeometry.cx,
          cy: inheritedGeometry.cy,
          rotation: inheritedGeometry.rotation,
          flipH: inheritedGeometry.flipH,
          flipV: inheritedGeometry.flipV,
        }
      : null);
  const chain: GroupFrame[] = chainRecords.map((groupRecord) => groupFrameOf(xml, groupRecord));
  if (!effective) {
    return { raw: null, resolved: null, chain };
  }
  // 해석은 안쪽 그룹부터 바깥 그룹으로 반복한다(계약 §5.1).
  let centerX = effective.x + effective.cx / 2;
  let centerY = effective.y + effective.cy / 2;
  let width = effective.cx;
  let height = effective.cy;
  let rotation = effective.rotation;
  let flipH = effective.flipH;
  let flipV = effective.flipV;
  let scaleX = 1;
  let scaleY = 1;
  for (let i = chain.length - 1; i >= 0; i -= 1) {
    const group = chain[i]!;
    if (group.chExt.cx === 0 || group.chExt.cy === 0) {
      return { raw, resolved: null, chain, unresolvedReason: 'degenerateGroupExtent' };
    }
    const sx = group.ext.cx / group.chExt.cx;
    const sy = group.ext.cy / group.chExt.cy;
    let px = group.off.x + (centerX - group.chOff.x) * sx;
    let py = group.off.y + (centerY - group.chOff.y) * sy;
    if (group.flipH) px = group.off.x + group.ext.cx - (px - group.off.x);
    if (group.flipV) py = group.off.y + group.ext.cy - (py - group.off.y);
    if (group.rotation !== 0) {
      const cx = group.off.x + group.ext.cx / 2;
      const cy = group.off.y + group.ext.cy / 2;
      const rad = (group.rotation * Math.PI) / 180;
      const dx = px - cx;
      const dy = py - cy;
      px = cx + dx * Math.cos(rad) - dy * Math.sin(rad);
      py = cy + dx * Math.sin(rad) + dy * Math.cos(rad);
    }
    centerX = px;
    centerY = py;
    width *= Math.abs(sx);
    height *= Math.abs(sy);
    // 회전·flip 합성: flipH⊕flipV이면 회전 방향 부호를 반전, flip은 XOR.
    const flipParity = group.flipH !== group.flipV;
    rotation += flipParity ? -group.rotation : group.rotation;
    flipH = flipH !== group.flipH;
    flipV = flipV !== group.flipV;
    scaleX *= sx;
    scaleY *= sy;
  }
  return {
    raw,
    resolved: {
      x: centerX - width / 2,
      y: centerY - height / 2,
      cx: width,
      cy: height,
      rotation: normalizeDegrees(rotation),
      flipH,
      flipV,
      scaleX,
      scaleY,
    },
    chain,
  };
}

/* ── placeholder 상속 출처 ─────────────────────────────────────────── */

function ownPropertyHas(xml: string, record: ShapeRecord, predicate: (xml: string, spPr: ElementRange) => boolean): boolean {
  const spPr = (() => {
    for (const name of ['p:spPr', 'p:grpSpPr']) {
      const found = findElement(xml, name, record.start);
      if (found && found.end <= record.end) return found;
    }
    return null;
  })();
  if (!spPr) return false;
  return predicate(xml, spPr);
}

function hasOwnGeometry(xml: string, record: ShapeRecord): boolean {
  const xfrm = findElement(xml, 'a:xfrm', record.start);
  return xfrm !== null && xfrm.end <= record.end && record.geometry !== null;
}

function hasOwnFill(xml: string, record: ShapeRecord): boolean {
  return ownPropertyHas(xml, record, (source, spPr) =>
    directChildren(source, spPr).some((child) => FILL_TAGS.has(child.name)),
  );
}

function hasOwnLine(xml: string, record: ShapeRecord): boolean {
  return ownPropertyHas(xml, record, (source, spPr) =>
    directChildren(source, spPr).some((child) => child.name === 'a:ln'),
  );
}

function hasOwnParagraphStyle(xml: string, record: ShapeRecord): boolean {
  const txBody = findElement(xml, 'p:txBody', record.start);
  if (!txBody || txBody.end > record.end) return false;
  for (const tag of iterTagsFrom(xml, txBody.start)) {
    if (tag.start >= txBody.end) break;
    if (!tag.isClose && tag.name === 'a:pPr') {
      for (const attr of ['algn', 'marL', 'marR', 'indent', 'lvl']) {
        if (tag.attrs[attr] !== undefined) return true;
      }
    }
  }
  return false;
}

function hasOwnRunStyle(xml: string, record: ShapeRecord): boolean {
  const txBody = findElement(xml, 'p:txBody', record.start);
  if (!txBody || txBody.end > record.end) return false;
  for (const tag of iterTagsFrom(xml, txBody.start)) {
    if (tag.start >= txBody.end) break;
    if (tag.isClose) continue;
    if (tag.name === 'a:rPr') {
      for (const attr of ['sz', 'b', 'i', 'u', 'strike', 'spc', 'baseline', 'cap']) {
        if (tag.attrs[attr] !== undefined) return true;
      }
      return true;
    }
  }
  return false;
}

function parseBackgroundFromXml(
  xml: string,
  theme: ThemeContext | null,
  pkg: OoxmlPackage,
  partName: string,
): FillSpec | null {
  if (xml === '') return null;
  const cSld = findElement(xml, 'p:cSld');
  if (!cSld) return null;
  const bg = directChildren(xml, cSld).find((child) => child.name === 'p:bg');
  if (!bg) return null;
  const bgChildren = directChildren(xml, bg);
  const bgPr = bgChildren.find((child) => child.name === 'p:bgPr');
  if (bgPr) {
    return parseFillFromChildren(xml, bgPr, theme, pkg, partName);
  }
  const bgRef = bgChildren.find((child) => child.name === 'p:bgRef');
  if (bgRef) {
    const colorRange = firstColorChild(xml, bgRef);
    if (colorRange) {
      return {
        type: 'solid',
        color: parseColorElement(xml, colorRange, theme),
      };
    }
  }
  return null;
}

function parseSlideBackground(
  slideXml: string,
  slidePartName: string,
  layoutXml: string,
  layoutPartName: string | null,
  masterXml: string,
  masterPartName: string | null,
  theme: ThemeContext | null,
  pkg: OoxmlPackage,
): FillSpec | null {
  const fromSlide = parseBackgroundFromXml(slideXml, theme, pkg, slidePartName);
  if (fromSlide !== null) return fromSlide;
  if (layoutPartName !== null) {
    const fromLayout = parseBackgroundFromXml(layoutXml, theme, pkg, layoutPartName);
    if (fromLayout !== null) return fromLayout;
  }
  if (masterPartName !== null) {
    const fromMaster = parseBackgroundFromXml(masterXml, theme, pkg, masterPartName);
    if (fromMaster !== null) return fromMaster;
  }
  return null;
}

function readLiteralCache(xml: string, container: ElementRange, litTag: 'c:strLit' | 'c:numLit'): string[] {
  const lit = directChildren(xml, container).find((child) => child.name === litTag);
  if (!lit) return [];
  const points: Array<{ index: number; value: string }> = [];
  for (const pt of directChildren(xml, lit)) {
    if (pt.name !== 'c:pt') continue;
    const idx = Number(pt.attrs['idx'] ?? points.length);
    const v = directChildren(xml, pt).find((child) => child.name === 'c:v');
    const value = v ? decodeEntities(xml.slice(v.innerStart, v.innerEnd)) : '';
    points.push({ index: Number.isFinite(idx) ? idx : points.length, value });
  }
  const size = Math.max(0, ...points.map((pt) => pt.index + 1));
  const out = new Array<string>(size).fill('');
  for (const pt of points) out[pt.index] = pt.value;
  return out;
}

function classifyChartType(chartTypeName: string | null, chartXml: string): ChartRenderView['chartType'] {
  const name = chartTypeName ?? '';
  if (name === 'c:barChart' || name === 'c:bar3DChart') {
    const barDirMatch = /<c:barDir\b[^>]*\bval="([^"]+)"/.exec(chartXml);
    return barDirMatch?.[1] === 'bar' ? 'bar' : 'col';
  }
  if (name === 'c:lineChart' || name === 'c:line3DChart') return 'line';
  if (name === 'c:pieChart' || name === 'c:pie3DChart' || name === 'c:ofPieChart') return 'pie';
  if (name === 'c:doughnutChart') return 'doughnut';
  if (name === 'c:areaChart' || name === 'c:area3DChart') return 'area';
  if (name === 'c:scatterChart' || name === 'c:bubbleChart') return 'scatter';
  return 'other';
}

function parseEmbeddedChart(
  pkg: OoxmlPackage,
  slidePartName: string,
  slideXml: string,
  record: ShapeRecord,
): ChartRenderView | null {
  const raw = slideXml.slice(record.start, record.end);
  const relMatch = /<c:chart\b[^>]*\br:id="([^"]+)"/.exec(raw);
  const relId = relMatch?.[1];
  if (!relId) return null;
  const rel = pkg.relationshipsOf(slidePartName).find((candidate) => candidate.id === relId);
  const target = rel ? resolveTarget(slidePartName, rel) : null;
  if (!target || !pkg.has(target)) return null;
  const chartXml = pkg.xml(target);
  const parsed = readChart(chartXml);
  const grouping = /<c:grouping\b[^>]*\bval="([^"]+)"/.exec(chartXml)?.[1] ?? null;

  // c:strLit / c:numLit 폴백 (캐시가 아닌 리터럴 데이터 차트 지원)
  const plotArea = findElement(chartXml, 'c:plotArea');
  const chartTypeRange = plotArea && parsed.chartTypeName
    ? directChildren(chartXml, plotArea).find((child) => child.name === parsed.chartTypeName)
    : undefined;
  const rawSeriesRanges = chartTypeRange
    ? directChildren(chartXml, chartTypeRange).filter((child) => child.name === 'c:ser')
    : [];

  const series: ChartRenderSeriesView[] = parsed.series.map((ser, idx) => {
    let categories = ser.categories;
    let rawValues = ser.values;
    const serRange = rawSeriesRanges[idx];
    if (serRange) {
      if (categories.length === 0) {
        const cat = directChildren(chartXml, serRange).find((child) => child.name === 'c:cat');
        if (cat) {
          categories = readLiteralCache(chartXml, cat, 'c:strLit');
          if (categories.length === 0) categories = readLiteralCache(chartXml, cat, 'c:numLit');
        }
      }
      if (rawValues.length === 0) {
        const val = directChildren(chartXml, serRange).find((child) => child.name === 'c:val');
        if (val) rawValues = readLiteralCache(chartXml, val, 'c:numLit');
      }
    }
    const values = rawValues.map((v) => {
      const n = Number(v);
      return Number.isFinite(n) ? n : 0;
    });
    return {
      name: ser.name,
      categories,
      values,
      rawValues,
    };
  });

  return {
    partName: target,
    chartType: classifyChartType(parsed.chartTypeName, chartXml),
    chartTypeName: parsed.chartTypeName,
    grouping,
    title: parsed.title,
    hasLegend: parsed.hasLegend,
    series,
  };
}

function findPlaceholder(shapes: ShapeRecord[], type: string, idx: number | null): ShapeRecord | null {
  return findPlaceholderMatch(shapes, type, idx);
}

function matchStyleSource(
  type: string,
  hasOwn: boolean,
  slot: 'layout' | 'master',
  layoutHas: boolean,
  masterHas: boolean,
  masterStyles: { hasTitle: boolean; hasBody: boolean; hasOther: boolean },
  hasPresentationDefault: boolean,
): string | null {
  if (hasOwn) return 'shape';
  if (slot === 'layout' && layoutHas) return 'layout-placeholder';
  if (slot === 'master' && masterHas) return 'master-placeholder';
  if (slot === 'layout' && masterHas) return 'master-placeholder';
  if (type === 'title' || type === 'ctrTitle') {
    if (masterStyles.hasTitle) return 'master-title-style';
  } else if (type === 'body' || type === 'subTitle' || type === 'obj') {
    if (masterStyles.hasBody) return 'master-body-style';
  } else if (masterStyles.hasOther) {
    return 'master-other-style';
  }
  if (hasPresentationDefault) return 'presentation-default-text-style';
  return null;
}

/* ── 메인 ──────────────────────────────────────────────────────────── */

export function pptxRenderInspect(
  pkg: OoxmlPackage,
  slides: PptxSlideRefLike[],
  request: PptxRenderInspectRequest,
): PptxRenderInspectValue {
  const include = request.include ? new Set<PptxRenderInclude>(request.include) : null;
  const wants = (section: PptxRenderInclude): boolean => include === null || include.has(section);
  const limit = request.limit ?? Number.MAX_SAFE_INTEGER;

  /* target 해석 — 없는 조합은 INVALID_REQUEST, 없는 대상은 TARGET_NOT_FOUND / AMBIGUOUS_TARGET */
  let targetSlideIndex: number | undefined = request.slideIndex;
  let targetShapeId: string | undefined = request.shapeId;
  if (request.ref !== undefined) {
    if (request.slideIndex !== undefined || request.shapeId !== undefined) {
      throw new PackageError('INVALID_REQUEST', 'ref와 slideIndex/shapeId를 함께 지정할 수 없다');
    }
    const parsed = parseObjectRef(request.ref);
    if (!parsed || parsed.format !== 'pptx') {
      throw new PackageError('INVALID_REQUEST', `참조 형식이 아니다: ${request.ref}`);
    }
    const slide = slides.find((candidate) => candidate.partName === parsed.partName);
    if (!slide) {
      throw new PackageError('TARGET_NOT_FOUND', `${parsed.partName} 슬라이드가 이 문서에 없다`, {
        partName: parsed.partName,
        details: { ref: request.ref },
      });
    }
    targetSlideIndex = slide.position;
    targetShapeId = String(parsed.locator['shapeId'] ?? '');
    if (targetShapeId.length === 0) {
      throw new PackageError('INVALID_REQUEST', '참조에 shapeId가 없다', { details: { ref: request.ref } });
    }
  } else if (request.shapeId !== undefined && request.slideIndex === undefined) {
    throw new PackageError('INVALID_REQUEST', 'shapeId는 slideIndex와 함께 지정해야 한다');
  } else if (request.slideIndex === undefined && request.shapeId !== undefined) {
    throw new PackageError('INVALID_REQUEST', 'slideIndex+shapeId 또는 ref가 필요하다');
  }

  const selectedSlides = targetSlideIndex !== undefined
    ? (() => {
        const slide = slides.find((candidate) => candidate.position === targetSlideIndex);
        if (!slide) {
          throw new PackageError('TARGET_NOT_FOUND', `${targetSlideIndex}번 슬라이드가 없다`, {
            details: { slideIndex: targetSlideIndex },
          });
        }
        return [slide];
      })()
    : slides;

  /* 프레젠테이션 크기 */
  const presentationXml = pkg.xml('ppt/presentation.xml');
  const sldSz = findElement(presentationXml, 'p:sldSz');
  const presentation = {
    slideSize: {
      cx: Number(sldSz?.attrs['cx'] ?? 0),
      cy: Number(sldSz?.attrs['cy'] ?? 0),
      ...(sldSz?.attrs['type'] !== undefined ? { type: sldSz.attrs['type'] } : {}),
    },
  };

  /* 테마 — 마스터 관계 순 */
  const masterParts = pkg.relatedTargets('ppt/presentation.xml', 'slideMaster');
  const themeContexts = new Map<string, ThemeContext>();
  const themeViews: PptxRenderInspectValue['theme']['parts'] = [];
  const masterOfTheme = new Map<string, string>();
  const mastersOfLayout = new Map<string, { masterPartName: string; themePartName: string | null }>();
  for (const masterPart of masterParts) {
    const themePart = pkg.relatedTargets(masterPart, 'theme')[0] ?? null;
    const themeXml = themePart !== null && pkg.has(themePart) ? pkg.xml(themePart) : '';
    const masterXml = pkg.has(masterPart) ? pkg.xml(masterPart) : '';
    const parsed = parseTheme(themeXml, themePart ?? '', masterPart, masterXml);
    if (themePart !== null) {
      themeContexts.set(themePart, parsed);
      if (!masterOfTheme.has(themePart)) masterOfTheme.set(themePart, masterPart);
      if (wants('theme')) themeViews.push(parsed.view);
    }
    for (const layoutPart of pkg.relatedTargets(masterPart, 'slideLayout')) {
      mastersOfLayout.set(layoutPart, { masterPartName: masterPart, themePartName: themePart });
    }
  }
  const presentationDefaultTextStyle = (() => {
    const def = findElement(presentationXml, 'p:defaultTextStyle');
    return def !== null;
  })();

  /* 마스터 txStyles 존재 여부 */
  const masterTxStyles = new Map<string, { hasTitle: boolean; hasBody: boolean; hasOther: boolean }>();
  for (const masterPart of masterParts) {
    const masterXml = pkg.has(masterPart) ? pkg.xml(masterPart) : '';
    const txStyles = findElement(masterXml, 'p:txStyles');
    const hasTitle = txStyles !== null && findElement(masterXml, 'p:titleStyle', txStyles.start) !== null;
    const bodyStyle = txStyles !== null ? findElement(masterXml, 'p:bodyStyle', txStyles.start) : null;
    const otherStyle = txStyles !== null ? findElement(masterXml, 'p:otherStyle', txStyles.start) : null;
    masterTxStyles.set(masterPart, {
      hasTitle,
      hasBody: bodyStyle !== null && bodyStyle.end <= txStyles!.end,
      hasOther: otherStyle !== null && otherStyle.end <= txStyles!.end,
    });
  }

  const renderedSlides: PptxRenderInspectValue['slides'] = [];
  let truncated = false;

  for (const slide of selectedSlides) {
    if (truncated) break;
    const slideXml = pkg.xml(slide.partName);
    const layoutPartName = pkg.relationshipsOf(slide.partName).find((rel) => rel.type.endsWith('/slideLayout'))
      ? resolveTarget(slide.partName, pkg.relationshipsOf(slide.partName).find((rel) => rel.type.endsWith('/slideLayout'))!)
      : null;
    const layoutInfo = layoutPartName !== null ? mastersOfLayout.get(layoutPartName) ?? null : null;
    const masterPartName = layoutInfo?.masterPartName ?? null;
    const themePartName = layoutInfo?.themePartName ?? null;
    const theme = themePartName !== null ? themeContexts.get(themePartName) ?? null : null;

    const layoutXml = layoutPartName !== null && pkg.has(layoutPartName) ? pkg.xml(layoutPartName) : '';
    const layoutPlaceholders = layoutXml !== '' ? scanPptxShapes(layoutXml, layoutPartName!).filter((shape) => shape.placeholderType !== null) : [];
    const masterXml = masterPartName !== null && pkg.has(masterPartName) ? pkg.xml(masterPartName) : '';
    const masterPlaceholders = masterXml !== '' ? scanPptxShapes(masterXml, masterPartName!).filter((shape) => shape.placeholderType !== null) : [];

    const records = scanPptxShapes(slideXml, slide.partName);
    let candidates = records;
    if (targetShapeId !== undefined) {
      const matches = records.filter((record) => record.shapeId === targetShapeId);
      if (matches.length === 0) {
        throw new PackageError('TARGET_NOT_FOUND', `슬라이드 ${slide.position}에 shapeId=${targetShapeId} 도형이 없다`, {
          partName: slide.partName,
          details: { slideIndex: slide.position, shapeId: targetShapeId },
        });
      }
      if (matches.length > 1) {
        throw new PackageError('AMBIGUOUS_TARGET', `shapeId=${targetShapeId} 도형이 ${matches.length}개다`, {
          partName: slide.partName,
        });
      }
      candidates = matches;
    }

    const shapeViews: PptxRenderShapeView[] = [];
    // 그룹 경로 추적: record.depth에 맞춰 스택을 유지한다.
    const groupStack: ShapeRecord[] = [];
    const groupById = new Map<number, ShapeRecord>();
    for (const record of records) groupById.set(record.start, record);

    for (const record of candidates) {
      if (shapeViews.length >= limit) {
        truncated = true;
        break;
      }
      // 후보가 부분(shapeId 지정)이면 조상 체인을 records에서 찾는다.
      const ancestors: ShapeRecord[] = [];
      if (targetShapeId !== undefined) {
        let parentId = record.parentShapeId;
        while (parentId !== null) {
          const parent = records.find((candidate) => candidate.shapeId === parentId && candidate.elementKind === 'group' && candidate.start < record.start && candidate.end >= record.end);
          if (!parent) break;
          ancestors.unshift(parent);
          parentId = parent.parentShapeId;
        }
      } else {
        while (groupStack.length > record.depth) groupStack.pop();
        ancestors.push(...groupStack);
      }
      const groupPath = ancestors.map((group) => group.shapeId ?? '');

      const slideSize: SlideSizeEmu = {
        cx: presentation.slideSize.cx,
        cy: presentation.slideSize.cy,
      };
      const inheritedGeom =
        record.geometry === null && record.placeholderType !== null
          ? resolvePlaceholderGeometryForRecord(record, layoutPlaceholders, masterPlaceholders, slideSize)?.geometry ?? null
          : null;

      const base: PptxRenderShapeView = {
        slideIndex: slide.position,
        partName: slide.partName,
        shapeId: record.shapeId ?? '',
        index: record.index,
        name: record.name,
        description: record.description,
        elementKind: record.elementKind,
        depth: record.depth,
        parentShapeId: record.parentShapeId,
        groupPath,
        placeholder: record.placeholderType !== null
          ? { type: record.placeholderType, idx: record.placeholderIndex === null ? null : Number(record.placeholderIndex) }
          : null,
        placeholderInheritance: null,
        transform: wants('transform') ? computeTransform(slideXml, record, ancestors, inheritedGeom) : null,
        fill: null,
        line: null,
        text: null,
        table: null,
        picture: null,
        unsupported: [],
      };

      if (wants('placeholder') && record.placeholderType !== null) {
        const layoutMatch = findPlaceholder(layoutPlaceholders, record.placeholderType, record.placeholderIndex === null ? null : Number(record.placeholderIndex));
        const masterMatch = findPlaceholder(masterPlaceholders, record.placeholderType, record.placeholderIndex === null ? null : Number(record.placeholderIndex));
        const layoutOwnFill = layoutMatch ? hasOwnFill(layoutXml, layoutMatch) : false;
        const layoutOwnLine = layoutMatch ? hasOwnLine(layoutXml, layoutMatch) : false;
        const layoutOwnPara = layoutMatch ? hasOwnParagraphStyle(layoutXml, layoutMatch) : false;
        const layoutOwnRun = layoutMatch ? hasOwnRunStyle(layoutXml, layoutMatch) : false;
        const layoutOwnGeom = layoutMatch ? hasOwnGeometry(layoutXml, layoutMatch) : false;
        const masterOwnFill = masterMatch ? hasOwnFill(masterXml, masterMatch) : false;
        const masterOwnLine = masterMatch ? hasOwnLine(masterXml, masterMatch) : false;
        const masterOwnPara = masterMatch ? hasOwnParagraphStyle(masterXml, masterMatch) : false;
        const masterOwnRun = masterMatch ? hasOwnRunStyle(masterXml, masterMatch) : false;
        const masterOwnGeom = masterMatch ? hasOwnGeometry(masterXml, masterMatch) : false;
        const styles = masterPartName !== null ? masterTxStyles.get(masterPartName) ?? { hasTitle: false, hasBody: false, hasOther: false } : { hasTitle: false, hasBody: false, hasOther: false };
        const ownGeom = hasOwnGeometry(slideXml, record);
        const ownFill = hasOwnFill(slideXml, record);
        const ownLine = hasOwnLine(slideXml, record);
        const ownPara = hasOwnParagraphStyle(slideXml, record);
        const ownRun = hasOwnRunStyle(slideXml, record);
        const geometrySource = ownGeom ? 'shape' : layoutOwnGeom ? 'layout-placeholder' : masterOwnGeom ? 'master-placeholder' : null;
        const fillSource = ownFill ? 'shape' : layoutOwnFill ? 'layout-placeholder' : masterOwnFill ? 'master-placeholder' : null;
        const lineSource = ownLine ? 'shape' : layoutOwnLine ? 'layout-placeholder' : masterOwnLine ? 'master-placeholder' : null;
        const paraSource = matchStyleSource(record.placeholderType, ownPara, layoutMatch ? 'layout' : 'master', layoutOwnPara, masterOwnPara, styles, presentationDefaultTextStyle);
        const runSource = matchStyleSource(record.placeholderType, ownRun, layoutMatch ? 'layout' : 'master', layoutOwnRun, masterOwnRun, styles, presentationDefaultTextStyle);
        const fontSource = ownRun
          ? 'shape'
          : layoutOwnRun
            ? 'layout-placeholder'
            : masterOwnRun
              ? 'master-placeholder'
              : styles.hasTitle || styles.hasBody || styles.hasOther
                ? record.placeholderType === 'title' || record.placeholderType === 'ctrTitle'
                  ? 'master-title-style'
                  : record.placeholderType === 'body' || record.placeholderType === 'subTitle' || record.placeholderType === 'obj'
                    ? 'master-body-style'
                    : 'master-other-style'
                : presentationDefaultTextStyle
                  ? 'presentation-default-text-style'
                  : theme !== null
                    ? record.placeholderType === 'title' || record.placeholderType === 'ctrTitle'
                      ? 'theme-major'
                      : 'theme-minor'
                    : null;
        base.placeholderInheritance = {
          match: layoutMatch || masterMatch
            ? { layoutShapeId: layoutMatch?.shapeId ?? null, masterShapeId: masterMatch?.shapeId ?? null }
            : null,
          sources: {
            geometry: geometrySource,
            fill: fillSource,
            line: lineSource,
            paragraphStyle: paraSource,
            runStyle: runSource,
            fontFamily: fontSource,
          },
        };
      }

      if (wants('fill')) {
        const spPr = (() => {
          for (const name of ['p:spPr', 'p:grpSpPr']) {
            const found = findElement(slideXml, name, record.start);
            if (found && found.end <= record.end) return found;
          }
          return null;
        })();
        if (spPr) base.fill = parseFillFromChildren(slideXml, spPr, theme, pkg, slide.partName);
        if (base.fill === null && record.elementKind === 'picture') {
          const blipFill = findElement(slideXml, 'p:blipFill', record.start);
          if (blipFill && blipFill.end <= record.end) {
            base.fill = parseFillFromChildren(slideXml, blipFill, theme, pkg, slide.partName);
          }
        }
        if (base.fill === null && record.elementKind === 'group') base.fill = { type: 'group' };
        if (base.fill === null) base.fill = { type: 'unmodeled' };
      }
      if (wants('line')) {
        const spPr = (() => {
          for (const name of ['p:spPr', 'p:grpSpPr']) {
            const found = findElement(slideXml, name, record.start);
            if (found && found.end <= record.end) return found;
          }
          return null;
        })();
        base.line = parseLine(slideXml, spPr, theme, pkg, slide.partName);
      }
      if (wants('text')) {
        const txBody = findElement(slideXml, 'p:txBody', record.start);
        if (txBody && txBody.end <= record.end) {
          // 표 셀 txBody가 아니라 도형 자체 txBody만 — graphicFrame 내부는 table에서 다룬다.
          const isOwn = record.elementKind !== 'graphicFrame';
          if (isOwn) base.text = parseTextBody(slideXml, txBody, theme, slide.partName, pkg).body;
        }
      }
      if (wants('table') && record.table !== null) {
        const parsed = parseTable(slideXml, record, theme, slide.partName, pkg, wants('text'));
        base.table = parsed.table;
        base.unsupported.push(...parsed.unsupported);
      }
      if (wants('picture') && record.elementKind === 'picture') {
        const relId = record.embedId ?? '';
        const rel = relId !== '' ? pkg.relationshipsOf(slide.partName).find((candidate) => candidate.id === relId) : undefined;
        const target = rel ? resolveTarget(slide.partName, rel) : null;
        const srcRectRange = findElement(slideXml, 'a:srcRect', record.start);
        const srcRect =
          srcRectRange && srcRectRange.end <= record.end
            ? {
                l: Number(srcRectRange.attrs['l'] ?? 0),
                t: Number(srcRectRange.attrs['t'] ?? 0),
                r: Number(srcRectRange.attrs['r'] ?? 0),
                b: Number(srcRectRange.attrs['b'] ?? 0),
              }
            : undefined;
        base.picture = {
          relId,
          targetPartName: target,
          contentType: target !== null ? pkg.contentTypeOf(target) : null,
          ...(srcRect ? { srcRect } : {}),
          placement: 'placed',
          ...(() => {
            if (target === null || !pkg.has(target)) {
              return { renderable: false, rasterMimeType: null, byteLength: null, unsupportedReason: 'missingPart' as const };
            }
            const byteLength = pkg.parts.get(target)!.length;
            const mime = rasterMimeTypeOf(pkg.contentTypeOf(target));
            if (mime === null) {
              return { renderable: false, rasterMimeType: null, byteLength, unsupportedReason: 'nonRaster' as const };
            }
            if (byteLength > MAX_RASTER_MEDIA_PART_BYTES) {
              return { renderable: false, rasterMimeType: mime, byteLength, unsupportedReason: 'tooLarge' as const };
            }
            return { renderable: true, rasterMimeType: mime, byteLength };
          })(),
        };
      }
      // 보존 보고(preserve-and-report) 노드.
      if (record.elementKind === 'graphicFrame' && record.table === null) {
        const raw = slideXml.slice(record.start, record.end);
        const uri = record.graphicUri ?? '';
        if (/<c:chart\b/.test(raw) || uri.endsWith('/chart')) {
          base.unsupported.push({ feature: 'chart.part' });
          const chartView = parseEmbeddedChart(pkg, slide.partName, slideXml, record);
          if (chartView !== null) base.chart = chartView;
        } else if (/<dgm:/.test(raw) || uri.includes('diagram')) base.unsupported.push({ feature: 'smartArt' });
        else if (/oleObj|\.bin/i.test(raw) || uri.includes('ole')) base.unsupported.push({ feature: 'embedded.ole' });
        else base.unsupported.push({ feature: 'graphicFrame.unmodeled', detail: uri || undefined });
      }

      shapeViews.push(base);
      if (record.elementKind === 'group' && targetShapeId === undefined) groupStack.push(record);
    }

    const background = parseSlideBackground(
      slideXml,
      slide.partName,
      layoutXml,
      layoutPartName,
      masterXml,
      masterPartName,
      theme,
      pkg,
    );

    renderedSlides.push({
      slideIndex: slide.position,
      partName: slide.partName,
      layoutPartName,
      masterPartName,
      themePartName,
      ...(background !== null ? { background } : {}),
      shapes: shapeViews,
    });
    if (truncated) break;
  }

  return {
    format: 'pptx',
    units: 'emu',
    presentation,
    theme: { parts: wants('theme') ? themeViews : [] },
    slides: renderedSlides,
    truncated,
  };
}

export function describeRenderInspectRuns(records: readonly ShapeRecord[]): number {
  return records.reduce((sum, record) => sum + record.runCount, 0);
}

void iterTags;
