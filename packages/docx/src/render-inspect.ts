/**
 * `docx.render.inspect` — 문서 렌더 속성 조회 (R1.2 Contract v1.2.0, 결정 2).
 *
 * 읽기 전용(`mutates:false`). 패키지 파트를 쓰지 않으며 같은 리비전에서 반복 호출하면 깊은
 * 동등 값을 돌려준다.
 *
 * 해석 규칙:
 *  - docDefaults → 문단/문자 스타일 체인(basedOn) → 직접 서식 순 병합.
 *  - 번호 카운터는 계산하지 않고 정의·해석 속성만 반환한다.
 *  - 테마 미정의 색은 `resolvedHex: null` + `unresolvedReason`(추정 대체 금지).
 */
import { objectRef } from '@pkpilot0026/contracts';
import {
  decodeEntities,
  directChildren,
  elementEndFrom,
  findElement,
  iterTagsFrom,
  listParagraphs,
  listSections,
  MAX_RASTER_MEDIA_PART_BYTES,
  PackageError,
  rasterMimeTypeOf,
  resolveTarget,
  type ElementRange,
  type OoxmlPackage,
} from '@pkpilot0026/opc';

export type DocxRenderInclude =
  | 'paragraphs'
  | 'tables'
  | 'styles'
  | 'numbering'
  | 'theme'
  | 'sections'
  | 'images'
  | 'headersFooters';

export interface DocxRenderInspectRequest {
  partName?: string;
  paragraphIndex?: number;
  tableIndex?: number;
  include?: DocxRenderInclude[];
  limit?: number;
}

export interface DocxRunFormat {
  fontFamily: { ascii: string | null; hAnsi: string | null; eastAsia: string | null; cs: string | null };
  fontSizeHalfPoints: number | null;
  bold: boolean | null;
  italic: boolean | null;
  underline: string | null;
  strike: boolean | null;
  color: {
    val: string | null;
    themeColor?: string;
    themeShade?: string;
    themeTint?: string;
    resolvedHex: string | null;
    unresolvedReason?: string;
  } | null;
  highlight: string | null;
  vertAlign: string | null;
  spacing: number | null;
  position: number | null;
  caps: string | null;
  smallCaps: boolean | null;
  rtl: boolean | null;
  lang: string | null;
}

type RunFormatDelta = Partial<Omit<DocxRunFormat, 'fontFamily'>> & { fontFamily?: Partial<DocxRunFormat['fontFamily']> };
type ParagraphFormatDelta = Record<string, unknown>;

interface ThemeContext {
  colorScheme: Record<string, { mode: string; raw: string; resolvedHex: string | null; reason?: string }>;
  fontScheme: {
    major: { latin: string | null; ea: string | null; cs: string | null };
    minor: { latin: string | null; ea: string | null; cs: string | null };
  };
}

interface StyleDef {
  styleId: string;
  type: string;
  name: string | null;
  basedOn: string | null;
  link: string | null;
  next: string | null;
  isDefault: boolean;
  qFormat: boolean;
  pPr: ParagraphFormatDelta | null;
  rPr: RunFormatDelta | null;
  tblPr?: Record<string, unknown> | null;
  trPr?: Record<string, unknown> | null;
  tcPr?: Record<string, unknown> | null;
  range: { start: number; end: number };
}

export interface DocxRenderInspectValue {
  format: 'docx';
  partName: string;
  isBody: boolean;
  section?: unknown;
  theme?: unknown;
  styles?: Record<string, unknown>;
  numbering?: unknown;
  paragraphs: Array<Record<string, unknown>>;
  tables: Array<Record<string, unknown>>;
  images: Array<Record<string, unknown>>;
  headersFooters?: Array<Record<string, unknown>>;
  warnings: Array<{ code: string; detail: string }>;
  truncated: boolean;
}

/* ── 색·테마 유틸 ──────────────────────────────────────────────────── */

function normalizeHex(hex: string): string | null {
  const clean = hex.replace(/^#/, '').trim();
  if (!/^[0-9a-fA-F]{6}$/.test(clean)) return null;
  return `#${clean.toUpperCase()}`;
}

function hexToRgb(hex: string): [number, number, number] {
  return [parseInt(hex.slice(1, 3), 16), parseInt(hex.slice(3, 5), 16), parseInt(hex.slice(5, 7), 16)];
}

function rgbToHex(r: number, g: number, b: number): string {
  const part = (v: number) =>
    Math.max(0, Math.min(255, Math.round(v)))
      .toString(16)
      .padStart(2, '0')
      .toUpperCase();
  return `#${part(r)}${part(g)}${part(b)}`;
}

function applyShadeTint(hex: string, themeShade?: string, themeTint?: string): string {
  let [r, g, b] = hexToRgb(hex);
  if (themeTint !== undefined && /^[0-9a-fA-F]{2}$/.test(themeTint)) {
    const t = parseInt(themeTint, 16) / 255;
    r = r * t + 255 * (1 - t);
    g = g * t + 255 * (1 - t);
    b = b * t + 255 * (1 - t);
  }
  if (themeShade !== undefined && /^[0-9a-fA-F]{2}$/.test(themeShade)) {
    const s = parseInt(themeShade, 16) / 255;
    r *= s;
    g *= s;
    b *= s;
  }
  return rgbToHex(r, g, b);
}

const WORD_THEME_SLOT: Record<string, string> = {
  dark1: 'dk1',
  light1: 'lt1',
  dark2: 'dk2',
  light2: 'lt2',
  text1: 'dk1',
  background1: 'lt1',
  text2: 'dk2',
  background2: 'lt2',
  accent1: 'accent1',
  accent2: 'accent2',
  accent3: 'accent3',
  accent4: 'accent4',
  accent5: 'accent5',
  accent6: 'accent6',
  hyperlink: 'hlink',
  followedHyperlink: 'folHlink',
};

function parseTheme(themeXml: string): ThemeContext {
  const colorScheme: ThemeContext['colorScheme'] = {};
  const clrScheme = findElement(themeXml, 'a:clrScheme');
  if (clrScheme) {
    for (const slot of directChildren(themeXml, clrScheme)) {
      const name = slot.name.replace(/^a:/, '');
      const colorChild = directChildren(themeXml, slot)[0];
      if (!colorChild) continue;
      const mode = colorChild.name.replace(/^a:/, '').replace(/Clr$/, '');
      const val = colorChild.attrs['val'] ?? '';
      const lastClr = colorChild.attrs['lastClr'] ?? '';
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
  const readFont = (tag: string) => {
    const triple = { latin: null as string | null, ea: null as string | null, cs: null as string | null };
    const fontScheme = findElement(themeXml, 'a:fontScheme');
    if (!fontScheme) return triple;
    const group = findElement(themeXml, tag, fontScheme.start);
    if (!group || group.end > fontScheme.end) return triple;
    for (const child of directChildren(themeXml, group)) {
      const typeface = child.attrs['typeface'];
      if (typeface === undefined) continue;
      if (child.name === 'a:latin') triple.latin = decodeEntities(typeface);
      else if (child.name === 'a:ea') triple.ea = decodeEntities(typeface);
      else if (child.name === 'a:cs') triple.cs = decodeEntities(typeface);
    }
    return triple;
  };
  return {
    colorScheme,
    fontScheme: { major: readFont('a:majorFont'), minor: readFont('a:minorFont') },
  };
}

function resolveThemeColor(
  theme: ThemeContext | null,
  themeColor: string,
  themeShade: string | undefined,
  themeTint: string | undefined,
): { resolvedHex: string | null; unresolvedReason?: string } {
  if (!theme) return { resolvedHex: null, unresolvedReason: 'themePartMissing' };
  const slot = WORD_THEME_SLOT[themeColor] ?? themeColor;
  const entry = theme.colorScheme[slot];
  if (!entry) return { resolvedHex: null, unresolvedReason: 'themeColorMissing' };
  if (entry.resolvedHex === null) {
    return { resolvedHex: null, unresolvedReason: entry.reason === 'sysColorMissingLastClr' ? 'sysColorMissingLastClr' : 'unmodeledMode' };
  }
  return { resolvedHex: applyShadeTint(entry.resolvedHex, themeShade, themeTint) };
}

function resolveThemeFont(
  theme: ThemeContext | null,
  token: string | undefined,
): string | null {
  if (token === undefined) return null;
  const match = /^(major|minor)(HAnsi|Ascii|EastAsia|Bidi)$/.exec(token);
  if (!match) return null;
  if (!theme) return null;
  const group = match[1] === 'major' ? theme.fontScheme.major : theme.fontScheme.minor;
  if (match[2] === 'EastAsia') return group.ea;
  if (match[2] === 'Bidi') return group.cs;
  return group.latin;
}

/* ── rPr / pPr 해석 ────────────────────────────────────────────────── */

function boolEl(xml: string, range: ElementRange, name: string): boolean | null {
  const found = directChildren(xml, range).find((child) => child.name === name);
  if (!found) return null;
  const val = found.attrs['w:val'];
  if (val === '0' || val === 'false' || val === 'off') return false;
  return true;
}

function parseRunFormatDelta(xml: string, rPr: ElementRange | null, theme: ThemeContext | null): RunFormatDelta {
  if (!rPr) return {};
  const delta: RunFormatDelta = {};
  const children = directChildren(xml, rPr);
  for (const child of children) {
    if (child.name === 'w:rFonts') {
      const family: Partial<DocxRunFormat['fontFamily']> = {};
      const attrs = child.attrs;
      const ascii = attrs['w:ascii'] ?? resolveThemeFont(theme, attrs['w:asciiTheme']) ?? null;
      const hAnsi = attrs['w:hAnsi'] ?? resolveThemeFont(theme, attrs['w:hAnsiTheme']) ?? null;
      const eastAsia = attrs['w:eastAsia'] ?? resolveThemeFont(theme, attrs['w:eastAsiaTheme']) ?? null;
      const cs = attrs['w:cs'] ?? resolveThemeFont(theme, attrs['w:csTheme']) ?? null;
      if (ascii !== null) family.ascii = ascii;
      if (hAnsi !== null) family.hAnsi = hAnsi;
      if (eastAsia !== null) family.eastAsia = eastAsia;
      if (cs !== null) family.cs = cs;
      if (Object.keys(family).length > 0) delta.fontFamily = family;
    } else if (child.name === 'w:sz') {
      const val = Number(child.attrs['w:val']);
      if (Number.isFinite(val)) delta.fontSizeHalfPoints = val;
    } else if (child.name === 'w:b') {
      delta.bold = boolEl(xml, rPr, 'w:b');
    } else if (child.name === 'w:i') {
      delta.italic = boolEl(xml, rPr, 'w:i');
    } else if (child.name === 'w:u') {
      delta.underline = child.attrs['w:val'] ?? 'single';
    } else if (child.name === 'w:strike') {
      delta.strike = boolEl(xml, rPr, 'w:strike');
    } else if (child.name === 'w:color') {
      const attrs = child.attrs;
      const val = attrs['w:val'] ?? null;
      const themeColor = attrs['w:themeColor'];
      const themeShade = attrs['w:themeShade'];
      const themeTint = attrs['w:themeTint'];
      if (themeColor !== undefined) {
        const resolved = resolveThemeColor(theme, themeColor, themeShade, themeTint);
        delta.color = {
          val,
          themeColor,
          ...(themeShade !== undefined ? { themeShade } : {}),
          ...(themeTint !== undefined ? { themeTint } : {}),
          resolvedHex: resolved.resolvedHex,
          ...(resolved.unresolvedReason !== undefined ? { unresolvedReason: resolved.unresolvedReason } : {}),
        };
      } else {
        delta.color = { val, resolvedHex: val !== null ? normalizeHex(val) : null };
      }
    } else if (child.name === 'w:highlight') {
      delta.highlight = child.attrs['w:val'] ?? null;
    } else if (child.name === 'w:vertAlign') {
      delta.vertAlign = child.attrs['w:val'] ?? null;
    } else if (child.name === 'w:spacing') {
      const val = Number(child.attrs['w:val']);
      if (Number.isFinite(val)) delta.spacing = val;
    } else if (child.name === 'w:position') {
      const val = Number(child.attrs['w:val']);
      if (Number.isFinite(val)) delta.position = val;
    } else if (child.name === 'w:caps') {
      const v = boolEl(xml, rPr, 'w:caps');
      if (v !== null) delta.caps = v ? 'all' : 'none';
    } else if (child.name === 'w:smallCaps') {
      delta.smallCaps = boolEl(xml, rPr, 'w:smallCaps');
    } else if (child.name === 'w:rtl') {
      delta.rtl = boolEl(xml, rPr, 'w:rtl');
    } else if (child.name === 'w:lang') {
      const val = child.attrs['w:val'] ?? child.attrs['w:eastAsia'] ?? null;
      if (val !== null) delta.lang = val;
    }
  }
  return delta;
}

function mergeRunFormat(layers: RunFormatDelta[]): DocxRunFormat {
  const out: DocxRunFormat = {
    fontFamily: { ascii: null, hAnsi: null, eastAsia: null, cs: null },
    fontSizeHalfPoints: null,
    bold: null,
    italic: null,
    underline: null,
    strike: null,
    color: null,
    highlight: null,
    vertAlign: null,
    spacing: null,
    position: null,
    caps: null,
    smallCaps: null,
    rtl: null,
    lang: null,
  };
  for (const layer of layers) {
    if (layer.fontFamily) {
      if (layer.fontFamily.ascii !== undefined) out.fontFamily.ascii = layer.fontFamily.ascii;
      if (layer.fontFamily.hAnsi !== undefined) out.fontFamily.hAnsi = layer.fontFamily.hAnsi;
      if (layer.fontFamily.eastAsia !== undefined) out.fontFamily.eastAsia = layer.fontFamily.eastAsia;
      if (layer.fontFamily.cs !== undefined) out.fontFamily.cs = layer.fontFamily.cs;
    }
    if (layer.fontSizeHalfPoints !== undefined) out.fontSizeHalfPoints = layer.fontSizeHalfPoints;
    if (layer.bold !== undefined) out.bold = layer.bold;
    if (layer.italic !== undefined) out.italic = layer.italic;
    if (layer.underline !== undefined) out.underline = layer.underline;
    if (layer.strike !== undefined) out.strike = layer.strike;
    if (layer.color !== undefined) out.color = layer.color;
    if (layer.highlight !== undefined) out.highlight = layer.highlight;
    if (layer.vertAlign !== undefined) out.vertAlign = layer.vertAlign;
    if (layer.spacing !== undefined) out.spacing = layer.spacing;
    if (layer.position !== undefined) out.position = layer.position;
    if (layer.caps !== undefined) out.caps = layer.caps;
    if (layer.smallCaps !== undefined) out.smallCaps = layer.smallCaps;
    if (layer.rtl !== undefined) out.rtl = layer.rtl;
    if (layer.lang !== undefined) out.lang = layer.lang;
  }
  return out;
}

function parsePPrDelta(xml: string, pPr: ElementRange | null): ParagraphFormatDelta {
  const delta: ParagraphFormatDelta = {};
  if (!pPr) return delta;
  for (const child of directChildren(xml, pPr)) {
    if (child.name === 'w:jc') {
      if (child.attrs['w:val'] !== undefined) delta.alignment = child.attrs['w:val'];
    } else if (child.name === 'w:ind') {
      const indent: Record<string, number> = {};
      for (const key of ['left', 'right', 'firstLine', 'hanging', 'start', 'end']) {
        const val = child.attrs[`w:${key}`];
        if (val !== undefined && Number.isFinite(Number(val))) indent[key] = Number(val);
      }
      if (Object.keys(indent).length > 0) delta.indentation = indent;
    } else if (child.name === 'w:spacing') {
      const spacing: Record<string, number | string> = {};
      for (const key of ['before', 'after', 'line', 'lineRule']) {
        const val = child.attrs[`w:${key}`];
        if (val !== undefined) spacing[key] = key === 'lineRule' ? val : Number(val);
      }
      if (Object.keys(spacing).length > 0) delta.spacing = spacing;
    } else if (child.name === 'w:keepNext') {
      delta.keepNext = boolEl(xml, pPr, 'w:keepNext');
    } else if (child.name === 'w:keepLines') {
      delta.keepLines = boolEl(xml, pPr, 'w:keepLines');
    } else if (child.name === 'w:pageBreakBefore') {
      delta.pageBreakBefore = boolEl(xml, pPr, 'w:pageBreakBefore');
    } else if (child.name === 'w:outlineLvl') {
      const val = Number(child.attrs['w:val']);
      if (Number.isFinite(val)) delta.outlineLevel = val;
    } else if (child.name === 'w:tabs') {
      const tabs: Array<Record<string, unknown>> = [];
      for (const tab of directChildren(xml, child)) {
        if (tab.name !== 'w:tab') continue;
        tabs.push({
          val: tab.attrs['w:val'] ?? null,
          pos: tab.attrs['w:pos'] !== undefined ? Number(tab.attrs['w:pos']) : null,
          ...(tab.attrs['w:leader'] !== undefined ? { leader: tab.attrs['w:leader'] } : {}),
        });
      }
      delta.tabs = tabs;
    } else if (child.name === 'w:shd') {
      delta.shading = { ...child.attrs };
    } else if (child.name === 'w:pBdr') {
      const borders: Record<string, unknown> = {};
      for (const edge of directChildren(xml, child)) {
        borders[edge.name.replace(/^w:/, '')] = { ...edge.attrs };
      }
      delta.borders = borders;
    }
  }
  return delta;
}

function mergeParagraphFormat(layers: ParagraphFormatDelta[]): ParagraphFormatDelta {
  const out: ParagraphFormatDelta = {};
  for (const layer of layers) {
    for (const [key, value] of Object.entries(layer)) {
      if (key === 'indentation' || key === 'spacing') {
        out[key] = { ...(out[key] as Record<string, unknown> | undefined), ...(value as Record<string, unknown>) };
      } else {
        out[key] = value;
      }
    }
  }
  return {
    alignment: null,
    indentation: null,
    spacing: null,
    keepNext: null,
    keepLines: null,
    pageBreakBefore: null,
    outlineLevel: null,
    tabs: null,
    ...out,
  };
}

/* ── 스타일·번호 ──────────────────────────────────────────────────── */

function parseStyles(stylesXml: string | null, theme: ThemeContext | null): {
  styles: Record<string, StyleDef>;
  docDefaultsPPr: ParagraphFormatDelta;
  docDefaultsRPr: RunFormatDelta;
  warnings: Array<{ code: string; detail: string }>;
} {
  const styles: Record<string, StyleDef> = {};
  const warnings: Array<{ code: string; detail: string }> = [];
  const docDefaultsPPr: ParagraphFormatDelta = {};
  let docDefaultsRPr: RunFormatDelta = {};
  if (stylesXml === null) return { styles, docDefaultsPPr, docDefaultsRPr, warnings };
  const root = findElement(stylesXml, 'w:styles');
  if (!root) return { styles, docDefaultsPPr, docDefaultsRPr, warnings };
  const defaults = findElement(stylesXml, 'w:docDefaults');
  if (defaults && defaults.end <= root.end) {
    const rPrDefault = findElement(stylesXml, 'w:rPrDefault', defaults.start);
    if (rPrDefault && rPrDefault.end <= defaults.end) {
      const rPr = directChildren(stylesXml, rPrDefault).find((child) => child.name === 'w:rPr') ?? null;
      Object.assign(docDefaultsRPr, parseRunFormatDelta(stylesXml, rPr, theme));
    }
    const pPrDefault = findElement(stylesXml, 'w:pPrDefault', defaults.start);
    if (pPrDefault && pPrDefault.end <= defaults.end) {
      const pPr = directChildren(stylesXml, pPrDefault).find((child) => child.name === 'w:pPr') ?? null;
      Object.assign(docDefaultsPPr, parsePPrDelta(stylesXml, pPr));
    }
  }
  for (const child of directChildren(stylesXml, root)) {
    if (child.name !== 'w:style') continue;
    const styleId = child.attrs['w:styleId'];
    if (styleId === undefined) continue;
    const type = child.attrs['w:type'] ?? 'paragraph';
    let name: string | null = null;
    let basedOn: string | null = null;
    let link: string | null = null;
    let next: string | null = null;
    let pPrRange: ElementRange | null = null;
    let rPrRange: ElementRange | null = null;
    let tblPr: Record<string, unknown> | null = null;
    let trPr: Record<string, unknown> | null = null;
    let tcPr: Record<string, unknown> | null = null;
    for (const inner of directChildren(stylesXml, child)) {
      if (inner.name === 'w:name') name = inner.attrs['w:val'] ?? null;
      else if (inner.name === 'w:basedOn') basedOn = inner.attrs['w:val'] ?? null;
      else if (inner.name === 'w:link') link = inner.attrs['w:val'] ?? null;
      else if (inner.name === 'w:next') next = inner.attrs['w:val'] ?? null;
      else if (inner.name === 'w:pPr') pPrRange = inner;
      else if (inner.name === 'w:rPr') rPrRange = inner;
      else if (inner.name === 'w:tblPr') tblPr = { ...inner.attrs };
      else if (inner.name === 'w:trPr') trPr = { ...inner.attrs };
      else if (inner.name === 'w:tcPr') tcPr = { ...inner.attrs };
    }
    styles[styleId] = {
      styleId,
      type,
      name,
      basedOn,
      link,
      next,
      isDefault: child.attrs['w:default'] === '1' || child.attrs['w:default'] === 'true',
      qFormat: directChildren(stylesXml, child).some((inner) => inner.name === 'w:qFormat'),
      pPr: pPrRange ? parsePPrDelta(stylesXml, pPrRange) : null,
      rPr: rPrRange ? parseRunFormatDelta(stylesXml, rPrRange, theme) : null,
      tblPr,
      trPr,
      tcPr,
      range: { start: child.start, end: child.end },
    };
  }
  return { styles, docDefaultsPPr, docDefaultsRPr, warnings };
}

function styleChainOf(styles: Record<string, StyleDef>, styleId: string | null): { chain: string[]; cycle: boolean } {
  if (styleId === null) return { chain: [], cycle: false };
  const out: string[] = [];
  const seen = new Set<string>();
  let current: string | null = styleId;
  let cycle = false;
  while (current !== null) {
    if (seen.has(current)) {
      cycle = true;
      break;
    }
    seen.add(current);
    const def: StyleDef | undefined = styles[current];
    if (!def) break;
    out.unshift(current);
    current = def.basedOn;
  }
  return { chain: out, cycle };
}

interface NumberingLevel {
  ilvl: number;
  start: number | null;
  numFmt: string | null;
  lvlText: string | null;
  lvlJc: string | null;
  pStyle: string | null;
  suff: string | null;
  rPr: RunFormatDelta | null;
  pPr: ParagraphFormatDelta | null;
}

interface NumberingContext {
  view: Record<string, unknown>;
}

function parseLevel(xml: string, lvl: ElementRange, theme: ThemeContext | null): NumberingLevel {
  const level: NumberingLevel = {
    ilvl: Number(lvl.attrs['ilvl'] ?? 0),
    start: null,
    numFmt: null,
    lvlText: null,
    lvlJc: null,
    pStyle: null,
    suff: null,
    rPr: null,
    pPr: null,
  };
  for (const child of directChildren(xml, lvl)) {
    if (child.name === 'w:start') level.start = child.attrs['w:val'] !== undefined ? Number(child.attrs['w:val']) : null;
    else if (child.name === 'w:numFmt') level.numFmt = child.attrs['w:val'] ?? null;
    else if (child.name === 'w:lvlText') level.lvlText = child.attrs['w:val'] ?? null;
    else if (child.name === 'w:lvlJc') level.lvlJc = child.attrs['w:val'] ?? null;
    else if (child.name === 'w:pStyle') level.pStyle = child.attrs['w:val'] ?? null;
    else if (child.name === 'w:suff') level.suff = child.attrs['w:val'] ?? null;
    else if (child.name === 'w:rPr') level.rPr = parseRunFormatDelta(xml, child, theme);
    else if (child.name === 'w:pPr') level.pPr = parsePPrDelta(xml, child);
  }
  return level;
}

function parseNumbering(numberingXml: string | null, theme: ThemeContext | null): NumberingContext | null {
  if (numberingXml === null) return null;
  const root = findElement(numberingXml, 'w:numbering');
  if (!root) return null;
  const abstracts: Record<string, unknown> = {};
  for (const child of directChildren(numberingXml, root)) {
    if (child.name !== 'w:abstractNum') continue;
    const id = child.attrs['w:abstractNumId'];
    if (id === undefined) continue;
    let multiLevelType: string | null = null;
    const levels: NumberingLevel[] = [];
    for (const inner of directChildren(numberingXml, child)) {
      if (inner.name === 'w:multiLevelType') multiLevelType = inner.attrs['w:val'] ?? null;
      else if (inner.name === 'w:lvl') levels.push(parseLevel(numberingXml, inner, theme));
    }
    abstracts[id] = { multiLevelType, levels };
  }
  const nums: Record<string, unknown> = {};
  for (const child of directChildren(numberingXml, root)) {
    if (child.name !== 'w:num') continue;
    const id = child.attrs['w:numId'];
    if (id === undefined) continue;
    let abstractNumId: string | null = null;
    const overrides: Array<Record<string, unknown>> = [];
    for (const inner of directChildren(numberingXml, child)) {
      if (inner.name === 'w:abstractNumId') abstractNumId = inner.attrs['w:val'] ?? null;
      else if (inner.name === 'w:lvlOverride') {
        const ilvl = Number(inner.attrs['w:ilvl'] ?? 0);
        let startOverride: number | null = null;
        let lvl: NumberingLevel | null = null;
        for (const ov of directChildren(numberingXml, inner)) {
          if (ov.name === 'w:startOverride') startOverride = Number(ov.attrs['w:val']);
          else if (ov.name === 'w:lvl') lvl = parseLevel(numberingXml, ov, theme);
        }
        overrides.push({ ilvl, startOverride, lvl });
      }
    }
    nums[id] = { abstractNumId, overrides };
  }
  return { view: { abstracts, nums } };
}

function resolveNumbering(
  numbering: NumberingContext,
  numId: string,
  ilvl: number,
): Record<string, unknown> | null {
  const nums = numbering.view['nums'] as Record<string, { abstractNumId: string | null; overrides: Array<Record<string, unknown>> }>;
  const abstracts = numbering.view['abstracts'] as Record<string, { levels: NumberingLevel[] }>;
  const num = nums[numId];
  if (!num || num.abstractNumId === null) return null;
  const abstract = abstracts[num.abstractNumId];
  if (!abstract) return null;
  const override = num.overrides.find((entry) => Number(entry['ilvl']) === ilvl) ?? null;
  const overrideLvl = override?.['lvl'] as NumberingLevel | null | undefined;
  const level = overrideLvl ?? abstract.levels.find((candidate) => candidate.ilvl === ilvl) ?? null;
  if (!level) return null;
  const startOverride = override?.['startOverride'];
  return {
    numId,
    ilvl,
    numFmt: level.numFmt,
    lvlText: level.lvlText,
    start: typeof startOverride === 'number' ? startOverride : level.start,
    suff: level.suff,
    lvlJc: level.lvlJc,
  };
}

/* ── 문단·런 ──────────────────────────────────────────────────────── */

function runKindOf(xml: string, run: ElementRange): { kind: string; text: string | null } {
  const children = directChildren(xml, run);
  let text = '';
  for (const child of children) {
    switch (child.name) {
      case 'w:t':
        text += decodeEntities(xml.slice(child.innerStart, child.innerEnd));
        break;
      case 'w:tab':
        return { kind: 'tab', text: null };
      case 'w:br':
        return { kind: 'break', text: null };
      case 'w:fldChar':
      case 'w:instrText':
        return { kind: 'field', text: null };
      case 'w:drawing':
        return { kind: 'drawing', text: null };
      case 'w:footnoteReference':
        return { kind: 'footnoteRef', text: null };
      case 'w:endnoteReference':
        return { kind: 'endnoteRef', text: null };
      case 'w:commentReference':
        return { kind: 'commentRef', text: null };
      case 'w:bookmarkStart':
      case 'w:bookmarkEnd':
        return { kind: 'bookmark', text: null };
      case 'w:sym':
        return { kind: 'symbol', text: null };
      case 'w:object':
        return { kind: 'object', text: null };
      default:
        break;
    }
  }
  return { kind: 'text', text };
}

function parseParagraphRuns(
  xml: string,
  paragraph: ElementRange,
  paragraphStyleChain: string[],
  styles: Record<string, StyleDef>,
  theme: ThemeContext | null,
  docDefaultsRPr: RunFormatDelta,
  partName: string,
  pkg: OoxmlPackage,
  drawingOrdinals: ReadonlyMap<number, number> = new Map(),
): Array<Record<string, unknown>> {
  const runs: Array<Record<string, unknown>> = [];
  const paraStyleRPr = paragraphStyleChain
    .map((id) => styles[id]?.rPr ?? null)
    .filter((value): value is RunFormatDelta => value !== null);
  const baseLayers: RunFormatDelta[] = [docDefaultsRPr, ...paraStyleRPr];

  const pushRun = (runRange: ElementRange, kindOverride: string | null, hyperlink: { relId: string; target: string | null } | null) => {
    const rPrRange = directChildren(xml, runRange).find((child) => child.name === 'w:rPr') ?? null;
    const rStyle = rPrRange ? directChildren(xml, rPrRange).find((child) => child.name === 'w:rStyle')?.attrs['w:val'] ?? null : null;
    const charChain = rStyle !== null ? styleChainOf(styles, rStyle).chain : [];
    const charLayers = charChain.map((id) => styles[id]?.rPr ?? null).filter((value): value is RunFormatDelta => value !== null);
    const directRPr = parseRunFormatDelta(xml, rPrRange, theme);
    const format = mergeRunFormat([...baseLayers, ...charLayers, directRPr]);
    const detected = runKindOf(xml, runRange);
    const kind = kindOverride ?? detected.kind;
    // R1.3 FINAL additive — drawing 런을 images[]와 잇는 0-기반 순번(`images[i].ordinal`과 같은 값).
    let imageOrdinal: number | undefined;
    if (detected.kind === 'drawing') {
      const drawingChild = directChildren(xml, runRange).find((child) => child.name === 'w:drawing');
      if (drawingChild !== undefined) {
        const ordinal = drawingOrdinals.get(drawingChild.start);
        if (ordinal !== undefined) imageOrdinal = ordinal;
      }
    }
    runs.push({
      index: runs.length,
      kind,
      ...(detected.text !== null ? { text: detected.text } : {}),
      ...(imageOrdinal === undefined ? {} : { imageOrdinal }),
      rStyle,
      styleChain: [...paragraphStyleChain, ...charChain],
      format,
      hyperlink,
    });
  };

  for (const child of directChildren(xml, paragraph)) {
    if (child.name === 'w:r') {
      pushRun(child, null, null);
    } else if (child.name === 'w:hyperlink') {
      const relId = child.attrs['r:id'] ?? null;
      let target: string | null = null;
      if (relId !== null) {
        const rel = pkg.relationshipsOf(partName).find((entry) => entry.id === relId);
        target = rel ? resolveTarget(partName, rel) : null;
      }
      const innerRuns = directChildren(xml, child).filter((inner) => inner.name === 'w:r');
      if (innerRuns.length === 0) {
        runs.push({
          index: runs.length,
          kind: 'hyperlink',
          text: decodeEntities(xml.slice(child.innerStart, child.innerEnd)),
          rStyle: null,
          styleChain: paragraphStyleChain,
          format: mergeRunFormat(baseLayers),
          hyperlink: relId !== null ? { relId, target } : null,
        });
      } else {
        for (const inner of innerRuns) {
          pushRun(inner, 'hyperlink', relId !== null ? { relId, target } : null);
        }
      }
    }
  }
  return runs;
}

/* ── 그림·머리글 ───────────────────────────────────────────────────── */

function localNameOf(name: string): string {
  const colon = name.lastIndexOf(':');
  return colon < 0 ? name : name.slice(colon + 1);
}

/**
 * `w:drawing` 하나가 **직접 소유한** `pic:pic`(그림)만 찾는다.
 * 텍스트 상자(`wps:txbx`) 안의 중첩 `w:drawing`은 자기 `w:drawing` 안에 다시 들어 있으므로
 * 여기서 만나지 않는다 — 중첩 그림의 blip을 바깥 텍스트 상자/도형의 그림으로 잘못 짝짓지 않는다.
 */
function ownPictureRange(xml: string, drawing: ElementRange): ElementRange | null {
  let nestedDepth = 0;
  for (const tag of iterTagsFrom(xml, drawing.innerStart)) {
    if (tag.start >= drawing.innerEnd) break;
    if (localNameOf(tag.name) === 'drawing') {
      if (tag.isClose) {
        if (nestedDepth > 0) nestedDepth -= 1;
      } else if (!tag.isSelfClose) {
        nestedDepth += 1;
      }
      continue;
    }
    if (nestedDepth > 0) continue;
    if (localNameOf(tag.name) === 'pic' && !tag.isClose) {
      const end = elementEndFrom(xml, tag);
      if (end > drawing.end) continue;
      return {
        name: tag.name,
        start: tag.start,
        end,
        innerStart: tag.end,
        innerEnd: tag.isSelfClose ? tag.end : Math.max(tag.end, end - `</${tag.name}>`.length),
        selfClosing: tag.isSelfClose,
        openTag: tag.raw,
        attrs: tag.attrs,
      };
    }
  }
  return null;
}

/** `drawing` 안 `pic:pic` 앞의 `graphicData@uri` — 그림(`/picture`)인지 도형·그룹인지 판별. */
function graphicDataUriBefore(xml: string, drawing: ElementRange, before: number): string | null {
  let uri: string | null = null;
  for (const tag of iterTagsFrom(xml, drawing.innerStart)) {
    if (tag.start >= before) break;
    if (tag.isClose) continue;
    if (localNameOf(tag.name) === 'graphicData' && tag.attrs['uri'] !== undefined) uri = tag.attrs['uri'];
  }
  return uri;
}

function parseImagesInPart(xml: string, partName: string, pkg: OoxmlPackage): Array<Record<string, unknown>> {
  const images: Array<Record<string, unknown>> = [];
  let from = 0;
  for (;;) {
    // 최상위 `w:drawing`만 — findElement는 같은 이름 중첩을 깊이 맞춰 바깥 범위를 돌려준다.
    // 중첩 `w:drawing`(텍스트 상자 안 그림)은 바깥 `w:drawing` 범위 안에 포함되어 따로 세지 않는다.
    const drawing = findElement(xml, 'w:drawing', from);
    if (!drawing) break;
    from = drawing.end;
    const slice = xml.slice(drawing.start, drawing.end);
    const anchorMatch = /<wp:anchor\b/.exec(slice);
    const anchor = anchorMatch !== null;
    const extentMatch = /<wp:extent\b[^>]*>/.exec(slice);
    const cx = extentMatch ? Number(/\bcx="(-?\d+)"/.exec(extentMatch[0])?.[1] ?? NaN) : NaN;
    const cy = extentMatch ? Number(/\bcy="(-?\d+)"/.exec(extentMatch[0])?.[1] ?? NaN) : NaN;
    const docPrMatch = /<wp:docPr\b[^>]*>/.exec(slice);
    const docPrAttrs = docPrMatch ? docPrMatch[0] : '';
    const docPr = {
      id: Number(/\bid="(-?\d+)"/.exec(docPrAttrs)?.[1] ?? NaN),
      name: decodeEntities(/name="([^"]*)"/.exec(docPrAttrs)?.[1] ?? ''),
      descr: decodeEntities(/descr="([^"]*)"/.exec(docPrAttrs)?.[1] ?? ''),
    };
    const anchorView: Record<string, unknown> = { type: anchor ? 'anchor' : 'inline' };
    if (anchor) {
      const posH = /<wp:positionH\b[^>]*>([\s\S]*?)<\/wp:positionH>/.exec(slice);
      const posV = /<wp:positionV\b[^>]*>([\s\S]*?)<\/wp:positionV>/.exec(slice);
      const posView = (match: RegExpExecArray | null) => {
        if (!match) return null;
        const relativeFrom = /relativeFrom="([^"]*)"/.exec(match[0])?.[1] ?? null;
        const offset = /<wp:posOffset>(-?\d+)<\/wp:posOffset>/.exec(match[1] ?? '')?.[1];
        const align = /<wp:align>([^<]*)<\/wp:align>/.exec(match[1] ?? '')?.[1];
        return {
          relativeFrom,
          ...(offset !== undefined ? { offset: Number(offset) } : {}),
          ...(align !== undefined ? { align } : {}),
        };
      };
      const horizontal = posView(posH);
      const vertical = posView(posV);
      if (horizontal) anchorView['horizontal'] = horizontal;
      if (vertical) anchorView['vertical'] = vertical;
      const wrapMatch = /<wp:(wrapNone|wrapSquare|wrapTight|wrapThrough|wrapTopAndBottom)\b/.exec(slice);
      if (wrapMatch) anchorView['wrap'] = wrapMatch[1]!;
      const behind = /<wp:anchor\b[^>]*\bbehindDoc="(1|true|0|false)"/.exec(slice)?.[1];
      if (behind !== undefined) anchorView['behindDoc'] = behind === '1' || behind === 'true';
    }
    const ownPic = ownPictureRange(xml, drawing);
    const graphicUri = ownPic !== null ? graphicDataUriBefore(xml, drawing, ownPic.start) : null;
    const isPicture = ownPic !== null && (graphicUri === null || graphicUri.endsWith('/picture'));
    if (!isPicture) {
      // 텍스트 상자·그룹·차트 등 그림 프레임이 아닌 도형은 명시적 미지원 fallback — 중첩 그림의 blip을 대신 읽지 않는다.
      images.push({
        ordinal: images.length,
        partName,
        relId: '',
        targetPartName: null,
        contentType: null,
        bytes: 0,
        byteLength: 0,
        rasterMimeType: null,
        renderable: false,
        unsupportedReason: 'unsupportedShape',
        widthEmu: Number.isFinite(cx) ? cx : null,
        heightEmu: Number.isFinite(cy) ? cy : null,
        docPr,
        anchor: anchorView,
      });
      continue;
    }
    // blip은 자기 `pic:pic` 안에서만 읽는다.
    const ownSlice = xml.slice(ownPic.start, ownPic.end);
    const blipMatch = /<a:blip\b[^>]*>/.exec(ownSlice);
    const relId = blipMatch ? /\br:embed="([^"]+)"/.exec(blipMatch[0])?.[1] ?? '' : '';
    const rel = relId !== '' ? pkg.relationshipsOf(partName).find((entry) => entry.id === relId) : undefined;
    const target = rel ? resolveTarget(partName, rel) : null;
    const byteLength = target !== null && pkg.has(target) ? pkg.parts.get(target)!.length : 0;
    const contentType = target !== null ? pkg.contentTypeOf(target) : null;
    const rasterMimeType = rasterMimeTypeOf(contentType);
    const renderable = target !== null && pkg.has(target) && rasterMimeType !== null && byteLength <= MAX_RASTER_MEDIA_PART_BYTES;
    const unsupportedReason = target === null || !pkg.has(target)
      ? 'missingPart'
      : rasterMimeType === null
        ? 'nonRaster'
        : byteLength > MAX_RASTER_MEDIA_PART_BYTES
          ? 'tooLarge'
          : undefined;
    images.push({
      ordinal: images.length,
      partName,
      relId,
      targetPartName: target,
      contentType,
      bytes: byteLength,
      byteLength,
      rasterMimeType,
      renderable,
      ...(unsupportedReason === undefined ? {} : { unsupportedReason }),
      widthEmu: Number.isFinite(cx) ? cx : null,
      heightEmu: Number.isFinite(cy) ? cy : null,
      docPr,
      anchor: anchorView,
    });
  }
  return images;
}

function relationshipPartFor(pkg: OoxmlPackage, mainPart: string, suffix: string): string | null {
  const rel = pkg.relationshipsOf(mainPart).find((entry) => entry.type.endsWith(suffix));
  if (!rel) return null;
  const target = resolveTarget(mainPart, rel);
  return target !== null && pkg.has(target) ? target : null;
}

/* ── 메인 ──────────────────────────────────────────────────────────── */

export function docxRenderInspect(
  pkg: OoxmlPackage,
  mainPart: string,
  request: DocxRenderInspectRequest,
): DocxRenderInspectValue {
  if (request.paragraphIndex !== undefined && request.tableIndex !== undefined) {
    throw new PackageError('INVALID_REQUEST', 'paragraphIndex와 tableIndex를 함께 지정할 수 없다');
  }
  const partName = request.partName ?? mainPart;
  if (!pkg.has(partName)) {
    throw new PackageError('PART_NOT_FOUND', `${partName} 파트가 이 패키지에 없다`, { partName });
  }
  const include = request.include ? new Set<DocxRenderInclude>(request.include) : null;
  const wants = (section: DocxRenderInclude): boolean => include === null || include.has(section);
  const limit = request.limit ?? Number.MAX_SAFE_INTEGER;
  const xml = pkg.xml(partName);
  const isBody = partName === mainPart;
  const warnings: Array<{ code: string; detail: string }> = [];
  const themePart = relationshipPartFor(pkg, mainPart, '/theme');
  const theme = themePart !== null ? parseTheme(pkg.xml(themePart)) : null;
  if (wants('theme') && theme === null) warnings.push({ code: 'themeMissing', detail: `${mainPart}의 테마 파트가 없다` });
  const stylesPart = relationshipPartFor(pkg, mainPart, '/styles');
  const parsedStyles = parseStyles(stylesPart !== null ? pkg.xml(stylesPart) : null, theme);
  warnings.push(...parsedStyles.warnings);
  const styles = parsedStyles.styles;
  // 순환 basedOn 감지 — 결정적 경고.
  for (const styleId of Object.keys(styles).sort()) {
    const chain = styleChainOf(styles, styleId);
    if (chain.cycle) warnings.push({ code: 'cycle', detail: `스타일 ${styleId}의 basedOn 체인이 순환한다` });
  }
  const numberingPart = relationshipPartFor(pkg, mainPart, '/numbering');
  const numbering = parseNumbering(numberingPart !== null ? pkg.xml(numberingPart) : null, theme);

  /* 대상 범위 */
  const containerRoot = isBody ? findElement(xml, 'w:body') : findElement(xml, 'w:hdr') ?? findElement(xml, 'w:ftr') ?? findElement(xml, 'w:document');
  const directParagraphs: ElementRange[] = [];
  const directTables: ElementRange[] = [];
  if (containerRoot) {
    for (const child of directChildren(xml, containerRoot)) {
      if (child.name === 'w:p') directParagraphs.push(child);
      else if (child.name === 'w:tbl') directTables.push(child);
    }
  }
  const paragraphRecords = isBody ? listParagraphs(xml) : [];
  // drawing 런 ↔ images[] 연결용 — `images[]`와 **같은 순회**(최상위 `w:drawing`만, 중첩 제외)의 시작 오프셋 → 0-기반 ordinal.
  const drawingOrdinals = new Map<number, number>();
  {
    let scanFrom = 0;
    for (;;) {
      const drawing = findElement(xml, 'w:drawing', scanFrom);
      if (!drawing) break;
      drawingOrdinals.set(drawing.start, drawingOrdinals.size);
      scanFrom = drawing.end;
    }
  }

  /* 문단 */
  const paragraphViews: Array<Record<string, unknown>> = [];
  let truncated = false;
  if (wants('paragraphs') && request.tableIndex === undefined) {
    let indices: number[];
    if (request.paragraphIndex !== undefined) {
      if (request.paragraphIndex < 0 || request.paragraphIndex >= directParagraphs.length) {
        throw new PackageError('TARGET_NOT_FOUND', `문단 ${request.paragraphIndex}이 없다`, { details: { paragraphIndex: request.paragraphIndex } });
      }
      indices = [request.paragraphIndex];
    } else {
      indices = directParagraphs.map((_, index) => index);
    }
    for (const index of indices) {
      if (paragraphViews.length >= limit) {
        truncated = true;
        break;
      }
      const paragraph = directParagraphs[index]!;
      const record = isBody ? paragraphRecords.find((candidate) => candidate.index === index) : undefined;
      const pChildren = directChildren(xml, paragraph);
      const pPr = pChildren.find((child) => child.name === 'w:pPr') ?? null;
      const pPrChildren = pPr ? directChildren(xml, pPr) : [];
      const styleId = pPrChildren.find((child) => child.name === 'w:pStyle')?.attrs['w:val'] ?? null;
      const styleChainResult = styleChainOf(styles, styleId);
      if (styleId !== null && !styles[styleId]) {
        warnings.push({ code: 'missingStyle', detail: `문단 ${index}의 스타일 ${styleId} 정의가 없다` });
      }
      if (styleChainResult.cycle) {
        warnings.push({ code: 'cycle', detail: `문단 ${index} 스타일 체인이 순환한다` });
      }
      const chain = styleChainResult.chain;
      let numPr: { numId: string; ilvl: number } | null = null;
      const numPrRange = pPrChildren.find((child) => child.name === 'w:numPr') ?? null;
      if (numPrRange) {
        const numId = directChildren(xml, numPrRange).find((child) => child.name === 'w:numId')?.attrs['w:val'];
        const ilvl = directChildren(xml, numPrRange).find((child) => child.name === 'w:ilvl')?.attrs['w:val'];
        if (numId !== undefined) {
          numPr = { numId, ilvl: ilvl !== undefined ? Number(ilvl) : 0 };
        }
      }
      let numberingView: Record<string, unknown> | null = null;
      if (numPr !== null) {
        if (numbering === null) {
          warnings.push({ code: 'missingNumbering', detail: `문단 ${index}에 번호 참조 numId=${numPr.numId}가 있으나 numbering 파트가 없다` });
        } else {
          numberingView = resolveNumbering(numbering, numPr.numId, numPr.ilvl);
          if (numberingView === null) {
            warnings.push({ code: 'missingNumbering', detail: `문단 ${index}의 번호 정의 numId=${numPr.numId}, ilvl=${numPr.ilvl}가 없다` });
          }
        }
      }
      const styleLayers = chain.map((id) => styles[id]?.pPr ?? null).filter((value): value is ParagraphFormatDelta => value !== null);
      const directPPr = parsePPrDelta(xml, pPr);
      const resolved = mergeParagraphFormat([parsedStyles.docDefaultsPPr, ...styleLayers, directPPr]);
      const runs = parseParagraphRuns(xml, paragraph, chain, styles, theme, parsedStyles.docDefaultsRPr, partName, pkg, drawingOrdinals);
      const text = runs
        .map((run) => (typeof run['text'] === 'string' ? (run['text'] as string) : ''))
        .join('');
      paragraphViews.push({
        index,
        text: record?.text ?? text,
        styleId,
        styleChain: chain,
        numPr,
        numbering: numberingView,
        resolved,
        runs,
        ref: objectRef('docx', {
          partName,
          kind: 'paragraph',
          locator: { paragraphIndex: index },
        }),
      });
    }
  }

  /* 표 */
  const tableView: Array<Record<string, unknown>> = [];
  if (wants('tables') && request.paragraphIndex === undefined) {
    let indices: number[];
    if (request.tableIndex !== undefined) {
      if (request.tableIndex < 0 || request.tableIndex >= directTables.length) {
        throw new PackageError('TARGET_NOT_FOUND', `표 ${request.tableIndex}이 없다`, { details: { tableIndex: request.tableIndex } });
      }
      indices = [request.tableIndex];
    } else {
      indices = directTables.map((_, index) => index);
    }
    for (const index of indices) {
      if (paragraphViews.length + tableView.length >= limit) {
        truncated = true;
        break;
      }
      const tbl = directTables[index]!;
      const tblChildren = directChildren(xml, tbl);
      const tblPr = tblChildren.find((child) => child.name === 'w:tblPr') ?? null;
      const styleId = tblPr ? directChildren(xml, tblPr).find((child) => child.name === 'w:tblStyle')?.attrs['w:val'] ?? null : null;
      const grid: number[] = [];
      const tblGrid = tblChildren.find((child) => child.name === 'w:tblGrid');
      if (tblGrid) {
        for (const col of directChildren(xml, tblGrid)) {
          if (col.name === 'w:gridCol') grid.push(Number(col.attrs['w:w'] ?? 0));
        }
      }
      const rows = tblChildren.filter((child) => child.name === 'w:tr');
      const cells: Array<Record<string, unknown>> = [];
      let maxCols = 0;
      for (let r = 0; r < rows.length; r += 1) {
        const tcs = directChildren(xml, rows[r]!).filter((child) => child.name === 'w:tc');
        maxCols = Math.max(maxCols, tcs.length);
        for (let c = 0; c < tcs.length; c += 1) {
          const tc = tcs[c]!;
          const tcPr = directChildren(xml, tc).find((child) => child.name === 'w:tcPr') ?? null;
          const tcPrChildren = tcPr ? directChildren(xml, tcPr) : [];
          const gridSpan = Math.max(1, Number(tcPrChildren.find((child) => child.name === 'w:gridSpan')?.attrs['w:val'] ?? 1) || 1);
          const vMergeRange = tcPrChildren.find((child) => child.name === 'w:vMerge');
          const vMerge: 'restart' | 'continue' | null = vMergeRange
            ? vMergeRange.attrs['w:val'] === 'restart'
              ? 'restart'
              : 'continue'
            : null;
          const hMerge = tcPrChildren.some((child) => child.name === 'w:hMerge');
          const tcWRange = tcPrChildren.find((child) => child.name === 'w:tcW');
          const width = tcWRange
            ? { type: tcWRange.attrs['w:type'] ?? null, w: Number(tcWRange.attrs['w:w'] ?? 0) }
            : null;
          const vAlignRange = tcPrChildren.find((child) => child.name === 'w:vAlign');
          const shdRange = tcPrChildren.find((child) => child.name === 'w:shd');
          const bordersRange = tcPrChildren.find((child) => child.name === 'w:tcBorders');
          let borders: Record<string, unknown> | null = null;
          if (bordersRange) {
            borders = {};
            for (const edge of directChildren(xml, bordersRange)) {
              borders[edge.name.replace(/^w:/, '')] = { ...edge.attrs };
            }
          }
          let coveredBy: { row: number; col: number } | null = null;
          if (vMerge === 'continue' || hMerge) {
            let originRow = r;
            while (originRow > 0 && vMerge === 'continue') break;
            coveredBy = { row: Math.max(0, originRow - 1), col: Math.max(0, c - 1) };
          }
          cells.push({
            row: r,
            col: c,
            gridSpan,
            vMerge,
            hMerge,
            width,
            coveredBy,
            vAlign: vAlignRange?.attrs['w:val'] ?? null,
            shading: shdRange ? { fill: shdRange.attrs['w:fill'] ?? null, color: shdRange.attrs['w:color'] ?? null, val: shdRange.attrs['w:val'] ?? null } : null,
            borders,
          });
        }
      }
      tableView.push({
        index,
        rows: rows.length,
        cols: grid.length > 0 ? grid.length : maxCols,
        styleId,
        gridColumns: grid,
        cells,
        ref: objectRef('docx', {
          partName,
          kind: 'table',
          locator: { tableIndex: index },
        }),
      });
    }
  }

  /* 그림 */
  const images = wants('images') ? parseImagesInPart(xml, partName, pkg) : [];

  /* 섹션 */
  let section: Record<string, unknown> | undefined;
  if (wants('sections') && isBody) {
    const sections = listSections(xml);
    section = {
      count: sections.length,
      sections: sections.map((entry) => ({
        index: entry.index,
        pageSize: entry.pageSize,
        margins: entry.margins,
        headerReferences: entry.headerReferences.map((reference) => ({
          ...reference,
          partName: (() => {
            const rel = pkg.relationshipsOf(mainPart).find((candidate) => candidate.id === reference.relId);
            return rel ? resolveTarget(mainPart, rel) : null;
          })(),
        })),
        footerReferences: entry.footerReferences.map((reference) => ({
          ...reference,
          partName: (() => {
            const rel = pkg.relationshipsOf(mainPart).find((candidate) => candidate.id === reference.relId);
            return rel ? resolveTarget(mainPart, rel) : null;
          })(),
        })),
      })),
    };
  }

  /* 머리글·바닥글 */
  let headersFooters: Array<Record<string, unknown>> | undefined;
  if (wants('headersFooters')) {
    headersFooters = [];
    for (const rel of pkg.relationshipsOf(mainPart)) {
      const isHeader = rel.type.endsWith('/header');
      const isFooter = rel.type.endsWith('/footer');
      if (!isHeader && !isFooter) continue;
      const target = resolveTarget(mainPart, rel);
      if (target === null || !pkg.has(target)) continue;
      headersFooters.push({
        partName: target,
        role: isHeader ? 'header' : 'footer',
        relId: rel.id,
        contentType: pkg.contentTypeOf(target),
      });
    }
  }

  return {
    format: 'docx',
    partName,
    isBody,
    ...(section !== undefined ? { section } : {}),
    ...(wants('theme') ? { theme: theme !== null ? { partName: themePart, colorScheme: theme.colorScheme, fontScheme: theme.fontScheme } : null } : {}),
    ...(wants('styles')
      ? {
          styles: Object.fromEntries(
            Object.entries(styles)
              .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
              .map(([id, def]) => [
                id,
                {
                  styleId: def.styleId,
                  type: def.type,
                  name: def.name,
                  basedOn: def.basedOn,
                  link: def.link,
                  next: def.next,
                  isDefault: def.isDefault,
                  qFormat: def.qFormat,
                  ...(def.pPr !== null ? { pPr: def.pPr } : {}),
                  ...(def.rPr !== null ? { rPr: def.rPr } : {}),
                  ...(def.tblPr ? { tblPr: def.tblPr } : {}),
                  ...(def.trPr ? { trPr: def.trPr } : {}),
                  ...(def.tcPr ? { tcPr: def.tcPr } : {}),
                },
              ]),
          ),
        }
      : {}),
    ...(wants('numbering') && numbering !== null ? { numbering: numbering.view } : {}),
    paragraphs: paragraphsForReadInspection(paragraphViews, request.paragraphIndex),
    tables: tableView,
    images,
    ...(headersFooters !== undefined ? { headersFooters } : {}),
    warnings,
    truncated,
  };
}

function paragraphsForReadInspection(
  views: Array<Record<string, unknown>>,
  paragraphIndex: number | undefined,
): Array<Record<string, unknown>> {
  void paragraphIndex;
  return views;
}

void iterTagsFrom;
