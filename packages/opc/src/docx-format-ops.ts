/**
 * DOCX 문단 서식 · 페이지 나누기 · 표 열 삽입/삭제 — R1.3 Contract v1.3.0 (WO-R13-A).
 *
 * 외과적 원칙: 대상 문단(`w:p`)·표(`w:tbl`) 안만 바꾼다. 같은 파트의 다른 문단·표·헤더/푸터·
 * 관계·패키지 파트는 건드리지 않는다. 병합 셀(gridSpan·vMerge)이 있는 표는 열 편집을
 * `PackageError('UNSUPPORTED_FEATURE')`로 명시 거부한다.
 */
import { PackageError } from './errors.js';
import { directChildren, findElement, type ElementRange } from './element.js';
import { docxTableRowRanges, listParagraphs, listTables } from './docx-xml.js';
import { escapeXmlAttr } from './xml.js';

export type DocxTextAlign = 'left' | 'center' | 'right' | 'both';

export interface DocxParagraphFormatOptions {
  readonly align?: DocxTextAlign;
  /** `null`이면 w:pStyle을 제거한다. */
  readonly styleId?: string | null;
  readonly fontFamily?: string;
  readonly fontSizePt?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  /** `#RRGGBB` 또는 `RRGGBB`, null이면 w:color 제거. */
  readonly color?: string | null;
}

export interface DocxParagraphFormatOutcome {
  readonly xml: string;
  readonly changed: boolean;
  readonly runs: number;
}

const ALIGN_TO_W: Readonly<Record<DocxTextAlign, string>> = {
  left: 'left',
  center: 'center',
  right: 'right',
  both: 'both',
};

const RPR_ORDER = [
  'rStyle',
  'rFonts',
  'b',
  'bCs',
  'i',
  'iCs',
  'caps',
  'smallCaps',
  'strike',
  'dstrike',
  'outline',
  'shadow',
  'emboss',
  'imprint',
  'noProof',
  'snapToGrid',
  'vanish',
  'webHidden',
  'color',
  'spacing',
  'w',
  'kern',
  'position',
  'sz',
  'szCs',
  'highlight',
  'u',
  'effect',
  'bdr',
  'shd',
  'fitText',
  'vertAlign',
  'rtl',
  'cs',
  'em',
  'lang',
  'eastAsianLayout',
  'specVanish',
  'oMath',
];

const PPR_ORDER = [
  'pStyle',
  'keepNext',
  'keepLines',
  'pageBreakBefore',
  'framePr',
  'widowControl',
  'numPr',
  'suppressLineNumbers',
  'pBdr',
  'shd',
  'tabs',
  'suppressAutoHyphens',
  'kinsoku',
  'wordWrap',
  'overflowPunct',
  'topLinePunct',
  'autoSpaceDE',
  'autoSpaceDN',
  'bidi',
  'adjustRightInd',
  'snapToGrid',
  'spacing',
  'ind',
  'contextualSpacing',
  'mirrorIndents',
  'suppressOverlap',
  'jc',
  'textDirection',
  'textAlignment',
  'textboxTightWrap',
  'outlineLvl',
  'divId',
  'cnfStyle',
  'rPr',
  'sectPr',
  'pPrChange',
];

function localOf(name: string): string {
  const index = name.indexOf(':');
  return index < 0 ? name : name.slice(index + 1);
}

function findTopLevel(inner: string, localNames: readonly string[]): { start: number; end: number } | null {
  const names = new Set(localNames);
  const wrapper = `<x>${inner}</x>`;
  const range: ElementRange = {
    name: 'x',
    start: 0,
    end: wrapper.length,
    innerStart: 3,
    innerEnd: wrapper.length - 4,
    selfClosing: false,
    openTag: '<x>',
    attrs: {},
  };
  // 이름은 로컬명 기준으로 비교한다 — 실제 자식 태그명은 `w:i`, `w:jc`처럼 접두사가 붙는다.
  for (const child of directChildren(wrapper, range)) {
    if (names.has(localOf(child.name))) return { start: child.start - 3, end: child.end - 3 };
  }
  return null;
}

/** rPr/pPr 내부의 자식 하나를 스키마 순서에 맞게 교체·삽입한다. `snippets`는 이름→XML 조각. */
function upsertOrdered(
  inner: string,
  localName: string,
  snippet: string | null,
  order: readonly string[],
): string {
  const existing = findTopLevel(inner, [localName]);
  if (existing) {
    if (snippet === null) return inner.slice(0, existing.start) + inner.slice(existing.end);
    return inner.slice(0, existing.start) + snippet + inner.slice(existing.end);
  }
  if (snippet === null) return inner;
  const wrapper = `<x>${inner}</x>`;
  const range: ElementRange = {
    name: 'x',
    start: 0,
    end: wrapper.length,
    innerStart: 3,
    innerEnd: wrapper.length - 4,
    selfClosing: false,
    openTag: '<x>',
    attrs: {},
  };
  const targetOrder = order.indexOf(localName);
  for (const child of directChildren(wrapper, range)) {
    const index = order.indexOf(localOf(child.name));
    if (index > targetOrder) {
      const at = child.start - 3;
      return inner.slice(0, at) + snippet + inner.slice(at);
    }
  }
  return inner + snippet;
}

function normalizeHex(input: string, field: string): string {
  const value = input.trim().replace(/^#/, '').toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(value)) {
    throw new PackageError('INVALID_REQUEST', `${field} 색상은 #RRGGBB 형식이어야 한다: ${input}`);
  }
  return value;
}

function applyRPrOptions(rPrInner: string, options: DocxParagraphFormatOptions, hex: string | null | undefined): string {
  let inner = rPrInner;
  if (options.fontFamily !== undefined) {
    const family = escapeXmlAttr(options.fontFamily);
    inner = upsertOrdered(
      inner,
      'rFonts',
      `<w:rFonts w:ascii="${family}" w:hAnsi="${family}" w:eastAsia="${family}" w:cs="${family}"/>`,
      RPR_ORDER,
    );
  }
  if (options.bold !== undefined) {
    inner = upsertOrdered(inner, 'b', options.bold ? '<w:b/>' : '<w:b w:val="0"/>', RPR_ORDER);
  }
  if (options.italic !== undefined) {
    inner = upsertOrdered(inner, 'i', options.italic ? '<w:i/>' : '<w:i w:val="0"/>', RPR_ORDER);
  }
  if (hex !== undefined) {
    inner = upsertOrdered(inner, 'color', hex === null ? null : `<w:color w:val="${hex}"/>`, RPR_ORDER);
  }
  if (options.fontSizePt !== undefined) {
    const half = String(Math.round(options.fontSizePt * 2));
    inner = upsertOrdered(inner, 'sz', `<w:sz w:val="${half}"/>`, RPR_ORDER);
    inner = upsertOrdered(inner, 'szCs', `<w:szCs w:val="${half}"/>`, RPR_ORDER);
  }
  if (options.underline !== undefined) {
    inner = upsertOrdered(
      inner,
      'u',
      options.underline ? '<w:u w:val="single"/>' : '<w:u w:val="none"/>',
      RPR_ORDER,
    );
  }
  return inner;
}

/** 문단 하나(`w:p` 범위)의 서식을 바꾼다. 문단 정렬·스타일 + 문단 안 모든 런의 글꼴 서식. */
export function formatDocxParagraphInXml(
  xml: string,
  paragraph: ElementRange,
  options: DocxParagraphFormatOptions,
): DocxParagraphFormatOutcome {
  const hex =
    options.color === undefined ? undefined : options.color === null ? null : normalizeHex(options.color, 'color');
  const raw = xml.slice(paragraph.start, paragraph.end);
  if (raw.trimEnd().endsWith('/>') && raw.startsWith('<w:p')) {
    // self-closing 문단은 펼쳐서 처리한다.
    const open = raw.replace(/\s*\/\s*$/, '>');
    const expanded = `${open}</w:p>`;
    const nextXml = xml.slice(0, paragraph.start) + expanded + xml.slice(paragraph.end);
    return formatDocxParagraphInXml(
      nextXml,
      {
        ...paragraph,
        end: paragraph.start + expanded.length,
        selfClosing: false,
        innerStart: paragraph.start + open.length,
        innerEnd: paragraph.start + open.length,
      },
      options,
    );
  }
  const openTag = raw.slice(0, raw.indexOf('>') + 1);
  const localParagraph: ElementRange = {
    name: 'w:p',
    start: 0,
    end: raw.length,
    innerStart: openTag.length,
    innerEnd: raw.length - '</w:p>'.length,
    selfClosing: false,
    openTag,
    attrs: {},
  };

  const hasPPrWork = options.align !== undefined || options.styleId !== undefined;
  const hasRunWork =
    options.fontFamily !== undefined ||
    options.fontSizePt !== undefined ||
    options.bold !== undefined ||
    options.italic !== undefined ||
    options.underline !== undefined ||
    hex !== undefined;

  const runs = directChildren(raw, localParagraph, new Set(['w:r']));
  let next = raw;
  if (hasRunWork) {
    for (const run of [...runs].sort((a, b) => b.start - a.start)) {
      const rPrs = directChildren(next, run, new Set(['w:rPr']));
      const rPr = rPrs[0];
      if (rPr) {
        const inner = rPr.selfClosing ? '' : next.slice(rPr.innerStart, rPr.innerEnd);
        const updated = applyRPrOptions(inner, options, hex);
        if (rPr.selfClosing) {
          const expanded = `${rPr.openTag.replace(/\s*\/\s*$/, '>')}${updated}</w:rPr>`;
          next = next.slice(0, rPr.start) + expanded + next.slice(rPr.end);
        } else if (updated !== inner) {
          next = next.slice(0, rPr.innerStart) + updated + next.slice(rPr.innerEnd);
        }
      } else {
        const inner = applyRPrOptions('', options, hex);
        const snippet = `<w:rPr>${inner}</w:rPr>`;
        next = next.slice(0, run.innerStart) + snippet + next.slice(run.innerStart);
      }
    }
  }
  if (hasPPrWork) {
    const paraRange: ElementRange = { ...localParagraph, end: next.length, innerEnd: next.length - '</w:p>'.length };
    const pPr = directChildren(next, paraRange, new Set(['w:pPr']))[0];
    const ensureInner = (inner: string): string => {
      let out = inner;
      if (options.styleId !== undefined) {
        out = upsertOrdered(
          out,
          'pStyle',
          options.styleId === null ? null : `<w:pStyle w:val="${escapeXmlAttr(options.styleId)}"/>`,
          PPR_ORDER,
        );
      }
      if (options.align !== undefined) {
        out = upsertOrdered(out, 'jc', `<w:jc w:val="${ALIGN_TO_W[options.align]}"/>`, PPR_ORDER);
      }
      return out;
    };
    if (pPr) {
      const inner = pPr.selfClosing ? '' : next.slice(pPr.innerStart, pPr.innerEnd);
      const updated = ensureInner(inner);
      if (pPr.selfClosing) {
        const expanded = `<w:pPr>${updated}</w:pPr>`;
        next = next.slice(0, pPr.start) + expanded + next.slice(pPr.end);
      } else if (updated !== inner) {
        next = next.slice(0, pPr.innerStart) + updated + next.slice(pPr.innerEnd);
      }
    } else {
      const snippet = `<w:pPr>${ensureInner('')}</w:pPr>`;
      next = next.slice(0, paraRange.innerStart) + snippet + next.slice(paraRange.innerStart);
    }
  }
  if (next === raw) return { xml, changed: false, runs: runs.length };
  return { xml: xml.slice(0, paragraph.start) + next + xml.slice(paragraph.end), changed: true, runs: runs.length };
}

/** 페이지 나누기 문단을 `index`(0부터) 앞에 넣는다. 없으면 본문 끝(마지막 문단 뒤·sectPr 앞). */
export function insertDocxPageBreak(
  documentXml: string,
  index?: number | null,
): { xml: string; index: number } {
  const snippet = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  const paragraphs = listParagraphs(documentXml);
  const body = findElement(documentXml, 'w:body');
  if (!body) throw new PackageError('TARGET_NOT_FOUND', '본문(w:body)이 없는 문서다');
  if (index !== undefined && index !== null) {
    const target = paragraphs[index];
    if (!target) {
      throw new PackageError('TARGET_NOT_FOUND', `문단 ${index}번이 없다(총 ${paragraphs.length}개)`);
    }
    return {
      xml: documentXml.slice(0, target.range.start) + snippet + documentXml.slice(target.range.start),
      index,
    };
  }
  const bodySectPr = directChildren(documentXml, body, new Set(['w:sectPr']))[0];
  if (bodySectPr) {
    return {
      xml: documentXml.slice(0, bodySectPr.start) + snippet + documentXml.slice(bodySectPr.start),
      index: paragraphs.length,
    };
  }
  return { xml: documentXml.slice(0, body.innerEnd) + snippet + documentXml.slice(body.innerEnd), index: paragraphs.length };
}

/* ── 표 열 삽입/삭제 ─────────────────────────────────────────────── */

interface TableGridInfo {
  readonly table: ReturnType<typeof listTables>[number];
  readonly rows: ElementRange[];
  readonly cellsByRow: ElementRange[][];
  readonly grid: ElementRange | null;
  readonly gridCols: ElementRange[];
}

function tableGridInfo(xml: string, tableIndex: number): TableGridInfo {
  const table = listTables(xml)[tableIndex];
  if (!table) throw new PackageError('TARGET_NOT_FOUND', `표 ${tableIndex}번이 없다`);
  const rows = docxTableRowRanges(xml, table);
  const cellsByRow = rows.map((row) => directChildren(xml, row, new Set(['w:tc'])));
  const grid = directChildren(xml, table.range, new Set(['w:tblGrid']))[0] ?? null;
  const gridCols = grid ? directChildren(xml, grid, new Set(['w:gridCol'])) : [];
  // 병합 셀(gridSpan/vMerge)이 있으면 열 구조를 안전하게 옮길 수 없다 — 명시 거부.
  const tableXml = xml.slice(table.range.start, table.range.end);
  if (/<w:gridSpan\b/.test(tableXml) || /<w:vMerge\b/.test(tableXml)) {
    throw new PackageError('UNSUPPORTED_FEATURE', '병합 셀(gridSpan·vMerge)이 있는 표는 열을 삽입·삭제할 수 없다', {
      details: { feature: 'table.column', reason: 'merged-cells' },
    });
  }
  if (!grid || gridCols.length === 0) {
    throw new PackageError('UNSUPPORTED_FEATURE', 'w:tblGrid가 없는 표는 열을 삽입·삭제할 수 없다', {
      details: { feature: 'table.column', reason: 'missing-grid' },
    });
  }
  if (cellsByRow.some((cells) => cells.length !== gridCols.length)) {
    throw new PackageError('UNSUPPORTED_FEATURE', '행마다 셀 수가 tblGrid와 다른 비정형 표는 열을 삽입·삭제할 수 없다', {
      details: { feature: 'table.column', reason: 'irregular-row' },
    });
  }
  return { table, rows, cellsByRow, grid, gridCols };
}

/** 표에 열을 하나 넣는다. `at`(0부터) 열 뒤에, `templateCol` 열 구조를 복제하고 텍스트는 비운다. */
export function docxInsertTableColumn(
  documentXml: string,
  tableIndex: number,
  options: { at?: number; templateCol?: number } = {},
): { xml: string; cols: number } {
  const info = tableGridInfo(documentXml, tableIndex);
  const cols = info.gridCols.length;
  const at = Math.min(Math.max(options.at ?? cols - 1, 0), cols - 1);
  const templateCol = Math.min(Math.max(options.templateCol ?? at, 0), cols - 1);
  const gridTemplate = documentXml.slice(info.gridCols[templateCol]!.start, info.gridCols[templateCol]!.end);
  const replacements: Array<{ start: number; end: number; text: string }> = [];
  replacements.push({
    start: info.gridCols[at]!.end,
    end: info.gridCols[at]!.end,
    text: gridTemplate,
  });
  for (const cells of info.cellsByRow) {
    const template = documentXml.slice(cells[templateCol]!.start, cells[templateCol]!.end);
    const clone = template
      .replace(/<w:t\b[^>]*>[^<]*<\/w:t>/g, '<w:t xml:space="preserve"></w:t>')
      .replace(/<w:vMerge\b[^>]*\/>/g, '')
      .replace(/<w:gridSpan\b[^>]*\/>/g, '');
    const anchor = cells[at]!;
    replacements.push({ start: anchor.end, end: anchor.end, text: clone });
  }
  let next = documentXml;
  for (const replacement of replacements.sort((a, b) => b.start - a.start)) {
    next = next.slice(0, replacement.start) + replacement.text + next.slice(replacement.end);
  }
  return { xml: next, cols: cols + 1 };
}

/** 표에서 열 하나를 지운다. 마지막 남은 열은 지울 수 없다. */
export function docxDeleteTableColumn(documentXml: string, tableIndex: number, col: number): { xml: string; cols: number } {
  const info = tableGridInfo(documentXml, tableIndex);
  const cols = info.gridCols.length;
  if (cols <= 1) {
    throw new PackageError('INVALID_REQUEST', '표의 마지막 열은 삭제할 수 없다');
  }
  if (!Number.isInteger(col) || col < 0 || col >= cols) {
    throw new PackageError('TARGET_NOT_FOUND', `col=${col} 열이 없다(총 ${cols}개)`);
  }
  const removals: Array<{ start: number; end: number }> = [
    { start: info.gridCols[col]!.start, end: info.gridCols[col]!.end },
  ];
  for (const cells of info.cellsByRow) {
    const cell = cells[col]!;
    removals.push({ start: cell.start, end: cell.end });
  }
  let next = documentXml;
  for (const removal of removals.sort((a, b) => b.start - a.start)) {
    next = next.slice(0, removal.start) + next.slice(removal.end);
  }
  return { xml: next, cols: cols - 1 };
}
