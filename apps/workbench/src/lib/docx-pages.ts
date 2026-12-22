/**
 * DOCX 페이지 시트 계산 — R1.3 Gate 1 (W1·W2).
 *
 * 문서의 실제 섹션 페이지 크기·여백(twips)을 화면 px로 바꾸고, 측정한 블록 높이로
 * **근사 페이지**를 나눈다. Word와 같은 정밀 조판을 흉내 내지 않는다(블록은 페이지
 * 사이에서 쪼개지 않고, 한 페이지보다 큰 블록은 자기 페이지에서 넘친다).
 * 페이지 나눔은 ① 명시적 섹션 나눔(`hasSectionBreak`) ② 명시적 페이지 나누기 문단
 * (`docx.pageBreak.insert`가 넣는 `<w:br w:type="page"/>` 문단) ③ 문단 앞 페이지 나눔
 * (`w:pageBreakBefore`) ④ 측정 높이 — 네 가지로만 정한다.
 */

/** 96dpi 기준 1px = 15 twips (1인치 = 1440 twips = 96px). */
export const TWIPS_PER_PX = 15;

export interface DocxPageMargins {
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly left: number;
}

export interface DocxPageMetrics {
  /** w:pgSz (twips). */
  readonly widthTwips: number;
  readonly heightTwips: number;
  /** w:pgMar (twips) — 없으면 기본값. */
  readonly margins: DocxPageMargins;
  /** true면 문서에 w:pgSz가 없어 A4 기본값을 쓴 것이다. */
  readonly defaulted: boolean;
}

export const DOCX_A4_TWIPS = { width: 11906, height: 16838 } as const;
export const DOCX_DEFAULT_MARGINS: DocxPageMargins = { top: 1440, right: 1440, bottom: 1440, left: 1440 };

/** `docx.section.inspect`의 섹션 뷰(필요한 부분만). */
export interface DocxSectionLike {
  readonly pageSize: { readonly width: number; readonly height: number; readonly orientation?: string | null } | null;
  readonly margins: Readonly<Record<string, number>> | null;
}

/** 섹션 뷰 → 화면 계산용 페이지 지표. 없으면 A4 + 1인치 여백. */
export function pageMetricsFromSection(section: DocxSectionLike | null | undefined): DocxPageMetrics {
  const widthTwips =
    section?.pageSize !== null && section?.pageSize !== undefined && section.pageSize.width > 0
      ? Math.round(section.pageSize.width)
      : DOCX_A4_TWIPS.width;
  const heightTwips =
    section?.pageSize !== null && section?.pageSize !== undefined && section.pageSize.height > 0
      ? Math.round(section.pageSize.height)
      : DOCX_A4_TWIPS.height;
  const defaulted = section?.pageSize === null || section?.pageSize === undefined;
  const raw = section?.margins ?? null;
  const pick = (key: keyof DocxPageMargins): number => {
    const value = raw?.[key];
    return typeof value === 'number' && Number.isFinite(value) && value >= 0 ? Math.round(value) : DOCX_DEFAULT_MARGINS[key];
  };
  return {
    widthTwips,
    heightTwips,
    margins: { top: pick('top'), right: pick('right'), bottom: pick('bottom'), left: pick('left') },
    defaulted,
  };
}

export interface DocxBlockMeasure {
  readonly key: string;
  /** 측정 높이(px, 현재 배율 기준). 0 이하면 최소 높이로 본다. */
  readonly heightPx: number;
  /** 이 블록 뒤에서 페이지를 넘긴다(섹션 나눔 문단 · 명시적 페이지 나누기 문단). */
  readonly endsPage: boolean;
  /** 이 블록 앞에서 페이지를 넘긴다(w:pageBreakBefore). */
  readonly startsPage?: boolean;
}

/** 페이지 나누기 판정에 필요한 문단 조각(엔진 `docx.render.inspect`의 문단·런 종류). */
export interface DocxParagraphBreakLike {
  readonly text: string;
  readonly runs: readonly { readonly kind: string }[];
}

/**
 * 명시적 페이지 나누기 문단인가 — 엔진 `docx.pageBreak.insert`가 넣는
 * `<w:p><w:r><w:br w:type="page"/></w:r></w:p>` 문단(텍스트 없이 break 런만 있는 문단)이다.
 * 엔진 `docx.render.inspect`는 `w:br`을 `kind:'break'` 런으로 보고하므로, 텍스트가 비어 있고
 * 모든 런이 break인 문단을 페이지 나누기로 본다(빈 문단은 런이 없어 해당하지 않는다).
 */
export function isExplicitPageBreakParagraph(paragraph: DocxParagraphBreakLike): boolean {
  if (paragraph.text !== '') return false;
  if (paragraph.runs.length === 0) return false;
  return paragraph.runs.every((run) => run.kind === 'break');
}

export interface DocxPageBreakdown {
  /** 페이지마다 포함된 블록 인덱스(0부터). 블록이 없으면 페이지 1장에 빈 배열. */
  readonly pages: readonly (readonly number[])[];
  /** 근사 계산임을 알리는 플래그 — 화면 각주에 표시. */
  readonly approximate: true;
}

/**
 * 측정 높이로 블록을 페이지에 나눈다.
 * - 빈 문서 → `[[]]` (1장).
 * - 블록은 페이지 사이에서 쪼개지 않는다. 한 페이지보다 큰 블록은 자기 페이지를 차지한다.
 * - `endsPage` 블록은 그 페이지를 닫는다(뒤가 비면 빈 페이지를 만들지 않는다).
 */
export function paginateDocx(blocks: readonly DocxBlockMeasure[], contentHeightPx: number): DocxPageBreakdown {
  const limit = Math.max(1, contentHeightPx);
  if (blocks.length === 0) return { pages: [[]], approximate: true };
  const pages: number[][] = [];
  let current: number[] = [];
  let used = 0;
  for (let index = 0; index < blocks.length; index += 1) {
    const block = blocks[index]!;
    const height = Math.max(1, block.heightPx);
    if (block.startsPage === true && current.length > 0) {
      pages.push(current);
      current = [];
      used = 0;
    }
    if (current.length > 0 && used + height > limit) {
      pages.push(current);
      current = [];
      used = 0;
    }
    current.push(index);
    used += height;
    if (block.endsPage) {
      pages.push(current);
      current = [];
      used = 0;
    }
  }
  if (current.length > 0) pages.push(current);
  return { pages, approximate: true };
}
