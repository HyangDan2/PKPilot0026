/**
 * DOCX 페이지 시트 계산 — R1.3 Gate 1 (W1·W2).
 *
 * 문서의 실제 섹션 페이지 크기·여백(twips)을 화면 px로 바꾸고, 측정한 블록 높이로
 * **근사 페이지**를 나눈다. Word와 같은 정밀 조판을 흉내 내지 않는다(블록은 페이지
 * 사이에서 쪼개지 않고, 한 페이지보다 큰 블록은 자기 페이지에서 넘친다).
 * 페이지 나눔은 명시적 섹션 나눔(`hasSectionBreak`)과 측정 높이 두 가지로만 정한다.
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
  /** 이 블록 뒤에서 페이지를 넘긴다(섹션 나눔 문단). */
  readonly endsPage: boolean;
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
