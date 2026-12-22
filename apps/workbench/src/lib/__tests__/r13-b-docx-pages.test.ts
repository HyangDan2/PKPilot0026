import { describe, expect, it } from 'vitest';

import {
  DOCX_A4_TWIPS,
  DOCX_DEFAULT_MARGINS,
  TWIPS_PER_PX,
  pageMetricsFromSection,
  paginateDocx,
} from '../docx-pages';

describe('R1.3 — DOCX 페이지 지표 (docx-pages)', () => {
  it('섹션 페이지 크기·여백(twips)을 그대로 쓰고 96dpi 픽셀 환산이 맞다', () => {
    const metrics = pageMetricsFromSection({
      pageSize: { width: 11906, height: 16838, orientation: 'portrait' },
      margins: { top: 1440, bottom: 1440, left: 1800, right: 1800 },
    });
    expect(metrics.defaulted).toBe(false);
    expect(metrics.widthTwips).toBe(11906);
    expect(metrics.heightTwips).toBe(16838);
    expect(metrics.margins).toEqual({ top: 1440, right: 1800, bottom: 1440, left: 1800 });
    expect(Math.round(metrics.widthTwips / TWIPS_PER_PX)).toBe(794);
    expect(Math.round(metrics.heightTwips / TWIPS_PER_PX)).toBe(1123);
  });

  it('섹션이 없으면 A4 + 1인치 여백 기본값으로 표시한다(defaulted)', () => {
    const metrics = pageMetricsFromSection(null);
    expect(metrics.defaulted).toBe(true);
    expect(metrics.widthTwips).toBe(DOCX_A4_TWIPS.width);
    expect(metrics.heightTwips).toBe(DOCX_A4_TWIPS.height);
    expect(metrics.margins).toEqual(DOCX_DEFAULT_MARGINS);
  });

  it('가로 문서는 폭·높이를 그대로 유지한다(방향은 엔진 pgSz가 정본)', () => {
    const metrics = pageMetricsFromSection({
      pageSize: { width: 16838, height: 11906, orientation: 'landscape' },
      margins: null,
    });
    expect(metrics.widthTwips).toBe(16838);
    expect(metrics.heightTwips).toBe(11906);
    expect(metrics.margins).toEqual(DOCX_DEFAULT_MARGINS);
  });

  it('측정 높이로 페이지를 나누고 블록은 쪼개지 않는다', () => {
    const blocks = [
      { key: 'p-0', heightPx: 100, endsPage: false },
      { key: 'p-1', heightPx: 100, endsPage: false },
      { key: 'p-2', heightPx: 100, endsPage: false },
      { key: 'p-3', heightPx: 60, endsPage: false },
    ];
    const result = paginateDocx(blocks, 250);
    expect(result.pages).toEqual([[0, 1], [2, 3]]);
    expect(result.approximate).toBe(true);
  });

  it('섹션 나눔 문단은 페이지를 닫고, 빈 문서는 1장이다', () => {
    const blocks = [
      { key: 'p-0', heightPx: 50, endsPage: true },
      { key: 'p-1', heightPx: 50, endsPage: false },
    ];
    expect(paginateDocx(blocks, 800).pages).toEqual([[0], [1]]);
    expect(paginateDocx([], 800).pages).toEqual([[]]);
  });

  it('한 페이지보다 큰 블록은 자기 페이지를 차지한다(넘치더라도 잘라내지 않는다)', () => {
    const blocks = [
      { key: 'p-0', heightPx: 900, endsPage: false },
      { key: 'p-1', heightPx: 100, endsPage: false },
    ];
    expect(paginateDocx(blocks, 500).pages).toEqual([[0], [1]]);
  });
});
