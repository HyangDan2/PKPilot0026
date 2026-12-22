/**
 * WO-UI-0001 REV.00 — Phase 2 (P1 Compact Office UI) 단위 검증.
 *
 * 코드·테스트로 증명하는 것:
 *  1. 일반/개발자 모드 기본값과 저장값 해석(요구사항 3).
 *  2. 표준 단축키 매핑과 입력 중 양보 규칙(요구사항 7).
 *  3. 화면 맞춤 배율 계산(요구사항 5).
 *  4. 일반 모드 문서 목록이 개발자 표면(파트·pkref)을 만들지 않음(요구사항 3·11).
 *  5. 줌 단계와 기존 '확대' 동작(100% → 120%) 보존(요구사항 5·7).
 *  6. HD2Lab 라이트/다크 토큰의 WCAG AA 대비비(요구사항 8).
 */
import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { fitScale } from '../../apps/workbench/src/lib/fit';
import { officeOutline, xlsxOutline, friendlyGroupLabel } from '../../apps/workbench/src/lib/outline';
import { isEditableTarget, shortcutFor } from '../../apps/workbench/src/lib/shortcuts';
import { parseUiMode } from '../../apps/workbench/src/lib/ui-mode';
import { ZOOM_STEPS, stepZoom } from '../../apps/workbench/src/components/Toolbar';

const here = dirname(fileURLToPath(import.meta.url));
const repoRoot = resolve(here, '../..');

describe('모드 — 일반/개발자', () => {
  it('기본값은 일반 사용자 모드다', () => {
    expect(parseUiMode(null)).toBe('standard');
    expect(parseUiMode(undefined)).toBe('standard');
    expect(parseUiMode('')).toBe('standard');
    expect(parseUiMode('DEVELOPER')).toBe('standard');
    expect(parseUiMode({ mode: 'developer' })).toBe('standard');
  });

  it('저장된 두 값만 인정한다', () => {
    expect(parseUiMode('standard')).toBe('standard');
    expect(parseUiMode('developer')).toBe('developer');
  });
});

describe('표준 단축키', () => {
  const combo = (key: string, extra: Record<string, boolean> = {}): boolean | string | null =>
    shortcutFor({ key, ctrlKey: true, ...extra });

  it('저장·되돌리기·다시 실행·열기·새 문서·굵게·줌', () => {
    expect(combo('s')).toBe('save');
    expect(combo('S')).toBe('save');
    expect(combo('z')).toBe('undo');
    expect(combo('z', { shiftKey: true })).toBe('redo');
    expect(combo('y')).toBe('redo');
    expect(combo('o')).toBe('open');
    expect(combo('n')).toBe('new');
    expect(combo('b')).toBe('bold');
    expect(combo('0')).toBe('zoom-fit');
    expect(combo('+')).toBe('zoom-in');
    expect(combo('=')).toBe('zoom-in');
    expect(combo('-')).toBe('zoom-out');
  });

  it('⌘ 조합도 같은 동작이다', () => {
    expect(shortcutFor({ key: 's', metaKey: true })).toBe('save');
    expect(shortcutFor({ key: 'z', metaKey: true })).toBe('undo');
  });

  it('보조키 없는 키·Alt 조합·미매핑 키는 동작하지 않는다', () => {
    expect(shortcutFor({ key: 's' })).toBeNull();
    expect(shortcutFor({ key: 's', ctrlKey: true, altKey: true })).toBeNull();
    // R1.3 Gate 2 — Ctrl+Shift+S는 파일 메뉴 '다른 이름으로 저장'에 연결된다.
    expect(shortcutFor({ key: 's', ctrlKey: true, shiftKey: true })).toBe('save-as');
    expect(shortcutFor({ key: 'q', ctrlKey: true })).toBeNull();
    expect(shortcutFor({ key: 'F2', ctrlKey: true })).toBeNull();
  });

  it('입력 요소에서는 편집 단축키를 양보한다(판정 함수)', () => {
    expect(isEditableTarget(null)).toBe(false);
    expect(isEditableTarget({} as EventTarget)).toBe(false);
  });
});

describe('화면 맞춤(Fit)', () => {
  it('스테이지 폭에 맞춰 줄이고 최대 100%를 넘지 않는다', () => {
    expect(fitScale(1440, 960)).toBe(1);
    expect(fitScale(960, 960)).toBeCloseTo(0.967, 3);
    expect(fitScale(390, 960)).toBeCloseTo(0.373, 3);
    expect(fitScale(390, 794)).toBeCloseTo(0.451, 3);
  });

  it('폭 0·아주 좁은 폭은 최소 배율로 방어한다', () => {
    expect(fitScale(0, 960)).toBe(0.2);
    expect(fitScale(10, 960)).toBe(0.2);
    expect(fitScale(390, 0)).toBe(0.2);
  });
});

describe('일반 모드 문서 목록', () => {
  it('시트 이름만 만들고 파트·pkref 같은 개발자 표면을 만들지 않는다', () => {
    const outline = xlsxOutline({ sheets: [{ name: '매출' }, { name: '일정' }] }, 1);
    expect(outline).toEqual([
      { id: 'outline:sheet:0', label: '매출', active: false },
      { id: 'outline:sheet:1', label: '일정', active: true },
    ]);
    for (const item of outline) {
      expect(JSON.stringify(item)).not.toMatch(/part|pkref|OPC|revision|functionId/i);
    }
  });

  it('PPTX·DOCX는 슬라이드·구역 이름만 남긴다', () => {
    const doc = {
      groups: () => [
        { label: '슬라이드 1', index: 0, partName: 'ppt/slides/slide1.xml', runCount: 3 },
        { label: '슬라이드 2', index: 1, partName: 'ppt/slides/slide2.xml', runCount: 1 },
      ],
    };
    const outline = officeOutline(doc as unknown as Parameters<typeof officeOutline>[0], 0);
    expect(outline.map((item) => item.label)).toEqual(['슬라이드 1', '슬라이드 2']);
    expect(outline[0]?.active).toBe(true);
    expect(JSON.stringify(outline)).not.toMatch(/partName|ppt\/slides|sha256/);
  });

  it('파트 파일명은 사용자 말로 바꾼다', () => {
    expect(friendlyGroupLabel('header1.xml')).toBe('머리말');
    expect(friendlyGroupLabel('header2.xml')).toBe('머리말 2');
    expect(friendlyGroupLabel('footer1.xml')).toBe('바닥글');
    expect(friendlyGroupLabel('document.xml')).toBe('본문');
    expect(friendlyGroupLabel('슬라이드 3')).toBe('슬라이드 3');
  });
});

describe('줌 단계', () => {
  it('기존 확대 동작(100% → 120%)을 보존한다', () => {
    expect(stepZoom(100, 1)).toBe(120);
    expect(stepZoom(100, -1)).toBe(80);
    expect(ZOOM_STEPS).toContain(120);
    expect(ZOOM_STEPS[0]).toBe(50);
    expect(ZOOM_STEPS[ZOOM_STEPS.length - 1]).toBe(200);
  });

  it('경계에서는 멈춘다', () => {
    expect(stepZoom(200, 1)).toBe(200);
    expect(stepZoom(50, -1)).toBe(50);
    expect(stepZoom(67, 1)).toBe(80);
  });
});

/* ── WCAG 대비비 ──────────────────────────────────────────────────── */

function luminance(hex: string): number {
  const value = hex.replace('#', '');
  const channels = [0, 2, 4].map((offset) => parseInt(value.slice(offset, offset + 2), 16) / 255);
  const linear = channels.map((channel) => (channel <= 0.04045 ? channel / 12.92 : ((channel + 0.055) / 1.055) ** 2.4));
  return 0.2126 * linear[0] + 0.7152 * linear[1] + 0.0722 * linear[2];
}

function contrast(a: string, b: string): number {
  const [high, low] = [luminance(a), luminance(b)].sort((left, right) => right - left);
  return (high + 0.05) / (low + 0.05);
}

interface ThemeTokens {
  readonly values: Record<string, string>;
}

function parseColor(raw: string, surface: string): { r: number; g: number; b: number } | null {
  const hex = raw.match(/^#([0-9a-fA-F]{6})$/);
  if (hex !== null) {
    const value = hex[1] as string;
    return {
      r: parseInt(value.slice(0, 2), 16),
      g: parseInt(value.slice(2, 4), 16),
      b: parseInt(value.slice(4, 6), 16),
    };
  }
  const rgb = raw.match(/^rgb\(\s*([\d.]+)\s+([\d.]+)\s+([\d.]+)(?:\s*\/\s*([\d.]+%?))?\s*\)$/);
  if (rgb === null) return null;
  const alpha = rgb[4] === undefined ? 1 : (rgb[4] as string).endsWith('%') ? Number((rgb[4] as string).slice(0, -1)) / 100 : Number(rgb[4]);
  const base = parseColor(surface, '#ffffff');
  if (base === null) return null;
  const mix = (channel: string, underneath: number): number =>
    Math.round(Number(channel) * alpha + underneath * (1 - alpha));
  return { r: mix(rgb[1] as string, base.r), g: mix(rgb[2] as string, base.g), b: mix(rgb[3] as string, base.b) };
}

function readTokens(): Record<'light' | 'dark', ThemeTokens> {
  const css = readFileSync(resolve(repoRoot, 'apps/workbench/src/styles/tokens.css'), 'utf8');
  const block = (start: string): Record<string, string> => {
    const index = css.indexOf(start);
    if (index < 0) throw new Error(`토큰 블록을 찾지 못함: ${start}`);
    const end = css.indexOf('}', index);
    const body = css.slice(index, end);
    const values: Record<string, string> = {};
    for (const match of body.matchAll(/--([a-z0-9-]+):\s*(#[0-9a-fA-F]{3,8}|rgb\([^)]*\));/g)) {
      values[match[1] as string] = match[2] as string;
    }
    return values;
  };
  return {
    light: { values: block(":root,\n:root[data-theme='light']") },
    dark: { values: block(":root[data-theme='dark']") },
  };
}

describe('HD2Lab 테마 접근성 대비비 (WCAG AA)', () => {
  const tokens = readTokens();

  const pairs: ReadonlyArray<{ fg: string; bg: string; min: number; label: string }> = [
    { fg: 'text', bg: 'surface', min: 4.5, label: '본문 / 카드' },
    { fg: 'text-body', bg: 'surface', min: 4.5, label: '본문 보조 / 카드' },
    { fg: 'muted', bg: 'surface', min: 4.5, label: '약한 글자 / 카드' },
    { fg: 'text-secondary', bg: 'surface', min: 4.5, label: '보조 글자 / 카드' },
    { fg: 'on-accent', bg: 'accent', min: 4.5, label: '버튼 글자 / 강조면' },
    { fg: 'accent-text', bg: 'accent-soft', min: 4.5, label: '강조 글자 / 강조 배경' },
    { fg: 'ok', bg: 'surface', min: 4.5, label: '성공 / 카드' },
    { fg: 'ok', bg: 'ok-soft', min: 4.5, label: '성공 / 성공 배경' },
    { fg: 'warn', bg: 'surface', min: 4.5, label: '경고 / 카드' },
    { fg: 'warn', bg: 'warn-soft', min: 4.5, label: '경고 / 경고 배경' },
    { fg: 'danger', bg: 'surface', min: 4.5, label: '오류 / 카드' },
    { fg: 'danger', bg: 'danger-soft', min: 4.5, label: '오류 / 오류 배경' },
    { fg: 'info', bg: 'surface', min: 4.5, label: '정보 / 카드' },
    { fg: 'info', bg: 'info-soft', min: 4.5, label: '정보 / 정보 배경' },
  ];

  for (const theme of ['light', 'dark'] as const) {
    it(`${theme} — 작은 텍스트 조합이 모두 4.5:1 이상`, () => {
      const values = tokens[theme].values;
      const surface = values['surface'] ?? '#ffffff';
      const failures: string[] = [];
      for (const pair of pairs) {
        const fgRaw = values[pair.fg];
        const bgRaw = values[pair.bg];
        if (fgRaw === undefined || bgRaw === undefined) {
          failures.push(`${pair.label}: 토큰 없음(${pair.fg}/${pair.bg})`);
          continue;
        }
        const fg = parseColor(fgRaw, surface);
        const bg = parseColor(bgRaw, surface);
        if (fg === null || bg === null) {
          failures.push(`${pair.label}: 색 해석 실패(${fgRaw} / ${bgRaw})`);
          continue;
        }
        const toHex = (color: { r: number; g: number; b: number }): string =>
          `#${[color.r, color.g, color.b].map((channel) => channel.toString(16).padStart(2, '0')).join('')}`;
        const ratio = contrast(toHex(fg), toHex(bg));
        if (ratio < pair.min) failures.push(`${pair.label}: ${ratio.toFixed(2)} < ${pair.min}`);
      }
      expect(failures).toEqual([]);
    });
  }
});
