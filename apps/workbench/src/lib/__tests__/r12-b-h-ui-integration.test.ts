/**
 * R1.2 H-1/H-2/H-3 — Workbench UI 연동 단위 테스트(Contract v1.2.0).
 *
 *  - H-1: `pptx.render.inspect`·`docx.render.inspect` 응답 → 런 시각 속성(굵게·기울임·밑줄·색·
 *         글꼴 크기·하이퍼링크·형광펜·위첨자) 매핑, 그룹 `transform.resolved` 좌표 배치(퇴화 그룹 자식 제외).
 *  - H-2: `xlsx.sheet.rename`의 `rewritten`·`meta.unsupported` → 사용자 피드백 문장.
 *  - H-3: `xlsx.styles.compact` 결과 → 상태 메시지.
 *
 * 모든 값은 공용 엔진의 읽기 전용 inspect·계약 함수 호출 결과에서만 나온다(Workbench ZIP/XML 직접 수정 0줄).
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { XlsxDocument } from '@pkpilot0026/xlsx/session';

import { openOfficeDocument } from '../office';
import { buildSlidePreview } from '../preview';
import { buildSlidePreviewWithRender } from '../preview-render';
import {
  docxParagraphsByIndex,
  docxRunVisual,
  highlightCss,
  inspectDocxRender,
  inspectPptxRender,
  pptxRunVisual,
  pptxShapesById,
  runVisualCss,
  runVisualDataAttrs,
} from '../render-inspect';
import type { DocxRunFormat, PptxRunFormat, PptxRenderInspectValue } from '../render-inspect';
import { describeSheetRename, describeStylesCompact } from '../xlsx-session';

const fixture = (path: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../../../fixtures/${path}`, import.meta.url))));

const PPTX = fixture('pptx/complex-deck.pptx');
const PPTX_SHAPES = fixture('pptx/golden/10-shapes.pptx');
const DOCX = fixture('docx/complex-report.docx');
const XLSX_DEMO = fixture('xlsx/demo-workbook.xlsx');
const XLSX_ADVANCED = fixture('xlsx/advanced-workbook.xlsx');

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i += 1) if (a[i] !== b[i]) return false;
  return true;
}

const PPTX_FORMAT: PptxRunFormat = {
  fontSizePt: 18,
  fontFamily: { latin: 'Aptos', ea: '맑은 고딕', cs: null },
  bold: true,
  italic: true,
  underline: 'sng',
  strike: 'noStrike',
  color: { mode: 'srgb', value: '1F4E79', resolvedHex: '#1F4E79', resolution: 'direct' },
  highlight: 'yellow',
  spacing: null,
  baseline: null,
  caps: 'all',
};

const DOCX_FORMAT: DocxRunFormat = {
  fontFamily: { ascii: 'Aptos', hAnsi: 'Aptos', eastAsia: 'Aptos', cs: 'Aptos' },
  fontSizeHalfPoints: 22,
  bold: true,
  italic: false,
  underline: 'single',
  strike: false,
  color: { val: 'C00000', resolvedHex: '#C00000' },
  highlight: 'cyan',
  vertAlign: 'superscript',
  caps: null,
  smallCaps: null,
};

describe('R1.2 H-1 — 런 서식 → 시각 속성 매핑', () => {
  it('pptxRunVisual은 굵게·기울임·밑줄·색·크기·글꼴·형광펜·하이퍼링크를 옮긴다', () => {
    const visual = pptxRunVisual(PPTX_FORMAT, { relId: 'rId2', targetPartName: null });
    expect(visual).toMatchObject({
      bold: true,
      italic: true,
      underline: true,
      strike: false,
      color: '#1F4E79',
      fontSizePt: 18,
      fontFamily: '맑은 고딕',
      highlight: 'yellow',
      link: true,
      uppercase: true,
    });
    expect(runVisualCss(visual, 18 * 1.5)).toEqual({
      fontWeight: 700,
      fontStyle: 'italic',
      textDecoration: 'underline',
      color: '#1F4E79',
      fontSize: 27,
      fontFamily: '맑은 고딕',
      backgroundColor: '#FFFF00',
      textTransform: 'uppercase',
    });
    expect(runVisualDataAttrs(visual)).toEqual({
      'data-bold': 'true',
      'data-italic': 'true',
      'data-underline': 'true',
      'data-strike': 'false',
      'data-color': '#1F4E79',
      'data-font-size': '18',
      'data-font-family': '맑은 고딕',
      'data-highlight': 'yellow',
      'data-hyperlink': 'true',
    });
  });

  it('underline=none·bold=null은 서식 없음으로 본다(추정 금지)', () => {
    const visual = pptxRunVisual({
      ...PPTX_FORMAT,
      bold: null,
      italic: null,
      underline: 'none',
      color: { mode: 'scheme', scheme: 'accent99', resolvedHex: null, resolution: 'none' },
      highlight: null,
      caps: null,
    });
    expect(visual).toMatchObject({ bold: false, italic: false, underline: false, color: null, highlight: null, uppercase: false });
  });

  it('docxRunVisual은 반포인트 크기·색·하이퍼링크 kind·위첨자를 옮긴다', () => {
    const visual = docxRunVisual(DOCX_FORMAT, { kind: 'text', hyperlink: null });
    expect(visual).toMatchObject({
      bold: true,
      italic: false,
      underline: true,
      strike: false,
      color: '#C00000',
      fontSizePt: 11,
      fontFamily: 'Aptos',
      superscript: true,
      link: false,
    });
    const linkVisual = docxRunVisual(
      { ...DOCX_FORMAT, underline: 'single', color: { val: '0563C1', resolvedHex: '#0563C1' } },
      { kind: 'hyperlink', hyperlink: { relId: 'rId1', target: null } },
    );
    expect(linkVisual.link).toBe(true);
    expect(runVisualCss(linkVisual, linkVisual.fontSizePt! * (96 / 72) * 0.8)).toMatchObject({
      fontWeight: 700,
      textDecoration: 'underline',
      color: '#0563C1',
      fontSize: 11 * (96 / 72) * 0.8,
      verticalAlign: 'super',
      backgroundColor: '#00FFFF',
    });
    expect(highlightCss('not-a-color')).toBeNull();
  });
});

describe('R1.2 H-1 — 엔진 inspect 호출과 미리보기 반영', () => {
  it('pptX render.inspect 응답은 읽기 전용이며 런 서식·문단 정렬을 그대로 싣는다', async () => {
    const doc = await openOfficeDocument(PPTX, 'complex-deck.pptx', 'pptx');
    const before = await doc.export();
    const value = await inspectPptxRender(doc, 3);
    expect(value).not.toBeNull();
    if (value === null) return;
    expect(sameBytes(before, await doc.export())).toBe(true);
    const shapes = pptxShapesById(value, 3);
    const title = shapes.get('2');
    expect(title?.text?.paragraphs[0]?.runs[0]?.text).toBe('Release Notes');
    expect(pptxRunVisual(title?.text?.paragraphs[0]?.runs[0]?.format)).toMatchObject({ bold: true, color: '#0B1B33', fontSizePt: 24 });
    // 여러 런: 굵게+색상이 다른 런이 같은 문단에 공존한다.
    const mixed = shapes.get('3');
    const runs = mixed?.text?.paragraphs[0]?.runs ?? [];
    expect(runs.map((run) => run.text)).toEqual(
      expect.arrayContaining(['Sprint ', '32', ' — OPC layer keeps ']),
    );
    expect(pptxRunVisual(runs[0]?.format)).toMatchObject({ bold: true, color: '#1F4E79', fontSizePt: 18 });
    expect(pptxRunVisual(runs[1]?.format)).toMatchObject({ bold: true, color: '#C00000' });
    expect(pptxRunVisual(runs[2]?.format)).toMatchObject({ bold: false, color: '#333333' });
  });

  it('docx render.inspect 응답은 문단 index로 런 서식을 찾게 하고 굵게·기울임·색·하이퍼링크를 싣는다', async () => {
    const doc = await openOfficeDocument(DOCX, 'complex-report.docx', 'docx');
    const before = await doc.export();
    const value = await inspectDocxRender(doc);
    expect(value).not.toBeNull();
    if (value === null) return;
    expect(sameBytes(before, await doc.export())).toBe(true);
    const paragraphs = docxParagraphsByIndex(value);
    const heading = paragraphs.get(0);
    expect(heading?.runs[0]?.format.fontSizeHalfPoints).toBe(32);
    expect(docxRunVisual(heading?.runs[0]?.format).color).toBe('#2E74B5');
    const mixed = paragraphs.get(1)?.runs ?? [];
    expect(docxRunVisual(mixed[0]?.format, mixed[0])).toMatchObject({ bold: true, color: null });
    expect(docxRunVisual(mixed[1]?.format, mixed[1])).toMatchObject({ italic: true, color: '#C00000' });
    const linkRun = mixed.find((run) => run.kind === 'hyperlink');
    expect(linkRun?.text).toBe('external link');
    expect(docxRunVisual(linkRun?.format, linkRun)).toMatchObject({ link: true, underline: true, color: '#0563C1' });
  });

  it('그룹 자식은 render.inspect의 transform.resolved 좌표로 배치되고, 퇴화 그룹 자식은 그리지 않는다', async () => {
    const doc = await openOfficeDocument(PPTX_SHAPES, '10-shapes.pptx', 'pptx');
    const render = await inspectPptxRender(doc, 1);
    expect(render).not.toBeNull();
    if (render === null) return;

    // 원시 doc.shapes만으로는 그룹 자식 8이 raw 좌표(914400)에 놓인다.
    const plain = buildSlidePreview(doc, 0);
    expect(plain.items.find((item) => item.shapeId === '8')?.x).toBeCloseTo(914400 / 914_400, 5);
    expect(plain.unsupported.some((entry) => entry.label === '그룹 도형')).toBe(true);

    // 엔진 해석 좌표를 일부러 다른 값으로 바꿔, 미리보기가 raw가 아니라 resolved를 쓰는지 증명한다.
    const resolvedX = 2_286_000;
    const patched: PptxRenderInspectValue = {
      ...render,
      slides: render.slides.map((slide) => ({
        ...slide,
        shapes: slide.shapes.map((shape) =>
          shape.shapeId === '8' && shape.transform?.resolved !== null && shape.transform?.resolved !== undefined
            ? { ...shape, transform: { ...shape.transform, resolved: { ...shape.transform.resolved, x: resolvedX } } }
            : shape,
        ),
      })),
    };
    const preview = buildSlidePreviewWithRender(doc, 0, { widthIn: 12191695 / 914_400, heightIn: 6858000 / 914_400 }, patched);
    const child = preview.items.find((item) => item.shapeId === '8');
    expect(child?.x).toBeCloseTo(resolvedX / 914_400, 6);
    // 그룹 틀은 미지원 배지가 아니라 해석된 그룹으로 남는다.
    expect(preview.unsupported.some((entry) => entry.label === '그룹 도형')).toBe(false);
    expect(preview.items.find((item) => item.shapeId === '7')?.kind).toBe('group');

    // 퇴화 그룹(chExt=0 → resolved null)의 자식은 raw 로컬 좌표로 그리지 않고 제외한다.
    const degenerate: PptxRenderInspectValue = {
      ...render,
      slides: render.slides.map((slide) => ({
        ...slide,
        shapes: slide.shapes.map((shape) =>
          shape.shapeId === '8' && shape.transform !== null
            ? { ...shape, transform: { ...shape.transform, resolved: null, unresolvedReason: 'degenerateGroupExtent' } }
            : shape,
        ),
      })),
    };
    const degraded = buildSlidePreviewWithRender(doc, 0, { widthIn: 12191695 / 914_400, heightIn: 6858000 / 914_400 }, degenerate);
    expect(degraded.items.find((item) => item.shapeId === '8')).toBeUndefined();
    expect(degraded.withoutGeometry).toBeGreaterThan(0);
  });
});

describe('R1.2 H-2 — xlsx.sheet.rename rewritten 피드백', () => {
  it('실제 엔진 rename 결과(차트 3·하이퍼링크 1)를 그대로 문장에 노출한다', async () => {
    const doc = XlsxDocument.open(XLSX_ADVANCED);
    const result = await doc.execute({ functionId: 'xlsx.sheet.rename', request: { sheet: '표', name: '표 2' } });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as Parameters<typeof describeSheetRename>[2];
    const feedback = describeSheetRename('표', '표 2', value, result.meta.unsupported);
    expect(feedback.warn).toBe(false);
    expect(feedback.text).toBe('시트 "표" → "표 2" · 참조 4건 재작성 (차트 3, 하이퍼링크 1)');
  });

  it('외부 참조 건너뜀·범위 밖 보존은 경고와 함께 정확히 드러난다', () => {
    const feedback = describeSheetRename(
      '매출 요약',
      'Sales_2026',
      {
        from: '매출 요약',
        sheet: 'Sales_2026',
        rewritten: {
          formulaCells: 2,
          definedNames: 1,
          charts: 0,
          conditionalAndValidation: 0,
          hyperlinks: 0,
          total: 3,
          parts: ['xl/worksheets/sheet2.xml', 'xl/workbook.xml'],
          skippedExternal: 2,
          outOfScope: { total: 1, parts: ['xl/pivotCache/pivotCacheDefinition1.xml'], kinds: ['pivotCache'] },
        },
      },
      [{ feature: 'sheet.formulaReference', action: 'ignored', detail: '범위 밖 시트 참조 1건' }],
    );
    expect(feedback.warn).toBe(true);
    expect(feedback.text).toBe(
      '시트 "매출 요약" → "Sales_2026" · 참조 3건 재작성 (수식 2, 정의된 이름 1) · 외부 참조 2건 건너뜀 · 미지원 — 범위 밖 참조 1건 보존 (pivotCache)',
    );
  });

  it('rewritten이 없고 meta.unsupported에 sheet.formulaReference가 남으면 그 detail을 경고로 낸다', () => {
    const feedback = describeSheetRename('A', 'B', { from: 'A', sheet: 'B' }, [
      { feature: 'sheet.formulaReference', action: 'ignored', detail: '범위 밖 시트 참조 2건은 재작성하지 않았다' },
    ]);
    expect(feedback.warn).toBe(true);
    expect(feedback.text).toContain('미지원 — 범위 밖 시트 참조 2건은 재작성하지 않았다');
    // 참조가 없으면 재작성 문구를 붙이지 않는다.
    expect(describeSheetRename('A', 'B', { from: 'A', sheet: 'B' }).text).toBe('시트 "A" → "B"');
  });
});

/**
 * DEMO에서 시트2의 `s="5"` 참조를 떼어 xf 5를 미참조로 만든 문서(엔진 회귀 테스트와 같은 변형).
 * `s` 없는 셀 56개의 암묵 기본 서식인 xf 0은 여전히 유지돼야 한다(M-1).
 */
function demoWithUnreferencedXf(): Uint8Array {
  const files = unzipSync(XLSX_DEMO);
  const part = 'xl/worksheets/sheet2.xml';
  const before = strFromU8(files[part]!);
  const next = before.replace(/<c\b[^>]*>/g, (tag) => tag.replace(/\s+s="5"/g, ''));
  expect(next).not.toBe(before);
  files[part] = strToU8(next);
  return zipSync(files);
}

describe('R1.2 H-3 — xlsx.styles.compact 상태 메시지', () => {
  it('demo-workbook.xlsx는 xf 0 유지(M-1)로 No-op — removed 0·kept 11을 표시하고 원문 바이트를 보존한다', async () => {
    const doc = XlsxDocument.open(XLSX_DEMO);
    const original = await doc.export();
    const result = await doc.execute({ functionId: 'xlsx.styles.compact', request: {} });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as Parameters<typeof describeStylesCompact>[0];
    // s 없는 셀 56개가 암묵적으로 쓰는 xf 0은 참조로 세어 항상 유지된다 — 제거 0, 11개 유지.
    expect(value).toMatchObject({
      before: 11,
      after: 11,
      removed: 0,
      kept: 11,
      remappedCells: 0,
      remappedParts: [],
      changedParts: [],
    });
    expect(describeStylesCompact(value)).toBe('스타일 정리 — 미사용 스타일 없음 (cellXfs 11개 유지)');
    // No-op: 원문 바이트·리비전이 그대로다.
    expect(sameBytes(original, await doc.export())).toBe(true);
    expect(result.meta.revisionBefore).toBe(result.meta.revisionAfter);
    // 재호출도 같은 No-op 메시지.
    const second = await doc.execute({ functionId: 'xlsx.styles.compact', request: {} });
    expect(second.ok).toBe(true);
    if (!second.ok) return;
    expect(describeStylesCompact(second.value as Parameters<typeof describeStylesCompact>[0])).toBe(
      '스타일 정리 — 미사용 스타일 없음 (cellXfs 11개 유지)',
    );
  });

  it('미참조 xf가 있는 문서는 제거된 수(removed)와 유지된 수(kept)를 그대로 표시한다', async () => {
    const doc = XlsxDocument.open(demoWithUnreferencedXf());
    const result = await doc.execute({ functionId: 'xlsx.styles.compact', request: {} });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const value = result.value as Parameters<typeof describeStylesCompact>[0];
    // xf 0은 유지되고 미참조 xf 5만 제거 — 11 → 10, kept 10.
    expect(value).toMatchObject({
      before: 11,
      after: 10,
      removed: 1,
      kept: 10,
      remappedCells: 17,
      changedParts: ['xl/styles.xml', 'xl/worksheets/sheet2.xml', 'xl/worksheets/sheet3.xml', 'xl/worksheets/sheet4.xml'],
    });
    expect(describeStylesCompact(value)).toBe(
      '스타일 정리 — cellXfs 11 → 10 (미사용 1개 제거 · 10개 유지 · 셀 17개 재매핑 · 파트 4개 갱신)',
    );
    // 재호출은 No-op — "미사용 스타일 없음 (cellXfs 10개 유지)".
    const second = await doc.execute({ functionId: 'xlsx.styles.compact', request: {} });
    expect(second.ok).toBe(true);
    if (!second.ok) return;
    const secondValue = second.value as Parameters<typeof describeStylesCompact>[0];
    expect(secondValue).toMatchObject({ before: 10, after: 10, removed: 0, kept: 10 });
    expect(describeStylesCompact(secondValue)).toBe('스타일 정리 — 미사용 스타일 없음 (cellXfs 10개 유지)');
  });

  it('문장은 before/after에서 계산하지 않고 엔진이 준 removed·kept 값 자체를 읽는다', () => {
    const text = describeStylesCompact({
      before: 11,
      after: 4,
      removed: 7,
      kept: 3,
      remappedCells: 0,
      remappedParts: [],
      changedParts: ['xl/styles.xml'],
    });
    expect(text).toBe('스타일 정리 — cellXfs 11 → 4 (미사용 7개 제거 · 3개 유지 · 셀 0개 재매핑 · 파트 1개 갱신)');
  });
});
