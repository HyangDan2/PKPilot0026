/**
 * WO-0003A — PPTX 고급 객체 제어 (A301·A302·A304·A307).
 *
 * | 요구 | 이 파일의 검사 |
 * | --- | --- |
 * | A301 마스터/레이아웃/테마 보존 + placeholder | layout.inspect, materialize 후 마스터·테마·레이아웃 바이트 동일 |
 * | A302 차트/임베디드 데이터 분리·편집 | chart.inspect/setSeries/setTitle, 복제 시 차트·워크북 분리 |
 * | A304 Cross-run 텍스트·템플릿 | 문단 안 여러 런 매치 치환, {{key}} fill |
 * | A307 참조 수명주기 | 슬라이드 이동 뒤 ref.check가 moved + canonicalRef |
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { PptxDocument } from '@pkpilot0026/pptx';
import { buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';

const PPTX = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);

const MASTER_LAYOUT_THEME = (name: string): boolean =>
  name.startsWith('ppt/slideMasters/') || name.startsWith('ppt/slideLayouts/') || name.startsWith('ppt/theme/');

describe('A301 — 레이아웃·마스터·테마', () => {
  it('마스터·레이아웃·테마와 placeholder 구조를 보고한다', () => {
    const doc = PptxDocument.open(PPTX);
    const value = doc.layoutInspect();
    expect(value.masters).toHaveLength(1);
    expect(value.masters[0]!.partName).toBe('ppt/slideMasters/slideMaster1.xml');
    expect(value.masters[0]!.themePartName).toBe('ppt/theme/theme1.xml');
    expect(value.layouts.length).toBe(11);
    const title = value.layouts.find((layout) => layout.type === 'title')!;
    expect(title.name).toBe('Title Slide');
    expect(title.placeholders.map((placeholder) => placeholder.type)).toContain('ctrTitle');
    expect(title.placeholders.find((placeholder) => placeholder.type === 'ctrTitle')!.geometry!.cx).toBe(7772400);
    expect(value.themes.map((theme) => theme.partName)).toContain('ppt/theme/theme1.xml');
    expect(value.usedBy).toHaveLength(5);
  });

  it('레이아웃 placeholder를 materialize하고 마스터·테마·레이아웃 바이트는 그대로 둔다', () => {
    const doc = PptxDocument.open(PPTX);
    const before = buildManifest(unzipMap(PPTX));
    const added = doc.addSlide({ layoutIndex: 1, title: 'Materialized Title', materializePlaceholders: true });
    expect(added.ok).toBe(true);
    if (!added.ok) return;
    expect(added.value.placeholders!.map((placeholder) => placeholder.type)).toEqual(['ctrTitle', 'subTitle']);
    const shapes = doc.shapes(added.value.slideIndex);
    const title = shapes.find((shape) => shape.placeholderType === 'ctrTitle')!;
    expect(title.text).toBe('Materialized Title');
    expect(title.geometry!.x).toBe(685800);
    const subtitle = shapes.find((shape) => shape.placeholderType === 'subTitle')!;
    expect(subtitle.text).toBe('');
    // utility placeholder(날짜·바닥글·슬라이드 번호)는 기본으로 복제하지 않는다.
    expect(shapes.some((shape) => ['dt', 'ftr', 'sldNum'].includes(shape.placeholderType ?? ''))).toBe(false);

    const reopened = PptxDocument.open(doc.save());
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.shapes(added.value.slideIndex).find((shape) => shape.placeholderType === 'ctrTitle')!.text).toBe(
      'Materialized Title',
    );
    const diff = diffManifests(before, buildManifest(unzipMap(doc.save())));
    for (const part of diff.changed) expect(MASTER_LAYOUT_THEME(part), part).toBe(false);
    expect(diff.changed).not.toContain('ppt/slideLayouts/slideLayout1.xml');
  });
});

describe('A302 — 차트', () => {
  it('차트 종류·시리즈 캐시·임베디드 워크북을 보고한다', () => {
    const doc = PptxDocument.open(PPTX);
    const charts = doc.chartInspect().charts;
    expect(charts).toHaveLength(1);
    const chart = charts[0]!;
    expect(chart.slideIndex).toBe(4);
    expect(chart.chartPartName).toBe('ppt/charts/chart1.xml');
    expect(chart.chartType).toBe('barChart');
    expect(chart.hasLegend).toBe(true);
    expect(chart.embeddedWorkbookPart).toBe('ppt/embeddings/Microsoft_Excel_Sheet1.xlsx');
    expect(chart.series).toHaveLength(2);
    expect(chart.series[0]!.name).toBe('PPTX');
    expect(chart.series[0]!.categories).toEqual(['slides', 'charts', 'media', 'notes']);
    expect(chart.series[0]!.values).toEqual(['182', '41', '96', '12']);
    expect(chart.series[0]!.valueFormula).toBe('Sheet1!$B$2:$B$5');
  });

  it('시리즈 캐시와 제목을 바꾸고 재열기에서 유지된다(수식·워크북 보존)', () => {
    const doc = PptxDocument.open(PPTX);
    const chart = doc.chartInspect().charts[0]!;
    const workbookBefore = unzipMap(PPTX).get('ppt/embeddings/Microsoft_Excel_Sheet1.xlsx')!;

    const updated = doc.chartSetSeries({
      slideIndex: chart.slideIndex,
      shapeId: chart.shapeId,
      seriesIndex: 0,
      values: [200, 50, 100, 20],
      categories: ['slides', 'charts', 'media', 'other'],
    });
    expect(updated.ok).toBe(true);
    if (!updated.ok) return;
    expect(updated.meta.changedParts).toEqual(['ppt/charts/chart1.xml']);
    expect(updated.value.before!.values).toEqual(['182', '41', '96', '12']);
    expect(updated.value.after!.values).toEqual(['200', '50', '100', '20']);
    expect(updated.value.embeddedWorkbookStale).toBe(true);
    expect(updated.meta.unsupported.some((entry) => entry.feature === 'chart.embeddedWorkbookSync')).toBe(true);
    // c:f 수식은 캐시 편집 뒤에도 그대로다.
    expect(updated.value.after!.valueFormula).toBe('Sheet1!$B$2:$B$5');

    const titled = doc.chartSetTitle({ slideIndex: chart.slideIndex, shapeId: chart.shapeId, title: 'Gate A3' });
    expect(titled.ok).toBe(true);
    if (!titled.ok) return;
    expect(titled.value.before).toBe(null);
    expect(titled.value.after).toBe('Gate A3');

    const out = doc.save();
    const reopened = PptxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    const view = reopened.chartInspect().charts[0]!;
    expect(view.title).toBe('Gate A3');
    expect(view.series[0]!.values).toEqual(['200', '50', '100', '20']);
    expect(view.series[0]!.categories).toEqual(['slides', 'charts', 'media', 'other']);
    expect(unzipMap(out).get('ppt/embeddings/Microsoft_Excel_Sheet1.xlsx')).toEqual(workbookBefore);
  });

  it('슬라이드 복제는 차트 파트와 임베디드 워크북을 분리한다', () => {
    const doc = PptxDocument.open(PPTX);
    const original = doc.chartInspect().charts[0]!;
    const originalChartXml = unzipMap(PPTX).get('ppt/charts/chart1.xml')!;
    const duplicated = doc.duplicateSlide({ slideIndex: 4 });
    expect(duplicated.ok).toBe(true);
    if (!duplicated.ok) return;

    const charts = doc.chartInspect().charts;
    expect(charts).toHaveLength(2);
    const clone = charts.find((chart) => chart.slideIndex === 5)!;
    expect(clone.chartPartName).not.toBe(original.chartPartName);
    expect(clone.embeddedWorkbookPart).not.toBe(original.embeddedWorkbookPart);

    const edited = doc.chartSetSeries({ slideIndex: 5, shapeId: clone.shapeId, seriesIndex: 0, values: [9, 9, 9, 9] });
    expect(edited.ok).toBe(true);
    const out = doc.save();
    const reopened = PptxDocument.open(out);
    const originalAfter = reopened.chartInspect().charts.find((chart) => chart.slideIndex === 4)!;
    const cloneAfter = reopened.chartInspect().charts.find((chart) => chart.slideIndex === 5)!;
    expect(originalAfter.series[0]!.values).toEqual(['182', '41', '96', '12']);
    expect(cloneAfter.series[0]!.values).toEqual(['9', '9', '9', '9']);
    expect(unzipMap(out).get('ppt/charts/chart1.xml')).toEqual(originalChartXml);
  });

  it('차트가 아닌 도형은 TARGET_NOT_FOUND다', () => {
    const doc = PptxDocument.open(PPTX);
    const result = doc.chartSetSeries({ slideIndex: 3, shapeId: '2', seriesIndex: 0, values: [1] });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('TARGET_NOT_FOUND');
    expect(buildManifest(unzipMap(doc.save()))).toEqual(buildManifest(unzipMap(PPTX)));
  });
});

describe('A304 — Cross-run 텍스트 · 템플릿', () => {
  it('문단 안 여러 런에 걸친 텍스트를 치환한다(첫 런 서식 유지)', () => {
    const doc = PptxDocument.open(PPTX);
    const result = doc.crossRunReplace({ find: 'Sprint 32 — OPC layer', replace: 'Gate A3 cross-run' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.replacements).toHaveLength(1);
    expect(result.value.replacements[0]!.runSpan).toBeGreaterThanOrEqual(2);
    expect(result.value.partsChanged).toEqual(['ppt/slides/slide3.xml']);
    const reopened = PptxDocument.open(doc.save());
    expect(reopened.findRuns('Gate A3 cross-run', { exact: false })).toHaveLength(1);
    expect(reopened.validate().ok).toBe(true);
  });

  it('{{key}} 템플릿 토큰을 찾아 치환한다', () => {
    const doc = PptxDocument.open(PPTX);
    const box = doc.addTextBox({
      slideIndex: 1,
      x: 0,
      y: 0,
      cx: 3000000,
      cy: 500000,
      text: '고객 {{customer}} / 금액 {{amount}}',
    });
    expect(box.ok).toBe(true);
    const tokens = doc.templateInspect();
    expect(tokens.tokens.map((token) => token.key)).toEqual(['amount', 'customer']);

    const filled = doc.templateFill({ values: { customer: 'HD2Lab', amount: '1200' } });
    expect(filled.ok).toBe(true);
    if (!filled.ok) return;
    expect(filled.value.missing).toEqual([]);
    expect(filled.value.filled.map((entry) => entry.key).sort()).toEqual(['amount', 'customer']);
    expect(filled.value.partsChanged).toEqual(['ppt/slides/slide1.xml']);
    const reopened = PptxDocument.open(doc.save());
    expect(reopened.findRuns('HD2Lab', { exact: false })).toHaveLength(1);
    expect(reopened.findRuns('{{', { exact: false })).toHaveLength(0);
  });

  it('missing: fail이면 값을 쓰지 않고 실패한다', () => {
    const doc = PptxDocument.open(PPTX);
    doc.addTextBox({ slideIndex: 1, x: 0, y: 0, cx: 100, cy: 100, text: '{{absent}}' });
    const before = buildManifest(unzipMap(doc.save()));
    const result = doc.templateFill({ values: {}, missing: 'fail' });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('TARGET_NOT_FOUND');
    expect(result.meta.changedParts).toEqual([]);
    expect(buildManifest(unzipMap(doc.save()))).toEqual(before);
  });
});

describe('A307 — 참조 수명주기', () => {
  it('슬라이드 이동 뒤 참조는 moved + canonicalRef를 준다', () => {
    const doc = PptxDocument.open(PPTX);
    const ref = doc.inspect().objects.find(
      (entry) => entry.object.kind === 'shape' && entry.object.locator['slideIndex'] === 2,
    )!.ref!;
    const first = doc.referenceCheck(ref);
    expect(first.status).toBe('valid');
    expect(first.outdated).toBe(false);

    expect(doc.moveSlide({ slideIndex: 1, toIndex: 2 }).ok).toBe(true);
    const moved = doc.referenceCheck(ref);
    expect(moved.status).toBe('moved');
    expect(moved.found).toBe(true);
    expect(moved.canonicalRef).not.toBe(ref);
    expect(moved.canonicalRef).toContain('slideIndex=1');

    const refreshed = doc.referenceRefresh(ref);
    expect(refreshed.changed).toBe(true);
    expect(refreshed.status).toBe('moved');
  });

  it('삭제된 도형 참조는 invalidated다', () => {
    const doc = PptxDocument.open(PPTX);
    const shape = doc.inspect().objects.find(
      (entry) => entry.object.kind === 'shape' && entry.object.locator['slideIndex'] === 2,
    )!;
    const ref = shape.ref!;
    doc.referenceCheck(ref);
    expect(doc.deleteShape({ slideIndex: 2, shapeId: String(shape.object.locator['shapeId']) }).ok).toBe(true);
    const checked = doc.referenceCheck(ref);
    expect(checked.status).toBe('invalidated');
    expect(checked.found).toBe(false);
  });
});
