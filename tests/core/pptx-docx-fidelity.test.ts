import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { createElement } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { describe, expect, it } from 'vitest';

import { DocxDocument } from '@pkpilot0026/docx';
import { OoxmlPackage, unzipMap, zipParts } from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';

import { readDocument } from '../../apps/workbench/src/agent/read';
import { DocxPreview } from '../../apps/workbench/src/components/DocxPreview';
import { PptxPreview } from '../../apps/workbench/src/components/PptxPreview';
import type { HostDocument } from '../../apps/workbench/src/lib/document-host';
import { openOfficeDocument } from '../../apps/workbench/src/lib/office';
import { buildSlidePreview, readSlideSize } from '../../apps/workbench/src/lib/preview';
import type { PptxRenderInspectValue } from '../../apps/workbench/src/lib/render-inspect';

const readFixture = (relative: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../${relative}`, import.meta.url))));

const LAYOUTS_PPTX = readFixture('fixtures/pptx/golden/12-layouts.pptx');
const COMPLEX_PPTX = readFixture('fixtures/pptx/complex-deck.pptx');
const TABLE_DOCX = readFixture('fixtures/docx/golden/03-table.docx');

describe('P0 #1 — PPTX slideLayout / slideMaster placeholder geometry inheritance', () => {
  it('resolves missing placeholder <a:xfrm> from slideLayout, slideMaster, or default box', async () => {
    const doc = PptxDocument.open(LAYOUTS_PPTX);
    const res = await doc.execute({
      functionId: 'pptx.render.inspect',
      request: { slideIndex: 1, include: ['transform', 'text', 'picture'] },
    });
    expect(res.ok).toBe(true);
    if (!res.ok) return;
    const value = res.value as PptxRenderInspectValue;
    const titleShape = value.slides[0]!.shapes[0]!;
    expect(titleShape.transform?.raw).toBeNull();
    expect(titleShape.transform?.resolved).not.toBeNull();
    expect(titleShape.transform!.resolved!.cx).toBeGreaterThan(0);
    expect(titleShape.transform!.resolved!.cy).toBeGreaterThan(0);

    // doc.shapes() & buildSlidePreview also receive inherited placeholder geometry
    const shapes = doc.shapes(1);
    expect(shapes[0]!.geometry).not.toBeNull();
    const office = await openOfficeDocument(LAYOUTS_PPTX, '12-layouts.pptx', 'pptx');
    const preview = buildSlidePreview(office, 0, readSlideSize(LAYOUTS_PPTX));
    expect(preview.withoutGeometry).toBe(0);
    expect(preview.items.some((item) => item.shapeId === titleShape.shapeId)).toBe(true);
  });

  it('falls back to default placeholder box when neither layout nor master defines <a:xfrm>', async () => {
    const pkg = OoxmlPackage.open(LAYOUTS_PPTX, { validate: false });
    for (const part of pkg.parts.keys()) {
      if (part.startsWith('ppt/slideLayouts/') || part.startsWith('ppt/slideMasters/')) {
        pkg.setXml(part, pkg.xml(part).replace(/<a:xfrm[\s\S]*?<\/a:xfrm>/g, ''));
      }
    }
    const doc = PptxDocument.open(pkg.save());
    const res = await doc.execute({
      functionId: 'pptx.render.inspect',
      request: { slideIndex: 1, include: ['transform'] },
    });
    expect(res.ok).toBe(true);
    if (!res.ok) return;
    const value = res.value as PptxRenderInspectValue;
    const titleShape = value.slides[0]!.shapes[0]!;
    expect(titleShape.transform?.raw).toBeNull();
    expect(titleShape.transform?.resolved).not.toBeNull();
    expect(titleShape.transform!.resolved!.cx).toBeGreaterThan(0);
  });
});

describe('P0 #2 — PPTX slide background & table visual fidelity', () => {
  it('parses slide background fill from p:bg and renders background & styled table in PptxPreview', async () => {
    const pkg = OoxmlPackage.open(COMPLEX_PPTX, { validate: false });
    const slide2 = pkg.xml('ppt/slides/slide2.xml');
    const withBg = slide2.replace(
      '<p:cSld>',
      '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="102A43"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>',
    );
    pkg.setXml('ppt/slides/slide2.xml', withBg);
    const bytes = pkg.save();
    const doc = PptxDocument.open(bytes);
    const res = await doc.execute({
      functionId: 'pptx.render.inspect',
      request: { slideIndex: 2, include: ['transform', 'text', 'table'] },
    });
    expect(res.ok).toBe(true);
    if (!res.ok) return;
    const value = res.value as PptxRenderInspectValue & {
      slides: Array<{ background?: { type: string; color?: { resolvedHex: string | null } } | null }>;
    };
    expect(value.slides[0]?.background?.type).toBe('solid');
    expect(value.slides[0]?.background?.color?.resolvedHex).toBe('#102A43');

    const office = await openOfficeDocument(bytes, 'deck.pptx', 'pptx');
    const preview = buildSlidePreview(office, 1, readSlideSize(bytes));
    const html = renderToStaticMarkup(
      createElement(PptxPreview, {
        preview,
        zoom: 100,
        selectedShapeId: null,
        onSelectShape: () => {},
        slidePosition: 2,
        render: value,
      }),
    );
    expect(html).toContain('background:#102A43');
    expect(html).toContain('data-dark-bg="true"');
    expect(html).toContain('slide__table-row--header');
  });
});

describe('P0 #3 — read.ts DOCX & PPTX merged table span metadata', () => {
  it('exposes horizontal and vertical merge spans for DOCX tables', async () => {
    const parts = unzipMap(TABLE_DOCX);
    const body = new TextDecoder().decode(parts.get('word/document.xml')!);
    const mergedTable =
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
      '<w:tr>' +
      '<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>HeaderSpan</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:tcPr/><w:p><w:r><w:t>Col3</w:t></w:r></w:p></w:tc>' +
      '</w:tr>' +
      '<w:tr>' +
      '<w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p><w:r><w:t>GroupA</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:tcPr/><w:p><w:r><w:t>B1</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:tcPr/><w:p><w:r><w:t>C1</w:t></w:r></w:p></w:tc>' +
      '</w:tr>' +
      '<w:tr>' +
      '<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>' +
      '<w:tc><w:tcPr/><w:p><w:r><w:t>B2</w:t></w:r></w:p></w:tc>' +
      '<w:tc><w:tcPr/><w:p><w:r><w:t>C2</w:t></w:r></w:p></w:tc>' +
      '</w:tr>' +
      '</w:tbl>';
    parts.set('word/document.xml', new TextEncoder().encode(body.replace(/<w:tbl>[\s\S]*<\/w:tbl>/, mergedTable)));
    const bytes = zipParts([...parts].map(([name, data]) => ({ name, data })));
    // Validate the DOCX opens cleanly
    expect(DocxDocument.open(bytes)).toBeDefined();
    const office = await openOfficeDocument(bytes, 'merged.docx', 'docx');
    const hostDoc: HostDocument = {
      kind: 'docx',
      fileName: 'merged.docx',
      office,
      revision: () => office.revision(),
      execute: (id, req) => office.execute(id, req),
    };
    const { text } = await readDocument(hostDoc, {});
    expect(text).toContain('r0c0[병합 1×2]=HeaderSpan');
    expect(text).toContain('r1c0[병합 2×1]=GroupA');
    expect(text).toContain('r2c0[병합됨←r1c0]');
  });

  it('exposes horizontal and vertical merge spans for PPTX tables', async () => {
    const pkg = OoxmlPackage.open(COMPLEX_PPTX, { validate: false });
    const slide2 = pkg.xml('ppt/slides/slide2.xml');
    const mergedTbl =
      '<a:tbl><a:tblPr firstRow="1" bandRow="1"/>' +
      '<a:tblGrid><a:gridCol w="2000000"/><a:gridCol w="2000000"/></a:tblGrid>' +
      '<a:tr h="370840">' +
      '<a:tc gridSpan="2"><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>SpanTitle</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>' +
      '<a:tc hMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>' +
      '</a:tr>' +
      '<a:tr h="370840">' +
      '<a:tc rowSpan="2"><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>VertOrigin</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>' +
      '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>R1C1</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>' +
      '</a:tr>' +
      '<a:tr h="370840">' +
      '<a:tc vMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>' +
      '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>R2C1</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>' +
      '</a:tr>' +
      '</a:tbl>';
    pkg.setXml('ppt/slides/slide2.xml', slide2.replace(/<a:tbl>[\s\S]*?<\/a:tbl>/, mergedTbl));
    const bytes = pkg.save();
    const office = await openOfficeDocument(bytes, 'merged.pptx', 'pptx');
    const hostDoc: HostDocument = {
      kind: 'pptx',
      fileName: 'merged.pptx',
      office,
      revision: () => office.revision(),
      execute: (id, req) => office.execute(id, req),
    };
    const { text } = await readDocument(hostDoc, {});
    expect(text).toContain('r0c0[병합 1×2]=SpanTitle');
    expect(text).toContain('r0c1[병합됨←r0c0]');
    expect(text).toContain('r1c0[병합 2×1]=VertOrigin');
    expect(text).toContain('r2c0[병합됨←r1c0]');
  });
});

describe('P0 #4 — AgentDock non-overlap CSS', () => {
  it('offsets floating agent button above status bar and hides it in print', () => {
    const css = readFileSync(fileURLToPath(new URL('../../apps/workbench/src/agent/agent.css', import.meta.url)), 'utf8');
    expect(css).toContain('bottom: 52px');
    expect(css).toContain('right: 18px');
    expect(css).toContain('@media print');
  });
});

describe('P1 #6 — PPTX embedded OOXML SVG chart rendering & drag/resize handles', () => {
  it('parses embedded chart XML and renders real inline SVG instead of unsupported badge', async () => {
    const doc = PptxDocument.open(COMPLEX_PPTX);
    const res = await doc.execute({
      functionId: 'pptx.render.inspect',
      request: { slideIndex: 4, include: ['transform', 'text', 'picture'] },
    });
    expect(res.ok).toBe(true);
    if (!res.ok) return;
    const value = res.value as PptxRenderInspectValue & {
      slides: Array<{ shapes: Array<{ shapeId: string; chart?: { chartType: string; series: Array<{ values: number[] }> } | null }> }>;
    };
    const chartShape = value.slides[0]!.shapes.find((s) => s.chart != null);
    expect(chartShape).toBeDefined();
    expect(chartShape!.chart!.series.length).toBeGreaterThan(0);
    expect(chartShape!.chart!.series[0]!.values.length).toBeGreaterThan(0);

    const office = await openOfficeDocument(COMPLEX_PPTX, 'deck.pptx', 'pptx');
    const preview = buildSlidePreview(office, 3, readSlideSize(COMPLEX_PPTX));
    const html = renderToStaticMarkup(
      createElement(PptxPreview, {
        preview,
        zoom: 100,
        selectedShapeId: chartShape!.shapeId,
        onSelectShape: () => {},
        slidePosition: 4,
        render: value,
      }),
    );
    expect(html).toContain(`data-testid="pptx-chart-svg-${chartShape!.shapeId}"`);
    expect(html).not.toContain('차트 · 미리보기 미지원');
    expect(html).toContain('data-testid="pptx-handle-se"');
  });
});

describe('P1 #7 — DOCX A4 paper pagination, header/footer & clean @media print', () => {
  it('renders A4 sheet framing with header/footer visual zones and clean print CSS', () => {
    const html = renderToStaticMarkup(
      createElement(DocxPreview, {
        preview: {
          blocks: [{ kind: 'paragraph', index: 0, text: 'Quarterly Report', style: 'Title', runs: ['Quarterly Report'] }],
          paragraphs: 1,
          tables: 0,
          unsupported: [],
        },
        zoom: 100,
        partLabel: '본문',
      }),
    );
    expect(html).toContain('docx-page-sheet');
    expect(html).toContain('data-testid="docx-page-header-0"');
    expect(html).toContain('data-testid="docx-page-footer-0"');

    const appCss = readFileSync(fileURLToPath(new URL('../../apps/workbench/src/styles/app.css', import.meta.url)), 'utf8');
    expect(appCss).toContain('@media print');
    expect(appCss).toContain('size: A4');
    expect(appCss).toContain('break-after: page');
  });
});
