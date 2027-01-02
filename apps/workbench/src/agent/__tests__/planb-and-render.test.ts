import { afterEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook } from '@pkpilot0026/xlsx';

import {
  ArtifactApiError,
  getArtifactRenderMeta,
  getArtifactRenderPageUrl,
  listSessionArtifacts,
} from '../artifact-client';
import { workbookToUniverData } from '../../components/PlanBXlsxViewer';
import { buildSlidePreviewWithRender } from '../../lib/preview-render';
import { findPptxRenderShape, pptxShapesByKey, type PptxRenderInspectValue } from '../../lib/render-inspect';
import type { OfficeDocument } from '../../lib/office';

describe('artifact-client error parsing & Track 1 render helpers', () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  it('maps 403 FastAPI detail JSON to clean Korean auth message', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        new Response(JSON.stringify({ detail: '요청 권한을 확인해 주세요.' }), {
          status: 403,
          headers: { 'Content-Type': 'application/json' },
        }),
      ),
    );

    await expect(listSessionArtifacts('sess-1')).rejects.toMatchObject({
      name: 'ArtifactApiError',
      status: 403,
      message: '세션 인증이 만료되었거나 권한이 없습니다. 다시 로그인한 뒤 새로고침해 주세요.',
    });
  });

  it('maps 401 to clean Korean auth message', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(new Response('Unauthorized', { status: 401 })),
    );

    await expect(listSessionArtifacts('sess-1')).rejects.toBeInstanceOf(ArtifactApiError);
    await expect(listSessionArtifacts('sess-1')).rejects.toMatchObject({
      status: 401,
      message: '세션 인증이 만료되었거나 권한이 없습니다. 다시 로그인한 뒤 새로고침해 주세요.',
    });
  });

  it('parses FastAPI detail field on 400/500 responses instead of raw JSON', async () => {
    vi.stubGlobal(
      'fetch',
      vi.fn().mockResolvedValue(
        new Response(JSON.stringify({ detail: '지원하지 않는 파일 형식입니다.' }), {
          status: 400,
          headers: { 'Content-Type': 'application/json' },
        }),
      ),
    );

    await expect(listSessionArtifacts('sess-1')).rejects.toMatchObject({
      status: 400,
      message: '지원하지 않는 파일 형식입니다.',
    });
  });

  it('builds exact Track 1 render meta & page URLs', async () => {
    const mockMeta = {
      sessionId: 's1',
      artifactId: 'a1',
      kind: 'pptx',
      sha256: 'abc123',
      dpi: 150,
      pageCount: 5,
    };
    const fetchMock = vi.fn().mockResolvedValue(
      new Response(JSON.stringify(mockMeta), {
        status: 200,
        headers: { 'Content-Type': 'application/json' },
      }),
    );
    vi.stubGlobal('fetch', fetchMock);

    const meta = await getArtifactRenderMeta('s1', 'a1', 150);
    expect(meta).toEqual(mockMeta);
    expect(fetchMock).toHaveBeenCalledWith(
      '/admin/micro-agent/office-artifacts/sessions/s1/artifacts/a1/render/meta?dpi=150',
      expect.objectContaining({ method: 'GET', credentials: 'same-origin' }),
    );
    expect(getArtifactRenderPageUrl('s1', 'a1', 3, 150)).toBe(
      '/admin/micro-agent/office-artifacts/sessions/s1/artifacts/a1/render/page/3?dpi=150',
    );
  });
});

describe('PlanBXlsxViewer workbookToUniverData', () => {
  it('converts sheets, cells, formulas, merges, column widths, and frozen panes', () => {
    const wb = createWorkbook({
      sheets: [
        {
          name: '매출현황',
          rows: [
            [
              { value: '항목', style: { bold: true, fill: '#F1ECFE', align: 'center' } },
              { value: '금액', style: { bold: true } },
            ],
            [
              { value: 'Q1' },
              { value: { formula: 'SUM(B3:B4)', result: 300 }, style: { numFmt: '#,##0' } },
            ],
          ],
          merges: ['A1:A1', 'C1:D2'],
          columns: [{ width: 20 }, { width: 15, hidden: true }],
          frozen: { rows: 1, columns: 1 },
        },
      ],
    });

    const univerData = workbookToUniverData(wb, 'sales.xlsx');
    expect(univerData.name).toBe('sales.xlsx');
    expect(univerData.sheetOrder).toEqual(['sheet-1']);
    const sheet = univerData.sheets?.['sheet-1'];
    expect(sheet?.name).toBe('매출현황');
    expect(sheet?.cellData?.[0]?.[0]).toMatchObject({ v: '항목', s: { bl: 1, bg: { rgb: '#F1ECFE' } } });
    expect(sheet?.cellData?.[1]?.[1]).toMatchObject({ f: '=SUM(B3:B4)', v: 300, s: { n: { pattern: '#,##0' } } });
    expect(sheet?.mergeData).toEqual([
      { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
      { startRow: 0, endRow: 1, startColumn: 2, endColumn: 3 },
    ]);
    expect(sheet?.columnData?.[0]?.w).toBe(150);
    expect(sheet?.columnData?.[1]?.hd).toBe(1);
    expect(sheet?.freeze).toEqual({ xSplit: 1, ySplit: 1, startRow: 1, startColumn: 1 });
  });
});

describe('QF-G2-001 regression: pptxgenjs duplicate shapeId across <p:sp> and <p:graphicFrame>', () => {
  it('disambiguates text shape id="2" and table graphicFrame id="2" without overwriting', () => {
    const inspect: PptxRenderInspectValue = {
      format: 'pptx',
      units: 'emu',
      presentation: { slideSize: { cx: 12192000, cy: 6858000 } },
      truncated: false,
      slides: [
        {
          slideIndex: 1,
          partName: 'ppt/slides/slide1.xml',
          shapes: [
            {
              slideIndex: 1,
              partName: 'ppt/slides/slide1.xml',
              shapeId: '2',
              index: 0,
              name: 'Text 0',
              elementKind: 'shape',
              depth: 0,
              parentShapeId: null,
              groupPath: [],
              transform: null,
              text: { paragraphs: [{ index: 0, text: 'HD2Lab 2027 Q1 전략 보고서', alignment: 'left', level: 0, runs: [] }] },
              table: null,
              unsupported: [],
            },
            {
              slideIndex: 1,
              partName: 'ppt/slides/slide1.xml',
              shapeId: '2',
              index: 1,
              name: 'Table 0',
              elementKind: 'graphicFrame',
              depth: 0,
              parentShapeId: null,
              groupPath: [],
              transform: null,
              text: null,
              table: { rows: 2, cols: 2, cells: [] },
              unsupported: [],
            },
          ],
        },
      ],
    };

    const map = pptxShapesByKey(inspect, 1);
    expect(map.size).toBe(2);

    const textShape = findPptxRenderShape(map, { shapeId: '2', kind: 'text', elementKind: 'shape', name: 'Text 0' });
    const tableShape = findPptxRenderShape(map, { shapeId: '2', kind: 'table', elementKind: 'graphicFrame', name: 'Table 0' });

    expect(textShape?.name).toBe('Text 0');
    expect(textShape?.text?.paragraphs[0]?.text).toBe('HD2Lab 2027 Q1 전략 보고서');
    expect(tableShape?.name).toBe('Table 0');
    expect(tableShape?.table).not.toBeNull();
  });

  it('preserves distinct resolved geometries for Text 0 (id="2") and Table 0 (id="2") in buildSlidePreviewWithRender', () => {
    const EMU = 914_400;
    const mockDoc = {
      kind: 'pptx',
      shapes: () => [
        {
          shapeId: '2',
          elementKind: 'shape',
          name: 'Text 0',
          text: 'HD2Lab 2027 Q1 전략 보고서',
          paragraphCount: 1,
          table: null,
          geometry: { x: 0.4 * EMU, y: 0.25 * EMU, width: 9.2 * EMU, height: 0.55 * EMU, rotation: 0 },
        },
        {
          shapeId: '2',
          elementKind: 'graphicFrame',
          name: 'Table 0',
          text: 'KPI',
          paragraphCount: 0,
          table: { rows: 2, cols: 2 },
          geometry: { x: 5.2 * EMU, y: 2.1 * EMU, width: 4.3 * EMU, height: 2.5 * EMU, rotation: 0 },
        },
      ],
      runs: () => [
        { shapeId: '2', paragraphIndex: 0, text: 'HD2Lab 2027 Q1 전략 보고서', cell: null },
        { shapeId: '2', paragraphIndex: 0, text: '매출', cell: { table: 0, row: 0, col: 0 } },
      ],
    } as unknown as OfficeDocument;

    const inspect: PptxRenderInspectValue = {
      format: 'pptx',
      units: 'emu',
      presentation: { slideSize: { cx: 10 * EMU, cy: 5.625 * EMU } },
      truncated: false,
      slides: [
        {
          slideIndex: 1,
          partName: 'ppt/slides/slide1.xml',
          shapes: [
            {
              slideIndex: 1,
              partName: 'ppt/slides/slide1.xml',
              shapeId: '2',
              index: 0,
              name: 'Text 0',
              elementKind: 'shape',
              depth: 0,
              parentShapeId: null,
              groupPath: [],
              transform: {
                raw: { x: 0.4 * EMU, y: 0.25 * EMU, cx: 9.2 * EMU, cy: 0.55 * EMU, rotation: 0, flipH: false, flipV: false },
                resolved: { x: 0.4 * EMU, y: 0.25 * EMU, cx: 9.2 * EMU, cy: 0.55 * EMU, rotation: 0, flipH: false, flipV: false, scaleX: 1, scaleY: 1 },
              },
              text: { paragraphs: [{ index: 0, text: 'HD2Lab 2027 Q1 전략 보고서', alignment: 'left', level: 0, runs: [] }] },
              table: null,
              unsupported: [],
            },
            {
              slideIndex: 1,
              partName: 'ppt/slides/slide1.xml',
              shapeId: '2',
              index: 1,
              name: 'Table 0',
              elementKind: 'graphicFrame',
              depth: 0,
              parentShapeId: null,
              groupPath: [],
              transform: {
                raw: { x: 5.2 * EMU, y: 2.1 * EMU, cx: 4.3 * EMU, cy: 2.5 * EMU, rotation: 0, flipH: false, flipV: false },
                resolved: { x: 5.2 * EMU, y: 2.1 * EMU, cx: 4.3 * EMU, cy: 2.5 * EMU, rotation: 0, flipH: false, flipV: false, scaleX: 1, scaleY: 1 },
              },
              text: null,
              table: { rows: 2, cols: 2, cells: [] },
              unsupported: [],
            },
          ],
        },
      ],
    };

    const preview = buildSlidePreviewWithRender(mockDoc, 0, { widthIn: 10, heightIn: 5.625 }, inspect);
    expect(preview.items).toHaveLength(2);
    const titleItem = preview.items.find((i) => i.kind === 'text');
    const tableItem = preview.items.find((i) => i.kind === 'table');
    expect(titleItem?.x).toBeCloseTo(0.4, 2);
    expect(titleItem?.y).toBeCloseTo(0.25, 2);
    expect(titleItem?.paragraphs?.[0]?.text).toBe('HD2Lab 2027 Q1 전략 보고서');
    expect(tableItem?.x).toBeCloseTo(5.2, 2);
    expect(tableItem?.y).toBeCloseTo(2.1, 2);
  });
});
