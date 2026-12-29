import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

import { createWorkbook, writeXlsxBrowser, type Cell } from '@pkpilot0026/xlsx';
import { Document, HeadingLevel, Packer, PageBreak, Paragraph, TextRun } from 'docx';
import PptxGenJS from 'pptxgenjs';
import { afterEach, describe, expect, it } from 'vitest';

import {
  ArtifactStore,
  createOfficeMcpHttpServer,
  type OfficeMcpHttpServer,
} from '@pkpilot0026/office-mcp-module';

const cleanups: Array<() => Promise<void>> = [];

afterEach(async () => {
  while (cleanups.length > 0) {
    const fn = cleanups.pop()!;
    await fn();
  }
});

async function startTestServer(options: { authToken?: string } = {}): Promise<{
  server: OfficeMcpHttpServer;
  baseUrl: string;
  mcpUrl: string;
}> {
  const workspaceRoot = await mkdtemp(join(tmpdir(), 'hd2-office-artifact-test-'));
  const server = createOfficeMcpHttpServer({
    host: '127.0.0.1',
    port: 0,
    workspaceRoot,
    workspaceId: 'default',
    ...(options.authToken ? { authToken: options.authToken } : {}),
  });
  const started = await server.start();
  cleanups.push(async () => {
    await server.close();
    await rm(workspaceRoot, { recursive: true, force: true });
  });
  return {
    server,
    baseUrl: `http://${started.host}:${started.port}`,
    mcpUrl: started.url,
  };
}

async function callMcpTool(
  mcpUrl: string,
  name: string,
  args: Record<string, unknown>,
  headers: Record<string, string> = {},
): Promise<{ isError?: boolean; structured: Record<string, unknown> }> {
  const res = await fetch(mcpUrl, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      ...headers,
    },
    body: JSON.stringify({
      jsonrpc: '2.0',
      id: 1,
      method: 'tools/call',
      params: { name, arguments: args },
    }),
  });
  expect(res.status).toBe(200);
  const json = (await res.json()) as {
    result?: { isError?: boolean; structuredContent?: Record<string, unknown>; content?: Array<{ text?: string }> };
    error?: { message: string };
  };
  expect(json.error).toBeUndefined();
  const structured =
    json.result?.structuredContent ??
    (json.result?.content?.[0]?.text ? (JSON.parse(json.result.content[0].text) as Record<string, unknown>) : {});
  return { isError: json.result?.isError, structured };
}

function build100kCellXlsx(): { bytes: Uint8Array; expectedDataSumColB: number; expectedDataRows: number } {
  const headers: Cell[] = Array.from({ length: 10 }, (_, idx) => ({ value: `Col_${idx + 1}` }));
  const rows: Cell[][] = [headers];
  const dataRowCount = 9998; // 1 header + 9998 data + 1 total = 10,000 rows * 10 cols = 100,000 cells
  let expectedSum = 0;

  for (let r = 1; r <= dataRowCount; r++) {
    const valB = r * 10;
    expectedSum += valB;
    const row: Cell[] = [
      { value: `Item-${r}` },
      { value: valB },
      { value: r % 5 },
      { value: r * 2 },
      { value: 100 },
      { value: `Dept-${r % 4}` },
      { value: r + 0.5 },
      { value: r % 2 === 0 },
      { value: `Note-${r}` },
      { value: 1 },
    ];
    rows.push(row);
  }
  // Total row at the bottom (should be excluded from numericColumns sum to avoid double-counting)
  rows.push([
    { value: '합계' },
    { value: expectedSum },
    { value: 0 },
    { value: 0 },
    { value: 0 },
    { value: 'ALL' },
    { value: 0 },
    { value: true },
    { value: 'Total' },
    { value: dataRowCount },
  ]);

  const wb = createWorkbook({
    meta: { title: '100k Benchmark' },
    sheets: [{ name: 'Data100k', rows }],
  });
  return { bytes: writeXlsxBrowser(wb), expectedDataSumColB: expectedSum, expectedDataRows: dataRowCount };
}

async function build50PageDocx(): Promise<Uint8Array> {
  const children: Paragraph[] = [];
  for (let sec = 1; sec <= 50; sec++) {
    if (sec > 1) {
      children.push(new Paragraph({ children: [new PageBreak()] }));
    }
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        children: [new TextRun({ text: `${sec}. Section Title ${sec}`, bold: true })],
      }),
    );
    for (let p = 1; p <= 5; p++) {
      children.push(
        new Paragraph({
          children: [
            new TextRun({
              text:
                p === 1
                  ? `Section ${sec} achieved 12.5% growth and 1,250,000원 revenue in Q${((sec - 1) % 4) + 1}.`
                  : `Detailed narrative paragraph ${p} for section ${sec} describing operational metrics and execution plans.`,
            }),
          ],
        }),
      );
    }
  }
  const doc = new Document({
    title: '50-Page Benchmark Report',
    sections: [{ children }],
  });
  const buf = await Packer.toArrayBuffer(doc);
  return new Uint8Array(buf);
}

describe('ArtifactStore & Office Artifact MCP Tools', () => {
  it('reads 100,000-cell XLSX and 50-page DOCX in <2s with exact aggregates and compact (<10KB) summaries', async () => {
    const store = new ArtifactStore({ cleanupIntervalMs: 0 });
    const { bytes: xlsxBytes, expectedDataSumColB, expectedDataRows } = build100kCellXlsx();
    const docxBytes = await build50PageDocx();

    const xlsxMeta = store.upload('bench-session', '100k.xlsx', xlsxBytes, 'source');
    const docxMeta = store.upload('bench-session', '50pages.docx', docxBytes, 'source');

    const t0 = performance.now();
    const xlsxSummary = store.readArtifact('bench-session', xlsxMeta.artifactId, { mode: 'summary' });
    const xlsxMs = performance.now() - t0;

    const xlsxJsonSize = Buffer.byteLength(JSON.stringify(xlsxSummary));
    expect(xlsxMs).toBeLessThan(2000);
    expect(xlsxJsonSize).toBeLessThan(6500);

    const sheets = xlsxSummary.sheets as Array<{
      name: string;
      rowCount: number;
      colCount: number;
      numericColumns: Array<{ col: string; count: number; sum: number }>;
      totalRows?: Array<{ row: number; values: unknown[] }>;
      sampleRows: unknown[];
      lastRows: unknown[];
    }>;
    expect(sheets).toHaveLength(1);
    expect(sheets[0]!.rowCount).toBe(10000);
    expect(sheets[0]!.colCount).toBe(10);
    expect(sheets[0]!.sampleRows).toHaveLength(5);
    expect(sheets[0]!.lastRows).toHaveLength(3);
    expect(sheets[0]!.totalRows?.length).toBe(1);

    const colB = sheets[0]!.numericColumns.find((c) => c.col === 'B');
    expect(colB?.count).toBe(expectedDataRows);
    expect(colB?.sum).toBe(expectedDataSumColB);

    // Content mode range & find on 100k XLSX
    const xlsxRange = store.readArtifact('bench-session', xlsxMeta.artifactId, {
      mode: 'content',
      range: 'A1:C5',
    });
    expect((xlsxRange.rows as unknown[]).length).toBe(5);

    const xlsxFind = store.readArtifact('bench-session', xlsxMeta.artifactId, {
      mode: 'content',
      find: 'Item-9990',
      limit: 5,
    });
    expect((xlsxFind.rows as unknown[]).length).toBe(1);

    // 50-page DOCX summary benchmark
    const t1 = performance.now();
    const docxSummary = store.readArtifact('bench-session', docxMeta.artifactId, { mode: 'summary' });
    const docxMs = performance.now() - t1;

    const docxJsonSize = Buffer.byteLength(JSON.stringify(docxSummary));
    expect(docxMs).toBeLessThan(2000);
    expect(docxJsonSize).toBeLessThan(8500);
    expect(docxSummary.paragraphCount).toBe(300); // 50 headings + 250 body paragraphs
    expect(Number(docxSummary.estimatedPages)).toBeGreaterThanOrEqual(50);
    expect((docxSummary.outline as unknown[]).length).toBeGreaterThanOrEqual(15);
    expect((docxSummary.keyLines as unknown[]).length).toBeGreaterThan(0);

    // Content mode find with +-1 context
    const docxFind = store.readArtifact('bench-session', docxMeta.artifactId, {
      mode: 'content',
      find: 'Section Title 25',
      limit: 5,
    });
    expect(docxFind.matchCount).toBe(1);

    store.dispose();
  });

  it('creates 1-page PPTX via office_artifact_create, reads it back, and reverse-creates XLSX + DOCX', async () => {
    const { mcpUrl } = await startTestServer();
    const headers = { 'X-Office-Session': 'roundtrip-sess' };

    // 1. Create 1-page PPTX
    const pptxRes = await callMcpTool(
      mcpUrl,
      'office_artifact_create',
      {
        format: 'pptx',
        filename: 'kpi-deck.pptx',
        title: 'Q4 KPI Summary',
        content: {
          slides: [
            {
              title: 'Q4 Executive KPI Summary',
              subtitle: 'Revenue & Margin Overview',
              bullets: ['Revenue grew 24% YoY', 'Operating margin reached 18.5%'],
              blocks: [
                { heading: 'ARR', text: '$42.0M (+24%)' },
                { heading: 'NRR', text: '118%' },
              ],
              table: {
                headers: ['Region', 'Revenue', 'Growth'],
                rows: [
                  ['KR', '18.5B', '+28%'],
                  ['US', '23.5B', '+21%'],
                ],
              },
            },
          ],
        },
      },
      headers,
    );
    expect(pptxRes.isError).toBeUndefined();
    const pptxArtifact = pptxRes.structured.artifact as { artifactId: string; kind: string; role: string };
    expect(pptxArtifact.kind).toBe('pptx');
    expect(pptxArtifact.role).toBe('output');

    // 2. Read PPTX back via office_artifact_read
    const readPptx = await callMcpTool(
      mcpUrl,
      'office_artifact_read',
      { artifactId: pptxArtifact.artifactId, mode: 'content' },
      headers,
    );
    const slides = readPptx.structured.slides as Array<{ textBlocks: string[]; tables: string[][][] }>;
    expect(slides).toHaveLength(1);
    expect(slides[0]!.textBlocks.join(' ')).toContain('Q4 Executive KPI Summary');
    expect(slides[0]!.textBlocks.join(' ')).toContain('Revenue grew 24% YoY');
    expect(slides[0]!.tables).toHaveLength(1);
    expect(slides[0]!.tables[0]![0]).toEqual(['Region', 'Revenue', 'Growth']);

    // 3. Reverse-create XLSX & DOCX from the read PPTX content
    const xlsxRes = await callMcpTool(
      mcpUrl,
      'office_artifact_create',
      {
        format: 'xlsx',
        filename: 'kpi-extracted.xlsx',
        title: 'Extracted KPIs',
        content: {
          sheets: [
            {
              name: 'RegionalKPI',
              headers: slides[0]!.tables[0]![0],
              rows: slides[0]!.tables[0]!.slice(1),
            },
          ],
        },
      },
      headers,
    );
    expect((xlsxRes.structured.artifact as { kind: string }).kind).toBe('xlsx');

    const docxRes = await callMcpTool(
      mcpUrl,
      'office_artifact_create',
      {
        format: 'docx',
        filename: 'kpi-report.docx',
        title: 'Q4 Executive KPI Summary',
        content: {
          sections: [{ heading: 'Highlights', body: slides[0]!.textBlocks.join('\n') }],
          tables: [
            {
              headers: slides[0]!.tables[0]![0]!,
              rows: slides[0]!.tables[0]!.slice(1),
            },
          ],
        },
      },
      headers,
    );
    expect((docxRes.structured.artifact as { kind: string }).kind).toBe('docx');

    // 4. Verify office_artifact_list returns all 3
    const listRes = await callMcpTool(mcpUrl, 'office_artifact_list', {}, headers);
    expect(listRes.structured.count).toBe(3);

    // 5. Verify office_function_describe
    const descRes = await callMcpTool(mcpUrl, 'office_function_describe', { functionId: 'pptx.text.set' }, headers);
    expect(descRes.structured.functionId).toBe('pptx.text.set');
    expect(descRes.structured.inputSchema).toBeTruthy();
  });

  it('supports REST /artifacts/sessions/:id/* lifecycle, applyChanges, copyMedia, and X-Office-Session routing', async () => {
    const { baseUrl, mcpUrl } = await startTestServer({ authToken: 'mcp-secret-123' });
    const session = 'user-rest-session';

    // 1x1 PNG base64
    const pngBase64 =
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

    // Build a source PPTX containing an embedded PNG
    const srcDeck = new PptxGenJS();
    const srcSlide = srcDeck.addSlide();
    srcSlide.addText('Source Slide With Image', { x: 0.5, y: 0.5, w: 5, h: 1 });
    srcSlide.addImage({ data: `image/png;base64,${pngBase64}`, x: 1, y: 1.5, w: 2, h: 2 });
    const srcBytes = (await srcDeck.write({ outputType: 'uint8array' })) as Uint8Array;

    // Upload via REST (no Bearer token required for loopback /artifacts/*)
    const upRes = await fetch(`${baseUrl}/artifacts/sessions/${session}/upload`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        name: 'source-deck.pptx',
        role: 'source',
        contentBase64: Buffer.from(srcBytes).toString('base64'),
      }),
    });
    expect(upRes.status).toBe(201);
    const upJson = (await upRes.json()) as { artifact: { artifactId: string; revision: number } };
    const srcId = upJson.artifact.artifactId;

    // List via REST
    const listRes = await fetch(`${baseUrl}/artifacts/sessions/${session}`);
    expect(listRes.status).toBe(200);
    const listJson = (await listRes.json()) as { artifacts: Array<{ artifactId: string }> };
    expect(listJson.artifacts).toHaveLength(1);

    // Patch role via REST
    const patchRes = await fetch(`${baseUrl}/artifacts/sessions/${session}/${srcId}`, {
      method: 'PATCH',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ role: 'target' }),
    });
    expect(patchRes.status).toBe(200);
    const patchJson = (await patchRes.json()) as { artifact: { role: string } };
    expect(patchJson.artifact.role).toBe('target');

    // Create target DOCX via MCP with Bearer auth + X-Office-Session
    const mcpHeaders = {
      Authorization: 'Bearer mcp-secret-123',
      'X-Office-Session': session,
    };
    const createTarget = await callMcpTool(
      mcpUrl,
      'office_artifact_create',
      {
        format: 'docx',
        filename: 'target-doc.docx',
        content: { paragraphs: ['Initial paragraph'] },
      },
      mcpHeaders,
    );
    const targetId = (createTarget.structured.artifact as { artifactId: string }).artifactId;

    // Copy media from source PPTX to target DOCX
    const copyRes = await callMcpTool(
      mcpUrl,
      'office_artifact_copyMedia',
      { sourceArtifactId: srcId, targetArtifactId: targetId },
      mcpHeaders,
    );
    expect(copyRes.isError).toBeUndefined();
    expect((copyRes.structured.artifact as { revision: number }).revision).toBe(2);

    // Apply changes to target DOCX
    const applyRes = await callMcpTool(
      mcpUrl,
      'office_artifact_applyChanges',
      {
        artifactId: targetId,
        expectedRevision: 2,
        ops: [{ functionId: 'docx.paragraph.insert', request: { text: 'Appended via applyChanges' } }],
      },
      mcpHeaders,
    );
    expect(applyRes.isError).toBeUndefined();
    expect((applyRes.structured.artifact as { revision: number }).revision).toBe(3);

    // Stale revision check
    const staleRes = await callMcpTool(
      mcpUrl,
      'office_artifact_applyChanges',
      {
        artifactId: targetId,
        expectedRevision: 1,
        ops: [{ functionId: 'docx.paragraph.insert', request: { text: 'Should fail' } }],
      },
      mcpHeaders,
    );
    expect(staleRes.isError).toBe(true);

    // Download via REST & check headers
    const dlRes = await fetch(`${baseUrl}/artifacts/sessions/${session}/${targetId}/download`);
    expect(dlRes.status).toBe(200);
    expect(dlRes.headers.get('x-artifact-revision')).toBe('3');
    expect(dlRes.headers.get('content-disposition')).toContain('target-doc.docx');
    const dlBuf = new Uint8Array(await dlRes.arrayBuffer());
    expect(dlBuf.length).toBeGreaterThan(1000);

    // Delete via REST
    const delRes = await fetch(`${baseUrl}/artifacts/sessions/${session}/${srcId}`, { method: 'DELETE' });
    expect(delRes.status).toBe(200);
  });
});
