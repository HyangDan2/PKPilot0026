import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

import { unzipMap } from '@pkpilot0026/opc';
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

    const restAuthHeaders = { Authorization: 'Bearer mcp-secret-123' };

    // Unauthenticated /artifacts/* must be rejected with 401 when authToken is configured
    const unauthUp = await fetch(`${baseUrl}/artifacts/sessions/${session}`);
    expect(unauthUp.status).toBe(401);

    // Upload via REST with Bearer token
    const upRes = await fetch(`${baseUrl}/artifacts/sessions/${session}/upload`, {
      method: 'POST',
      headers: { ...restAuthHeaders, 'Content-Type': 'application/json' },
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
    const listRes = await fetch(`${baseUrl}/artifacts/sessions/${session}`, { headers: restAuthHeaders });
    expect(listRes.status).toBe(200);
    const listJson = (await listRes.json()) as { artifacts: Array<{ artifactId: string }> };
    expect(listJson.artifacts).toHaveLength(1);

    // Patch role via REST
    const patchRes = await fetch(`${baseUrl}/artifacts/sessions/${session}/${srcId}`, {
      method: 'PATCH',
      headers: { ...restAuthHeaders, 'Content-Type': 'application/json' },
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
    const dlRes = await fetch(`${baseUrl}/artifacts/sessions/${session}/${targetId}/download`, {
      headers: restAuthHeaders,
    });
    expect(dlRes.status).toBe(200);
    expect(dlRes.headers.get('x-artifact-revision')).toBe('3');
    expect(dlRes.headers.get('content-disposition')).toContain('target-doc.docx');
    const dlBuf = new Uint8Array(await dlRes.arrayBuffer());
    expect(dlBuf.length).toBeGreaterThan(1000);

    // Delete via REST
    const delRes = await fetch(`${baseUrl}/artifacts/sessions/${session}/${srcId}`, {
      method: 'DELETE',
      headers: restAuthHeaders,
    });
    expect(delRes.status).toBe(200);
  });

  it('supports common /files binary upload/download, enforces Bearer + X-MCP-Session, and emits resource_link', async () => {
    const { baseUrl, mcpUrl } = await startTestServer({ authToken: 'file-secret-456' });
    const auth = { Authorization: 'Bearer file-secret-456' };

    // Missing token -> 401
    expect((await fetch(`${baseUrl}/files?name=test.xlsx`, { method: 'POST', body: 'x' })).status).toBe(401);
    // Missing session -> 400
    expect((await fetch(`${baseUrl}/files?name=test.xlsx`, { method: 'POST', headers: auth, body: 'x' })).status).toBe(400);

    // Create a valid XLSX via MCP and verify resource_link content block
    const mcpRes = await fetch(mcpUrl, {
      method: 'POST',
      headers: { ...auth, 'Content-Type': 'application/json', 'X-MCP-Session': 'c_sess_a' },
      body: JSON.stringify({
        jsonrpc: '2.0',
        id: 1,
        method: 'tools/call',
        params: {
          name: 'office_artifact_create',
          arguments: {
            format: 'xlsx',
            filename: '예산.xlsx',
            content: { sheets: [{ name: 'Sheet1', headers: ['A'], rows: [['1']] }] },
          },
        },
      }),
    });
    const mcpJson = (await mcpRes.json()) as {
      result: { content: Array<{ type: string; uri?: string; name?: string; mimeType?: string; size?: number }> };
    };
    const link = mcpJson.result.content.find((c) => c.type === 'resource_link');
    expect(link).toBeTruthy();
    expect(link?.uri).toMatch(/^mcp-file:\/\/\//);
    expect(link?.name).toBe('예산.xlsx');
    const fileId = decodeURIComponent(link!.uri!.slice('mcp-file:///'.length));

    // Download via /files/:fileId in same session
    const dl = await fetch(`${baseUrl}/files/${encodeURIComponent(fileId)}`, {
      headers: { ...auth, 'X-MCP-Session': 'c_sess_a' },
    });
    expect(dl.status).toBe(200);
    const bytes = new Uint8Array(await dl.arrayBuffer());
    expect(bytes.length).toBeGreaterThan(100);

    // Different session -> 404
    const dlOther = await fetch(`${baseUrl}/files/${encodeURIComponent(fileId)}`, {
      headers: { ...auth, 'X-MCP-Session': 'c_sess_b' },
    });
    expect(dlOther.status).toBe(404);

    // Re-upload binary bytes via POST /files?name=... into session B and read via office_artifact_read
    const up = await fetch(`${baseUrl}/files?name=${encodeURIComponent('복사본.xlsx')}`, {
      method: 'POST',
      headers: { ...auth, 'X-MCP-Session': 'c_sess_b', 'Content-Type': 'application/octet-stream' },
      body: bytes,
    });
    expect(up.status).toBe(201);
    const upJson = (await up.json()) as { fileId: string; name: string; sizeBytes: number };
    expect(upJson.name).toBe('복사본.xlsx');
    expect(upJson.sizeBytes).toBe(bytes.length);

    const readRes = await callMcpTool(
      mcpUrl,
      'office_artifact_read',
      { artifactId: upJson.fileId, mode: 'summary' },
      { ...auth, 'X-MCP-Session': 'c_sess_b' },
    );
    expect(readRes.isError).toBeUndefined();
    expect((readRes.structured.artifact as { name: string }).name).toBe('복사본.xlsx');
  });

  it('creates executive 1-page PPTX with headline, summary, col chart (ppt/charts/chart1.xml), and conclusion', async () => {
    const store = new ArtifactStore({ cleanupIntervalMs: 0 });
    const created = await store.createArtifact({
      sessionId: 'exec-pptx-sess',
      format: 'pptx',
      filename: 'exec-summary.pptx',
      title: '2026 Q4 실적 요약',
      content: {
        slides: [
          {
            headline: '2026 Q4 경영 실적 및 성장 요약',
            subtitle: '매출·영업이익 핵심 지표 (단위: 억원)',
            summary: [
              '전년 동기 대비 매출 24.5% 성장 달성',
              '영업이익률 18.2%로 목표치 초과',
              '해외 법인 매출 비중 42% 돌파',
            ],
            chart: {
              type: 'col',
              title: '분기별 매출 추이',
              labels: ['Q1', 'Q2', 'Q3', 'Q4'],
              series: [
                { name: '매출', values: [120, 145, 168, 210] },
                { name: '영업이익', values: [18, 24, 29, 38] },
              ],
            },
            conclusion: 'Q4 사상 최대 실적 달성 및 2027년 25% 성장 기반 확보',
          },
        ],
      },
    });

    const record = store.get('exec-pptx-sess', created.artifact.artifactId);
    const parts = unzipMap(record.bytes);
    expect(parts.has('ppt/slides/slide1.xml')).toBe(true);
    expect(parts.has('ppt/charts/chart1.xml')).toBe(true);

    const slideXml = new TextDecoder().decode(parts.get('ppt/slides/slide1.xml'));
    expect(slideXml).toContain('2026 Q4 경영 실적 및 성장 요약');
    expect(slideXml).toContain('핵심 요약');
    expect(slideXml).toContain('결론');

    store.dispose();
  });

  it('creates executive 1-page DOCX with headline, summary, col chart (word/media/image*.png), and conclusion', async () => {
    const store = new ArtifactStore({ cleanupIntervalMs: 0 });
    const created = await store.createArtifact({
      sessionId: 'exec-docx-sess',
      format: 'docx',
      filename: 'exec-report.docx',
      title: '2026 Q4 경영 보고서',
      content: {
        headline: '2026 Q4 경영 실적 보고서',
        subtitle: '핵심 성과 요약 및 분기별 추이',
        summary: [
          '매출 210억원 달성 (YoY +24.5%)',
          '영업이익 38억원 (이익률 18.1%)',
        ],
        chart: {
          type: 'col',
          title: '분기별 매출 및 이익',
          labels: ['Q1', 'Q2', 'Q3', 'Q4'],
          series: [
            { name: '매출', values: [120, 145, 168, 210] },
            { name: '영업이익', values: [18, 24, 29, 38] },
          ],
        },
        conclusion: '핵심 사업부 성장세 지속으로 차기 분기 목표 상향 조정 권고',
      },
    });

    const record = store.get('exec-docx-sess', created.artifact.artifactId);
    const parts = unzipMap(record.bytes);
    expect(parts.has('word/document.xml')).toBe(true);

    const mediaPngKeys = Array.from(parts.keys()).filter((k) => /^word\/media\/image\d+\.png$/i.test(k));
    expect(mediaPngKeys.length).toBeGreaterThanOrEqual(1);

    const pngBytes = parts.get(mediaPngKeys[0]!)!;
    // Verify PNG magic signature
    expect(Array.from(pngBytes.subarray(0, 8))).toEqual([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

    const docXml = new TextDecoder().decode(parts.get('word/document.xml'));
    expect(docXml).toContain('2026 Q4 경영 실적 보고서');
    expect(docXml).toContain('핵심 요약');
    expect(docXml).toContain('결론');

    store.dispose();
  });

  it('aggregates 100,000-cell XLSX via groupBy="분기" with zero double-counting of mid-table 소계 and final 총계 in <1s', async () => {
    const headers: Cell[] = [
      { value: 'ID' },
      { value: '분기' },
      { value: '매출' },
      { value: '비용' },
      { value: '수량' },
      { value: 'Region' },
      { value: '이익' },
      { value: 'Active' },
      { value: '비고' },
      { value: 'Count' },
    ];
    const rows: Cell[][] = [headers];
    const quarters = ['Q1', 'Q2', 'Q3', 'Q4'] as const;
    const perQuarterDataRows = [2499, 2499, 2498, 2498]; // sum = 9994; +1 header +4 소계 +1 총계 = 10,000 rows * 10 cols = 100,000 cells
    const expectedRevenue: Record<string, number> = { Q1: 0, Q2: 0, Q3: 0, Q4: 0 };
    const expectedCost: Record<string, number> = { Q1: 0, Q2: 0, Q3: 0, Q4: 0 };
    let grandRevenue = 0;
    let grandCost = 0;
    let rowId = 1;

    for (let qIdx = 0; qIdx < quarters.length; qIdx++) {
      const q = quarters[qIdx]!;
      const count = perQuarterDataRows[qIdx]!;
      let qRev = 0;
      let qCost = 0;
      for (let i = 1; i <= count; i++) {
        const rev = (qIdx + 1) * 1000 + i;
        const cost = (qIdx + 1) * 400 + (i % 50);
        qRev += rev;
        qCost += cost;
        rows.push([
          { value: `ROW-${rowId++}` },
          { value: q },
          { value: rev },
          { value: cost },
          { value: i % 10 },
          { value: `R-${i % 3}` },
          { value: rev - cost },
          { value: i % 2 === 0 },
          { value: 'ok' },
          { value: 1 },
        ]);
      }
      expectedRevenue[q] = qRev;
      expectedCost[q] = qCost;
      grandRevenue += qRev;
      grandCost += qCost;

      // Mid-table subtotal row (must be skipped!)
      rows.push([
        { value: `${q} 소계` },
        { value: q },
        { value: qRev },
        { value: qCost },
        { value: 0 },
        { value: 'ALL' },
        { value: qRev - qCost },
        { value: true },
        { value: 'subtotal' },
        { value: count },
      ]);
    }

    // Final grand total row (must be skipped!)
    rows.push([
      { value: '총계' },
      { value: 'ALL' },
      { value: grandRevenue },
      { value: grandCost },
      { value: 0 },
      { value: 'ALL' },
      { value: grandRevenue - grandCost },
      { value: true },
      { value: 'grand total' },
      { value: 9994 },
    ]);

    expect(rows.length).toBe(10000);

    const wb = createWorkbook({
      meta: { title: '100k GroupBy Benchmark' },
      sheets: [{ name: 'Quarterly', rows }],
    });
    const bytes = writeXlsxBrowser(wb);

    const store = new ArtifactStore({ cleanupIntervalMs: 0 });
    const meta = store.upload('groupby-sess', 'quarterly-100k.xlsx', bytes, 'source');

    const t0 = performance.now();
    const res = store.readArtifact('groupby-sess', meta.artifactId, {
      mode: 'summary',
      groupBy: '분기',
    });
    const elapsedMs = performance.now() - t0;

    expect(elapsedMs).toBeLessThan(1000);
    expect(Buffer.byteLength(JSON.stringify(res))).toBeLessThan(8000);

    const sheets = res.sheets as Array<{
      name: string;
      groupByColumn: string;
      groupByHeader: string;
      totalDataRows: number;
      skippedTotalRows: number;
      groupCount: number;
      groups: Array<{
        group: string;
        rowCount: number;
        totals: Record<string, number>;
        averages: Record<string, number>;
      }>;
    }>;

    expect(sheets).toHaveLength(1);
    const sheet = sheets[0]!;
    expect(sheet.name).toBe('Quarterly');
    expect(sheet.groupByColumn).toBe('B');
    expect(sheet.groupByHeader).toBe('분기');
    expect(sheet.totalDataRows).toBe(9994);
    expect(sheet.skippedTotalRows).toBe(5);
    expect(sheet.groupCount).toBe(4);

    for (let qIdx = 0; qIdx < quarters.length; qIdx++) {
      const q = quarters[qIdx]!;
      const g = sheet.groups.find((item) => item.group === q);
      expect(g).toBeDefined();
      expect(g!.rowCount).toBe(perQuarterDataRows[qIdx]);
      expect(g!.totals['매출']).toBe(expectedRevenue[q]);
      expect(g!.totals['비용']).toBe(expectedCost[q]);
      expect(g!.averages['매출']).toBe(
        Number((expectedRevenue[q]! / perQuarterDataRows[qIdx]!).toFixed(6)),
      );
    }

    // Verify MCP tool endpoint passes groupBy through (including column letter "B")
    const { mcpUrl } = await startTestServer();
    const reqHeaders = { 'X-Office-Session': 'mcp-groupby-sess' };
    const uploadRes = await callMcpTool(
      mcpUrl,
      'office_artifact_create',
      {
        format: 'xlsx',
        filename: 'mini.xlsx',
        content: {
          sheets: [
            {
              name: 'Sales',
              headers: ['Item', 'Region', 'Amount'],
              rows: [
                ['A1', 'East', 100],
                ['A2', 'East', 200],
                ['소계', 'East', 300],
                ['B1', 'West', 50],
              ],
            },
          ],
        },
      },
      reqHeaders,
    );
    expect(uploadRes.isError).toBeUndefined();
    const createdId = (uploadRes.structured.artifact as { artifactId: string }).artifactId;

    const readRes = await callMcpTool(
      mcpUrl,
      'office_artifact_read',
      {
        artifactId: createdId,
        mode: 'content',
        groupBy: 'B',
      },
      reqHeaders,
    );
    expect(readRes.isError).toBeUndefined();
    const mcpSheets = readRes.structured.sheets as Array<{
      skippedTotalRows: number;
      totalDataRows: number;
      groups: Array<{ group: string; rowCount: number; totals: Record<string, number> }>;
    }>;
    expect(mcpSheets).toHaveLength(1);
    expect(mcpSheets[0]!.skippedTotalRows).toBe(1);
    expect(mcpSheets[0]!.totalDataRows).toBe(3);
    expect(mcpSheets[0]!.groups.find((g) => g.group === 'East')?.totals['Amount']).toBe(300);
    expect(mcpSheets[0]!.groups.find((g) => g.group === 'West')?.totals['Amount']).toBe(50);

    store.dispose();
  });

  it('preserves chart.unit in PPTX chart1.xml and DOCX chart heading/table, normalizes literal \\n, and reads PPTX charts directly', async () => {
    const { server, mcpUrl } = await startTestServer();
    const headers = { 'X-Office-Session': 'chart-unit-sess' };

    const pptxRes = await callMcpTool(
      mcpUrl,
      'office_artifact_create',
      {
        format: 'pptx',
        filename: 'quarterly-revenue.pptx',
        content: {
          slides: [
            {
              headline: '2026 분기별 매출\\n요약 보고',
              subtitle: '단위: 원',
              summary: ['1분기 대비 4분기 80% 성장\\n전사 목표 초과 달성'],
              conclusion: '하반기 성장세 지속\\n연간 목표 달성 전망',
              chart: {
                type: 'col',
                title: '분기별 매출',
                unit: '원',
                labels: ['2026 Q1', '2026 Q2', '2026 Q3', '2026 Q4'],
                series: [
                  { name: '매출액', values: [1000000, 1250000, 1500000, 1800000] },
                  { name: '영업이익', values: [200000, 260000, 320000, 410000] },
                ],
              },
            },
          ],
        },
      },
      headers,
    );
    expect(pptxRes.isError).toBeUndefined();
    const pptxId = (pptxRes.structured.artifact as { artifactId: string }).artifactId;

    // Inspect raw ppt/charts/chart*.xml and ppt/slides/slide1.xml
    const pptxRecord = server.artifactStore.get('chart-unit-sess', pptxId)!;
    const pptxParts = unzipMap(pptxRecord.bytes);
    const chartPartKey = Array.from(pptxParts.keys()).find((k) => /^ppt\/charts\/chart\d+\.xml$/i.test(k));
    expect(chartPartKey).toBeDefined();
    const chart1Xml = new TextDecoder().decode(pptxParts.get(chartPartKey!)!);
    expect(chart1Xml).toContain('분기별 매출 (단위: 원)');

    const slide1Xml = new TextDecoder().decode(pptxParts.get('ppt/slides/slide1.xml')!);
    expect(slide1Xml).not.toContain('\\n');
    expect(slide1Xml).toContain('2026 분기별 매출');
    expect(slide1Xml).toContain('요약 보고');

    // Read PPTX in summary mode -> charts array present
    const readSummary = await callMcpTool(
      mcpUrl,
      'office_artifact_read',
      { artifactId: pptxId, mode: 'summary' },
      headers,
    );
    expect(readSummary.isError).toBeUndefined();
    const summaryCharts = readSummary.structured.charts as Array<{
      partName: string;
      title: string | null;
      categories: string[];
      series: Array<{ name: string; values: number[] }>;
    }>;
    expect(summaryCharts).toHaveLength(1);
    expect(summaryCharts[0]).toEqual({
      partName: chartPartKey,
      title: '분기별 매출 (단위: 원)',
      categories: ['2026 Q1', '2026 Q2', '2026 Q3', '2026 Q4'],
      series: [
        { name: '매출액', values: [1000000, 1250000, 1500000, 1800000] },
        { name: '영업이익', values: [200000, 260000, 320000, 410000] },
      ],
    });

    // Read PPTX in content mode -> charts array present
    const readContent = await callMcpTool(
      mcpUrl,
      'office_artifact_read',
      { artifactId: pptxId, mode: 'content' },
      headers,
    );
    expect(readContent.isError).toBeUndefined();
    const contentCharts = readContent.structured.charts as typeof summaryCharts;
    expect(contentCharts).toEqual(summaryCharts);

    // Create DOCX with chart.unit and literal \n
    const docxRes = await callMcpTool(
      mcpUrl,
      'office_artifact_create',
      {
        format: 'docx',
        filename: 'quarterly-revenue.docx',
        content: {
          headline: '2026 분기별 매출 보고서',
          summary: ['매출 성장\\n안정적 수익성 유지'],
          chart: {
            type: 'col',
            title: '분기별 매출',
            unit: '원',
            labels: ['2026 Q1', '2026 Q2', '2026 Q3', '2026 Q4'],
            series: [{ name: '매출액', values: [1000000, 1250000, 1500000, 1800000] }],
          },
        },
      },
      headers,
    );
    expect(docxRes.isError).toBeUndefined();
    const docxId = (docxRes.structured.artifact as { artifactId: string }).artifactId;

    const readDocx = await callMcpTool(
      mcpUrl,
      'office_artifact_read',
      { artifactId: docxId, mode: 'content' },
      headers,
    );
    expect(readDocx.isError).toBeUndefined();
    const docxParagraphs = readDocx.structured.paragraphs as Array<{ text: string }>;
    const docxTables = readDocx.structured.tables as string[][][];
    expect(docxParagraphs.some((p) => p.text.includes('핵심 차트 — 분기별 매출 (단위: 원)'))).toBe(true);
    expect(docxTables.some((t) => t[0]?.includes('매출액 (원)'))).toBe(true);
  });
});
