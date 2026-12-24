/**
 * R2.0 Office MCP — 표준 SDK / 독립 MCP client E2E 검증.
 *
 * 실행:
 *   MCPILOT_DIR=/abs/path/to/frozen/MCPilot0001 \
 *   npx tsx docs/engineering-a/wo-r20-a/tools/mcp-e2e.ts [--out <evidence.json>]
 *
 * 검증 범위:
 *  1) 로컬 stdio — 공식 `@modelcontextprotocol/sdk` Client(`StdioClientTransport`)로
 *     initialize → tools/list(124) → tools/call 로 XLSX/PPTX/DOCX 생성·읽기·부분 수정·검증·저장·
 *     재개방 + 비대상 파트 보존 + 부정 경로(권한/리비전/인자/경로/미등록 도구).
 *  2) 기본 거부 host 승인 서버 — ask 도구가 APPROVAL_REQUIRED로 거부되고 조회는 허용됨.
 *  3) Streamable HTTP — 같은 freeze 런타임의 `startHttpServer`(loopback + Bearer)로 두 세션을
 *     열어 도구 호출·세션 간 격리(SESSION_MISMATCH)·무인증 401 확인.
 *  4) in-process 하네스 — 취소(TOOL_CANCELLED, 문서 무변경)와 모듈 해제/재등록.
 *
 * 산출물: 합성 문서 파일의 SHA-256, 비대상 파트 보존 비교, 각 검사 PASS/FAIL과 실행 시각을
 * JSON으로 저장한다. 실제 fixture 파일 자체는 임시 workspace에만 남기고 저장소에 넣지 않는다.
 */

import { spawn } from 'node:child_process';
import { createHash, randomBytes } from 'node:crypto';
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

import { sha256Hex } from '@pkpilot0026/core';
import { createOfficeMcpModule, officeToolListJson } from '@pkpilot0026/office-mcp-module';
import { unzipMap } from '@pkpilot0026/opc';

const here = fileURLToPath(new URL('.', import.meta.url));
const repoRoot = resolve(here, '../../../..');
const serverScript = join(here, 'office-mcp-stdio-server.ts');
const httpServerScript = join(here, 'office-mcp-http-server.ts');
const tsxCli = join(repoRoot, 'node_modules/tsx/dist/cli.mjs');

const mcpilotDir = process.env.MCPILOT_DIR;
if (!mcpilotDir) {
  process.stderr.write('MCPILOT_DIR is required (path to frozen MCPilot0001 checkout)\n');
  process.exit(2);
}

/* ------------------------------------------------------------------------- */
/* official MCP SDK client (from frozen MCPilot0001 node_modules)             */
/* ------------------------------------------------------------------------- */

const sdkRoot = join(mcpilotDir, 'node_modules/@modelcontextprotocol/sdk');
const sdkPkg = JSON.parse(await readFile(join(sdkRoot, 'package.json'), 'utf8')) as { version: string };
const sdkClientBase = join(sdkRoot, 'dist/esm/client');
const { Client } = (await import(pathToFileURL(join(sdkClientBase, 'index.js')).href)) as any;
const { StdioClientTransport } = (await import(pathToFileURL(join(sdkClientBase, 'stdio.js')).href)) as any;
const { StreamableHTTPClientTransport } = (await import(pathToFileURL(join(sdkClientBase, 'streamableHttp.js')).href)) as any;

/* ------------------------------------------------------------------------- */
/* evidence helpers                                                          */
/* ------------------------------------------------------------------------- */

interface Check {
  id: string;
  pass: boolean;
  detail: string;
}

const checks: Check[] = [];
const logLines: string[] = [];

function log(line: string): void {
  logLines.push(line);
  process.stdout.write(`${line}\n`);
}

function check(id: string, pass: boolean, detail: string): void {
  checks.push({ id, pass, detail });
  log(`${pass ? 'PASS' : 'FAIL'} ${id} — ${detail}`);
}

function must(id: string, pass: boolean, detail: string): void {
  check(id, pass, detail);
  if (!pass) throw new Error(`${id}: ${detail}`);
}

function parseResult(result: any): { isError: boolean; structured: any; payload: any; text: string } {
  const content: any[] = Array.isArray(result?.content) ? result.content : [];
  const textBlock = content.find((block) => block?.type === 'text');
  const text = typeof textBlock?.text === 'string' ? textBlock.text : '';
  let payload: any = null;
  try {
    payload = text ? JSON.parse(text) : null;
  } catch {
    payload = null;
  }
  return { isError: result?.isError === true, structured: result?.structuredContent ?? null, payload, text };
}

async function callTool(client: any, name: string, args: unknown): Promise<{ threw: boolean; errorCode?: number; errorMessage?: string; result?: any }> {
  try {
    const result = await client.callTool({ name, arguments: args });
    return { threw: false, result };
  } catch (error: any) {
    return { threw: true, errorCode: error?.code, errorMessage: error?.message ?? String(error) };
  }
}

async function callOk(client: any, name: string, args: unknown, id: string): Promise<any> {
  const outcome = await callTool(client, name, args);
  if (outcome.threw) throw new Error(`${id}: ${name} threw ${outcome.errorCode} ${outcome.errorMessage}`);
  const parsed = parseResult(outcome.result);
  if (parsed.isError) throw new Error(`${id}: ${name} returned isError ${parsed.text}`);
  return parsed.structured;
}

async function expectError(
  client: any,
  name: string,
  args: unknown,
  expectedCode: string,
  id: string,
): Promise<void> {
  const outcome = await callTool(client, name, args);
  if (outcome.threw) {
    const isUnknownTool = expectedCode === 'TOOL_NOT_FOUND' && outcome.errorCode === -32602;
    check(id, isUnknownTool, `threw ${outcome.errorCode} ${outcome.errorMessage}`);
    return;
  }
  const parsed = parseResult(outcome.result);
  const actual = parsed.payload?.code ?? (parsed.isError ? 'IS_ERROR_WITHOUT_CODE' : 'OK');
  check(id, parsed.isError === true && actual === expectedCode, `isError=${parsed.isError} code=${actual} (expected ${expectedCode})`);
}

function partHashes(bytes: Uint8Array): Record<string, string> {
  const out: Record<string, string> = {};
  for (const [name, data] of unzipMap(bytes)) {
    out[name] = createHash('sha256').update(data).digest('hex');
  }
  return out;
}

function diffParts(before: Uint8Array, after: Uint8Array): { changed: string[]; added: string[]; removed: string[]; nonTargetPreserved: boolean } {
  const a = partHashes(before);
  const b = partHashes(after);
  const changed = Object.keys(a).filter((key) => key in b && a[key] !== b[key]).sort();
  const added = Object.keys(b).filter((key) => !(key in a)).sort();
  const removed = Object.keys(a).filter((key) => !(key in b)).sort();
  const nonTargetPreserved =
    added.length === 0 && removed.length === 0 && Object.keys(a).filter((key) => !changed.includes(key)).every((key) => a[key] === b[key]);
  return { changed, added, removed, nonTargetPreserved };
}

async function readBytes(path: string): Promise<Uint8Array> {
  return new Uint8Array(await readFile(path));
}

/* ------------------------------------------------------------------------- */
/* 1) stdio E2E                                                               */
/* ------------------------------------------------------------------------- */

async function startStdioClient(workspaceRoot: string, approve: boolean, clientName: string): Promise<{
  client: any;
  transport: any;
  stderr: string[];
  stop: () => Promise<void>;
}> {
  const env: Record<string, string> = {};
  for (const [key, value] of Object.entries(process.env)) if (typeof value === 'string') env[key] = value;
  env.MCPILOT_DIR = mcpilotDir!;
  env.OFFICE_MCP_WORKSPACE = workspaceRoot;
  env.OFFICE_MCP_WORKSPACE_ID = 'ws';
  if (approve) env.OFFICE_MCP_APPROVE = 'allow';
  else delete env.OFFICE_MCP_APPROVE;

  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [tsxCli, serverScript],
    cwd: repoRoot,
    env,
    stderr: 'pipe',
  });
  const stderr: string[] = [];
  transport.stderr?.on('data', (chunk: Buffer) => stderr.push(chunk.toString('utf8')));
  const client = new Client({ name: clientName, version: '1.0.0' });
  await client.connect(transport);
  return {
    client,
    transport,
    stderr,
    stop: async () => {
      await client.close().catch(() => undefined);
    },
  };
}

async function runStdioScenario(): Promise<Record<string, unknown>> {
  const workspaceRoot = await mkdtemp(join(tmpdir(), 'pk26-r20-e2e-stdio-'));
  await mkdir(join(workspaceRoot, 'e2e'), { recursive: true });
  const { client, stderr, stop } = await startStdioClient(workspaceRoot, true, 'pk26-r20-e2e');
  const evidence: Record<string, unknown> = { workspaceKind: 'ephemeral-tmp', artifacts: {} as Record<string, unknown> };
  try {
    const serverInfo = client.getServerInfo?.() ?? client.getServerVersion?.() ?? null;
    const capabilities = client.getServerCapabilities();
    const listed = await client.listTools();
    const toolNames: string[] = (listed.tools ?? []).map((tool: any) => tool.name);
    const localList = officeToolListJson();
    check('stdio.initialize', Boolean(serverInfo), `server=${JSON.stringify(serverInfo)} capabilities=${Object.keys(capabilities ?? {}).join(',')}`);
    must(
      'stdio.tools/list.count',
      toolNames.length === 124,
      `tools=${toolNames.length} (expected 124), registryDigest=${localList.digest}`,
    );
    check(
      'stdio.tools/list.names',
      toolNames.includes('pptx_text_set') && toolNames.includes('office_document_create') && toolNames.includes('xlsx_cell_set'),
      'representative names present (pptx_text_set, office_document_create, xlsx_cell_set)',
    );
    const setTool = (listed.tools ?? []).find((tool: any) => tool.name === 'pptx_text_set');
    const setInput = setTool?.inputSchema;
    check(
      'stdio.tools/list.schema-envelope',
      setInput?.type === 'object'
        && setInput?.required?.includes('documentId') === true
        && setInput?.required?.includes('input') === true
        && setInput?.properties?.input?.type === 'object',
      `envelope keys=${Object.keys(setInput?.properties ?? {}).join(',')} input.title=${setInput?.properties?.input?.title}`,
    );
    const deleteTool = (listed.tools ?? []).find((tool: any) => tool.name === 'pptx_slide_delete');
    const inspectTool = (listed.tools ?? []).find((tool: any) => tool.name === 'pptx_slide_inspect');
    check(
      'stdio.tools/list.annotations',
      deleteTool?.annotations?.destructiveHint === true && inspectTool?.annotations?.readOnlyHint === true,
      `delete.destructiveHint=${deleteTool?.annotations?.destructiveHint} inspect.readOnlyHint=${inspectTool?.annotations?.readOnlyHint}`,
    );
    check('stdio.tools/list.outputSchema', Boolean(setTool?.outputSchema), `outputSchema present=${Boolean(setTool?.outputSchema)}`);

    const artifacts: Record<string, unknown> = {};

    /* ---------------- XLSX ---------------- */
    const xlsxPath = join(workspaceRoot, 'e2e', 'q1.xlsx');
    const xlsxCreated = await callOk(
      client,
      'office_document_create',
      {
        workspaceId: 'ws',
        path: 'e2e/q1.xlsx',
        format: 'xlsx',
        documentId: 'xlsx-1',
        spec: {
          meta: { title: 'Q1 synthetic' },
          sheets: [
            { name: 'Data', rows: [['Item', 'Qty'], ['A', 1], ['B', 2]], tabColor: '#445566' },
            { name: 'Notes', rows: [['keep me']] },
          ],
        },
      },
      'xlsx.create',
    );
    const xlsxBefore = await readBytes(xlsxPath);
    const xlsxRev0 = xlsxCreated.document.revision;
    check('xlsx.create', sha256Hex(xlsxBefore) === xlsxCreated.document.originalDigest, `documentId=${xlsxCreated.document.documentId} rev=${xlsxRev0} sha256=${sha256Hex(xlsxBefore)}`);

    const xlsxRead = await callOk(client, 'xlsx_sheet_read', { documentId: 'xlsx-1', input: { sheet: 'Data' } }, 'xlsx.read');
    check('xlsx.read', xlsxRead.value.rows.length === 3 && xlsxRead.value.rows[1][1].value === 1, `rows=${xlsxRead.value.rows.length} B2=${JSON.stringify(xlsxRead.value.rows[1][1])}`);

    const xlsxSet = await callOk(
      client,
      'xlsx_cell_set',
      { documentId: 'xlsx-1', expectedRevision: xlsxRev0, input: { sheet: 'Data', address: 'B2', value: { kind: 'number', value: 42 } } },
      'xlsx.cell.set',
    );
    const xlsxRev1 = xlsxSet.meta.revisionAfter;
    check('xlsx.cell.set', xlsxRev1 !== xlsxRev0 && xlsxSet.meta.changedParts.includes('xl/worksheets/sheet1.xml'), `rev ${xlsxRev0} -> ${xlsxRev1} changedParts=${xlsxSet.meta.changedParts.join(',')}`);

    const xlsxValidate = await callOk(client, 'office_document_validate', { documentId: 'xlsx-1' }, 'xlsx.validate');
    check('xlsx.validate', xlsxValidate.validation.ok === true && xlsxValidate.revision === xlsxRev1, `ok=${xlsxValidate.validation.ok} parts=${xlsxValidate.parts} objects=${xlsxValidate.objects}`);

    const xlsxSaved = await callOk(client, 'office_document_save', { documentId: 'xlsx-1', expectedRevision: xlsxRev1 }, 'xlsx.save');
    const xlsxAfter = await readBytes(xlsxPath);
    const xlsxDiff = diffParts(xlsxBefore, xlsxAfter);
    check(
      'xlsx.save.preservation',
      xlsxSaved.saved.sha256 === sha256Hex(xlsxAfter) && xlsxDiff.changed.join(',') === 'xl/worksheets/sheet1.xml' && xlsxDiff.nonTargetPreserved,
      `sha256=${xlsxSaved.saved.sha256} byteLength=${xlsxSaved.saved.byteLength} changed=${xlsxDiff.changed.join(',')} nonTargetPreserved=${xlsxDiff.nonTargetPreserved}`,
    );

    await callOk(client, 'office_document_close', { documentId: 'xlsx-1' }, 'xlsx.close');
    const xlsxReopened = await callOk(client, 'office_document_open', { workspaceId: 'ws', path: 'e2e/q1.xlsx', documentId: 'xlsx-2' }, 'xlsx.reopen');
    const xlsxReadBack = await callOk(client, 'xlsx_sheet_read', { documentId: 'xlsx-2', input: { sheet: 'Data' } }, 'xlsx.read-back');
    check(
      'xlsx.save.reopen',
      xlsxReopened.document.originalDigest === xlsxSaved.saved.sha256 && xlsxReadBack.value.rows[1][1].value === 42,
      `originalDigest=${xlsxReopened.document.originalDigest} B2=${xlsxReadBack.value.rows[1][1].value}`,
    );
    artifacts.xlsx = {
      path: 'e2e/q1.xlsx',
      originalDigest: xlsxCreated.document.originalDigest,
      savedSha256: xlsxSaved.saved.sha256,
      byteLength: xlsxSaved.saved.byteLength,
      revisionBefore: xlsxRev0,
      revisionAfter: xlsxRev1,
      changedParts: xlsxDiff.changed,
      addedParts: xlsxDiff.added,
      removedParts: xlsxDiff.removed,
      nonTargetPreserved: xlsxDiff.nonTargetPreserved,
      partCount: Object.keys(partHashes(xlsxAfter)).length,
    };

    /* ---------------- PPTX ---------------- */
    const pptxPath = join(workspaceRoot, 'e2e', 'deck.pptx');
    const pptxCreated = await callOk(
      client,
      'office_document_create',
      {
        workspaceId: 'ws',
        path: 'e2e/deck.pptx',
        format: 'pptx',
        documentId: 'pptx-1',
        spec: { title: 'R2.0 synthetic deck', slides: [{ title: 'Summary' }, { title: 'Detail', bullets: ['alpha', 'beta'] }] },
      },
      'pptx.create',
    );
    const pptxBefore = await readBytes(pptxPath);
    const pptxRev0 = pptxCreated.document.revision;
    check('pptx.create', sha256Hex(pptxBefore) === pptxCreated.document.originalDigest, `rev=${pptxRev0} sha256=${sha256Hex(pptxBefore)}`);

    const pptxInspect = await callOk(client, 'pptx_slide_inspect', { documentId: 'pptx-1', input: { slideIndex: 2 } }, 'pptx.read');
    const pptxInspectText = JSON.stringify(pptxInspect.value);
    check('pptx.read', pptxInspectText.includes('alpha') && pptxInspectText.includes('Detail'), `slide2 text contains alpha/Detail`);

    const pptxReplace = await callOk(
      client,
      'pptx_text_replace',
      { documentId: 'pptx-1', expectedRevision: pptxRev0, input: { find: 'alpha', replace: 'gamma' } },
      'pptx.replace',
    );
    const pptxRev1 = pptxReplace.meta.revisionAfter;
    check('pptx.text.replace', pptxRev1 !== pptxRev0 && pptxReplace.meta.changedParts.includes('ppt/slides/slide2.xml'), `rev ${pptxRev0} -> ${pptxRev1} changedParts=${pptxReplace.meta.changedParts.join(',')}`);

    const pptxValidate = await callOk(client, 'office_document_validate', { documentId: 'pptx-1' }, 'pptx.validate');
    check('pptx.validate', pptxValidate.validation.ok === true, `ok=${pptxValidate.validation.ok} parts=${pptxValidate.parts} objects=${pptxValidate.objects}`);

    const pptxSaved = await callOk(client, 'office_document_save', { documentId: 'pptx-1', expectedRevision: pptxRev1 }, 'pptx.save');
    const pptxAfter = await readBytes(pptxPath);
    const pptxDiff = diffParts(pptxBefore, pptxAfter);
    check(
      'pptx.save.preservation',
      pptxSaved.saved.sha256 === sha256Hex(pptxAfter) && pptxDiff.changed.join(',') === 'ppt/slides/slide2.xml' && pptxDiff.nonTargetPreserved,
      `sha256=${pptxSaved.saved.sha256} changed=${pptxDiff.changed.join(',')} nonTargetPreserved=${pptxDiff.nonTargetPreserved}`,
    );

    await callOk(client, 'office_document_close', { documentId: 'pptx-1' }, 'pptx.close');
    const pptxReopened = await callOk(client, 'office_document_open', { workspaceId: 'ws', path: 'e2e/deck.pptx', documentId: 'pptx-2' }, 'pptx.reopen');
    const pptxRender = await callOk(client, 'pptx_render_inspect', { documentId: 'pptx-2', input: { include: ['text'] } }, 'pptx.read-back');
    const pptxRenderText = JSON.stringify(pptxRender.value);
    check(
      'pptx.save.reopen',
      pptxReopened.document.originalDigest === pptxSaved.saved.sha256 && pptxRenderText.includes('gamma') && pptxRenderText.includes('beta'),
      `originalDigest=${pptxReopened.document.originalDigest} contains gamma/beta`,
    );
    artifacts.pptx = {
      path: 'e2e/deck.pptx',
      originalDigest: pptxCreated.document.originalDigest,
      savedSha256: pptxSaved.saved.sha256,
      byteLength: pptxSaved.saved.byteLength,
      revisionBefore: pptxRev0,
      revisionAfter: pptxRev1,
      changedParts: pptxDiff.changed,
      addedParts: pptxDiff.added,
      removedParts: pptxDiff.removed,
      nonTargetPreserved: pptxDiff.nonTargetPreserved,
      partCount: Object.keys(partHashes(pptxAfter)).length,
    };

    /* ---------------- DOCX ---------------- */
    const docxPath = join(workspaceRoot, 'e2e', 'report.docx');
    const docxCreated = await callOk(
      client,
      'office_document_create',
      {
        workspaceId: 'ws',
        path: 'e2e/report.docx',
        format: 'docx',
        documentId: 'docx-1',
        spec: { title: 'R2.0 synthetic report', paragraphs: [{ text: 'Heading', heading: true }, { text: 'Body text' }] },
      },
      'docx.create',
    );
    const docxBefore = await readBytes(docxPath);
    const docxRev0 = docxCreated.document.revision;
    check('docx.create', sha256Hex(docxBefore) === docxCreated.document.originalDigest, `rev=${docxRev0} sha256=${sha256Hex(docxBefore)}`);

    const docxList = await callOk(client, 'docx_paragraph_list', { documentId: 'docx-1', input: {} }, 'docx.read');
    check('docx.read', JSON.stringify(docxList.value).includes('Body text'), `paragraphs listed`);

    const docxSet = await callOk(
      client,
      'docx_text_set',
      { documentId: 'docx-1', expectedRevision: docxRev0, input: { kind: 'paragraph', paragraphIndex: 1, runIndex: 0, text: 'Edited body' } },
      'docx.text.set',
    );
    const docxRev1 = docxSet.meta.revisionAfter;
    check('docx.text.set', docxRev1 !== docxRev0 && docxSet.meta.changedParts.includes('word/document.xml'), `rev ${docxRev0} -> ${docxRev1} changedParts=${docxSet.meta.changedParts.join(',')}`);

    const docxValidate = await callOk(client, 'office_document_validate', { documentId: 'docx-1' }, 'docx.validate');
    check('docx.validate', docxValidate.validation.ok === true, `ok=${docxValidate.validation.ok} parts=${docxValidate.parts} objects=${docxValidate.objects}`);

    const docxSaved = await callOk(client, 'office_document_save', { documentId: 'docx-1', expectedRevision: docxRev1 }, 'docx.save');
    const docxAfter = await readBytes(docxPath);
    const docxDiff = diffParts(docxBefore, docxAfter);
    check(
      'docx.save.preservation',
      docxSaved.saved.sha256 === sha256Hex(docxAfter) && docxDiff.changed.join(',') === 'word/document.xml' && docxDiff.nonTargetPreserved,
      `sha256=${docxSaved.saved.sha256} changed=${docxDiff.changed.join(',')} nonTargetPreserved=${docxDiff.nonTargetPreserved}`,
    );

    await callOk(client, 'office_document_close', { documentId: 'docx-1' }, 'docx.close');
    const docxReopened = await callOk(client, 'office_document_open', { workspaceId: 'ws', path: 'e2e/report.docx', documentId: 'docx-2' }, 'docx.reopen');
    const docxReadBack = await callOk(client, 'docx_paragraph_list', { documentId: 'docx-2', input: {} }, 'docx.read-back');
    check(
      'docx.save.reopen',
      docxReopened.document.originalDigest === docxSaved.saved.sha256
        && JSON.stringify(docxReadBack.value).includes('Edited body')
        && JSON.stringify(docxReadBack.value).includes('Heading'),
      `originalDigest=${docxReopened.document.originalDigest} contains Edited body/Heading`,
    );
    artifacts.docx = {
      path: 'e2e/report.docx',
      originalDigest: docxCreated.document.originalDigest,
      savedSha256: docxSaved.saved.sha256,
      byteLength: docxSaved.saved.byteLength,
      revisionBefore: docxRev0,
      revisionAfter: docxRev1,
      changedParts: docxDiff.changed,
      addedParts: docxDiff.added,
      removedParts: docxDiff.removed,
      nonTargetPreserved: docxDiff.nonTargetPreserved,
      partCount: Object.keys(partHashes(docxAfter)).length,
    };

    /* ---------------- negatives (stdio, approve=allow) ---------------- */
    const pptxCurrent = await callOk(client, 'office_document_validate', { documentId: 'pptx-2' }, 'neg.rev');
    const pptxRevNow = pptxCurrent.revision;
    await expectError(client, 'pptx_slide_delete', { documentId: 'pptx-2', expectedRevision: pptxRevNow, input: { slideIndex: 2 } }, 'PERMISSION_DENIED', 'neg.delete.denied');
    await expectError(
      client,
      'pptx_batch_execute',
      {
        documentId: 'pptx-2',
        expectedRevision: pptxRevNow,
        input: {
          operations: [
            { operationId: 'op1', functionId: 'pptx.text.replace', request: { find: 'gamma', replace: 'delta' } },
            { operationId: 'op2', functionId: 'pptx.slide.delete', request: { slideIndex: 1 } },
          ],
        },
      },
      'PERMISSION_DENIED',
      'neg.batch-delete.denied',
    );
    await expectError(client, 'docx_text_set', { documentId: 'docx-2', input: { kind: 'paragraph', paragraphIndex: 0, runIndex: 0, text: 'x' } }, 'REVISION_REQUIRED', 'neg.revision.required');
    await expectError(
      client,
      'docx_text_set',
      { documentId: 'docx-2', expectedRevision: 'sha256:000000000000:1', input: { kind: 'paragraph', paragraphIndex: 0, runIndex: 0, text: 'x' } },
      'STALE_REVISION',
      'neg.revision.stale',
    );
    await expectError(
      client,
      'xlsx_cell_set',
      { documentId: 'xlsx-2', expectedRevision: 'sha256:000000000000:1', input: { sheet: 'Data', value: { kind: 'number', value: 1 } } },
      'INVALID_ARGUMENTS',
      'neg.invalid-arguments',
    );
    await expectError(client, 'pptx_not_a_function', {}, 'TOOL_NOT_FOUND', 'neg.unknown-tool');
    await expectError(client, 'office_document_open', { workspaceId: 'ws', path: '../escape.docx' }, 'PATH_OUTSIDE_WORKSPACE', 'neg.path-traversal');
    await expectError(client, 'office_document_open', { workspaceId: 'ws', path: '/etc/passwd' }, 'PATH_OUTSIDE_WORKSPACE', 'neg.absolute-path');
    await expectError(client, 'office_document_open', { workspaceId: 'nope', path: 'e2e/q1.xlsx' }, 'WORKSPACE_NOT_FOUND', 'neg.unknown-workspace');
    await expectError(client, 'office_document_open', { workspaceId: 'ws', path: 'e2e/missing.xlsx' }, 'FILE_NOT_FOUND', 'neg.missing-file');
    await expectError(client, 'office_document_validate', { documentId: 'not-opened' }, 'DOCUMENT_NOT_FOUND', 'neg.unopened-document');
    // 실패한 호출들이 문서를 바꾸지 않았는지 확인
    const pptxFinal = await callOk(client, 'office_document_validate', { documentId: 'pptx-2' }, 'neg.final-rev');
    check('neg.document-unchanged', pptxFinal.revision === pptxRevNow, `revision before=${pptxRevNow} after=${pptxFinal.revision}`);

    const list = await callOk(client, 'office_document_list', {}, 'list');
    check('list.documents', list.documents.length === 3 && list.workspaces[0].id === 'ws', `documents=${list.documents.map((d: any) => d.documentId).join(',')}`);

    evidence.artifacts = artifacts;
    evidence.negatives = checks.filter((item) => item.id.startsWith('neg.'));
    evidence.serverStderrLines = stderr.length;
    evidence.approvalLogLines = stderr.filter((line) => line.includes('approval requested')).length;
    return evidence;
  } finally {
    await stop();
    await rm(workspaceRoot, { recursive: true, force: true });
  }
}

/* ------------------------------------------------------------------------- */
/* 2) approval default-deny server                                            */
/* ------------------------------------------------------------------------- */

async function runApprovalDenyScenario(): Promise<Record<string, unknown>> {
  const workspaceRoot = await mkdtemp(join(tmpdir(), 'pk26-r20-e2e-deny-'));
  await writeFile(join(workspaceRoot, 'seed.pptx'), await (async () => {
    const { createPptx } = await import('@pkpilot0026/pptx/create');
    return createPptx({ title: 'seed' });
  })());
  const { client, stop } = await startStdioClient(workspaceRoot, false, 'pk26-r20-e2e-deny');
  try {
    await client.listTools();
    const createBlocked = await callTool(client, 'office_document_create', {
      workspaceId: 'ws',
      path: 'new.docx',
      format: 'docx',
      documentId: 'deny-doc',
      spec: {},
    });
    const createParsed = parseResult(createBlocked.result);
    check('deny.create.requires-approval', createParsed.isError === true && createParsed.payload?.code === 'APPROVAL_REQUIRED', `code=${createParsed.payload?.code}`);

    const opened = await callOk(client, 'office_document_open', { workspaceId: 'ws', path: 'seed.pptx', documentId: 'deny-open' }, 'deny.open');
    check('deny.open.allowed', Boolean(opened.document?.revision), `rev=${opened.document?.revision}`);

    const mutateBlocked = await callTool(client, 'pptx_text_replace', {
      documentId: 'deny-open',
      expectedRevision: opened.document.revision,
      input: { find: 'seed', replace: 'x' },
    });
    const mutateParsed = parseResult(mutateBlocked.result);
    check('deny.mutation.requires-approval', mutateParsed.isError === true && mutateParsed.payload?.code === 'APPROVAL_REQUIRED', `code=${mutateParsed.payload?.code}`);

    const validate = await callOk(client, 'office_document_validate', { documentId: 'deny-open' }, 'deny.validate');
    check('deny.document-unchanged', validate.revision === opened.document.revision, `rev=${validate.revision}`);
    return { createBlocked: createParsed.payload?.code, mutateBlocked: mutateParsed.payload?.code, openAllowed: true };
  } finally {
    await stop();
    await rm(workspaceRoot, { recursive: true, force: true });
  }
}

/* ------------------------------------------------------------------------- */
/* 3) Streamable HTTP — loopback + Bearer, 두 세션                              */
/* ------------------------------------------------------------------------- */

async function runHttpScenario(): Promise<Record<string, unknown>> {
  const workspaceRoot = await mkdtemp(join(tmpdir(), 'pk26-r20-e2e-http-'));
  await mkdir(join(workspaceRoot, 'http'), { recursive: true });
  const token = randomBytes(24).toString('hex'); // 48 chars
  const env: Record<string, string> = {};
  for (const [key, value] of Object.entries(process.env)) if (typeof value === 'string') env[key] = value;
  env.MCPILOT_DIR = mcpilotDir!;
  env.OFFICE_MCP_WORKSPACE = workspaceRoot;
  env.OFFICE_MCP_WORKSPACE_ID = 'ws';
  env.OFFICE_MCP_APPROVE = 'allow';
  env.MCPILOT_AUTH_TOKEN = token;
  env.MCPILOT_PORT = '0';

  const child = spawn(process.execPath, [tsxCli, httpServerScript], { cwd: repoRoot, env, stdio: ['ignore', 'pipe', 'pipe'] });
  const stderr: string[] = [];
  let url: string | null = null;
  const urlPromise = new Promise<string>((resolveUrl, rejectUrl) => {
    const timer = setTimeout(() => rejectUrl(new Error(`HTTP server did not become ready: ${stderr.join('\n')}`)), 20_000);
    child.stderr.on('data', (chunk: Buffer) => {
      const text = chunk.toString('utf8');
      stderr.push(text);
      const match = /ready url=(\S+)/.exec(stderr.join(''));
      if (match && !url) {
        url = match[1]!;
        clearTimeout(timer);
        resolveUrl(url);
      }
    });
    child.once('exit', (code) => {
      if (!url) {
        clearTimeout(timer);
        rejectUrl(new Error(`HTTP server exited early code=${code}: ${stderr.join('\n')}`));
      }
    });
  });

  const clientA = new Client({ name: 'pk26-r20-http-a', version: '1.0.0' });
  const clientB = new Client({ name: 'pk26-r20-http-b', version: '1.0.0' });
  try {
    const mcpUrl = await urlPromise;
    const authHeaders = { Authorization: `Bearer ${token}` };

    // 무인증 요청은 401 — 공개 무인증 서버가 아니다.
    const unauth = await fetch(mcpUrl, {
      method: 'POST',
      headers: { 'content-type': 'application/json', accept: 'application/json, text/event-stream' },
      body: JSON.stringify({
        jsonrpc: '2.0',
        id: 1,
        method: 'initialize',
        params: { protocolVersion: '2025-11-25', capabilities: {}, clientInfo: { name: 'unauth', version: '1.0.0' } },
      }),
    });
    check('http.unauth.401', unauth.status === 401, `status=${unauth.status} (loopback Bearer required)`);

    await clientA.connect(new StreamableHTTPClientTransport(new URL(mcpUrl), { requestInit: { headers: authHeaders } }));
    await clientB.connect(new StreamableHTTPClientTransport(new URL(mcpUrl), { requestInit: { headers: authHeaders } }));
    const listA = await clientA.listTools();
    check('http.tools.list', listA.tools.length === 124, `tools=${listA.tools.length} url=${mcpUrl.replace(/127\.0\.0\.1:\d+/, '127.0.0.1:<port>')}`);

    const created = await callOk(
      clientA,
      'office_document_create',
      { workspaceId: 'ws', path: 'http/report.docx', format: 'docx', documentId: 'http-doc', spec: { title: 'HTTP session A', paragraphs: [{ text: 'session A body' }] } },
      'http.create',
    );
    const validateA = await callOk(clientA, 'office_document_validate', { documentId: 'http-doc' }, 'http.sessionA.validate');
    check('http.sessionA.call', validateA.revision === created.document.revision, `rev=${validateA.revision}`);

    // 다른 HTTP 세션(별도 MCP session)에서 같은 documentId 접근 → SESSION_MISMATCH
    await expectError(clientB, 'office_document_validate', { documentId: 'http-doc' }, 'SESSION_MISMATCH', 'http.sessionB.cross-session.denied');
    await expectError(
      clientB,
      'docx_text_set',
      { documentId: 'http-doc', expectedRevision: created.document.revision, input: { kind: 'paragraph', paragraphIndex: 0, runIndex: 0, text: 'hijack' } },
      'SESSION_MISMATCH',
      'http.sessionB.cross-session.mutation-denied',
    );

    // REV01 P1-2: 서로 다른 두 HTTP 세션이 같은 신규 경로를 동시에 create → 정확히 1개만 성공, 패자는 FILE_EXISTS.
    const raceCreateOutcomes = await Promise.all(
      [clientA, clientB].map((client, index) =>
        callTool(client, 'office_document_create', {
          workspaceId: 'ws',
          path: 'http/concurrency-create.xlsx',
          format: 'xlsx',
          documentId: `http-race-create-${index}`,
          spec: { meta: { title: `race-${index}` }, sheets: [{ name: 'S', rows: [['racer', index], ['len', index === 0 ? 1 : 2]] }] },
        }),
      ),
    );
    const raceCreateParsed = raceCreateOutcomes.map((outcome) => (outcome.threw ? null : parseResult(outcome.result)));
    const raceCreateWinners = raceCreateParsed.filter((parsed) => parsed && !parsed.isError);
    const raceCreateLosers = raceCreateParsed.filter((parsed) => parsed && parsed.isError);
    const raceCreateDisk = sha256Hex(await readBytes(join(workspaceRoot, 'http/concurrency-create.xlsx')));
    const raceCreateWinnerDigest = raceCreateWinners[0]?.structured?.document?.originalDigest;
    check(
      'http.concurrency.create.single-winner',
      raceCreateWinners.length === 1 &&
        raceCreateLosers.length === 1 &&
        raceCreateLosers[0]?.payload?.code === 'FILE_EXISTS' &&
        raceCreateLosers[0]?.payload?.recoverable === true &&
        raceCreateLosers[0]?.payload?.documentUnchanged === true,
      `winners=${raceCreateWinners.length} loserCode=${raceCreateLosers[0]?.payload?.code}`,
    );
    check(
      'http.concurrency.create.disk-preserved',
      typeof raceCreateWinnerDigest === 'string' && raceCreateDisk === raceCreateWinnerDigest,
      `disk=${raceCreateDisk.slice(0, 12)} winner=${String(raceCreateWinnerDigest).slice(0, 12)}`,
    );

    // REV01 P1-3: 같은 파일을 두 세션이 각각 열어 편집한 뒤 동시에 save → 성공 1 · 후행 EXTERNAL_MODIFICATION · 먼저 저장된 수정본 보존.
    await callOk(
      clientA,
      'office_document_create',
      {
        workspaceId: 'ws',
        path: 'http/concurrency-save.docx',
        format: 'docx',
        documentId: 'http-save-seed',
        spec: { title: 'Save race', paragraphs: [{ text: 'Heading', heading: true }, { text: 'Body text' }] },
      },
      'http.concurrency.save.seed',
    );
    const openA = await callOk(
      clientA,
      'office_document_open',
      { workspaceId: 'ws', path: 'http/concurrency-save.docx', documentId: 'http-save-a' },
      'http.concurrency.save.open-a',
    );
    const openB = await callOk(
      clientB,
      'office_document_open',
      { workspaceId: 'ws', path: 'http/concurrency-save.docx', documentId: 'http-save-b' },
      'http.concurrency.save.open-b',
    );
    const editA = await callOk(
      clientA,
      'docx_text_set',
      { documentId: 'http-save-a', expectedRevision: openA.document.revision, input: { kind: 'paragraph', paragraphIndex: 1, runIndex: 0, text: 'from-session-a' } },
      'http.concurrency.save.edit-a',
    );
    const editB = await callOk(
      clientB,
      'docx_text_set',
      { documentId: 'http-save-b', expectedRevision: openB.document.revision, input: { kind: 'paragraph', paragraphIndex: 1, runIndex: 0, text: 'from-session-b' } },
      'http.concurrency.save.edit-b',
    );
    const saveOutcomes = await Promise.all([
      callTool(clientA, 'office_document_save', { documentId: 'http-save-a', expectedRevision: editA.meta.revisionAfter }),
      callTool(clientB, 'office_document_save', { documentId: 'http-save-b', expectedRevision: editB.meta.revisionAfter }),
    ]);
    const saveParsed = saveOutcomes.map((outcome) => (outcome.threw ? null : parseResult(outcome.result)));
    const saveWinners = saveParsed.filter((parsed) => parsed && !parsed.isError);
    const saveLosers = saveParsed.filter((parsed) => parsed && parsed.isError);
    const saveDisk = sha256Hex(await readBytes(join(workspaceRoot, 'http/concurrency-save.docx')));
    const saveWinnerSha = saveWinners[0]?.structured?.saved?.sha256;
    const saveLoserDetails = saveLosers[0]?.payload?.details ?? {};
    check(
      'http.concurrency.save.single-winner',
      saveWinners.length === 1 &&
        saveLosers.length === 1 &&
        saveLosers[0]?.payload?.code === 'EXTERNAL_MODIFICATION' &&
        saveLoserDetails.actualDigest === saveWinnerSha,
      `winners=${saveWinners.length} loserCode=${saveLosers[0]?.payload?.code} expected=${String(saveLoserDetails.expectedDigest).slice(0, 12)} actual=${String(saveLoserDetails.actualDigest).slice(0, 12)}`,
    );
    check(
      'http.concurrency.save.disk-preserved',
      typeof saveWinnerSha === 'string' && saveDisk === saveWinnerSha,
      `disk=${saveDisk.slice(0, 12)} winner=${String(saveWinnerSha).slice(0, 12)}`,
    );
    // 재개방으로 디스크에 성공한 수정값이 실제로 보이는지 확인한다(패자 값은 없음).
    const reopenRace = await callOk(
      clientA,
      'office_document_open',
      { workspaceId: 'ws', path: 'http/concurrency-save.docx', documentId: 'http-save-reopen' },
      'http.concurrency.save.reopen',
    );
    const reopenParagraphs = await callOk(
      clientA,
      'docx_paragraph_list',
      { documentId: 'http-save-reopen', input: {} },
      'http.concurrency.save.reopen-read',
    );
    const reopenText = JSON.stringify(reopenParagraphs.value ?? reopenParagraphs);
    const reopenHasWinner = reopenText.includes('from-session-a') !== reopenText.includes('from-session-b');
    check(
      'http.concurrency.save.reopen-winner-preserved',
      reopenRace.document.originalDigest === saveWinnerSha && reopenHasWinner,
      `digestMatch=${reopenRace.document.originalDigest === saveWinnerSha} oneWinnerText=${reopenHasWinner}`,
    );

    return { transport: 'streamable-http (loopback + Bearer)', tools: listA.tools.length, unauthStatus: unauth.status, crossSessionDenied: true };
  } finally {
    await clientA.close().catch(() => undefined);
    await clientB.close().catch(() => undefined);
    child.kill('SIGTERM');
    await new Promise((resolveExit) => {
      if (child.exitCode !== null) return resolveExit(undefined);
      child.once('exit', resolveExit);
      setTimeout(resolveExit, 3_000);
    });
    await rm(workspaceRoot, { recursive: true, force: true });
  }
}

/* ------------------------------------------------------------------------- */
/* 4) in-process runtime: cancel · module detach/attach                       */
/* ------------------------------------------------------------------------- */

async function runInProcessScenario(): Promise<Record<string, unknown>> {
  const core = (await import(pathToFileURL(join(mcpilotDir!, 'packages/core/dist/index.js')).href)) as any;
  const workspaceRoot = await mkdtemp(join(tmpdir(), 'pk26-r20-e2e-inproc-'));
  await mkdir(join(workspaceRoot, 'proc'), { recursive: true });
  const office = createOfficeMcpModule({
    workspaces: [{ id: 'ws', root: workspaceRoot }],
    approval: async () => true,
  });
  const config = core.parseRuntimeConfig({ argv: ['--no-http'], env: {}, overrides: { logLevel: 'silent' } });
  const runtime = await core.McpilotRuntime.create({ config, modules: [office] });
  try {
    const sessionState = new Map<string, unknown>();
    const base = {
      requestId: 'inproc-1',
      jsonRpcId: 1,
      transport: 'stdio' as const,
      session: sessionState,
      isolateSession: true,
      protocolVersion: '2025-11-25',
    };
    const created = await runtime.harness.execute({
      ...base,
      toolName: 'office_document_create',
      args: { workspaceId: 'ws', path: 'proc/cancel.xlsx', format: 'xlsx', documentId: 'cancel-doc', spec: { sheets: [{ name: 'S', rows: [['a']] }] } },
    });
    const rev0 = created.result?.structuredContent?.document?.revision as string;
    check('inproc.create', created.ok === true && typeof rev0 === 'string', `rev=${rev0}`);

    // 사전 취소 신호 → status cancelled, TOOL_CANCELLED, 문서 무변경
    const cancelled = await runtime.harness.execute({
      ...base,
      requestId: 'inproc-2',
      jsonRpcId: 2,
      toolName: 'xlsx_cell_set',
      args: { documentId: 'cancel-doc', expectedRevision: rev0, input: { sheet: 'S', address: 'A1', value: { kind: 'string', value: 'changed' } } },
      externalSignal: AbortSignal.abort(),
    });
    check('inproc.cancel.status', cancelled.status === 'cancelled' && cancelled.errorCode === 'TOOL_CANCELLED', `status=${cancelled.status} errorCode=${cancelled.errorCode}`);

    const validated = await runtime.harness.execute({
      ...base,
      requestId: 'inproc-3',
      jsonRpcId: 3,
      toolName: 'office_document_validate',
      args: { documentId: 'cancel-doc' },
    });
    const revAfterCancel = validated.result?.structuredContent?.revision as string;
    check('inproc.cancel.document-unchanged', revAfterCancel === rev0, `rev before=${rev0} after=${revAfterCancel}`);

    // 모듈 분리/재부착 — MCP 선택 모듈
    const before = runtime.registry.size;
    await runtime.unregisterModule('office');
    const afterDetach = runtime.registry.size;
    await runtime.registerModule(office);
    const afterAttach = runtime.registry.size;
    check('inproc.module.detach-attach', before === 124 && afterDetach === 0 && afterAttach === 124, `tools ${before} -> ${afterDetach} -> ${afterAttach}`);
    return { cancelStatus: cancelled.status, cancelErrorCode: cancelled.errorCode, detachAttach: [before, afterDetach, afterAttach] };
  } finally {
    await runtime.stop();
    await rm(workspaceRoot, { recursive: true, force: true });
  }
}

/* ------------------------------------------------------------------------- */
/* main                                                                       */
/* ------------------------------------------------------------------------- */

async function main(): Promise<void> {
  const outArgIndex = process.argv.indexOf('--out');
  const outPath = outArgIndex > 0 && process.argv[outArgIndex + 1]
    ? resolve(process.argv[outArgIndex + 1]!)
    : join(repoRoot, 'docs/engineering-a/wo-r20-a/evidence/mcp-e2e-evidence.json');

  const startedAt = new Date().toISOString();
  const list = officeToolListJson();

  const evidence: Record<string, unknown> = {
    generatedAt: startedAt,
    module: { id: 'office', version: '2.0.0', toolManifestVersion: '1.0.0', toolCount: list.count, engineCount: list.engineCount, lifecycleCount: list.lifecycleCount, toolListDigest: list.digest },
    client: { sdk: '@modelcontextprotocol/sdk', version: sdkPkg.version },
    mcpilot: {
      dirKind: 'env:MCPILOT_DIR',
      reference: 'MCPilot0001 v0.1.0-alpha FROZEN (read-only)',
      version: (JSON.parse(await readFile(join(mcpilotDir!, 'package.json'), 'utf8')) as any).version,
    },
  };

  log(`module=${list.count} tools (engine ${list.engineCount} + lifecycle ${list.lifecycleCount}) digest=${list.digest}`);
  log(`client=@modelcontextprotocol/sdk@${sdkPkg.version} mcpilot=${(evidence.mcpilot as any).version} (frozen)`);

  try {
    evidence.stdio = await runStdioScenario();
    evidence.approvalDeny = await runApprovalDenyScenario();
    evidence.http = await runHttpScenario();
    evidence.inProcess = await runInProcessScenario();
  } finally {
    const failed = checks.filter((item) => !item.pass);
    evidence.checks = checks;
    evidence.summary = { total: checks.length, passed: checks.length - failed.length, failed: failed.length };
    evidence.log = logLines;
    await mkdir(resolve(outPath, '..'), { recursive: true });
    await writeFile(outPath, `${JSON.stringify(evidence, null, 2)}\n`);
    log(`SUMMARY total=${checks.length} passed=${checks.length - failed.length} failed=${failed.length}`);
    log(`evidence=${outPath}`);
    if (failed.length > 0) process.exitCode = 1;
  }
}

await main();
