import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { DocxDocument } from '@pkpilot0026/docx';
import { unzipMap, zipParts } from '@pkpilot0026/opc';
import { writeXlsxBrowser } from '@pkpilot0026/xlsx';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';
import { beforeEach, describe, expect, it } from 'vitest';

import type { DocumentHostRef, HostDocument } from '../../apps/workbench/src/lib/document-host';
import { openOfficeDocument, type OfficeDocument } from '../../apps/workbench/src/lib/office';
import { runOfficeOpsWithDocument } from '../../apps/workbench/src/lib/office-edit';
import { PAGE_BYTES, pageEnd } from '../../apps/workbench/src/agent/read';
import { openReference } from '../../apps/workbench/src/agent/references';
import { TOOLS, callTool } from '../../apps/workbench/src/agent/tools';

const TABLE = new Uint8Array(readFileSync(fileURLToPath(new URL('../../fixtures/docx/golden/03-table.docx', import.meta.url))));

let office: OfficeDocument;
let host: DocumentHostRef;
let refs: Map<string, HostDocument>;
const call = async (name: string, args: Record<string, unknown> = {}) => {
  const result = await callTool(name, args, host, { documents: refs });
  return { error: result.isError === true, text: result.content[0]!.text };
};
const read = async (args: Record<string, unknown> = {}) => (await call('office_document_read', { documentId: 'screen', ...args })).text;
const apply = (changes: unknown[], expectedRevision = office.revision()) =>
  call('office_document_applyChanges', { documentId: 'screen', expectedRevision, changes });

beforeEach(async () => {
  const doc = DocxDocument.open(TABLE);
  doc.insertParagraph({ index: 0, text: '{{제목}}' });
  office = await openOfficeDocument(doc.save(), '양식.docx', 'docx');
  const shown: HostDocument = {
    kind: 'docx', fileName: '양식.docx', office, revision: () => office.revision(), execute: (id, request) => office.execute(id, request),
  };
  host = {
    current: {
      active: async () => shown,
      apply: async (ops, expected) =>
        office.revision() === expected
          ? runOfficeOpsWithDocument(office, ops)
          : { ok: false, results: [], error: { code: 'STALE_REVISION', message: 'x' } },
    },
  };
  refs = new Map();
});

async function attachBook(): Promise<void> {
  const book = XlsxDocument.open(writeXlsxBrowser({ sheets: [{ name: '매출', rows: [] }], meta: {} } as never));
  const values = [['지점', '실적'], ['서울', 1350], ['부산', 720]].map((row) => row.map((value) => ({ kind: typeof value, value })));
  const set = await book.execute({ functionId: 'xlsx.range.set', request: { sheet: '매출', range: 'A1:B3', values } });
  if (!set.ok) throw new Error(JSON.stringify(set.error));
  refs.set('ref1', await openReference('실적.xlsx', book.save()));
}

describe('에이전트 도구', () => {
  it('도구는 네 개이고, 변경 도구만 읽기 전용이 아니다', () => {
    expect(TOOLS.map((tool) => [tool.name, tool.annotations.readOnlyHint])).toEqual([
      ['office_document_list', true], ['office_document_read', true], ['office_function_describe', true],
      ['office_document_applyChanges', false],
    ]);
    const size = JSON.stringify(TOOLS).length;
    expect(size).toBeLessThan(16_000);
    expect(JSON.stringify(TOOLS)).not.toMatch(/\.(delete|deleteRow|deleteColumn|remove|clear)\b/);
  });

  it('화면 문서와 참고 파일을 구분해 읽는다', async () => {
    await attachBook();
    const list = JSON.parse((await call('office_document_list')).text) as { documents: { documentId: string; editable: boolean }[] };
    expect(list.documents.map((doc) => [doc.documentId, doc.editable])).toEqual([['screen', true], ['ref1', false]]);
    expect((await call('office_document_read', { documentId: 'ref1' })).text).toContain('A2=서울 | B2=1350');
    const found = (await call('office_document_read', { documentId: 'ref1', find: '부산' })).text;
    expect(found).toContain('A3=부산');
    expect(found).not.toContain('서울');
    const form = await read();
    expect(form).toContain('{{제목}}');
    expect(form).toContain('[채울 칸] {{제목}}×1');
    expect(form).toMatch(/\[표 0\] \d+행 × \d+열/);
    expect(form).toContain('r0c0=');
  });

  it('변경 목록을 한 번에 넣고, 실행 취소 한 번으로 되돌린다', async () => {
    const before = office.contentDigest();
    const result = await apply([
      { functionId: 'docx.template.fill', request: { values: { 제목: '11월 실적' }, missing: 'fail' } },
      { functionId: 'docx.table.insertRow', request: { table: 0, templateRow: 1 } },
      { functionId: 'docx.table.setCellText', request: { table: 0, row: 5, col: 0, text: '새 행' } },
    ]);
    expect(result).toMatchObject({ error: false });
    expect(await read()).toContain('11월 실적');
    expect(await read()).toContain('r5c0=새 행');
    await office.execute('docx.history.undo', {});
    expect(office.contentDigest()).toBe(before);
  });

  describe('표의 여러 행 채우기', () => {
    const fill = (request: unknown) => ({ functionId: 'docx.table.fillRows', request });
    const tableLines = async () => (await read()).split('\n').filter((line) => /^r\d+c0=/.test(line));
    /** 머리글, 빈 행 하나, 합계로 된 표. */
    beforeEach(async () => {
      const cell = (text: string) => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
      const rows = [['지점', '실적'], ['', ''], ['합계', '']].map((r) => `<w:tr>${r.map(cell).join('')}</w:tr>`).join('');
      const parts = unzipMap(TABLE);
      const body = new TextDecoder().decode(parts.get('word/document.xml')!);
      const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
      parts.set('word/document.xml', new TextEncoder().encode(body.replace(/<w:tbl>[\s\S]*<\/w:tbl>/, table)));
      office = await openOfficeDocument(zipParts([...parts].map(([name, data]) => ({ name, data }))), '표.docx', 'docx');
      const doc: HostDocument = { kind: 'docx', fileName: '표.docx', office, revision: () => office.revision(), execute: (id, r) => office.execute(id, r) };
      host.current = { ...host.current!, active: async () => doc };
    });

    it('빈 행부터 쓰고 모자란 행만 넣어 합계는 바로 아래에 남는다', async () => {
      const before = office.contentDigest();
      const result = await apply([
        fill({ table: 0, row: 1, rows: [['가', 1], ['나', '2'], ['다', '3']] }),
        { functionId: 'docx.table.setCellText', request: { table: 0, row: 4, col: 1, text: '6' } },
      ]);
      expect(result, result.text).toMatchObject({ error: false });
      expect(await tableLines()).toEqual(['r0c0=지점 | r0c1=실적', 'r1c0=가 | r1c1=1', 'r2c0=나 | r2c1=2', 'r3c0=다 | r3c1=3', 'r4c0=합계 | r4c1=6']);
      await office.execute('docx.history.undo', {});
      expect(office.contentDigest()).toBe(before);
    });

    it('글자가 있는 행은 덮지 않고 민다', async () => {
      expect((await apply([fill({ table: 0, row: 2, rows: [['가', '1']] })])).error).toBe(false);
      expect(await tableLines()).toEqual(['r0c0=지점 | r0c1=실적', 'r1c0=(빈칸) | r1c1=(빈칸)', 'r2c0=가 | r2c1=1', 'r3c0=합계 | r3c1=(빈칸)']);
    });

    it('틀린 입력은 문서를 그대로 두고 이유를 알린다', async () => {
      const before = office.contentDigest();
      const bad = [{ table: 9, row: 0, rows: [['x']] }, { table: 0, row: 9, rows: [['x']] }, { table: 0, row: 1, rows: [['1', '2', '3']] }, { table: 0, row: 0, rows: [['x']] },
        { table: 0, row: 1, rows: 'x' }, { table: 0, row: 1, rows: [['x']], count: 2 }, { table: 0, row: 1, rows: [['']] }];
      for (const request of bad) expect(JSON.parse((await apply([fill(request)])).text).code).toBe('INVALID_REQUEST');
      const good = fill({ table: 0, row: 1, rows: [['가']] });
      expect((await apply([{ functionId: 'docx.table.insertRow', request: { table: 0 } }, good])).error).toBe(true);
      const late = JSON.parse((await apply([good, { functionId: 'docx.table.setCellText', request: { table: 0, row: 9, col: 0, text: 'x' } }])).text);
      expect(late).toMatchObject({ change: 1, documentUnchanged: true });
      expect(late.hint).toContain('fillRows');
      expect(office.contentDigest()).toBe(before);
    });
  });

  it('글자로 온 목록은 온전할 때만 푼다', async () => {
    const list = JSON.stringify([{ functionId: 'docx.template.fill', request: { values: { 제목: 'x' } } }]);
    const send = (changes: string) => call('office_document_applyChanges', { documentId: 'screen', expectedRevision: office.revision(), changes });
    const before = office.contentDigest();
    for (const broken of [list.slice(0, -1), 'x', '{}', '']) expect(JSON.parse((await send(broken)).text).code).toBe('INVALID_REQUEST');
    expect(office.contentDigest()).toBe(before);
    expect((await send(list)).error).toBe(false);
  });

  it('중간에 실패하면 문서를 그대로 두고 몇 번째 변경인지 알린다', async () => {
    const before = office.contentDigest();
    const result = await apply([
      { functionId: 'docx.template.fill', request: { values: { 제목: 'x' } } },
      { functionId: 'docx.table.setCellText', request: { table: 0, row: 999, col: 0, text: 'x' } },
    ]);
    expect(result.error).toBe(true);
    expect(JSON.parse(result.text)).toMatchObject({ documentUnchanged: true, change: 1 });
    expect(office.contentDigest()).toBe(before);
  });

  it('삭제·묶음·되돌리기·다른 형식·참고 파일·낡은 리비전을 거부한다', async () => {
    const before = office.revision();
    for (const functionId of ['docx.table.deleteRow', 'docx.batch.execute', 'docx.transaction.apply', 'docx.history.undo', 'nope']) {
      expect(JSON.parse((await apply([{ functionId, request: {} }])).text).code).toBe('PERMISSION_DENIED');
    }
    expect(JSON.parse((await apply([{ functionId: 'xlsx.cell.set', request: {} }])).text).code).toBe('INVALID_REQUEST');
    expect(JSON.parse((await call('office_document_applyChanges', { documentId: 'ref1', changes: [{}] })).text).code).toBe('READ_ONLY');
    const fill = [{ functionId: 'docx.template.fill', request: { values: { 제목: 'x' } } }];
    expect(JSON.parse((await apply(fill, 'old')).text).code).toBe('STALE_REVISION');
    expect(office.revision()).toBe(before);
  });

  it('가로로 병합된 칸이 있어도 읽은 열 번호로 쓰면 그 칸이 바뀐다', async () => {
    const xml = (span: string, text: string) => `<w:tc><w:tcPr>${span}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
    const parts = unzipMap(TABLE);
    const body = new TextDecoder().decode(parts.get('word/document.xml')!);
    const row = `<w:tr>${xml('<w:gridSpan w:val="2"/>', '병합')}${xml('', '셋째')}${xml('', '넷째')}</w:tr>`;
    parts.set('word/document.xml', new TextEncoder().encode(body.replace('</w:tbl>', `${row}</w:tbl>`)));
    office = await openOfficeDocument(zipParts([...parts].map(([name, data]) => ({ name, data }))), '병합.docx', 'docx');
    host.current = { ...host.current!, active: async () => ({ kind: 'docx', fileName: '병합.docx', office, revision: () => office.revision(), execute: (id, r) => office.execute(id, r) }) };
    const at = /(r5c(\d))=넷째/.exec(await read());
    expect(at, await read()).not.toBeNull();
    const result = await apply([{ functionId: 'docx.table.setCellText', request: { table: 0, row: 5, col: Number(at![2]), text: '바뀜' } }]);
    expect(result, result.text).toMatchObject({ error: false });
    const after = await read();
    expect(after).toContain(`${at![1]}=바뀜`);
    expect(after).toContain('=셋째');
    expect(after).toContain('=병합');
  });

  it('함수의 입력 형식을 알려 준다', async () => {
    const [entry] = JSON.parse((await call('office_function_describe', { functionIds: ['docx.template.fill'] })).text) as [{ request: object }];
    expect(JSON.stringify(entry.request)).toContain('values');
    expect((await call('office_function_describe', { functionIds: ['docx.paragraph.delete'] })).error).toBe(true);
  });

  it('긴 문서는 빠짐없이 페이지로 나눈다', async () => {
    const doc = DocxDocument.open(TABLE);
    for (let i = 0; i < 30; i += 1) doc.insertParagraph({ index: i, text: `문단${i} ${'가'.repeat(700)}` });
    office = await openOfficeDocument(doc.save(), '긴.docx', 'docx');
    host.current = { ...host.current!, active: async () => ({ kind: 'docx', fileName: '긴.docx', office, revision: () => office.revision(), execute: (id, r) => office.execute(id, r) }) };
    let cursor: string | undefined;
    let all = '';
    for (let page = 0; page < 20; page += 1) {
      const body = await read(cursor === undefined ? {} : { cursor });
      expect(new TextEncoder().encode(body).length).toBeLessThan(PAGE_BYTES + 400);
      all += body;
      cursor = /next_cursor: (\S+)/.exec(body)?.[1];
      if (cursor === undefined) break;
    }
    for (let i = 0; i < 30; i += 1) expect(all).toContain(`문단${i} `);
    expect((await call('office_document_read', { documentId: 'screen', cursor: '5@old' })).error).toBe(true);
    expect(pageEnd('😀😀', 0, 5)).toBe(2);
  });

  it('열린 문서가 없으면 그렇게 알린다', async () => {
    host.current = null;
    expect((await call('office_document_list')).text).toContain('열린 문서가 없습니다');
    expect((await call('office_document_read', { documentId: 'screen' })).error).toBe(true);
  });

  it('summary 모드로 XLSX 열 집계와 합계행, DOCX 구조를 요약한다', async () => {
    const book = XlsxDocument.open(writeXlsxBrowser({ sheets: [{ name: '매출', rows: [] }], meta: {} } as never));
    const values = [
      [{ kind: 'string', value: '지점' }, { kind: 'string', value: '실적' }],
      [{ kind: 'string', value: '서울' }, { kind: 'number', value: 1350 }],
      [{ kind: 'string', value: '부산' }, { kind: 'number', value: 720 }],
      [{ kind: 'string', value: '합계' }, { kind: 'formula', formula: 'SUM(B2:B3)', result: { kind: 'number', value: 2070 } }],
    ];
    const set = await book.execute({ functionId: 'xlsx.range.set', request: { sheet: '매출', range: 'A1:B4', values } });
    if (!set.ok) throw new Error(JSON.stringify(set.error));
    refs.set('ref1', await openReference('실적.xlsx', book.save()));

    const xlsxSummary = (await call('office_document_read', { documentId: 'ref1', mode: 'summary' })).text;
    expect(xlsxSummary).toContain('4행 × 2열');
    expect(xlsxSummary).toContain('합계=2070');
    expect(xlsxSummary).toContain('평균=1035');
    expect(xlsxSummary).toContain('감지된 합계/집계 행');
    expect(xlsxSummary).toContain('4행: A4=합계');

    const docxSummary = await read({ mode: 'summary' });
    expect(docxSummary).toContain('[DOCX 요약]');
    expect(docxSummary).toContain('[표 0]');
    expect(docxSummary).toContain('[채울 칸] {{제목}}×1');
  });

  it('빈 값 변경 시 warnings 메타데이터를 돌려준다', async () => {
    const result = await apply([
      { functionId: 'docx.template.fill', request: { values: { 제목: '   ' }, missing: 'fail' } },
    ]);
    expect(result.error).toBe(false);
    const parsed = JSON.parse(result.text) as { warnings?: { change: number; field: string }[] };
    expect(parsed.warnings).toEqual([{ change: 0, functionId: 'docx.template.fill', field: 'values.제목' }]);
  });
});
