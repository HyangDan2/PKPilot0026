import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { DocxDocument } from '@pkpilot0026/docx';
import { unzipMap, zipParts } from '@pkpilot0026/opc';
import { PptxDocument } from '@pkpilot0026/pptx';
import { writeXlsxBrowser } from '@pkpilot0026/xlsx';
import type { Workbook } from '@pkpilot0026/xlsx';
import { XlsxDocument } from '@pkpilot0026/xlsx/session';
import { describe, expect, it } from 'vitest';

import type { DocumentHostRef, HostDocument } from '../../apps/workbench/src/lib/document-host';
import { openOfficeDocument, type OfficeDocument } from '../../apps/workbench/src/lib/office';
import { runOfficeOpsWithDocument } from '../../apps/workbench/src/lib/office-edit';
import { openReference } from '../../apps/workbench/src/agent/references';
import { TOOLS, callTool } from '../../apps/workbench/src/agent/tools';

const fixture = (rel: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../fixtures/${rel}`, import.meta.url))));

const XLSX_IMAGES = fixture('xlsx/golden/09-images.xlsx');
const PPTX_IMAGES = fixture('pptx/golden/08-images.pptx');
const PPTX_TABLE = fixture('pptx/golden/03-table.pptx');
const DOCX_IMAGE = fixture('docx/golden/04-image.docx');
const DOCX_TABLE = fixture('docx/golden/03-table.docx');

function makeOfficeHost(office: OfficeDocument): DocumentHostRef {
  const doc: HostDocument = {
    kind: office.kind,
    fileName: office.fileName,
    office,
    revision: () => office.revision(),
    execute: (id, request) => office.execute(id, request),
    ...(office.readMediaPart === undefined ? {} : { readMediaPart: (p) => office.readMediaPart!(p) }),
  };
  return {
    current: {
      active: async () => doc,
      apply: async (ops, expected) =>
        office.revision() === expected
          ? runOfficeOpsWithDocument(office, ops)
          : { ok: false, results: [], error: { code: 'STALE_REVISION', message: 'stale' } },
    },
  };
}

function makeXlsxHost(xlsx: XlsxDocument, fileName = 'target.xlsx'): DocumentHostRef {
  const doc: HostDocument = {
    kind: 'xlsx',
    fileName,
    revision: () => xlsx.revision.revision,
    execute: (functionId, request) => xlsx.execute({ functionId, request }),
    readMediaPart: (p) => xlsx.readMediaPart(p),
  };
  return {
    current: {
      active: async () => doc,
      apply: async (ops, expected) =>
        xlsx.revision.revision === expected
          ? runOfficeOpsWithDocument(
              {
                kind: 'xlsx',
                revision: () => xlsx.revision.revision,
                execute: (functionId, request, history) =>
                  xlsx.execute({ functionId, request, ...(history === undefined ? {} : { history }) }),
              },
              ops,
            )
          : { ok: false, results: [], error: { code: 'STALE_REVISION', message: 'stale' } },
    },
  };
}

function emptyXlsxBytes(): Uint8Array {
  return writeXlsxBrowser({
    meta: {},
    sheets: [
      {
        name: 'Summary',
        rows: [
          [{ value: 'Region' }, { value: 'Sales' }],
          [{ value: 'Seoul' }, { value: 1200 }],
        ],
      },
    ],
  } as Workbook);
}

describe('Page MCP 4-tool budget', () => {
  it('JSON.stringify(TOOLS).length remains strictly under 16000 bytes', () => {
    expect(TOOLS.length).toBe(4);
    const size = JSON.stringify(TOOLS).length;
    expect(size).toBeLessThan(16_000);
  });
});

describe('3종 포맷 양방향 6방향 이미지 복사 (DOCX ⇄ XLSX ⇄ PPTX)', () => {
  it('1) XLSX → PPTX (빈 템플릿 삽입 + 기존 그림 교체 + 재개방 검증)', async () => {
    const refXlsx = await openReference('src.xlsx', XLSX_IMAGES);
    const srcMedia = await refXlsx.readMediaPart!('xl/media/image1.png');
    expect(srcMedia.ok).toBe(true);
    if (!srcMedia.ok) return;

    // 1a. 기존 그림 없는 PPTX(03-table.pptx)에 삽입
    const emptyPptx = await openOfficeDocument(PPTX_TABLE, 'no-img.pptx', 'pptx');
    const hostEmpty = makeOfficeHost(emptyPptx);
    const refs = new Map<string, HostDocument>([['ref1', refXlsx]]);
    const resInsert = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: emptyPptx.revision(),
        changes: [
          {
            functionId: 'office.media.copy',
            request: { sourceDocumentId: 'ref1', sourcePartName: 'xl/media/image1.png', slideIndex: 1 },
          },
        ],
      },
      hostEmpty,
      { documents: refs },
    );
    expect(resInsert.isError, resInsert.content[0]!.text).not.toBe(true);

    const reopenedPptx = PptxDocument.open(await emptyPptx.export());
    const mediaParts = reopenedPptx.inspect().parts.filter((p) => p.partName.startsWith('ppt/media/'));
    expect(mediaParts.length).toBeGreaterThan(0);
    const readBack = await reopenedPptx.readMediaPart(mediaParts[0]!.partName);
    expect(readBack.ok).toBe(true);
    if (readBack.ok) expect(readBack.value.dataBase64).toBe(srcMedia.value.dataBase64);

    // 1b. 기존 그림 있는 PPTX(08-images.pptx) 교체
    const existingPptx = await openOfficeDocument(PPTX_IMAGES, 'has-img.pptx', 'pptx');
    const hostExisting = makeOfficeHost(existingPptx);
    const resReplace = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: existingPptx.revision(),
        changes: [
          {
            functionId: 'office.media.copy',
            request: {
              sourceDocumentId: 'ref1',
              sourcePartName: 'xl/media/image1.png',
              targetPartName: 'ppt/media/image1.png',
            },
          },
        ],
      },
      hostExisting,
      { documents: refs },
    );
    expect(resReplace.isError, resReplace.content[0]!.text).not.toBe(true);
    const reopenedReplace = PptxDocument.open(await existingPptx.export());
    const readReplaced = await reopenedReplace.readMediaPart('ppt/media/image1.png');
    expect(readReplaced.ok).toBe(true);
    if (readReplaced.ok) expect(readReplaced.value.dataBase64).toBe(srcMedia.value.dataBase64);
  });

  it('2) DOCX → PPTX (빈 템플릿 삽입 + 재개방 검증)', async () => {
    const refDocx = await openReference('src.docx', DOCX_IMAGE);
    const srcMedia = await refDocx.readMediaPart!('word/media/image1.png');
    expect(srcMedia.ok).toBe(true);
    if (!srcMedia.ok) return;

    const targetPptx = await openOfficeDocument(PPTX_TABLE, 'target.pptx', 'pptx');
    const host = makeOfficeHost(targetPptx);
    const refs = new Map<string, HostDocument>([['ref1', refDocx]]);

    const res = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: targetPptx.revision(),
        changes: [
          {
            functionId: 'office.media.copy',
            request: { sourceDocumentId: 'ref1', sourcePartName: 'word/media/image1.png', slideIndex: 1 },
          },
        ],
      },
      host,
      { documents: refs },
    );
    expect(res.isError, res.content[0]!.text).not.toBe(true);

    const reopened = PptxDocument.open(await targetPptx.export());
    const mediaPart = reopened.inspect().parts.find((p) => p.partName.startsWith('ppt/media/'));
    expect(mediaPart).toBeDefined();
    const readBack = await reopened.readMediaPart(mediaPart!.partName);
    expect(readBack.ok).toBe(true);
    if (readBack.ok) expect(readBack.value.dataBase64).toBe(srcMedia.value.dataBase64);
  });

  it('3) PPTX → XLSX (빈 시트 삽입 + 기존 이미지 교체 + 크로스 MIME PNG⇄JPEG + Undo + 재개방 검증)', async () => {
    const refPptx = await openReference('src.pptx', PPTX_IMAGES);
    const srcPng = await refPptx.readMediaPart!('ppt/media/image3.png');
    const srcJpg = await refPptx.readMediaPart!('ppt/media/image2.jpg');
    expect(srcPng.ok && srcJpg.ok).toBe(true);
    if (!srcPng.ok || !srcJpg.ok) return;

    const refs = new Map<string, HostDocument>([['ref1', refPptx]]);

    // 3a. 그림 없는 XLSX에 삽입
    const xlsxEmpty = XlsxDocument.open(emptyXlsxBytes());
    const hostEmpty = makeXlsxHost(xlsxEmpty, 'empty.xlsx');
    const beforeDigest = xlsxEmpty.contentDigest();

    const resInsert = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: xlsxEmpty.revision.revision,
        changes: [
          {
            functionId: 'office.media.copy',
            request: { sourceDocumentId: 'ref1', sourcePartName: 'ppt/media/image3.png', sheet: 'Summary', cell: 'D2:I14' },
          },
        ],
      },
      hostEmpty,
      { documents: refs },
    );
    expect(resInsert.isError, resInsert.content[0]!.text).not.toBe(true);

    const reopenedEmpty = XlsxDocument.open(await xlsxEmpty.export());
    const readView = await reopenedEmpty.execute<{ drawings?: { shapes: { kind: string; renderable: boolean; targetPartName: string | null }[] }[] }>({
      functionId: 'xlsx.sheet.read',
      request: { sheet: 'Summary' },
    });
    expect(readView.ok).toBe(true);
    const picShape = readView.ok
      ? (readView.value.drawings ?? []).flatMap((d) => d.shapes).find((s) => s.kind === 'picture')
      : undefined;
    expect(picShape?.renderable).toBe(true);
    expect(picShape?.targetPartName).toMatch(/^xl\/media\/image\d+\.png$/);
    const readBack = await reopenedEmpty.readMediaPart(picShape!.targetPartName!);
    expect(readBack.ok).toBe(true);
    if (readBack.ok) expect(readBack.value.dataBase64).toBe(srcPng.value.dataBase64);

    // Undo로 원복 확인
    await xlsxEmpty.execute({ functionId: 'xlsx.history.undo', request: {} });
    expect(xlsxEmpty.contentDigest()).toBe(beforeDigest);

    // 3b. 기존 그림 있는 XLSX(09-images.xlsx)에서 JPEG로 크로스 MIME 교체
    const xlsxExisting = XlsxDocument.open(XLSX_IMAGES);
    const hostExisting = makeXlsxHost(xlsxExisting, 'has-img.xlsx');
    const resReplace = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: xlsxExisting.revision.revision,
        changes: [
          {
            functionId: 'office.media.copy',
            request: {
              sourceDocumentId: 'ref1',
              sourcePartName: 'ppt/media/image2.jpg',
              targetPartName: 'xl/media/image1.png',
            },
          },
        ],
      },
      hostExisting,
      { documents: refs },
    );
    expect(resReplace.isError, resReplace.content[0]!.text).not.toBe(true);

    const reopenedReplaced = XlsxDocument.open(await xlsxExisting.export());
    const jpegPart = reopenedReplaced.partsInventory().find((p) => p.partName.startsWith('xl/media/') && p.partName.endsWith('.jpeg'));
    expect(jpegPart).toBeDefined();
    const readJpeg = await reopenedReplaced.readMediaPart(jpegPart!.partName);
    expect(readJpeg.ok).toBe(true);
    if (readJpeg.ok) {
      expect(readJpeg.value.mimeType).toBe('image/jpeg');
      expect(readJpeg.value.dataBase64).toBe(srcJpg.value.dataBase64);
    }
  });

  it('4) PPTX → DOCX (빈 문서 삽입 + 재개방 검증)', async () => {
    const refPptx = await openReference('src.pptx', PPTX_IMAGES);
    const srcMedia = await refPptx.readMediaPart!('ppt/media/image3.png');
    expect(srcMedia.ok).toBe(true);
    if (!srcMedia.ok) return;

    const targetDocx = await openOfficeDocument(DOCX_TABLE, 'no-img.docx', 'docx');
    const host = makeOfficeHost(targetDocx);
    const refs = new Map<string, HostDocument>([['ref1', refPptx]]);
    const beforeDigest = targetDocx.contentDigest();

    const res = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: targetDocx.revision(),
        changes: [
          {
            functionId: 'office.media.copy',
            request: { sourceDocumentId: 'ref1', sourcePartName: 'ppt/media/image3.png' },
          },
        ],
      },
      host,
      { documents: refs },
    );
    expect(res.isError, res.content[0]!.text).not.toBe(true);

    const reopened = DocxDocument.open(await targetDocx.export());
    const mediaPart = reopened.inspect().parts.find((p) => p.partName.startsWith('word/media/'));
    expect(mediaPart).toBeDefined();
    const readBack = await reopened.readMediaPart(mediaPart!.partName);
    expect(readBack.ok).toBe(true);
    if (readBack.ok) expect(readBack.value.dataBase64).toBe(srcMedia.value.dataBase64);

    // Undo 확인
    await targetDocx.execute('docx.history.undo', {});
    expect(targetDocx.contentDigest()).toBe(beforeDigest);
  });

  it('5) DOCX → XLSX (빈 시트 삽입 + 재개방 검증)', async () => {
    const refDocx = await openReference('src.docx', DOCX_IMAGE);
    const srcMedia = await refDocx.readMediaPart!('word/media/image1.png');
    expect(srcMedia.ok).toBe(true);
    if (!srcMedia.ok) return;

    const targetXlsx = XlsxDocument.open(emptyXlsxBytes());
    const host = makeXlsxHost(targetXlsx, 'target.xlsx');
    const refs = new Map<string, HostDocument>([['ref1', refDocx]]);

    const res = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: targetXlsx.revision.revision,
        changes: [
          {
            functionId: 'office.media.copy',
            request: { sourceDocumentId: 'ref1', sourcePartName: 'word/media/image1.png' },
          },
        ],
      },
      host,
      { documents: refs },
    );
    expect(res.isError, res.content[0]!.text).not.toBe(true);

    const reopened = XlsxDocument.open(await targetXlsx.export());
    const mediaPart = reopened.partsInventory().find((p) => p.partName.startsWith('xl/media/'));
    expect(mediaPart).toBeDefined();
    const readBack = await reopened.readMediaPart(mediaPart!.partName);
    expect(readBack.ok).toBe(true);
    if (readBack.ok) expect(readBack.value.dataBase64).toBe(srcMedia.value.dataBase64);
  });

  it('6) XLSX → DOCX (빈 문서 삽입 + 기존 이미지 교체 + 재개방 검증)', async () => {
    const refXlsx = await openReference('src.xlsx', XLSX_IMAGES);
    const srcMedia = await refXlsx.readMediaPart!('xl/media/image1.png');
    expect(srcMedia.ok).toBe(true);
    if (!srcMedia.ok) return;

    const refs = new Map<string, HostDocument>([['ref1', refXlsx]]);

    // 6a. 그림 없는 DOCX에 삽입
    const emptyDocx = await openOfficeDocument(DOCX_TABLE, 'no-img.docx', 'docx');
    const hostEmpty = makeOfficeHost(emptyDocx);
    const resInsert = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: emptyDocx.revision(),
        changes: [
          {
            functionId: 'office.media.copy',
            request: { sourceDocumentId: 'ref1', sourcePartName: 'xl/media/image1.png' },
          },
        ],
      },
      hostEmpty,
      { documents: refs },
    );
    expect(resInsert.isError, resInsert.content[0]!.text).not.toBe(true);

    const reopenedInsert = DocxDocument.open(await emptyDocx.export());
    const mediaPart = reopenedInsert.inspect().parts.find((p) => p.partName.startsWith('word/media/'));
    expect(mediaPart).toBeDefined();
    const readBack = await reopenedInsert.readMediaPart(mediaPart!.partName);
    expect(readBack.ok).toBe(true);
    if (readBack.ok) expect(readBack.value.dataBase64).toBe(srcMedia.value.dataBase64);

    // 6b. 그림 있는 DOCX(04-image.docx) 교체
    const existingDocx = await openOfficeDocument(DOCX_IMAGE, 'has-img.docx', 'docx');
    const hostExisting = makeOfficeHost(existingDocx);
    const resReplace = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: existingDocx.revision(),
        changes: [
          {
            functionId: 'office.media.copy',
            request: {
              sourceDocumentId: 'ref1',
              sourcePartName: 'xl/media/image1.png',
              targetPartName: 'word/media/image1.png',
            },
          },
        ],
      },
      hostExisting,
      { documents: refs },
    );
    expect(resReplace.isError, resReplace.content[0]!.text).not.toBe(true);
    const reopenedReplace = DocxDocument.open(await existingDocx.export());
    const readReplaced = await reopenedReplace.readMediaPart('word/media/image1.png');
    expect(readReplaced.ok).toBe(true);
    if (readReplaced.ok) expect(readReplaced.value.dataBase64).toBe(srcMedia.value.dataBase64);
  });
});

describe('복합 병합 표 스마트 채우기 액추에이터', () => {
  it('DOCX 03-table.docx (세로·가로 병합 포함)를 단일 트랜잭션으로 채우고 병합 구조를 보존한다', async () => {
    // 03-table.docx의 표 0은 세로 병합(vMerge) 및 가로 병합(gridSpan)이 혼합되어 있다.
    const office = await openOfficeDocument(DOCX_TABLE, '03-table.docx', 'docx');
    const host = makeOfficeHost(office);
    const refs = new Map<string, HostDocument>();

    const beforeRead = (await callTool('office_document_read', { documentId: 'screen' }, host, { documents: refs })).content[0]!.text;
    expect(beforeRead).toContain('[표 0]');

    // 열 초과 시 명확한 안내 오류 확인
    const tooWide = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: office.revision(),
        changes: [
          {
            functionId: 'docx.table.fillRows',
            request: { table: 0, row: 1, rows: [['a', 'b', 'c', 'd', 'e', 'f', 'g']] },
          },
        ],
      },
      host,
      { documents: refs },
    );
    expect(tooWide.isError).toBe(true);
    expect(tooWide.content[0]!.text).toContain('docx.table.insertColumn');

    // 단일 트랜잭션으로 병합 표 채우기 (3열 테이블에 3칸 이하 데이터)
    const beforeDigest = office.contentDigest();
    const res = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: office.revision(),
        changes: [
          {
            functionId: 'docx.table.fillRows',
            request: {
              table: 0,
              row: 1,
              rows: [
                ['Seoul', '1200', 'PASS'],
                ['Busan', '950', 'PASS'],
              ],
            },
          },
        ],
      },
      host,
      { documents: refs },
    );
    expect(res.isError, res.content[0]!.text).not.toBe(true);

    const afterRead = (await callTool('office_document_read', { documentId: 'screen' }, host, { documents: refs })).content[0]!.text;
    expect(afterRead).toContain('Seoul');
    expect(afterRead).toContain('Busan');
    // 병합 구조 태그가 그대로 남아 있어야 함
    expect(afterRead).toContain('[병합');

    // Undo 1회로 원복
    await office.execute('docx.history.undo', {});
    expect(office.contentDigest()).toBe(beforeDigest);
  });

  it('DOCX 세로 병합(vMerge=continue) 빈 행에서 유효 슬롯 수만큼만 전달해도 피병합 셀을 건너뛰고 채운다', async () => {
    // 3열 표: r1c0이 vMerge=restart, r2c0이 vMerge=continue(피병합)인 빈 데이터 행 구성
    const parts = unzipMap(DOCX_TABLE);
    const body = new TextDecoder().decode(parts.get('word/document.xml')!);
    const tc = (tcPr: string, text: string) => `<w:tc>${tcPr ? `<w:tcPr>${tcPr}</w:tcPr>` : ''}<w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
    const mergedTable =
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
      `<w:tr>${tc('', '구분')}${tc('', '항목')}${tc('', '값')}</w:tr>` +
      `<w:tr>${tc('<w:vMerge w:val="restart"/>', '')}${tc('', '')}${tc('', '')}</w:tr>` +
      `<w:tr>${tc('<w:vMerge/>', '')}${tc('', '')}${tc('', '')}</w:tr>` +
      '</w:tbl>';
    parts.set('word/document.xml', new TextEncoder().encode(body.replace(/<w:tbl>[\s\S]*<\/w:tbl>/, mergedTable)));
    const mergedBytes = zipParts([...parts].map(([name, data]) => ({ name, data })));

    const office = await openOfficeDocument(mergedBytes, 'vmerge.docx', 'docx');
    const host = makeOfficeHost(office);
    const refs = new Map<string, HostDocument>();

    const res = await callTool(
      'office_document_applyChanges',
      {
        documentId: 'screen',
        expectedRevision: office.revision(),
        changes: [
          {
            functionId: 'docx.table.fillRows',
            request: {
              table: 0,
              row: 1,
              rows: [
                ['국내', '서울', '100'],
                // r2는 c0이 vMerge=continue(피병합)이므로 유효 슬롯이 2칸(c1, c2)뿐이다!
                ['부산', '200'],
              ],
            },
          },
        ],
      },
      host,
      { documents: refs },
    );
    expect(res.isError, res.content[0]!.text).not.toBe(true);

    const afterRead = (await callTool('office_document_read', { documentId: 'screen' }, host, { documents: refs })).content[0]!.text;
    expect(afterRead).toContain('r1c0[병합 2×1]=국내');
    expect(afterRead).toContain('r1c1=서울');
    expect(afterRead).toContain('r1c2=100');
    expect(afterRead).toContain('r2c0[병합됨←r1c0]');
    expect(afterRead).toContain('r2c1=부산');
    expect(afterRead).toContain('r2c2=200');
  });
});
