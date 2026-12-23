/**
 * R1.3 FINAL delta — Futaba m-1(twoCellAnchor editAs 의미) · m-2(삭제 경계 과잉 거절) 회귀.
 */
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { XlsxDocument } from '@pkpilot0026/xlsx/session';

import { readZip, textEntry, writeZip } from '../src/browser/zip.js';

const sha256 = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');
const fixture = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../fixtures/xlsx/${name}`, import.meta.url))));

function anchorXml(options: {
  readonly editAs?: 'twoCell' | 'oneCell' | 'absolute';
  readonly fromRow: number;
  readonly fromRowOff?: number;
  readonly toRow: number;
  readonly toRowOff?: number;
}): string {
  const editAs = options.editAs === undefined ? '' : ` editAs="${options.editAs}"`;
  const fromOff = options.fromRowOff ?? 0;
  const toOff = options.toRowOff ?? 0;
  return (
    `<xdr:twoCellAnchor${editAs}>` +
    `<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${options.fromRow}</xdr:row><xdr:rowOff>${fromOff}</xdr:rowOff></xdr:from>` +
    `<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${options.toRow}</xdr:row><xdr:rowOff>${toOff}</xdr:rowOff></xdr:to>` +
    `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${options.fromRow + 2}" name="Picture ${options.fromRow + 1}"/><xdr:cNvPicPr/></xdr:nvPicPr>` +
    `<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr/></xdr:pic><xdr:clientData/>` +
    `</xdr:twoCellAnchor>`
  );
}

function xlsxWithDrawing(...anchors: string[]): Uint8Array {
  const drawing =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    anchors.join('') +
    '</xdr:wsDr>';
  const archive = readZip(fixture('golden/09-images.xlsx'));
  const entries = archive.entries.map((entry) =>
    entry.name === 'xl/drawings/drawing1.xml' ? textEntry(entry.name, drawing) : { name: entry.name, data: entry.data },
  );
  return writeZip(entries, { level: 6, mtime: new Date('2026-01-01T00:00:00.000Z') });
}

interface DrawingView {
  readonly editAs?: string;
  readonly from?: { readonly row: number; readonly rowOff: number };
  readonly to?: { readonly row: number; readonly rowOff: number };
}

async function drawingsOf(bytes: Uint8Array, id: string): Promise<DrawingView[]> {
  const doc = XlsxDocument.open(bytes, { documentId: id });
  const read = await doc.execute<{ drawings?: DrawingView[] }>({ functionId: 'xlsx.sheet.read', request: { sheet: '그림' } });
  expect(read.ok, read.ok ? '' : JSON.stringify(read.error)).toBe(true);
  return read.ok ? (read.value.drawings ?? []) : [];
}

describe('R1.3 FINAL delta — XLSX 그림 앵커 m-1/m-2', () => {
  it('m-1: twoCellAnchor(기본)는 삽입 시 to가 늘고, editAs="absolute"는 셀 이동에 반응하지 않는다', async () => {
    const input = xlsxWithDrawing(
      anchorXml({ fromRow: 1, toRow: 5 }),
      anchorXml({ editAs: 'absolute', fromRow: 1, toRow: 5 }),
    );
    const doc = XlsxDocument.open(input, { documentId: 'r13d-m1-two-abs' });
    // 0-기반 4행 위치에 2행 삽입(at=5).
    const inserted = await doc.execute({ functionId: 'xlsx.rows.insert', request: { sheet: '그림', at: 5, count: 2 } });
    expect(inserted.ok, inserted.ok ? '' : JSON.stringify(inserted.error)).toBe(true);
    const exported = await doc.export();
    expect(XlsxDocument.open(exported, { documentId: 'r13d-m1-two-abs-reopen' }).validate().ok).toBe(true);
    const drawings = await drawingsOf(exported, 'r13d-m1-two-abs-read');
    expect(drawings).toHaveLength(2);
    expect(drawings[0]).toMatchObject({ from: { row: 1, rowOff: 0 }, to: { row: 7, rowOff: 0 } });
    expect(drawings[1]).toMatchObject({ editAs: 'absolute', from: { row: 1, rowOff: 0 }, to: { row: 5, rowOff: 0 } });
  });

  it('m-1: oneCellAnchor는 앵커 앞 삽입에서 함께 이동하고, 내부 삽입은 무변경으로 명시 거절한다', async () => {
    // 앵커 [1..5] 내부(0-기반 4행) 삽입 → 크기를 보존할 수 없어 거절.
    const interior = xlsxWithDrawing(anchorXml({ editAs: 'oneCell', fromRow: 1, toRow: 5 }));
    const docInterior = XlsxDocument.open(interior, { documentId: 'r13d-m1-one-interior' });
    const revisionBefore = docInterior.revision.revision;
    const rejected = await docInterior.execute({ functionId: 'xlsx.rows.insert', request: { sheet: '그림', at: 5, count: 2 } });
    expect(rejected.ok).toBe(false);
    if (!rejected.ok) {
      expect(rejected.error.code).toBe('UNSUPPORTED_FEATURE');
      expect(rejected.error.details).toMatchObject({ reason: 'oneCell-anchor-interior-insert', feature: 'drawing' });
    }
    expect(docInterior.revision.revision).toBe(revisionBefore);
    expect(sha256(await docInterior.export())).toBe(sha256(interior));

    // 앵커 [6..8] 앞(0-기반 4행) 삽입 → from·to가 함께 +2 이동(크기 유지).
    const below = xlsxWithDrawing(anchorXml({ editAs: 'oneCell', fromRow: 6, toRow: 8 }));
    const docBelow = XlsxDocument.open(below, { documentId: 'r13d-m1-one-below' });
    const moved = await docBelow.execute({ functionId: 'xlsx.rows.insert', request: { sheet: '그림', at: 5, count: 2 } });
    expect(moved.ok, moved.ok ? '' : JSON.stringify(moved.error)).toBe(true);
    const drawings = await drawingsOf(await docBelow.export(), 'r13d-m1-one-below-read');
    expect(drawings[0]).toMatchObject({ editAs: 'oneCell', from: { row: 8, rowOff: 0 }, to: { row: 10, rowOff: 0 } });
  });

  it('m-2: to.row=3,rowOff=0(4행 윗변에서 끝남)에서 4행 삭제는 겹치지 않아 허용되고, rowOff>0이면 거절한다', async () => {
    // 경계 정확히: 앵커는 4행(0-기반 3)을 차지하지 않는다 → 삭제 허용·앵커 그대로.
    const boundary = xlsxWithDrawing(anchorXml({ fromRow: 1, toRow: 3, toRowOff: 0 }));
    const boundaryDoc = XlsxDocument.open(boundary, { documentId: 'r13d-m2-boundary' });
    const deleted = await boundaryDoc.execute({ functionId: 'xlsx.rows.delete', request: { sheet: '그림', at: 4, count: 1 } });
    expect(deleted.ok, deleted.ok ? '' : JSON.stringify(deleted.error)).toBe(true);
    const drawings = await drawingsOf(await boundaryDoc.export(), 'r13d-m2-boundary-read');
    expect(drawings[0]).toMatchObject({ from: { row: 1, rowOff: 0 }, to: { row: 3, rowOff: 0 } });

    // 같은 4행 윗변이라도 rowOff>0이면 4행 안으로 들어가므로 삭제 겹침 거절(무변경).
    const inside = xlsxWithDrawing(anchorXml({ fromRow: 1, toRow: 3, toRowOff: 120 }));
    const insideDoc = XlsxDocument.open(inside, { documentId: 'r13d-m2-inside' });
    const revisionBefore = insideDoc.revision.revision;
    const blocked = await insideDoc.execute({ functionId: 'xlsx.rows.delete', request: { sheet: '그림', at: 4, count: 1 } });
    expect(blocked.ok).toBe(false);
    if (!blocked.ok) expect(blocked.error.details).toMatchObject({ reason: 'delete-overlap', feature: 'drawing' });
    expect(insideDoc.revision.revision).toBe(revisionBefore);
    expect(sha256(await insideDoc.export())).toBe(sha256(inside));
  });
});
