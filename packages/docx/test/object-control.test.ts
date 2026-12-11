/**
 * WO-0002A A203 — DOCX 표·그림 제어.
 *
 * 표 셀·행 편집은 `w:tbl` 안의 구간만 바꾸고, 그림 교체는 미디어 파트 바이트만 바꾼다.
 * 이미지·표 데이터 유실 0건(Gate A2)을 파트 diff로 직접 확인한다.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { DocxDocument } from '@pkpilot0026/docx';
import { buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';

const INPUT = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/docx/complex-report.docx', import.meta.url))),
);
const PNG = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/pptx/replacement.png', import.meta.url))),
);
const BASE = buildManifest(unzipMap(INPUT));

function opened(): DocxDocument {
  return DocxDocument.open(INPUT);
}

function diffOf(bytes: Uint8Array) {
  return diffManifests(BASE, buildManifest(unzipMap(bytes)));
}

describe('A203 — 표 편집', () => {
  it('셀 텍스트를 바꾸고 다른 셀·헤더 행 서식을 보존한다', () => {
    const doc = opened();
    const result = doc.setTableCellText({ table: 0, row: 4, col: 0, text: 'EDITED_DOCX_CELL' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.before).toBe('CELL_TARGET');
    expect(result.value.after).toBe('EDITED_DOCX_CELL');

    const out = doc.save();
    const xml = new TextDecoder().decode(unzipMap(out).get('word/document.xml'));
    expect(xml).toContain('<w:t xml:space="preserve">EDITED_DOCX_CELL</w:t>');
    expect(xml).toContain('<w:t xml:space="preserve">Part</w:t>');
    expect(xml).toContain('<w:shd w:fill="E8EEF7" w:val="clear"/>');
    expect(xml).toContain('<w:tblHeader/>');
    expect(diffOf(out).changed).toEqual(['word/document.xml']);

    const reopened = DocxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.findRuns('EDITED_DOCX_CELL')).toHaveLength(1);
    expect(reopened.findRuns('CELL_TARGET')).toHaveLength(0);
  });

  it('행을 넣고 지운다 — 열 수·테두리·병합 없음이 유지된다', () => {
    const doc = opened();
    const inserted = doc.insertTableRow({ table: 0, at: 4 });
    expect(inserted.ok).toBe(true);
    if (!inserted.ok) return;
    expect(inserted.value.rows).toBe(6);
    expect(doc.inspect().objects.filter((entry) => entry.object.kind === 'tableCell')).toHaveLength(18);

    const inNewRow = doc.runs().filter((run) => run.cell?.row === 5);
    expect(inNewRow).toHaveLength(3);
    expect(inNewRow.every((run) => run.text === '')).toBe(true);

    const deleted = doc.deleteTableRow({ table: 0, row: 5 });
    expect(deleted.ok).toBe(true);
    if (!deleted.ok) return;
    expect(deleted.value.rows).toBe(5);
    expect(DocxDocument.open(doc.save()).validate().ok).toBe(true);
  });

  it('표 범위 밖·마지막 행 삭제는 거부되고 문서가 바뀌지 않는다', () => {
    const doc = opened();
    const cell = doc.setTableCellText({ table: 0, row: 9, col: 0, text: 'x' });
    expect(cell.ok).toBe(false);
    if (!cell.ok) expect(cell.error.code).toBe('TARGET_NOT_FOUND');
    const row = doc.deleteTableRow({ table: 0, row: 9 });
    expect(row.ok).toBe(false);
    if (!row.ok) expect(row.error.code).toBe('TARGET_NOT_FOUND');

    for (let index = 4; index >= 1; index -= 1) {
      expect(doc.deleteTableRow({ table: 0, row: index }).ok).toBe(true);
    }
    const last = doc.deleteTableRow({ table: 0, row: 0 });
    expect(last.ok).toBe(false);
    if (!last.ok) expect(last.error.code).toBe('INVALID_REQUEST');
  });

  it('런 단위 표 셀 편집(tableCell 주소)도 같은 셀을 가리킨다', () => {
    const doc = opened();
    const result = doc.setText({ kind: 'tableCell', table: 0, row: 4, col: 0, runIndex: 0, text: 'RUN_CELL' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.target).toMatchObject({ kind: 'tableCell', table: 0, row: 4, col: 0 });
    expect(doc.findRuns('RUN_CELL')).toHaveLength(1);
    expect(diffOf(doc.save()).changed).toEqual(['word/document.xml']);
  });

  it('표·셀 참조를 발급하고 해석한다', () => {
    const doc = opened();
    const table = doc.inspect().objects.find((entry) => entry.object.kind === 'table')!;
    expect(doc.resolveReference(table.ref!).found).toBe(true);
    const cell = doc.inspect().objects.find((entry) => entry.object.kind === 'tableCell')!;
    const resolved = doc.resolveReference(cell.ref!);
    expect(resolved.found).toBe(true);
    expect(resolved.text).toBe(cell.text);
    expect(doc.resolveReference('pkref1:docx:table:word/document.xml?table=9').found).toBe(false);
  });
});

describe('A203 — 그림', () => {
  it('이미지 파트와 사용처를 보고한다', async () => {
    const doc = opened();
    const images = doc.images();
    expect(images).toHaveLength(1);
    expect(images[0]).toMatchObject({
      partName: 'word/media/image1.png',
      contentType: 'image/png',
      bytes: 2436,
      usedBy: ['word/document.xml'],
    });
    expect(images[0]!.ref).toMatch(/^pkref1:docx:image:word\/media\/image1\.png\?/);
    const listed = await doc.execute({ functionId: 'docx.image.inspect', request: {} });
    expect(listed.ok).toBe(true);
  });

  it('같은 포맷으로 교체하면 미디어 파트만 바뀌고 표·본문은 그대로다', () => {
    const doc = opened();
    const result = doc.replaceImage({
      partName: 'word/media/image1.png',
      dataBase64: Buffer.from(PNG).toString('base64'),
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.bytesAfter).toBe(PNG.length);
    const out = doc.save();
    expect(unzipMap(out).get('word/media/image1.png')).toEqual(PNG);
    expect(diffOf(out).changed).toEqual(['word/media/image1.png']);
    expect(diffOf(out).removed).toEqual([]);
    const xml = new TextDecoder().decode(unzipMap(out).get('word/document.xml'));
    expect(xml).toContain('r:embed="rId12"');
    expect(xml).toContain('<w:t xml:space="preserve">CELL_TARGET</w:t>');
    expect(DocxDocument.open(out).validate().ok).toBe(true);
  });

  it('포맷이 다른 바이트·이미지가 아닌 파트는 거부한다', () => {
    const doc = opened();
    const jpeg = new Uint8Array([0xff, 0xd8, 0xff, 0x00, 0x10]);
    const wrong = doc.replaceImage({
      partName: 'word/media/image1.png',
      dataBase64: Buffer.from(jpeg).toString('base64'),
    });
    expect(wrong.ok).toBe(false);
    if (!wrong.ok) expect(wrong.error.code).toBe('UNSUPPORTED_VALUE');

    const notImage = doc.replaceImage({
      partName: 'word/document.xml',
      dataBase64: Buffer.from(PNG).toString('base64'),
    });
    expect(notImage.ok).toBe(false);
    if (!notImage.ok) expect(notImage.error.code).toBe('UNSUPPORTED_FEATURE');

    const missing = doc.replaceImage({ partName: 'word/media/nope.png', dataBase64: 'AAAA' });
    expect(missing.ok).toBe(false);
    if (!missing.ok) expect(missing.error.code).toBe('PART_NOT_FOUND');
    expect(diffOf(doc.save()).identicalPayload).toBe(true);
  });

  it('이미지 참조는 교체 뒤에도 같은 파트를 가리킨다', () => {
    const doc = opened();
    const ref = doc.images()[0]!.ref;
    expect(doc.resolveReference(ref).found).toBe(true);
    doc.replaceImage({ partName: 'word/media/image1.png', dataBase64: Buffer.from(PNG).toString('base64') });
    expect(doc.resolveReference(ref).found).toBe(true);
    expect(doc.images()[0]!.bytes).toBe(PNG.length);
  });
});
