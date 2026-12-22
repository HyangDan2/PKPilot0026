/**
 * R1.3 Contract v1.3.0 — DOCX 문단 서식·페이지 나누기·표 열 삽입/삭제 회귀(WO-R13-A).
 *
 * 실제 export 바이트를 다시 열어(save/reopen) 구조·내용을 단언한다.
 */
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { unzipMap } from '@pkpilot0026/opc';
import { DocxDocument } from '@pkpilot0026/docx';

const fixture = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(fileURLToPath(new URL(`../../../fixtures/docx/${name}`, import.meta.url))));
const sha = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');
const text = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);
const documentXmlOf = (bytes: Uint8Array): string => text(unzipMap(bytes).get('word/document.xml')!);

function diffParts(before: Uint8Array, after: Uint8Array): string[] {
  const a = unzipMap(before);
  const b = unzipMap(after);
  const changed: string[] = [];
  for (const [name, bytes] of a) {
    const other = b.get(name);
    if (other === undefined || sha(bytes) !== sha(other)) changed.push(name);
  }
  for (const name of b.keys()) if (!a.has(name)) changed.push(name);
  return changed.sort();
}

/** `needle`를 품은 문단(`<w:p>…</w:p>`) 원문을 그대로 잘라낸다. */
function paragraphXmlContaining(xml: string, needle: string): string {
  const at = xml.indexOf(needle);
  if (at < 0) throw new Error(`문단을 찾지 못했다: ${needle}`);
  const start = xml.lastIndexOf('<w:p>', at);
  const startWithAttrs = xml.lastIndexOf('<w:p ', at);
  const openAt = Math.max(start, startWithAttrs);
  const end = xml.indexOf('</w:p>', at);
  if (openAt < 0 || end < 0) throw new Error(`문단 경계를 찾지 못했다: ${needle}`);
  return xml.slice(openAt, end + '</w:p>'.length);
}

describe('R1.3 DOCX 문단 서식·페이지 나누기·표 열 — save/reopen 정합', () => {
  it('docx.paragraph.format: 정렬·스타일·런 글꼴을 적용하고 다른 문단·표·헤더는 보존한다', async () => {
    const input = fixture('base-report.docx');
    const doc = DocxDocument.open(input, { documentId: 'r13-docx-format' });
    const before = doc.inspect();
    const headerBefore = before.parts.find((part) => part.partName.startsWith('word/header'));

    const formatted = await doc.execute<{ index: number; changed: boolean; runs: number }>({
      functionId: 'docx.paragraph.format',
      request: {
        index: 2,
        align: 'center',
        styleId: 'Heading2',
        fontFamily: 'Malgun Gothic',
        fontSizePt: 14,
        bold: true,
        italic: true,
        underline: true,
        color: '#112233',
      },
    });
    expect(formatted.ok).toBe(true);
    if (!formatted.ok) return;
    expect(formatted.value).toMatchObject({ index: 2, changed: true });
    expect(formatted.meta.changedParts).toEqual(['word/document.xml']);

    const out = await doc.export();
    const reopened = DocxDocument.open(out, { documentId: 'r13-docx-format-reopen' });
    expect(reopened.validate().ok).toBe(true);
    const xml = documentXmlOf(out);
    expect(xml).toContain('<w:jc w:val="center"/>');
    expect(xml).toContain('<w:pStyle w:val="Heading2"/>');
    expect(xml).toContain('w:eastAsia="Malgun Gothic"');
    expect(xml).toContain('<w:sz w:val="28"/>');
    expect(xml).toContain('<w:b/>');
    expect(xml).toContain('<w:i/>');
    expect(xml).toContain('<w:u w:val="single"/>');
    expect(xml).toContain('<w:color w:val="112233"/>');
    // 다른 문단 텍스트·표는 그대로
    const list = await reopened.execute<{ paragraphs: Array<{ index: number; text: string; style: string | null }> }>({
      functionId: 'docx.paragraph.list',
      request: {},
    });
    expect(list.ok).toBe(true);
    if (list.ok) {
      expect(list.value.paragraphs[0]?.text).toBe('Document Engine Preservation Fixture');
      expect(list.value.paragraphs[2]?.text).toContain('Independent paragraph');
      expect(list.value.paragraphs[2]?.style).toBe('Heading2');
      expect(list.value.paragraphs[3]?.text).toContain('Callout style paragraph');
    }
    const after = reopened.inspect();
    const tableAfter = after.objects.find((entry) => entry.object.kind === 'table');
    expect(tableAfter?.attributes).toMatchObject({ rows: 5, cols: 3 });
    const tableBefore = before.objects.find((entry) => entry.object.kind === 'table');
    expect(tableAfter?.text).toBe(tableBefore?.text);
    if (headerBefore) {
      const headerAfter = after.parts.find((part) => part.partName === headerBefore.partName);
      expect(headerAfter?.sha256).toBe(headerBefore.sha256);
    }
  });

  it('ref형 문단 서식 — paragraph.list의 ref로 같은 문단을 지목한다', async () => {
    const doc = DocxDocument.open(fixture('base-report.docx'), { documentId: 'r13-docx-format-ref' });
    const list = await doc.execute<{ paragraphs: Array<{ index: number; ref: string }> }>({
      functionId: 'docx.paragraph.list',
      request: {},
    });
    expect(list.ok).toBe(true);
    if (!list.ok) return;
    const ref = list.value.paragraphs[4]!.ref;
    const formatted = await doc.execute<{ index: number; changed: boolean }>({
      functionId: 'docx.paragraph.format',
      request: { ref, align: 'right', color: null },
    });
    expect(formatted.ok).toBe(true);
    if (formatted.ok) expect(formatted.value).toMatchObject({ index: 4, changed: true });
    const xml = documentXmlOf(await doc.export());
    expect(xml).toContain('<w:jc w:val="right"/>');
  });

  it('docx.pageBreak.insert: 페이지 나누기 문단이 끼어들고 뒤 문단 인덱스가 밀린다', async () => {
    const input = fixture('base-report.docx');
    const doc = DocxDocument.open(input, { documentId: 'r13-docx-break' });
    const before = await doc.execute<{ paragraphs: unknown[] }>({ functionId: 'docx.paragraph.list', request: {} });
    expect(before.ok).toBe(true);
    const countBefore = before.ok ? before.value.paragraphs.length : 0;

    const inserted = await doc.execute<{ index: number; changed: boolean }>({
      functionId: 'docx.pageBreak.insert',
      request: { index: 2 },
    });
    expect(inserted.ok).toBe(true);
    if (!inserted.ok) return;
    expect(inserted.value).toMatchObject({ index: 2, changed: true });

    const out = await doc.export();
    const reopened = DocxDocument.open(out, { documentId: 'r13-docx-break-reopen' });
    expect(reopened.validate().ok).toBe(true);
    const xml = documentXmlOf(out);
    expect(xml).toContain('<w:br w:type="page"/>');
    const list = await reopened.execute<{ paragraphs: Array<{ index: number; text: string }> }>({
      functionId: 'docx.paragraph.list',
      request: {},
    });
    expect(list.ok).toBe(true);
    if (list.ok) {
      expect(list.value.paragraphs).toHaveLength(countBefore + 1);
      expect(list.value.paragraphs[2]?.text).toBe('');
      expect(list.value.paragraphs[3]?.text).toContain('Independent paragraph');
    }

    // 인덱스 없이 넣으면 본문 끝(sectPr 앞)에 붙는다.
    const appended = await doc.execute<{ index: number }>({ functionId: 'docx.pageBreak.insert', request: {} });
    expect(appended.ok).toBe(true);
    const out2 = await doc.export();
    const reopened2 = DocxDocument.open(out2, { documentId: 'r13-docx-break-reopen2' });
    expect(reopened2.validate().ok).toBe(true);
    expect(documentXmlOf(out2).match(/<w:br w:type="page"\/>/g)?.length).toBe(2);
  });

  it('표 열 삽입·삭제: 모든 행·tblGrid가 함께 바뀌고 셀 내용은 빈 값으로 복제된다', async () => {
    const input = fixture('base-report.docx');
    const doc = DocxDocument.open(input, { documentId: 'r13-docx-cols' });
    const inserted = await doc.execute<{ table: number; cols: number }>({
      functionId: 'docx.table.insertColumn',
      request: { table: 0, at: 0, templateCol: 0 },
    });
    expect(inserted.ok).toBe(true);
    if (!inserted.ok) return;
    expect(inserted.value).toMatchObject({ table: 0, cols: 4 });

    let reopened = DocxDocument.open(await doc.export(), { documentId: 'r13-docx-cols-reopen' });
    expect(reopened.validate().ok).toBe(true);
    let xml = documentXmlOf(await reopened.export());
    expect((xml.match(/<w:gridCol\b/g) ?? []).length).toBe(4);
    let tableObject = reopened.inspect().objects.find((entry) => entry.object.kind === 'table');
    expect(tableObject?.attributes).toMatchObject({ rows: 5, cols: 4 });

    // ref형으로 열 하나 더 — 마지막 열 뒤, templateCol 0
    const insertedByRef = await reopened.execute<{ cols: number }>({
      functionId: 'docx.table.insertColumn',
      request: { ref: tableObject!.ref!, templateCol: 0 },
    });
    expect(insertedByRef.ok).toBe(true);
    if (insertedByRef.ok) expect(insertedByRef.value.cols).toBe(5);
    const reopened2 = DocxDocument.open(await reopened.export(), { documentId: 'r13-docx-cols-reopen2' });
    expect(reopened2.validate().ok).toBe(true);
    expect((documentXmlOf(await reopened2.export()).match(/<w:gridCol\b/g) ?? []).length).toBe(5);

    // 열 두 개 삭제 → 3열 복귀. 구조가 바뀌면 표 ref 지문도 바뀌므로 삭제 뒤의 새 ref를 쓴다.
    const deleted = await reopened2.execute<{ cols: number; deleted: number }>({
      functionId: 'docx.table.deleteColumn',
      request: { table: 0, col: 1 },
    });
    expect(deleted.ok).toBe(true);
    if (deleted.ok) expect(deleted.value).toMatchObject({ cols: 4, deleted: 1 });
    const tableObject2 = reopened2.inspect().objects.find((entry) => entry.object.kind === 'table')!;
    const deleted2 = await reopened2.execute<{ cols: number }>({
      functionId: 'docx.table.deleteColumn',
      request: { ref: tableObject2.ref!, col: 0 },
    });
    expect(deleted2.ok).toBe(true);
    if (deleted2.ok) expect(deleted2.value.cols).toBe(3);
    const final = DocxDocument.open(await reopened2.export(), { documentId: 'r13-docx-cols-final' });
    expect(final.validate().ok).toBe(true);
    xml = documentXmlOf(await final.export());
    expect((xml.match(/<w:gridCol\b/g) ?? []).length).toBe(3);
    const tableFinal = final.inspect().objects.find((entry) => entry.object.kind === 'table');
    expect(tableFinal?.attributes).toMatchObject({ rows: 5, cols: 3 });
  });

  it('병합 셀이 있는 표의 열 편집은 UNSUPPORTED_FEATURE로 명시 거부되고 문서 무변경이다', async () => {
    const zipped = unzipSync(fixture('base-report.docx'));
    const docXml = text(zipped['word/document.xml']!);
    const merged = docXml.replace('<w:tc>', '<w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>');
    expect(merged).not.toBe(docXml);
    zipped['word/document.xml'] = new TextEncoder().encode(merged);
    const mergedBytes = zipSync(zipped);
    const doc = DocxDocument.open(mergedBytes, { documentId: 'r13-docx-merged' });
    const before = doc.revision.revision;
    const rejected = await doc.execute({
      functionId: 'docx.table.insertColumn',
      request: { table: 0, at: 0 },
    });
    expect(rejected.ok).toBe(false);
    if (!rejected.ok) expect(rejected.error.code).toBe('UNSUPPORTED_FEATURE');
    expect(doc.revision.revision).toBe(before);
  });

  it('실패 케이스: 빈 서식·중복 주소·잘못된 색·범위 밖 열은 명시 오류다', async () => {
    const doc = DocxDocument.open(fixture('base-report.docx'), { documentId: 'r13-docx-errors' });
    const before = doc.revision.revision;
    const empty = await doc.execute({ functionId: 'docx.paragraph.format', request: { index: 2 } });
    expect(empty.ok).toBe(false);
    if (!empty.ok) expect(empty.error.code).toBe('INVALID_REQUEST');
    const both = await doc.execute({
      functionId: 'docx.paragraph.format',
      request: { index: 2, ref: 'pkref1:docx:paragraph:word/document.xml?paragraphIndex=2', bold: true },
    });
    expect(both.ok).toBe(false);
    if (!both.ok) expect(both.error.code).toBe('INVALID_REQUEST');
    const badColor = await doc.execute({
      functionId: 'docx.paragraph.format',
      request: { index: 2, color: 'blue' },
    });
    expect(badColor.ok).toBe(false);
    if (!badColor.ok) expect(badColor.error.code).toBe('INVALID_REQUEST');
    const badCol = await doc.execute({ functionId: 'docx.table.deleteColumn', request: { table: 0, col: 9 } });
    expect(badCol.ok).toBe(false);
    if (!badCol.ok) expect(badCol.error.code).toBe('TARGET_NOT_FOUND');
    const missingParagraph = await doc.execute({ functionId: 'docx.pageBreak.insert', request: { index: 999 } });
    expect(missingParagraph.ok).toBe(false);
    if (!missingParagraph.ok) expect(missingParagraph.error.code).toBe('TARGET_NOT_FOUND');
    expect(doc.revision.revision).toBe(before);
  });

  it('혼합 run 미편집 스타일·비대상 파트·참조 보존 — 다른 문단·표를 편집해도 혼합 run 문단과 나머지 파트가 바이트 동일이다', async () => {
    const input = fixture('complex-report.docx');
    const doc = DocxDocument.open(input, { documentId: 'r13-docx-preserve-mixed' });
    const originalXml = documentXmlOf(input);
    const mixedBefore = paragraphXmlContaining(originalXml, 'This paragraph mixes');
    expect(mixedBefore).toContain('<w:hyperlink');
    expect(mixedBefore).toContain('<w:color w:val="C00000"/>');
    expect(mixedBefore).toContain('<w:u w:val="single"/>');
    expect(mixedBefore).toContain('r:id="rIdnaomisczn-2j9zsqkhhmo"');

    // 다른 문단 서식 + 표 열 삽입 + 페이지 나누기 — 혼합 run 문단은 대상이 아니다.
    const formatted = await doc.execute({ functionId: 'docx.paragraph.format', request: { index: 2, bold: true, color: '#223344', fontFamily: 'Georgia', fontSizePt: 12 } });
    expect(formatted.ok).toBe(true);
    const column = await doc.execute({ functionId: 'docx.table.insertColumn', request: { table: 0, at: 0, templateCol: 0 } });
    expect(column.ok).toBe(true);
    const pageBreak = await doc.execute({ functionId: 'docx.pageBreak.insert', request: {} });
    expect(pageBreak.ok).toBe(true);

    const out = await doc.export();
    const reopened = DocxDocument.open(out, { documentId: 'r13-docx-preserve-mixed-reopen' });
    expect(reopened.validate().ok).toBe(true);
    // 문서 본문 파트만 바뀌고 스타일·번호·머리글·바닥글·각주·미디어·테마·관계·customXml은 바이트 동일.
    expect(diffParts(input, out)).toEqual(['word/document.xml']);
    const editedXml = documentXmlOf(out);
    expect(paragraphXmlContaining(editedXml, 'This paragraph mixes')).toBe(mixedBefore);
    expect(editedXml).toContain('r:id="rIdnaomisczn-2j9zsqkhhmo"');
    // 하이퍼링크 관계도 그대로 유효하다(재개방 검증 통과 + 관계 파트 동일).
    const list = await reopened.execute<{ paragraphs: Array<{ index: number; text: string }> }>({ functionId: 'docx.paragraph.list', request: {} });
    expect(list.ok).toBe(true);
    if (list.ok) {
      expect(list.value.paragraphs[1]?.text).toBe('This paragraph mixes runs with different formats, an external link, and a REPLACE_ME_DOCX target run.');
    }
    expect(reopened.inspect().objects.find((entry) => entry.object.kind === 'table')?.attributes).toMatchObject({ cols: 4 });
  });

  it('혼합 run 문단을 편집해도 다른 run의 기존 서식(b·color·u·하이퍼링크)은 보존된다', async () => {
    const input = fixture('complex-report.docx');
    const doc = DocxDocument.open(input, { documentId: 'r13-docx-mixed-edit' });
    const formatted = await doc.execute<{ runs: number }>({ functionId: 'docx.paragraph.format', request: { index: 1, italic: true } });
    expect(formatted.ok).toBe(true);
    if (!formatted.ok) return;
    // 직접 자식 w:r만 편집 대상 — 하이퍼링크 안 run은 손대지 않는다.
    expect(formatted.value.runs).toBe(6);
    const out = await doc.export();
    const reopened = DocxDocument.open(out, { documentId: 'r13-docx-mixed-edit-reopen' });
    expect(reopened.validate().ok).toBe(true);
    expect(diffParts(input, out)).toEqual(['word/document.xml']);
    const xml = documentXmlOf(out);
    const mixed = paragraphXmlContaining(xml, 'This paragraph mixes');
    // 기존 run 서식이 유지된 채 italic만 더해진다.
    expect(mixed).toContain('<w:rPr><w:b/><w:bCs/><w:i/></w:rPr>');
    expect(mixed).toContain('<w:rPr><w:i/><w:iCs/><w:color w:val="C00000"/></w:rPr>');
    expect(mixed).toContain('<w:rPr><w:b/><w:bCs/><w:i/><w:u w:val="single"/></w:rPr>');
    // 하이퍼링크 run의 서식·관계는 그대로다.
    expect(mixed).toContain('<w:hyperlink w:history="1" r:id="rIdnaomisczn-2j9zsqkhhmo"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t xml:space="preserve">external link</w:t></w:r></w:hyperlink>');
  });

  it('undo/redo가 문단 서식·표 열 변경을 원래 상태로 되돌린다', async () => {
    const input = fixture('base-report.docx');
    const doc = DocxDocument.open(input, { documentId: 'r13-docx-undo' });
    const before = doc.revision.revision;
    const format = await doc.execute({ functionId: 'docx.paragraph.format', request: { index: 2, bold: true } });
    expect(format.ok).toBe(true);
    const afterFormat = doc.revision.revision;
    const column = await doc.execute({ functionId: 'docx.table.insertColumn', request: { table: 0, at: 0 } });
    expect(column.ok).toBe(true);
    const afterColumn = doc.revision.revision;

    const undo1 = await doc.execute<{ ok: boolean; revisionAfter: string }>({ functionId: 'docx.history.undo', request: {} });
    expect(undo1.ok).toBe(true);
    if (undo1.ok) expect(undo1.value.revisionAfter).toBe(afterFormat);
    const undo2 = await doc.execute<{ ok: boolean; revisionAfter: string }>({ functionId: 'docx.history.undo', request: {} });
    expect(undo2.ok).toBe(true);
    if (undo2.ok) expect(undo2.value.revisionAfter).toBe(before);
    expect(sha(await doc.export())).toBe(sha(input));

    const redo1 = await doc.execute<{ ok: boolean; revisionAfter: string }>({ functionId: 'docx.history.redo', request: {} });
    expect(redo1.ok).toBe(true);
    if (redo1.ok) expect(redo1.value.revisionAfter).toBe(afterFormat);
    const redo2 = await doc.execute<{ ok: boolean; revisionAfter: string }>({ functionId: 'docx.history.redo', request: {} });
    expect(redo2.ok).toBe(true);
    if (redo2.ok) expect(redo2.value.revisionAfter).toBe(afterColumn);
  });
});
