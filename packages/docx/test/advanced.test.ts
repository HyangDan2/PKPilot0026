/**
 * WO-0003A — DOCX 고급 객체 제어 (A303·A304·A307).
 *
 * | 요구 | 이 파일의 검사 |
 * | --- | --- |
 * | A303 머리글/바닥글 · 페이지 레이아웃 | 파트 신규 생성·참조·제거, 다단, 페이지 번호 |
 * | A304 템플릿 기반 탐색·치환 | 문단 경계 런 치환, 본문·머리글 토큰 fill |
 * | A307 참조 수명주기 | 문단 삽입 뒤 moved(canonical), 삭제 뒤 invalidated |
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { DocxDocument } from '@pkpilot0026/docx';
import { buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';

const DOCX = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../../fixtures/docx/complex-report.docx', import.meta.url))),
);

const text = (bytes: Uint8Array, part: string): string => new TextDecoder().decode(unzipMap(bytes).get(part)!);

describe('A303 — 머리글/바닥글 파트 생성·제거', () => {
  it('없는 타입의 바닥글 파트를 만들고 섹션 참조·콘텐츠 타입을 맞춘다', () => {
    const doc = DocxDocument.open(DOCX);
    const before = buildManifest(unzipMap(DOCX));
    const created = doc.createHeaderFooter({ role: 'footer', type: 'first', section: 1, text: 'Gate A3 footer' });
    expect(created.ok).toBe(true);
    if (!created.ok) return;
    expect(created.value.partName).toBe('word/footer2.xml');
    expect(created.value.created).toBe(true);

    const out = doc.save();
    const reopened = DocxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    const entry = reopened.headerFooters().find((candidate) => candidate.partName === 'word/footer2.xml')!;
    expect(entry.role).toBe('footer');
    expect(entry.type).toBe('first');
    expect(entry.text).toBe('Gate A3 footer');
    expect(text(out, 'word/_rels/document.xml.rels')).toContain('Target="footer2.xml"');
    expect(text(out, '[Content_Types].xml')).toContain('wordprocessingml.footer+xml');

    const diff = diffManifests(before, buildManifest(unzipMap(out)));
    expect(diff.changed.sort()).toEqual(['[Content_Types].xml', 'word/_rels/document.xml.rels', 'word/document.xml']);
    expect(diff.changed).not.toContain('word/styles.xml');
    expect(diff.added).toContain('word/footer2.xml');
  });

  it('이미 있는 참조는 재사용하고, 제거는 파트를 보존한다', () => {
    const doc = DocxDocument.open(DOCX);
    const reused = doc.createHeaderFooter({ role: 'footer', type: 'default', section: 1, text: '무시' });
    expect(reused.ok).toBe(true);
    if (!reused.ok) return;
    expect(reused.value.reused).toBe(true);
    expect(reused.value.created).toBe(false);
    expect(reused.value.partName).toBe('word/footer1.xml');

    const removed = doc.removeHeaderFooter({ role: 'footer', type: 'default', section: 1 });
    expect(removed.ok).toBe(true);
    if (!removed.ok) return;
    expect(removed.value.removed).toBe(true);
    expect(removed.value.partName).toBe('word/footer1.xml');
    const out = doc.save();
    const reopened = DocxDocument.open(out);
    expect(reopened.headerFooters().some((entry) => entry.role === 'footer' && entry.section === 1)).toBe(false);
    // 보존 정책: 참조가 사라져도 파트 바이트는 남는다.
    expect(unzipMap(out).get('word/footer1.xml')).toEqual(unzipMap(DOCX).get('word/footer1.xml'));
    expect(reopened.validate().ok).toBe(true);
  });

  it('다단과 페이지 번호를 설정하고 XML에서 확인한다', () => {
    const doc = DocxDocument.open(DOCX);
    const columns = doc.setSectionColumns({ sectionIndex: 2, count: 2, space: 720, separator: true });
    expect(columns.ok).toBe(true);
    const numbering = doc.setSectionPageNumbering({ sectionIndex: 2, start: 5, format: 'decimal' });
    expect(numbering.ok).toBe(true);
    const out = doc.save();
    const documentXml = text(out, 'word/document.xml');
    expect(documentXml).toMatch(/<w:cols w:num="2" w:space="720" w:sep="1"\/>/);
    expect(documentXml).toMatch(/<w:pgNumType w:start="5" w:fmt="decimal"\/>/);
    expect(DocxDocument.open(out).validate().ok).toBe(true);
  });
});

describe('A304 — 템플릿 · Cross-run', () => {
  it('여러 런에 걸친 문구를 치환한다', () => {
    const doc = DocxDocument.open(DOCX);
    const result = doc.crossRunReplace({ find: 'mixes runs with', replace: 'spans RUNS across' });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.value.replacements).toHaveLength(1);
    expect(result.value.replacements[0]!.runSpan).toBeGreaterThanOrEqual(2);
    expect(result.value.partsChanged).toEqual(['word/document.xml']);
    const reopened = DocxDocument.open(doc.save());
    expect(reopened.paragraphs().some((paragraph) => paragraph.text.includes('spans RUNS across'))).toBe(true);
    expect(reopened.validate().ok).toBe(true);
  });

  it('본문과 새 바닥글의 {{key}} 토큰을 채운다', () => {
    const doc = DocxDocument.open(DOCX);
    doc.insertParagraph({ index: 1, text: '보고서 {{title}} — 담당 {{owner}}' });
    doc.createHeaderFooter({ role: 'footer', type: 'first', section: 1, text: '{{org}} / {{title}}' });
    const inspected = doc.templateInspect();
    expect(inspected.tokens.map((token) => token.key)).toEqual(['org', 'owner', 'title']);

    const filled = doc.templateFill({
      values: { title: 'Gate A3', owner: '심재혁', org: 'HD2Lab' },
      missing: 'fail',
    });
    expect(filled.ok).toBe(true);
    if (!filled.ok) return;
    expect(filled.value.missing).toEqual([]);
    expect(filled.value.partsChanged.sort()).toEqual(['word/document.xml', 'word/footer2.xml']);
    const out = doc.save();
    const reopened = DocxDocument.open(out);
    expect(reopened.paragraphs().some((paragraph) => paragraph.text === '보고서 Gate A3 — 담당 심재혁')).toBe(true);
    expect(reopened.headerFooters().find((entry) => entry.partName === 'word/footer2.xml')!.text).toBe(
      'HD2Lab / Gate A3',
    );
    expect(text(out, 'word/document.xml')).not.toContain('{{');
  });

  it('missing: fail이면 문서를 바꾸지 않는다', () => {
    const doc = DocxDocument.open(DOCX);
    doc.insertParagraph({ text: '{{absent}}' });
    const before = buildManifest(unzipMap(doc.save()));
    const result = doc.templateFill({ values: {}, missing: 'fail' });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe('TARGET_NOT_FOUND');
    expect(result.meta.changedParts).toEqual([]);
    expect(buildManifest(unzipMap(doc.save()))).toEqual(before);
  });
});

describe('A307 — 참조 수명주기', () => {
  it('문단 삽입 뒤 moved와 새 인덱스를 준다', () => {
    const doc = DocxDocument.open(DOCX);
    const ref = doc.inspect().objects.find(
      (entry) => entry.object.kind === 'paragraph' && entry.object.locator['paragraphIndex'] === 2,
    )!.ref!;
    expect(doc.referenceCheck(ref).status).toBe('valid');
    doc.insertParagraph({ index: 1, text: 'shifted' });
    const moved = doc.referenceCheck(ref);
    expect(moved.status).toBe('moved');
    expect(moved.canonicalRef).toContain('paragraphIndex=3');
    const refreshed = doc.referenceRefresh(ref);
    expect(refreshed.changed).toBe(true);
    expect(refreshed.ref).toBe(moved.canonicalRef);
  });

  it('삭제된 문단 참조는 invalidated다', () => {
    const doc = DocxDocument.open(DOCX);
    const paragraph = doc.inspect().objects.find(
      (entry) => entry.object.kind === 'paragraph' && entry.object.locator['paragraphIndex'] === 2,
    )!;
    const ref = paragraph.ref!;
    doc.referenceCheck(ref);
    expect(doc.deleteParagraph({ index: 2 }).ok).toBe(true);
    const checked = doc.referenceCheck(ref);
    expect(checked.status).toBe('invalidated');
    expect(checked.found).toBe(false);
  });
});
