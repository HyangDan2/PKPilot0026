/**
 * Gate A2 — WO-0002A 수용 기준을 실행으로 확인한다.
 *
 * | 요구 | 이 파일의 검사 |
 * | --- | --- |
 * | PPTX 핵심 객체 제어 PASS | 슬라이드/도형/표/노트/그림 시나리오 |
 * | DOCX 핵심 객체 제어 PASS | 문단/섹션/표/머리글/그림 시나리오 |
 * | 수정 문서 Export / Reopen PASS | 두 포맷 재열기·재내보내기 |
 * | 이미지·테이블 데이터 유실 0건 | 미디어 파트 바이트·표 셀 텍스트 비교 |
 * | 기존 B0.1 Regression PASS | A1 텍스트 편집·생성 경로 재확인 |
 * | 공용 계약 호환성 확인 | 카탈로그↔바인딩 일치·동일 실행 봉투 |
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import { CONTRACT_VERSION, type ExecutionResult } from '@pkpilot0026/contracts';
import { DOCX_FUNCTIONS, DOCX_CAPABILITY, DocxDocument } from '@pkpilot0026/docx';
import { PPTX_FUNCTIONS, PPTX_CAPABILITY, PptxDocument } from '@pkpilot0026/pptx';
import { buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';

import { createDocx } from '../../packages/docx/src/create/index';
import { createPptx } from '../../packages/pptx/src/create/index';

const PPTX = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);
const DOCX = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../fixtures/docx/complex-report.docx', import.meta.url))),
);
const PNG = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../fixtures/pptx/replacement.png', import.meta.url))),
);

describe('Gate A2 — 공용 계약 호환성', () => {
  it('계약 버전과 카탈로그가 일치하고, 모든 함수가 엔진에 바인딩되어 있다', async () => {
    expect(CONTRACT_VERSION).toBe('1.0.0');

    const pptxIds = PPTX_FUNCTIONS.map((entry) => entry.identity.functionId);
    const docxIds = DOCX_FUNCTIONS.map((entry) => entry.identity.functionId);
    expect(new Set(pptxIds).size).toBe(pptxIds.length);
    expect(new Set(docxIds).size).toBe(docxIds.length);
    expect(pptxIds.every((id) => id.startsWith('pptx.'))).toBe(true);
    expect(docxIds.every((id) => id.startsWith('docx.'))).toBe(true);

    // 생성 함수(`creates: true`)는 별도 엔트리(`…/create`)가 맡는다 — 세션 바인딩 대상이 아니다.
    const pptx = PptxDocument.open(PPTX);
    for (const entry of PPTX_FUNCTIONS.filter((candidate) => !candidate.creates)) {
      const result = await pptx.execute({ functionId: entry.identity.functionId, request: {} });
      expect(result.error?.code, entry.identity.functionId).not.toBe('UNSUPPORTED_FEATURE');
      expect(result.meta.functionId).toBe(entry.identity.functionId);
    }
    const docx = DocxDocument.open(DOCX);
    for (const entry of DOCX_FUNCTIONS.filter((candidate) => !candidate.creates)) {
      const result = await docx.execute({ functionId: entry.identity.functionId, request: {} });
      expect(result.error?.code, entry.identity.functionId).not.toBe('UNSUPPORTED_FEATURE');
      expect(result.meta.functionId).toBe(entry.identity.functionId);
    }
    expect(pptxIds).toContain('pptx.presentation.create');
    expect(docxIds).toContain('docx.document.create');

    const unknown = await pptx.execute({ functionId: 'pptx.slide.explode', request: {} });
    expect(unknown.ok).toBe(false);
    if (!unknown.ok) expect(unknown.error.code).toBe('UNSUPPORTED_FEATURE');
  });

  it('두 엔진이 같은 실행 봉투·변경 파트 규칙을 쓴다', async () => {
    const pptx = PptxDocument.open(PPTX);
    const docx = DocxDocument.open(DOCX);
    const pp: ExecutionResult<unknown> = await pptx.execute({
      functionId: 'pptx.slide.move',
      request: { slideIndex: 1, toIndex: 2 },
    });
    const dd: ExecutionResult<unknown> = await docx.execute({
      functionId: 'docx.paragraph.insert',
      request: { text: '공용 계약' },
    });
    for (const result of [pp, dd]) {
      expect(result.ok).toBe(true);
      expect(result.meta.changedParts.length).toBeGreaterThan(0);
      expect(result.meta.revisionAfter).toMatch(/^sha256:[0-9a-f]{12}:\d+$/);
      expect(result.meta.revisionBefore).not.toBe(result.meta.revisionAfter);
    }
    expect(pp.meta.documentType).toBe('pptx');
    expect(dd.meta.documentType).toBe('docx');
  });

  it('Capability가 구현된 기능과 보존 등급을 정확히 보고한다', () => {
    const pptxFeatures = new Set(PPTX_CAPABILITY.supports.map((entry) => entry.feature));
    for (const feature of ['slide.add', 'slide.duplicate', 'slide.delete', 'slide.reorder', 'shape.add', 'shape.delete', 'shape.transform', 'shape.text', 'table.row', 'notes.text', 'image.replace', 'object.reference']) {
      expect(pptxFeatures, feature).toContain(feature);
    }
    expect(PPTX_CAPABILITY.preservation).toBe('byte-preserving');
    expect(PPTX_CAPABILITY.supports.filter((entry) => entry.status === 'unsupported')).toEqual([]);

    const docxFeatures = new Set(DOCX_CAPABILITY.supports.map((entry) => entry.feature));
    for (const feature of ['paragraph.insert', 'paragraph.delete', 'paragraph.setText', 'section.pageLayout', 'table.row', 'headerFooter.text', 'image.replace', 'object.reference']) {
      expect(docxFeatures, feature).toContain(feature);
    }
    expect(DOCX_CAPABILITY.preservation).toBe('byte-preserving');
  });
});

describe('Gate A2 — PPTX 핵심 객체 제어', () => {
  it('슬라이드·도형·표·노트·그림을 한 세션에서 제어하고 재열기로 확인한다', () => {
    const doc = PptxDocument.open(PPTX);
    const before = buildManifest(unzipMap(PPTX));
    const baselineSlides = doc.slides().map((slide) => slide.partName);
    const baselineMedia = new Map(
      [...unzipMap(PPTX).entries()].filter(([name]) => name.startsWith('ppt/media/')),
    );

    // 1) 슬라이드: 1번 뒤에 복제, 끝에 새 슬라이드, 마지막을 맨 앞으로.
    expect(doc.duplicateSlide({ slideIndex: 1, position: 2 }).ok).toBe(true);
    expect(doc.addSlide({ title: 'Gate A2 신규' }).ok).toBe(true);
    expect(doc.moveSlide({ slideIndex: doc.slides().length, toIndex: 1 }).ok).toBe(true);
    expect(doc.slides()).toHaveLength(7);

    // 2) 도형: 텍스트 상자 추가 → 이동/회전 → 텍스트 → 삭제.
    const box = doc.addTextBox({ slideIndex: 2, x: 0, y: 0, cx: 1000, cy: 1000, text: 'box' });
    expect(box.ok).toBe(true);
    if (!box.ok) return;
    expect(doc.setShapeGeometry({ slideIndex: 2, shapeId: box.value.shapeId, x: 500, y: 600, rotation: 10 }).ok).toBe(true);
    expect(doc.setShapeText({ slideIndex: 2, shapeId: box.value.shapeId, paragraphs: ['Gate', 'A2'] }).ok).toBe(true);
    expect(doc.deleteShape({ slideIndex: 2, shapeId: box.value.shapeId }).ok).toBe(true);

    // 3) 표: 셀 텍스트 + 행 삽입/삭제.
    const tableShapeId = '3';
    const tableSlide = doc.slides().findIndex((slide) => slide.partName === 'ppt/slides/slide2.xml') + 1;
    expect(doc.setTableCellText({ slideIndex: tableSlide, shapeId: tableShapeId, row: 2, col: 1, text: 'GATE_A2_CELL' }).ok).toBe(true);
    expect(doc.insertTableRow({ slideIndex: tableSlide, shapeId: tableShapeId, at: 2 }).ok).toBe(true);

    // 4) 노트: 기존 편집 + 없는 슬라이드에 생성.
    expect(doc.setNotesText({ slideIndex: 1, text: 'Gate A2 노트' }).ok).toBe(true);

    // 5) 그림: 대체 텍스트 + 교체.
    const pictureSlide = doc.slides().findIndex((slide) => slide.partName === 'ppt/slides/slide5.xml') + 1;
    const picture = doc.shapes(pictureSlide).find((shape) => shape.elementKind === 'picture')!;
    expect(doc.setImageAltText({ slideIndex: pictureSlide, shapeId: picture.shapeId, description: 'gate' }).ok).toBe(true);
    expect(
      doc.replaceImage({ slideIndex: pictureSlide, shapeId: picture.shapeId, dataBase64: Buffer.from(PNG).toString('base64') })
        .ok,
    ).toBe(true);

    const out = doc.save();
    const reopened = PptxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.slides()).toHaveLength(7);
    expect(reopened.findRuns('GATE_A2_CELL')).toHaveLength(1);
    expect(reopened.shapes(pictureSlide).find((shape) => shape.elementKind === 'picture')!.description).toBe('gate');
    expect(reopened.inspectNotes({ slideIndex: 1 })).toBeDefined();

    // 미디어 유실 0: 교체한 image1만 바뀌고 image2는 바이트 그대로.
    const afterMedia = unzipMap(out);
    expect(afterMedia.get('ppt/media/image2.png')).toEqual(baselineMedia.get('ppt/media/image2.png'));
    const mediaParts = [...afterMedia.keys()].filter((name) => name.startsWith('ppt/media/')).sort();
    expect(mediaParts).toEqual(['ppt/media/image1.png', 'ppt/media/image2.png']);

    // 표 데이터 유실 0: 편집하지 않은 셀 텍스트가 그대로다.
    const unchangedCells = reopened
      .runs(tableSlide)
      .filter((run) => run.cell && !(run.cell.row === 2 && run.cell.col === 1) && run.cell.row !== 3)
      .map((run) => run.text);
    expect(unchangedCells).toContain('Part group');
    expect(unchangedCells).toContain('byte-identical unless targeted');

    // 원본 5개 슬라이드 중 편집 대상이 아닌 파트는 바이트 동일.
    const diff = diffManifests(before, buildManifest(unzipMap(out)));
    expect(diff.changed).not.toContain('ppt/slides/slide3.xml');
    expect(diff.changed).not.toContain('ppt/slides/slide4.xml');
    expect(diff.changed).not.toContain('ppt/slideMasters/slideMaster1.xml');
    expect(diff.changed).not.toContain('ppt/charts/chart1.xml');
    expect(baselineSlides).toHaveLength(5);
  });
});

describe('Gate A2 — DOCX 핵심 객체 제어', () => {
  it('문단·섹션·표·머리글·그림을 한 세션에서 제어하고 재열기로 확인한다', () => {
    const doc = DocxDocument.open(DOCX);
    const before = buildManifest(unzipMap(DOCX));
    const baselineMedia = unzipMap(DOCX).get('word/media/image1.png');

    expect(doc.insertParagraph({ index: 2, text: 'Gate A2 문단', style: 'Heading1' }).ok).toBe(true);
    expect(doc.setParagraphText({ index: 3, text: 'Gate A2 교체 문단' }).ok).toBe(true);
    expect(doc.insertParagraph({ text: 'Gate A2 마지막' }).ok).toBe(true);

    expect(doc.setSectionPage({ sectionIndex: 1, orientation: 'landscape', width: 16838, height: 11906 }).ok).toBe(true);
    expect(doc.setTableCellText({ table: 0, row: 1, col: 1, text: 'GATE_A2_DOCX' }).ok).toBe(true);
    expect(doc.setHeaderFooterText({ role: 'footer', paragraphIndex: 0, runIndex: 0, text: 'Gate A2 바닥글' }).ok).toBe(true);

    const out = doc.save();
    const reopened = DocxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.paragraphs().some((paragraph) => paragraph.text === 'Gate A2 문단')).toBe(true);
    expect(reopened.paragraphs().some((paragraph) => paragraph.text === 'Gate A2 교체 문단')).toBe(true);
    expect(reopened.findRuns('GATE_A2_DOCX')).toHaveLength(1);
    expect(reopened.findRuns('Gate A2 바닥글')).toHaveLength(1);
    expect(reopened.sections()[0]!.pageSize!.orientation).toBe('landscape');

    // 이미지·표 데이터 유실 0.
    expect(unzipMap(out).get('word/media/image1.png')).toEqual(baselineMedia);
    const documentXml = new TextDecoder().decode(unzipMap(out).get('word/document.xml'));
    expect(documentXml).toContain('<w:t xml:space="preserve">Part</w:t>');
    expect(documentXml).toContain('<w:t xml:space="preserve">CELL_TARGET</w:t>');
    expect(documentXml).toContain('<w:t xml:space="preserve">byte-identical</w:t>');

    const diff = diffManifests(before, buildManifest(unzipMap(out)));
    expect(diff.changed).not.toContain('word/styles.xml');
    expect(diff.changed).not.toContain('word/numbering.xml');
    expect(diff.changed).not.toContain('word/footnotes.xml');
    expect(diff.changed).not.toContain('word/theme/theme1.xml');
    expect(diff.changed).not.toContain('word/media/image1.png');
  });
});

describe('Gate A2 — 실패는 성공이 아니다(문서 무변경)', () => {
  it('두 포맷의 실패 경로가 모두 ok:false이고 바이트를 남기지 않는다', async () => {
    const pptx = PptxDocument.open(PPTX);
    const docx = DocxDocument.open(DOCX);
    const cases: Array<[PptxDocument | DocxDocument, string, unknown]> = [
      [pptx, 'pptx.slide.delete', { slideIndex: 99 }],
      [pptx, 'pptx.shape.setGeometry', { slideIndex: 1, shapeId: '999', y: 1 }],
      [pptx, 'pptx.table.setCellText', { slideIndex: 1, shapeId: '2', row: 9, col: 0, text: 'x' }],
      [pptx, 'pptx.image.replace', { slideIndex: 5, shapeId: '3', dataBase64: '@@@' }],
      [docx, 'docx.paragraph.delete', { index: 1 }],
      [docx, 'docx.paragraph.setText', { index: 99, text: 'x' }],
      [docx, 'docx.section.setPage', { sectionIndex: 9, orientation: 'landscape' }],
      [docx, 'docx.image.replace', { partName: 'word/document.xml', dataBase64: 'AAAA' }],
    ];
    for (const [session, functionId, request] of cases) {
      const result = await session.execute({ functionId, request });
      expect(result.ok, functionId).toBe(false);
      expect(result.meta.changedParts, functionId).toEqual([]);
    }
    expect(buildManifest(unzipMap(pptx.save()))).toEqual(buildManifest(unzipMap(PPTX)));
    expect(buildManifest(unzipMap(docx.save()))).toEqual(buildManifest(unzipMap(DOCX)));
  });
});

describe('Gate A2 — B0.1 회귀', () => {
  it('PPTX 런 편집은 여전히 60/61 파트를 바이트 그대로 둔다', () => {
    const doc = PptxDocument.open(PPTX);
    const target = doc.findRuns('REPLACE_ME_RUN')[0]!;
    const result = doc.setText({
      slideIndex: target.slideIndex,
      shapeId: target.shapeId,
      paragraphIndex: target.paragraphIndex,
      runIndex: target.runIndex,
      text: 'Gate A2 회귀',
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.meta.changedParts).toEqual(['ppt/slides/slide3.xml']);
    const diff = diffManifests(buildManifest(unzipMap(PPTX)), buildManifest(unzipMap(doc.save())));
    expect(diff.unchanged).toHaveLength(60);
    expect(diff.added).toEqual([]);
    expect(diff.removed).toEqual([]);
  });

  it('DOCX 런 편집은 대상 파트만 바꾼다', () => {
    const doc = DocxDocument.open(DOCX);
    const run = doc.findRuns('REPLACE_ME_DOCX')[0]!;
    const result = doc.setText({
      kind: 'paragraph',
      paragraphIndex: run.paragraphIndex,
      runIndex: run.runIndex,
      text: 'Gate A2 DOCX 회귀',
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.meta.changedParts).toEqual(['word/document.xml']);
    expect(diffManifests(buildManifest(unzipMap(DOCX)), buildManifest(unzipMap(doc.save()))).changed).toEqual([
      'word/document.xml',
    ]);
  });

  it('생성 경로가 여전히 동작하고 재열기에서 정합적이다', async () => {
    const pptx = await createPptx({ title: 'Gate A2', slides: [{ title: '표지', bullets: ['a', 'b'] }] });
    const docx = await createDocx({ title: 'Gate A2', paragraphs: [{ text: '제목', heading: true }, { text: '본문' }] });
    const p = PptxDocument.open(pptx);
    expect(p.validate().ok).toBe(true);
    expect(p.slides()).toHaveLength(1);
    expect((await p.addSlide({ title: '둘째' })).ok).toBe(true);
    const d = DocxDocument.open(docx);
    expect(d.validate().ok).toBe(true);
    expect((await d.insertParagraph({ text: '추가 문단' })).ok).toBe(true);
    expect(PptxDocument.open(p.save()).validate().ok).toBe(true);
    expect(DocxDocument.open(d.save()).validate().ok).toBe(true);
  });

  it('No-op 내보내기는 원본 바이트를 그대로 돌려준다', async () => {
    const pptx = PptxDocument.open(PPTX);
    const docx = DocxDocument.open(DOCX);
    expect(Array.from(await pptx.export())).toEqual(Array.from(PPTX));
    expect(Array.from(await docx.export())).toEqual(Array.from(DOCX));
    expect(Array.from(pptx.save())).toEqual(Array.from(PPTX));
  });
});
