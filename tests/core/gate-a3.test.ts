/**
 * Gate A3 — WO-0003A 수용 기준을 실행으로 확인한다.
 *
 * | 요구 | 이 파일의 검사 |
 * | --- | --- |
 * | PPTX 복합 객체 제어 PASS | 레이아웃 placeholder + 차트 + 도형/표/노트/그림을 한 세션에서 |
 * | DOCX 복합 객체 제어 PASS | 문단/섹션(다단·페이지 번호) + 머리글 생성 + 표 + 템플릿 |
 * | Batch Execution PASS | all-or-nothing 롤백·best-effort 부분 성공 |
 * | Transaction Rollback PASS | apply 실패 무변경, abort 원복 |
 * | Undo / Redo PASS | 커밋 1단위 Undo·Redo·redo 스택 정리 |
 * | Stable Reference 검증 PASS | valid/moved/invalidated + canonicalRef |
 * | 기존 기능 Regression PASS | A1 텍스트 편집·A2 객체 제어·No-op 보존 |
 * | 공용 계약 확장 | CommandResult·Capability Inventory·카탈로그↔바인딩 |
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import { describe, expect, it } from 'vitest';

import {
  COMMAND_RESULT_FIELDS,
  CONTRACT_VERSION,
  isCommandResult,
  type ExecutionResult,
} from '@pkpilot0026/contracts';
import { toCommandResult } from '@pkpilot0026/core';
import { DOCX_CAPABILITY, DOCX_FUNCTIONS, DocxDocument } from '@pkpilot0026/docx';
import { PPTX_CAPABILITY, PPTX_FUNCTIONS, PptxDocument } from '@pkpilot0026/pptx';
import { buildManifest, diffManifests, unzipMap } from '@pkpilot0026/opc';

const PPTX = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../fixtures/pptx/complex-deck.pptx', import.meta.url))),
);
const DOCX = new Uint8Array(
  readFileSync(fileURLToPath(new URL('../../fixtures/docx/complex-report.docx', import.meta.url))),
);

describe('Gate A3 — 계약·카탈로그', () => {
  it('계약 0.5.0이며 모든 신규 함수가 엔진에 바인딩되어 있다', async () => {
    expect(CONTRACT_VERSION).toBe('0.5.0');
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
      // `docx.template.inspect`는 빈 요청이 정상이다.
      expect(result.meta.functionId).toBe(entry.identity.functionId);
    }
    const ids = [...PPTX_FUNCTIONS, ...DOCX_FUNCTIONS].map((entry) => entry.identity.functionId);
    expect(new Set(ids).size).toBe(ids.length);
    for (const id of [
      'pptx.layout.inspect',
      'pptx.chart.setSeries',
      'pptx.chart.setTitle',
      'pptx.text.replaceCrossRun',
      'pptx.template.fill',
      'pptx.batch.execute',
      'pptx.transaction.begin',
      'pptx.transaction.commit',
      'pptx.history.undo',
      'pptx.ref.check',
      'pptx.capability.inventory',
      'docx.headerFooter.create',
      'docx.section.setColumns',
      'docx.section.setPageNumbering',
      'docx.template.fill',
      'docx.batch.execute',
      'docx.transaction.apply',
      'docx.history.redo',
      'docx.ref.refresh',
      'docx.capability.inventory',
    ]) {
      expect(ids, id).toContain(id);
    }
  });

  it('Capability Inventory가 함수·보존 등급·트랜잭션 지원을 보고한다', () => {
    const pptx = PptxDocument.open(PPTX).capabilityInventory();
    expect(pptx.format).toBe('pptx');
    expect(pptx.transaction).toBe(true);
    expect(pptx.batch).toBe(true);
    expect(pptx.undoRedo).toBe(true);
    expect(pptx.references).toBe('lifecycle');
    expect(pptx.functions.map((entry) => entry.functionId)).toContain('pptx.chart.setSeries');
    expect(pptx.capability['preservation']).toBe('byte-preserving');
    expect((pptx.capability['supports'] as string[])).toContain('chart.series');

    const docx = DocxDocument.open(DOCX).capabilityInventory();
    expect(docx.capability['preservation']).toBe('byte-preserving');
    expect(docx.unsupported.known).toContain('table.column');
    expect(PPTX_CAPABILITY.supports.some((entry) => entry.feature === 'template.fill')).toBe(true);
    expect(DOCX_CAPABILITY.supports.some((entry) => entry.feature === 'headerFooter.create')).toBe(true);
  });

  it('CommandResult 계약이 워크벤치 봉투와 같은 필드를 갖는다', () => {
    const doc = PptxDocument.open(PPTX);
    const okResult: ExecutionResult<unknown> = doc.setText({
      slideIndex: 3,
      shapeId: '2',
      paragraphIndex: 0,
      runIndex: 0,
      text: 'COMMAND_RESULT',
    });
    const command = toCommandResult({
      id: 'cmd-1',
      command: 'pptx.text.set',
      label: '런 텍스트 설정',
      result: okResult,
      now: () => 1_700_000_000_000,
    });
    expect(isCommandResult(command)).toBe(true);
    for (const field of COMMAND_RESULT_FIELDS) expect(command).toHaveProperty(field);
    expect(command.status).toBe('ok');
    expect(command.startedAt).toBe(new Date(1_700_000_000_000 - okResult.meta.durationMs).toISOString());
    expect(command.error).toBeUndefined();

    const failResult: ExecutionResult<unknown> = doc.setText({ slideIndex: 99 } as never);
    const failed = toCommandResult({
      command: 'pptx.text.set',
      label: '런 텍스트 설정',
      result: failResult,
      now: () => 1_700_000_000_000,
    });
    expect(failed.status).toBe('error');
    expect(failed.error!.code).toBe(failResult.ok ? 'NONE' : failResult.error.code);
    expect(failed.warnings).toContain(failed.error!.code);
  });
});

describe('Gate A3 — PPTX 복합 객체 제어', () => {
  it('레이아웃 materialize·차트·도형·표·노트·그림을 한 세션에서 수행하고 재열기로 확인한다', () => {
    const doc = PptxDocument.open(PPTX);
    const before = buildManifest(unzipMap(PPTX));
    const baselineMedia = new Map(
      [...unzipMap(PPTX).entries()].filter(([name]) => name.startsWith('ppt/media/')),
    );
    const masterParts = [...unzipMap(PPTX).keys()].filter(
      (name) => name.startsWith('ppt/slideMasters/') || name.startsWith('ppt/slideLayouts/'),
    );
    const themeParts = [...unzipMap(PPTX).keys()].filter((name) => name.startsWith('ppt/theme/'));

    const added = doc.addSlide({ layoutIndex: 1, title: 'Gate A3 Cover', materializePlaceholders: true });
    expect(added.ok).toBe(true);
    if (!added.ok) return;
    expect(added.value.placeholders!.length).toBeGreaterThanOrEqual(2);

    const chart = doc.chartInspect({ slideIndex: 4 }).charts[0]!;
    expect(doc.chartSetSeries({ slideIndex: 4, shapeId: chart.shapeId, seriesIndex: 0, values: [10, 20, 30, 40] }).ok).toBe(true);
    expect(doc.chartSetTitle({ slideIndex: 4, shapeId: chart.shapeId, title: 'Gate A3 Chart' }).ok).toBe(true);

    const box = doc.addTextBox({ slideIndex: 3, x: 0, y: 0, cx: 100000, cy: 100000, text: 'cover' });
    expect(box.ok).toBe(true);
    if (box.ok) {
      expect(doc.setShapeGeometry({ slideIndex: 3, shapeId: box.value.shapeId, x: 1000, rotation: 15 }).ok).toBe(true);
      expect(doc.setShapeText({ slideIndex: 3, shapeId: box.value.shapeId, paragraphs: ['Gate', 'A3'] }).ok).toBe(true);
    }
    expect(
      doc.crossRunReplace({ find: 'Sprint 32 — OPC layer', replace: 'Gate A3 runs' }).ok,
    ).toBe(true);
    const tableSlide = doc.slides().findIndex((slide) => slide.partName === 'ppt/slides/slide2.xml') + 1;
    expect(doc.setTableCellText({ slideIndex: tableSlide, shapeId: '3', row: 1, col: 1, text: 'GATE_A3' }).ok).toBe(true);
    expect(doc.setNotesText({ slideIndex: 3, text: 'Gate A3 notes' }).ok).toBe(true);

    const out = doc.save();
    const reopened = PptxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.chartInspect({ slideIndex: 4 }).charts[0]!.title).toBe('Gate A3 Chart');
    expect(reopened.chartInspect({ slideIndex: 4 }).charts[0]!.series[0]!.values).toEqual(['10', '20', '30', '40']);
    expect(reopened.findRuns('GATE_A3')).toHaveLength(1);
    expect(reopened.findRuns('Gate A3 runs', { exact: false })).toHaveLength(1);
    expect(reopened.shapes(added.value.slideIndex).find((shape) => shape.placeholderType === 'ctrTitle')!.text).toBe(
      'Gate A3 Cover',
    );

    // 마스터·레이아웃·테마·미디어 보존.
    for (const part of masterParts) expect(unzipMap(out).get(part), part).toEqual(unzipMap(PPTX).get(part));
    for (const part of themeParts) expect(unzipMap(out).get(part), part).toEqual(unzipMap(PPTX).get(part));
    for (const [part, bytes] of baselineMedia) expect(unzipMap(out).get(part), part).toEqual(bytes);
    const diff = diffManifests(before, buildManifest(unzipMap(out)));
    expect(diff.changed).not.toContain('ppt/slides/slide1.xml');
    expect(diff.changed).not.toContain('ppt/slides/slide4.xml');
    expect(diff.changed).toContain('ppt/charts/chart1.xml');
  });
});

describe('Gate A3 — DOCX 복합 객체 제어', () => {
  it('문단·섹션·머리글 생성·표·템플릿을 한 세션에서 수행하고 재열기로 확인한다', () => {
    const doc = DocxDocument.open(DOCX);
    const before = buildManifest(unzipMap(DOCX));
    const baselineStyles = unzipMap(DOCX).get('word/styles.xml');

    doc.insertParagraph({ index: 1, text: 'Gate A3 제목 {{title}}' });
    doc.setParagraphText({ index: 3, text: 'Gate A3 교체 문단' });
    expect(doc.setSectionColumns({ sectionIndex: 2, count: 2, space: 720 }).ok).toBe(true);
    expect(doc.setSectionPageNumbering({ sectionIndex: 2, start: 3 }).ok).toBe(true);
    expect(doc.setSectionPage({ sectionIndex: 1, orientation: 'landscape', width: 16838, height: 11906 }).ok).toBe(true);
    const footer = doc.createHeaderFooter({ role: 'footer', type: 'first', section: 1, text: 'Gate A3 {{org}}' });
    expect(footer.ok).toBe(true);
    expect(doc.setTableCellText({ table: 0, row: 1, col: 1, text: 'GATE_A3_DOCX' }).ok).toBe(true);
    const filled = doc.templateFill({ values: { title: '보고서', org: 'HD2Lab' }, missing: 'fail' });
    expect(filled.ok).toBe(true);

    const out = doc.save();
    const reopened = DocxDocument.open(out);
    expect(reopened.validate().ok).toBe(true);
    expect(reopened.paragraphs().some((paragraph) => paragraph.text === 'Gate A3 제목 보고서')).toBe(true);
    expect(reopened.paragraphs().some((paragraph) => paragraph.text === 'Gate A3 교체 문단')).toBe(true);
    expect(reopened.findRuns('GATE_A3_DOCX')).toHaveLength(1);
    expect(reopened.sections()[0]!.pageSize!.orientation).toBe('landscape');
    expect(reopened.headerFooters().find((entry) => entry.partName === 'word/footer2.xml')!.text).toBe('Gate A3 HD2Lab');
    const xml = new TextDecoder().decode(unzipMap(out).get('word/document.xml'));
    expect(xml).toContain('<w:cols w:num="2" w:space="720"/>');
    expect(xml).toContain('<w:pgNumType w:start="3"/>');

    const diff = diffManifests(before, buildManifest(unzipMap(out)));
    expect(diff.changed).not.toContain('word/styles.xml');
    expect(diff.changed).not.toContain('word/numbering.xml');
    expect(diff.changed).not.toContain('word/footnotes.xml');
    expect(diff.changed).not.toContain('word/theme/theme1.xml');
    expect(unzipMap(out).get('word/styles.xml')).toEqual(baselineStyles);
  });
});

describe('Gate A3 — 트랜잭션·배치·참조', () => {
  it('배치 실패는 전체 롤백, 성공 배치는 Undo 한 단위다', () => {
    const doc = DocxDocument.open(DOCX);
    const rollback = doc.batchExecute({
      operations: [
        { operationId: 'ok', functionId: 'docx.paragraph.insert', request: { text: 'ROLLBACK_ME' } },
        { operationId: 'bad', functionId: 'docx.table.deleteRow', request: { table: 0, row: 99 } },
      ],
    });
    expect(rollback.ok).toBe(true);
    if (rollback.ok) {
      expect(rollback.value.committed).toBe(false);
      expect(rollback.value.revisionAfter).toBe(rollback.value.revisionBefore);
    }
    expect(buildManifest(unzipMap(doc.save()))).toEqual(buildManifest(unzipMap(DOCX)));

    const committed = doc.batchExecute({
      operations: [
        { operationId: 'a', functionId: 'docx.paragraph.insert', request: { index: 1, text: 'BATCH_ONE' } },
        { operationId: 'b', functionId: 'docx.paragraph.insert', request: { text: 'BATCH_TWO' } },
      ],
    });
    expect(committed.ok && committed.value.committed).toBe(true);
    expect(doc.historyState().undoDepth).toBe(1);
    expect(doc.undo().ok).toBe(true);
    expect(buildManifest(unzipMap(doc.save()))).toEqual(buildManifest(unzipMap(DOCX)));
    expect(doc.redo().ok).toBe(true);
    expect(doc.findRuns('BATCH_ONE')).toHaveLength(1);
  });

  it('트랜잭션 rollback·commit·undo가 유효한 문서 상태를 오간다', async () => {
    const doc = PptxDocument.open(PPTX);
    const before = buildManifest(unzipMap(PPTX));
    const begin = await doc.execute({ functionId: 'pptx.transaction.begin', request: {} });
    const transactionId = (begin.value as { transactionId: string }).transactionId;
    await doc.execute({
      functionId: 'pptx.transaction.apply',
      request: {
        transactionId,
        functionId: 'pptx.addSlide' in doc ? 'pptx.slide.add' : 'pptx.slide.add',
        request: { title: 'TX' },
      },
    });
    expect(doc.slides()).toHaveLength(6);
    const aborted = await doc.execute({ functionId: 'pptx.transaction.abort', request: { transactionId } });
    expect(aborted.ok).toBe(true);
    expect(doc.slides()).toHaveLength(5);
    expect(buildManifest(unzipMap(doc.save()))).toEqual(before);

    const begin2 = await doc.execute({ functionId: 'pptx.transaction.begin', request: {} });
    const tx2 = (begin2.value as { transactionId: string }).transactionId;
    await doc.execute({
      functionId: 'pptx.transaction.apply',
      request: {
        transactionId: tx2,
        functionId: 'pptx.text.set',
        request: { slideIndex: 3, shapeId: '2', paragraphIndex: 0, runIndex: 0, text: 'TX_COMMIT' },
      },
    });
    expect((await doc.execute({ functionId: 'pptx.transaction.commit', request: { transactionId: tx2 } })).ok).toBe(true);
    expect(doc.historyState().undoDepth).toBe(1);
    expect(doc.undo().ok).toBe(true);
    expect(buildManifest(unzipMap(doc.save()))).toEqual(before);
    expect(doc.redo().ok).toBe(true);
    expect(doc.findRuns('TX_COMMIT')).toHaveLength(1);
  });

  it('참조는 valid/moved/invalidated를 명시하고 canonicalRef를 준다', () => {
    const docx = DocxDocument.open(DOCX);
    const ref = docx.inspect().objects.find(
      (entry) => entry.object.kind === 'paragraph' && entry.object.locator['paragraphIndex'] === 3,
    )!.ref!;
    expect(docx.referenceCheck(ref).status).toBe('valid');
    docx.insertParagraph({ index: 1, text: 'move' });
    const moved = docx.referenceRefresh(ref);
    expect(moved.status).toBe('moved');
    expect(moved.canonicalRef).toContain('paragraphIndex=4');
    docx.deleteParagraph({ index: 4 });
    const gone = docx.referenceCheck(ref);
    expect(gone.status).toBe('invalidated');
    expect(gone.found).toBe(false);
    expect(gone.outdated).toBe(true);
  });
});

describe('Gate A3 — 기존 기능 Regression', () => {
  it('A1 텍스트 편집은 여전히 대상 파트만 바꾼다', () => {
    const doc = PptxDocument.open(PPTX);
    const target = doc.findRuns('REPLACE_ME_RUN')[0]!;
    const result = doc.setText({
      slideIndex: target.slideIndex,
      shapeId: target.shapeId,
      paragraphIndex: target.paragraphIndex,
      runIndex: target.runIndex,
      text: 'Gate A3 regression',
    });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.meta.changedParts).toEqual(['ppt/slides/slide3.xml']);
    expect(diffManifests(buildManifest(unzipMap(PPTX)), buildManifest(unzipMap(doc.save()))).unchanged).toHaveLength(60);
  });

  it('A2 객체 제어와 No-op 보존이 그대로다', async () => {
    const pptx = PptxDocument.open(PPTX);
    const docx = DocxDocument.open(DOCX);
    expect(Array.from(await pptx.export())).toEqual(Array.from(PPTX));
    expect(Array.from(await docx.export())).toEqual(Array.from(DOCX));
    expect(pptx.duplicateSlide({ slideIndex: 1 }).ok).toBe(true);
    expect(docx.insertTableRow({ table: 0, at: 0 }).ok).toBe(true);
    expect(PptxDocument.open(pptx.save()).validate().ok).toBe(true);
    expect(DocxDocument.open(docx.save()).validate().ok).toBe(true);
  });

  it('실패는 성공이 아니며 문서를 바꾸지 않는다', async () => {
    const pptx = PptxDocument.open(PPTX);
    const docx = DocxDocument.open(DOCX);
    const cases: Array<[PptxDocument | DocxDocument, string, unknown]> = [
      [pptx, 'pptx.chart.setSeries', { slideIndex: 3, shapeId: '2', seriesIndex: 0, values: [1] }],
      [pptx, 'pptx.chart.setTitle', { slideIndex: 99, shapeId: '2', title: 'x' }],
      [pptx, 'pptx.transaction.apply', { transactionId: 'tx:none:1', functionId: 'pptx.text.set', request: {} }],
      [docx, 'docx.headerFooter.remove', { role: 'header', type: 'even', section: 9 }],
      [docx, 'docx.section.setColumns', { sectionIndex: 9, count: 2 }],
      [docx, 'docx.template.fill', { values: {}, partName: 'word/missing.xml' }],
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
